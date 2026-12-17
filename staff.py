from collections import Counter
from datetime import date, timedelta, datetime, time, timezone
from math import isclose, prod
from pathlib import Path
from random import randint
from time import sleep
from typing import Generator
from urllib.parse import urlencode, quote

import pandas
import requests
from selenium.webdriver import ActionChains, Keys
from selenium.webdriver.common.by import By
from selenium.webdriver.firefox.webdriver import WebDriver
from selenium.webdriver.remote.webelement import WebElement

import oracle
import otl
import outlook
from array_round import fair_round
from otl import Code
from work_folders import docs_folder, budget_folder
from work_tools import StoredData, temp_copy

site_holidays = outlook.get_dl_ral_holidays(otl.fy, whole_days=False)
site_holidays |= outlook.get_dl_ral_holidays(otl.fy + 1, whole_days=False)

web = None
verbose = False


def report(*args, **kwargs):
    if verbose:
        print(*args, **kwargs)


column_types = {'Task Number': str}  # otherwise it will be interpreted as a float (e.g. 1.01)
bookings_data = StoredData(budget_folder / 'OBI Staff Bookings.xlsx', dtype=column_types)
if otl.fy == 2025:
    old_bookings_data = StoredData(budget_folder / 'MaRS bookings FY25 pre-Fusion.xlsx',
                                   sheet_name='Sheet2', dtype=column_types)
else:
    old_bookings_data = pandas.DataFrame()


def get_obi_data() -> pandas.DataFrame:
    """Read budget info from spreadsheet."""
    data = bookings_data.fetch()
    if otl.fy == 2025:
        # import data from old system, used at beginning of FY25/26
        data = pandas.concat([data, old_bookings_data.fetch()])
    return data


absence_data = StoredData(budget_folder / 'OBI Absence Report.xlsx')


def keep_in_bounds(daily_hours):
    """Coerce the given number to be within 0 and the correct number of hours per day (7.4)."""
    return max(0, min(daily_hours, otl.hours_per_day))


def ymd(when: datetime | date) -> str:
    """Convert the given date or datetime into yyyymmdd format."""
    return when.strftime('%Y%m%d')


def escape_quotes(s: str) -> str:
    """Escape quotes in Javascript strings."""
    return s.replace('"', '\\x22').replace("'", '\\x27')


class DataIssue(Exception):
    """A problem with data fetched from OBI."""
    pass


class GroupMember:
    """A member of staff."""

    name: str
    """Full name of staff member as listed in Oracle Fusion."""
    name_tuple: tuple[str, str]
    """A tuple of (first_name, surname)."""
    person_number: int
    """Oracle Fusion person number. Required for OTL bulk upload. View the person number for all your staff at
    https://fa-evzn-saasfaukgovprod1.fa.ocs.oraclecloud.com/fscmUI/redwood/human-resources/feature/launch?action=ManageDirectReportsforPerson"""
    email: str
    """Email address of staff member. Defaults to firstname.surname@stfc.ac.uk if not supplied."""
    title: str
    """Title. Defaults to Doctor."""
    known_as: str
    """'Nickname' of staff member. Used as a short name. Defaults to first name.
    Often useful to set this when two group members have the same first name."""
    person_id: int
    """Oracle Fusion person ID."""
    assignment_id: int
    """Oracle Fusion assignment ID."""
    booking_plan: otl.BookingPlan
    """OTL booking plan for staff member."""
    is_me: bool
    """True if the staff member is myself."""

    def __init__(self, name: str | tuple[str, str], person_number: int, email: str = '', title: str = 'Doctor',
                 person_id: int = 0, assignment_id: int = 0,
                 known_as: str = '', booking_plan: otl.BookingPlan = None,
                 ignore_days: set[date] = None, is_me: bool = False):
        """A member of staff.
        :param name: Full name as listed in Oracle Fusion. Supply as a string "first_name surname",
        or use tuple of (first_name, surname) if either have extra spaces in (e.g. Juan Antonio Gomez Moriano).
        :param person_number: Oracle Fusion person number. Required for OTL bulk upload. View the person number for all your staff at
    https://fa-evzn-saasfaukgovprod1.fa.ocs.oraclecloud.com/fscmUI/redwood/human-resources/feature/launch?action=ManageDirectReportsforPerson
        :param email: Email address. Defaults to firstname.surname@stfc.ac.uk if not supplied.
        Required for looking up events (e.g. absences) in a user's calendar.
        :param known_as: 'Nickname' used as a short name when printing output. Defaults to first name.
        Often useful to set this when two group members have the same first name.
        :param booking_plan: OTL booking plan.
        :param ignore_days: A set of dates to ignore when cross-checking leave dates.
        """
        self.name_tuple = name if isinstance(name, tuple) else tuple(name.split(' ', maxsplit=1))
        self.name = ' '.join(self.name_tuple)
        self.person_number = person_number
        self.person_id = person_id
        self.assignment_id = assignment_id
        self.email = email or name.replace(' ', '.').lower() + '@stfc.ac.uk'
        self.title = title
        self.known_as = known_as or name.split(' ')[0]
        # print(self.known_as)
        self.booking_plan = booking_plan or otl.BookingPlan([])
        self.off_days = site_holidays.copy()  # need an independent copy of it, since we'll be making changes!
        self.new_bookings = Counter()
        self.ignore_days = ignore_days or set()
        self.is_me = is_me

    def __repr__(self):
        return f"GroupMember('{self.name}', person_number={self.person_number}, email='{self.email}', " \
               f"person_id={self.person_id}, assignment_id={self.assignment_id})"

    def formal_name(self, surname_first: bool = True) -> str:
        """Return 'formal name', used e.g. in budget sheet."""
        first_name, surname = self.name_tuple
        return f'{surname}, {self.title} {first_name}' if surname_first else f'{self.title} {first_name} {surname}'

    def get_oracle_leave_dates(self) -> dict[datetime, tuple[str, float]]:
        """Get leave dates using Oracle data for a staff member.
        Returns a dict where the keys are dates and each value is a tuple with the leave type
        (Annual Leave, Sickness Absence) and the hours taken."""
        all_absences = absence_data.fetch()
        name = all_absences['Name']
        unique_names = set(name)
        # Sometimes the OBI job only returns my information
        if len(unique_names) == 1 and (listed_name := next(iter(unique_names))) != self.name:
            raise DataIssue(f'Absence data in {absence_data.filename} only listed for {listed_name}')
        my_absences = all_absences[name == self.name]
        off_dates = {}
        for i, row in my_absences.iterrows():
            start_date = row['Date Start'].to_pydatetime()
            end_date = row['Date End'].to_pydatetime()
            hours = row['Duration'] * (1 if row['UOM'] == 'H' else otl.hours_per_day)
            date_list = outlook.get_date_list(start_date, end_date)
            # Assumption: listed hours are spread equally over listed days
            # with any 'left-over' hours going into the last day
            # e.g. 8.4 hours over 2 days would be 7.4 hours on day 1, 1 hour on day 2
            for day in date_list:
                hours_this_day = min(otl.hours_per_day, hours)
                off_dates[day] = (row['Absence Type'], hours_this_day)
                hours -= hours_this_day

        report('Oracle:', *[day.strftime('%d/%m/%Y') for day in sorted(off_dates)])
        return off_dates

    def leave_cross_check(self) -> tuple[int, int, str]:
        """Perform a cross-check between leave days recorded in Outlook and Oracle.
        Returns a tuple: (not_in_oracle, not_in_outlook)."""
        # don't go back before Fusion start date
        start = datetime.combine(max(otl.fy_start, date(2025, 6, 2)), time.min)
        end = datetime.now()  # don't look in the future
        outlook_days = outlook.get_away_dates(start, end, user=self.email, look_for=outlook.is_annual_leave)
        outlook_days -= site_holidays.keys()  # don't include bank holidays
        oracle_days = {day for day, (absence_type, hrs) in self.get_oracle_leave_dates().items()
                       if start <= day <= end and absence_type in ('Annual Leave', 'Special Leave - Paid')}
        url = oracle.apps[('add_absences',)] if self.is_me else ''
        output = f'{self.known_as} {url}\n\t\tOutlook\tOracle\n'
        in_either = outlook_days | oracle_days
        for day in sorted(in_either):
            output += '\t'.join((day.strftime('%d/%m/%Y'),
                                 '✔️  ' if day in outlook_days else '🔵  ' if day in self.ignore_days else '❌  ',
                                 '✔️  ' if day in oracle_days else '🔵  ' if day in self.ignore_days else '❌  '))
            output += '\n'
        print(output)
        # count of symmetric difference - i.e. days that are only in one set but not both (and not ignored)
        return (len(outlook_days - oracle_days - self.ignore_days),
                len(oracle_days - outlook_days - self.ignore_days),
                output)

    def update_off_days(self, force_reload: bool = False) -> None:
        """Load off days from cached file, or if that's more than a day old, reload from Outlook and Oracle.
        :param force_reload: Ignore any cached information."""
        cache_file = docs_folder / 'Group Leader' / 'off_days_cache' / f'{self.name}.txt'
        yesterday = datetime.now() - timedelta(days=2)
        cache_exists = cache_file.exists()
        if force_reload or not cache_exists or datetime.fromtimestamp(cache_file.stat().st_mtime) < yesterday:
            print(f'Fetching Outlook off days for {self.known_as}')
            outlook_days = outlook.get_away_dates(otl.fy_start, otl.fy_end,
                                                  user=self.email, look_for=outlook.is_annual_leave)
            self.off_days = {day: ('Annual Leave', otl.hours_per_day) for day in outlook_days}
            print(f'Fetching Oracle off days for {self.known_as}')
            self.off_days |= self.get_oracle_leave_dates()
            # Finally, update with site holidays. This order ensures site holidays have preference
            # in case of blanket 'AL' calendar bookings that also cover bank holidays etc
            self.off_days |= site_holidays
            cache_file.write_text(
                '\n'.join(
                    [f"{d.strftime('%d/%m/%Y')}\t{absence_type}\t{hrs:.2f}"
                     for d, (absence_type, hrs)
                     # need to convert to string for sorting since can't compare dates and datetimes (hacky)
                     in sorted(self.off_days.items(), key=lambda item: item[0].strftime('%Y%m%d%H%M'))]))
        else:
            print(f'Loading off days from cache for {self.known_as}')
            self.off_days = {}
            for l in cache_file.read_text().splitlines():
                day, absence_type, hrs = l.split('\t')
                self.off_days[datetime.strptime(day, '%d/%m/%Y').date()] = (absence_type, float(hrs))

    def working_days_in_period(self, start: date, end: date) -> int:
        """Return the number of working days in a bin_period between start and end, given a set of off days."""
        dates = [start + timedelta(day) for day in range((end - start).days + 1)]
        dates = [day for day in dates
                 if day.weekday() < 5  # Mon-Fri
                 and self.off_days.get(day, ('', 0))[1] < otl.hours_per_day]  # not a whole day off!
        return len(dates)

    def daily_hours(self, entry: otl.Entry, when: date) -> float:
        """Check back through this year's OBI data, and return a number of daily hours to book going forward,
        based on entries so far."""
        if not entry.is_active_on(when):  # already ended, or not started yet
            return 0.0
        my_bookings = self.get_my_bookings()
        project_filter = my_bookings['Project Number'] == entry.code.project
        task_filter = my_bookings['Task Number'] == entry.code.task
        # fix when booking to same code over multiple periods (e.g. UKXFEL CDOA vs continuation)
        date_filter = my_bookings['Item Date'] >= pandas.to_datetime(entry.code.start)
        # check how many records match for each filter
        report(f' {sum(project_filter)=}, {sum(task_filter)=}, {sum(date_filter)=}')
        code_bookings = my_bookings[project_filter & task_filter & date_filter]
        # self.new_bookings stores bookings added this time
        hours_logged = self.new_bookings[entry.code] + sum(code_bookings['Quantity'])
        hours_needed = otl.hours_per_fte * entry.annual_fte - hours_logged
        rest_of_year_day_count = self.working_days_in_period(when, entry.end_date)
        if rest_of_year_day_count == 0:  # no more days in bin_period
            return 0.0
        hours_per_day = max(0.0, hours_needed / rest_of_year_day_count)
        report(f' {hours_logged=:.2f}, {hours_needed=:.2f}, split between {rest_of_year_day_count=}')
        # print(f'{entry.code} {entry.annual_fte=}, {hours_logged=:.2f} {rest_of_year_day_count=} {hours_per_day=:.2f}')
        return hours_per_day

    def get_my_bookings(self) -> pandas.DataFrame:
        """Return my bookings stored in the OBI data spreadsheet."""
        obi_data = get_obi_data()
        return obi_data[obi_data['Employee/Supplier Name'] == self.name]

    def hours_for_week(self, week_beginning: date) -> float:
        """Return my total number of booked hours in the week for the given date."""
        # Coerce back to the beginning of the week (Monday)
        week_beginning -= timedelta(days=week_beginning.weekday())
        my_bookings = self.get_my_bookings()
        weekly_bookings = my_bookings[(my_bookings['Item Date'] >= pandas.to_datetime(week_beginning)) &
                                      (my_bookings['Item Date'] < pandas.to_datetime(
                                          week_beginning + timedelta(days=7)))]
        return sum(weekly_bookings['Quantity'])

    def hours_needed(self, when: date) -> float:
        """Return the expected number of booked hours for a given date, including leave bookings
        but excluding "no booking" time."""
        unproductive_bookings = self.get_unproductive_bookings(when)
        no_booking_hours = sum(hrs for code, hrs in unproductive_bookings.items() if code == otl.no_booking)
        return otl.hours_per_day - no_booking_hours

    def daily_bookings(self, when: date) -> dict[otl.Code, float]:
        """Return a list of codes and hours to book on a given date."""
        unproductive_bookings = self.get_unproductive_bookings(when)
        working_hours = otl.hours_per_day - sum(unproductive_bookings.values())  # in case of a half-day off etc
        if not working_hours:
            return unproductive_bookings

        current_projects = sorted(
            [entry for entry in self.booking_plan.entries if entry.start_date <= when <= entry.end_date],
            key=lambda entry: entry.priority)  # top priority (0) first
        if not current_projects:
            return {}
        current_projects[-1].priority = otl.Priority.BALANCING  # in case there are no low-priority projects
        total_low_priority = sum(entry.annual_fte
                                 for entry in current_projects
                                 if entry.priority == otl.Priority.BALANCING)
        hours_left = working_hours  # keep track of remaining hours for balancing projects
        for entry in current_projects:
            report(entry.code)
            if entry.priority != otl.Priority.BALANCING:  # higher-priority project
                # assign correct number of hours to ensure overall booking over the year is correct
                entry.hours = self.daily_hours(entry, when)
                hours_left -= entry.hours
            else:  # lower-priority project
                # apportion balancing hours depending on share of expected booking
                report(
                    f' {hours_left=:.3f}, this project {entry.annual_fte:.1f} FTE of total {total_low_priority:.1f} FTE lower-priority')
                entry.hours = keep_in_bounds(hours_left * entry.annual_fte / total_low_priority)
            report(f' book {entry.hours:.3f} hours')

        # At this point, we might only have priority projects on this list
        # The total is not necessarily exactly 7.4 hours - it might be more or less
        # How to fix this? Let's try weighting by time left on each project
        # A project with a longer remaining duration should have a lower weight
        hours = [entry.hours for entry in current_projects]
        if not isclose(sum(hours), working_hours, abs_tol=0.5):  # fine if within half an hour
            # Weight by remaining time: shortest gets a weight of 1, twice as long gets 0.5, etc
            # and also by priority: 0 gets weight 1, 1 gets 1/2, 2 gets 1/3
            hours = [hrs / prod([self.working_days_in_period(when, entry.end_date),
                                 entry.priority.value + 1])
                     for hrs, entry in zip(hours, current_projects)]
        # Finally scale up or down to match correct number of hours
        scale_factor = sum(hours) / working_hours
        hours = [hrs / scale_factor for hrs in hours]
        hours = fair_round(hours, 0.01)  # Oracle rounds to nearest 0.01 and will complain if sum != 7.4
        report(*[f'{h:.2f}' for h in hours], end='\n\n')
        assert isclose(sum(hours), working_hours)

        # Add up any codes that are identical
        projects_counter = Counter()
        for project, hrs in zip(current_projects, hours):
            if hrs > 0:  # leave out zero bookings
                projects_counter[project.code] += hrs
                # Keep track of new bookings so that amounts don't change through the week
                self.new_bookings[project.code] += hrs

        return {**unproductive_bookings, **projects_counter}

    def get_unproductive_bookings(self, when: date) -> dict[otl.Code, float]:
        """Return a dict with the unproductive bookings for the given date."""
        return {otl.unproductive_code[absence_type]: off_hours
                for off_datetime, (absence_type, off_hours) in self.off_days.items()
                if ymd(when) == ymd(off_datetime)}  # for comparison between dates and datetimes

    def bulk_upload_lines(self, week_beginning: date) -> Generator[str]:
        """Generate a series of entries for the bulk upload CSV file, with OTL hours for the given week.
        If manual_mode is True, outputs more user-readable entries."""
        # Coerce back to the beginning of the week (Monday)
        week_beginning -= timedelta(days=week_beginning.weekday())
        for day in range(5):
            use_date = week_beginning + timedelta(days=day)
            bookings = self.daily_bookings(use_date)
            for code, hours in bookings.items():
                yield ','.join([
                    str(self.person_number),
                    code.project, code.task, 'Labour',
                    use_date.strftime('%d/%m/%Y'), f'{hours:.02f}',
                    f'{self.known_as} timecard submitted through bulk upload {date.today().strftime("%d/%m/%Y")}',
                    'CREATE', '', '', ''
                ])

    def otl_upload_page(self, week_beginning: date) -> tuple[str, str, tuple[list[str], list[str], list[str]]]:
        """Return HTML output for the OTL upload page."""
        sorted_week_table = self.weekly_bookings(week_beginning)
        data_grid = []  # collect just the hour numbers to put into a grid for direct copy-pasting into Oracle
        table_body = ''
        projects_copy_text = [code.project_cell() for (code, _) in sorted_week_table]
        tasks_copy_text = [code.task_cell() for (code, _) in sorted_week_table]
        hours_copy_text = [code.hours_cell() for (code, _) in sorted_week_table]
        for i, (code, hours) in enumerate(sorted_week_table):
            code_display_name = code.project
            if code.fusion_name:
                code_display_name += ' - ' + code.fusion_name
            if not code.project_key:  # language=html
                code_display_name += ' <span title="No Fusion project key">⚠️</span>'
            task_display_name = code.task
            if not code.task_key:  # language=html
                task_display_name += ' <span title="No Fusion task key">⚠️</span>'
            # language=HTML
            table_body += f'''
                                <tr>
                                    <td>{i + 1}</td>
                                    <td>{code_display_name}</td>
                                    <td>{task_display_name}</td>
                                    <td>{code.hours_type}</td>
        '''
            row = []
            for hour in hours:
                table_body += ' ' * 28 + f'<td class="num">{hour:.02f}</td>\n'
                row.append('' if isclose(hour,
                                         0) else f'{hour:.02f}')  # use blanks instead of zero otherwise Fusion complains!
            data_grid.append(','.join(row))  # columns separated by commas
            table_body += '                        </tr>\n'
        copy_text = ';'.join(data_grid)  # rows separated by semicolons
        projects_copy_text_escaped = escape_quotes(';'.join(projects_copy_text))
        tasks_copy_text_escaped = escape_quotes(';'.join(tasks_copy_text))
        hours_copy_text_escaped = escape_quotes(';'.join(hours_copy_text))

        # language=HTML
        html = f'''
           <div class="table-wrap card-body">
               <table role="grid" aria-label="Time card grid">
                   <thead>
                   <tr>
                       <th></th> <!-- blank column for index -->
                       <th><button onclick="copyText(this, '{projects_copy_text_escaped}')">📋 Project</button></th>
                       <th><button onclick="copyText(this, '{tasks_copy_text_escaped}')">📋 Task</button></th>
                       <th><button onclick="copyText(this, '{hours_copy_text_escaped}')">📋 Hours Type</button></th>
               '''
        for day in range(5):
            entry_date = week_beginning + timedelta(days=day)
            html += ' ' * 28 + entry_date.strftime('<th class="num">%b %d,%a</th>\n')  # e.g. Feb 09,Mon
        html += '                        </tr>\n                    </thead>\n                    <tbody>\n'
        html += table_body + '                    </tbody>\n                </table>\n            </div>\n'
        return html, copy_text, (projects_copy_text, tasks_copy_text, hours_copy_text)

    def weekly_bookings(self, week_beginning: date) -> list[tuple[Code, list[float]]]:
        """Return a table of bookings for the given week. Each entry is a Code followed by a list of five floats,
        corresponding to hours booked to that code on Monday-Friday. Entries are ordered alphabetically."""
        week_bookings = [self.daily_bookings(week_beginning + timedelta(days=day)) for day in range(5)]
        all_codes: set[otl.Code] = set().union(*[daily.keys() for daily in week_bookings])
        week_table = {code: [daily.get(code, 0) for daily in week_bookings] for code in all_codes}
        sorted_week_table = sorted(week_table.items(), key=lambda item: repr(item))
        return sorted_week_table

    def timecard_url(self, start: date) -> str:
        """Return the URL needed to upload a timecard."""
        params = {'calledFromAddTimeCard': 'true', 'pAsofdate': start.strftime('%Y-%m-%d')}
        if self.known_as != 'Ben':
            params |= {'pPersonId': self.person_id, 'userContext': 'LINE_MANAGER'}
        return oracle.apps[('home',)] + 'time/timecards/landing-page?' + urlencode(params)

    def submit_card_via_requests(self, auth: str, start: date,
                                 bookings: list[tuple[Code, list[float]]], card_id: int = 0):
        """Submit a timecard to Fusion, using a direct POST request rather than browser interaction.
        :param auth: Authorization header gleaned from a selenium-wire instance.
        :param start: start date (Monday) of the timecard.
        :param bookings: list of entries: each is a Code followed by a list of five floats,
        corresponding to hours booked to that code on Monday-Friday.
        :param card_id: id of an existing timecard.
        :return:
        """
        current_version = -1
        headers = {'Authorization': auth,
                   "Content-Type": "application/vnd.oracle.adf.resourceitem+json"}
        if card_id:  # this might not work!
            print('Checking timecard version with id', card_id)
            fields = quote('timeCards,timeCardLayouts.timeCardFields,timeCards.timeEntries')
            finder = quote(
                f'findByTimeCardId;UserContext=LINE_MANAGER,TimeCardId={card_id},AsOfDate={start.isoformat()},')
            url = f'{oracle.rest_urls["time_card_info"]}/timeCardEntryDetails?expand={fields}&finder={finder}&limit=5000&onlyData=true'
            response = requests.get(url, headers=headers)
            data = response.json()
            try:
                current_version = next(card['TimeCardVersion'] for card in data['items'][0]['timeCards']['items']
                                       if card['TimeCardId'] == str(card_id))
            except KeyError, IndexError, StopIteration:
                pass
            # print('Current version:', current_version)
        print('Submitting timecard for', self.known_as, start)
        # web.get(self.timecard_url(start))
        # cookies = web.get_cookies()
        # cookies_dict = {cookie["name"]: cookie["value"] for cookie in cookies}

        start_time = datetime.combine(start, datetime.min.time(), timezone.utc)
        end_time = start_time + timedelta(days=7) - timedelta(milliseconds=1)
        time_entries = []
        for day in range(5):
            for code, hours in bookings:
                if code.project == '(no booking)':
                    continue  # Christmas entries: some deliberately-blank bookings required
                time_entry_id = randint(10 ** 15, 10 ** 16 - 1)  # random ID number: ensure 16 digits

                def field_value_dict(x: int, value: str) -> dict[str, str]:
                    """Build field value dict including sequential field id."""
                    return {"TimeCardFieldId": str(300000012272500 + x),
                            "TimeEntryId": str(time_entry_id),
                            "Value": value}

                if not (code.project_key and code.task_key):
                    raise ValueError('No project key or task key specified', code)
                entry: dict[str, int | str | None] = {
                    "EntryDate": (start_time + timedelta(days=day)).replace(tzinfo=None).isoformat(),
                    "TimeEntryId": str(time_entry_id), "TimeEntryVersion": 0,
                    "UnitOfMeasure": "HR", "Measure": round(hours[day], 2),
                    "timeCardFieldValues": [
                        field_value_dict(49, str(self.assignment_id)),
                        field_value_dict(51, code.project_key),
                        field_value_dict(53, "300000011742838"),
                        field_value_dict(55, code.task_key),
                        field_value_dict(39, otl.hours_keys[otl.straight_time]),
                        field_value_dict(47, 'ST'),
                        field_value_dict(45, "300000011746182")  # always the same
                    ]
                }
                if card_id:
                    entry["Comments"] = None
                time_entries.append(entry)

        params = {
            "TimeCardId": str(card_id),
            "TimeCardVersion": current_version + 1, "PersonId": str(self.person_id),
            "StartDate": start_time.isoformat(), "StopDate": end_time.isoformat(timespec='milliseconds'),
            "ProcessMode": "TIME_SUBMIT", "timeEntries": time_entries,
            "UserContext": "WORKER" if self.is_me else "LINE_MANAGER", "IgnoreWarningsFlag": True
        }
        if card_id:  # card already exists: need to give reason for change (reason is "Data Correction")
            params["changeAuditReasons"] = [{"ChangeAuditReasonCodeForAllChanges": "SHARP_DATA_C"}]

        url = oracle.rest_urls['submit_my_card' if self.is_me else 'submit_team_card'] + '/timeCards'
        response = requests.post(url, headers=headers, json=params)
        # print(url)
        # print(params)
        if not response.ok:
            print(response.json())
            response.raise_for_status()

    def submit_card(self, web: WebDriver, copy_text: str,
                    header_columns: tuple[list[str], list[str], list[str]], start: date,
                    interactive: bool = False, screenshot_folder: Path | None = None):
        """Create and submit a timecard on Fusion."""
        initial_page = 'about:blank'
        print('Submitting timecard for', self.known_as, start.strftime('%d/%m/%Y'))
        web.get(initial_page)  # Fusion will go to the previous page in the browser history: make it quick!
        web.get(self.timecard_url(start))
        while True:  # add rows as necessary
            sleep(10)
            # Find the time boxes: three for each day (start, stop, quantity) x 12 rows
            # Exclude the read-only cells (annual leave)
            time_boxes = web.find_elements(By.XPATH,  # language=xpath
                                           "//div[contains(concat(' ', normalize-space(@class), ' '), ' oj-datagrid-cell ') "
                                           "and not(contains(concat(' ', normalize-space(@class), ' '), ' oj-read-only '))]")
            # Not necessarily in order - sort by y and then x. There's one at (0, 0) too
            x_values = sorted({box.rect['x'] for box in time_boxes} - {0})
            y_values = sorted({box.rect['y'] for box in time_boxes} - {0})
            rows_needed = len(header_columns[0])
            if len(y_values) >= rows_needed:  # got enough rows for our data
                break
            report('Inserting extra row - need at least', rows_needed)
            cell = get_element_at_point(web, x_values[0], y_values[-1])
            ActionChains(web).context_click(cell).perform()  # right-click bottom-left cell for context menu
            web.find_element(By.XPATH,  # language=xpath
                             "//a[text()='Insert Row Above']").click()
            screenshot(web, screenshot_folder)
        # Paste in projects, tasks, hours types
        for x, column, name in zip(x_values, header_columns, ['project', 'task', 'hours type']):
            report('Pasting in', name, 'column')
            cell = get_element_at_point(web, x, y_values[0])
            cell.click()
            sleep(1)
            with temp_copy('\n'.join(column)):
                cell.send_keys(Keys.CONTROL, 'v')  # paste
            sleep(3)
            screenshot(web, screenshot_folder)
        cell = get_element_at_point(web, x_values[5], y_values[0])  # top left of data grid
        cell.click()
        screenshot(web, screenshot_folder)
        # Change format to TSV for pasting
        report('Pasting time values in main grid')
        with temp_copy(copy_text.replace(';', '\n').replace(',', '\t\t\t')):
            cell.send_keys(Keys.CONTROL, 'v')
        screenshot(web, screenshot_folder)
        report('Submitting card')
        if self.known_as != 'Ben':  # Submit is in overflow menu for everyone else
            overflow = web.find_element(By.TAG_NAME, 'oj-toolbar').find_element(By.TAG_NAME, 'oj-menu-button')
            overflow.click()
            tag = 'a'
        else:
            tag = 'span'
        web.find_element(By.XPATH, f"//{tag}[text()='Submit']").click()
        sleep(5)
        if web.current_url == initial_page:
            return
        if interactive:
            input('Submit card manually and press ENTER to continue...')
            return
        screenshot(web, screenshot_folder)
        # try doing the 'reason for audited change' bit
        report('Entering change reason')
        web.find_element(By.CLASS_NAME, 'oj-searchselect-arrow').click()
        sleep(5)
        web.find_elements(By.CLASS_NAME, 'oj-listview-cell-element')[2].click()  # New Time Entry
        screenshot(web, screenshot_folder)
        web.find_element(By.XPATH, '//oj-c-button[@title="Submit"]').click()
        sleep(5)
        assert web.current_url == initial_page
        report('Submitted card successfully')

    def print_workforce_plan(self):
        """Output a monthly workforce plan suitable for pasting into a spreadsheet."""
        first_name, surname = self.name_tuple
        for entry in self.booking_plan.entries:
            print(f'{surname}, {first_name} (STFC,DL,AST)', entry.code.project,
                  entry.start_date, entry.end_date, f'{entry.annual_fte:.02f}', f'{sum(entry.monthly_fte):.02f}',
                  sep='\t', end='\t')
            for effort in entry.monthly_fte:
                print(f'{effort * 12 * 100:.2f}%', end='\t')
            print('')


def dicts_close(dict1: dict, dict2: dict) -> bool:
    """Return True if dict1 and dict2 are non-empty, have the same keys and all their values are close."""
    return (dict1 and dict2 and dict1.keys() == dict2.keys()
            and all([isclose(dict1[key], dict2[key]) for key in dict1.keys()]))


def check_total_ftes(members: list[GroupMember]):
    print(*[f'{member.known_as}: {member.booking_plan.total_fte()}' for member in members], sep='\n')


def get_element_at_point(web: WebDriver, x: float, y: float) -> WebElement:
    return web.execute_script(f'return document.elementFromPoint({x + 10}, {y})')


def screenshot(web: WebDriver, screenshot_folder: Path | None = None):
    if str:
        web.save_screenshot(screenshot_folder / datetime.now().strftime('%Y-%m-%d %H%M%S.png'))


def person_lookup(auth, search: str):
    url = f'{oracle.rest_urls["person_lookup"]}/workersLov'
    params = {
        'fields': 'AssignmentId,PersonId,DisplayName,AssignmentName,WorkEmailAddress,PersonNumber',
        'finder': 'findByAction;' + ','.join([
            'Action=EmployeeSummary',
            'Context=MyTeam',
            f'SearchTerms="{search}"',
            'FilterAttributes=DisplayName AssignmentName WorkEmailAddress PersonNumber']),
        'onlyData': 'true'}
    response = requests.get(url, headers={'Authorization': auth}, params=params)
    people = [GroupMember(item['DisplayName'], item['PersonNumber'], item['WorkEmailAddress'],
                          person_id=item['PersonId'], assignment_id=item['AssignmentId'])
              for item in response.json().get('items', [])]
    print(*people, sep='\n')


if __name__ == '__main__':
    # print(*sorted(site_holidays.keys()), sep='\n')
    web = oracle.go_to_oracle_page('team_timecards', wired=True)
    print(person_lookup(web.auth, 'david dunning'))
