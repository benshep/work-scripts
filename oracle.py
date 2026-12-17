import os
from datetime import date, datetime, timedelta
from enum import IntEnum
from functools import partial
from pathlib import Path
from time import sleep
from typing import Protocol, runtime_checkable
from urllib.parse import quote

import pythoncom
import requests
import screeninfo
import win32com.client as win32
from progress.bar import IncrementalBar
from selenium.webdriver.common.by import By
from selenium.webdriver.remote.webdriver import WebDriver

from work_folders import budget_folder, user_profile


class Browser(IntEnum):
    firefox = 0
    edge = 1
    chrome = 2
    safari = 4


class Visibility(IntEnum):
    HIDDEN = 0
    MINIMIZED = 1
    NORMAL = 2
    MAXIMIZED = 3
    OFF_SCREEN = 4


@runtime_checkable
class WebDriverWithAuth(Protocol):
    """WebDriver instance with authentication string added manually."""
    auth: str


quoted_path = quote('/shared/STFC Shared/_portal/STFC Projects', safe='')
oracle_server = 'fa-evzn-saasfaukgovprod1.fa.ocs.oraclecloud.com'
fusion_url = f'https://{oracle_server}/fscmUI/redwood/'
rest_ip = '11.13.18.05'
rvs = {
    "submit_team_card": '64e03fef-143a-4f25-a5e4-b1c27ad4efea',
    "time_card_info": '1b5925c3-22f9-4649-a548-b23343089110',
    'payslips': '176fdae0-8f76-4022-b204-e2d7e7c5fbbd',
    'submit_my_card': '2c58f113-c1d7-4c17-8a7b-db79baf0f1fa',
}
rest_urls = {key: f'https://{oracle_server}/hcmRestApi/rest/rv:{rv}/en/{rest_ip}:9' for key, rv in rvs.items()}
rest_urls['time_card_search'] = f'https://{oracle_server}/hcmRestApi/redwood/{rest_ip}'
rest_urls["person_lookup"] = f'https://{oracle_server}/hcmRestApi/resources/{rest_ip}'
apps: dict[tuple[str, ...], str] = {
    ('obi',): f'https://obi.ssc.rcuk.ac.uk/analytics/saw.dll?dashboard&PortalPath={quoted_path}',  # TODO: update?
    ('taleo',): "https://careersportal.taleo.net/enterprise/fluid?isNavigationCompleted=true",
    ('absences',): fusion_url + 'absences/existing-absences/view-summary',
    ('add_absences',): fusion_url + 'absences/manage-absences/view-add-absences',
    ('my_timecards',): fusion_url + 'time/existing-timecards/view-summary',
    ('team_timecards',): fusion_url + 'time/timecards/search?context=lineMgr',
    ('payslips',): fusion_url + 'payslips/payslips/launch',
    ('home',): fusion_url
}


def get_auth(web, request):
    """Intercept requests and find one with authorisation, to save in the driver object."""
    if (auth := request.headers['Authorization']) and oracle_server in request.url:
        web.auth = auth
        del web.request_interceptor  # no need to keep intercepting!
        web.include_urls = ['^$']  # stop intercepting requests entirely


def go_to_oracle_page(*links: str,
                      browser: Browser = Browser.edge,  # changed from Firefox for SSO
                      manual_login: bool = False, wired: bool = False,
                      show_window: bool | Visibility = Visibility.HIDDEN) -> WebDriver | WebDriverWithAuth:
    """Open a selenium web driver and log in to Oracle Fusion, opening the specified tuple of links.
    :param browser: Firefox, Edge, Chrome, IE, or Safari
    :param links: text of links to follow, or 'obi' or 'taleo' to open those sites
    :param manual_login: use the standard profile, and prompt to log in manually
    :param show_window: make the browser window visible
    :param wired: use selenium-wire to capture requests
    :return: web driver instance, so you can do more things with it."""

    progress = IncrementalBar('Opening Fusion', max=48 + 40 * int(manual_login))
    if wired:
        from seleniumwire2 import webdriver
    else:
        from selenium import webdriver

    # which URL to go to? OBI, Taleo, or just default to Oracle homepage
    url = apps.get(links, fusion_url)
    firefox_options = webdriver.FirefoxOptions()
    firefox_options.add_argument('--MOZ_LOG=')  # try to silence errors
    # Instruct Firefox to allow asynchronous clipboard reading without prompt flags
    firefox_options.set_preference("dom.events.testing.asyncClipboard", True)
    edge_options = webdriver.EdgeOptions()
    edge_options.add_argument('--log-level=3')  # try to silence errors
    chrome_options = webdriver.ChromeOptions()
    chrome_options.add_argument('--log-level=3')  # try to silence errors
    if not (show_window or manual_login):  # try to open an invisible browser window
        os.environ['MOZ_HEADLESS'] = '1'
        edge_options.add_argument("--headless=new")
        chrome_options.add_argument("--headless=new")
    # avoid the following error: (https://github.com/MicrosoftEdge/EdgeWebDriver/issues/189#issuecomment-2689338112)
    # selenium.common.exceptions.SessionNotCreatedException: Message: client_session not created:
    # probably user data directory is already in use,
    # please specify a unique value for --user-data-dir argument, or don't use --user-data-dir
    edge_options.add_argument('--edge-skip-compat-layer-relaunch')
    # Allow pasting using Ctrl-V
    edge_options.add_experimental_option("prefs", {
        "profile.default_content_setting_values.clipboard": 1,
        "profile.content_settings.exceptions.clipboard": {"[*.],*": {"setting": 1}}
        # 1 = Allow explicitly across all domains
    })
    if manual_login:
        print(f'This script will now launch a browser window ({browser.name.title()}) to log in to Oracle.')
        print('Return to this screen when you have logged in.')
        input('Press ENTER to start browser, or Ctrl-C to exit: ')

    progress.suffix = 'Opening browser: ' + browser.name.title()
    progress.next(5)
    match browser:
        case Browser.firefox:
            if not manual_login:
                # use a specifically-created Selenium profile, where I've already logged in - no need to enter credentials again
                profile_dir = user_profile / 'AppData' / 'Roaming' / 'Mozilla' / 'Firefox' / 'Profiles'
                selenium_profile = next(profile_dir.glob('*.Selenium'))
                firefox_options.profile = webdriver.FirefoxProfile(selenium_profile)
            # in Ubuntu, Selenium can't locate Firefox - help it out (thanks Jools Wills)
            driver = Path('/snap/bin/geckodriver')
            service = webdriver.FirefoxService(
                executable_path=(driver if driver.is_file() else None)
            )
            web = webdriver.Firefox(options=firefox_options, service=service)
        case Browser.edge:
            os.environ["SE_DRIVER_MIRROR_URL"] = "https://msedgedriver.microsoft.com"  # temp fix for wrong URL
            web = webdriver.Edge(options=edge_options)
        case Browser.chrome:
            web = webdriver.Chrome(options=chrome_options)
        case Browser.safari:
            web = webdriver.Safari()  # untested
        case _:
            raise ValueError(f'Invalid browser {browser}')

    web.auth = ''
    if wired:  # language=regexp
        web.include_urls = ['.*oraclecloud.*']  # just capture requests to the Oracle server
        web.request_interceptor = partial(get_auth, web)

    web.implicitly_wait(10)  # add an automatic wait to the browser handling
    web.set_window_size(1920, 1080)  # make it big so all elements are displayed - maximize doesn't work for Edge
    if show_window == Visibility.MAXIMIZED:
        web.maximize_window()
    elif show_window == Visibility.MINIMIZED:
        web.minimize_window()
    elif show_window == Visibility.OFF_SCREEN:
        web.set_window_position(max([mon.x + mon.width for mon in screeninfo.get_monitors()]), 0)

    progress.next(5)
    progress.suffix = 'Logging in, target page: ' + ', '.join(links)
    web.get(url)  # go to the URL
    progress.suffix = 'Attempting UKRI login'
    for _ in range(10):  # try a few times
        progress.next()
        for login_button in web.find_elements(By.CLASS_NAME, 'oj-button-text'):
            if login_button.text == 'UKRI':
                login_button.click()
                break
        else:  # no login button found
            continue
        break

    # 'Pick an account' screen
    progress.suffix = 'Waiting for account screen'
    for _ in range(20):
        if web.current_url == url and (not wired or web.auth):  # already logged in!
            progress.goto(progress.max)
            progress.finish()
            return web
        progress.next()
        sleep(.25)
    # to get my name (needed if others using script!)
    # name = subprocess.check_output('net user "%USERNAME%" /domain | FIND /I "Full Name"', shell=True)
    # full_name = name.replace(b"Full Name", b"").strip().decode('utf-8')
    full_name = 'Shepherd, Ben'
    progress.suffix = 'Logging in as ' + full_name
    for cell in web.find_elements(By.CLASS_NAME, 'table-cell'):
        progress.next()
        if cell.text.startswith(full_name):
            cell.click()
            break
    if manual_login:
        for _ in range(40):
            progress.next()
            sleep(.25)  # wait for error messages to appear
        print('\nBrowser started.')
        input('Press ENTER after logging in to Oracle, or Ctrl-C to exit: ')

    if links not in apps:  # list of links rather than an app to open
        for link in links:
            web.find_element(By.LINK_TEXT, link).click()
    # if browser == Browser.edge:
    #     web.set_permissions('clipboard-read', 'denied')  # allow
    elif links == 'obi':  # open STFC Projects dashboard
        web.find_element(By.LINK_TEXT, 'STFC Projects - Transactions').click()
    progress.suffix = 'Opening target page: ' + ', '.join(links)
    for _ in range(8):
        progress.next()
        sleep(.25)
    progress.goto(progress.max)
    progress.finish()
    return web


def file_list(files: list):
    def wrapped(f):
        f.file_list = files
        return f

    return wrapped


@file_list([os.path.join(str(budget_folder), xls_file)
            for xls_file in ('OBI Staff Bookings.xls', 'OBI Finance Report.xls')])
def convert_obi_files():
    """Convert XLS files received from the automated OBI process to XLSX files."""
    pythoncom.CoInitialize()  # otherwise we get the "CoInitialize has not been called" error
    excel = win32.Dispatch('Excel.Application')
    excel.Visible = 0
    # done_any = False
    for file in convert_obi_files.file_list:
        path, filename = os.path.split(file)
        new_file = os.path.join(path, 'OBI processed', filename + 'x')  # i.e. .xlsx filename
        print(new_file)
        if os.path.exists(new_file):
            # if os.path.getmtime(new_file) > os.path.getmtime(file):
            #     continue
            os.remove(new_file)  # otherwise Excel's SaveAs method will prompt about overwriting
        wb = excel.Workbooks.Open(file)
        wb.SaveAs(new_file, FileFormat=51)  # .xlsx extension
        wb.Close()
        # done_any = True
    # excel.Application.Quit()
    # if done_any:
    # trigger a Power Automate flow to run an Office Script to tidy up the files
    # mkstemp(dir=os.path.join(budget_folder, 'pa_trigger'))
    return True


class Timecard:
    name: str
    week_beginning: date
    status: str
    total_hours: float
    id: int

    def __init__(self, name: str, week_beginning: date, status: str, total_hours: float, card_id: int = 0):
        self.name = name
        self.week_beginning = week_beginning
        self.status = status
        self.total_hours = total_hours
        self.id = card_id

    def __repr__(self):
        return f'Timecard({self.name}, {self.week_beginning.strftime("%d/%m/%Y")}, {self.status}, {self.total_hours})'

    def __eq__(self, other):
        return self.id == other.id


def get_all_timecards(web: WebDriver | None = None) -> list[Timecard]:
    if web is None:
        web = go_to_oracle_page('team_timecards')
    return get_team_cards(web, True) + get_team_cards(web, False)


def get_timecards_via_requests(auth: str, previous_cards: list[Timecard] | None = None) -> list[Timecard]:
    """Use requests to get previously-submitted time cards."""
    url = rest_urls['time_card_search'] + '/timeCardSearches'
    start = datetime.today() - timedelta(days=30)
    end = start + timedelta(days=90)
    mars = 'STFC - ASTeC Magnetics and Radiation Sources'
    search = {
        "searchFields": ['department'], "query": mars,
        "filters": [
            {"name": "TimePeriod", "rangeStart": start.strftime('%Y-%m-%d'), "rangeEnd": end.strftime('%Y-%m-%d')},
        ],
        "displayFields": ["PersonName", "TimePeriodStartDate", "StatusCode", "Exception", "ReportedHours",
                          'Department'],
        "offset": 0, 'limit': 500}
    response = requests.post(url, headers={'Authorization': auth}, json=search)
    response.raise_for_status()
    data = response.json()
    cards = [Timecard(card['personName'], datetime.fromisoformat(card['timePeriodStartDate']).date(),
                      card['statusCode'], card['reportedHours'], card['id'])
             for card in data['items'] if card.get('department', '') == mars]
    dates = sorted(set(card.week_beginning for card in cards))
    people = set(card.name for card in cards)
    print(*[d.strftime('%d/%m') for d in dates], '* = new card' if previous_cards else '', sep='\t')
    for name in people:
        print(*[(next((('%.0f' % card.total_hours) + ('*' if previous_cards and card not in previous_cards else ' ')
                       for card in cards
                       if card.name == name and card.week_beginning == date), '-')).rjust(5)
                for date in dates], name, sep='\t')
    return cards


def get_team_cards(web: WebDriver, mine: bool) -> list[Timecard]:
    web.get(apps[('my_timecards' if mine else 'team_timecards',)])
    sleep(10)
    # clear filters
    # next(button for button in web.find_elements(By.TAG_NAME, 'oj-c-button')
    #       if button.text.startswith('Clear')).click()
    # sleep(2)
    cells = web.find_elements(By.CLASS_NAME, 'oj-table-data-cell')
    offset = int(not mine)
    # 11 cells in each row for team, otherwise 10 for me
    cards = [Timecard(name='Ben Shepherd' if mine else cells[i].text,
                      week_beginning=datetime.strptime(cells[i + offset].text, '%d/%m/%Y').date(),
                      status=cells[i + 2 + offset].text, total_hours=float(cells[i + 6 + offset].text))
             for i in range(0, len(cells), 10 if mine else 11)]
    print(f'Got {len(cards)} cards, {mine=}')
    return cards


def key_lookup(auth, project: str, task: str = '') -> tuple[str | None, str | None]:
    """Given a project and task code, return their key values from Fusion.
    :param auth: authentication string from WebDriverWithAuth
    :param project: project code to search for
    :param task: task code to search for (optional)
    :return:
    """
    query = f'findByWord;SearchTerm={project},TcfId=300000012272551,UserType=LINE_MANAGER,PersonId=100000020417760,StartDate=2026-10-26,EndDate=2026-11-01,BindTcfId1=300000012272549,BindTcf1Value=300000117981407'
    url = f'{rest_urls["submit_team_card"]}/timeCardFieldValues?onlyData=true&offset=0&limit=25&finder=' + quote(query)
    response = requests.get(url, headers={'Authorization': auth})
    data = response.json()
    for item in data['items']:
        if item['DisplayValue'].startswith(project):
            # print(item['DisplayValue'])
            project_key = item['Code']
            break
    else:
        return None, None

    # search for a task code starting with 01 from project code STGA00243 (project key = 300000250508299)
    query = f'findByWord;SearchTerm={task},TcfId=300000012272555,UserType=LINE_MANAGER,PersonId=100000020417760,StartDate=2026-10-26,EndDate=2026-11-01,BindTcfId1=300000012272551,BindTcfId2=300000012272549,BindTcf1Value={project_key},BindTcf2Value=300000117981407'
    url = f'{rest_urls["submit_team_card"]}/timeCardFieldValues?onlyData=true&offset=0&limit=25&finder=' + quote(query)
    response = requests.get(url, headers={'Authorization': auth})
    data = response.json()
    for item in data['items']:
        if item['DisplayValue'].startswith(task):
            # print(item['DisplayValue'])
            task_key = item['Code']
            return project_key, task_key
    else:
        return project_key, None


if __name__ == '__main__':
    web = go_to_oracle_page('team_timecards', wired=True, show_window=Visibility.HIDDEN)
    # print(key_lookup(web.auth, 'STGA00243', '01'))
    cards = get_timecards_via_requests(web.auth)
    get_timecards_via_requests(web.auth, cards[:10])
    web.quit()
    # print(web.auth)
    # sleep(100)
    # web.quit()
    # convert_obi_files()
    # print(*get_all_timecards(), sep='\n')
