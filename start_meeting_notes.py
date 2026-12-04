import asyncio
import os
import re
import subprocess
import sys
from pathlib import Path
from time import sleep
from typing import Iterator

try:
    import pyvda  # virtual desktops
except ImportError:  # not available everywhere
    pyvda = None
import outlook
from work_folders import docs_folder, sharepoint_folder, user_profile

sys.path.append(str(user_profile / 'GitHub' / 'SaveLiveCaptions' / 'src'))
from function.texthook import hook as save_captions


def folder_match(name: str, test_against: str) -> bool:
    """String comparison, case-insensitive when the name argument is >3 characters long."""
    # Add optional 's' to end of keyword - sometimes the folder contains a plural of a name
    search = re.search(fr'\b{re.escape(name)}s?\b', test_against, re.IGNORECASE if len(name) > 3 else 0)
    return search is not None


def create_note_file() -> None:
    """Prompt for a current meeting and start a note file."""
    if meeting := target_meeting():  # only continue if there's a valid meeting found
        start_notes(meeting)


def start_notes(meeting: outlook.AppointmentItem) -> None:
    """Start a file for notes relating to the given meeting. Find a relevant folder in the user's Documents folder,
     searching first the subject then the body of the meeting for a folder name. Use Other if none found.
     Don't use the Zoom folder (this is often found in the meeting body).
     The file is in Markdown format, with the meeting title, date and attendees filled in at the top."""
    notes_folder = go_to_folder(meeting)
    print(notes_folder)

    # special case for SCU weekly meeting
    if meeting.Subject == "SCU meeting":
        open_file(notes_folder / 'Helical' / 'Helical SCU Project Log.docx')
        return

    start_time = outlook.get_meeting_time(meeting)
    subject = meeting.Subject.strip()  # remove leading and trailing spaces
    bad_chars = str.maketrans({char: ' ' for char in '*?/\\<>:|"'})  # can't use these in filenames
    file_stem = f'{start_time.strftime("%Y-%m-%d")} {subject.translate(bad_chars)}'
    filename = notes_folder / f'{file_stem}.md'
    if not filename.exists() or filename.stat().st_size == 0:
        # Haven't created file yet: open it and put in title, date, attendees, agenda
        filename.write_text(notes_text(meeting), encoding='utf-8')

    if pyvda:  # switch to meetings desktop if possible
        for desktop in pyvda.get_virtual_desktops():
            if desktop.name == '🤝 Meetings':
                desktop.go()
                break
    open_file(filename)  # open the file in the associated program
    if outlook.direct:
        outlook.clear_reminders()
        # Kill this process - otherwise get 'hanging prompt' issue while notes window is open
        # os.kill(os.getpid(), signal.SIGTERM)

    asyncio.run(start_live_captions(notes_folder / f'{file_stem}.captions.txt'))


async def async_input(prompt: str = "") -> str:
    """Runs standard blocking input() in a separate thread."""
    return await asyncio.to_thread(input, prompt)


async def start_live_captions(caption_filename: Path) -> None:
    """Start the Windows live caption generator, and record the captions to a file."""
    os.system(os.path.join(os.environ['WinDir'], 'system32', 'LiveCaptions.exe'))
    # start captions recorder
    close_event = asyncio.Event()
    asyncio.create_task(save_captions(str(caption_filename), close_event))
    await async_input("Recording captions. Press ENTER to stop.\n")
    close_event.set()
    print('Finishing up...')
    sleep(10)


def open_file(filename: Path) -> None:
    """Platform-independent version of os.startfile. Opens a file in the OS's default program."""
    command = ['cmd', '/c', 'start', "", str(filename)] if sys.platform == 'win32' else ["xdg-open", str(filename)]
    subprocess.Popen(command)


def notes_text(meeting: outlook.AppointmentItem) -> str:
    """Return text starting off the notes file for the given meeting.
    Consists of: meeting title, date and attendees filled in at the top. Adds the meeting body text."""
    # Hierarchy of responses: (we want to list attendees from the top)
    priority = [
        outlook.ResponseStatus.organized,
        outlook.ResponseStatus.accepted,
        outlook.ResponseStatus.tentative,
        outlook.ResponseStatus.none,
        outlook.ResponseStatus.not_responded,
        outlook.ResponseStatus.declined
    ]
    response = {recipient.Name: outlook.ResponseStatus(recipient.MeetingResponseStatus)
                for recipient in meeting.Recipients}
    attendees = filter(None, '; '.join([meeting.RequiredAttendees, meeting.OptionalAttendees]).split('; '))
    attendees = sorted(attendees, key=lambda r: priority.index(response[r]))
    people_list = ', '.join(format_name(person_name, response[person_name]) for person_name in attendees)
    meeting_date = outlook.get_meeting_time(meeting).strftime("%#d/%#m/%Y")  # no leading zeros
    subtitle = f'*{meeting_date}' + (f'. {people_list}*' if people_list else '*')  # subtitle in *bold*
    description = clean_body(meeting.Body)
    subject = meeting.Subject.strip()
    if match := re.search(r'https://[\w.]+/event/\d+', meeting.Body):  # Indico link: look for an agenda
        url = match[0]
        agenda = ical_to_markdown(url)
        return f'# [{subject}]({url})\n\n{subtitle}\n\n{description}\n\n{agenda}\n\n'
    else:
        return f'# {subject}\n\n{subtitle}\n\n{description}\n\n'


def clean_body(description: str) -> str:
    """Strip out Teams and Zoom joining instructions from meeting body, and generally improve formatting."""
    description = description.replace('o   ', '  * ')  # second-level lists
    description = description.replace('\r\n', '\n')  # CRLF -> LF
    description = description.replace('\n\n', '\n')  # double-spaced paragraphs
    # snip out Zoom joining instructions
    start = description.find(' <http://zoom.us')  # begins with this
    if start >= 0:
        # last bit is "Skype on a SurfaceHub" link, only one with @lync in it - or sometimes SIP: xxxx@zoomcrc.com
        end = max(description.rfind('@lync.zoom.us>') + 14,
                  description.rfind('@zoomcrc.com') + 12)
        # end = description.find('\n', end)  # end of line
        if end >= 0:
            description = (description[:start] + description[end:]).strip()
    # snip out Teams joining instructions
    horizontal_line = '_' * 80
    start = description.find(f'{horizontal_line}\nMicrosoft Teams Need help?')
    if start >= 0:
        end = description.rfind(horizontal_line) + 80
        if end >= 0:
            description = (description[:start] + description[end:]).strip()
    # print(description)
    return description


def target_meeting(min_count: int = 1, hours_ahead: float = 12) -> outlook.AppointmentItem:
    """Look for the current meeting in the calendar. Prompt the user to choose one,
    with options to refresh the list or look further ahead in the future."""
    if sys.platform == 'win32':
        os.system('title 📓 Start meeting notes')
    else:
        os.system('echo "\\e]2;📓 Start meeting notes\a"')
    time_format = "%a %d/%m %H:%M" if hours_ahead > 12 else "%H:%M"
    current_events = outlook.get_current_events(hours_ahead=hours_ahead, min_count=min_count,
                                                remote=not outlook.direct)  # run remotely if not on Windows
    unfiltered_count = len(current_events)
    current_events = filter(lambda ev: not outlook.is_wfh(ev), current_events)
    current_events = filter(lambda ev: ev.Subject != 'ASTeC/CI Coffee', current_events)

    # put all the declined meetings at the end of the list
    current_events = sorted(current_events, key=lambda ev: ev.Subject.startswith('Declined: '))
    meeting_count = len(current_events)
    print('')
    for i, event in enumerate(current_events):
        print(f'{i:2d}. {event.Start.strftime(time_format)} {event.Subject}')
    print(f'{meeting_count:2d}. Look for more now...')
    print(f'{meeting_count + 1:2d}. Further ahead...')
    i = min(int(input('Choose meeting for note file [0]: ') or 0), meeting_count + 1)
    if i < meeting_count:  # valid meeting
        return current_events[i]
    # one of last two selected: get more now, or look further ahead
    elif i == meeting_count:
        return target_meeting(unfiltered_count + 1, hours_ahead)
    else:
        return target_meeting(hours_ahead=hours_ahead + 24 * 7)  # look ahead to next week


def walk(top: Path, max_depth: int) -> Iterator[tuple[Path, list[Path]]]:
    """Pared-down version of os.walk that just lists folders and is limited to a given max depth."""
    # https://stackoverflow.com/questions/35315873/travel-directory-tree-with-limited-recursion-depth
    dirs = list(top.glob('*/'))
    yield top, dirs
    if max_depth > 1:
        for name in dirs:
            yield from walk(name, max_depth - 1)


def find_folder_from_text(top_folder: Path, text: str) -> Path:
    """Choose an appropriate folder based on some text. Traverse the first-level folders, then the second level."""
    for path, folders in walk(top_folder, 2):
        if is_banned(path.name):
            continue
        for folder in folders:
            if is_banned(folder.name):
                continue
            if folder_match(folder.name, text):
                return folder
    return ''


def find_subject_folder(folder: Path, text: str) -> Path | None:
    """Find a folder which names the specific text provided."""
    for file in folder.glob('meeting_subjects.txt'):
        subjects = file.read_text().splitlines()
        if text in subjects:
            return file.parent
    return None


def is_banned(name: str) -> bool:
    """Test banned state of folders. Folders are banned for the following reasons:
    - Name is Zoom, Other, or Old work - don't put notes in those
    - Name is lowercase only
    - Name is 2 characters or fewer"""
    return name in ('Zoom', 'Other', 'Old work') or name.lower() == name or len(name) <= 2


def go_to_folder(meeting: outlook.AppointmentItem) -> Path:
    """Pick a folder in which to place the meeting notes, looking at the subject and the body."""
    folder = find_subject_folder(docs_folder, meeting.Subject) or \
             find_subject_folder(sharepoint_folder, meeting.Subject) or \
             find_folder_from_text(docs_folder, meeting.Subject) or \
             find_folder_from_text(docs_folder, meeting.Body) or \
             docs_folder / 'Other'
    return folder


def format_name(person_name: str, response: outlook.ResponseStatus) -> str:
    """Convert display name to more readable Firstname Surname format. Works with Surname, Firstname (ORG,DEPT,GROUP)
    or firstname.surname@company.com."""
    # match "Surname, Firstname (ORG,DEPT,GROUP)" - last bit in brackets is optional
    if match := re.match(r'(.+?), ([^ ]+)( \(.+?,.+?,.+?\))?', person_name):
        return_value = f'{match[2]} {match[1]}'  # Firstname Surname
    elif '@' in person_name:  # email address
        name, _ = person_name.split('@')
        return_value = name.title().replace('.', ' ')
    else:
        # title case, but preserve upper case words
        return_value = ' '.join([word if word.isupper() else word.title() for word in person_name.split()])
        return_value = return_value.replace(' - UKRI', '')
    if response == outlook.ResponseStatus.declined:
        return f'~~{return_value}~~'  # strikethrough when the attendee declined
    elif response in (outlook.ResponseStatus.organized, outlook.ResponseStatus.accepted):
        return f'**{return_value}**'  # bold when they organised or accepted
    else:
        return return_value


def ical_to_markdown(url: str) -> str:
    """Given an Indico event URL, return a Markdown agenda."""
    import requests
    from icalendar import Calendar
    # url = 'https://indico.desy.de/event/35655/event.ics?scope=contribution'
    if not url.endswith('/'):
        url += '/'
    # Some Indico versions use ?scope=contribution instead - use both!
    ical = f'{url}event.ics?detail=contributions&scope=contribution'
    print(ical)
    try:
        event = Calendar.from_ical(requests.get(ical).text)
    except ValueError:
        return ''
    prefix = 'Speakers: '
    # Build an agenda
    agenda = ''
    for component in sorted(event.walk('VEVENT'), key=lambda c: c.decoded('dtstart')):
        agenda += f"## [{component.get('summary')}]({component.get('url')})\n"
        # print(component.get("description", ''))
        description = component.get("description", '').splitlines()
        speakers = description[0]
        abstract = description[2] if len(description) > 2 else ''
        if speakers.startswith(prefix):
            agenda += f'*{speakers[len(prefix):]}*\n'
        if abstract:
            agenda += abstract + '\n'
    return agenda


if __name__ == '__main__':
    # for meeting in outlook.get_appointments_in_range(-30, 30):
    #     print(meeting.Subject, go_to_folder(meeting), sep='; ')
    # create_note_file()
    asyncio.run(start_live_captions(user_profile / 'Downloads' / 'test.txt'))