import os
import re
import subprocess
import sys
from datetime import date, datetime, timedelta
from enum import IntEnum
from math import ceil
from pathlib import Path
from time import sleep
from typing import Protocol, Callable

from govuk_bank_holidays.bank_holidays import BankHolidays
from progress.bar import IncrementalBar, Bar

from work_folders import docs_folder
from work_tools import floor_date, ceil_date

direct = sys.platform == 'win32'  # access Outlook directly on Windows
if direct:
    import pythoncom
    import pywintypes
    import win32com.client
import rpyc
from icalendar import Calendar

import otl
from work_folders import hr_info_folder, downloads_folder

verbose = False


def report(*args, **kwargs):
    if verbose:
        print(*args, **kwargs)


class DefaultFolders(IntEnum):
    """Specifies the folder type for a specified folder in Outlook."""
    deleted_items = 3
    """The Deleted Items folder."""

    outbox = 4
    """The Outbox folder."""

    sent_mail = 5
    """The Sent Mail folder."""

    inbox = 6
    """The Inbox folder."""

    calendar = 9
    """The Calendar folder."""

    contacts = 10
    """The Contacts folder."""

    journal = 11
    """The Journal folder."""

    notes = 12
    """The Notes folder."""

    tasks = 13
    """The Tasks folder."""

    drafts = 16
    """The Drafts folder."""

    all_public_folders = 18
    """The All Public Folders folder in the Exchange Public Folders store. Only available for an Exchange account."""

    conflicts = 19
    """The Conflicts folder (subfolder of the Sync Issues folder). Only available for an Exchange account."""

    sync_issues = 20
    """The Sync Issues folder. Only available for an Exchange account."""

    local_failures = 21
    """The Local Failures folder (subfolder of the Sync Issues folder). Only available for an Exchange account."""

    server_failures = 22
    """The Server Failures folder (subfolder of the Sync Issues folder). Only available for an Exchange account."""

    junk = 23
    """The Junk E-Mail folder."""

    rss_feeds = 25
    """The RSS Feeds folder."""

    to_do = 28
    """The To Do folder."""

    managed_email = 29
    """The top-level folder in the Managed Folders group. Only available for an Exchange account."""

    suggested_contacts = 30
    """The Suggested Contacts folder."""


class ResponseStatus(IntEnum):
    """Indicates the response to a meeting request."""
    # https://learn.microsoft.com/en-us/office/vba/api/outlook.olresponsestatus

    accepted = 3
    """Meeting accepted."""
    declined = 4
    """Meeting declined."""
    none = 0
    """The appointment is a simple appointment and does not require a response."""
    not_responded = 5
    """Recipient has not responded."""
    organized = 1
    """The AppointmentItem is on the Organizer's calendar or the recipient is the Organizer of the meeting."""
    tentative = 2
    """Meeting tentatively accepted."""


class AddressEntryUserTypeEnum(IntEnum):
    """Represents the type of user for the AddressEntry or object derived from AddressEntry."""

    exchange_agent = 3
    """An address entry that is an Exchange agent."""
    exchange_distribution_list = 1
    """An address entry that is an Exchange distribution list."""
    exchange_organization = 4
    """An address entry that is an Exchange organization."""
    exchange_public_folder = 2
    """An address entry that is an Exchange public folder."""
    exchange_remote_user = 5
    """An Exchange user that belongs to a different Exchange forest."""
    exchange_user = 0
    """An Exchange user that belongs to the same Exchange forest."""
    ldap = 20
    """An address entry that uses the Lightweight Directory Access Protocol (LDAP)."""
    other = 40
    """A custom or some other type of address entry such as FAX."""
    outlook_contact = 10
    """An address entry in an Outlook Contacts folder."""
    outlook_distribution_list = 11
    """An address entry that is an Outlook distribution list."""
    smtp = 30
    """An address entry that uses the Simple Mail Transfer Protocol (SMTP)."""


class ObjectClass(IntEnum):
    """Specifies constants that represent the different Microsoft Outlook object classes."""
    Account = 105
    """An Account object."""
    AccountRuleCondition = 135
    """An AccountRuleCondition object."""
    Accounts = 106
    """An Accounts object."""
    Action = 32
    """An Action object."""
    Actions = 33
    """An Actions object."""
    AddressEntries = 21
    """An AddressEntries object."""
    AddressEntry = 8
    """An AddressEntry object."""
    AddressList = 7
    """An AddressList object."""
    AddressLists = 20
    """An AddressLists object."""
    AddressRuleCondition = 170
    """An AddressRuleCondition object."""
    Application = 0
    """An Application object."""
    Appointment = 26
    """An AppointmentItem object."""
    AssignToCategoryRuleAction = 122
    """An AssignToCategoryRuleAction object."""
    Attachment = 5
    """An Attachment object."""
    Attachments = 18
    """An Attachments object."""
    AttachmentSelection = 169
    """An AttachmentSelection object."""
    AutoFormatRule = 147
    """An AutoFormatRule object."""
    AutoFormatRules = 148
    """An AutoFormatRules object."""
    CalendarModule = 159
    """A CalendarModule object."""
    CalendarSharing = 151
    """A CalendarSharing object."""
    Categories = 153
    """A Categories object."""
    Category = 152
    """A Category object."""
    CategoryRuleCondition = 130
    """A CategoryRuleCondition object."""
    ClassBusinessCardView = 168
    """A BusinessCardView object."""
    ClassCalendarView = 139
    """A CalendarView object."""
    ClassCardView = 138
    """A CardView object."""
    ClassIconView = 137
    """An IconView object."""
    ClassNavigationPane = 155
    """A NavigationPane object."""
    ClassPeopleView = 183
    """A PeopleView object."""
    ClassTableView = 136
    """A TableView object."""
    ClassTimeLineView = 140
    """A TimelineView object."""
    ClassTimeZone = 174
    """A TimeZone object."""
    ClassTimeZones = 175
    """A TimeZones object."""
    Column = 154
    """A Column object."""
    ColumnFormat = 149
    """A ColumnFormat object."""
    Columns = 150
    """A Columns object."""
    Conflict = 102
    """A Conflict object."""
    Conflicts = 103
    """A Conflicts object."""
    Contact = 40
    """A ContactItem object."""
    ContactsModule = 160
    """A ContactsModule object."""
    Conversation = 178
    """A Conversation object."""
    ConversationHeader = 182
    """A ConversationHeader object."""
    DistributionList = 69
    """An ExchangeDistributionList object."""
    Document = 41
    """A DocumentItem object."""
    Exception = 30
    """An Exception object."""
    Exceptions = 29
    """An Exceptions object."""
    ExchangeDistributionList = 111
    """An ExchangeDistributionList object."""
    ExchangeUser = 110
    """An ExchangeUser object."""
    Explorer = 34
    """An Explorer object."""
    Explorers = 60
    """An Explorers object."""
    Folder = 2
    """A Folder object."""
    Folders = 15
    """A Folders object."""
    FolderUserProperties = 172
    """A UserDefinedProperties object."""
    FolderUserProperty = 171
    """A UserDefinedProperty object."""
    FormDescription = 37
    """A FormDescription object."""
    FormNameRuleCondition = 131
    """A FormNameRuleCondition object."""
    FormRegion = 129
    """A FormRegion object."""
    FromRssFeedRuleCondition = 173
    """A FromRssFeedRuleCondition object."""
    FromRuleCondition = 132
    """A ToOrFromRuleCondition object."""
    ImportanceRuleCondition = 128
    """An ImportanceRuleCondition object."""
    Inspector = 35
    """An Inspector object."""
    Inspectors = 61
    """An Inspectors object."""
    ItemProperties = 98
    """An ItemProperties object."""
    ItemProperty = 99
    """An ItemProperty object."""
    Items = 16
    """An Items object."""
    Journal = 42
    """A JournalItem object."""
    JournalModule = 162
    """A JournalModule object."""
    Mail = 43
    """A MailItem object."""
    MailModule = 158
    """A MailModule object."""
    MarkAsTaskRuleAction = 124
    """A MarkAsTaskRuleAction object."""
    MeetingCancellation = 54
    """A MeetingItem object that is a meeting cancellation notice."""
    MeetingForwardNotification = 181
    """A MeetingItem object that is a notice about forwarding the meeting request."""
    MeetingRequest = 53
    """A MeetingItem object that is a meeting request."""
    MeetingResponseNegative = 55
    """A MeetingItem object that is a refusal of a meeting request."""
    MeetingResponsePositive = 56
    """A MeetingItem object that is an acceptance of a meeting request."""
    MeetingResponseTentative = 57
    """A MeetingItem object that is a tentative acceptance of a meeting request."""
    MoveOrCopyRuleAction = 118
    """A MoveOrCopyRuleAction object."""
    Namespace = 1
    """A NameSpace object."""
    NavigationFolder = 167
    """A NavigationFolder object."""
    NavigationFolders = 166
    """A NavigationFolders object."""
    NavigationGroup = 165
    """A NavigationGroup object."""
    NavigationGroups = 164
    """A NavigationGroups object."""
    NavigationModule = 157
    """A NavigationModule object."""
    NavigationModules = 156
    """A NavigationModules object."""
    NewItemAlertRuleAction = 125
    """A NewItemAlertRuleAction object."""
    Note = 44
    """A NoteItem object."""
    NotesModule = 163
    """A NotesModule object."""
    OrderField = 144
    """An OrderField object."""
    OrderFields = 145
    """An OrderFields object."""
    OutlookBarGroup = 66
    """An OutlookBarGroup object."""
    OutlookBarGroups = 65
    """An OutlookBarGroups object."""
    OutlookBarPane = 63
    """An OutlookBarPane object."""
    OutlookBarShortcut = 68
    """An OutlookBarShortcut object."""
    OutlookBarShortcuts = 67
    """An OutlookBarShortcuts object."""
    OutlookBarStorage = 64
    """An OutlookBarStorage object."""
    Outspace = 180
    """An AccountSelector object."""
    Pages = 36
    """A Pages object."""
    Panes = 62
    """A Panes object."""
    PlaySoundRuleAction = 123
    """A PlaySoundRuleAction object."""
    Post = 45
    """A PostItem object."""
    PropertyAccessor = 112
    """A PropertyAccessor object."""
    PropertyPages = 71
    """A PropertyPages object."""
    PropertyPageSite = 70
    """A PropertyPageSite object."""
    Recipient = 4
    """A Recipient object."""
    Recipients = 17
    """A Recipients object."""
    RecurrencePattern = 28
    """A RecurrencePattern object."""
    Reminder = 101
    """A Reminder object."""
    Reminders = 100
    """A Reminders object."""
    Remote = 47
    """A RemoteItem object."""
    Report = 46
    """A ReportItem object."""
    Results = 78
    """A Results object."""
    Row = 121
    """A Row object."""
    Rule = 115
    """A Rule object."""
    RuleAction = 117
    """A RuleAction object."""
    RuleActions = 116
    """A RuleActions object."""
    RuleCondition = 127
    """A RuleCondition object."""
    RuleConditions = 126
    """A RuleConditions object."""
    Rules = 114
    """A Rules object."""
    Search = 77
    """A Search object."""
    Selection = 74
    """A Selection object."""
    SelectNamesDialog = 109
    """A SelectNamesDialog object."""
    SenderInAddressListRuleCondition = 133
    """A SenderInAddressListRuleCondition object."""
    SendRuleAction = 119
    """A SendRuleAction object."""
    Sharing = 104
    """A SharingItem object."""
    SimpleItems = 179
    """A SimpleItems object."""
    SolutionsModule = 177
    """A SolutionsModule object."""
    StorageItem = 113
    """A StorageItem object."""
    Store = 107
    """A Store object."""
    Stores = 108
    """A Stores object."""
    SyncObject = 72
    """A SyncObject object."""
    SyncObjects = 73
    """A SyncObjects object."""
    Table = 120
    """A Table object."""
    Task = 48
    """A TaskItem object."""
    TaskRequest = 49
    """A TaskRequestItem object."""
    TaskRequestAccept = 51
    """A TaskRequestAcceptItem object."""
    TaskRequestDecline = 52
    """A TaskRequestDeclineItem object."""
    TaskRequestUpdate = 50
    """A TaskRequestUpdateItem object."""
    TasksModule = 161
    """A TasksModule object."""
    TextRuleCondition = 134
    """A TextRuleCondition object."""
    UserDefinedProperties = 172
    """A UserDefinedProperties object."""
    UserDefinedProperty = 171
    """A UserDefinedProperty object."""
    UserProperties = 38
    """A UserProperties object."""
    UserProperty = 39
    """A UserProperty object."""
    View = 80
    """A View object."""
    ViewField = 142
    """A ViewField object."""
    ViewFields = 141
    """A ViewFields object."""
    ViewFont = 146
    """A ViewFont object."""
    Views = 79
    """A Views object."""


class DisplayTypeEnum(IntEnum):
    """Describes the nature of the address."""
    agent = 3
    """Agent address."""
    dist_list = 1
    """Exchange distribution list."""
    forum = 2
    """Forum address."""
    organization = 4
    """Organization address."""
    private_dist_list = 5
    """Outlook private distribution list."""
    remote_user = 6
    """Remote user address."""
    user = 0
    """User address."""


class OutlookBaseObject(Protocol):
    """The basic class for all Outlook objects."""
    Application: OutlookApplication
    """An Application object that represents the parent Outlook application for the object."""
    Class: ObjectClass
    """The object's class."""
    Parent: object
    """The parent object of the specified object."""
    Session: NameSpace
    """Returns the NameSpace object for the current session."""


class NamedObject(OutlookBaseObject):
    """An Outlook object with a name."""
    Name: str
    """The display name for the object."""


class Collection(OutlookBaseObject, list):
    """An Outlook collection object."""
    Count: int
    """The count of objects in the specified collection."""

    def Item(self, index):
        """Returns an object from the collection."""


class AddressEntryType(NamedObject):
    """Represents a person, group, or public folder to which the messaging system can deliver messages."""
    Address: str
    """The email address."""
    AddressEntryUserType: AddressEntryUserTypeEnum
    """The user type."""
    DisplayType: DisplayTypeEnum
    """Describes the nature of the AddressEntry."""
    ID: str
    """The unique identifier for the object."""
    PropertyAccessor: object
    Type: object


class Recipient(NamedObject):
    """Represents a user or resource in Outlook, generally a mail or mobile message addressee."""
    # https://learn.microsoft.com/en-us/office/vba/api/outlook.recipient

    Address: str
    """The email address of the Recipient."""
    MeetingResponseStatus: ResponseStatus
    """The overall status of the response to the meeting request for the recipient."""
    AddressEntry: AddressEntryType
    """Returns the AddressEntry object corresponding to the resolved recipient.
    Accessing the AddressEntry property forces resolution of an unresolved recipient name. If the name cannot be resolved, an error is returned. If the recipient is resolved, the Resolved property is True."""
    AutoResponse: str
    """The text of an automatic response for a Recipient."""
    DisplayType: object
    EntryID: str
    """The unique Entry ID of the object."""
    Index: int
    """The position of the object within the collection."""
    PropertyAccessor: object
    Resolved: bool
    """Indicates True if the recipient has been validated against the Address Book."""
    Sendable: bool
    """Indicates whether a meeting request can be sent to the Recipient."""
    TrackingStatus: object
    TrackingStatusTime: object
    Type: int

    def Delete(self) -> None:
        """Deletes an object from the collection."""
        pass

    def FreeBusy(self, start: pywintypes.TimeType, min_per_char: int, complete_format: bool = False) -> str:
        """Returns free/busy information for the recipient.
        The default is to return a string representing one month of free/busy information compatible with the
        Microsoft Schedule+ Automation format (that is, the string contains one character for each MinPerChar minute,
        up to one month of information from the specified Start date).
        If the optional argument complete_format is omitted or False, then "free" is indicated by the character 0
        and all other states by the character 1.
        If CompleteFormat is True, then the same length string is returned as defined above,
        but the characters now correspond to the OlBusyStatus constants."""

    def Resolve(self) -> bool:
        """Attempts to resolve a Recipient object against the Address Book.
        Returns true if the object was resolved; otherwise, false."""


class Folder(NamedObject):
    """Represents an Outlook folder."""
    AddressBookName: str
    """The Address Book name for the Folder object representing a Contacts folder."""
    CurrentView: object
    CustomViewsOnly: object
    DefaultItemType: object
    DefaultMessageClass: object
    Description: object
    EntryID: object
    FolderPath: object
    Folders: object
    InAppFolderSyncObject: object
    IsSharePointFolder: object
    Items: Items
    """Returns an Items collection object as a collection of Outlook items in the specified folder."""
    PropertyAccessor: object
    ShowAsOutlookAB: object
    ShowItemCount: object
    Store: object
    StoreID: object
    UnReadItemCount: object
    UserDefinedProperties: object
    Views: object
    WebViewOn: object
    WebViewURL: object


class SyncObject(NamedObject):
    """Represents a Send/Receive group for a user.
    A Send/Receive group lets users configure different synchronization scenarios, selecting which folders and which filters apply."""

    def Start(self):
        """Begins synchronizing a user's folders using the specified Send/Receive group."""

    def Stop(self):
        """Immediately ends synchronizing a user's folders using the specified Send/Receive group."""


class SyncObjects(Collection):
    """Contains a set of SyncObject objects representing the Send/Receive groups for a user."""
    # https://learn.microsoft.com/en-us/office/vba/api/outlook.syncobjects
    AppFolders: SyncObject
    """The SyncObject object for application folders."""


class NameSpace(Protocol):
    """Represents an abstract root object for any data source."""
    SyncObjects: SyncObjects
    """Contains a set of SyncObject objects representing the Send/Receive groups for a user."""

    def GetDefaultFolder(self, folder_type: DefaultFolders) -> Folder:
        """Returns a Folder object that represents the default folder of the requested type for the current profile;
        for example, obtains the default Calendar folder for the user who is currently logged on."""

    def CreateRecipient(self, recipient_name: str) -> Recipient:
        """Creates a Recipient object."""

    def GetSharedDefaultFolder(self, recipient: Recipient, folder_type: DefaultFolders) -> Folder:
        """Returns a Folder object that represents the specified default folder for the specified user."""


class Reminder(OutlookBaseObject):
    """Represents an Outlook reminder."""

    IsVisible: bool
    """Determines if the reminder is currently visible."""

    Caption: str
    """The reminder title."""

    NextReminderDate: datetime
    """The next time the specified reminder will occur."""

    OriginalReminderDate: datetime
    """The original date and time that the specified reminder is set to occur."""

    def Dismiss(self):
        """Dismisses the current reminder. The Dismiss method will fail if there is no visible reminder."""

    def Snooze(self, SnoozeTime: int = 5):
        """Delays the reminder by a specified time. This method will fail if the current reminder is not active.
        :param SnoozeTime: The amount of time (in minutes) to delay the reminder. The default value is 5 minutes.
        """


class Reminders(Collection):
    """Contains a collection of all the Reminder objects in a Microsoft Outlook application
    that represent the reminders for all pending items."""

    def Item(self, index) -> Reminder:
        """Returns an object from the collection."""


class OutlookApplication(Protocol):
    """Represents the entire Microsoft Outlook application."""

    Reminders: Reminders
    """Returns a Reminders collection that represents all current reminders."""

    def GetNamespace(self, namespace_type: str) -> NameSpace:
        """Returns a NameSpace object of the specified type."""


class OlBusyStatus(IntEnum):
    """Indicates a user's availability."""

    busy = 2
    """The user is busy."""
    free = 0
    """The user is available."""
    out_of_office = 3
    """The user is out of office."""
    tentative = 1
    """The user has a tentative appointment scheduled."""
    working_elsewhere = 4
    """The user is working in a location away from the office."""


class AppointmentItem(Protocol):
    """Represents a meeting, a one-time appointment, or a recurring appointment or meeting in the Calendar folder."""
    # https://learn.microsoft.com/en-us/office/vba/api/outlook.appointmentitem

    Subject: str
    """The subject for the Outlook item."""
    Body: str
    """The clear-text body of the Outlook item."""
    AllDayEvent: bool
    """Returns True if the appointment is an all-day event (as opposed to a specified time)."""
    BusyStatus: OlBusyStatus
    """The busy status of the user for the appointment."""
    Start: pywintypes.TimeType
    """The starting date and time for the Outlook item."""
    StartUTC: pywintypes.TimeType
    """The start date and time of the appointment expressed in the Coordinated Universal Time (UTC) standard."""
    End: pywintypes.TimeType
    """The end date and time for the Outlook item."""
    EndUTC: pywintypes.TimeType
    """The end date and time of the appointment expressed in the Coordinated Universal Time (UTC) standard."""
    Duration: int
    """Duration in minutes."""
    Recipients: list[Recipient]
    """All the recipients for the Outlook item."""
    RequiredAttendees: str
    """A semicolon-delimited String of required attendee names for the meeting appointment."""
    OptionalAttendees: str
    """A semicolon-delimited String of optional attendee names for the meeting appointment."""
    Location: str
    """The specific office location (for example, Building 1 Room 1 or Suite 123) for the appointment."""
    ReminderSet: bool
    """Indicates whether a reminder has been set for the appointment."""
    ReminderMinutesBeforeStart: int
    """The number of minutes before the start of the appointment when the reminder should occur."""
    MeetingStatus: int
    """The status of the meeting (e.g., non-meeting, meeting, meeting request, meeting cancellation)."""
    Importance: int
    """The importance level of the appointment (e.g., low, normal, high)."""
    Sensitivity: int
    """The sensitivity level of the appointment (e.g., normal, personal, private, confidential)."""
    Categories: str
    """The categories assigned to the appointment."""
    Class: ObjectClass
    """Constant indicating the object's class."""
    CreationTime: pywintypes.TimeType
    """The creation time of the appointment."""
    LastModificationTime: pywintypes.TimeType
    """The last modification time of the appointment."""
    RecurrenceState: int
    """The recurrence state of the appointment."""
    ResponseRequested: bool
    """Indicates whether a response is requested for the appointment."""
    SendUsingAccount: str
    """The account used to send the appointment."""
    StartInStartTimeZone: datetime
    """The start time in the start time zone."""
    EndInEndTimeZone: datetime
    """The end time in the end time zone."""
    IsRecurring: bool
    """Indicates whether the appointment is recurring."""
    MeetingWorkspaceURL: str
    """The URL of the meeting workspace."""

    Actions: object
    Application: object
    Attachments: Collection
    AutoResolvedWinner: object
    BillingInformation: object
    Companies: object
    Conflicts: object
    ConversationID: object
    ConversationIndex: object
    ConversationTopic: object
    DownloadState: object
    EndTimeZone: object
    EntryID: object
    ForceUpdateToAllAttendees: object
    FormDescription: object
    GetInspector: object
    GlobalAppointmentID: object
    InternetCodepage: object
    IsConflict: object
    ItemProperties: object
    MarkForDownload: object
    MessageClass: object
    Mileage: object
    NoAging: object
    Organizer: object
    OutlookInternalVersion: object
    OutlookVersion: object
    Parent: object
    PropertyAccessor: object
    ReminderOverrideDefault: object
    ReminderPlaySound: object
    ReminderSoundFile: object
    ReplyTime: object
    Resources: object
    ResponseStatus: object
    RTFBody: object
    Saved: object
    Session: object
    Size: object
    StartTimeZone: object
    UnRead: object
    UserProperties: object

    def Save(self) -> None:
        """Saves the appointment item."""

    def Delete(self) -> None:
        """Deletes the appointment item."""

    def Send(self) -> None:
        """Sends the appointment item."""

    def Display(self) -> None:
        """Displays the appointment item."""

    def Close(self) -> None:
        """Closes the appointment item."""

    def ForwardAsVcal(self) -> object:
        """Forwards the AppointmentItem as a vCal; virtual calendar item."""


class Items(Collection, list[AppointmentItem]):
    """Contains a collection of Outlook item objects in a folder."""
    IncludeRecurrences: bool
    """True if the Items collection should include recurrence patterns."""

    def Sort(self, property_string: str, descending: bool = False):
        """Sorts the collection of items by the specified property.
        The index for the collection is reset to 1 upon completion of this method."""

    def Restrict(self, filter: str) -> Items:
        """Applies a filter to the Items collection, returning a new collection containing
        all of the items from the original that match the filter."""


class SyncState(IntEnum):
    sync_started = 1
    """Synchronization started."""
    sync_stopped = 0
    """Synchronization stopped."""


class SyncObjectEventHandler:
    name: str = ''
    """The name of the sync object."""
    syncing: bool = False
    """True if the object is currently syncing, otherwise False."""
    description: str = ''
    """A description of the current state of the sync process."""
    value: int = 0
    """The current value of the synchronization process (such as the number of items synchronized)."""
    max_value: int = 0
    """The maximum that `value` can reach."""
    sync_start_callback: Callable[[str], None] | None = None
    sync_end_callback: Callable[[str], None] | None = None
    progress_callback: Callable[[str, SyncState, str, int, int], None] | None = None
    error_callback: Callable[[str, int, str], None] | None = None

    def set_name(self, name: str) -> None:
        """Set the name of the object being synced."""
        self.name = name

    def set_callbacks(self,
                      sync_start_callback: Callable[[str], None] | None = None,
                      sync_end_callback: Callable[[str], None] | None = None,
                      progress_callback: Callable[[str, SyncState, str, int, int], None] | None = None,
                      error_callback: Callable[[str, int, str], None] | None = None,
                      ):
        """Specify a function to be called when a given event is raised."""
        self.sync_start_callback = sync_start_callback
        self.sync_end_callback = sync_end_callback
        self.progress_callback = progress_callback
        self.error_callback = error_callback

    def OnSyncStart(self) -> None:
        """Event handler for the start of the sync process."""
        report(f"{self.name}: sync started")
        self.syncing = True
        if self.sync_start_callback:
            self.sync_start_callback(self.name)

    def OnSyncEnd(self) -> None:
        """Event handler for the end of the sync process."""
        report(f"{self.name}: sync completed")
        self.syncing = False
        if self.sync_end_callback:
            self.sync_end_callback(self.name)

    def OnProgress(self, state: SyncState, description: str, value: int, max_value: int) -> None:
        """Occurs periodically while Outlook is synchronizing a user's folders using the specified Send/Receive group.
        :param state: A value that identifies the current state of the synchronization process.
        :param description: A textual description of the current state of the synchronization process.
        :param value: Specifies the current value of the synchronization process (such as the number of items synchronized).
        :param max_value: The maximum that `value` can reach. The ratio of `value` to `max_value` represents the percent complete of the synchronization process.
        """
        report(f"{self.name}: synced {value} of {max_value}, {SyncState(state).name}, {description}")
        self.syncing = state == SyncState.sync_started
        self.description = description
        self.value = value
        self.max_value = max_value
        if self.progress_callback:
            self.progress_callback(self.name, state, description, value, max_value)

    def OnError(self, code: int, description: str) -> None:
        """Occurs when Outlook encounters an error while synchronizing a user's folders using the specified Send/Receive group.
        :param code: A unique value that identifies the error.
        :param description: A textual description of the error.
        """
        print(f'{self.name}: error occurred, {code=}, {description=}')
        self.syncing = False
        if self.error_callback:
            self.error_callback(self.name, code, description)


def perform_sync(sync_start_callback: Callable[[str], None] | None = None,
                 sync_end_callback: Callable[[str], None] | None = None,
                 progress_callback: Callable[[str, SyncState, str, int, int], None] | None = None,
                 error_callback: Callable[[str, int, str], None] | None = None,
                 ) -> list[SyncObjectEventHandler] | None:
    """Carries out a sync of all the SyncObjects in Outlook's MAPI namespace.
    If a sync_end_callback is provided, the function will return immediately and sync will continue in the background.
    Otherwise, this function blocks until sync is completed.
    Supply other callbacks to be notified of sync start, progress and errors."""
    namespace = get_outlook().GetNamespace('MAPI')
    namespace.GetDefaultFolder(DefaultFolders.calendar).InAppFolderSyncObject = True
    namespace.GetDefaultFolder(DefaultFolders.inbox).InAppFolderSyncObject = False
    sync_object = namespace.SyncObjects.AppFolders
    event_handlers: list[SyncObjectEventHandler] = []
    sync_object_events: SyncObjectEventHandler = win32com.client.WithEvents(sync_object, SyncObjectEventHandler)
    event_handlers.append(sync_object_events)
    sync_object_events.set_name(sync_object.Name)
    sync_object_events.set_callbacks(
        sync_end_callback=sync_end_callback,
        sync_start_callback=sync_start_callback,
        progress_callback=progress_callback,
        error_callback=error_callback
    )
    sync_object.Start()
    if sync_end_callback:
        return event_handlers
    while any(handler.syncing for handler in event_handlers):
        # for _ in range(300):  # wait 30s
        #     print([handler.syncing for handler in event_handlers])
        pythoncom.PumpWaitingMessages()
        sleep(0.1)
    return None


date_spec = datetime | date | float | int
"""A date/datetime or relative days from today."""


def get_appointments_in_range(start: date_spec = 0.0,
                              end: date_spec = 30.0,
                              user: str = 'me',
                              extra_restriction: str = '') -> Items:
    """Get a list of appointments in the given range. start and end are relative days from today, or datetimes.
    user is 'me' or an email address. extra_restriction is another restriction to limit the number of results.
    See https://learn.microsoft.com/en-us/office/vba/api/outlook.items.restrict."""
    if not direct:
        connection = rpyc.connect('ddast0025', port=18862)
        return connection.root.get_appointments_in_range(start, end, user, extra_restriction)
    today = date.today()
    from_date = today + timedelta(days=start) if isinstance(start, (int, float)) else start - timedelta(days=1)
    to_date = today + timedelta(days=end) if isinstance(end, (int, float)) else end
    date_filter = f"[Start] >= '{datetime_text(from_date)}' AND [Start] <= '{datetime_text(to_date)}'"
    if extra_restriction:
        date_filter += f' AND ({extra_restriction})'
    report(date_filter)
    return get_appointments(date_filter, user=user)


def get_appointments(restriction: str, sort_order: str = 'Start', user: str = 'me') -> Items:
    """Get a list of calendar appointments with the given Outlook filter."""
    calendar = get_calendar(user)
    appointments = calendar.Items
    appointments.Sort(f"[{sort_order}]")
    appointments.IncludeRecurrences = True
    return appointments.Restrict(restriction)


def get_calendar(user: str = 'me') -> Folder:
    """Return the calendar folder for a given user. If none supplied, default to my calendar."""
    namespace = get_outlook().GetNamespace('MAPI')
    if user == 'me':
        return namespace.GetDefaultFolder(DefaultFolders.calendar)
    recipient = namespace.CreateRecipient(user)
    if not recipient.Resolve():
        raise RuntimeError(f'User "{user}" not found.')
    return namespace.GetSharedDefaultFolder(recipient, DefaultFolders.calendar)


def get_outlook() -> OutlookApplication:
    """Return a reference to the Outlook application."""
    pythoncom.CoInitialize()  # try to combat the "CoInitialize has not been called" error
    application: OutlookApplication = win32com.client.Dispatch('Outlook.Application')
    return application


def get_meeting_time(event: AppointmentItem, get_end: bool = False) -> datetime:
    """Return the start or end time of the meeting (in UTC) as a Python datetime."""
    meeting_time = event.EndUTC if get_end else event.StartUTC
    return datetime.fromtimestamp(meeting_time.timestamp())


def happening_now(event: AppointmentItem, hours_ahead: float = 0.5, bar: Bar | None = None) -> bool:
    """Return True if an event is currently happening or is due to start in the next half-hour."""
    if bar:
        bar.next()
    try:
        report(event.Start)
        start_time = get_meeting_time(event)
        end_time = get_meeting_time(event, get_end=True)
        buffer = timedelta(hours=hours_ahead)
        return start_time - buffer <= datetime.now() <= end_time + buffer
    except (OSError, pywintypes.com_error):  # appointments with weird dates!
        return False


def get_current_events(user: str = 'me', hours_ahead: float = 0.5,
                       min_count: int = 0, remote: bool = False) -> list[AppointmentItem]:
    """Return a list of current events from Outlook, sorted by subject.
    :param user: email address of user to fetch events for, or 'me' for my own events
    :param hours_ahead: how many hours ahead to look
    :param min_count: look for at least this many events. If fewer are returned, run a sync and wait until there are
    at least this many. If a negative value is supplied, wait for this many more than is returned by the first call.
    :param remote: use rpyc to call the function on desktop machine instead.
    :return: a sorted list of Outlook events.
    """
    if remote:
        connection = rpyc.connect('ddast0025', port=18862)
        return connection.root.get_current_events(user, hours_ahead, min_count)
    i = 0
    syncing = False
    start = 0
    while i < 60 or syncing:  # try for a minute or so
        appointments = get_appointments_in_range(start, 1 + hours_ahead / 24, user=user)
        count = 0
        for _ in appointments:  # hack to count them since we can't enumerate a Restrict object
            count += 1
        with IncrementalBar('Finding current events', max=count) as bar:
            current_events = list(filter(lambda event: happening_now(event, hours_ahead, bar), appointments))
        if min_count < 0:
            min_count = len(current_events) - min_count
        if min_count:
            print(f'Looking for at least {min_count} events. Found {len(current_events)}')
        if len(current_events) >= min_count:
            break
        if i == 0:
            event_handlers = perform_sync(sync_end_callback=lambda x: None)
        sleep(1)
        syncing = any(handler.syncing for handler in event_handlers)
        i += 1
        start = max(start - 1, -7)  # look further back, up to a week (for week-long events)
    else:
        print(f'Failed to find at least {min_count} events')
    # Sort by start time then subject, so we have a predictable order for events to be returned
    return sorted(current_events, key=lambda event: f'{event.StartUTC} {event.Subject}')


def datetime_text(advance_time: datetime) -> str:
    return advance_time.strftime('%#d/%#m/%Y %H:%M')


def is_my_all_day_event(event: AppointmentItem) -> bool:
    """Check whether a given Outlook event is the user's own all day event."""
    return event.AllDayEvent and len(event.Recipients) <= 1  # not sent by someone else


def is_out_of_office(event: AppointmentItem) -> bool:
    """Check whether a given Outlook event is an out-of-office booking."""
    return is_my_all_day_event(event) and event.BusyStatus == OlBusyStatus.out_of_office


def is_annual_leave(event: AppointmentItem) -> bool:
    """Check whether a given Outlook event is an annual leave booking."""
    report(event.Start, event.Subject, end='')
    # must be a meeting organised by the user, or a simple appointment - leave isn't organised by someone else
    if event.ResponseStatus not in (ResponseStatus.organized, ResponseStatus.none):
        report(' ❌ not organised')
        return False
    if event.Subject.strip().lower().endswith('annual leave'):  # something called "Annual Leave" or "XXX Annual Leave"
        report(' ✔️ Annual Leave')
        return True
    # Doesn't seem to be a reliable indicator! e.g. Matt doesn't mark as OoO
    # if not is_out_of_office(event):
    #     report(' ❌ not OoO')
    #     return False
    # e.g. "ARB AL" or "A/L" or "AL - out of office" but not "INTERNAL"
    is_al = event.Subject == 'Off' or re.search(r'\bA/?L\b', event.Subject)
    report(' ✔️' if is_al else ' ❌')
    return is_al


def is_wfh(event: AppointmentItem) -> bool:
    """Check whether a given Outlook event is a work from home day."""
    return all([is_my_all_day_event(event),
                event.BusyStatus == OlBusyStatus.working_elsewhere,
                re.search(r'\bWork(ing)? from home$', event.Subject) or re.search(r'\bWFH$', event.Subject)])


def get_away_dates(start: date_spec = -30, end: date_spec = 90,
                   user: str = 'me', look_for: Callable = is_out_of_office) -> set[datetime]:
    """Return a set of the days in the given range that the user is away from the office.
    The look_for parameter can be:
     - is_my_all_day_event: look for any all day event with only the user as an attendee
     - is_out_of_office (default): as above, but set to out of office
     - is_annual_leave: as above, but subject is "Annual Leave" or "AL"
     - is_wfh: set to out of office, and subject is "Work(ing) from home" or "WFH"
     """
    # If we leave in recurring appointments, it takes a lot longer. Off dates aren't usually recurring
    appointments_in_range = get_appointments_in_range(start, end, user=user, extra_restriction='[IsRecurring] = False')
    count = 0
    try:
        for _ in appointments_in_range:  # hack to count them since we can't enumerate a Restrict object
            count += 1
    except pywintypes.com_error:
        print(f"Warning: couldn't fetch away dates for {user}")
        return set()
    report(count)
    away_list = []
    bar = IncrementalBar(f'Fetching away dates for {user}', max=count, suffix='%(index)d/%(max)d | %(eta)ss')
    for event in appointments_in_range:
        if not verbose:
            bar.next()
        if look_for(event):
            away_list.append(get_date_list(
                # Remove time zone info, and set times to midnight, for easy comparison with e.g. Oracle data
                event.Start.replace(tzinfo=None, hour=0, minute=0, second=0),
                event.End.replace(tzinfo=None, hour=0, minute=0, second=0)
                # Need to subtract a day here
                # since the end time of an all-day event is 00:00 on the next day
                - timedelta(days=1 if event.AllDayEvent else 0)))
    print('')  # next line
    return to_set(away_list)


def get_date_list(start: date,
                  end: date | None = None,
                  count: int = 0) -> list[date]:
    """Return a list of business dates (i.e. Mon-Fri) in a given date range, inclusive.
    Specify count instead of end to return a fixed number of dates."""
    if end is None and count == 0:  # neither optional argument specified - assume one day
        count = 1
    date_list = []
    while True:
        weekday = start.weekday()
        if weekday < 5:  # Mon-Fri
            date_list.append(start)
            if 0 < count == len(date_list):
                break
        start += timedelta(days=1)
        if end and start > end:
            break
    return date_list


def to_set(date_lists: list[list]) -> set:
    """Convert a list of date lists to a flat set."""
    return set(sum(date_lists, []))


def list_meetings():
    event_list = get_appointments_in_range(start=date(2022, 4, 1), end=date(2023, 3, 31))
    for event in event_list:
        print(event.Duration, event.AllDayEvent, event.Subject, OlBusyStatus(event.BusyStatus), sep='\t')
    print(len(event_list))


def get_dl_ral_holidays(year: int = datetime.now().year, whole_days: bool = True,
                        clean_titles: bool = True) -> dict[date | datetime, tuple[str, float]]:
    """Fetch a list of holiday dates for DL/RAL. Fetches ICS file from STFC HR info folder (synced via OneDrive).
    To set up, go to https://ukri.sharepoint.com/sites/thesource-stfc/Shared%20Documents/Forms/AllItems.aspx?id=%2Fsites%2Fthesource%2Dstfc%2FShared%20Documents%2FHR
    and click Sync.
    Returns a dict where the keys are dates and each value is a tuple with the leave type
    (Public Holiday, Privilege Day) and the hours taken (which will always be 7.4).
    If whole_days is True, aggregates two half-day entries into one whole day.
    If clean_titles is True, converts Privilege Day and Compensating Leave to Privilege Day,
    and everything else to Bank Holiday."""
    # e.g. DL_RAL_Site_Holidays_2025.ics
    ics_files = list(hr_info_folder.glob('*.ics'))
    if filename := next((f for f in ics_files if f.stem.startswith('DL_RAL') and f.stem.endswith(str(year))), ''):
        calendar = Calendar.from_ical(filename.read_text(encoding='utf-8'))
    else:
        print(*ics_files, sep='\n')
        print(f'get_dl_ral_holidays: no ICS file found for {year}. Defaulting to UK bank holiday list.')
        return {bh['date']: ('Bank Holiday', otl.hours_per_day)
                for bh in BankHolidays().get_holidays(division=BankHolidays.ENGLAND_AND_WALES)
                if bh['date'].year == year}

    # Mostly these are date values. HOWEVER, sometimes we get two events as two half-days. Let's deal with that.
    return_dict = {}
    hours = {}
    part_day_name = {}
    for event in calendar.walk('VEVENT'):
        start = event.decoded('dtstart')
        end = event.decoded('dtend')
        title = event.get('summary')
        if isinstance(start, datetime):  # more specific than date, test first
            start = start.replace(tzinfo=None)  # make naive for easy comparison
            end = end.replace(tzinfo=None)  # make naive for easy comparison
            report('part day', start, end)
            if whole_days:
                hour = start.replace(minute=0, second=0)
                # Create set of hours covered by this event, and add it to the hours dict
                # which will contain e.g. {2025-11-14: {0, 1, 2, ... 10, 11, 12}}
                while hour < end:
                    hours.setdefault(start.date(), set()).add(hour)
                    hour += timedelta(hours=1)
                # Keep track of event titles for each half-day
                part_day_name.setdefault(start.date(), set()).add(title)
            else:  # just add the datetime to the dict as-is
                if match := re.findall(r'\(([\d\.]+)\)', title):  # e.g. "Privilege Day (0.5)"
                    day_fraction = float(match[0])
                else:
                    day_fraction = (end - start) / timedelta(days=1)  # less reliable, e.g. appt from 1200-2300
                return_dict[start] = (title, day_fraction * otl.hours_per_day)
        elif isinstance(start, date):
            key = start if whole_days else datetime(start.year, start.month, start.day)
            return_dict[key] = (title, otl.hours_per_day)

    if whole_days:
        for day, hour_set in hours.items():
            # print(sorted(list(h.hour for h in hour_set)), sep='\n')
            if sorted(h.hour for h in hour_set) == list(range(24)):
                # print('added', day)
                title = ', '.join(part_day_name[day])
                return_dict[day] = (title, otl.hours_per_day)

    if clean_titles:
        for day, (title, hrs) in return_dict.items():
            if 'Privilege Day' in title:
                title = 'Privilege Day'
            elif 'Compensating Leave' in title:
                title = 'Compensating Leave'
            else:
                title = 'Bank Holiday'
            return_dict[day] = (title, hrs)

    return return_dict


def clear_reminders():
    """Clear all the pending Outlook reminders."""
    # New approach: just dismiss reminder window!
    autohotkey = Path(os.environ['ProgramFiles']) / 'AutoHotKey' / 'AutoHotKeyU64.exe'
    subprocess.Popen([autohotkey, docs_folder / 'Scripts' / "dismiss_reminders.ahk"])


def inspect_events():
    """Find today's events for a given user. Show the description for a given event."""
    os.system('title 🗓️ Inspect events')
    user_list = ['ThomsonRoom', 'WaltonRoom', 'ChadwickRoom', 'BarklaRoom', 'BoardRmDL', 'DLCR1']
    while True:
        print('')
        for i, user in enumerate(user_list):
            print(f'{i}. {user}')
        answer = input('Choose a room or enter user name [0]: ')
        if answer.isdigit():
            user = user_list[min(int(answer), len(user_list) - 1)]
        elif answer == '':
            user = user_list[0]
        else:
            user = answer
            user_list.append(user)
        user += '@stfc.ac.uk'
        events = get_appointments_in_range(0, 1, user)
        if events.Count == 0:
            print('No events found')
            continue
        print('')
        for i, event in enumerate(events):
            print(f'{i}. {event.Start.strftime("%H:%M")}-{event.End.strftime("%H:%M")} {event.Subject}')
        answer = input('Choose an event or press ENTER to return to user choice: ')
        if answer.isdigit():
            answer = min(int(answer), i)
        else:
            continue
        print(events[answer].Body)
        attachments = events[answer].Attachments
        if not len(attachments):
            continue
        for i, attachment in enumerate(attachments):
            print(f'{i}. {attachment.FileName}')
        answer = input('Choose an attachment to open or press ENTER to return to user choice: ')
        if not answer.isdigit():
            continue
        answer = min(int(answer), i)
        filename = downloads_folder / attachments[answer].FileName
        attachments[i].SaveAsFile(filename)
        os.startfile(filename)


def find_free_times(user: str = 'me') -> set[datetime]:
    """Find free half-hour slots between 09:00 and 17:00 today for the given user."""
    now = datetime.now()
    if datetime(now.year, now.month, now.day) in get_away_dates(end=1, user=user):  # in case of a multi-day AL booking
        return set()
    day_start = max(datetime(now.year, now.month, now.day, 9, 0), ceil_date(now, minutes=30))
    day_end = datetime(now.year, now.month, now.day, 17, 0)
    free_times = {day_start + timedelta(minutes=30) * i
                  for i in range(round((day_end - day_start) / timedelta(minutes=30)))}
    for event in get_appointments_in_range(0, 1, user=user):
        # print(event.Subject, event.Start.strftime("%H:%M"), event.End.strftime("%H:%M"))
        if event.BusyStatus == OlBusyStatus.free:
            continue
        start_rounded = floor_date(event.Start.replace(tzinfo=None), minutes=30)
        free_times -= {start_rounded + i * timedelta(minutes=30) for i in range(ceil(event.Duration / 30))}
    return free_times


class OutlookService(rpyc.Service):
    def on_connect(self, conn):
        # code that runs when a connection is created
        # (to init the service, if needed)
        pass

    def on_disconnect(self, conn):
        # code that runs after the connection has already closed
        # (to finalize the service, if needed)
        pass

    def exposed_get_current_events(self, user: str = 'me',
                                   hours_ahead: float = 0.5, min_count: int = 0) -> list[AppointmentItem]:
        return get_current_events(user, hours_ahead, min_count)

    def exposed_get_appointments_in_range(self, start: date_spec = 0.0,
                                          end: date_spec = 30.0,
                                          user: str = 'me',
                                          extra_restriction: str = '') -> Items:
        return get_appointments_in_range(start, end, user, extra_restriction)


if __name__ == '__main__':
    if len(sys.argv) > 1 and sys.argv[1] == 'inspect_events':
        inspect_events()
    else:
        # change THIS BIT for testing!
        verbose = True
        # print(*sorted(list(get_dl_ral_holidays())), sep='\n')
        # print(*get_away_dates(end=1, user='thomas.smith2@stfc.ac.uk'), sep='\n')
        # clear_reminders()
        # events = get_current_events(min_count=-1)
        # print(len(events))
        # print(*[event.Subject for event in events], sep='\n')
        # get_outlook()
        # inspect_events()
        holidays = get_dl_ral_holidays(2027, whole_days=False)
        print(*('\t'.join((date.strftime('%d/%m/%Y'), '%.1f' % hours, description))
                for date, (description, hours) in sorted(holidays.items())), sep='\n')
        # print(*sorted(find_free_times()), sep='\n')
