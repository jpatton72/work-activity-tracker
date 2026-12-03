"""
fake_outlook.py — a tiny stand-in for the Outlook COM object model, just big
enough to drive dashboard.OutlookReader in tests on any OS.

Mirrors the COM behaviours the reader depends on:
  * collections are 1-indexed (Count / Item(i)) and walkable via GetFirst/GetNext
  * Items.Sort(field, descending) and calendar Items.Restrict("[Start] < '…' AND [End] > '…'")
  * Exchange users have X500 Address values; SMTP comes from GetExchangeUser()
  * PropertyAccessor.GetProperty raises for properties that aren't present
"""

import datetime as dt
import re

import dashboard as D


class ComError(Exception):
    pass


class Coll:
    def __init__(self, items=None):
        self._items = list(items or [])
        self._pos = 0
        self.IncludeRecurrences = False

    @property
    def Count(self):
        return len(self._items)

    def Item(self, i):
        return self._items[i - 1]

    def GetFirst(self):
        self._pos = 0
        return self.GetNext()

    def GetNext(self):
        if self._pos >= len(self._items):
            return None
        self._pos += 1
        return self._items[self._pos - 1]

    def Sort(self, field, descending=False):
        attr = field.strip("[]")
        self._items.sort(key=lambda x: getattr(x, attr), reverse=bool(descending))

    def Restrict(self, flt):
        dates = re.findall(r"'([^']+)'", flt)
        end = dt.datetime.strptime(dates[0], "%m/%d/%Y %I:%M %p")
        start = dt.datetime.strptime(dates[1], "%m/%d/%Y %I:%M %p")
        out = []
        for it in self._items:
            for occ in (it.occurrences() if self.IncludeRecurrences else [it]):
                if occ.Start < end and occ.End > start:
                    out.append(occ)
        out.sort(key=lambda x: x.Start)
        return Coll(out)


class PropAccessor:
    def __init__(self, props=None):
        self.props = props or {}

    def GetProperty(self, name):
        if name in self.props:
            return self.props[name]
        raise ComError("property not found")


class ExUser:
    def __init__(self, smtp):
        self.PrimarySmtpAddress = smtp


class AddressEntry:
    def __init__(self, name, smtp, exchange=True, user_type=0):
        self.Name = name
        self.Type = "EX" if exchange else "SMTP"
        self.Address = (f"/o=ExchangeLabs/ou=Exchange/cn=Recipients/cn={name.replace(' ', '').lower()}"
                        if exchange else smtp)
        self.AddressEntryUserType = user_type
        self._smtp = smtp
        self.PropertyAccessor = PropAccessor()

    def GetExchangeUser(self):
        return ExUser(self._smtp) if self.Type == "EX" and self.AddressEntryUserType != 1 else None

    def GetExchangeDistributionList(self):
        return ExUser(self._smtp) if self.AddressEntryUserType == 1 else None


class Recipient:
    def __init__(self, ae, rtype, smtp_prop=False):
        self.Name = ae.Name
        self.Address = ae.Address
        self.Type = rtype
        self.AddressEntry = ae
        # Some recipient rows carry PR_SMTP_ADDRESS directly, some don't.
        self.PropertyAccessor = PropAccessor({D.PR_SMTP_ADDRESS: ae._smtp} if smtp_prop else {})


_eid = [0]


def _next_id():
    _eid[0] += 1
    return f"EID{_eid[0]:05d}"


class Mail:
    Class = D.OL_CLASS_MAIL

    def __init__(self, when, subject, sender_ae, to=(), cc=(), conv="", body="",
                 headers="", message_class="IPM.Note", extra_recipients=0, attachments=()):
        self.EntryID = _next_id()
        self.SentOn = when
        self.ReceivedTime = when
        self.LastModificationTime = when
        self.Subject = subject
        self.ConversationID = conv
        self.MessageClass = message_class
        self.Body = body
        self.SenderName = sender_ae.Name
        self.SenderEmailType = sender_ae.Type
        self.SenderEmailAddress = sender_ae.Address
        self.Sender = sender_ae
        props = {D.PR_MESSAGE_ID: f"<{self.EntryID}@fake.example>"}
        if headers:
            props[D.PR_HEADERS] = headers
        if sender_ae.Type == "SMTP":
            props[D.PR_SENDER_SMTP] = sender_ae._smtp
        self.PropertyAccessor = PropAccessor(props)
        recips = [Recipient(a, D.OL_TO, i % 2 == 0) for i, a in enumerate(to)]
        recips += [Recipient(a, D.OL_CC) for a in cc]
        for i in range(extra_recipients):
            recips.append(Recipient(AddressEntry(f"Person {i}", f"p{i}@bigco.com", False), D.OL_TO))
        self.Recipients = Coll(recips)
        self.Attachments = Coll([Attachment(n, d) for n, d in attachments])


class Appt:
    Class = D.OL_CLASS_APPOINTMENT

    def __init__(self, start, minutes, subject, organizer_ae, required=(), optional=(),
                 body="", status=1, response=3, all_day=False, weekly=0, location=""):
        self.EntryID = _next_id()
        self.GlobalAppointmentID = "GID-" + self.EntryID
        self.Start = start
        self.End = start + dt.timedelta(minutes=minutes)
        self.LastModificationTime = start - dt.timedelta(days=30)
        self.Subject = subject
        self.Location = location
        self.Organizer = organizer_ae.Name
        self._org = organizer_ae
        self.Body = body
        self.MeetingStatus = status
        self.ResponseStatus = response
        self.AllDayEvent = all_day
        self._weekly = weekly
        recips = [Recipient(a, D.OL_REQUIRED) for a in required]
        recips += [Recipient(a, D.OL_OPTIONAL) for a in optional]
        self.Recipients = Coll(recips)

    def GetOrganizer(self):
        return self._org

    def occurrences(self):
        if not self._weekly:
            return [self]
        occ = []
        for w in range(self._weekly):
            o = Appt.__new__(Appt)
            o.__dict__.update(self.__dict__)
            o.Start = self.Start + dt.timedelta(weeks=w)
            o.End = self.End + dt.timedelta(weeks=w)
            occ.append(o)
        return occ


class Attachment:
    """olByValue attachment; SaveAsFile writes its bytes like Outlook does."""
    Type = 1

    def __init__(self, filename, data):
        self.FileName = filename
        self._data = data if isinstance(data, bytes) else data.encode("utf-8")
        self.Size = len(self._data)

    def SaveAsFile(self, path):
        with open(path, "wb") as f:
            f.write(self._data)


class Folder:
    def __init__(self, name, items=(), subfolders=(), item_type=0):
        self.Name = name
        self.EntryID = _next_id()
        self._items = list(items)
        self.Folders = Coll(subfolders)
        self.DefaultItemType = item_type
        self.Parent = None
        for f in subfolders:
            f.Parent = self

    @property
    def Items(self):           # COM hands back a fresh collection each time
        return Coll(self._items)


class Account:
    def __init__(self, smtp):
        self.SmtpAddress = smtp


class CurrentUser:
    def __init__(self, ae):
        self.Name = ae.Name
        self.Address = ae.Address
        self.AddressEntry = ae


class Namespace:
    def __init__(self, me_ae, inbox, sent, calendar, top_level=()):
        # The mailbox root holds the Inbox, Sent Items and any top-level folders.
        root = Folder("Mailbox", subfolders=[inbox, sent, calendar] + list(top_level))
        self.Root = root
        self.CurrentUser = CurrentUser(me_ae)
        self.Accounts = Coll([Account(me_ae._smtp)])
        self._folders = {D.OL_FOLDER_INBOX: inbox, D.OL_FOLDER_SENT: sent,
                         D.OL_FOLDER_CALENDAR: calendar}

    def GetDefaultFolder(self, n):
        return self._folders[n]


def reader_factory(ns):
    """An OutlookReader subclass wired to a fake namespace (no win32com)."""
    class FakeReader(D.OutlookReader):
        def connect(self):
            self.ns = ns

        def close(self):
            pass
    return FakeReader
