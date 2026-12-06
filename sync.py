"""
Outlook -> shared iCloud calendar "evening" sync.

Copies every Outlook event that starts at/after the cutoff (default 5:00 PM)
or runs past it, into an existing shared iCloud calendar (title + time only).
Edits and cancellations in Outlook are mirrored. Events the script did not
create are never touched (it only manages events whose UID starts with
UID_PREFIX).

Source options (env SOURCE):
  ics   - Outlook "published calendar" ICS link (no Microsoft app setup)
  graph - Microsoft Graph with an Entra app registration (faster, more setup)

All configuration comes from environment variables (GitHub Actions secrets).
"""

from __future__ import annotations

import hashlib
import os
import sys
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta, timezone
from zoneinfo import ZoneInfo

import requests

UID_PREFIX = "mdt-evening-sync-"


def env(name: str, default: str | None = None, required: bool = False) -> str:
    val = os.environ.get(name, default)
    if required and not val:
        sys.exit(f"Missing required setting: {name}")
    return val or ""


LOCAL_TZ = ZoneInfo(env("LOCAL_TZ", "America/Phoenix"))
CUTOFF = time.fromisoformat(env("CUTOFF_TIME", "17:00"))
DAYS_BACK = int(env("DAYS_BACK", "1"))
DAYS_AHEAD = int(env("DAYS_AHEAD", "60"))
INCLUDE_ALL_DAY = env("INCLUDE_ALL_DAY", "false").lower() == "true"
SKIP_PRIVATE = env("SKIP_PRIVATE", "false").lower() == "true"
DRY_RUN = env("DRY_RUN", "false").lower() == "true"


@dataclass(frozen=True)
class Item:
    key: str          # stable source identifier
    title: str
    start: datetime   # tz-aware
    end: datetime     # tz-aware

    @property
    def uid(self) -> str:
        return UID_PREFIX + hashlib.sha1(self.key.encode()).hexdigest()[:24]


# ---------------------------------------------------------------- rule ----

def qualifies(start: datetime, end: datetime) -> bool:
    """Starts at/after cutoff, or carries past cutoff on its start day."""
    s = start.astimezone(LOCAL_TZ)
    e = end.astimezone(LOCAL_TZ)
    cutoff_dt = datetime.combine(s.date(), CUTOFF, tzinfo=LOCAL_TZ)
    return s.time() >= CUTOFF or e > cutoff_dt


def all_day_bounds(d_start: date, d_end: date) -> tuple[datetime, datetime]:
    return (datetime.combine(d_start, time(0), tzinfo=LOCAL_TZ),
            datetime.combine(d_end, time(0), tzinfo=LOCAL_TZ))


# -------------------------------------------------------------- sources ---

def _as_aware(v) -> tuple[datetime, bool]:
    """Return (datetime, is_all_day) from an icalendar date/datetime."""
    if isinstance(v, datetime):
        return (v if v.tzinfo else v.replace(tzinfo=LOCAL_TZ)), False
    return datetime.combine(v, time(0), tzinfo=LOCAL_TZ), True


def items_from_ics_text(text: str, win_start: datetime, win_end: datetime) -> list[Item]:
    import icalendar
    import recurring_ical_events

    cal = icalendar.Calendar.from_ical(text)
    out: list[Item] = []
    for ev in recurring_ical_events.of(cal).between(win_start, win_end):
        if str(ev.get("STATUS", "")).upper() == "CANCELLED":
            continue
        if SKIP_PRIVATE and str(ev.get("CLASS", "")).upper() in ("PRIVATE", "CONFIDENTIAL"):
            continue
        start, all_day = _as_aware(ev.decoded("DTSTART"))
        if "DTEND" in ev:
            end, _ = _as_aware(ev.decoded("DTEND"))
        elif "DURATION" in ev:
            end = start + ev.decoded("DURATION")
        else:
            end = start + (timedelta(days=1) if all_day else timedelta(0))
        if all_day and not INCLUDE_ALL_DAY:
            continue
        if not all_day and not qualifies(start, end):
            continue
        key = f"{ev.get('UID')}|{start.astimezone(timezone.utc).isoformat()}"
        out.append(Item(key, str(ev.get("SUMMARY", "(No title)")), start, end))
    return out


def items_from_ics(win_start: datetime, win_end: datetime) -> list[Item]:
    url = env("OUTLOOK_ICS_URL", required=True)
    r = requests.get(url, timeout=60, headers={"Cache-Control": "no-cache"})
    r.raise_for_status()
    return items_from_ics_text(r.text, win_start, win_end)


def _graph_token() -> str:
    tenant = env("GRAPH_TENANT_ID", required=True)
    r = requests.post(
        f"https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token",
        data={
            "client_id": env("GRAPH_CLIENT_ID", required=True),
            "client_secret": env("GRAPH_CLIENT_SECRET", required=True),
            "scope": "https://graph.microsoft.com/.default",
            "grant_type": "client_credentials",
        },
        timeout=30,
    )
    r.raise_for_status()
    return r.json()["access_token"]


def _graph_dt(obj: dict) -> datetime:
    # With Prefer: outlook.timezone="UTC", values look like 2026-12-04T00:30:00.0000000
    return datetime.fromisoformat(obj["dateTime"][:19]).replace(tzinfo=timezone.utc)


def items_from_graph(win_start: datetime, win_end: datetime) -> list[Item]:
    user = env("GRAPH_USER", required=True)
    headers = {"Authorization": f"Bearer {_graph_token()}",
               "Prefer": 'outlook.timezone="UTC"'}
    url = f"https://graph.microsoft.com/v1.0/users/{user}/calendarView"
    params = {
        "startDateTime": win_start.astimezone(timezone.utc).isoformat(),
        "endDateTime": win_end.astimezone(timezone.utc).isoformat(),
        "$select": "subject,start,end,isAllDay,isCancelled,iCalUId,responseStatus,sensitivity",
        "$top": "200",
    }
    out: list[Item] = []
    while url:
        r = requests.get(url, headers=headers, params=params, timeout=60)
        r.raise_for_status()
        data = r.json()
        for ev in data.get("value", []):
            if ev.get("isCancelled"):
                continue
            if (ev.get("responseStatus") or {}).get("response") == "declined":
                continue
            if SKIP_PRIVATE and ev.get("sensitivity") in ("private", "confidential"):
                continue
            if ev.get("isAllDay"):
                if not INCLUDE_ALL_DAY:
                    continue
                s = datetime.fromisoformat(ev["start"]["dateTime"][:10]).date()
                e = datetime.fromisoformat(ev["end"]["dateTime"][:10]).date()
                start, end = all_day_bounds(s, e)
            else:
                start, end = _graph_dt(ev["start"]), _graph_dt(ev["end"])
                if not qualifies(start, end):
                    continue
            out.append(Item(ev["iCalUId"], ev.get("subject") or "(No title)", start, end))
        url = data.get("@odata.nextLink")
        params = None
    return out


# ---------------------------------------------------------------- iCloud --

def build_ics(item: Item) -> str:
    import icalendar

    cal = icalendar.Calendar()
    cal.add("PRODID", "-//MDT//evening-sync//EN")
    cal.add("VERSION", "2.0")
    ev = icalendar.Event()
    ev.add("UID", item.uid)
    ev.add("SUMMARY", item.title)
    ev.add("DTSTART", item.start.astimezone(timezone.utc))
    ev.add("DTEND", item.end.astimezone(timezone.utc))
    ev.add("DTSTAMP", datetime.now(timezone.utc))
    cal.add_component(ev)
    return cal.to_ical().decode()


def fingerprint(title: str, start: datetime, end: datetime) -> tuple:
    return (title, start.astimezone(timezone.utc), end.astimezone(timezone.utc))


def existing_managed(calendar, win_start: datetime, win_end: datetime) -> dict:
    """UID -> (fingerprint, caldav object) for events this script created."""
    import icalendar

    found = {}
    for obj in calendar.search(start=win_start, end=win_end, event=True, expand=False):
        try:
            cal = icalendar.Calendar.from_ical(obj.data)
        except Exception:
            continue
        for ev in cal.walk("VEVENT"):
            uid = str(ev.get("UID", ""))
            if not uid.startswith(UID_PREFIX):
                continue
            s, _ = _as_aware(ev.decoded("DTSTART"))
            e, _ = _as_aware(ev.decoded("DTEND")) if "DTEND" in ev else (s, False)
            found[uid] = (fingerprint(str(ev.get("SUMMARY", "")), s, e), obj)
    return found


def reconcile(desired: list[Item], existing: dict) -> tuple[list[Item], list[str]]:
    """Return (items to create/update, UIDs to delete). Pure function for testing."""
    want = {i.uid: i for i in desired}
    upserts = [i for uid, i in want.items()
               if uid not in existing or existing[uid][0] != fingerprint(i.title, i.start, i.end)]
    deletes = [uid for uid in existing if uid not in want]
    return upserts, deletes


def open_icloud_calendar():
    import caldav

    client = caldav.DAVClient(
        url="https://caldav.icloud.com/",
        username=env("ICLOUD_USERNAME", required=True),
        password=env("ICLOUD_APP_PASSWORD", required=True),
    )
    name = env("ICLOUD_CALENDAR_NAME", required=True).strip().lower()
    pinned = env("ICLOUD_CALENDAR_ID").strip()  # optional: the ID segment of the calendar URL
    cals = client.principal().calendars()

    def display(c) -> str:
        try:
            return (c.get_display_name() or "").strip()
        except Exception:
            return ""

    def components(c) -> list:
        try:
            return list(c.get_supported_components())
        except Exception:
            return []

    candidates = []
    for c in cals:
        if pinned and pinned in str(c.url):
            print(f"Using pinned calendar {c.url}")
            return c
        if display(c).lower() == name:
            comps = components(c)
            print(f"  match '{display(c)}' supports {comps or 'unknown'}: {c.url}")
            candidates.append((c, comps))

    # Same-named Reminders lists (VTODO only) cannot hold events, so skip them.
    event_cals = [c for c, comps in candidates if "VEVENT" in comps] or \
                 [c for c, comps in candidates if not comps]
    if event_cals:
        if len(event_cals) > 1:
            print("  More than one calendar has this name; using the first. "
                  "Set ICLOUD_CALENDAR_ID to choose another.")
        print(f"Using calendar {event_cals[0].url}")
        return event_cals[0]
    if candidates:
        sys.exit(f"'{name}' matched only Reminders lists, not a calendar.")
    sys.exit(f"iCloud calendar '{name}' not found. Available: {[display(c) for c in cals]}")


# ------------------------------------------------------------------ main --

def main() -> None:
    now = datetime.now(LOCAL_TZ)
    win_start = datetime.combine(now.date() - timedelta(days=DAYS_BACK), time(0), tzinfo=LOCAL_TZ)
    win_end = datetime.combine(now.date() + timedelta(days=DAYS_AHEAD), time(0), tzinfo=LOCAL_TZ)

    source = env("SOURCE", "ics").lower()
    desired = items_from_graph(win_start, win_end) if source == "graph" else items_from_ics(win_start, win_end)
    print(f"Outlook: {len(desired)} qualifying events between {win_start:%m/%d} and {win_end:%m/%d}")

    calendar = open_icloud_calendar()
    existing = existing_managed(calendar, win_start, win_end)
    upserts, deletes = reconcile(desired, existing)
    print(f"iCloud: {len(existing)} synced events present; {len(upserts)} to add/update, {len(deletes)} to remove")

    for item in upserts:
        print(f"  {'(dry run) ' if DRY_RUN else ''}upsert: {item.start.astimezone(LOCAL_TZ):%a %m/%d %I:%M %p} {item.title}")
        if DRY_RUN:
            continue
        if item.uid in existing:  # update in place
            obj = existing[item.uid][1]
            obj.data = build_ics(item)
            obj.save()
        else:
            calendar.save_event(build_ics(item))
    for uid in deletes:
        print(f"  {'(dry run) ' if DRY_RUN else ''}remove: {uid}")
        if not DRY_RUN:
            existing[uid][1].delete()


if __name__ == "__main__":
    main()
