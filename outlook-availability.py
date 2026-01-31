#!/usr/bin/env python3
"""
Outlook Availability Finder
Scans your Outlook calendar and copies available time slots to clipboard.
"""

import subprocess
import json
from datetime import datetime, timedelta
from typing import List, Tuple
import argparse

def run_applescript(script: str) -> str:
    """Run AppleScript and return output."""
    result = subprocess.run(
        ["osascript", "-e", script],
        capture_output=True,
        text=True
    )
    if result.returncode != 0:
        raise RuntimeError(f"AppleScript error: {result.stderr}")
    return result.stdout.strip()

def get_outlook_events(start_date: datetime, end_date: datetime) -> List[dict]:
    """Fetch calendar events from Outlook using AppleScript, including recurring event occurrences."""

    # Calculate days from today for AppleScript
    today = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    days_from_today_start = (start_date.replace(hour=0, minute=0, second=0, microsecond=0) - today).days
    days_from_today_end = (end_date.replace(hour=0, minute=0, second=0, microsecond=0) - today).days

    # First, get non-recurring events in the date range (only from primary calendar)
    applescript_regular = f'''
    set outputList to {{}}
    set today to current date
    set time of today to 0
    set startDate to today + ({days_from_today_start} * days)
    set endDate to today + ({days_from_today_end} * days)

    tell application "Microsoft Outlook"
        -- Find the primary calendar ID
        set primaryCalId to 0
        set allCals to every calendar
        repeat with cal in allCals
            if name of cal is "Calendar" then
                set testEvents to every calendar event of cal
                if (count of testEvents) > 0 then
                    set primaryCalId to id of cal
                    exit repeat
                end if
            end if
        end repeat

        set calendarEvents to every calendar event whose start time >= startDate and start time < endDate
        repeat with evt in calendarEvents
            -- Only include events from primary calendar
            set evtCalId to id of calendar of evt
            if evtCalId is primaryCalId then
                set evtStart to start time of evt
                set evtEnd to end time of evt
                set evtSubject to subject of evt
                set evtFreeStatus to free busy status of evt

                -- Format: subject|start|end|status
                set evtStartStr to (year of evtStart as string) & "-" & my padNum(month of evtStart as integer) & "-" & my padNum(day of evtStart) & " " & my padNum(hours of evtStart) & ":" & my padNum(minutes of evtStart)
                set evtEndStr to (year of evtEnd as string) & "-" & my padNum(month of evtEnd as integer) & "-" & my padNum(day of evtEnd) & " " & my padNum(hours of evtEnd) & ":" & my padNum(minutes of evtEnd)

                set end of outputList to evtSubject & "|" & evtStartStr & "|" & evtEndStr & "|" & (evtFreeStatus as string)
            end if
        end repeat
    end tell

    set AppleScript's text item delimiters to linefeed
    return outputList as text

    on padNum(n)
        if n < 10 then
            return "0" & (n as string)
        else
            return n as string
        end if
    end padNum
    '''

    # Get recurring events with their recurrence info (only from primary calendar)
    applescript_recurring = '''
    set outputList to {}

    tell application "Microsoft Outlook"
        -- Find the primary calendar (the one named "Calendar" that contains actual events)
        set primaryCalId to 0
        set allCals to every calendar
        repeat with cal in allCals
            if name of cal is "Calendar" then
                set calEvents to every calendar event of cal whose is recurring is true
                if (count of calEvents) > 0 then
                    set primaryCalId to id of cal
                    exit repeat
                end if
            end if
        end repeat

        set recurringEvents to every calendar event whose is recurring is true
        repeat with evt in recurringEvents
            -- Only include events from primary calendar
            set evtCalId to id of calendar of evt
            if evtCalId is not primaryCalId then
                -- Skip events from shared calendars
            else
            set evtStart to start time of evt
            set evtEnd to end time of evt
            set evtSubject to subject of evt
            set evtFreeStatus to free busy status of evt
            set evtDuration to (evtEnd - evtStart)

            -- Get recurrence info
            try
                set recur to recurrence of evt
                set recurType to recurrence type of recur as string
                try
                    set recurInterval to occurrence interval of recur
                on error
                    set recurInterval to 1
                end try
                try
                    set recurEndRec to end date of recur
                    set recurEndDate to data of recurEndRec
                    set recurEndStr to (year of recurEndDate as string) & "-" & my padNum(month of recurEndDate as integer) & "-" & my padNum(day of recurEndDate)
                on error
                    set recurEndStr to "none"
                end try
                try
                    set recurDaysRec to days of week of recur
                    set daysList to ""
                    if monday of recurDaysRec then set daysList to daysList & "monday,"
                    if tuesday of recurDaysRec then set daysList to daysList & "tuesday,"
                    if wednesday of recurDaysRec then set daysList to daysList & "wednesday,"
                    if thursday of recurDaysRec then set daysList to daysList & "thursday,"
                    if friday of recurDaysRec then set daysList to daysList & "friday,"
                    if saturday of recurDaysRec then set daysList to daysList & "saturday,"
                    if sunday of recurDaysRec then set daysList to daysList & "sunday,"
                    set recurDays to daysList
                on error
                    set recurDays to "none"
                end try
            on error
                set recurType to "unknown"
                set recurInterval to 1
                set recurEndStr to "none"
                set recurDays to "none"
            end try

            -- Format: subject|start|end|status|duration_seconds|recur_type|interval|end_date|days_of_week
            set evtStartStr to (year of evtStart as string) & "-" & my padNum(month of evtStart as integer) & "-" & my padNum(day of evtStart) & " " & my padNum(hours of evtStart) & ":" & my padNum(minutes of evtStart)
            set evtEndStr to (year of evtEnd as string) & "-" & my padNum(month of evtEnd as integer) & "-" & my padNum(day of evtEnd) & " " & my padNum(hours of evtEnd) & ":" & my padNum(minutes of evtEnd)
            set durationMins to (evtDuration / 60) as integer

            set end of outputList to evtSubject & "|" & evtStartStr & "|" & evtEndStr & "|" & (evtFreeStatus as string) & "|" & (durationMins as string) & "|" & recurType & "|" & (recurInterval as string) & "|" & recurEndStr & "|" & recurDays
            end if
        end repeat
    end tell

    set AppleScript's text item delimiters to linefeed
    return outputList as text

    on padNum(n)
        if n < 10 then
            return "0" & (n as string)
        else
            return n as string
        end if
    end padNum
    '''

    events = []

    # Get regular events
    output = run_applescript(applescript_regular)
    if output:
        for line in output.split("\n"):
            if line.strip():
                parts = line.split("|")
                if len(parts) >= 4:
                    try:
                        events.append({
                            "subject": parts[0],
                            "start": datetime.strptime(parts[1], "%Y-%m-%d %H:%M"),
                            "end": datetime.strptime(parts[2], "%Y-%m-%d %H:%M"),
                            "status": parts[3]
                        })
                    except ValueError:
                        continue

    # Get recurring events and expand occurrences
    recur_output = run_applescript(applescript_recurring)
    if recur_output:
        for line in recur_output.split("\n"):
            if line.strip():
                parts = line.split("|")
                if len(parts) >= 9:
                    try:
                        subject = parts[0]
                        master_start = datetime.strptime(parts[1], "%Y-%m-%d %H:%M")
                        duration_mins = int(parts[4])
                        recur_type = parts[5].lower()
                        interval = int(parts[6])
                        recur_end_str = parts[7]
                        days_of_week = parts[8]
                        status = parts[3]

                        # Parse recurrence end date
                        if recur_end_str and recur_end_str != "none":
                            try:
                                recur_end = datetime.strptime(recur_end_str, "%Y-%m-%d")
                            except ValueError:
                                recur_end = end_date + timedelta(days=365)
                        else:
                            recur_end = end_date + timedelta(days=365)

                        # Generate occurrences within our date range
                        occurrences = expand_recurring_event(
                            master_start, duration_mins, recur_type, interval,
                            days_of_week, start_date, min(end_date, recur_end)
                        )

                        for occ_start, occ_end in occurrences:
                            events.append({
                                "subject": subject,
                                "start": occ_start,
                                "end": occ_end,
                                "status": status
                            })
                    except (ValueError, IndexError):
                        continue

    # Remove duplicates (same subject, start, end)
    seen = set()
    unique_events = []
    for e in events:
        key = (e["subject"], e["start"], e["end"])
        if key not in seen:
            seen.add(key)
            unique_events.append(e)

    # Sort by start time
    unique_events.sort(key=lambda x: x["start"])
    return unique_events


def expand_recurring_event(
    master_start: datetime,
    duration_mins: int,
    recur_type: str,
    interval: int,
    days_of_week: str,
    range_start: datetime,
    range_end: datetime
) -> List[Tuple[datetime, datetime]]:
    """Expand a recurring event into occurrences within a date range."""

    occurrences = []

    # Map day names to weekday numbers
    day_map = {
        "sunday": 6, "monday": 0, "tuesday": 1, "wednesday": 2,
        "thursday": 3, "friday": 4, "saturday": 5
    }

    # Skip daily recurring events - they're usually placeholders or errors, not real meetings
    if "daily" in recur_type or "day" in recur_type:
        return []

    if "weekly" in recur_type or "week" in recur_type:
        # Weekly recurrence
        target_weekday = master_start.weekday()

        # Check days_of_week if specified
        if days_of_week and days_of_week != "none":
            for day_name, day_num in day_map.items():
                if day_name in days_of_week.lower():
                    target_weekday = day_num
                    break

        # Find first occurrence on or after range_start
        current = range_start.replace(
            hour=master_start.hour,
            minute=master_start.minute,
            second=0,
            microsecond=0
        )

        # Adjust to target weekday
        days_until_target = (target_weekday - current.weekday()) % 7
        current += timedelta(days=days_until_target)

        # If before master start, move forward
        while current < master_start:
            current += timedelta(weeks=interval)

        # Generate occurrences
        while current < range_end:
            if current >= range_start:
                occ_end = current + timedelta(minutes=duration_mins)
                occurrences.append((current, occ_end))
            current += timedelta(weeks=interval)

    elif "daily" in recur_type or "day" in recur_type:
        # Daily recurrence
        current = max(master_start, range_start.replace(
            hour=master_start.hour,
            minute=master_start.minute,
            second=0,
            microsecond=0
        ))

        while current < range_end:
            if current >= range_start:
                occ_end = current + timedelta(minutes=duration_mins)
                occurrences.append((current, occ_end))
            current += timedelta(days=interval)

    elif "monthly" in recur_type or "month" in recur_type:
        # Monthly recurrence (same day of month)
        current = master_start
        while current < range_end:
            if current >= range_start:
                occ_end = current + timedelta(minutes=duration_mins)
                occurrences.append((current, occ_end))
            # Move to next month
            month = current.month + interval
            year = current.year + (month - 1) // 12
            month = ((month - 1) % 12) + 1
            try:
                current = current.replace(year=year, month=month)
            except ValueError:
                # Handle end of month issues
                break

    return occurrences

def find_available_slots(
    events: List[dict],
    start_date: datetime,
    end_date: datetime,
    work_start_hour: int = 9,
    work_start_minute: int = 30,
    work_end_hour: int = 16,
    work_end_minute: int = 0,
    min_slot_minutes: int = 60,
    exclude_weekends: bool = True
) -> List[Tuple[datetime, datetime]]:
    """Find available time slots between events."""

    available_slots = []

    # Treat all calendar events as blocking (including tentative/proposed)
    blocking_events = events

    current_date = start_date.replace(hour=0, minute=0, second=0, microsecond=0)

    while current_date < end_date:
        # Skip weekends if configured
        if exclude_weekends and current_date.weekday() >= 5:
            current_date += timedelta(days=1)
            continue

        day_start = current_date.replace(hour=work_start_hour, minute=work_start_minute)
        day_end = current_date.replace(hour=work_end_hour, minute=work_end_minute)

        # Get events for this day
        day_events = [
            e for e in blocking_events
            if e["start"].date() == current_date.date() or e["end"].date() == current_date.date()
        ]

        # Clip events to work hours
        clipped_events = []
        for e in day_events:
            evt_start = max(e["start"], day_start)
            evt_end = min(e["end"], day_end)
            if evt_start < evt_end:
                clipped_events.append((evt_start, evt_end))

        # Sort and merge overlapping events
        clipped_events.sort()
        merged = []
        for start, end in clipped_events:
            if merged and start <= merged[-1][1]:
                merged[-1] = (merged[-1][0], max(merged[-1][1], end))
            else:
                merged.append((start, end))

        # Find gaps
        current_time = day_start
        for evt_start, evt_end in merged:
            if current_time < evt_start:
                slot_duration = (evt_start - current_time).total_seconds() / 60
                if slot_duration >= min_slot_minutes:
                    available_slots.append((current_time, evt_start))
            current_time = max(current_time, evt_end)

        # Check remaining time until end of work day
        if current_time < day_end:
            slot_duration = (day_end - current_time).total_seconds() / 60
            if slot_duration >= min_slot_minutes:
                available_slots.append((current_time, day_end))

        current_date += timedelta(days=1)

    return available_slots

def filter_top_slots(slots: List[Tuple[datetime, datetime]], max_slots: int = 3) -> List[Tuple[datetime, datetime]]:
    """Filter to longest slot per day, take top N days. Include all qualifying slots from those days."""

    if not slots:
        return []

    # Group by date and find longest slot per day
    longest_per_day = {}
    for start, end in slots:
        date = start.date()
        duration = (end - start).total_seconds()
        if date not in longest_per_day or duration > longest_per_day[date][2]:
            longest_per_day[date] = (start, end, duration)

    # Sort by duration descending, take top N days
    top_days = sorted(longest_per_day.keys(), key=lambda d: longest_per_day[d][2], reverse=True)[:max_slots]

    # Return all slots from those top days, sorted by date/time
    result = [(start, end) for start, end in slots if start.date() in top_days]
    return sorted(result, key=lambda x: x[0])

def format_availability(slots: List[Tuple[datetime, datetime]], timezone_label: str = "", max_slots: int = 3) -> str:
    """Format available slots as readable text."""

    if not slots:
        return "No available time slots found in the specified range."

    # Filter to top slots on different days
    slots = filter_top_slots(slots, max_slots)

    tz_suffix = f" {timezone_label}" if timezone_label else ""

    lines = ["Here are some times that work for me:\n"]

    # Group by date
    current_date = None
    for start, end in slots:
        if start.date() != current_date:
            current_date = start.date()
            lines.append(f"\n{start.strftime('%A, %B %d')}:")

        start_str = start.strftime("%I:%M %p").lstrip("0")
        end_str = end.strftime("%I:%M %p").lstrip("0")
        lines.append(f"  - {start_str} - {end_str}{tz_suffix}")

    lines.append("\nLet me know what works best for you!")

    return "\n".join(lines)

def copy_to_clipboard(text: str):
    """Copy text to macOS clipboard."""
    subprocess.run(["pbcopy"], input=text.encode(), check=True)

def get_local_timezone_abbrev() -> str:
    """Get the local timezone abbreviation."""
    import time
    if time.daylight:
        return time.tzname[1]  # DST name
    return time.tzname[0]  # Standard name

def main():
    parser = argparse.ArgumentParser(
        description="Find available time slots in your Outlook calendar"
    )
    parser.add_argument(
        "-d", "--days",
        type=int,
        default=7,
        help="Number of days to look ahead (default: 7)"
    )
    parser.add_argument(
        "-s", "--start-time",
        type=str,
        default="9:30",
        help="Work day start time in HH:MM format (default: 9:30)"
    )
    parser.add_argument(
        "-e", "--end-time",
        type=str,
        default="16:00",
        help="Work day end time in HH:MM format (default: 16:00)"
    )
    parser.add_argument(
        "-m", "--min-slot",
        type=int,
        default=60,
        help="Minimum slot duration in minutes (default: 60)"
    )
    parser.add_argument(
        "--include-weekends",
        action="store_true",
        help="Include weekend days"
    )
    parser.add_argument(
        "-t", "--timezone",
        type=str,
        default=None,
        help="Timezone label to append (default: auto-detect)"
    )
    parser.add_argument(
        "--no-copy",
        action="store_true",
        help="Print output instead of copying to clipboard"
    )

    args = parser.parse_args()

    # Parse start/end times
    start_parts = args.start_time.split(":")
    start_hour = int(start_parts[0])
    start_minute = int(start_parts[1]) if len(start_parts) > 1 else 0

    end_parts = args.end_time.split(":")
    end_hour = int(end_parts[0])
    end_minute = int(end_parts[1]) if len(end_parts) > 1 else 0

    # Get timezone
    tz_label = args.timezone if args.timezone is not None else get_local_timezone_abbrev()

    # Calculate date range
    start_date = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    # Start from tomorrow to avoid partial day issues
    if datetime.now().hour >= end_hour:
        start_date += timedelta(days=1)
    end_date = start_date + timedelta(days=args.days)

    print(f"Fetching Outlook calendar events from {start_date.strftime('%Y-%m-%d')} to {end_date.strftime('%Y-%m-%d')}...")

    try:
        events = get_outlook_events(start_date, end_date)
        print(f"Found {len(events)} calendar events")

        slots = find_available_slots(
            events,
            start_date,
            end_date,
            work_start_hour=start_hour,
            work_start_minute=start_minute,
            work_end_hour=end_hour,
            work_end_minute=end_minute,
            min_slot_minutes=args.min_slot,
            exclude_weekends=not args.include_weekends
        )

        output = format_availability(slots, tz_label)

        if args.no_copy:
            print("\n" + output)
        else:
            copy_to_clipboard(output)
            print(f"\nAvailability copied to clipboard! ({len(slots)} time slots found)")
            print("\n--- Preview ---")
            print(output)

    except RuntimeError as e:
        print(f"Error: {e}")
        print("\nMake sure Microsoft Outlook is installed and running.")
        return 1

    return 0

if __name__ == "__main__":
    exit(main())
