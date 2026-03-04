"""
meeting.py – Create a Teams Online Meeting using application permissions.

Uses:  POST /users/{organizer-id}/onlineMeetings
Permission: OnlineMeetings.ReadWrite.All  (Application)

The organizer is a licensed Teams user whose object-id is configured in
MEETING_ORGANIZER_ID.  The meeting is created *on their behalf* without any
interactive sign-in.

Participants are NOT added to the meeting invite — only the join link is
generated.  The link is shared separately via group chat (see chat.py).
"""

from __future__ import annotations

import logging
from datetime import datetime, timedelta, timezone
from typing import Any

from graph_client import GraphClient

logger = logging.getLogger(__name__)


def create_bridge(
    graph: GraphClient,
    organizer_id: str,
    subject: str,
    *,
    start_offset_minutes: int = 0,
    duration_minutes: int = 60,
) -> dict[str, Any]:
    """
    Create a Teams online meeting (the "bridge") and return its metadata.

    Returns dict with keys:
      - id              – meeting id
      - joinUrl         – the Teams join link
      - joinWebUrl      – web-browser join link
      - subject         – meeting subject
      - audioConferencing – dial-in info (if licensed)
      - startDateTime   – ISO start time
      - endDateTime     – ISO end time
    """
    now = datetime.now(timezone.utc)
    start = now + timedelta(minutes=start_offset_minutes)
    end = start + timedelta(minutes=duration_minutes)

    body: dict[str, Any] = {
        "subject": subject,
        "startDateTime": start.isoformat(),
        "endDateTime": end.isoformat(),
        # Keep lobby bypass open so responders can join immediately
        "lobbyBypassSettings": {
            "scope": "everyone",
            "isDialInBypassEnabled": True,
        },
        "isEntryExitAnnounced": False,
        "allowedPresenters": "everyone",
        # No participants in the meeting invite itself
        "participants": {
            "organizer": {
                "identity": {
                    "user": {"id": organizer_id}
                }
            }
        },
    }

    logger.info("Creating online meeting: %s", subject)
    result = graph.post(f"/users/{organizer_id}/onlineMeetings", json_body=body)

    meeting_info = {
        "id": result.get("id"),
        "joinUrl": result.get("joinUrl") or result.get("joinWebUrl"),
        "joinWebUrl": result.get("joinWebUrl"),
        "subject": result.get("subject"),
        "audioConferencing": result.get("audioConferencing"),
        "startDateTime": result.get("startDateTime"),
        "endDateTime": result.get("endDateTime"),
    }
    logger.info("Meeting created – join URL: %s", meeting_info["joinUrl"])
    return meeting_info


def check_meeting_has_participants(
    graph: GraphClient,
    organizer_id: str,
    meeting_id: str,
) -> bool:
    """
    Check whether anyone has joined the meeting by querying attendance reports.

    Uses:  GET /users/{organizer}/onlineMeetings/{meeting-id}/attendanceReports
    Permission: OnlineMeetingArtifact.Read.All (Application)

    Returns True if ≥1 attendance report with ≥1 attendee exists, False otherwise.
    If the API call fails (e.g. permission not granted), returns False and logs a warning.
    """
    try:
        data = graph.get(
            f"/users/{organizer_id}/onlineMeetings/{meeting_id}/attendanceReports"
        )
        reports = data.get("value", [])
        if not reports:
            logger.info("No attendance reports yet — nobody has joined.")
            return False

        # Check if any report has actual attendees
        for report in reports:
            report_id = report.get("id")
            if not report_id:
                continue
            records = graph.get(
                f"/users/{organizer_id}/onlineMeetings/{meeting_id}"
                f"/attendanceReports/{report_id}/attendanceRecords"
            )
            attendees = records.get("value", [])
            if attendees:
                logger.info(
                    "Meeting has %d attendee(s) in report %s",
                    len(attendees),
                    report_id,
                )
                return True

        logger.info("Attendance reports exist but no attendees found yet.")
        return False
    except Exception as exc:
        logger.warning(
            "Could not check meeting attendance (this is non-fatal): %s", exc
        )
        return False
