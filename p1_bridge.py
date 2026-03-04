#!/usr/bin/env python3
"""
p1_bridge.py – P1 Incident Bridge Orchestrator
================================================

End-to-end automation that:
  1. Creates a Teams online meeting (the "bridge") via Graph API.
  2. Posts bridge details to a Teams channel (or group chat) via Bot
     Framework proactive messaging.
  3. (Optional) Waits for participants to join; if nobody joins within
     the escalation timeout, cross-posts an escalation card to a second
     channel.
  4. (Optional) Adds users to a Teams team or chat.

MODES
─────
  Channel mode (default):
    Posts bridge card to a Teams channel via Bot Framework proactive messaging.
    Requires BOT_APP_ID, TEAMS_APP_CATALOG_ID, DEFAULT_TEAM_ID, DEFAULT_CHANNEL_ID.

  Chat mode (--chat-mode):
    Creates a group chat with responders and posts via Bot Framework.

Usage
-----
    # Channel mode (default)
    python p1_bridge.py --title "P1 – Database outage (East US)"

    # With escalation cross-post to a second channel if nobody joins in 5 min
    python p1_bridge.py --title "P1 – DB outage" \\
        --escalation-channel-id 19:xyz@thread.tacv2

    # Chat mode
    python p1_bridge.py --title "P1 – DB outage" --chat-mode

    # Dry-run
    python p1_bridge.py --title "P1 – test" --dry-run
"""

from __future__ import annotations

import argparse
import logging
import os
import sys
import time
from pathlib import Path
from typing import Any

from dotenv import load_dotenv

from graph_client import GraphClient
from meeting import create_bridge, check_meeting_has_participants
from chat import create_group_chat
from team_member import (
    add_members_to_team,
    add_members_to_chat,
)
from bot_proactive import BotProactiveMessenger

# ── Logging ──────────────────────────────────────────────────────────────

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(name)s  %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger("p1_bridge")


# ── Config helpers ───────────────────────────────────────────────────────

def _load_env() -> None:
    """Load .env from the script's directory (if it exists)."""
    env_path = Path(__file__).resolve().parent / ".env"
    if env_path.exists():
        load_dotenv(env_path)
    else:
        load_dotenv()  # fallback to cwd


def _require_env(name: str) -> str:
    val = os.environ.get(name, "").strip()
    if not val:
        logger.error("Missing required env var: %s", name)
        sys.exit(1)
    return val


# ── CLI ──────────────────────────────────────────────────────────────────

def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        description="Spin up a P1 incident bridge and notify responders via Teams."
    )
    p.add_argument(
        "--title", "-t",
        default=None,
        help="Incident title, e.g. 'P1 – DB outage (East US)'. "
             "Required unless using --add-to-chat / --add-to-team standalone.",
    )
    p.add_argument(
        "--responders", "-r",
        nargs="+",
        default=None,
        help="UPNs or Azure AD object-ids of responders (overrides DEFAULT_RESPONDERS).",
    )
    p.add_argument(
        "--notes", "-n",
        default="",
        help="Extra notes to include in the bridge notification.",
    )
    p.add_argument(
        "--duration",
        type=int,
        default=60,
        help="Meeting duration in minutes (default: 60).",
    )

    # ── Channel mode (default) ─────────────────────────────────────────
    channel_group = p.add_argument_group("Channel mode (primary)")
    channel_group.add_argument(
        "--channel-id",
        metavar="CHANNEL_ID",
        default=None,
        help="Teams channel ID to post bridge details to "
             "(overrides DEFAULT_CHANNEL_ID env var). "
             "e.g. '19:abc123@thread.tacv2'.",
    )
    channel_group.add_argument(
        "--team-id",
        metavar="TEAM_ID",
        default=None,
        help="Teams team (group) ID that the channel belongs to "
             "(overrides DEFAULT_TEAM_ID env var).",
    )

    # ── Chat mode ────────────────────────────────────────────────────────
    chat_group = p.add_argument_group("Chat mode")
    chat_group.add_argument(
        "--chat-mode",
        action="store_true",
        default=False,
        help="Use group-chat mode instead of channel mode. "
             "Creates a group chat with responders and posts bridge details there.",
    )

    # ── Escalation ───────────────────────────────────────────────────────
    esc_group = p.add_argument_group("Escalation (no-join cross-post)")
    esc_group.add_argument(
        "--escalation-channel-id",
        metavar="CHANNEL_ID",
        default=None,
        help="Channel ID to cross-post an escalation if nobody joins within "
             "--escalation-timeout minutes (overrides ESCALATION_CHANNEL_ID env var).",
    )
    esc_group.add_argument(
        "--escalation-team-id",
        metavar="TEAM_ID",
        default=None,
        help="Team ID for the escalation channel (overrides ESCALATION_TEAM_ID, "
             "defaults to DEFAULT_TEAM_ID).",
    )
    esc_group.add_argument(
        "--escalation-timeout",
        type=int,
        default=5,
        help="Minutes to wait before escalating if nobody joins (default: 5).",
    )

    # ── Team / chat membership ───────────────────────────────────────────
    member_group = p.add_argument_group("Team & chat membership")
    member_group.add_argument(
        "--add-to-team",
        metavar="TEAM_ID",
        default=None,
        help="Add --add-members users to this Teams team (group-id).",
    )
    member_group.add_argument(
        "--add-to-chat",
        metavar="CHAT_ID",
        default=None,
        help="Add --add-members users to an existing group chat.",
    )
    member_group.add_argument(
        "--add-members",
        nargs="+",
        metavar="UPN_OR_ID",
        default=None,
        help="UPNs or object-ids to add to --add-to-team and/or --add-to-chat.",
    )
    member_group.add_argument(
        "--member-role",
        choices=["member", "owner"],
        default="member",
        help="Role for users added to a team (default: member).",
    )

    # ── General ──────────────────────────────────────────────────────────
    p.add_argument(
        "--dry-run",
        action="store_true",
        default=False,
        help="Print configuration and exit without making API calls.",
    )
    return p


# ── Main ─────────────────────────────────────────────────────────────────

def main() -> None:
    _load_env()
    args = build_parser().parse_args()

    # ── Determine mode ───────────────────────────────────────────────────
    standalone_membership = (
        args.title is None
        and (args.add_to_team or args.add_to_chat)
        and args.add_members
    )

    if not standalone_membership and not args.title:
        logger.error("--title is required unless using --add-to-team / --add-to-chat standalone.")
        sys.exit(1)

    # ── Resolve configuration ────────────────────────────────────────────
    tenant_id = _require_env("AZURE_TENANT_ID")
    client_id = _require_env("AZURE_CLIENT_ID")
    client_secret = _require_env("AZURE_CLIENT_SECRET")
    organizer_id = _require_env("MEETING_ORGANIZER_ID")
    base_url = os.environ.get("GRAPH_BASE_URL", "https://graph.microsoft.com/v1.0")

    responders_raw: list[str] = args.responders or [
        r.strip()
        for r in os.environ.get("DEFAULT_RESPONDERS", "").split(",")
        if r.strip()
    ]

    # Channel / team IDs
    team_id = args.team_id or os.environ.get("DEFAULT_TEAM_ID", "").strip()
    channel_id = args.channel_id or os.environ.get("DEFAULT_CHANNEL_ID", "").strip()

    # Bot Framework configuration (required)
    bot_app_id = _require_env("BOT_APP_ID")
    bot_app_secret = _require_env("BOT_APP_SECRET")
    teams_app_catalog_id = _require_env("TEAMS_APP_CATALOG_ID")
    bot_service_url = os.environ.get(
        "BOT_SERVICE_URL", "https://smba.trafficmanager.net/amer/"
    ).strip()

    # Escalation settings
    escalation_channel_id = (
        args.escalation_channel_id
        or os.environ.get("ESCALATION_CHANNEL_ID", "").strip()
    )
    escalation_team_id = (
        args.escalation_team_id
        or os.environ.get("ESCALATION_TEAM_ID", "").strip()
        or team_id  # default: same team as primary channel
    )
    escalation_timeout = args.escalation_timeout  # minutes

    # Determine mode: channel (default) vs chat
    chat_mode = args.chat_mode
    channel_mode = not chat_mode and bool(channel_id and team_id)

    if not chat_mode and not channel_mode:
        chat_mode = True
        if channel_id and not team_id:
            logger.warning(
                "--channel-id is set but --team-id / DEFAULT_TEAM_ID is missing. "
                "Falling back to chat mode."
            )
        elif not channel_id:
            logger.info(
                "No DEFAULT_CHANNEL_ID configured — using chat mode. "
                "Set DEFAULT_CHANNEL_ID + DEFAULT_TEAM_ID in .env for channel mode."
            )

    # ── Dry-run summary ──────────────────────────────────────────────────
    if args.dry_run:
        print("\n=== DRY RUN ===")
        print(f"  Incident title   : {args.title or '(standalone membership mode)'}")
        print(f"  Mode             : {'channel' if channel_mode else 'chat'}")
        print(f"  Responders       : {responders_raw or '(none)'}")
        print(f"  Organizer ID     : {organizer_id}")
        print(f"  Duration (min)   : {args.duration}")
        print(f"  Notes            : {args.notes or '(none)'}")
        if channel_mode:
            print(f"  Team ID          : {team_id}")
            print(f"  Channel ID       : {channel_id}")
        print(f"  Bot App ID       : {bot_app_id}")
        print(f"  Teams App Cat ID : {teams_app_catalog_id}")
        print(f"  Bot Service URL  : {bot_service_url}")
        if escalation_channel_id:
            print(f"  Escalation chan  : {escalation_channel_id}")
            print(f"  Escalation team  : {escalation_team_id}")
            print(f"  Escalation wait  : {escalation_timeout} min")
        print(f"  Add to team      : {args.add_to_team or '(no)'}")
        print(f"  Add to chat      : {args.add_to_chat or '(no)'}")
        print(f"  Add members      : {args.add_members or '(none)'}")
        print(f"  Member role      : {args.member_role}")
        print("=== END DRY RUN ===\n")
        return

    # ── Build clients ────────────────────────────────────────────────────
    graph = GraphClient(tenant_id, client_id, client_secret, base_url)
    messenger = BotProactiveMessenger(
        bot_app_id=bot_app_id,
        bot_app_secret=bot_app_secret,
        teams_app_catalog_id=teams_app_catalog_id,
        tenant_id=tenant_id,
        service_url=bot_service_url,
        single_tenant=True,
    )

    # ──────────────────────────────────────────────────────────────────────
    # STANDALONE MEMBERSHIP MODE
    # ──────────────────────────────────────────────────────────────────────
    if standalone_membership:
        logger.info("Running in standalone membership mode")
        member_ids = _resolve_users(graph, args.add_members)
        if not member_ids:
            logger.error("No valid users resolved from --add-members. Aborting.")
            sys.exit(1)

        if args.add_to_team:
            logger.info("── Adding %d user(s) to team %s ──", len(member_ids), args.add_to_team)
            results = add_members_to_team(graph, args.add_to_team, member_ids, role=args.member_role)
            _print_membership_results("Team", results)

        if args.add_to_chat:
            logger.info("── Adding %d user(s) to chat %s ──", len(member_ids), args.add_to_chat)
            results = add_members_to_chat(graph, args.add_to_chat, member_ids)
            _print_membership_results("Chat", results)

        return

    # ──────────────────────────────────────────────────────────────────────
    # FULL BRIDGE MODE
    # ──────────────────────────────────────────────────────────────────────

    # ── Step 1: Create the bridge (online meeting) ───────────────────────
    logger.info("── Step 1: Creating bridge meeting ──")
    meeting_info = create_bridge(
        graph,
        organizer_id,
        subject=args.title,
        duration_minutes=args.duration,
    )

    # ── Step 2: Post bridge details ──────────────────────────────────────
    chat_info = None
    responder_ids = None

    if channel_mode:
        logger.info("── Step 2: Posting bridge details to channel via Bot Framework ──")
        ok = messenger.send_bridge_to_channel(
            graph=graph,
            team_id=team_id,
            channel_id=channel_id,
            meeting_info=meeting_info,
            incident_title=args.title,
            extra_notes=args.notes,
        )
        if not ok:
            logger.error("Bot channel message failed — see logs above.")
    else:
        # ── CHAT MODE ────────────────────────────────────────────────────
        if not responders_raw:
            logger.error(
                "Chat mode requires responders (use --responders or DEFAULT_RESPONDERS)."
            )
            sys.exit(1)

        responder_ids = _resolve_users(graph, responders_raw)
        if not responder_ids:
            logger.error("No valid responders resolved. Aborting.")
            sys.exit(1)

        if organizer_id not in responder_ids:
            responder_ids.insert(0, organizer_id)

        logger.info("── Step 2a: Creating group chat ──")
        chat_info = create_group_chat(
            graph,
            topic=args.title,
            member_ids=responder_ids,
        )

        logger.info("── Step 2b: Posting bridge details to chat via Bot Framework ──")
        ok = messenger.send_bridge_details(
            graph=graph,
            chat_id=chat_info["id"],
            meeting_info=meeting_info,
            incident_title=args.title,
            extra_notes=args.notes,
        )
        if not ok:
            logger.error("Bot proactive message to chat failed — see logs above.")

    # ── Step 3: Escalation – cross-post if nobody joins ──────────────────
    if escalation_channel_id and channel_mode:
        logger.info(
            "── Step 3: Monitoring bridge for %d min before escalation ──",
            escalation_timeout,
        )
        _run_escalation_check(
            graph=graph,
            messenger=messenger,
            organizer_id=organizer_id,
            meeting_info=meeting_info,
            incident_title=args.title,
            escalation_team_id=escalation_team_id,
            escalation_channel_id=escalation_channel_id,
            timeout_minutes=escalation_timeout,
        )
    elif escalation_channel_id and not channel_mode:
        logger.info("Escalation is only supported in channel mode — skipping.")

    # ── Step 4: Add members to team / chat (optional) ────────────────────
    if args.add_to_team and args.add_members:
        logger.info("── Step 4: Adding users to team %s ──", args.add_to_team)
        extra_ids = _resolve_users(graph, args.add_members)
        if extra_ids:
            team_results = add_members_to_team(
                graph, args.add_to_team, extra_ids, role=args.member_role
            )
            _print_membership_results("Team", team_results)

    if args.add_to_chat and args.add_members:
        logger.info("── Step 4b: Adding users to chat %s ──", args.add_to_chat)
        extra_ids = _resolve_users(graph, args.add_members)
        if extra_ids:
            chat_results = add_members_to_chat(graph, args.add_to_chat, extra_ids)
            _print_membership_results("Chat", chat_results)

    # ── Summary ──────────────────────────────────────────────────────────
    print("\n" + "=" * 60)
    print("  P1 Bridge Ready")
    print("=" * 60)
    print(f"  Title     : {args.title}")
    print(f"  Mode      : {'channel' if channel_mode else 'chat'}")
    print(f"  Join URL  : {meeting_info.get('joinUrl', 'N/A')}")
    if channel_mode:
        print(f"  Team ID   : {team_id}")
        print(f"  Channel   : {channel_id}")
    else:
        print(f"  Chat ID   : {chat_info['id'] if chat_info else 'N/A'}")
        print(f"  Chat URL  : {chat_info.get('webUrl', 'N/A') if chat_info else 'N/A'}")
        print(f"  Members   : {len(responder_ids) if responder_ids else 'N/A'}")
    if escalation_channel_id:
        print(f"  Escalation: {escalation_channel_id} (after {escalation_timeout} min)")
    if meeting_info.get("audioConferencing"):
        audio = meeting_info["audioConferencing"]
        print(f"  Dial-in   : {audio.get('tollNumber', 'N/A')}")
        print(f"  Conf ID   : {audio.get('conferenceId', 'N/A')}#")
    print("=" * 60 + "\n")


# ── Helpers ──────────────────────────────────────────────────────────────

def _run_escalation_check(
    graph: GraphClient,
    messenger: BotProactiveMessenger,
    organizer_id: str,
    meeting_info: dict[str, Any],
    incident_title: str,
    escalation_team_id: str,
    escalation_channel_id: str,
    timeout_minutes: int = 5,
    poll_interval: int = 30,
) -> None:
    """
    Wait up to *timeout_minutes* for someone to join the bridge.  If nobody
    joins, send an escalation card to the designated channel.

    Polls the meeting attendance reports every *poll_interval* seconds.
    """
    deadline = time.time() + timeout_minutes * 60
    meeting_id = meeting_info.get("id")

    if not meeting_id:
        logger.warning("No meeting ID available — cannot check attendance. Skipping escalation.")
        return

    logger.info(
        "Watching bridge for %d min (poll every %ds). "
        "Will escalate to channel %s if nobody joins.",
        timeout_minutes,
        poll_interval,
        escalation_channel_id[:50],
    )

    while time.time() < deadline:
        if check_meeting_has_participants(graph, organizer_id, meeting_id):
            logger.info("Someone joined the bridge — escalation not needed.")
            return
        remaining = max(0, deadline - time.time())
        wait = min(poll_interval, remaining)
        if wait > 0:
            logger.info("No participants yet. Checking again in %ds…", int(wait))
            time.sleep(wait)

    # Timeout reached — nobody joined
    logger.warning(
        "Nobody joined the bridge within %d minutes — escalating!",
        timeout_minutes,
    )

    # Ensure bot is installed in the escalation team
    installed = messenger.install_bot_in_team(graph, escalation_team_id)
    if not installed:
        logger.error("Failed to install bot in escalation team — cannot escalate.")
        return

    time.sleep(2)  # brief propagation pause

    ok = messenger.send_escalation_to_channel(
        channel_id=escalation_channel_id,
        meeting_info=meeting_info,
        incident_title=incident_title,
    )
    if ok:
        logger.info("Escalation posted successfully.")
    else:
        logger.error("Failed to post escalation — see logs above.")

def _resolve_users(graph: GraphClient, raw_list: list[str]) -> list[str]:
    """Resolve a list of UPNs/object-ids and return valid object-ids."""
    logger.info("Resolving %d user(s)…", len(raw_list))
    ids: list[str] = []
    for r in raw_list:
        try:
            uid = graph.resolve_user_id(r)
            ids.append(uid)
            logger.info("  ✓ %s → %s", r, uid)
        except Exception as exc:
            logger.warning("  ✗ Could not resolve %s: %s", r, exc)
    return ids


def _print_membership_results(label: str, results: list[dict]) -> None:
    """Pretty-print add-member results."""
    added = sum(1 for r in results if r["status"] == "added")
    failed = sum(1 for r in results if r["status"] == "failed")
    print(f"  {label} membership: {added} added, {failed} failed")
    for r in results:
        symbol = "✓" if r["status"] == "added" else "✗"
        print(f"    {symbol} {r['userId']}: {r['status']}")


if __name__ == "__main__":
    main()
