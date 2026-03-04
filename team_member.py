"""
team_member.py – Add members to Teams teams and chats using application permissions.

Uses:
  • POST /teams/{team-id}/members          (TeamMember.ReadWrite.All)
  • POST /chats/{chat-id}/members          (Chat.ReadWrite.All)

Both are fully supported with application (app-only) permissions — no
interactive sign-in needed.

Adding a user to the *team* makes them a full team member: they can see
all standard channels and post messages in those channels natively through
the Teams client.  This is distinct from adding them to the *group chat*
created by p1_bridge.py.
"""

from __future__ import annotations

import logging
from typing import Any, Literal

from graph_client import GraphClient

logger = logging.getLogger(__name__)


# ── Add member to a Team ─────────────────────────────────────────────────

def add_member_to_team(
    graph: GraphClient,
    team_id: str,
    user_id: str,
    role: Literal["member", "owner"] = "member",
) -> dict[str, Any]:
    """
    Add a user to a Teams team.

    Parameters
    ----------
    graph   : GraphClient
    team_id : str   – The team (group) id
    user_id : str   – Azure AD object-id of the user to add
    role    : str   – "member" (default) or "owner"

    Returns
    -------
    dict – The conversationMember resource returned by Graph.
    """
    roles = ["owner"] if role == "owner" else []

    body: dict[str, Any] = {
        "@odata.type": "#microsoft.graph.aadUserConversationMember",
        "roles": roles,
        "user@odata.bind": f"https://graph.microsoft.com/v1.0/users('{user_id}')",
    }

    logger.info("Adding user %s to team %s (role=%s)", user_id, team_id, role)
    result = graph.post(f"/teams/{team_id}/members", json_body=body)
    logger.info("  ✓ Added – membership id: %s", result.get("id"))
    return result


def add_members_to_team(
    graph: GraphClient,
    team_id: str,
    user_ids: list[str],
    role: Literal["member", "owner"] = "member",
) -> list[dict[str, Any]]:
    """Add multiple users to a team. Returns list of results."""
    results = []
    for uid in user_ids:
        try:
            r = add_member_to_team(graph, team_id, uid, role=role)
            results.append({"userId": uid, "status": "added", "data": r})
        except Exception as exc:
            logger.warning("  ✗ Failed to add %s to team: %s", uid, exc)
            results.append({"userId": uid, "status": "failed", "error": str(exc)})
    return results


# ── Add member to a Chat ─────────────────────────────────────────────────

def add_member_to_chat(
    graph: GraphClient,
    chat_id: str,
    user_id: str,
) -> dict[str, Any]:
    """
    Add a user to an existing group chat.

    Permission: Chat.ReadWrite.All (Application)
    """
    body: dict[str, Any] = {
        "@odata.type": "#microsoft.graph.aadUserConversationMember",
        "roles": ["owner"],  # group-chat members are always "owner" role
        "user@odata.bind": f"https://graph.microsoft.com/v1.0/users('{user_id}')",
    }

    logger.info("Adding user %s to chat %s", user_id, chat_id)
    result = graph.post(f"/chats/{chat_id}/members", json_body=body)
    logger.info("  ✓ Added to chat – membership id: %s", result.get("id"))
    return result


def add_members_to_chat(
    graph: GraphClient,
    chat_id: str,
    user_ids: list[str],
) -> list[dict[str, Any]]:
    """Add multiple users to an existing group chat. Returns list of results."""
    results = []
    for uid in user_ids:
        try:
            r = add_member_to_chat(graph, chat_id, uid)
            results.append({"userId": uid, "status": "added", "data": r})
        except Exception as exc:
            logger.warning("  ✗ Failed to add %s to chat: %s", uid, exc)
            results.append({"userId": uid, "status": "failed", "error": str(exc)})
    return results
