"""
chat.py – Create a Teams group chat using application permissions.

Graph API application permissions support:

  • Chat.Create           – POST /chats  (create a group chat)        ✅
  • Chat.ReadWrite.All    – manage chat members                        ✅
  • POST /chats/{id}/messages – send messages via app permissions      ❌
    (only supported for migration via Teamwork.Migrate.All)

Because Graph API does NOT allow application-only message posting to chats
(same limitation as channels), actual message delivery is handled by
Workflows / Power Automate webhooks (see webhook.py).

This module handles chat CREATION and MEMBERSHIP only.
"""

from __future__ import annotations

import logging
from typing import Any

from graph_client import GraphClient

logger = logging.getLogger(__name__)


# ── Chat creation ────────────────────────────────────────────────────────

def create_group_chat(
    graph: GraphClient,
    topic: str,
    member_ids: list[str],
) -> dict[str, Any]:
    """
    Create a Teams group chat with the given topic and members.

    Parameters
    ----------
    graph : GraphClient
    topic : str          – chat display name / topic, e.g. "P1 – DB outage"
    member_ids : list    – Azure AD object-ids of the users to add

    Returns
    -------
    dict with keys: id, topic, webUrl
    """
    members_payload = [
        {
            "@odata.type": "#microsoft.graph.aadUserConversationMember",
            "roles": ["owner"],
            "user@odata.bind": f"https://graph.microsoft.com/v1.0/users('{uid}')",
        }
        for uid in member_ids
    ]

    body = {
        "chatType": "group",
        "topic": topic,
        "members": members_payload,
    }

    logger.info("Creating group chat: %s  (%d members)", topic, len(member_ids))
    result = graph.post("/chats", json_body=body)
    chat_info = {
        "id": result["id"],
        "topic": result.get("topic"),
        "webUrl": result.get("webUrl"),
    }
    logger.info("Group chat created – id: %s", chat_info["id"])
    return chat_info
