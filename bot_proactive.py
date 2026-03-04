"""
bot_proactive.py – Send proactive messages to Teams chats AND channels via Bot Framework.

WHY THIS EXISTS
───────────────
Graph API application permissions do NOT support posting messages to chats
or channels (POST /chats/{id}/messages and POST /teams/{id}/channels/{id}/messages
only work with delegated auth or migration).

Bot Framework proactive messaging bypasses this entirely:
  1. Install the bot app in the target chat or team (via Graph API).
  2. Authenticate with Bot Framework token service.
  3. POST a message via the Bot Connector REST API.

The bot "sends" the message — no user sign-in needed, and it works for
dynamically-created chats AND existing team channels.

PREREQUISITES
─────────────
  • Azure Bot resource created in Azure Portal
  • Teams app manifest (manifest.json) with the bot, uploaded to the
    org app catalog (or sideloaded via Teams Admin Center)
  • Graph API permissions (Application):
    - TeamsAppInstallation.ReadWriteAndConsentSelfForChat.All  (for chat messaging)
    - TeamsAppInstallation.ReadWriteAndConsentSelfForTeam.All  (for channel messaging)
  • The bot's app ID and secret (BOT_APP_ID / BOT_APP_SECRET)
  • The Teams app catalog ID (TEAMS_APP_CATALOG_ID)
"""

from __future__ import annotations

import logging
import time
from typing import Any

import requests

from retry import retry_request

logger = logging.getLogger(__name__)

# ── Constants ────────────────────────────────────────────────────────────

# Bot Framework token endpoints – set by bot type (multi-tenant vs single)
_BF_TOKEN_URL_MULTITENANT = (
    "https://login.microsoftonline.com/botframework.com/oauth2/v2.0/token"
)
_BF_TOKEN_URL_SINGLE_TENANT = (
    "https://login.microsoftonline.com/{tenant_id}/oauth2/v2.0/token"
)
_BF_SCOPE = "https://api.botframework.com/.default"

# Default Teams Bot Connector service URL (Americas region).
# Override with BOT_SERVICE_URL env var for EMEA / APAC tenants.
DEFAULT_SERVICE_URL = "https://smba.trafficmanager.net/amer/"


# ── Adaptive Card builder (same style as webhook.py) ─────────────────────

def _build_bridge_card(
    incident_title: str,
    meeting_info: dict[str, Any],
    extra_notes: str = "",
) -> dict[str, Any]:
    """Build an Adaptive Card with bridge meeting details."""
    join_url = meeting_info.get("joinUrl") or meeting_info.get("joinWebUrl", "N/A")
    subject = meeting_info.get("subject", incident_title)

    facts = [
        {"title": "Meeting Subject", "value": subject},
        {"title": "Start", "value": meeting_info.get("startDateTime", "Now")},
        {"title": "End", "value": meeting_info.get("endDateTime", "TBD")},
    ]

    audio = meeting_info.get("audioConferencing")
    if audio:
        if audio.get("tollNumber"):
            facts.append({"title": "Dial-in (toll)", "value": audio["tollNumber"]})
        if audio.get("tollFreeNumber"):
            facts.append(
                {"title": "Dial-in (toll-free)", "value": audio["tollFreeNumber"]}
            )
        if audio.get("conferenceId"):
            facts.append(
                {"title": "Conference ID", "value": f"{audio['conferenceId']}#"}
            )

    if extra_notes:
        facts.append({"title": "Notes", "value": extra_notes})

    return {
        "$schema": "http://adaptivecards.io/schemas/adaptive-card.json",
        "type": "AdaptiveCard",
        "version": "1.4",
        "body": [
            {
                "type": "TextBlock",
                "size": "Large",
                "weight": "Bolder",
                "color": "Attention",
                "text": f"🚨 {incident_title}",
            },
            {
                "type": "FactSet",
                "facts": facts,
            },
            {
                "type": "TextBlock",
                "text": "Please join the bridge at your earliest convenience.",
                "wrap": True,
                "isSubtle": True,
            },
        ],
        "actions": [
            {
                "type": "Action.OpenUrl",
                "title": "Join Teams Bridge",
                "url": join_url,
                "style": "destructive",
            }
        ],
    }


# ── Bot Proactive Messenger ─────────────────────────────────────────────


class BotProactiveMessenger:
    """
    Send proactive messages to Teams channels and chats via Bot Framework REST API.

    Channel mode (primary)::

        messenger = BotProactiveMessenger(
            bot_app_id="<azure-ad-app-id-of-bot>",
            bot_app_secret="<client-secret>",
            teams_app_catalog_id="<teams-app-catalog-id>",
            tenant_id="<tenant-id>",
        )
        ok = messenger.send_bridge_to_channel(
            graph=graph,
            team_id="<team-group-id>",
            channel_id="19:xxx@thread.tacv2",
            meeting_info=meeting_info,
            incident_title="P1 – DB outage",
        )

    Chat mode (legacy)::

        ok = messenger.send_bridge_details(
            graph=graph,
            chat_id="19:abc123@thread.v2",
            meeting_info=meeting_info,
            incident_title="P1 – DB outage",
        )
    """

    def __init__(
        self,
        bot_app_id: str,
        bot_app_secret: str,
        teams_app_catalog_id: str,
        *,
        tenant_id: str | None = None,
        service_url: str = DEFAULT_SERVICE_URL,
        single_tenant: bool = True,
    ) -> None:
        """
        Parameters
        ----------
        bot_app_id : str
            Azure AD app ID of the bot (may be the same app as Graph client).
        bot_app_secret : str
            Client secret for the bot app.
        teams_app_catalog_id : str
            The Teams app catalog ID (from /appCatalogs/teamsApps).
            This is the ID returned when you upload/publish the app, NOT
            the Azure AD app ID.
        tenant_id : str | None
            Required for single-tenant bots. The Azure AD tenant ID.
        service_url : str
            Bot Connector service URL for Teams.
            Defaults to Americas: https://smba.trafficmanager.net/amer/
        single_tenant : bool
            True for single-tenant bots (default), False for multi-tenant.
        """
        self._bot_app_id = bot_app_id
        self._bot_app_secret = bot_app_secret
        self._teams_app_catalog_id = teams_app_catalog_id
        self._tenant_id = tenant_id
        self._service_url = service_url.rstrip("/")
        self._single_tenant = single_tenant
        self._token_cache: dict[str, Any] | None = None

    # ── Token acquisition ────────────────────────────────────────────────

    def _get_bot_token(self) -> str:
        """
        Acquire a Bot Framework access token via client credentials.

        For single-tenant bots, authenticates against the tenant authority.
        For multi-tenant bots, authenticates against botframework.com.
        """
        if self._single_tenant:
            if not self._tenant_id:
                raise ValueError(
                    "tenant_id is required for single-tenant bot authentication."
                )
            token_url = _BF_TOKEN_URL_SINGLE_TENANT.format(
                tenant_id=self._tenant_id
            )
        else:
            token_url = _BF_TOKEN_URL_MULTITENANT

        data = {
            "grant_type": "client_credentials",
            "client_id": self._bot_app_id,
            "client_secret": self._bot_app_secret,
            "scope": _BF_SCOPE,
        }

        resp = retry_request("POST", token_url, data=data)
        if resp.status_code != 200:
            logger.error(
                "Bot token acquisition failed (HTTP %d): %s",
                resp.status_code,
                resp.text,
            )
            raise RuntimeError(
                f"Bot Framework token acquisition failed: HTTP {resp.status_code}"
            )

        result = resp.json()
        token = result.get("access_token")
        if not token:
            raise RuntimeError(
                f"Bot Framework token response missing access_token: {result}"
            )

        logger.debug("Bot Framework token acquired successfully")
        return token

    # ── Install bot in chat ──────────────────────────────────────────────

    def install_bot_in_chat(self, graph: Any, chat_id: str) -> bool:
        """
        Install the bot's Teams app in a chat via Graph **beta** API.

        Uses: POST /chats/{chat-id}/installedApps  (beta)
        Permission: TeamsAppInstallation.ReadWriteAndConsentSelfForChat.All

        Because the manifest declares RSC permissions, the install call
        must include a ``consentedPermissionSet`` and use the beta
        endpoint so Graph can grant those permissions at install time.

        If the bot is already installed, Graph returns 409 Conflict — we
        treat that as success and continue.

        Newly-created chats may not be immediately visible to Graph, so
        we retry on 404 with exponential back-off (up to ~30 s total).

        Parameters
        ----------
        graph : GraphClient
        chat_id : str – the Teams chat ID (e.g. "19:xxx@thread.v2")

        Returns
        -------
        True if installed (or already present), False on failure.
        """
        body = {
            "teamsApp@odata.bind": (
                f"https://graph.microsoft.com/beta/"
                f"appCatalogs/teamsApps/{self._teams_app_catalog_id}"
            ),
            "consentedPermissionSet": {
                "resourceSpecificPermissions": [
                    {
                        "permissionValue": "ChatMessage.Send.Chat",
                        "permissionType": "Application",
                    }
                ]
            },
        }

        logger.info(
            "Installing bot app (%s) in chat %s (beta + RSC consent)",
            self._teams_app_catalog_id,
            chat_id[:40],
        )

        max_retries = 5
        backoff = 2  # seconds – doubles each retry

        for attempt in range(1, max_retries + 1):
            try:
                graph.post_raw(
                    f"/chats/{chat_id}/installedApps",
                    json_body=body,
                    base_url="https://graph.microsoft.com/beta",
                )
                logger.info("Bot app installed successfully in chat")
                return True
            except requests.HTTPError as exc:
                status = (
                    exc.response.status_code
                    if hasattr(exc, "response") and exc.response is not None
                    else None
                )
                # 409 = already installed → success
                if status == 409:
                    logger.info("Bot app already installed in chat (409) – OK")
                    return True
                # 404 = chat not yet propagated → retry
                if status == 404 and attempt < max_retries:
                    wait = backoff * (2 ** (attempt - 1))
                    logger.warning(
                        "Chat not found (404) – retrying in %ds (attempt %d/%d)",
                        wait, attempt, max_retries,
                    )
                    time.sleep(wait)
                    continue
                logger.error("Failed to install bot in chat: %s", exc)
                return False
            except Exception as exc:
                logger.error("Failed to install bot in chat: %s", exc)
                return False

        logger.error("Failed to install bot in chat after %d retries", max_retries)
        return False

    # ── Install bot in team ────────────────────────────────────────────

    def install_bot_in_team(self, graph: Any, team_id: str) -> bool:
        """
        Install the bot's Teams app in a team via Graph **beta** API.

        Uses: POST /teams/{team-id}/installedApps  (beta)
        Permission: TeamsAppInstallation.ReadWriteAndConsentSelfForTeam.All

        Because the manifest declares RSC permissions, the install call
        must include a ``consentedPermissionSet`` and use the beta
        endpoint so Graph can grant those permissions at install time.

        If the bot is already installed, Graph returns 409 Conflict — we
        treat that as success and continue.
        """
        body = {
            "teamsApp@odata.bind": (
                f"https://graph.microsoft.com/beta/"
                f"appCatalogs/teamsApps/{self._teams_app_catalog_id}"
            ),
            "consentedPermissionSet": {
                "resourceSpecificPermissions": [
                    {
                        "permissionValue": "ChannelMessage.Send.Group",
                        "permissionType": "Application",
                    }
                ]
            },
        }

        logger.info(
            "Installing bot app (%s) in team %s (beta + RSC consent)",
            self._teams_app_catalog_id,
            team_id[:40],
        )

        try:
            graph.post_raw(
                f"/teams/{team_id}/installedApps",
                json_body=body,
                base_url="https://graph.microsoft.com/beta",
            )
            logger.info("Bot app installed successfully in team")
            return True
        except requests.HTTPError as exc:
            if hasattr(exc, "response") and exc.response is not None:
                if exc.response.status_code == 409:
                    logger.info("Bot app already installed in team (409) – OK")
                    return True
            logger.error("Failed to install bot in team: %s", exc)
            return False
        except Exception as exc:
            logger.error("Failed to install bot in team: %s", exc)
            return False

    # ── Send proactive message (chat) ────────────────────────────────────

    def send_activity(
        self,
        chat_id: str,
        activity: dict[str, Any],
    ) -> bool:
        """
        Send an activity (message) to a Teams chat via Bot Connector REST API.

        POST {service_url}/v3/conversations/{conversation_id}/activities

        Parameters
        ----------
        chat_id : str       – Teams chat ID (acts as the conversation ID)
        activity : dict     – Bot Framework activity payload

        Returns
        -------
        True on success, False otherwise.
        """
        token = self._get_bot_token()
        url = f"{self._service_url}/v3/conversations/{chat_id}/activities"

        # Ensure required activity fields
        activity.setdefault("type", "message")
        activity.setdefault("from", {"id": self._bot_app_id})

        headers = {
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/json",
        }

        logger.info("Sending proactive message to chat %s", chat_id[:40])
        resp = retry_request("POST", url, headers=headers, json=activity)

        if resp.status_code in (200, 201, 202):
            logger.info(
                "Proactive message sent successfully (HTTP %d)", resp.status_code
            )
            return True

        logger.error(
            "Proactive message failed (HTTP %d): %s", resp.status_code, resp.text
        )
        return False

    # ── High-level: send bridge details ──────────────────────────────────

    def send_bridge_details(
        self,
        graph: Any,
        chat_id: str,
        meeting_info: dict[str, Any],
        incident_title: str,
        extra_notes: str = "",
        *,
        install_wait_seconds: float = 2.0,
    ) -> bool:
        """
        Full flow: install bot in chat → send Adaptive Card with bridge details.

        Parameters
        ----------
        graph : GraphClient
        chat_id : str           – Teams chat ID
        meeting_info : dict     – from create_bridge()
        incident_title : str
        extra_notes : str
        install_wait_seconds : float
            Seconds to wait after installing the bot before sending the
            message (gives Teams time to process the installation).

        Returns
        -------
        True on success, False otherwise.
        """
        # Step 1: Install bot in the chat
        installed = self.install_bot_in_chat(graph, chat_id)
        if not installed:
            logger.error(
                "Cannot send proactive message – bot installation failed."
            )
            return False

        # Brief pause for installation to propagate
        if install_wait_seconds > 0:
            logger.info(
                "Waiting %.1fs for bot installation to propagate…",
                install_wait_seconds,
            )
            time.sleep(install_wait_seconds)

        # Step 2: Build the Adaptive Card
        card = _build_bridge_card(incident_title, meeting_info, extra_notes)

        activity: dict[str, Any] = {
            "type": "message",
            "attachments": [
                {
                    "contentType": "application/vnd.microsoft.card.adaptive",
                    "content": card,
                }
            ],
        }

        # Step 3: Send the message
        return self.send_activity(chat_id, activity)

    # ── Send proactive message (channel) ─────────────────────────────────

    def send_to_channel(
        self,
        channel_id: str,
        activity: dict[str, Any],
    ) -> bool:
        """
        Send a message to a Teams channel by creating a new conversation thread.

        POST {service_url}/v3/conversations

        Unlike chat messaging (which POSTs to an existing conversation),
        channel messaging creates a new thread via the conversations endpoint.

        Parameters
        ----------
        channel_id : str    – Teams channel ID (e.g. "19:xxx@thread.tacv2")
        activity : dict     – Bot Framework activity payload

        Returns
        -------
        True on success, False otherwise.
        """
        token = self._get_bot_token()
        url = f"{self._service_url}/v3/conversations"

        # Ensure required activity fields
        activity.setdefault("type", "message")
        activity.setdefault("from", {"id": self._bot_app_id})

        payload = {
            "isGroup": True,
            "channelData": {
                "channel": {"id": channel_id},
            },
            "activity": activity,
        }

        headers = {
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/json",
        }

        logger.info("Sending proactive message to channel %s", channel_id[:50])
        resp = retry_request("POST", url, headers=headers, json=payload)

        if resp.status_code in (200, 201, 202):
            logger.info(
                "Channel message sent successfully (HTTP %d)", resp.status_code
            )
            return True

        logger.error(
            "Channel message failed (HTTP %d): %s", resp.status_code, resp.text
        )
        return False

    # ── High-level: send bridge details to a channel ─────────────────────

    def send_bridge_to_channel(
        self,
        graph: Any,
        team_id: str,
        channel_id: str,
        meeting_info: dict[str, Any],
        incident_title: str,
        extra_notes: str = "",
        *,
        install_wait_seconds: float = 2.0,
    ) -> bool:
        """
        Full flow: install bot in team → send Adaptive Card to channel.

        Parameters
        ----------
        graph : GraphClient
        team_id : str           – Teams team (group) ID
        channel_id : str        – Teams channel ID
        meeting_info : dict     – from create_bridge()
        incident_title : str
        extra_notes : str
        install_wait_seconds : float
            Seconds to wait after installing the bot before sending.

        Returns
        -------
        True on success, False otherwise.
        """
        # Step 1: Install bot in the team
        installed = self.install_bot_in_team(graph, team_id)
        if not installed:
            logger.error(
                "Cannot send to channel – bot installation in team failed."
            )
            return False

        # Brief pause for installation to propagate
        if install_wait_seconds > 0:
            logger.info(
                "Waiting %.1fs for bot installation to propagate…",
                install_wait_seconds,
            )
            time.sleep(install_wait_seconds)

        # Step 2: Build the Adaptive Card
        card = _build_bridge_card(incident_title, meeting_info, extra_notes)

        activity: dict[str, Any] = {
            "type": "message",
            "attachments": [
                {
                    "contentType": "application/vnd.microsoft.card.adaptive",
                    "content": card,
                }
            ],
        }

        # Step 3: Send to the channel
        return self.send_to_channel(channel_id, activity)

    # ── Escalation: cross-post to another channel ────────────────────────

    def send_escalation_to_channel(
        self,
        channel_id: str,
        meeting_info: dict[str, Any],
        incident_title: str,
    ) -> bool:
        """
        Send an escalation message to a different channel requesting assistance.

        This is used when nobody has joined the bridge within the escalation
        timeout.  The message is clearly marked as an escalation request.

        Parameters
        ----------
        channel_id : str    – Target channel ID for escalation.
        meeting_info : dict – Bridge meeting info from create_bridge().
        incident_title : str

        Returns
        -------
        True on success, False otherwise.
        """
        join_url = meeting_info.get("joinUrl") or meeting_info.get("joinWebUrl", "N/A")

        card: dict[str, Any] = {
            "$schema": "http://adaptivecards.io/schemas/adaptive-card.json",
            "type": "AdaptiveCard",
            "version": "1.4",
            "body": [
                {
                    "type": "TextBlock",
                    "size": "Large",
                    "weight": "Bolder",
                    "color": "Attention",
                    "text": f"⚠️ ESCALATION – {incident_title}",
                },
                {
                    "type": "TextBlock",
                    "wrap": True,
                    "text": (
                        "**Nobody has joined the P1 bridge after 5 minutes.**\n\n"
                        "Please join immediately or acknowledge this incident."
                    ),
                },
            ],
            "actions": [
                {
                    "type": "Action.OpenUrl",
                    "title": "Join Teams Bridge NOW",
                    "url": join_url,
                    "style": "destructive",
                }
            ],
        }

        activity: dict[str, Any] = {
            "type": "message",
            "attachments": [
                {
                    "contentType": "application/vnd.microsoft.card.adaptive",
                    "content": card,
                }
            ],
        }

        logger.info("Sending escalation to channel %s", channel_id[:50])
        return self.send_to_channel(channel_id, activity)
