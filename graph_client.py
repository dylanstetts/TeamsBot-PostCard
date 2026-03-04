"""
graph_client.py – Thin wrapper around Microsoft Graph API using client-credentials
(application-only) auth via MSAL.  No interactive sign-in required.

Required Azure AD App permissions (Application type – NOT Delegated):
  • OnlineMeetings.ReadWrite.All   – create meetings on behalf of a user
  • Chat.Create                    – create group chats
  • Chat.ReadWrite.All             – manage chat members
  • User.Read.All                  – resolve UPN → object-id
  • TeamMember.ReadWrite.All       – add/remove members from teams (optional)
  • TeamsAppInstallation.ReadWriteAndConsentSelfForTeam.All – install+consent bot in teams (channel mode)
  • TeamsAppInstallation.ReadWriteAndConsentSelfForChat.All – install+consent bot in chats (chat mode)
"""

from __future__ import annotations

import logging
import msal
import requests
from typing import Any

from retry import retry_request

logger = logging.getLogger(__name__)


class GraphClient:
    """Handles token acquisition and HTTP calls to Microsoft Graph."""

    _SCOPE = ["https://graph.microsoft.com/.default"]

    def __init__(
        self,
        tenant_id: str,
        client_id: str,
        client_secret: str,
        base_url: str = "https://graph.microsoft.com/v1.0",
    ) -> None:
        self._base_url = base_url.rstrip("/")
        self._app = msal.ConfidentialClientApplication(
            client_id,
            authority=f"https://login.microsoftonline.com/{tenant_id}",
            client_credential=client_secret,
        )
        self._token_cache: dict[str, Any] | None = None

    # ── Token ────────────────────────────────────────────────────────────

    def _get_token(self) -> str:
        """Acquire an app-only token (client credentials flow)."""
        result = self._app.acquire_token_silent(self._SCOPE, account=None)
        if not result:
            result = self._app.acquire_token_for_client(scopes=self._SCOPE)
        if "access_token" not in result:
            raise RuntimeError(
                f"Token acquisition failed: {result.get('error_description', result)}"
            )
        return result["access_token"]

    def _headers(self) -> dict[str, str]:
        return {
            "Authorization": f"Bearer {self._get_token()}",
            "Content-Type": "application/json",
        }

    # ── HTTP helpers ─────────────────────────────────────────────────────

    def _raise_with_detail(self, resp: requests.Response) -> None:
        """Raise an error that includes the Graph API error body for debugging."""
        try:
            body = resp.json()
            error = body.get("error", {})
            code = error.get("code", "unknown")
            message = error.get("message", resp.text)
            detail = f"HTTP {resp.status_code} | {code}: {message}"
        except Exception:
            detail = f"HTTP {resp.status_code}: {resp.text}"
        logger.error("Graph API error: %s  [%s]", detail, resp.url)
        resp.raise_for_status()

    def get(self, path: str, **kwargs: Any) -> dict[str, Any]:
        url = f"{self._base_url}{path}"
        resp = retry_request("GET", url, headers=self._headers(), **kwargs)
        if not resp.ok:
            self._raise_with_detail(resp)
        return resp.json()

    def post(self, path: str, json_body: dict[str, Any] | None = None, **kwargs: Any) -> dict[str, Any]:
        url = f"{self._base_url}{path}"
        resp = retry_request("POST", url, headers=self._headers(), json=json_body, **kwargs)
        if not resp.ok:
            self._raise_with_detail(resp)
        return resp.json()

    def post_raw(
        self,
        path: str,
        json_body: dict[str, Any] | None = None,
        *,
        base_url: str | None = None,
        **kwargs: Any,
    ) -> requests.Response:
        """POST that returns the raw Response (for endpoints with empty/non-JSON bodies).

        Parameters
        ----------
        base_url : str, optional
            Override the default base URL (e.g. use the beta endpoint).
        """
        url = f"{base_url or self._base_url}{path}"
        resp = retry_request("POST", url, headers=self._headers(), json=json_body, **kwargs)
        if not resp.ok:
            self._raise_with_detail(resp)
        return resp

    # ── Convenience ──────────────────────────────────────────────────────

    def resolve_user_id(self, upn_or_id: str) -> str:
        """Given a UPN (email) or object-id, return the Azure AD object-id."""
        # If it looks like a GUID already, return as-is
        if len(upn_or_id) == 36 and upn_or_id.count("-") == 4:
            return upn_or_id
        data = self.get(f"/users/{upn_or_id}?$select=id")
        return data["id"]
