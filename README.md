# P1 Incident Bridge – Teams Automation

Automates the P1 incident response workflow in Microsoft Teams **without any interactive user sign-in**:

1. **Creates a Teams online meeting** (the "bridge") via Graph API.
2. **Posts bridge details** (join link, dial-in, subject) to a Teams **channel** or **group chat** via Bot Framework proactive messaging.
3. *(Optional)* **Escalation cross-post** – if nobody joins the bridge within a configurable timeout (default 5 min), an escalation card is posted to a second channel.
4. *(Optional)* **Adds users** to a Teams team or existing chat.

> **Channel mode** (default): posts to an existing team channel — no group chat is created.
> **Chat mode** (`--chat-mode`): creates a group chat with responders and posts there instead.

All messaging is handled by **Bot Framework proactive messaging** — no Workflows webhooks are needed.

---

## Prerequisites

### 1. Azure AD App Registration

1. Go to [Azure Portal → App registrations → New registration](https://portal.azure.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade).
2. Name it (e.g. `P1-Bridge-Bot`), single tenant.
3. Under **API permissions**, add these **Application** permissions for **Microsoft Graph**:

   | Permission | Type | Purpose |
   |---|---|---|
   | `OnlineMeetings.ReadWrite.All` | Application | Create meetings on behalf of a user |
   | `OnlineMeetingArtifact.Read.All` | Application | Check meeting attendance for escalation |
   | `Chat.Create` | Application | Create group chats (chat mode) |
   | `Chat.ReadWrite.All` | Application | Add members to chats |
   | `User.Read.All` | Application | Resolve UPN → object-id |
   | `TeamsAppInstallation.ReadWriteAndConsentSelfForTeam.All` | Application | Install bot + RSC consent in teams |
   | `TeamsAppInstallation.ReadWriteAndConsentSelfForChat.All` | Application | Install bot + RSC consent in chats |
   | `TeamMember.ReadWrite.All` | Application | Add/remove members from teams *(only if using `--add-to-team`)* |

4. Click **Grant admin consent** for the tenant.
5. Under **Certificates & secrets**, create a new client secret. Copy the value.

### 2. Meeting Organizer Policy

The app can only create meetings on behalf of users who have been granted an application access policy. Run this in **Teams PowerShell**:

```powershell
Import-Module MicrosoftTeams
Connect-MicrosoftTeams

New-CsApplicationAccessPolicy -Identity "P1-Bridge-Policy" `
    -AppIds "<your-client-id>" `
    -Description "Allow P1 bridge app to create meetings"

Grant-CsApplicationAccessPolicy -PolicyName "P1-Bridge-Policy" `
    -Identity "<organizer-upn@contoso.com>"
```

> **Note:** Policy propagation can take up to 24 hours.

### 3. Azure Bot Resource & Teams App

#### 3a. Create an Azure Bot

1. In [Azure Portal → Create a resource → Azure Bot](https://portal.azure.com/#create/Microsoft.AzureBot).
2. **Bot handle**: e.g. `P1BridgeBot`.
3. **Type of App**: Single Tenant.
4. **App Registration**: Use existing — select the same app registration from step 1 (or create a new one).
5. After creation, go to **Configuration** → note the **Microsoft App ID** (this is your `BOT_APP_ID`).

#### 3b. Enable the Teams Channel

1. In the Azure Bot resource → **Channels** → **Microsoft Teams**.
2. Accept the Terms of Service → **Apply**.

#### 3c. Create a Teams App Manifest

Create a `manifest.json` with RSC permissions for the bot. The manifest must include:

```json
{
  "authorization": {
    "permissions": {
      "resourceSpecific": [
        { "name": "ChannelMessage.Send.Group", "type": "Application" },
        { "name": "ChatMessage.Send.Chat", "type": "Application" }
      ]
    }
  },
  "webApplicationInfo": {
    "id": "<your-bot-app-id>",
    "resource": "https://graph.microsoft.com"
  }
}
```

> See the included `manifest.json` for the full template. Replace `<your-bot-app-id>` with your Azure AD app ID. Include two placeholder PNG icons (32×32 `outline.png` and 192×192 `color.png`).

#### 3d. Upload to the Org App Catalog

1. Package the manifest + icons into a `.zip` file.
2. In **Teams Admin Center** → **Manage apps** → **Upload new app** → select the zip.
3. Note the app's **App ID** — this is your `TEAMS_APP_CATALOG_ID`.

Or via Graph API:
```bash
POST /appCatalogs/teamsApps
Content-Type: application/zip
<zip-file-binary>

GET /appCatalogs/teamsApps?$filter=distributionMethod eq 'organization'
```

### 4. Python Environment

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

---

## Configuration

Copy the example env file and fill in your values:

```bash
cp .env.example .env
```

| Variable | Required | Description |
|---|---|---|
| `AZURE_TENANT_ID` | Yes | Your Azure AD tenant ID |
| `AZURE_CLIENT_ID` | Yes | App registration client ID |
| `AZURE_CLIENT_SECRET` | Yes | App registration client secret |
| `MEETING_ORGANIZER_ID` | Yes | Azure AD object-id of the user the meeting is created under |
| `BOT_APP_ID` | Yes | Azure AD app ID of the bot (may be same as `AZURE_CLIENT_ID`) |
| `BOT_APP_SECRET` | Yes | Client secret for the bot app |
| `TEAMS_APP_CATALOG_ID` | Yes | Teams app catalog ID (from org app catalog upload) |
| `BOT_SERVICE_URL` | No | Bot Connector URL (default: `https://smba.trafficmanager.net/amer/`) |
| `DEFAULT_TEAM_ID` | Yes* | Team group-id for channel mode |
| `DEFAULT_CHANNEL_ID` | Yes* | Channel id (e.g. `19:…@thread.tacv2`) for channel mode |
| `DEFAULT_RESPONDERS` | No | Comma-separated UPNs/object-ids (can override at CLI) |
| `ESCALATION_CHANNEL_ID` | No | Channel to cross-post escalation if nobody joins |
| `ESCALATION_TEAM_ID` | No | Team for escalation channel (defaults to `DEFAULT_TEAM_ID`) |
| `GRAPH_BASE_URL` | No | Defaults to `https://graph.microsoft.com/v1.0` |

> \* Required for channel mode (the default). If omitted, the script falls back to chat mode.

---

## Usage

```bash
# Channel mode (default) — post bridge details to a channel
python p1_bridge.py --title "P1 – Database outage (East US)"

# Specify team + channel at runtime
python p1_bridge.py \
    --title "P1 – Payment service degradation" \
    --team-id "b303db66-..." \
    --channel-id "19:abc123@thread.tacv2" \
    --notes "Customer-impacting. Revenue loss estimated."

# With escalation — cross-post if nobody joins within 5 min
python p1_bridge.py \
    --title "P1 – DNS resolution failure" \
    --escalation-channel-id "19:xyz@thread.tacv2"

# Custom escalation timeout (10 min)
python p1_bridge.py \
    --title "P1 – DB outage" \
    --escalation-channel-id "19:xyz@thread.tacv2" \
    --escalation-timeout 10

# Chat mode — create a group chat with responders
python p1_bridge.py \
    --title "P1 – DNS resolution failure" \
    --chat-mode \
    --responders alice@contoso.com bob@contoso.com

# Add users to a team during bridge creation
python p1_bridge.py \
    --title "P1 – DB outage" \
    --add-to-team "aaaabbbb-cccc-dddd-eeee-ffffffffffff" \
    --add-members dave@contoso.com eve@contoso.com

# Standalone membership — add late-joiners to an existing chat
python p1_bridge.py \
    --add-to-chat "19:abc123...@thread.v2" \
    --add-members frank@contoso.com

# Dry-run (no API calls)
python p1_bridge.py --title "P1 – test" --dry-run
```

### CLI Flags

| Flag | Short | Description |
|---|---|---|
| `--title` | `-t` | Incident title / meeting subject (required unless standalone membership mode) |
| `--channel-id` | | Target channel id (overrides `DEFAULT_CHANNEL_ID`) |
| `--team-id` | | Team group-id for channel mode (overrides `DEFAULT_TEAM_ID`) |
| `--chat-mode` | | Use chat mode — creates a group chat instead of posting to a channel |
| `--responders` | `-r` | Space-separated UPNs or object-ids (required in chat mode) |
| `--notes` | `-n` | Extra notes included in the message |
| `--duration` | | Meeting duration in minutes (default: 60) |
| `--escalation-channel-id` | | Channel to cross-post escalation if nobody joins |
| `--escalation-team-id` | | Team for escalation channel (defaults to `DEFAULT_TEAM_ID`) |
| `--escalation-timeout` | | Minutes to wait before escalating (default: 5) |
| `--add-to-team` | | Team group-id — add `--add-members` users to this team |
| `--add-to-chat` | | Chat id — add `--add-members` users to this existing group chat |
| `--add-members` | | UPNs or object-ids of users to add |
| `--member-role` | | Role for team membership: `member` (default) or `owner` |
| `--dry-run` | | Print configuration and exit |

---

## Architecture

```
┌──────────────────────────────────────────────────────────────┐
│                       p1_bridge.py                           │
│                   (CLI orchestrator)                          │
├──────────┬─────────┬────────┬────────────┬───────────────────┤
│          │         │        │            │                   │
│ graph_   │ meeting │ chat   │ bot_       │ team_             │
│ client   │ .py     │ .py    │ proactive  │ member            │
│ .py      │         │        │ .py        │ .py               │
│          │         │        │            │                   │
│ MSAL     │ Create  │ Create │ Install +  │ Add members       │
│ client   │ online  │ group  │ proactive  │ to teams /        │
│ creds    │ meeting │ chat   │ message    │ chats             │
│ + retry  │         │        │ + escalate │                   │
└──────────┴─────────┴────────┴────────────┴───────────────────┘
     │          │         │          │               │
     ▼          ▼         ▼          ▼               ▼
  Azure AD   Graph API  Graph    Bot Connector    Graph API
  (token)    (meeting)  (chat)   (messages)       (members)
                │
          retry.py ← centralised HTTP retry with
                     exponential back-off &
                     Retry-After support
```

### Flow (channel mode — default)

1. `graph_client.py` authenticates using client credentials (MSAL).
2. `meeting.py` calls `POST /users/{organizer}/onlineMeetings` to create the bridge.
3. `bot_proactive.py` installs the bot in the **team** via Graph beta API (with RSC consent), then sends bridge details as a proactive message to the target **channel**.
4. *(If escalation configured)* Polls meeting attendance reports every 30s for the timeout period. If nobody joins, sends an escalation Adaptive Card to the designated channel.
5. `team_member.py` (optional) adds users to a team or existing chat.

### Flow (chat mode — `--chat-mode`)

1–2. Same as above.
3. `chat.py` creates a group chat with all responders.
4. `bot_proactive.py` installs the bot in the **chat** via Graph beta API (with RSC consent), then sends bridge details as a proactive message.

### Retry behaviour

All HTTP calls (Graph API and Bot Connector) are routed through `retry.py`:

- **Retryable**: 429, 500, 502, 503, 504, plus `ConnectionError` / `Timeout`
- **Not retried**: 400, 401, 403, 404, 409 (returned/raised immediately)
- **Max retries**: 3 (configurable)
- **Back-off**: honours `Retry-After` header for 429/503; falls back to exponential back-off (`2^attempt` seconds)

---

## Project Structure

```
TeamsBot_PostChannelMessage/
├── .env.example        # Template — copy to .env and fill in
├── .gitignore
├── requirements.txt
├── manifest.json       # Teams app manifest (v1.17, RSC permissions)
├── color.png           # 192×192 bot icon
├── outline.png         # 32×32 bot icon
├── graph_client.py     # MSAL auth + Graph HTTP helpers (with retry)
├── retry.py            # Centralised HTTP retry with exponential back-off
├── meeting.py          # Create online meeting + check attendance
├── chat.py             # Create group chat
├── bot_proactive.py    # Proactive messaging + escalation via Bot Framework
├── team_member.py      # Add members to teams and chats
├── p1_bridge.py        # Main CLI orchestrator
└── README.md
```

---

## Permissions Summary

| Graph API Permission | Type | Used By | Purpose |
|---|---|---|---|
| `OnlineMeetings.ReadWrite.All` | Application | `meeting.py` | Create meetings on behalf of a user |
| `OnlineMeetingArtifact.Read.All` | Application | `meeting.py` | Read attendance reports for escalation |
| `Chat.Create` | Application | `chat.py` | Create group chats |
| `Chat.ReadWrite.All` | Application | `chat.py`, `team_member.py` | Add members to chats |
| `User.Read.All` | Application | `graph_client.py` | Resolve UPN → object-id |
| `TeamsAppInstallation.ReadWriteAndConsentSelfForTeam.All` | Application | `bot_proactive.py` | Install bot + RSC consent in teams |
| `TeamsAppInstallation.ReadWriteAndConsentSelfForChat.All` | Application | `bot_proactive.py` | Install bot + RSC consent in chats |
| `TeamMember.ReadWrite.All` | Application | `team_member.py` | Add/remove members from teams *(optional)* |

All permissions must be **admin-consented** in the Azure AD portal.

---

## Troubleshooting

| Issue | Fix |
|---|---|
| `Token acquisition failed` | Verify `AZURE_TENANT_ID`, `AZURE_CLIENT_ID`, `AZURE_CLIENT_SECRET` in `.env` |
| `403 Forbidden` on meeting creation | Ensure the application access policy is assigned and propagated (up to 24h) |
| `403` on chat creation | Ensure `Chat.Create` app permission is admin-consented |
| `400` on bot installation | Manifest may declare RSC but install call missing `consentedPermissionSet` — ensure you're on the latest code |
| `403` on bot installation in team | Ensure `TeamsAppInstallation.ReadWriteAndConsentSelfForTeam.All` is admin-consented |
| `403` on bot installation in chat | Ensure `TeamsAppInstallation.ReadWriteAndConsentSelfForChat.All` is admin-consented |
| `Bot Framework token acquisition failed` | Verify `BOT_APP_ID` and `BOT_APP_SECRET`; ensure Azure Bot resource is created |
| Proactive message `401` | Bot may not be properly installed; check `TEAMS_APP_CATALOG_ID` |
| Proactive message `403` | Bot's Teams channel may not be enabled; check Azure Bot → Channels |
| `409` on bot installation | Bot already installed — this is fine, handled automatically |
| `403` on adding team member | Ensure `TeamMember.ReadWrite.All` is admin-consented |
| Escalation not firing | Requires `OnlineMeetingArtifact.Read.All` to read attendance reports |
| Users don't see the chat | They must be licensed Teams users in the same tenant |
| Added to team but can't see channels | Team membership propagation can take a few seconds; private channels require separate membership |
