
"""
Microsoft Teams Internal (Unofficial) API - Python Client
==========================================================

Token Path ~/.teams_tokens.json
"""
import os
import re
import html as html_mod
import json
import time
import uuid
import logging
import hashlib
import base64
import secrets
import requests
import threading
import websocket  # pip install websocket-client
from urllib.parse import urlencode, quote, urlparse
from datetime import datetime, timedelta
from dataclasses import dataclass, field
from typing import Optional, List, Dict, Callable
from rich.console import Console
from rich.table import Table
from rich.panel import Panel
from rich.progress import Progress, SpinnerColumn, TextColumn
from rich import box
import questionary
from questionary import Style as QStyle

logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(name)s - %(levelname)s - %(message)s')
logger = logging.getLogger('TeamsAPI')

# ============================================================================
# CONSTANTS - Verified from live Teams web client session
# ============================================================================

TEAMS_CLIENT_ID = "4b3e8f46-56d3-427f-b1e2-d239b2ea6bca"
CONSUMER_TENANT = "9188040d-6c67-4c5b-b112-36a304b66dad"

# OAuth2 Endpoints
AUTH_AUTHORITY = "https://login.microsoftonline.com"
# /common for authorize URL — lets any account type (consumer or enterprise) log in
AUTH_AUTHORIZE = f"{AUTH_AUTHORITY}/common/oauth2/v2.0/authorize"
# Token endpoint defaults to /consumers; auto-switches to detected tenant if enterprise
AUTH_TOKEN_DEFAULT = f"{AUTH_AUTHORITY}/consumers/oauth2/v2.0/token"

# Skype Auth (used by Teams internally for chat service tokens)
SKYPE_AUTH_URL = "https://teams.live.com/api/auth/v1.0/authz/consumer"

# Initial auth scope (Teams web client uses ONLY these for the initial login)
# Additional scopes are acquired silently via refresh token later
INITIAL_SCOPE = "openid profile offline_access"

# Token scopes for different internal services (acquired via silent token refresh)
TOKEN_SCOPES = {
    "identity": "openid profile offline_access",
    "skype_chat": "service::api.fl.spaces.skype.com::MBI_SSL",
    "middle_tier": "https://mtsvc.fl.teams.microsoft.com/teams.mt.readwrite",
    "groups": "https://groupssvc.fl.teams.microsoft.com/teams.readwrite https://groupssvc.fl.teams.microsoft.com/teams.communities.export",
    "augloop": "https://augloop.office.com/v2",
    "profile_card": "LiveProfileCard.Access",
    "search": "https://searchsvc.fl.teams.microsoft.com/teams.search.readwrite",
    "openai": "https://teamsopenaisvc.fl.teams.microsoft.com/teams.readwrite",
    "events": "https://eventssvc.fl.teams.microsoft.com/teams.readwrite",
}

# REDIRECT_URI - Must match exactly what Microsoft registered for this client ID
REDIRECT_URI = "https://teams.live.com/v2"

# Internal Service Endpoints (from live Region Discovery GTM)
ENDPOINTS = {
    "chat_service": "https://msgapi.teams.live.com",
    "chat_service_afd": "https://teams.live.com/api/chatsvc/consumer",
    "chat_service_aggregator": "https://chatsvcagg.teams.microsoft.com",
    "middle_tier": "https://teams.live.com/api/mt",
    "groups_v2": "https://teams.live.com/api/groups",
    "presence": "https://presence.teams.live.com",
    "presence_ups": "https://teams.live.com/ups/global",
    "search": "https://teams.live.com/api/search",
    "search_legacy": "https://msgsearch.skype.com",
    "ams": "https://us-api.asm.skype.com",
    "ams_v2": "https://experimental-api.asm.skype.com",
    "user_intelligence": "https://teams.live.com/api/nss",
    "user_profile": "https://teams.microsoft.com/api/userprofilesvc/amer",
    "vault": "https://teams.live.com/api/datalayer/vault/graphql",
    "openai": "https://teams.live.com/api/openai",
    "events": "https://teams.live.com/api/events",
    "urlp": "https://urlp.asm.skype.com",
    "image_auth": "https://teams.live.com/api/mt/beta/imageauth/cookie",
}

# Trouter (real-time push notifications)
TROUTER_ALLOC_URL = "https://go.trouter.teams.microsoft.com/v4/a"
# PNH values from config-life.js (consumer web client config):
#   pnhTemplate: [{platform:[1454,1415], value:"TFLSkypeSpacesWeb_2.0"}]
#   pnhContext: [{platform:[1454,1415], value:"TFL"}]
PNH_APP_ID = "TeamsCDLWebWorker"
PNH_TEMPLATE_KEY = "TFLSkypeSpacesWeb_2.0"
PNH_CONTEXT = "TFL"

MESSAGE_TYPES = {
    "text": "Text",
    "rich_html": "RichText/Html",
    "media": "RichText/Media_GenericCard",
    "call_event": "Event/Call",
    "member_joined": "ThreadActivity/MemberJoined",
    "member_left": "ThreadActivity/MemberLeft",
    "topic_update": "ThreadActivity/TopicUpdate",
}

# ============================================================================
# DATA MODELS
# ============================================================================

@dataclass
class TeamsUser:
    mri: str
    display_name: str = ""
    email: str = ""
    user_type: str = "consumer"
    cid: str = ""

    @classmethod
    def from_mri(cls, mri: str, display_name: str = ""):
        user_type = "consumer"
        cid = ""
        if ":live:" in mri:
            user_type = "consumer"
            cid = mri.split(".")[-1] if ".cid." in mri else ""
        elif ":mss." in mri:
            user_type = "mss"
        elif ":orgid:" in mri:
            user_type = "orgid"
        return cls(mri=mri, display_name=display_name, user_type=user_type, cid=cid)


@dataclass
class TeamsMessage:
    id: str = ""
    message_type: str = "RichText/Html"
    content_type: str = "Text"
    content: str = ""
    creator: str = ""
    display_name: str = ""
    conversation_id: str = ""
    client_message_id: str = ""
    original_arrival_time: int = 0
    version: str = ""
    thread_type: str = ""
    properties: Dict = field(default_factory=dict)
    is_sent_by_current_user: bool = False

    def to_api_payload(self) -> Dict:
        payload = {
            "content": self.content,
            "messagetype": self.message_type,
            "contenttype": self.content_type,
            "clientmessageid": self.client_message_id or str(int(time.time() * 1000)) + str(uuid.uuid4().int)[:6],
        }
        if self.properties:
            payload["properties"] = self.properties
        return payload

    @classmethod
    def from_api_response(cls, data: Dict) -> 'TeamsMessage':
        return cls(
            id=data.get("id", ""),
            message_type=data.get("messagetype", data.get("messageType", "")),
            content_type=data.get("contenttype", data.get("contentType", "")),
            content=data.get("content", ""),
            creator=data.get("from", data.get("creator", "")),
            display_name=data.get("imdisplayname", data.get("imDisplayName", "")),
            conversation_id=data.get("conversationId", data.get("conversationid", "")),
            client_message_id=data.get("clientmessageid", data.get("clientMessageId", "")),
            original_arrival_time=data.get("originalarrivaltime", data.get("originalArrivalTime", 0)),
            version=data.get("version", ""),
            thread_type=data.get("threadType", data.get("threadtype", "")),
            properties=data.get("properties", {}),
        )


@dataclass
class TeamsConversation:
    id: str = ""
    type: str = "Chat"
    title: str = ""
    members: List[TeamsUser] = field(default_factory=list)
    last_message_time: int = 0
    thread_properties: Dict = field(default_factory=dict)
    version: int = 0
    product_thread_type: str = ""
    last_message: Dict = field(default_factory=dict)

    @classmethod
    def from_api_response(cls, data: Dict) -> 'TeamsConversation':
        thread_props = data.get("threadProperties", data.get("properties", {}))
        last_msg = data.get("lastMessage", {})
        return cls(
            id=data.get("id", ""),
            type=data.get("type", data.get("threadType", "Chat")),
            title=thread_props.get("topic", "") or data.get("chatTitle", ""),
            last_message_time=data.get("lastMessageTimeUtc", data.get("lastmessagetime", 0)),
            thread_properties=thread_props,
            version=data.get("version", 0),
            product_thread_type=thread_props.get("productThreadType", thread_props.get("threadType", "")),
            last_message=last_msg,
        )


@dataclass
class PresenceInfo:
    mri: str = ""
    availability: str = "Offline"
    activity: str = "Offline"
    device_type: str = ""
    last_active_time: str = ""
    status_message: str = ""


# ============================================================================
# PKCE HELPER - Required for Teams OAuth2 flow
# ============================================================================

class PKCE:
    """
    Proof Key for Code Exchange (RFC 7636).
    Teams web client (MSAL.js) uses S256 method.
    """

    @staticmethod
    def generate() -> tuple:
        """
        Generate a PKCE code_verifier and code_challenge pair.
        Returns:
            (code_verifier, code_challenge) tuple
        """
        # Generate 32 random bytes -> base64url encode -> 43 char verifier
        code_verifier = base64.urlsafe_b64encode(secrets.token_bytes(32)).rstrip(b'=').decode('ascii')
        # SHA256 hash the verifier -> base64url encode -> challenge
        digest = hashlib.sha256(code_verifier.encode('ascii')).digest()
        code_challenge = base64.urlsafe_b64encode(digest).rstrip(b'=').decode('ascii')
        return code_verifier, code_challenge


# ============================================================================
# TOKEN MANAGER - Fixed with PKCE support
# ============================================================================

class TokenManager:
    """
    Manages OAuth2 tokens for Teams internal APIs.
    Uses PKCE (S256) as required by the Teams web client flow.
    """

    def __init__(self, client_id: str = TEAMS_CLIENT_ID):
        self.client_id = client_id
        self._tokens: Dict[str, Dict] = {}
        self._refresh_token: Optional[str] = None
        self._skype_token: Optional[str] = None
        self._skype_token_expiry: int = 0
        self._user_mri: Optional[str] = None
        self._region_gtms: Optional[Dict] = None
        self._tenant_id: Optional[str] = None  # Auto-detected from JWT
        self._token_file = os.path.expanduser("~/.teams_tokens.json")

    @property
    def _token_url(self) -> str:
        """Token endpoint — uses detected tenant if enterprise, otherwise /consumers."""
        if self._tenant_id and self._tenant_id != CONSUMER_TENANT:
            return f"{AUTH_AUTHORITY}/{self._tenant_id}/oauth2/v2.0/token"
        return AUTH_TOKEN_DEFAULT

    @staticmethod
    def _detect_tenant_from_jwt(token_data: Dict) -> Optional[str]:
        """Extract tenant ID from id_token JWT (no signature verification needed)."""
        id_token = token_data.get("id_token", "")
        if not id_token:
            return None
        try:
            # JWT = header.payload.signature — we only need the payload
            payload_b64 = id_token.split('.')[1]
            # Fix base64 padding
            payload_b64 += '=' * (4 - len(payload_b64) % 4)
            payload = json.loads(base64.urlsafe_b64decode(payload_b64))
            tid = payload.get("tid")
            if tid:
                logger.info(f"Auto-detected tenant ID: {tid}")
                if tid == CONSUMER_TENANT:
                    logger.info("  → Consumer (personal Microsoft account)")
                else:
                    logger.info(f"  → Enterprise/Organization account")
                return tid
        except Exception as e:
            logger.debug(f"Could not extract tenant from id_token: {e}")
        return None

    @property
    def tenant_id(self) -> str:
        """Return detected tenant ID, falling back to consumer tenant."""
        return self._tenant_id or CONSUMER_TENANT

    @property
    def is_consumer(self) -> bool:
        """Check if this is a consumer (personal) account."""
        return self.tenant_id == CONSUMER_TENANT

        # PKCE state (generated fresh for each auth flow)
        self._code_verifier: Optional[str] = None
        self._code_challenge: Optional[str] = None
        self._auth_state: Optional[str] = None

    def get_auth_url(self, redirect_uri: str = REDIRECT_URI) -> str:
        """
        Generate OAuth2 authorization URL with PKCE challenge.
        This matches the exact flow used by the Teams web client (MSAL.js v3.30.0).
        """
        # Generate fresh PKCE pair
        self._code_verifier, self._code_challenge = PKCE.generate()
        self._auth_state = str(uuid.uuid4())

        params = {
            "client_id": self.client_id,
            "response_type": "code",
            "redirect_uri": redirect_uri,
            "response_mode": "query",
            "scope": INITIAL_SCOPE,
            "state": self._auth_state,
            "code_challenge": self._code_challenge,
            "code_challenge_method": "S256",
            "prompt": "select_account",
            "x-client-SKU": "msal.js.browser",
            "x-client-Ver": "3.30.0",
            "nonce": str(uuid.uuid4()),
            "client_info": "1",
        }
        return f"{AUTH_AUTHORIZE}?{urlencode(params)}"

    def authenticate_interactive(self, redirect_uri: str = REDIRECT_URI) -> Dict:
        """
        Interactive authentication flow:
        1. Opens browser for user login
        2. After login, user copies the full redirect URL before Teams JS consumes the code
        3. Extracts auth code from the URL
        4. Exchanges code + PKCE verifier for tokens
        """
        import webbrowser
        from urllib.parse import urlparse, parse_qs

        auth_url = self.get_auth_url(redirect_uri)

        print("\nOpening browser for Microsoft login...")
        print(f"If browser doesn't open, visit:\n{auth_url}\n")
        webbrowser.open(auth_url)

        print("After login, you'll be redirected to teams.live.com.")
        print("IMMEDIATELY copy the ENTIRE URL from the address bar")
        print("(before the Teams app finishes loading)\n")

        full_url = input("Paste the full redirect URL here: ").strip()
        if not full_url:
            raise Exception("Authentication failed - no URL provided")

        # Extract code from query string or fragment
        parsed = urlparse(full_url)
        params = parse_qs(parsed.query)
        if 'code' not in params and parsed.fragment:
            params = parse_qs(parsed.fragment)
        if 'code' not in params:
            raise Exception("Could not find 'code' in the URL. The Teams app may have consumed it.")

        auth_code = params['code'][0]
        print("Auth code extracted! Exchanging for tokens...")
        return self.exchange_code(auth_code, redirect_uri)

    def load_refresh_token(self, refresh_token: str):
        """Bootstrap session from a browser-extracted refresh token."""
        self._refresh_token = refresh_token
        self._save_tokens()
        logger.info("Refresh token loaded manually")

    def extract_refresh_token_from_browser(self) -> str:
        """
        Use Playwright to open teams.live.com, let the user log in,
        then extract the refresh token from localStorage automatically.
        """
        from playwright.sync_api import sync_playwright

        print("\nOpening browser for Microsoft Teams login...")
        print("Please log in with your Microsoft account.")
        print("The refresh token will be extracted automatically after login.\n")

        refresh_token = None

        with sync_playwright() as p:
            browser = p.chromium.launch(headless=False)
            context = browser.new_context()
            page = context.new_page()
            page.goto("https://teams.live.com", wait_until="commit", timeout=120000)

            # Wait for login to complete and Teams app to load (up to 5 minutes)
            for _ in range(600):
                try:
                    page.wait_for_timeout(500)
                    # Check if localStorage has a refresh token
                    rt = page.evaluate("""() => {
                        try {
                            const key = Object.keys(localStorage).find(k => k.includes('refreshtoken'));
                            if (key) {
                                const data = JSON.parse(localStorage.getItem(key));
                                return data.secret || null;
                            }
                        } catch(e) {}
                        return null;
                    }""")
                    if rt:
                        refresh_token = rt
                        logger.info("Refresh token extracted from browser localStorage")
                        break
                except Exception:
                    continue

            browser.close()

        if not refresh_token:
            raise Exception("Failed to extract refresh token (timeout or login failed)")

        self.load_refresh_token(refresh_token)
        return refresh_token

    def exchange_code(self, auth_code: str, redirect_uri: str = REDIRECT_URI) -> Dict:
        """
        Exchange authorization code for tokens.
        MUST include code_verifier for PKCE validation.
        """
        if not self._code_verifier:
            raise ValueError("No PKCE code_verifier available. Call get_auth_url() first.")

        data = {
            "client_id": self.client_id,
            "grant_type": "authorization_code",
            "code": auth_code,
            "redirect_uri": redirect_uri,
            "scope": INITIAL_SCOPE,
            "code_verifier": self._code_verifier,  # PKCE: This is the key fix!
        }

        # Origin header required - SPA client type
        headers = {"Origin": "https://teams.live.com"}
        resp = requests.post(self._token_url, data=data, headers=headers, timeout=30)
        resp.raise_for_status()
        token_data = resp.json()

        self._refresh_token = token_data.get("refresh_token")
        self._store_token("identity", token_data)

        # Auto-detect tenant from id_token JWT
        detected = self._detect_tenant_from_jwt(token_data)
        if detected:
            self._tenant_id = detected

        # Clear PKCE state (one-time use)
        self._code_verifier = None
        self._code_challenge = None

        self._save_tokens()
        logger.info("Successfully exchanged auth code for tokens (with PKCE)")
        return token_data

    def acquire_token_for_scope(self, scope: str) -> str:
        """Acquire a token for a specific service scope using refresh token."""
        if not self._refresh_token:
            raise ValueError("No refresh token available. Authenticate first.")

        # Check cache
        cached = self._tokens.get(scope)
        if cached and cached.get("expires_on", 0) > time.time() + 300:
            return cached["access_token"]

        data = {
            "client_id": self.client_id,
            "grant_type": "refresh_token",
            "refresh_token": self._refresh_token,
            "scope": scope,
        }

        # Origin header required - refresh token is issued for SPA client type
        headers = {"Origin": "https://teams.live.com"}
        resp = requests.post(self._token_url, data=data, headers=headers, timeout=30)
        if resp.status_code != 200:
            logger.error(f"Token request failed for scope: {scope[:80]}")
            logger.error(f"Response: {resp.text}")
            resp.raise_for_status()
        token_data = resp.json()

        if "refresh_token" in token_data:
            self._refresh_token = token_data["refresh_token"]

        # Auto-detect tenant on first token refresh if not yet known
        if not self._tenant_id:
            detected = self._detect_tenant_from_jwt(token_data)
            if detected:
                self._tenant_id = detected

        self._store_token(scope, token_data)
        self._save_tokens()

        logger.debug(f"Acquired token for scope: {scope[:50]}...")
        return token_data["access_token"]

    def get_skype_token(self) -> str:
        """
        Get the Skype token used for the chat messaging API.
        Flow: refresh_token -> Skype-scoped OAuth token -> Skype auth endpoint -> skypeToken
        """
        if self._skype_token and self._skype_token_expiry > time.time() + 300:
            return self._skype_token

        # Step 1: Get Skype-scoped OAuth token
        oauth_token = self.acquire_token_for_scope(TOKEN_SCOPES["skype_chat"])

        # Step 2: Exchange for Skype token via the consumer auth endpoint
        headers = {
            "Authorization": f"Bearer {oauth_token}",
            "Content-Type": "application/json",
            "Accept": "application/json",
        }

        resp = requests.post(SKYPE_AUTH_URL, headers=headers, json={}, timeout=30)
        if resp.status_code == 200:
            data = resp.json()
            logger.debug(f"Skype auth response keys: {list(data.keys())}")
            logger.debug(f"regionGtms: {json.dumps(data.get('regionGtms', {}), indent=2)[:1000]}")

            # skypeToken can be a string or a nested dict like {"skypeToken": "ey...", "expiresIn": ...}
            raw_skype = data.get("skypeToken", "")
            if isinstance(raw_skype, dict):
                logger.debug(f"skypeToken is dict with keys: {list(raw_skype.keys())}")
                self._skype_token = raw_skype.get("skypetoken", raw_skype.get("skypeToken", ""))
                self._skype_token_expiry = int(time.time()) + raw_skype.get("expiresIn", 86400)
                self._user_mri = raw_skype.get("skypeid", raw_skype.get("skypeId", ""))
            else:
                self._skype_token = raw_skype
                self._skype_token_expiry = data.get("expiry", int(time.time()) + 86400)
                self._user_mri = data.get("userId", data.get("skypeId", ""))
            # Store region GTMs (endpoint discovery) if available
            if "regionGtms" in data:
                self._region_gtms = data["regionGtms"]
            # Extract user MRI from skypeToken JWT if not in response
            if not self._user_mri and self._skype_token and isinstance(self._skype_token, str):
                try:
                    parts = self._skype_token.split(".")
                    if len(parts) >= 2:
                        payload = parts[1]
                        payload += "=" * (4 - len(payload) % 4)
                        decoded = json.loads(base64.b64decode(payload))
                        self._user_mri = decoded.get("skypeid", decoded.get("sub", ""))
                        logger.debug(f"Extracted user MRI from token: {self._user_mri}")
                except Exception as e:
                    logger.debug(f"Could not decode skype token for MRI: {e}")
            if not self._skype_token:
                logger.error(f"Skype auth response missing skypeToken. Keys: {list(data.keys())}")
                logger.error(f"Full response: {json.dumps(data)[:500]}")
            else:
                # Ensure MRI has the 8: prefix
                if self._user_mri and not self._user_mri.startswith("8:"):
                    self._user_mri = f"8:{self._user_mri}"
                logger.info(f"Acquired Skype token, user MRI: {self._user_mri}")
        else:
            logger.error(f"Skype auth failed: {resp.status_code} - {resp.text[:300]}")
            # Fallback: use OAuth token directly
            self._skype_token = oauth_token
            self._skype_token_expiry = int(time.time()) + 3600
            logger.warning(f"Using OAuth token as fallback")

        self._save_tokens()
        return self._skype_token

    def get_mt_token(self) -> str:
        """Get Middle Tier token."""
        return self.acquire_token_for_scope(TOKEN_SCOPES["middle_tier"])

    def get_groups_token(self) -> str:
        """Get Groups service token."""
        return self.acquire_token_for_scope(TOKEN_SCOPES["groups"])

    def get_search_token(self) -> str:
        """Get Search service token."""
        return self.acquire_token_for_scope(TOKEN_SCOPES["search"])

    @property
    def user_mri(self) -> str:
        return self._user_mri or ""

    @property
    def region_gtms(self) -> Dict:
        return self._region_gtms or {}

    def _store_token(self, scope: str, data: Dict):
        expires_in = data.get("expires_in", 3600)
        self._tokens[scope] = {
            "access_token": data["access_token"],
            "expires_on": time.time() + expires_in,
            "scope": data.get("scope", scope),
            "token_type": data.get("token_type", "Bearer"),
        }

    def _save_tokens(self):
        save_data = {
            "refresh_token": self._refresh_token,
            "skype_token": self._skype_token,
            "skype_token_expiry": self._skype_token_expiry,
            "user_mri": self._user_mri,
            "region_gtms": self._region_gtms,
            "tenant_id": self._tenant_id,
            "tokens": {k: {kk: vv for kk, vv in v.items()} for k, v in self._tokens.items()},
        }
        with open(self._token_file, 'w') as f:
            json.dump(save_data, f, indent=2)
        logger.debug("Tokens saved to disk")

    def load_tokens(self) -> bool:
        if not os.path.exists(self._token_file):
            return False
        try:
            with open(self._token_file, 'r') as f:
                data = json.load(f)
            self._refresh_token = data.get("refresh_token")
            self._skype_token = data.get("skype_token")
            self._skype_token_expiry = data.get("skype_token_expiry", 0)
            self._user_mri = data.get("user_mri")
            self._region_gtms = data.get("region_gtms")
            self._tenant_id = data.get("tenant_id")
            self._tokens = data.get("tokens", {})
            if self._tenant_id:
                logger.info(f"Tokens loaded from disk (tenant: {self._tenant_id})")
            else:
                logger.info("Tokens loaded from disk (tenant: not yet detected, will detect on next token refresh)")
            return bool(self._refresh_token)
        except Exception as e:
            logger.error(f"Failed to load tokens: {e}")
            return False


# ============================================================================
# CHAT SERVICE
# ============================================================================

class ChatService:
    def __init__(self, token_manager: TokenManager, endpoint_id: Optional[str] = None):
        self.token_manager = token_manager
        gtms = token_manager.region_gtms
        # Use AFD endpoint for consumer Teams (chatServiceAfd), fallback to chatService
        self.base_url = gtms.get("chatServiceAfd", gtms.get("chatService", ENDPOINTS["chat_service_afd"]))
        self.msg_url = gtms.get("chatService", ENDPOINTS["chat_service"])
        self.session = requests.Session()
        self._registration_token = None
        self._endpoint_id = endpoint_id or str(uuid.uuid4())
        # Register endpoint via AFD (includes TrouterPush subscriptions)
        self._register_endpoint()

    def _register_endpoint(self):
        """Register endpoint with chat service and create TrouterPush subscription.

        Consumer accounts return 410 on PUT V2, so we try:
          1. PUT /v1/users/ME/endpoints/{id} (Skype consumer style)
          2. POST /v1/users/ME/endpoints (create new, let server assign)
          3. PUT /V2/users/ME/endpoints/{id} (enterprise fallback)
        """
        skype_token = self.token_manager.get_skype_token()
        headers = {
            "Authentication": f"skypetoken={skype_token}",
            "Content-Type": "application/json",
            "BehaviorOverride": "redirectAs404",
        }
        interested_resources = [
            "/v1/users/ME/conversations/ALL/properties",
            "/v1/users/ME/conversations/ALL/properties?view=consumptionHorizon",
            "/v1/users/ME/conversations/ALL/messages",
            "/v1/threads/ALL",
        ]
        ep_payload = {
            "id": self._endpoint_id,
            "endpointFeatures": "Agent,Presence2015,MessageProperties,CustomUserProperties,NotificationStream,SupportsReadReceipts,AlwaysSendPush,SupportsSkipRosterFromThreads",
            "subscriptions": [
                {"channelType": "TrouterPush", "interestedResources": interested_resources},
                {"channelType": "pushNotification", "interestedResources": interested_resources},
            ],
        }

        # Methods to try: (method, path_template, label)
        attempts = [
            ("PUT",  "/v1/users/ME/endpoints/{id}", "PUT v1"),
            ("POST", "/v1/users/ME/endpoints",      "POST v1"),
            ("PUT",  "/V2/users/ME/endpoints/{id}",  "PUT V2"),
        ]
        urls_to_try = [self.base_url, self.msg_url]

        for base in urls_to_try:
            for method, path_tpl, label in attempts:
                path = path_tpl.replace("{id}", self._endpoint_id)
                url = f"{base}{path}"
                logger.info(f"ChatService {label}: {url}")
                try:
                    if method == "PUT":
                        resp = self.session.put(url, headers=headers, json=ep_payload, timeout=30)
                    else:
                        resp = self.session.post(url, headers=headers, json=ep_payload, timeout=30)
                    if resp.status_code in (200, 201):
                        reg_token = resp.headers.get("Set-RegistrationToken", "")
                        if reg_token:
                            self._registration_token = reg_token.split(";")[0] if ";" in reg_token else reg_token
                        logger.info(f"ChatService endpoint OK ({label} {resp.status_code})")
                        logger.info(f"  RegistrationToken: {self._registration_token[:80] if self._registration_token else 'NONE'}")
                        try:
                            body = resp.json()
                            logger.info(f"  Response: {str(body)[:200]}")
                        except Exception:
                            pass
                        return  # Success
                    else:
                        logger.warning(f"ChatService {label} → {resp.status_code} at {base}")
                except Exception as e:
                    logger.warning(f"ChatService {label} error at {base}: {e}")
        logger.error("ChatService endpoint registration failed on ALL attempts — TrouterPush may not work")

    def _get_headers(self) -> Dict:
        skype_token = self.token_manager.get_skype_token()
        headers = {
            "Authentication": f"skypetoken={skype_token}",
            "Content-Type": "application/json",
            "Accept": "application/json",
            "BehaviorOverride": "redirectAs404",
        }
        if self._registration_token:
            headers["RegistrationToken"] = self._registration_token
        return headers

    def get_conversations(self, start_time: int = 0, page_size: int = 25,
                          view: str = "msnp24Equivalent") -> List[TeamsConversation]:
        params = {
            "startTime": start_time,
            "pageSize": page_size,
            "view": view,
            "targetType": "Thread|Passport|Skype|Lync|NotificationStream",
        }
        # Try AFD endpoint first, fallback to msgapi
        url = f"{self.base_url}/v1/users/ME/conversations"
        resp = self.session.get(url, headers=self._get_headers(), params=params, timeout=30)
        if resp.status_code != 200 and self.base_url != self.msg_url:
            logger.info(f"AFD returned {resp.status_code}, trying msgapi...")
            url = f"{self.msg_url}/v1/users/ME/conversations"
            resp = self.session.get(url, headers=self._get_headers(), params=params, timeout=30)
        resp.raise_for_status()
        data = resp.json()
        conversations = [TeamsConversation.from_api_response(c) for c in data.get("conversations", [])]
        # Resolve display names
        conversations = self.resolve_display_names(conversations, self.token_manager.user_mri)
        logger.info(f"Fetched {len(conversations)} conversations")
        return conversations

    def resolve_display_names(self, conversations: List[TeamsConversation],
                              user_mri: str) -> List[TeamsConversation]:
        """
        Resolve friendly display names for conversations.
        - Group chats: use topic
        - 1:1 chats: resolve from messages
        - Streams: label by type
        - Meetings: use topic or label
        """
        STREAM_LABELS = {
            "streamofnotifications": "Notifications",
            "streamofcalllogs": "Call Logs",
            "streamofbookmarks": "Bookmarks",
            "streamofgeneric": "General",
        }

        for conv in conversations:
            thread_type = conv.thread_properties.get("threadType", "")
            product_type = conv.product_thread_type

            # Already has a topic (group chats)
            if conv.title:
                continue

            # Stream types
            if thread_type in STREAM_LABELS:
                conv.title = STREAM_LABELS[thread_type]
                continue

            # Special IDs (48:calllogs, 48:generic, etc.)
            if conv.id.startswith("48:"):
                conv.title = STREAM_LABELS.get(thread_type, conv.id.split(":")[1].title())
                continue

            # Meeting without topic
            if thread_type == "meeting" or product_type == "Meeting":
                conv.title = "Meeting"
                continue

            # 1:1 chat - try lastMessage.imdisplayname first
            if product_type == "OneToOneChat" or thread_type == "chat":
                last_msg = conv.last_message
                last_from = last_msg.get("from", "")
                last_name = last_msg.get("imdisplayname", "")

                # If last message was NOT from current user, use that name
                if last_name and user_mri and user_mri not in last_from:
                    conv.title = last_name
                    continue

                # Fetch a few messages to find the other person's name
                try:
                    result = self.get_messages(conv.id, page_size=10)
                    messages = result.get("messages", []) if isinstance(result, dict) else result
                    other_names = set()
                    for msg in messages:
                        if isinstance(msg, TeamsMessage):
                            msg_from = msg.creator
                            msg_name = msg.display_name
                        elif isinstance(msg, dict):
                            msg_from = msg.get("from", msg.get("creator", ""))
                            msg_name = msg.get("imdisplayname", msg.get("imDisplayName", ""))
                        else:
                            continue
                        if msg_name and user_mri and user_mri not in msg_from:
                            other_names.add(msg_name)
                    if other_names:
                        conv.title = ", ".join(sorted(other_names))
                        continue
                except Exception as e:
                    logger.debug(f"Could not fetch messages for {conv.id[:30]}: {e}")

            # Final fallback
            if not conv.title:
                conv.title = conv.id[:30] + "..."

        return conversations

    def get_messages(self, conversation_id: str, page_size: int = 50,
                     start_time: int = 0, sync_state: str = None) -> Dict:
        params = {"pageSize": page_size, "view": "superchat"}
        if start_time:
            params["startTime"] = start_time
        if sync_state:
            params["syncState"] = sync_state
        url = f"{self.base_url}/v1/users/ME/conversations/{quote(conversation_id)}/messages"
        resp = self.session.get(url, headers=self._get_headers(), params=params)
        resp.raise_for_status()
        data = resp.json()
        messages = [TeamsMessage.from_api_response(m) for m in data.get("messages", [])]
        return {"messages": messages, "_metadata": data.get("_metadata", {})}

    def send_message(self, conversation_id: str, content: str,
                     message_type: str = "RichText/Html",
                     mentions: List[Dict] = None,
                     properties: Dict = None) -> TeamsMessage:
        client_msg_id = str(int(time.time() * 10000)) + str(uuid.uuid4().int)[:6]
        payload = {
            "content": content,
            "messagetype": message_type,
            "contenttype": "text",
            "clientmessageid": client_msg_id,
            "imdisplayname": "",
            "properties": properties or {},
        }
        if message_type == "RichText/Html" and not content.startswith("<"):
            payload["content"] = f"<p>{content}</p>"
        if mentions:
            payload["properties"]["mentions"] = json.dumps(mentions)
        url = f"{self.base_url}/v1/users/ME/conversations/{quote(conversation_id)}/messages"
        resp = self.session.post(url, headers=self._get_headers(), json=payload)
        resp.raise_for_status()
        result = resp.json()
        logger.info(f"Message sent to {conversation_id[:30]}...")
        return TeamsMessage.from_api_response(result)

    def send_reply(self, conversation_id: str, parent_message_id: str,
                   content: str, message_type: str = "RichText/Html") -> TeamsMessage:
        client_msg_id = str(int(time.time() * 10000)) + str(uuid.uuid4().int)[:6]
        payload = {
            "content": content if content.startswith("<") else f"<p>{content}</p>",
            "messagetype": message_type,
            "contenttype": "text",
            "clientmessageid": client_msg_id,
            "properties": {"replyChainMessageId": parent_message_id},
        }
        url = f"{self.base_url}/v1/users/ME/conversations/{quote(conversation_id)}/messages"
        resp = self.session.post(url, headers=self._get_headers(), json=payload)
        resp.raise_for_status()
        return TeamsMessage.from_api_response(resp.json())

    def edit_message(self, conversation_id: str, message_id: str, new_content: str) -> Dict:
        payload = {
            "content": new_content if new_content.startswith("<") else f"<p>{new_content}</p>",
            "messagetype": "RichText/Html",
            "contenttype": "text",
            "skypeeditedid": message_id,
        }
        url = f"{self.base_url}/v1/users/ME/conversations/{quote(conversation_id)}/messages/{message_id}"
        resp = self.session.put(url, headers=self._get_headers(), json=payload)
        resp.raise_for_status()
        return resp.json()

    def delete_message(self, conversation_id: str, message_id: str) -> bool:
        url = f"{self.base_url}/v1/users/ME/conversations/{quote(conversation_id)}/messages/{message_id}"
        resp = self.session.delete(url, headers=self._get_headers())
        return resp.status_code in (200, 204)

    def send_typing_indicator(self, conversation_id: str) -> bool:
        payload = {"messagetype": "Control/Typing", "contenttype": "Application/Message", "content": ""}
        url = f"{self.base_url}/v1/users/ME/conversations/{quote(conversation_id)}/messages"
        resp = self.session.post(url, headers=self._get_headers(), json=payload)
        return resp.status_code == 201

    def set_consumption_horizon(self, conversation_id: str, message_id: str, timestamp: int = None) -> bool:
        if timestamp is None:
            timestamp = int(time.time() * 1000)
        url = f"{self.base_url}/v1/users/ME/conversations/{quote(conversation_id)}/properties"
        payload = {"consumptionhorizon": f"{timestamp};{timestamp};{message_id}"}
        resp = self.session.put(url, headers=self._get_headers(), params={"name": "consumptionhorizon"}, json=payload)
        return resp.status_code == 200

    def add_reaction(self, conversation_id: str, message_id: str, emoji: str = "like") -> bool:
        payload = {
            "messagetype": "Control/SetProperty",
            "content": json.dumps({
                "key": "emotions",
                "value": json.dumps([{
                    "key": emoji,
                    "users": [{"mri": self.token_manager.user_mri, "time": int(time.time() * 1000)}]
                }])
            }),
        }
        url = f"{self.base_url}/v1/users/ME/conversations/{quote(conversation_id)}/messages/{message_id}/properties"
        resp = self.session.put(url, headers=self._get_headers(), json=payload, params={"name": "emotions"})
        return resp.status_code == 200

    def create_chat(self, member_mris: List[str], topic: str = "", message: str = None) -> str:
        user_mri = self.token_manager.user_mri
        members = [{"id": mri, "role": "Admin"} for mri in member_mris if mri]
        if user_mri and not any(m["id"] == user_mri for m in members):
            members.append({"id": user_mri, "role": "Admin"})
        # Validate all MRIs
        for m in members:
            if not m["id"] or not m["id"][0].isdigit() or ":" not in m["id"]:
                logger.error(f"Invalid MRI in members: '{m['id']}' - user_mri is '{user_mri}'")
                raise ValueError(f"Invalid MRI: '{m['id']}'. Check that user_mri is set correctly.")
        payload = {
            "members": members,
            "properties": {
                "threadType": "chat",
                "chatFilesIndexId": "2",
                "fixedRoster": "true",
            },
        }
        logger.debug(f"Create chat payload: {json.dumps(payload)}")
        thread_id = None
        for url in [f"{self.base_url}/v1/threads", f"{self.msg_url}/v1/threads"]:
            resp = self.session.post(url, headers=self._get_headers(), json=payload, timeout=30)
            if resp.status_code in (200, 201):
                thread_id = resp.headers.get("Location", "").split("/")[-1]
                logger.info(f"Created chat: {thread_id}")
                break
            else:
                logger.warning(f"Create thread {url}: {resp.status_code} - {resp.text[:300]}")
        if not thread_id:
            raise Exception(f"Failed to create chat: {resp.status_code} - {resp.text[:300]}")
        if topic and thread_id:
            try:
                self.set_topic(thread_id, topic)
            except Exception as e:
                logger.warning(f"Could not set topic: {e}")
        if message and thread_id:
            self.send_message(thread_id, message)
        return thread_id

    def add_member(self, conversation_id: str, member_mri: str, role: str = "User") -> bool:
        payload = {"id": member_mri, "role": role}
        url = f"{self.base_url}/v1/threads/{quote(conversation_id)}/members/{quote(member_mri)}"
        resp = self.session.put(url, headers=self._get_headers(), json=payload)
        return resp.status_code in (200, 201)

    def remove_member(self, conversation_id: str, member_mri: str) -> bool:
        url = f"{self.base_url}/v1/threads/{quote(conversation_id)}/members/{quote(member_mri)}"
        resp = self.session.delete(url, headers=self._get_headers())
        return resp.status_code in (200, 204)

    def set_topic(self, conversation_id: str, topic: str) -> bool:
        url = f"{self.base_url}/v1/threads/{quote(conversation_id)}/properties"
        payload = {"topic": topic}
        resp = self.session.put(url, headers=self._get_headers(), params={"name": "topic"}, json=payload)
        return resp.status_code == 200


# ============================================================================
# MIDDLE TIER SERVICE
# ============================================================================

class MiddleTierService:
    def __init__(self, token_manager: TokenManager):
        self.token_manager = token_manager
        self.base_url = ENDPOINTS["middle_tier"]
        self.session = requests.Session()

    def _get_headers(self) -> Dict:
        token = self.token_manager.get_mt_token()
        return {
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/json",
            "Accept": "application/json",
        }

    def get_tenants(self) -> List[Dict]:
        url = f"{self.base_url}/beta/users/tenantsv2"
        resp = self.session.get(url, headers=self._get_headers())
        resp.raise_for_status()
        return resp.json().get("tenantInfo", [])

    def get_user_profile(self, user_mri: str = "ME") -> Dict:
        url = f"{self.base_url}/beta/users/{quote(user_mri)}/properties"
        resp = self.session.get(url, headers=self._get_headers())
        resp.raise_for_status()
        return resp.json()


# ============================================================================
# PRESENCE SERVICE
# ============================================================================

class PresenceService:
    def __init__(self, token_manager: TokenManager):
        self.token_manager = token_manager
        self.base_url = ENDPOINTS["presence"]
        self.session = requests.Session()
        self.session.headers.update({
            "x-ms-client-consumer-type": "teams4life",
        })

    def _get_headers(self) -> Dict:
        skype_token = self.token_manager.get_skype_token()
        return {
            "X-Skypetoken": skype_token,
            "Content-Type": "application/json",
            "x-ms-client-consumer-type": "teams4life",
        }

    def get_presence(self, user_mris: List[str]) -> List[PresenceInfo]:
        payload = [{"mri": mri} for mri in user_mris]
        url = f"{self.base_url}/v1/presence/getpresence/"
        resp = self.session.post(url, headers=self._get_headers(), json=payload, timeout=30)
        resp.raise_for_status()
        result = []
        for item in resp.json():
            p = item.get("presence", {})
            result.append(PresenceInfo(
                mri=item.get("mri", ""),
                availability=p.get("availability", "Offline"),
                activity=p.get("activity", "Offline"),
                device_type=p.get("deviceType", ""),
                last_active_time=p.get("lastActiveTime", ""),
            ))
        return result

    def set_presence(self, availability: str = "Available", activity: str = "Available") -> bool:
        payload = {"availability": availability, "activity": activity}
        url = f"{self.base_url}/v1/me/forceavailability/"
        resp = self.session.put(url, headers=self._get_headers(), json=payload, timeout=30)
        return resp.status_code == 200

    def set_status_message(self, message: str, expiry_minutes: int = 0) -> bool:
        payload = {"statusMessage": {"message": {"content": message, "contentType": "text"}}}
        if expiry_minutes > 0:
            expiry = datetime.utcnow() + timedelta(minutes=expiry_minutes)
            payload["statusMessage"]["expiry"] = {"dateTime": expiry.isoformat() + "Z", "timeZone": "UTC"}
        url = f"{self.base_url}/v1/me/publishnote/"
        resp = self.session.put(url, headers=self._get_headers(), json=payload, timeout=30)
        return resp.status_code == 200


# ============================================================================
# SEARCH SERVICE
# ============================================================================

class SearchService:
    """Search through conversation messages locally."""

    def __init__(self, token_manager: TokenManager, chat_service: 'ChatService' = None):
        self.token_manager = token_manager
        self.chat_service = chat_service

    def search_messages(self, query: str, top: int = 25) -> List[Dict]:
        """Search messages across recent conversations."""
        if not self.chat_service:
            return []
        query_lower = query.lower()
        results = []
        # Get recent conversations
        convos = self.chat_service.get_conversations(page_size=25)
        # Filter to actual chats (skip streams)
        chat_convos = [c for c in convos if c.thread_properties.get("threadType") in ("chat", "meeting")]
        for conv in chat_convos:
            try:
                data = self.chat_service.get_messages(conv.id, page_size=30)
                messages = data.get("messages", []) if isinstance(data, dict) else data
                for msg in messages:
                    if isinstance(msg, TeamsMessage):
                        # Skip system/control messages
                        if msg.message_type.startswith("Control/") or msg.message_type.startswith("Event/") or msg.message_type.startswith("ThreadActivity/"):
                            continue
                        # Clean: strip HTML, decode entities, normalize whitespace
                        content = re.sub(r'<[^>]+>', ' ', msg.content)
                        content = html_mod.unescape(content)
                        content = re.sub(r'\s+', ' ', content).strip()
                        if not content:
                            continue
                        if query_lower in content.lower():
                            results.append({
                                "content": content,
                                "sender": msg.display_name or "Unknown",
                                "conversation": conv.title,
                                "time": msg.original_arrival_time,
                            })
            except Exception:
                continue
            if len(results) >= top:
                break
        return results[:top]


# ============================================================================
# CONTACTS SERVICE
# ============================================================================

class ContactsService:
    """Fetch the full Skype/Teams buddy list."""

    CONTACTS_ENDPOINTS = [
        "https://contacts.skype.com/contacts/v2/users/self",
        "https://edge.skype.com/contacts/v2/users/self",
        "https://contacts.skype.com/contacts/v2/users/self/contacts",
    ]

    def __init__(self, token_manager: TokenManager):
        self.token_manager = token_manager
        self.session = requests.Session()
        self._cached_contacts: List[Dict] = []

    def _get_headers(self) -> Dict:
        skype_token = self.token_manager.get_skype_token()
        return {
            "X-Skypetoken": skype_token,
            "Accept": "application/json",
        }

    def _get_headers_alt(self) -> Dict:
        skype_token = self.token_manager.get_skype_token()
        return {
            "Authentication": f"skypetoken={skype_token}",
            "Accept": "application/json",
        }

    def fetch_contacts(self, force_refresh: bool = False) -> List[Dict]:
        """
        Fetch the full contacts/buddy list.
        Returns list of dicts with keys: displayName, mri
        Falls back to extracting contacts from recent conversations if API fails.
        """
        if self._cached_contacts and not force_refresh:
            return self._cached_contacts
        for url in self.CONTACTS_ENDPOINTS:
            for get_h in (self._get_headers, self._get_headers_alt):
                try:
                    resp = self.session.get(url, headers=get_h(), timeout=30)
                    if resp.status_code == 200:
                        data = resp.json()
                        contacts = self._parse_contacts_response(data)
                        if contacts:
                            self._cached_contacts = contacts
                            logger.info(f"Fetched {len(contacts)} contacts from {url}")
                            return contacts
                except Exception as e:
                    logger.debug(f"Contacts endpoint {url} failed: {e}")
                    continue
        logger.info("Contacts API unavailable, will use conversation-based contacts")
        return []

    def _parse_contacts_response(self, data: Dict) -> List[Dict]:
        """Parse various contacts API response formats."""
        contacts = []
        seen_mris = set()
        # Format 1: {"groups": [{"id": "TflContacts", "buddies": [...]}]}
        for group in data.get("groups", []):
            for buddy in group.get("buddies", []):
                mri = buddy.get("mri", "")
                name = buddy.get("displayName", buddy.get("display_name", ""))
                if mri and mri not in seen_mris and name:
                    contacts.append({"displayName": name, "mri": mri})
                    seen_mris.add(mri)
        # Format 2: {"contacts": [{"mri": "...", "displayName": "..."}]}
        for c in data.get("contacts", []):
            mri = c.get("mri", c.get("id", ""))
            name = c.get("displayName", c.get("display_name", c.get("name", {}).get("first", "")))
            if mri and mri not in seen_mris and name:
                contacts.append({"displayName": name, "mri": mri})
                seen_mris.add(mri)
        # Format 3: direct list
        if isinstance(data, list):
            for c in data:
                mri = c.get("mri", c.get("id", ""))
                name = c.get("displayName", c.get("display_name", ""))
                if mri and mri not in seen_mris and name:
                    contacts.append({"displayName": name, "mri": mri})
                    seen_mris.add(mri)
        contacts.sort(key=lambda x: x["displayName"].lower())
        return contacts

    def get_contacts_from_conversations(self, chat_service: 'ChatService') -> List[Dict]:
        """Extract contacts from recent conversation messages."""
        contacts = []
        seen = set()
        user_mri = self.token_manager.user_mri
        convos = chat_service.get_conversations(page_size=30)
        chat_convos = [c for c in convos if c.thread_properties.get("threadType") in ("chat", "meeting")
                       or c.product_thread_type in ("OneToOneChat", "Chat", "Meeting")]
        for conv in chat_convos:
            try:
                data = chat_service.get_messages(conv.id, page_size=15)
                messages = data.get("messages", []) if isinstance(data, dict) else data
                for msg in messages:
                    if isinstance(msg, TeamsMessage):
                        msg_from = msg.creator
                        msg_name = msg.display_name
                    elif isinstance(msg, dict):
                        msg_from = msg.get("from", msg.get("creator", ""))
                        msg_name = msg.get("imdisplayname", "")
                    else:
                        continue
                    mri = msg_from.split("/")[-1] if "/" in msg_from else msg_from
                    if msg_name and mri and mri not in seen and user_mri not in mri:
                        if mri.startswith("8:"):
                            contacts.append({"displayName": msg_name, "mri": mri})
                            seen.add(mri)
            except Exception:
                continue
        contacts.sort(key=lambda x: x["displayName"].lower())
        return contacts

    def get_all_contacts(self, chat_service: 'ChatService') -> List[Dict]:
        """Get contacts: try API first, merge with conversation-extracted contacts."""
        api_contacts = self.fetch_contacts()
        conv_contacts = self.get_contacts_from_conversations(chat_service)
        seen_mris = {c["mri"] for c in api_contacts}
        merged = list(api_contacts)
        for c in conv_contacts:
            if c["mri"] not in seen_mris:
                merged.append(c)
                seen_mris.add(c["mri"])
        merged.sort(key=lambda x: x["displayName"].lower())
        return merged


# ============================================================================
# MEDIA SERVICE (AMS)
# ============================================================================

class MediaService:
    def __init__(self, token_manager: TokenManager):
        self.token_manager = token_manager
        self.base_url = ENDPOINTS["ams"]
        self.session = requests.Session()

    def _get_headers(self) -> Dict:
        skype_token = self.token_manager.get_skype_token()
        return {"Authorization": f"skype_token {skype_token}", "Accept": "application/json"}

    def upload_file(self, conversation_id: str, file_path: str, file_name: str = None) -> Dict:
        if file_name is None:
            file_name = os.path.basename(file_path)
        payload = {"type": "sharing/file", "filename": file_name, "permissions": {conversation_id: ["read"]}}
        url = f"{self.base_url}/v1/objects"
        resp = self.session.post(url, headers=self._get_headers(), json=payload)
        resp.raise_for_status()
        object_id = resp.json().get("id", "")
        with open(file_path, 'rb') as f:
            upload_headers = self._get_headers()
            upload_headers["Content-Type"] = "application/octet-stream"
            upload_url = f"{self.base_url}/v1/objects/{object_id}/content/original"
            resp = self.session.put(upload_url, headers=upload_headers, data=f)
            resp.raise_for_status()
        logger.info(f"Uploaded file: {file_name} (object_id: {object_id})")
        return {"object_id": object_id, "file_name": file_name}

    def download_file(self, object_id: str, save_path: str) -> str:
        url = f"{self.base_url}/v1/objects/{object_id}/content/original"
        resp = self.session.get(url, headers=self._get_headers(), stream=True)
        resp.raise_for_status()
        with open(save_path, 'wb') as f:
            for chunk in resp.iter_content(chunk_size=8192):
                f.write(chunk)
        logger.info(f"Downloaded file to: {save_path}")
        return save_path


# ============================================================================
# TROUTER REAL-TIME LISTENER
# ============================================================================

class TrouterService:
    """
    Implements Microsoft Trouter WebSocket/XHR-polling push notifications.
    Protocol:
      1. POST /v4/a  -> get surl, socketio, connectparams, ttl
      2. POST registrar  -> register TROUTER transport
      3. socket.io connect to socketio URL  -> receive push messages
    """

    def __init__(self, token_manager: TokenManager, endpoint_id: Optional[str] = None):
        self.token_manager = token_manager
        self._session = requests.Session()
        self._running = False
        self._thread: Optional[threading.Thread] = None
        self._on_message_cb: Optional[Callable] = None
        self._client_id = str(uuid.uuid4()).replace("-", "")[:12]
        self._endpoint_id = endpoint_id or str(uuid.uuid4())  # shared with ChatService for TrouterPush routing
        self._alloc_result: Dict = {}
        self._connect_attempt = 0

    def set_message_callback(self, cb: Callable):
        """cb(url: str, body: str, headers: dict)"""
        self._on_message_cb = cb

    # -- Step 1: Allocate --
    def _allocate(self) -> Dict:
        self._connect_attempt += 1
        skype_token = self.token_manager.get_skype_token()
        params = {
            "cor_id": str(uuid.uuid4()),
            "con_num": f"{self._client_id}_{self._connect_attempt}",
        }
        url = f"{TROUTER_ALLOC_URL}?{urlencode(params)}"
        resp = self._session.post(
            url,
            headers={
                "Content-Type": "text/plain",
                "X-Skypetoken": skype_token,
                "X-MS-Migration": "True",
                "Accept": "application/json",
            },
            timeout=30,
        )
        resp.raise_for_status()
        data = resp.json()
        self._alloc_result = data
        logger.info(f"Trouter allocated. Connection ID: {data.get('id', 'N/A')}")
        logger.info(f"  socketio: {data.get('socketio', 'MISSING')}")
        logger.info(f"  surl: {data.get('surl', 'MISSING')}")
        logger.info(f"  registrarUrl: {data.get('registrarUrl', 'MISSING')}")
        logger.info(f"  connectparams: {str(data.get('connectparams', {}))[:200]}")
        logger.info(f"  alloc keys: {list(data.keys())}")
        return data

    # -- Step 2: Register (after trouter.connected) --

    def _register(self, alloc: Dict, connected_url: str = "") -> bool:
        surl = alloc.get("surl", "")
        if not surl and not connected_url:
            logger.error("No surl in alloc response and no connectedUrl — cannot register")
            return False
        # Prefer connectedUrl from trouter.connected event; fall back to surl from alloc
        trouter_path = connected_url or surl
        logger.info(f"Trouter path for registration: {trouter_path[:100]}")
        # Build registrar URL from alloc response
        registrar_raw = alloc.get("registrarUrl", "")
        if registrar_raw:
            if registrar_raw.startswith("https://"):
                registrar_url = registrar_raw
            else:
                registrar_url = f"https://{registrar_raw}/v3/registrations"
        else:
            registrar_url = "https://teams.microsoft.com/registrar/prod/v2/registrations"
        skype_token = self.token_manager.get_skype_token()
        epid = self._endpoint_id
        headers = {
            "Content-Type": "application/json; charset=UTF-8",
            "X-Skypetoken": skype_token,
        }

        # --- Primary TFL consumer registration ---
        # config-life.js pnhTemplate: [{platform:[1454,1415], value:"TFLSkypeSpacesWeb_2.0"}]
        # config-life.js pnhContext: [{platform:[1454,1415], value:"TFL"}]
        # TflRegistrarHelper: push="TFL" context, poll="MESSAGING"
        main_body = {
            "clientDescription": {
                "appId": PNH_APP_ID,
                "aesKey": "",
                "languageId": "en-US",
                "platform": "49",
                "templateKey": PNH_TEMPLATE_KEY,
                "platformUIVersion": "49/1415/1.0.0.0",
                "productContext": PNH_CONTEXT,
            },
            "registrationId": epid,
            "nodeId": "",
            "transports": {
                "TROUTER": [
                    {"context": "",          "path": trouter_path, "ttl": 3600},
                    {"context": "MESSAGING", "path": trouter_path, "ttl": 3600},
                    {"context": "TFL",       "path": trouter_path, "ttl": 3600},
                ]
            },
        }
        logger.info(f"Registrar URL: {registrar_url}")
        logger.info(f"Registering {epid} templateKey={PNH_TEMPLATE_KEY} context={PNH_CONTEXT}")
        logger.info(f"  path={trouter_path[:100]}")
        resp = self._session.post(
            registrar_url, json=main_body, headers=headers, timeout=30,
        )
        logger.info(f"Primary registration: {resp.status_code}")
        if resp.status_code not in (200, 201, 202):
            logger.warning(f"Primary registration failed: {resp.text[:200]}")

        # --- Fallback registration with TFLSkypeSpacesWeb_1.0 (config-life.js 2nd entry) ---
        fallback_body = {
            "clientDescription": {
                "appId": PNH_APP_ID,
                "aesKey": "",
                "languageId": "en-US",
                "platform": "49",
                "templateKey": "TFLSkypeSpacesWeb_1.0",
                "platformUIVersion": "49/1415/1.0.0.0",
                "productContext": PNH_CONTEXT,
            },
            "registrationId": f"{epid}_v1",
            "nodeId": "",
            "transports": {
                "TROUTER": [
                    {"context": "",          "path": trouter_path, "ttl": 3600},
                    {"context": "MESSAGING", "path": trouter_path, "ttl": 3600},
                    {"context": "TFL",       "path": trouter_path, "ttl": 3600},
                ]
            },
        }
        resp2 = self._session.post(
            registrar_url, json=fallback_body, headers=headers, timeout=30,
        )
        logger.info(f"Fallback registration (TFLSkypeSpacesWeb_1.0): {resp2.status_code}")
        if resp2.status_code not in (200, 201, 202):
            logger.warning(f"Fallback registration failed: {resp2.text[:200]}")

        # --- Catch-all registration with SkypeSpacesWeb_2.3 (config-life.js default entry) ---
        catchall_body = {
            "clientDescription": {
                "appId": PNH_APP_ID,
                "aesKey": "",
                "languageId": "en-US",
                "platform": "49",
                "templateKey": "SkypeSpacesWeb_2.3",
                "platformUIVersion": "49/1415/1.0.0.0",
                "productContext": PNH_CONTEXT,
            },
            "registrationId": f"{epid}_ss",
            "nodeId": "",
            "transports": {
                "TROUTER": [
                    {"context": "",          "path": trouter_path, "ttl": 3600},
                    {"context": "MESSAGING", "path": trouter_path, "ttl": 3600},
                    {"context": "TFL",       "path": trouter_path, "ttl": 3600},
                ]
            },
        }
        resp3 = self._session.post(
            registrar_url, json=catchall_body, headers=headers, timeout=30,
        )
        logger.info(f"Catch-all registration (SkypeSpacesWeb_2.3): {resp3.status_code}")
        if resp3.status_code not in (200, 201, 202):
            logger.warning(f"Catch-all registration failed: {resp3.text[:200]}")

        return resp.status_code in (200, 201, 202)

    # Socket.io v0.9 packet regex: type:id[+]:endpoint:data
    _SIO_RE = re.compile(r'^(\d):(\d*)?(\+)?:([^:]*)?(?::(.*))?$', re.DOTALL)

    # -- Step 3: v4c WebSocket connection --
    def _socketio_connect_and_listen(self, alloc: Dict) -> None:
        """
        v4c WebSocket protocol:
        1. Connect to wss://<trouter_host>/v4/c?tc=...&timeout=40&epid=...&ccid=...
        2. Wait for server to send "1::" (socket.io connect event)
        3. Immediately respond with user.authenticate event containing Skype token
        4. Server keeps connection open if token is valid
        """
        socketio_url = alloc.get("socketio", "").rstrip("/")
        if not socketio_url:
            logger.error("No socketio URL in allocation response")
            return

        # Build wss:// v4c URL from socketio host
        ws_host = socketio_url.replace("https://", "wss://").replace("http://", "ws://")
        ws_url_base = ws_host + "/v4/c"

        # v4c query params — NO auth=true, NO connectparams (sr/sp/se/st/sig)
        client_info = {"cv": "2026.06.01.1", "ua": "SkypeSpaces", "hr": "", "v": "0.0.0"}
        tc = quote(json.dumps(client_info, separators=(',', ':')), safe='')
        params_list = [
            f"tc={tc}",
            "timeout=40",
            f"epid={self._endpoint_id}",
            "ccid=",
            f"cor_id={uuid.uuid4()}",
            f"con_num={self._client_id}_{self._connect_attempt}",
        ]
        ws_url = ws_url_base + "?" + "&".join(params_list)

        skype_token = self.token_manager.get_skype_token()
        logger.info(f"Trouter connecting WebSocket to {urlparse(ws_url).hostname}...")

        def on_open(ws):
            logger.info("Trouter WebSocket connected — waiting for server 1::")

        def on_message(ws, message):
            if isinstance(message, bytes):
                message = message.decode('utf-8', errors='replace')

            m = self._SIO_RE.match(message)
            if not m:
                logger.warning(f"Trouter unparseable: {message[:80]}")
                return

            ptype = m.group(1)
            pdata = m.group(5) or ''

            # 1:: server connect
            if ptype == '1':
                logger.info("Server sent 1:: — sending user.authenticate with connectparams")
                # Pass connectparams from alloc (SAS auth params) — required for proper session binding
                cp = alloc.get("connectparams", {})
                auth = json.dumps({
                    "name": "user.authenticate",
                    "args": [{"headers": {"X-Skypetoken": skype_token,
                                          "X-MS-Migration": "True"},
                              "connectparams": cp}]
                }, separators=(',', ':'))
                ws.send("5:::" + auth)

            # 3:N:: incoming downstream request (the real messages)
            elif ptype == '3':
                if not pdata:
                    return
                try:
                    req = json.loads(pdata)
                except json.JSONDecodeError:
                    logger.error(f"Bad message JSON: {pdata[:120]}")
                    return
                msg_id = req.get('id', -1)
                url = req.get('url', '')
                body = req.get('body', '')
                hdrs = req.get('headers', {})
                logger.info(f">>> Trouter request #{msg_id}: {req.get('method', '?')} {url}")
                logger.info(f"    body preview: {str(body)[:200]}")
                # MUST ACK immediately
                ack = json.dumps({"id": msg_id, "status": 200, "headers": {}, "body": ""},
                                 separators=(',', ':'))
                ws.send("3:::" + ack)
                # Dispatch to handler
                self._dispatch_trouter_message(url, body, hdrs)

            # 5::: server event
            elif ptype == '5':
                try:
                    evt = json.loads(pdata)
                    name = evt.get('name', '')
                    args = evt.get('args', [])
                    arg0 = args[0] if args else {}
                except (json.JSONDecodeError, IndexError):
                    logger.warning(f"Bad event JSON: {pdata[:80]}")
                    return

                if name == 'trouter.connected':
                    # The trouter.connected event provides the ACTUAL surl for this
                    # connection, which differs from the alloc surl (different session ID!)
                    connected_surl = arg0.get('surl', '') if isinstance(arg0, dict) else ''
                    connected_url = arg0.get('url', '') if isinstance(arg0, dict) else ''
                    logger.info(f"Trouter authenticated!")
                    logger.info(f"  connected surl: {connected_surl}")
                    logger.info(f"  connected url:  {connected_url}")
                    logger.info(f"  alloc surl:     {alloc.get('surl', '')}")
                    logger.info(f"  trouter.connected args: {str(arg0)[:400]}")
                    # Register with registrar using the CONNECTED surl, not the alloc surl
                    threading.Thread(
                        target=self._register, args=(alloc, connected_surl), daemon=True
                    ).start()
                elif name == 'trouter.message_loss':
                    dropped = arg0.get('droppedIndicators', [])
                    logger.info(f"Message loss: {len(dropped)} dropped indicators, ACKing to server")
                    logger.info(f"  Dropped details: {str(dropped)[:300]}")
                    ack = json.dumps({
                        "name": "trouter.processed_message_loss",
                        "args": [{"droppedIndicators": dropped}]
                    }, separators=(',', ':'))
                    ws.send("5:::" + ack)
                elif name == 'trouter.reconnect':
                    logger.info(f"Server requested reconnect: {arg0}")
                else:
                    logger.debug(f"Trouter event '{name}': {str(arg0)[:120]}")

            # 6::: ack from server
            elif ptype == '6':
                logger.debug(f"Server ACK: {pdata[:60]}")

            # 0::: server disconnect
            elif ptype == '0':
                try:
                    info = json.loads(pdata) if pdata else {}
                except Exception:
                    info = {}
                reason = info.get('reason', 'unknown')
                logger.warning(f"Trouter server disconnect: {reason}")
                if info.get('claims'):
                    logger.warning(f"Token claims challenge: {info['claims']}")

            # 2:: heartbeat
            elif ptype == '2':
                ws.send("2::")

        def on_error(ws, error):
            logger.warning(f"Trouter WebSocket error: {error}")

        def on_close(ws, close_status, close_msg):
            logger.info(f"Trouter WebSocket closed: {close_status} {close_msg}")

        ws = websocket.WebSocketApp(
            ws_url,
            on_open=on_open,
            on_message=on_message,
            on_error=on_error,
            on_close=on_close,
        )
        ws.run_forever(
            origin="https://teams.live.com",
            skip_utf8_validation=True,
            ping_interval=0,
        )

    def _dispatch_trouter_message(self, url: str, body: str, headers: dict) -> None:
        """Route an incoming Trouter notification by URL pattern."""
        try:
            payload = json.loads(body) if body else {}
        except json.JSONDecodeError:
            logger.error(f"Cannot parse body for {url}: {body[:200]}")
            return

        # New chat message
        if re.search(r'/conversations/[^/]+/messages$', url):
            msg_type = payload.get('messagetype', '')
            sender = payload.get('from', payload.get('imdisplayname', ''))
            content = payload.get('content', '')
            conv_id = payload.get('conversationId', '')
            logger.info(f"NEW MESSAGE [{msg_type}] from {sender} in {conv_id}: {content[:200]}")
        # Typing indicator
        elif re.search(r'/conversations/[^/]+/activity$', url):
            logger.info(f"Activity in: {url}")
        # Read receipt / delivery
        elif '/consumptionhorizons' in url or '/properties' in url:
            logger.info(f"Receipt/property update: {url}")
        else:
            logger.info(f"Trouter notification: url={url} payload={str(payload)[:200]}")

        # Always forward to user callback
        if self._on_message_cb:
            self._on_message_cb(url, body, headers)

    # -- Main loop --
    def _run(self) -> None:
        backoff = 5
        while self._running:
            try:
                logger.info("Trouter allocating session...")
                alloc = self._allocate()
                # Registration happens AFTER trouter.connected (inside on_message)
                logger.info("Trouter connecting via WebSocket...")
                self._socketio_connect_and_listen(alloc)
                backoff = 5  # reset on clean disconnect
            except requests.RequestException as e:
                logger.warning(f"Trouter network error: {e}")
                backoff = min(backoff * 2, 60)
            except Exception as e:
                logger.error(f"Trouter error: {e}")
                backoff = min(backoff * 2, 60)
            if self._running:
                logger.info(f"Trouter reconnecting in {backoff}s...")
                time.sleep(backoff)
            else:
                break
        logger.info("Trouter listener stopped.")

    def start(self, on_message: Callable = None) -> None:
        if on_message:
            self._on_message_cb = on_message
        self._running = True
        self._thread = threading.Thread(target=self._run, daemon=True)
        self._thread.start()

    def stop(self) -> None:
        self._running = False
        if self._thread:
            self._thread.join(timeout=5)


def parse_trouter_event(url: str, body: str, headers: Dict) -> Optional[Dict]:
    """Parse a Trouter notification into a structured event."""
    try:
        if not body:
            return None
        data = json.loads(body)
        # Chat message event
        if "messagetype" in data or "content" in data:
            return {
                "type": "message",
                "from": data.get("from", data.get("imdisplayname", "Unknown")),
                "content": data.get("content", ""),
                "thread": data.get("conversationid", url),
                "timestamp": data.get("originalarrivaltime", ""),
            }
        # Presence event
        if "availability" in data:
            return {
                "type": "presence",
                "mri": data.get("mri", ""),
                "availability": data.get("availability", ""),
                "activity": data.get("activity", ""),
            }
        return {"type": "event", "url": url, "data": data}
    except json.JSONDecodeError:
        return {"type": "raw", "url": url, "body": body[:200]}


# ============================================================================
# MAIN CLIENT
# ============================================================================

class TeamsClient:
    """
    Unified Microsoft Teams client using internal APIs.

    Usage:
        client = TeamsClient()

        # First time: interactive browser login
        client.authenticate()

        # Subsequent times: load saved tokens
        client.load_session()

        # Use the client
        convos = client.get_conversations()
        client.send_message(convos[0].id, "Hello from Python!")
    """

    def __init__(self):
        self.tokens = TokenManager()
        self.chat: Optional[ChatService] = None
        self.middle_tier: Optional[MiddleTierService] = None
        self.presence: Optional[PresenceService] = None
        self.search: Optional[SearchService] = None
        self.media: Optional[MediaService] = None
        self.realtime: Optional[TrouterService] = None
        self.contacts: Optional[ContactsService] = None

    def _init_services(self):
        # Shared endpoint ID so chat service and trouter route to the same endpoint
        shared_endpoint_id = str(uuid.uuid4())
        self.chat = ChatService(self.tokens, endpoint_id=shared_endpoint_id)
        self.middle_tier = MiddleTierService(self.tokens)
        self.presence = PresenceService(self.tokens)
        self.search = SearchService(self.tokens, self.chat)
        self.media = MediaService(self.tokens)
        self.realtime = TrouterService(self.tokens, endpoint_id=shared_endpoint_id)
        self.contacts = ContactsService(self.tokens)

    def authenticate(self):
        """Full interactive authentication with browser + PKCE."""
        self.tokens.authenticate_interactive()
        self.tokens.get_skype_token()
        self._init_services()
        logger.info("Authentication complete!")

    def authenticate_with_code(self, auth_code: str):
        """Authenticate with a manually provided auth code (PKCE must have been started with get_auth_url)."""
        self.tokens.exchange_code(auth_code)
        self.tokens.get_skype_token()
        self._init_services()
        logger.info("Authentication complete!")

    def authenticate_with_refresh_token(self, refresh_token: str):
        """Authenticate using a refresh token extracted from browser localStorage."""
        self.tokens.load_refresh_token(refresh_token)
        self.tokens.get_skype_token()
        self._init_services()
        logger.info("Authentication complete via refresh token!")

    def authenticate_via_browser(self):
        """Automated: open browser, user logs in, extract refresh token via Playwright."""
        self.tokens.extract_refresh_token_from_browser()
        self.tokens.get_skype_token()
        self._init_services()
        logger.info("Authentication complete via browser extraction!")

    def load_session(self) -> bool:
        if self.tokens.load_tokens():
            try:
                self._init_services()
                logger.info("Session loaded successfully")
                return True
            except Exception as e:
                logger.warning(f"Saved session expired or invalid: {e}")
                return False
        return False

    # -------- Convenience Methods --------

    def get_conversations(self, count: int = 25) -> List[TeamsConversation]:
        return self.chat.get_conversations(page_size=count)

    def get_messages(self, conversation_id: str, count: int = 50) -> List[TeamsMessage]:
        return self.chat.get_messages(conversation_id, page_size=count)["messages"]

    def send_message(self, conversation_id: str, text: str) -> TeamsMessage:
        return self.chat.send_message(conversation_id, text)

    def get_user_presence(self, user_mris: List[str]) -> List[PresenceInfo]:
        return self.presence.get_presence(user_mris)

    def set_status(self, availability: str = "Available"):
        return self.presence.set_presence(availability, availability)

    def search_messages(self, query: str) -> List[Dict]:
        return self.search.search_messages(query)

    def start_realtime(self, on_message: Callable = None):
        # Consumer (TFL) accounts skip endpoint V2 registration (returns 410) — APK confirms this.
        # The registrar registration in TrouterService._register() handles notification routing.
        logger.info(f"Starting Trouter real-time listener (endpoint={self.chat._endpoint_id})...")
        self.realtime.start(on_message=on_message)

    def stop_realtime(self):
        self.realtime.stop()


# ============================================================================
# CLI - Rich + Questionary interactive interface
# ============================================================================

console = Console()

TEAMS_STYLE = QStyle([
    ("qmark", "fg:cyan bold"),
    ("question", "fg:white bold"),
    ("answer", "fg:green bold"),
    ("pointer", "fg:cyan bold"),
    ("highlighted", "fg:cyan bold"),
    ("selected", "fg:green"),
])

SKIP_MSG_TYPES = {
    "Control/Typing", "Control/ClearTyping", "Event/Call",
    "ThreadActivity/AddMember", "ThreadActivity/DeleteMember",
    "ThreadActivity/MemberJoined", "ThreadActivity/MemberLeft",
    "ThreadActivity/TopicUpdate",
}

STATUS_ICONS = {
    "Available": "\U0001f7e2", "AvailableIdle": "\U0001f7e2",
    "Busy": "\U0001f534", "BusyIdle": "\U0001f534",
    "DoNotDisturb": "\u26d4",
    "Away": "\U0001f7e1", "BeRightBack": "\U0001f7e1",
    "Offline": "\u26ab", "PresenceUnknown": "\u26aa",
}


def clear_screen():
    os.system('cls' if os.name == 'nt' else 'clear')


def show_breadcrumb(*parts: str):
    console.print(Panel(" > ".join(parts), style="bold cyan", box=box.SIMPLE))


def clean_msg(content: str) -> str:
    clean = re.sub(r'<[^>]+>', ' ', content)
    clean = html_mod.unescape(clean)
    return re.sub(r'\s+', ' ', clean).strip()


def fmt_ts(raw_time) -> str:
    try:
        t = int(raw_time)
        if t > 1e12:
            t = t / 1000
        return datetime.fromtimestamp(t).strftime('%d/%m %H:%M')
    except (ValueError, TypeError, OSError):
        return "?"


def with_spinner(label: str, func, *args, **kwargs):
    with Progress(SpinnerColumn(), TextColumn("[bold]{task.description}"),
                  console=console, transient=True) as p:
        p.add_task(label, total=None)
        return func(*args, **kwargs)


def pick_conversation(client, filter_chats: bool = False):
    """Arrow-key conversation picker. Returns TeamsConversation or None."""
    convos = with_spinner("Loading conversations...", client.get_conversations)
    if filter_chats:
        filtered = [c for c in convos if c.thread_properties.get("threadType") in ("chat", "meeting")
                    or c.product_thread_type in ("OneToOneChat", "Chat", "Meeting")]
        convos = filtered if filtered else convos
    if not convos:
        console.print("[yellow]No conversations found.[/yellow]")
        return None
    choices = []
    for c in convos:
        display = c.title or c.id[:40]
        ptype = c.product_thread_type or c.type
        choices.append(questionary.Choice(title=f"{display}  ({ptype})", value=c))
    choices.append(questionary.Choice(title="< Back", value="__back__"))
    result = questionary.select("Select conversation:", choices=choices, style=TEAMS_STYLE).ask()
    return None if result is None or result == "__back__" else result


# --- Action handlers ---

def _render_chat(conv_name, rows):
    """Render chat messages as a panel with message bubbles."""
    clear_screen()
    show_breadcrumb("Main Menu", "Chat", conv_name)
    if not rows:
        console.print("[yellow]No messages yet.[/yellow]")
    else:
        table = Table(box=box.SIMPLE, show_header=False, pad_edge=False, expand=True)
        table.add_column("Time", style="dim", width=12)
        table.add_column("Sender", style="bold cyan", width=18)
        table.add_column("Message", ratio=1)
        for ts, name, content in rows:
            table.add_row(ts, name, content)
        console.print(table)
    console.print()
    console.print("[dim]Type a message and press Enter to send. Commands: /file  /presence  /refresh  /back[/dim]")
    console.print("[dim]Auto-refresh every 5s. New messages appear automatically.[/dim]")


def _load_messages(client, conv_id, count=15):
    """Load and filter messages, returns list of (ts, name, content) tuples."""
    msgs = with_spinner("Loading messages...", client.get_messages, conv_id, count=count)
    return _filter_messages(msgs)


def _load_messages_silent(client, conv_id, count=15):
    """Load messages without spinner (for background refresh)."""
    try:
        msgs = client.get_messages(conv_id, count=count)
        return _filter_messages(msgs)
    except Exception:
        return None  # Signal failure, don't update


def _filter_messages(msgs):
    """Filter and format raw messages into display rows."""
    rows = []
    for m in reversed(msgs):
        if m.message_type in SKIP_MSG_TYPES:
            continue
        clean = clean_msg(m.content)
        if not clean:
            continue
        rows.append((fmt_ts(m.original_arrival_time), m.display_name or "System", clean[:200]))
    return rows


def _chat_view(client, selected):
    """Interactive chat view with auto-refresh every 5 seconds."""
    conv_name = selected.title or selected.id[:30]
    rows = _load_messages(client, selected.id, count=15)
    _render_chat(conv_name, rows)

    # Auto-refresh state
    last_rows = list(rows)
    stop_refresh = threading.Event()

    def auto_refresh():
        """Background thread: poll for new messages every 5 seconds."""
        nonlocal last_rows
        while not stop_refresh.is_set():
            stop_refresh.wait(5)
            if stop_refresh.is_set():
                break
            new_rows = _load_messages_silent(client, selected.id, count=15)
            if new_rows is None or new_rows == last_rows:
                continue
            # Find truly new messages (at the end)
            old_len = len(last_rows)
            if len(new_rows) > old_len:
                for ts, name, content in new_rows[old_len:]:
                    console.print(f"  [bold green]\\[NEW][/bold green] [dim]{ts}[/dim] [bold cyan]{name}[/bold cyan]: {content}")
            elif new_rows != last_rows:
                # Messages changed but not just appended — full re-render
                for ts, name, content in new_rows[-3:]:
                    console.print(f"  [dim]{ts}[/dim] [bold cyan]{name}[/bold cyan]: {content}")
            last_rows = list(new_rows)

    refresh_thread = threading.Thread(target=auto_refresh, daemon=True)
    refresh_thread.start()

    try:
        while True:
            try:
                text = input("\n> ").strip()
            except (EOFError, KeyboardInterrupt):
                break

            if not text:
                continue

            if text == "/back":
                break

            elif text == "/refresh":
                rows = _load_messages(client, selected.id, count=15)
                last_rows = list(rows)
                _render_chat(conv_name, rows)

            elif text == "/file":
                console.print(f"[dim]Current directory: {os.getcwd()}[/dim]")
                file_path = questionary.path("File path:", style=TEAMS_STYLE, only_files=True).ask()
                if not file_path or not os.path.exists(file_path):
                    console.print("[red]File not found or cancelled.[/red]")
                    continue
                file_size = os.path.getsize(file_path)
                file_name = os.path.basename(file_path)
                console.print(f"  File: [bold]{file_name}[/bold] ({file_size / 1024:.1f} KB)")
                confirm = questionary.confirm("Upload?", default=True, style=TEAMS_STYLE).ask()
                if not confirm:
                    console.print("[yellow]Cancelled.[/yellow]")
                    continue
                result = with_spinner(f"Uploading {file_name}...",
                                      client.media.upload_file, selected.id, file_path)
                console.print(f"[green]Uploaded: {file_name}[/green]")

            elif text == "/presence":
                try:
                    thread_url = f"{client.chat.base_url}/v1/threads/{quote(selected.id)}?view=msnp24Equivalent"
                    resp = with_spinner("Fetching members...",
                                        client.chat.session.get, thread_url,
                                        headers=client.chat._get_headers(), timeout=30)
                    resp.raise_for_status()
                    members = resp.json().get("members", [])
                    member_mris = [m["id"] for m in members if m.get("id")]
                except Exception as e:
                    console.print(f"[red]Could not fetch members: {e}[/red]")
                    continue
                if not member_mris:
                    console.print("[yellow]No members found.[/yellow]")
                    continue
                presences = with_spinner("Checking presence...", client.get_user_presence, member_mris)
                name_map = {}
                try:
                    msgs = client.get_messages(selected.id, count=20)
                    for m in msgs:
                        if m.display_name and m.creator:
                            mri = m.creator.split("/")[-1] if "/" in m.creator else m.creator
                            name_map[mri] = m.display_name
                except Exception:
                    pass
                for p in presences:
                    name = name_map.get(p.mri, p.mri)
                    icon = STATUS_ICONS.get(p.availability, "\u26aa")
                    console.print(f"  {icon} {name}: {p.availability}")

            else:
                # Regular text — send as message
                with_spinner("Sending...", client.send_message, selected.id, text)
                console.print(f"[green]Sent![/green]")
                # Update last_rows so auto-refresh picks up from after our message
                new_rows = _load_messages_silent(client, selected.id, count=15)
                if new_rows:
                    last_rows = list(new_rows)
    finally:
        stop_refresh.set()
        refresh_thread.join(timeout=2)


def _find_conversation_for_user(client, user_mri: str):
    """Find existing 1:1 conversation with a user, or create one."""
    convos = client.get_conversations()
    user_mri_short = user_mri.split(":")[-1] if ":" in user_mri else user_mri

    for c in convos:
        # Only look at 1:1 chats
        if c.product_thread_type != "OneToOneChat" and c.thread_properties.get("threadType") != "chat":
            continue

        # Method 1: Check if MRI appears in the conversation ID (some formats include it)
        if user_mri in c.id or user_mri_short in c.id:
            return c

        # Method 2: Check lastMessage sender — if it's from the target user, it's their chat
        last_from = c.last_message.get("from", "")
        if user_mri in last_from:
            return c

        # Method 3: For OneToOneChat, query thread members
        if c.product_thread_type == "OneToOneChat":
            try:
                thread_url = f"{client.chat.base_url}/v1/threads/{quote(c.id)}?view=msnp24Equivalent"
                resp = client.chat.session.get(thread_url, headers=client.chat._get_headers(), timeout=10)
                if resp.status_code == 200:
                    members = resp.json().get("members", [])
                    member_ids = [m.get("id", "") for m in members]
                    if user_mri in member_ids:
                        return c
            except Exception:
                continue

    # No existing conversation found — create 1:1 chat
    thread_id = client.chat.create_chat([user_mri])

    @dataclass
    class _TempConvo:
        id: str
        title: str
        type: str = "Conversation"
        product_thread_type: str = "OneToOneChat"
        thread_properties: dict = field(default_factory=dict)
    return _TempConvo(id=thread_id, title="")


def action_chat(client):
    """Chat action — list all users, search/filter, select to open chat."""
    clear_screen()
    show_breadcrumb("Main Menu", "Chat")
    console.print("[dim]Loading contacts...[/dim]")
    contacts = with_spinner("Loading contacts...", client.contacts.get_all_contacts, client.chat)
    if not contacts:
        console.print("[yellow]No contacts found.[/yellow]")
        return

    while True:
        # Search or pick
        action = questionary.select(
            f"Found {len(contacts)} contacts. How to find a user?",
            choices=[
                questionary.Choice("Browse all contacts", value="browse"),
                questionary.Choice("Search by name", value="search"),
                questionary.Choice("< Back to Main Menu", value="__back__"),
            ],
            style=TEAMS_STYLE,
        ).ask()

        if action is None or action == "__back__":
            return

        if action == "search":
            query = questionary.text("Search name:", style=TEAMS_STYLE).ask()
            if not query or not query.strip():
                continue
            query_lower = query.strip().lower()
            filtered = [c for c in contacts if query_lower in c["displayName"].lower()]
            if not filtered:
                console.print(f"[yellow]No contacts matching '{query.strip()}'.[/yellow]")
                continue
            pick_list = filtered
        else:
            pick_list = contacts

        # Build choices from contact list
        choices = [questionary.Choice(title=c["displayName"], value=c) for c in pick_list]
        choices.append(questionary.Choice(title="< Back", value="__back__"))

        selected_contact = questionary.select(
            "Select a user to chat with:",
            choices=choices,
            style=TEAMS_STYLE,
        ).ask()

        if selected_contact is None or selected_contact == "__back__":
            continue

        user_name = selected_contact["displayName"]
        user_mri = selected_contact["mri"]
        console.print(f"[dim]Opening chat with {user_name}...[/dim]")

        # Find or create conversation
        convo = with_spinner(f"Finding conversation with {user_name}...",
                             _find_conversation_for_user, client, user_mri)
        if not convo.title:
            convo.title = user_name

        _chat_view(client, convo)
        # After /back from chat, show chat menu again
        clear_screen()
        show_breadcrumb("Main Menu", "Chat")


def action_list_conversations(client):
    clear_screen()
    show_breadcrumb("Main Menu", "Conversations")
    convos = with_spinner("Loading conversations...", client.get_conversations)
    if not convos:
        console.print("[yellow]No conversations found.[/yellow]")
        return

    while True:
        choices = []
        for c in convos:
            display = c.title or c.id[:40]
            ptype = c.product_thread_type or c.type
            choices.append(questionary.Choice(title=f"{display}  ({ptype})", value=c))
        choices.append(questionary.Choice(title="< Back to Main Menu", value="__back__"))

        selected = questionary.select("Select a conversation:", choices=choices, style=TEAMS_STYLE).ask()
        if selected is None or selected == "__back__":
            return

        _chat_view(client, selected)
        # After /back from chat, show conversation list again
        clear_screen()
        show_breadcrumb("Main Menu", "Conversations")


def action_read_messages(client):
    clear_screen()
    show_breadcrumb("Main Menu", "Read Messages")
    selected = pick_conversation(client)
    if not selected:
        return
    _chat_view(client, selected)


def action_send_message(client):
    clear_screen()
    show_breadcrumb("Main Menu", "Send Message")
    selected = pick_conversation(client, filter_chats=True)
    if not selected:
        return
    _chat_view(client, selected)


def action_check_presence(client):
    clear_screen()
    show_breadcrumb("Main Menu", "Check Presence")
    selected = pick_conversation(client, filter_chats=True)
    if not selected:
        return
    _chat_view(client, selected)


def action_set_status(client):
    clear_screen()
    show_breadcrumb("Main Menu", "Set Status")
    choices = [
        questionary.Choice("\U0001f7e2 Available", value="Available"),
        questionary.Choice("\U0001f7e1 Away", value="Away"),
        questionary.Choice("\U0001f534 Busy", value="Busy"),
        questionary.Choice("\u26d4 Do Not Disturb", value="DoNotDisturb"),
        questionary.Choice("\u26ab Offline", value="Offline"),
        questionary.Choice("< Back", value="__back__"),
    ]
    status = questionary.select("Select your status:", choices=choices, style=TEAMS_STYLE).ask()
    if not status or status == "__back__":
        return
    with_spinner("Setting status...", client.set_status, status)
    console.print(f"[green]Status set to: {status}[/green]")


def action_search_messages(client):
    clear_screen()
    show_breadcrumb("Main Menu", "Search Messages")
    query = questionary.text("Search query:", style=TEAMS_STYLE).ask()
    if not query or not query.strip():
        return
    results = with_spinner(f"Searching '{query.strip()}'...", client.search_messages, query.strip())
    if not results:
        console.print("[yellow]No results found.[/yellow]")
        return
    table = Table(title=f"Results for '{query.strip()}'", box=box.ROUNDED)
    table.add_column("Time", style="dim", width=12)
    table.add_column("Sender", style="bold cyan", width=18)
    table.add_column("Chat", style="green", width=20)
    table.add_column("Content", ratio=1)
    for r in results:
        table.add_row(fmt_ts(r.get("time")), r.get("sender", "Unknown"),
                      r.get("conversation", ""), r.get("content", "")[:120])
    console.print(table)


def action_create_chat(client):
    clear_screen()
    show_breadcrumb("Main Menu", "Create Chat")
    method = questionary.select(
        "How to find members?",
        choices=[
            questionary.Choice("From recent conversations", value="recent"),
            questionary.Choice("From all contacts", value="all"),
            questionary.Choice("< Back", value="__back__"),
        ],
        style=TEAMS_STYLE,
    ).ask()
    if method is None or method == "__back__":
        return
    if method == "recent":
        contact_list = with_spinner("Loading contacts...",
                                    client.contacts.get_contacts_from_conversations, client.chat)
    else:
        contact_list = with_spinner("Loading contacts...",
                                    client.contacts.get_all_contacts, client.chat)
    if not contact_list:
        console.print("[yellow]No contacts found.[/yellow]")
        return
    choices = [questionary.Choice(title=c["displayName"], value=c) for c in contact_list]
    selected = questionary.checkbox(
        "Select members (Space to toggle, Enter to confirm):",
        choices=choices,
        style=TEAMS_STYLE,
    ).ask()
    if not selected:
        console.print("[yellow]No members selected, cancelled.[/yellow]")
        return
    mris = [c["mri"] for c in selected]
    names = [c["displayName"] for c in selected]
    console.print(f"[bold]Members:[/bold] {', '.join(names)}")
    topic = questionary.text("Group name / topic (optional):", style=TEAMS_STYLE).ask() or ""
    msg = questionary.text("First message (optional):", style=TEAMS_STYLE).ask() or ""
    thread_id = with_spinner("Creating chat...", client.chat.create_chat,
                             mris, topic=topic, message=msg or None)
    console.print(f"[green]Chat created: {thread_id}[/green]")


def action_realtime_listener(client):
    clear_screen()
    show_breadcrumb("Main Menu", "Real-Time Listener")

    def on_trouter_msg(url, body, headers):
        event = parse_trouter_event(url, body, headers)
        if not event:
            return
        etype = event.get("type", "")
        if etype == "message":
            sender = event.get("from", "Unknown")
            content = clean_msg(event.get("content", ""))
            console.print(f"  [bold green]\\[NEW][/bold green] {sender}: {content[:120]}")
        elif etype == "presence":
            mri = event.get("mri", "")
            avail = event.get("availability", "")
            icon = STATUS_ICONS.get(avail, "")
            console.print(f"  [bold blue]\\[PRESENCE][/bold blue] {icon} {mri}: {avail}")
        elif etype == "raw":
            console.print(f"  [dim]\\[RAW] {event.get('body', '')[:80]}[/dim]")
        else:
            console.print(f"  [bold yellow]\\[EVENT][/bold yellow] {etype}: {json.dumps(event.get('data', {}))[:100]}")

    client.start_realtime(on_message=on_trouter_msg)
    console.print(Panel("Listening for real-time events... Press [bold]Enter[/bold] to stop.",
                        style="green", box=box.ROUNDED))
    input()
    client.stop_realtime()
    console.print("[yellow]Listener stopped.[/yellow]")


def action_upload_file(client):
    clear_screen()
    show_breadcrumb("Main Menu", "Upload File")
    selected = pick_conversation(client, filter_chats=True)
    if not selected:
        return
    _chat_view(client, selected)


# --- Main entry point ---

MENU_ACTIONS = [
    ("Chat (select user)", action_chat),
    ("List conversations", action_list_conversations),
    ("Read messages", action_read_messages),
    ("Send a message", action_send_message),
    ("Check user presence", action_check_presence),
    ("Set my status", action_set_status),
    ("Search messages", action_search_messages),
    ("Create a new chat", action_create_chat),
    ("Start real-time listener", action_realtime_listener),
    ("Upload a file", action_upload_file),
]


def main():
    console.print(Panel("[bold]Microsoft Teams CLI Client[/bold]", style="cyan", box=box.DOUBLE))

    client = TeamsClient()

    with Progress(SpinnerColumn(), TextColumn("[bold]{task.description}"),
                  console=console, transient=True) as p:
        p.add_task("Initializing session...", total=None)
        if not client.load_session():
            console.print("[yellow]No saved session. Starting browser authentication...[/yellow]")
            client.authenticate_via_browser()

    console.print("[green]Session active.[/green]\n")

    menu_choices = [questionary.Choice(title=label, value=handler)
                    for label, handler in MENU_ACTIONS]
    menu_choices.append(questionary.Choice(title="Exit", value="__exit__"))

    while True:
        console.print()
        handler = questionary.select(
            "What would you like to do?",
            choices=menu_choices,
            style=TEAMS_STYLE,
        ).ask()

        if handler is None or handler == "__exit__":
            console.print("[bold]Goodbye![/bold]")
            break

        try:
            handler(client)
        except KeyboardInterrupt:
            console.print("\n[yellow]Operation cancelled.[/yellow]")
        except Exception as e:
            console.print(Panel(f"[red bold]Error:[/red bold] {e}",
                                title="Error", border_style="red", box=box.ROUNDED))
            logger.exception("Operation failed")


if __name__ == "__main__":
    main()
