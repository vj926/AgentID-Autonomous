"""
Entra Agent Identity Manager — Backend
FastAPI server that orchestrates:
  - Blueprint creation  (device code delegated auth → Graph API)
  - Agent Identity creation (blueprint client-credentials → Graph API)
"""

from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.staticfiles import StaticFiles
from fastapi.responses import FileResponse
from pydantic import BaseModel
from typing import Optional
import msal, requests, uuid, threading, os, time

# ── Constants ─────────────────────────────────────────────────────────────────
GRAPH_BASE        = "https://graph.microsoft.com"
DEFAULT_CLIENT_ID = "5e621f60-daac-4e33-b827-9d3dee6a8361"   # AgentID-CLI-Tool (Frontier)

BLUEPRINT_SCOPES = [
    "https://graph.microsoft.com/AgentIdentityBlueprint.Create",
    "https://graph.microsoft.com/AgentIdentityBlueprint.AddRemoveCreds.All",
    "https://graph.microsoft.com/AgentIdentityBlueprintPrincipal.Create",
    "User.Read",
]

AGENT_IDENTITY_SCOPES = [
    "https://graph.microsoft.com/AgentIdentityBlueprint.AddRemoveCreds.All",
    "https://graph.microsoft.com/AgentIdentityBlueprintPrincipal.Create",
    "User.Read",
]

STEPS_BLUEPRINT = [
    "Authenticating",
    "Creating Blueprint",
    "Adding Credentials",
    "Creating Service Principal",
]

STEPS_AGENT = [
    "Authenticating",
    "Fetching Blueprint",
    "Adding Temporary Credential",
    "Creating Agent Identity",
    "Cleaning Up",
]

# ── App ───────────────────────────────────────────────────────────────────────
app = FastAPI(title="Entra Agent Identity Manager", version="1.0.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

# In-memory session store  { session_id -> session_dict }
sessions: dict = {}
sessions_lock = threading.Lock()


# ── Request / Response models ─────────────────────────────────────────────────
class BlueprintInitRequest(BaseModel):
    tenant_id: str
    display_name: str
    client_id: Optional[str] = DEFAULT_CLIENT_ID
    admin_user_id: Optional[str] = None   # fallback sponsor if /me fails


class AgentIdentityInitRequest(BaseModel):
    tenant_id: str
    blueprint_app_id: str
    display_name: str
    client_id: Optional[str] = DEFAULT_CLIENT_ID


class AgentIdentityRequest(BaseModel):
    tenant_id: str
    blueprint_app_id: str
    blueprint_secret: str
    display_name: str
    sponsor_user_id: str   # required — Graph API always needs a sponsor
    tenant_id: str
    blueprint_app_id: str
    blueprint_secret: str
    display_name: str
    sponsor_user_id: str   # required — Graph API always needs a sponsor


# ── Helpers ────────────────────────────────────────────────────────────────────
def _set_step(session: dict, step_name: str, status: str):
    """Update a specific step's status in the session."""
    for s in session["steps"]:
        if s["name"] == step_name:
            s["status"] = status
    session["current_step"] = step_name


def _graph_headers(token: str) -> dict:
    return {
        "Authorization": f"Bearer {token}",
        "OData-Version": "4.0",
        "Content-Type": "application/json",
    }


# ── Blueprint Background Worker ────────────────────────────────────────────────
def _blueprint_worker(session_id: str):
    session = sessions[session_id]
    msal_app = session["msal_app"]
    flow     = session["flow"]
    params   = session["params"]

    # ── Phase 1: Wait for device-code sign-in ─────────────────────────────────
    try:
        token_result = msal_app.acquire_token_by_device_flow(flow)
    except Exception as exc:
        with sessions_lock:
            session["status"] = "error"
            session["error"]  = f"Auth polling error: {exc}"
        return

    if "access_token" not in token_result:
        with sessions_lock:
            session["status"] = "error"
            session["error"]  = token_result.get("error_description", "Authentication failed or timed out")
            _set_step(session, "Authenticating", "error")
        return

    with sessions_lock:
        _set_step(session, "Authenticating", "done")
        session["status"] = "creating"

    token   = token_result["access_token"]
    headers = _graph_headers(token)

    # Resolve the signed-in user's object ID; fall back to provided admin_user_id
    me_resp = requests.get(f"{GRAPH_BASE}/v1.0/me", headers=headers)
    if me_resp.ok:
        user_id = me_resp.json().get("id")
    else:
        user_id = params.get("admin_user_id")  # fallback from form

    if not user_id:
        with sessions_lock:
            session["status"] = "error"
            session["error"]  = "Could not determine sponsor user ID. Please provide your Admin User ID in the form."
            _set_step(session, "Creating Blueprint", "error")
        return

    # ── Phase 2: Create Blueprint ─────────────────────────────────────────────
    with sessions_lock:
        _set_step(session, "Creating Blueprint", "in_progress")

    bp_body: dict = {
        "@odata.type": "Microsoft.Graph.AgentIdentityBlueprint",
        "displayName": params["display_name"],
    }
    if user_id:
        bp_body["sponsors@odata.bind"] = [f"{GRAPH_BASE}/v1.0/users/{user_id}"]
        bp_body["owners@odata.bind"]   = [f"{GRAPH_BASE}/v1.0/users/{user_id}"]

    r = requests.post(f"{GRAPH_BASE}/v1.0/applications/", headers=headers, json=bp_body)
    if not r.ok:
        with sessions_lock:
            session["status"] = "error"
            session["error"]  = f"Blueprint creation failed ({r.status_code}): {r.text}"
            _set_step(session, "Creating Blueprint", "error")
        return

    blueprint    = r.json()
    bp_app_id    = blueprint["appId"]
    bp_obj_id    = blueprint["id"]

    with sessions_lock:
        _set_step(session, "Creating Blueprint", "done")
        _set_step(session, "Adding Credentials", "in_progress")

    # ── Phase 3: Add Client Secret ────────────────────────────────────────────
    secret_body = {
        "passwordCredential": {
            "displayName": "Auto Secret",
            "endDateTime": "2027-01-01T00:00:00Z",
        }
    }
    r = requests.post(
        f"{GRAPH_BASE}/v1.0/applications/{bp_obj_id}/addPassword",
        headers=headers, json=secret_body,
    )
    if not r.ok:
        with sessions_lock:
            session["status"] = "error"
            session["error"]  = f"Secret creation failed ({r.status_code}): {r.text}"
            _set_step(session, "Adding Credentials", "error")
        return

    secret_text = r.json()["secretText"]

    with sessions_lock:
        _set_step(session, "Adding Credentials", "done")
        _set_step(session, "Creating Service Principal", "in_progress")

    # ── Phase 4: Create Service Principal ─────────────────────────────────────
    r = requests.post(
        f"{GRAPH_BASE}/v1.0/serviceprincipals/microsoft.graph.agentIdentityBlueprintPrincipal",
        headers=headers, json={"appId": bp_app_id},
    )
    sp_id = r.json().get("id", "N/A") if r.ok else "N/A"

    with sessions_lock:
        _set_step(session, "Creating Service Principal", "done" if r.ok else "error")
        session["status"] = "completed"
        session["result"] = {
            "blueprint_app_id":      bp_app_id,
            "blueprint_obj_id":      bp_obj_id,
            "blueprint_secret":      secret_text,
            "service_principal_id":  sp_id,
            "display_name":          params["display_name"],
            "sponsor_user_id":       user_id,
        }


# ── Agent Identity Background Worker ──────────────────────────────────────────
def _agent_identity_worker(session_id: str):
    session  = sessions[session_id]
    msal_app = session["msal_app"]
    flow     = session["flow"]
    params   = session["params"]

    # Phase 1: Wait for device-code sign-in
    try:
        token_result = msal_app.acquire_token_by_device_flow(flow)
    except Exception as exc:
        with sessions_lock:
            session["status"] = "error"
            session["error"]  = f"Auth error: {exc}"
        return

    if "access_token" not in token_result:
        with sessions_lock:
            session["status"] = "error"
            session["error"]  = token_result.get("error_description", "Authentication failed or timed out")
            _set_step(session, "Authenticating", "error")
        return

    with sessions_lock:
        _set_step(session, "Authenticating", "done")
        _set_step(session, "Fetching Blueprint", "in_progress")
        session["status"] = "creating"

    token   = token_result["access_token"]
    headers = _graph_headers(token)

    # Resolve signed-in user's object ID for sponsor
    me_resp = requests.get(f"{GRAPH_BASE}/v1.0/me", headers=headers)
    user_id = me_resp.json().get("id") if me_resp.ok else None

    # Phase 2: Look up Blueprint Object ID using appId alternate key
    # (same approach Graph uses internally — no Application.Read.All needed)
    bp_app_id = params["blueprint_app_id"]
    r = requests.get(
        f"{GRAPH_BASE}/v1.0/applications(appId='{bp_app_id}')?$select=id,appId,displayName",
        headers=headers,
    )
    if not r.ok:
        with sessions_lock:
            session["status"] = "error"
            session["error"]  = (
                f"Could not find Blueprint '{bp_app_id}' ({r.status_code}). "
                f"Ensure you are an owner of that app registration and signed in with the correct account."
            )
            _set_step(session, "Fetching Blueprint", "error")
        return

    bp_obj_id       = r.json()["id"]
    bp_display_name = r.json().get("displayName", bp_app_id)

    with sessions_lock:
        _set_step(session, "Fetching Blueprint", "done")
        _set_step(session, "Adding Temporary Credential", "in_progress")

    # Phase 3: Add a short-lived temporary secret to the blueprint
    temp_body = {"passwordCredential": {
        "displayName":   "AgentID-Tool-Temp",
        "endDateTime":   "2026-06-01T00:00:00Z",
    }}
    r = requests.post(
        f"{GRAPH_BASE}/v1.0/applications/{bp_obj_id}/addPassword",
        headers=headers, json=temp_body,
    )
    if not r.ok:
        with sessions_lock:
            session["status"] = "error"
            session["error"]  = f"Could not add credential to Blueprint ({r.status_code}): {r.text}"
            _set_step(session, "Adding Temporary Credential", "error")
        return

    temp_secret_text = r.json()["secretText"]
    temp_key_id      = r.json()["keyId"]

    with sessions_lock:
        _set_step(session, "Adding Temporary Credential", "done")
        _set_step(session, "Creating Agent Identity", "in_progress")

    # Phase 4: Get blueprint's own client-credentials token using the temp secret.
    # Azure AD replicates new credentials with a short delay — retry up to 5x with back-off.
    bp_tok = None
    for attempt in range(5):
        if attempt > 0:
            time.sleep(3 * attempt)   # 3s, 6s, 9s, 12s
        bp_msal = msal.ConfidentialClientApplication(
            bp_app_id,
            authority=f"https://login.microsoftonline.com/{params['tenant_id']}",
            client_credential=temp_secret_text,
        )
        bp_tok = bp_msal.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
        if "access_token" in bp_tok:
            break

    if "access_token" not in bp_tok:
        with sessions_lock:
            session["status"] = "error"
            session["error"]  = f"Blueprint token failed: {bp_tok.get('error_description')}"
            _set_step(session, "Creating Agent Identity", "error")
        # Cleanup even on failure
        requests.post(f"{GRAPH_BASE}/v1.0/applications/{bp_obj_id}/removePassword",
                      headers=headers, json={"keyId": temp_key_id})
        return

    bp_headers = _graph_headers(bp_tok["access_token"])
    agent_body: dict = {
        "displayName":              params["display_name"],
        "agentIdentityBlueprintId": bp_app_id,
    }
    if user_id:
        agent_body["sponsors@odata.bind"] = [f"{GRAPH_BASE}/v1.0/users/{user_id}"]

    r = requests.post(
        f"{GRAPH_BASE}/beta/serviceprincipals/Microsoft.Graph.AgentIdentity",
        headers=bp_headers, json=agent_body,
    )
    creation_ok = r.ok
    agent       = r.json() if r.ok else {}
    if not creation_ok:
        with sessions_lock:
            session["status"] = "error"
            session["error"]  = f"Agent Identity creation failed ({r.status_code}): {r.text}"
            _set_step(session, "Creating Agent Identity", "error")

    with sessions_lock:
        if creation_ok:
            _set_step(session, "Creating Agent Identity", "done")
        _set_step(session, "Cleaning Up", "in_progress")

    # Phase 5: Remove the temporary secret
    requests.post(
        f"{GRAPH_BASE}/v1.0/applications/{bp_obj_id}/removePassword",
        headers=headers, json={"keyId": temp_key_id},
    )

    with sessions_lock:
        _set_step(session, "Cleaning Up", "done")
        if creation_ok:
            session["status"] = "completed"
            session["result"] = {
                "blueprint_app_id": bp_app_id,
                "blueprint_name":   bp_display_name,
                "agent_id":         agent.get("id"),
                "display_name":     agent.get("displayName"),
            }


# ── API Routes ────────────────────────────────────────────────────────────────

@app.get("/health")
def health():
    return {"status": "ok"}


@app.get("/api/resolve-tenant")
def resolve_tenant(domain: str):
    """
    Resolve a domain name (e.g. contoso.onmicrosoft.com) to its Entra Tenant ID.
    Uses the public OIDC discovery endpoint — no auth required.
    """
    url = f"https://login.microsoftonline.com/{domain}/v2.0/.well-known/openid-configuration"
    try:
        r = requests.get(url, timeout=8)
    except requests.exceptions.RequestException as exc:
        raise HTTPException(status_code=503, detail=f"Could not reach Microsoft login endpoint: {exc}")

    if not r.ok:
        raise HTTPException(status_code=404, detail=f"Domain '{domain}' not found or not an Entra tenant.")

    issuer = r.json().get("issuer", "")
    # issuer looks like: https://login.microsoftonline.com/{tenant-id}/v2.0
    parts = [p for p in issuer.split("/") if p]
    tenant_id = parts[-2] if len(parts) >= 2 else None
    if not tenant_id or len(tenant_id) != 36:
        raise HTTPException(status_code=500, detail="Could not parse Tenant ID from issuer.")

    return {"tenant_id": tenant_id, "domain": domain}


@app.post("/api/blueprint/initiate")
def blueprint_initiate(req: BlueprintInitRequest):
    """Start a blueprint-creation session; returns device-code for user to sign in."""
    msal_app = msal.PublicClientApplication(
        req.client_id,
        authority=f"https://login.microsoftonline.com/{req.tenant_id}",
    )
    flow = msal_app.initiate_device_flow(scopes=BLUEPRINT_SCOPES)
    if "user_code" not in flow:
        raise HTTPException(status_code=500, detail=flow.get("error_description", "Device flow init failed"))

    session_id = str(uuid.uuid4())
    session = {
        "status":       "awaiting_auth",
        "current_step": "Authenticating",
        "steps": [{"name": n, "status": "pending"} for n in STEPS_BLUEPRINT],
        "msal_app":     msal_app,
        "flow":         flow,
        "params":       req.model_dump(),
        "result":       None,
        "error":        None,
    }
    session["steps"][0]["status"] = "in_progress"

    with sessions_lock:
        sessions[session_id] = session

    threading.Thread(target=_blueprint_worker, args=(session_id,), daemon=True).start()

    return {
        "session_id":      session_id,
        "verification_uri": flow["verification_uri"],
        "user_code":        flow["user_code"],
        "expires_in":       flow.get("expires_in", 900),
    }


@app.get("/api/blueprint/status/{session_id}")
def blueprint_status(session_id: str):
    """Poll the status of an in-progress blueprint session."""
    if session_id not in sessions:
        raise HTTPException(status_code=404, detail="Session not found")

    session  = sessions[session_id]
    response = {
        "status":       session["status"],
        "current_step": session["current_step"],
        "steps":        session["steps"],
    }
    if session["status"] == "completed":
        response["result"] = session["result"]
    elif session["status"] == "error":
        response["error"] = session["error"]
    return response


@app.post("/api/agent-identity/initiate")
def agent_identity_initiate(req: AgentIdentityInitRequest):
    """Start an agent-identity session with device-code auth (no secret needed from user)."""
    msal_app = msal.PublicClientApplication(
        req.client_id,
        authority=f"https://login.microsoftonline.com/{req.tenant_id}",
    )
    flow = msal_app.initiate_device_flow(scopes=AGENT_IDENTITY_SCOPES)
    if "user_code" not in flow:
        raise HTTPException(status_code=500, detail=flow.get("error_description", "Device flow init failed"))

    session_id = str(uuid.uuid4())
    session = {
        "status":       "awaiting_auth",
        "current_step": "Authenticating",
        "steps":        [{"name": n, "status": "pending"} for n in STEPS_AGENT],
        "msal_app":     msal_app,
        "flow":         flow,
        "params":       req.model_dump(),
        "result":       None,
        "error":        None,
    }
    session["steps"][0]["status"] = "in_progress"

    with sessions_lock:
        sessions[session_id] = session

    threading.Thread(target=_agent_identity_worker, args=(session_id,), daemon=True).start()

    return {
        "session_id":       session_id,
        "verification_uri": flow["verification_uri"],
        "user_code":        flow["user_code"],
        "expires_in":       flow.get("expires_in", 900),
    }


@app.get("/api/agent-identity/status/{session_id}")
def agent_identity_status(session_id: str):
    if session_id not in sessions:
        raise HTTPException(status_code=404, detail="Session not found")
    session  = sessions[session_id]
    response = {
        "status":       session["status"],
        "current_step": session["current_step"],
        "steps":        session["steps"],
    }
    if session["status"] == "completed":
        response["result"] = session["result"]
    elif session["status"] == "error":
        response["error"] = session["error"]
    return response


@app.post("/api/agent-identity/create")
def agent_identity_create(req: AgentIdentityRequest):
    """Create an Agent Identity under an existing Blueprint (no user sign-in needed)."""
    bp_msal = msal.ConfidentialClientApplication(
        req.blueprint_app_id,
        authority=f"https://login.microsoftonline.com/{req.tenant_id}",
        client_credential=req.blueprint_secret,
    )
    token_result = bp_msal.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
    if "access_token" not in token_result:
        raise HTTPException(
            status_code=401,
            detail=token_result.get("error_description", "Blueprint token acquisition failed"),
        )

    headers   = _graph_headers(token_result["access_token"])
    agent_body: dict = {
        "displayName":              req.display_name,
        "agentIdentityBlueprintId": req.blueprint_app_id,
        "sponsors@odata.bind":      [f"{GRAPH_BASE}/v1.0/users/{req.sponsor_user_id}"],
    }

    r = requests.post(
        f"{GRAPH_BASE}/beta/serviceprincipals/Microsoft.Graph.AgentIdentity",
        headers=headers, json=agent_body,
    )
    if not r.ok:
        raise HTTPException(status_code=r.status_code, detail=f"Agent Identity creation failed: {r.text}")

    agent = r.json()
    return {
        "success":      True,
        "agent_id":     agent.get("id"),
        "display_name": agent.get("displayName"),
        "app_id":       agent.get("appId"),
    }


# ── Serve frontend (must be last) ─────────────────────────────────────────────
frontend_dir = os.path.join(os.path.dirname(__file__), "..", "frontend")
if os.path.isdir(frontend_dir):
    app.mount("/", StaticFiles(directory=frontend_dir, html=True), name="frontend")


if __name__ == "__main__":
    import uvicorn
    uvicorn.run("main:app", host="0.0.0.0", port=8000, reload=True)
