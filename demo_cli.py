#!/usr/bin/env python3
"""
Entra Agent Identity — Demo CLI Script
=======================================
Run interactively or fully autonomous via a config file.

Usage:
    # Interactive (prompts for all inputs)
    py demo_cli.py

    # Autonomous (reads everything from config file)
    py demo_cli.py --config config.json

Config file modes:
    "mode": "blueprint"       — create a Blueprint only
    "mode": "agent-identity"  — create an Agent Identity under an existing Blueprint
    "mode": "both"            — create Blueprint + Agent Identity (single sign-in)

Works on Windows, Mac, Linux.
"""

import sys
import time
import json
import argparse
import requests
import msal

# ── Configuration ──────────────────────────────────────────────────────────────
GRAPH_BASE        = "https://graph.microsoft.com"
CLI_CLIENT_ID     = "5e621f60-daac-4e33-b827-9d3dee6a8361"   # AgentID-CLI-Tool (Frontier)

BLUEPRINT_SCOPES  = [
    "https://graph.microsoft.com/AgentIdentityBlueprint.Create",
    "https://graph.microsoft.com/AgentIdentityBlueprint.AddRemoveCreds.All",
    "https://graph.microsoft.com/AgentIdentityBlueprintPrincipal.Create",
    "User.Read",
]

AGENT_SCOPES = [
    "https://graph.microsoft.com/AgentIdentityBlueprint.AddRemoveCreds.All",
    "https://graph.microsoft.com/AgentIdentityBlueprintPrincipal.Create",
    "User.Read",
]


# ── Helpers ────────────────────────────────────────────────────────────────────

def graph_headers(token: str) -> dict:
    return {
        "Authorization": f"Bearer {token}",
        "OData-Version": "4.0",
        "Content-Type": "application/json",
    }


def print_step(msg: str):
    print(f"\n  ✦  {msg}")


def print_ok(msg: str):
    print(f"     ✅ {msg}")


def print_err(msg: str):
    print(f"     ❌ {msg}")
    sys.exit(1)


def resolve_tenant(domain: str) -> str:
    """Convert a domain like contoso.onmicrosoft.com → tenant GUID."""
    url = f"https://login.microsoftonline.com/{domain}/v2.0/.well-known/openid-configuration"
    r = requests.get(url, timeout=10)
    if not r.ok:
        print_err(f"Could not resolve tenant from domain '{domain}'. Check the domain and try again.")
    issuer = r.json().get("issuer", "")
    parts  = [p for p in issuer.split("/") if p]
    tid    = parts[-2] if len(parts) >= 2 else None
    if not tid or len(tid) != 36:
        print_err("Could not parse Tenant ID from OIDC discovery endpoint.")
    return tid


def device_code_signin(tenant_id: str, scopes: list) -> str:
    """
    Runs the device-code OAuth flow.
    Shows the user the URL + code, waits for them to sign in, returns the access token.
    """
    msal_app = msal.PublicClientApplication(
        CLI_CLIENT_ID,
        authority=f"https://login.microsoftonline.com/{tenant_id}",
    )
    flow = msal_app.initiate_device_flow(scopes=scopes)
    if "user_code" not in flow:
        print_err(f"Failed to start device code flow: {flow.get('error_description')}")

    print(f"\n  ┌─────────────────────────────────────────────────────────┐")
    print(f"  │  Open this URL:  {flow['verification_uri']:<40}│")
    print(f"  │  Enter code:     {flow['user_code']:<40}│")
    print(f"  └─────────────────────────────────────────────────────────┘")
    print("  Waiting for you to sign in", end="", flush=True)

    result = msal_app.acquire_token_by_device_flow(flow)   # blocks until signed in or timeout

    print()   # newline after dots
    if "access_token" not in result:
        print_err(f"Authentication failed: {result.get('error_description', 'timeout or cancelled')}")

    return result["access_token"]


def get_my_user_id(token: str) -> str | None:
    """Return signed-in user's Entra Object ID (for sponsor field)."""
    r = requests.get(f"{GRAPH_BASE}/v1.0/me", headers=graph_headers(token))
    return r.json().get("id") if r.ok else None


# ── Track 1: Create Blueprint ──────────────────────────────────────────────────

def create_blueprint(tenant_id: str, display_name: str) -> dict:
    """
    Full Blueprint creation flow:
      1. Device code auth
      2. Resolve sponsor (GET /me)
      3. Create Blueprint app registration
      4. Add client secret
      5. Create Blueprint service principal
    Returns dict with blueprint_app_id, blueprint_secret, etc.
    """
    print_step("Authenticating — sign in with your Entra admin account")
    token   = device_code_signin(tenant_id, BLUEPRINT_SCOPES)
    headers = graph_headers(token)
    print_ok("Signed in successfully")

    print_step("Resolving your user ID (for sponsor)")
    user_id = get_my_user_id(token)
    if not user_id:
        print_err("Could not read your user profile. Ensure User.Read consent is granted.")
    print_ok(f"Sponsor user ID: {user_id}")

    print_step(f"Creating Blueprint: '{display_name}'")
    bp_body = {
        "@odata.type": "Microsoft.Graph.AgentIdentityBlueprint",
        "displayName":         display_name,
        "sponsors@odata.bind": [f"{GRAPH_BASE}/v1.0/users/{user_id}"],
        "owners@odata.bind":   [f"{GRAPH_BASE}/v1.0/users/{user_id}"],
    }
    r = requests.post(f"{GRAPH_BASE}/v1.0/applications/", headers=headers, json=bp_body)
    if not r.ok:
        print_err(f"Blueprint creation failed ({r.status_code}): {r.text}")

    blueprint  = r.json()
    bp_app_id  = blueprint["appId"]
    bp_obj_id  = blueprint["id"]
    print_ok(f"Blueprint created — App ID: {bp_app_id}")

    print_step("Adding client secret to Blueprint")
    secret_body = {"passwordCredential": {
        "displayName": "Demo Secret",
        "endDateTime": "2027-01-01T00:00:00Z",
    }}
    r = requests.post(
        f"{GRAPH_BASE}/v1.0/applications/{bp_obj_id}/addPassword",
        headers=headers, json=secret_body,
    )
    if not r.ok:
        print_err(f"Secret creation failed ({r.status_code}): {r.text}")

    secret_text = r.json()["secretText"]
    print_ok("Client secret created")

    print_step("Creating Blueprint Service Principal")
    r = requests.post(
        f"{GRAPH_BASE}/v1.0/serviceprincipals/microsoft.graph.agentIdentityBlueprintPrincipal",
        headers=headers, json={"appId": bp_app_id},
    )
    sp_id = r.json().get("id", "N/A") if r.ok else "N/A"
    if r.ok:
        print_ok(f"Service Principal created — ID: {sp_id}")
    else:
        print(f"     ⚠️  Service Principal step had an issue ({r.status_code}), continuing...")

    return {
        "blueprint_app_id":     bp_app_id,
        "blueprint_obj_id":     bp_obj_id,
        "blueprint_secret":     secret_text,
        "service_principal_id": sp_id,
        "display_name":         display_name,
        "sponsor_user_id":      user_id,
        "tenant_id":            tenant_id,
    }


# ── Track 2: Create Agent Identity ────────────────────────────────────────────

def create_agent_identity(tenant_id: str, blueprint_app_id: str, display_name: str) -> dict:
    """
    Full Agent Identity creation flow:
      1. Device code auth
      2. Fetch Blueprint Object ID (alternate key lookup)
      3. Add temporary secret to Blueprint
      4. Acquire Blueprint client-credentials token (with retry for propagation delay)
      5. Create Agent Identity
      6. Remove temporary secret (cleanup)
    Returns dict with agent_id, display_name, blueprint info.
    """
    print_step("Authenticating — sign in with the account that owns the Blueprint")
    token   = device_code_signin(tenant_id, AGENT_SCOPES)
    headers = graph_headers(token)
    print_ok("Signed in successfully")

    print_step("Resolving your user ID (for sponsor)")
    user_id = get_my_user_id(token)
    print_ok(f"Sponsor user ID: {user_id or 'not resolved — sponsor will be skipped'}")

    print_step(f"Looking up Blueprint by App ID: {blueprint_app_id}")
    r = requests.get(
        f"{GRAPH_BASE}/v1.0/applications(appId='{blueprint_app_id}')?$select=id,appId,displayName",
        headers=headers,
    )
    if not r.ok:
        print_err(
            f"Blueprint not found ({r.status_code}). "
            f"Ensure you are signed in as an owner of app '{blueprint_app_id}'."
        )
    bp_obj_id    = r.json()["id"]
    bp_name      = r.json().get("displayName", blueprint_app_id)
    print_ok(f"Found Blueprint: '{bp_name}' (Object ID: {bp_obj_id})")

    print_step("Adding temporary credential to Blueprint (auto-cleaned after use)")
    temp_body = {"passwordCredential": {
        "displayName": "AgentID-Demo-Temp",
        "endDateTime": "2026-06-01T00:00:00Z",
    }}
    r = requests.post(
        f"{GRAPH_BASE}/v1.0/applications/{bp_obj_id}/addPassword",
        headers=headers, json=temp_body,
    )
    if not r.ok:
        print_err(f"Could not add temp credential ({r.status_code}): {r.text}")

    temp_secret = r.json()["secretText"]
    temp_key_id = r.json()["keyId"]
    print_ok("Temporary credential added")

    print_step("Acquiring Blueprint token (retrying for Azure AD propagation...)")
    bp_token = None
    for attempt in range(5):
        if attempt > 0:
            wait = 3 * attempt
            print(f"     ↩  Attempt {attempt + 1}: waiting {wait}s for credential to propagate...", flush=True)
            time.sleep(wait)

        bp_msal = msal.ConfidentialClientApplication(
            blueprint_app_id,
            authority=f"https://login.microsoftonline.com/{tenant_id}",
            client_credential=temp_secret,
        )
        result = bp_msal.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
        if "access_token" in result:
            bp_token = result["access_token"]
            break

    if not bp_token:
        # Cleanup before giving up
        requests.post(
            f"{GRAPH_BASE}/v1.0/applications/{bp_obj_id}/removePassword",
            headers=headers, json={"keyId": temp_key_id},
        )
        print_err(f"Blueprint token acquisition failed: {result.get('error_description')}")

    print_ok("Blueprint token acquired")

    print_step(f"Creating Agent Identity: '{display_name}'")
    agent_body: dict = {
        "displayName":              display_name,
        "agentIdentityBlueprintId": blueprint_app_id,
    }
    if user_id:
        agent_body["sponsors@odata.bind"] = [f"{GRAPH_BASE}/v1.0/users/{user_id}"]

    bp_headers = graph_headers(bp_token)
    r = requests.post(
        f"{GRAPH_BASE}/beta/serviceprincipals/Microsoft.Graph.AgentIdentity",
        headers=bp_headers, json=agent_body,
    )
    creation_ok = r.ok
    agent = r.json() if r.ok else {}

    print_step("Cleaning up temporary credential")
    requests.post(
        f"{GRAPH_BASE}/v1.0/applications/{bp_obj_id}/removePassword",
        headers=headers, json={"keyId": temp_key_id},
    )
    print_ok("Temporary credential removed")

    if not creation_ok:
        print_err(f"Agent Identity creation failed ({r.status_code}): {r.text}")

    return {
        "agent_id":         agent.get("id"),
        "display_name":     agent.get("displayName"),
        "blueprint_app_id": blueprint_app_id,
        "blueprint_name":   bp_name,
        "tenant_id":        tenant_id,
    }


# ── Both: Blueprint + Agent Identity in one flow (no second sign-in) ──────────

def create_agent_identity_from_credentials(
    tenant_id: str,
    blueprint_app_id: str,
    blueprint_secret: str,
    sponsor_user_id: str,
    display_name: str,
    blueprint_name: str,
) -> dict:
    """
    Create an Agent Identity using already-known Blueprint credentials.
    Used in 'both' mode — no second device-code sign-in needed.
    """
    print_step(f"Creating Agent Identity: '{display_name}' (using Blueprint credentials)")

    bp_msal = msal.ConfidentialClientApplication(
        blueprint_app_id,
        authority=f"https://login.microsoftonline.com/{tenant_id}",
        client_credential=blueprint_secret,
    )
    result = bp_msal.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
    if "access_token" not in result:
        print_err(f"Could not get Blueprint token: {result.get('error_description')}")

    bp_headers = graph_headers(result["access_token"])
    agent_body: dict = {
        "displayName":              display_name,
        "agentIdentityBlueprintId": blueprint_app_id,
    }
    if sponsor_user_id:
        agent_body["sponsors@odata.bind"] = [f"{GRAPH_BASE}/v1.0/users/{sponsor_user_id}"]

    r = requests.post(
        f"{GRAPH_BASE}/beta/serviceprincipals/Microsoft.Graph.AgentIdentity",
        headers=bp_headers, json=agent_body,
    )
    if not r.ok:
        print_err(f"Agent Identity creation failed ({r.status_code}): {r.text}")

    agent = r.json()
    print_ok(f"Agent Identity created — ID: {agent.get('id')}")
    return {
        "agent_id":         agent.get("id"),
        "display_name":     agent.get("displayName"),
        "blueprint_app_id": blueprint_app_id,
        "blueprint_name":   blueprint_name,
        "tenant_id":        tenant_id,
    }


# ── Print Results ──────────────────────────────────────────────────────────────

def print_blueprint_result(result: dict):
    print("\n" + "═" * 60)
    print("  🎉  BLUEPRINT CREATED SUCCESSFULLY")
    print("═" * 60)
    print(f"  Blueprint Name    : {result['display_name']}")
    print(f"  Blueprint ID      : {result['blueprint_app_id']}")
    print(f"  Blueprint Secret  : {result['blueprint_secret']}")
    print()
    print("  ⚠️  Save the Blueprint ID and Secret — you will need")
    print("      them to create Agent Identities under this Blueprint.")
    print("═" * 60 + "\n")


def print_agent_result(result: dict):
    print("\n" + "═" * 60)
    print("  🎉  AGENT IDENTITY CREATED SUCCESSFULLY")
    print("═" * 60)
    print(f"  Agent Name        : {result['display_name']}")
    print(f"  Agent ID          : {result['agent_id']}")
    print(f"  Blueprint ID      : {result['blueprint_app_id']}")
    print(f"  Blueprint Name    : {result['blueprint_name']}")
    print("═" * 60 + "\n")


def print_both_result(bp_result: dict, agent_result: dict):
    print("\n" + "═" * 60)
    print("  🎉  BLUEPRINT + AGENT IDENTITY CREATED SUCCESSFULLY")
    print("═" * 60)
    print(f"  Blueprint Name    : {bp_result['display_name']}")
    print(f"  Blueprint ID      : {bp_result['blueprint_app_id']}")
    print(f"  Blueprint Secret  : {bp_result['blueprint_secret']}")
    print()
    print(f"  Agent Name        : {agent_result['display_name']}")
    print(f"  Agent ID          : {agent_result['agent_id']}")
    print()
    print("  ⚠️  Save the Blueprint ID and Secret above.")
    print("═" * 60 + "\n")


# ── Config loader ──────────────────────────────────────────────────────────────

def load_config(path: str) -> dict:
    try:
        with open(path, encoding="utf-8") as f:
            cfg = json.load(f)
    except FileNotFoundError:
        print(f"\n  ❌  Config file not found: {path}")
        sys.exit(1)
    except json.JSONDecodeError as e:
        print(f"\n  ❌  Config file is not valid JSON: {e}")
        sys.exit(1)

    mode = cfg.get("mode", "").strip().lower()
    if mode not in ("blueprint", "agent-identity", "both"):
        print(f'\n  ❌  Config "mode" must be "blueprint", "agent-identity", or "both". Got: {mode!r}')
        sys.exit(1)

    required: dict = {
        "blueprint":      ["tenant_domain", "blueprint_name"],
        "agent-identity": ["tenant_domain", "blueprint_app_id", "agent_name"],
        "both":           ["tenant_domain", "blueprint_name", "agent_name"],
    }
    for field in required[mode]:
        if not cfg.get(field, "").strip():
            print(f'\n  ❌  Config is missing required field "{field}" for mode "{mode}".')
            sys.exit(1)

    return cfg


# ── Main ───────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Entra Agent Identity Manager — Demo CLI",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  py demo_cli.py                        # interactive mode
  py demo_cli.py --config config.json   # autonomous mode (reads config.json)
        """,
    )
    parser.add_argument("--config", metavar="FILE", help="Path to JSON config file for autonomous mode")
    args = parser.parse_args()

    print()
    print("╔══════════════════════════════════════════════════════════╗")
    print("║     Entra Agent Identity Manager — Demo CLI              ║")
    print("╚══════════════════════════════════════════════════════════╝")

    # ── Autonomous mode ───────────────────────────────────────────────────────
    if args.config:
        cfg = load_config(args.config)
        mode = cfg["mode"].strip().lower()
        print(f"\n  Mode : {mode.upper()}")
        print(f"  Using config: {args.config}\n")

        print_step(f"Resolving tenant ID for '{cfg['tenant_domain']}'")
        tenant_id = resolve_tenant(cfg["tenant_domain"])
        print_ok(f"Tenant ID: {tenant_id}")

        if mode == "blueprint":
            bp = create_blueprint(tenant_id, cfg["blueprint_name"])
            print_blueprint_result(bp)

        elif mode == "agent-identity":
            ag = create_agent_identity(tenant_id, cfg["blueprint_app_id"], cfg["agent_name"])
            print_agent_result(ag)

        elif mode == "both":
            # Create blueprint first — device code sign-in happens here (only once)
            bp = create_blueprint(tenant_id, cfg["blueprint_name"])
            print_blueprint_result(bp)

            # Immediately create agent identity using the blueprint's own credentials
            # No second sign-in needed — Blueprint secret was just created
            ag = create_agent_identity_from_credentials(
                tenant_id        = tenant_id,
                blueprint_app_id = bp["blueprint_app_id"],
                blueprint_secret = bp["blueprint_secret"],
                sponsor_user_id  = bp["sponsor_user_id"],
                display_name     = cfg["agent_name"],
                blueprint_name   = bp["display_name"],
            )
            print_both_result(bp, ag)

        return

    # ── Interactive mode ──────────────────────────────────────────────────────
    print()
    print("  What would you like to do?")
    print("    [1]  Create a new Blueprint")
    print("    [2]  Create an Agent Identity (Blueprint already exists)")
    print("    [3]  Create Blueprint + Agent Identity together (autonomous)")
    print()
    choice = input("  Enter 1, 2, or 3: ").strip()

    if choice not in ("1", "2", "3"):
        print("  Invalid choice. Please run the script again and enter 1, 2, or 3.")
        sys.exit(1)

    print()
    print("  Enter your Frontier tenant domain")
    print("  (e.g. yourcompany.onmicrosoft.com  or  contoso.onmicrosoft.com)")
    domain = input("  Tenant domain: ").strip()

    print_step(f"Resolving tenant ID for '{domain}'")
    tenant_id = resolve_tenant(domain)
    print_ok(f"Tenant ID: {tenant_id}")

    if choice == "1":
        print()
        name = input("  Blueprint display name: ").strip()
        if not name:
            print("  Display name cannot be empty.")
            sys.exit(1)
        bp = create_blueprint(tenant_id, name)
        print_blueprint_result(bp)

    elif choice == "2":
        print()
        bp_app_id = input("  Blueprint App ID (Client ID): ").strip()
        if not bp_app_id:
            print("  Blueprint App ID cannot be empty.")
            sys.exit(1)
        print()
        agent_name = input("  Agent Identity display name: ").strip()
        if not agent_name:
            print("  Agent name cannot be empty.")
            sys.exit(1)
        ag = create_agent_identity(tenant_id, bp_app_id, agent_name)
        print_agent_result(ag)

    elif choice == "3":
        print()
        bp_name = input("  Blueprint display name: ").strip()
        if not bp_name:
            print("  Blueprint display name cannot be empty.")
            sys.exit(1)
        print()
        agent_name = input("  Agent Identity display name: ").strip()
        if not agent_name:
            print("  Agent name cannot be empty.")
            sys.exit(1)

        # Single sign-in → create both
        bp = create_blueprint(tenant_id, bp_name)
        print_blueprint_result(bp)

        ag = create_agent_identity_from_credentials(
            tenant_id        = tenant_id,
            blueprint_app_id = bp["blueprint_app_id"],
            blueprint_secret = bp["blueprint_secret"],
            sponsor_user_id  = bp["sponsor_user_id"],
            display_name     = agent_name,
            blueprint_name   = bp["display_name"],
        )
        print_both_result(bp, ag)


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n\n  Cancelled by user.\n")
        sys.exit(0)
