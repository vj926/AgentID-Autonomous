# Entra Agent Identity Manager — Technical Guide

> **Audience:** Microsoft engineers demonstrating or deploying the Agent Identity capability in a Frontier tenant.
> **Last updated:** April 2026

---

## Table of Contents

1. [What This Tool Does](#1-what-this-tool-does)
2. [Prerequisites — Tools Required](#2-prerequisites--tools-required)
3. [Access Permissions and Roles](#3-access-permissions-and-roles)
4. [Architecture: Two Independent Tracks](#4-architecture-two-independent-tracks)
5. [Track 1 — Create Blueprint (Step-by-Step)](#5-track-1--create-blueprint-step-by-step)
6. [Track 2 — Create Agent Identity (Step-by-Step)](#6-track-2--create-agent-identity-step-by-step)
7. [APIs Used](#7-apis-used)
8. [Authentication Flows Explained](#8-authentication-flows-explained)
9. [Enabling Everything in a Single Script](#9-enabling-everything-in-a-single-script)
10. [Running the Web UI Tool](#10-running-the-web-ui-tool)
11. [FAQ / Troubleshooting](#11-faq--troubleshooting)

---

## 1. What This Tool Does

This tool automates the creation of **Microsoft Entra Agent Identities** — a Frontier-program capability that allows AI agents to have their own managed identity in Microsoft Entra ID, independent of any human user.

There are two key objects:

| Object | What it is | Analogy |
|---|---|---|
| **Blueprint** | An Entra App Registration with type `AgentIdentityBlueprint` | A template / factory |
| **Agent Identity** | An Entra Service Principal tied to a Blueprint | An individual agent instance |

A Blueprint can spawn many Agent Identities. Think of the Blueprint as the class definition and each Agent Identity as an instance.

---

## 2. Prerequisites — Tools Required

### On your machine

| Tool | Version | Why needed |
|---|---|---|
| Python | 3.9 or later | Runs the backend server |
| pip | Comes with Python | Installs Python packages |
| A modern web browser | Any | Accesses the web UI at `localhost:8000` |

### Python packages (installed via pip)

```
fastapi==0.115.12       # Web framework for the backend API
uvicorn[standard]==0.34.2  # ASGI server to run FastAPI
msal==1.32.3            # Microsoft Authentication Library — handles OAuth/device code
requests==2.32.3        # HTTP client for calling Microsoft Graph API
```

Install all at once:
```bash
pip install -r backend/requirements.txt
```

### Microsoft-side setup (one time, done by your Entra admin)

| Item | Details |
|---|---|
| **Frontier tenant** | Your Entra tenant must be enrolled in the Microsoft 365 Frontier program for the Agent Identity APIs to be available |
| **Public Client App Registration** | A registered app in your Frontier tenant with `isFallbackPublicClient = true`. This is the tool's own identity used for device-code sign-in. In this repo: **AgentID-CLI-Tool** (`5e621f60-daac-4e33-b827-9d3dee6a8361`) |
| **Admin consent** | The AgentID-CLI-Tool app must have admin consent granted for the Frontier API scopes listed in Section 3 |

---

## 3. Access Permissions and Roles

### Entra Roles required by the signed-in user

| Role | Why needed |
|---|---|
| **Application Developer** (or higher, e.g., Application Administrator) | Required to create new App Registrations (Blueprints) in the tenant |
| **Owner of the Blueprint app registration** | Required to add/remove credentials (`addPassword` / `removePassword`) on the Blueprint. The user who creates the Blueprint is automatically made an owner. |

### OAuth Scopes requested during sign-in

These are **delegated permissions** — they act on behalf of the signed-in user:

| Scope | What it allows | Used in |
|---|---|---|
| `AgentIdentityBlueprint.Create` | Create a new Blueprint app registration in Entra | Track 1 |
| `AgentIdentityBlueprint.AddRemoveCreds.All` | Add or remove client secrets on a Blueprint | Track 1, Track 2 |
| `AgentIdentityBlueprintPrincipal.Create` | Create a service principal for the Blueprint | Track 1, Track 2 |
| `User.Read` | Read the signed-in user's profile (to get their Object ID for the sponsor field) | Track 1, Track 2 |

> **Important:** These are Frontier-specific scopes. They only work in tenants enrolled in the Frontier program and only on the `AgentID-CLI-Tool` app that has been pre-consented.

### What "sponsor" means

Every Blueprint and every Agent Identity requires at least one **sponsor** — a human user who is accountable for the agent. This is a governance requirement in the Agent Identity model. The tool automatically sets the signed-in user as the sponsor so you never have to enter it manually.

---

## 4. Architecture: Two Independent Tracks

These are **parallel, independent** tracks — not steps of the same flow. A customer may start at either one depending on their situation.

```
┌──────────────────────────────┐      ┌──────────────────────────────────┐
│   TRACK 1: Create Blueprint  │      │  TRACK 2: Create Agent Identity  │
│                              │      │                                  │
│  Use when: You need a new    │      │  Use when: A Blueprint already   │
│  Blueprint that agents can   │      │  exists and you want to create   │
│  be registered under         │      │  a new agent under it            │
│                              │      │                                  │
│  Inputs: Tenant ID,          │      │  Inputs: Tenant ID,              │
│          Display Name        │      │          Blueprint App ID,       │
│                              │      │          Agent Display Name      │
│  Auth: Device Code           │      │                                  │
│                              │      │  Auth: Device Code               │
│  Output: Blueprint ID        │      │                                  │
│          (save this!)        │      │  Output: Agent Identity ID       │
└──────────────────────────────┘      └──────────────────────────────────┘
```

---

## 5. Track 1 — Create Blueprint (Step-by-Step)

This is what happens behind the scenes when you click "Create Blueprint" in the web UI.

### Step 1 — Authenticate (Device Code Flow)

The tool opens a background session with Microsoft's login service using the **Device Code Flow** (suitable for tools without a browser redirect). It gives you a short code and a URL (`https://microsoft.com/devicelogin`). You open that URL, enter the code, and sign in with your Entra account.

*Why device code?* The tool runs locally without a registered redirect URI, so the standard browser redirect ("implicit") flow won't work. Device code is the standard OAuth 2.0 pattern for CLI tools.

```
User signs in at https://microsoft.com/devicelogin
              ↓
Backend polls https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token
              ↓
Receives: Access Token (JWT) with the Frontier API scopes granted
```

### Step 2 — Resolve Sponsor (GET /me)

Before creating the Blueprint, the tool calls `GET /v1.0/me` to get the signed-in user's Entra Object ID. This ID is used as the **sponsor** (accountable human) of the Blueprint. This is a governance requirement — every Blueprint must have at least one sponsor.

### Step 3 — Create the Blueprint App Registration

The tool calls `POST /v1.0/applications/` with a special `@odata.type` property set to `Microsoft.Graph.AgentIdentityBlueprint`. This tells Entra to create a Frontier-type app registration (Blueprint) instead of a regular app.

The body also includes:
- `sponsors@odata.bind` — links the sponsor user
- `owners@odata.bind` — makes the sponsor an owner (so they can manage it later)

### Step 4 — Add a Client Secret

The tool calls `POST /v1.0/applications/{objectId}/addPassword` to create a client secret on the new Blueprint. This secret is needed later when creating Agent Identities under this Blueprint — Agent Identity creation requires authenticating *as the Blueprint itself* (client credentials), not as the user.

The secret is displayed once to the user on the success screen and should be saved securely.

### Step 5 — Create the Blueprint Service Principal

The tool calls `POST /v1.0/serviceprincipals/microsoft.graph.agentIdentityBlueprintPrincipal` to create a Service Principal for the Blueprint. This registers the Blueprint's presence in the tenant's directory (service principal = the "instance" of an app registration in a specific tenant).

**Output:** Blueprint App ID + Secret (save both for use in Track 2).

---

## 6. Track 2 — Create Agent Identity (Step-by-Step)

This is what happens when you click "Create Agent Identity" and enter an existing Blueprint App ID.

### Step 1 — Authenticate (Device Code Flow)

Same device-code sign-in as Track 1. The user authenticates with scopes to manage credentials and create agent principals.

### Step 2 — Fetch Blueprint Object ID

You provide the Blueprint's **App ID** (Client ID). The tool calls:
```
GET /v1.0/applications(appId='{appId}')?$select=id,appId,displayName
```

This is the **alternate key syntax** in Microsoft Graph — it looks up an app registration by its App ID without needing `Application.Read.All` permissions (which would be too broad). It works because the signed-in user is an owner of the Blueprint.

This gives us the internal **Object ID** (different from App ID) that's required for the `addPassword` call.

### Step 3 — Add a Temporary Secret

The tool adds a short-lived secret to the Blueprint:
```
POST /v1.0/applications/{objectId}/addPassword
```

*Why temporary?* Agent Identity creation requires authenticating **as the Blueprint** (not as the user). To get a Blueprint token, we need a client secret. Rather than storing a permanent secret, the tool creates a secret that expires in ~6 weeks, uses it once, then immediately deletes it. The user never sees it.

> **Note:** Azure AD takes a few seconds to replicate a newly created secret. The tool retries the token request up to 5 times with increasing delays (3s, 6s, 9s...) to handle this propagation lag automatically.

### Step 4 — Acquire Blueprint's Own Token

Using the temp secret, the tool acquires a **client credentials token** for the Blueprint app itself:
```
POST https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token
  client_id = {blueprintAppId}
  client_secret = {tempSecret}
  scope = https://graph.microsoft.com/.default
```

This token represents the Blueprint, not the user. The Agent Identity API requires it.

### Step 5 — Create the Agent Identity

Using the Blueprint's token, the tool calls the **beta** Graph endpoint:
```
POST /beta/serviceprincipals/Microsoft.Graph.AgentIdentity
```

Body:
```json
{
  "displayName": "My Agent",
  "agentIdentityBlueprintId": "{blueprintAppId}",
  "sponsors@odata.bind": ["https://graph.microsoft.com/v1.0/users/{userId}"]
}
```

### Step 6 — Clean Up Temporary Secret

Immediately after creating the Agent Identity (success or failure), the tool removes the temp secret:
```
POST /v1.0/applications/{objectId}/removePassword
  {"keyId": "{tempKeyId}"}
```

This keeps the Blueprint clean — no long-lived secrets accumulate from repeated use of this tool.

**Output:** Agent Identity ID (service principal ID in Entra).

---

## 7. APIs Used

| API Call | Method | Purpose |
|---|---|---|
| `login.microsoftonline.com/{tenant}/v2.0/.well-known/openid-configuration` | GET | Resolve domain → Tenant ID (no auth needed) |
| `login.microsoftonline.com/{tenant}/oauth2/v2.0/devicecode` | POST | Start device code flow |
| `login.microsoftonline.com/{tenant}/oauth2/v2.0/token` | POST | Poll for / acquire access token |
| `graph.microsoft.com/v1.0/me` | GET | Get signed-in user's Object ID |
| `graph.microsoft.com/v1.0/applications/` | POST | Create Blueprint app registration |
| `graph.microsoft.com/v1.0/applications/{objId}/addPassword` | POST | Add client secret to Blueprint |
| `graph.microsoft.com/v1.0/applications(appId='{appId}')` | GET | Look up Blueprint by App ID (alternate key) |
| `graph.microsoft.com/v1.0/serviceprincipals/microsoft.graph.agentIdentityBlueprintPrincipal` | POST | Create Blueprint Service Principal |
| `graph.microsoft.com/beta/serviceprincipals/Microsoft.Graph.AgentIdentity` | POST | Create Agent Identity |
| `graph.microsoft.com/v1.0/applications/{objId}/removePassword` | POST | Delete temporary secret (cleanup) |

> **Headers required on every Graph call:**
> ```
> Authorization: Bearer {access_token}
> OData-Version: 4.0
> Content-Type: application/json
> ```

---

## 8. Authentication Flows Explained

### Why two different auth flows?

| Flow | Used for | Why |
|---|---|---|
| **Device Code (Delegated)** | Blueprint creation, fetching Blueprint, adding/removing secrets | These operations need a human in the loop — "this person is accountable" |
| **Client Credentials (App-only)** | Creating Agent Identity | The Agent Identity API requires the request to come from the Blueprint itself, not from a user |

### Why not use az cli tokens?

The `az` CLI always injects `Directory.AccessAsUser.All` into tokens. The Frontier Agent Identity APIs explicitly **block** tokens that contain this scope (returns 403). This tool uses MSAL directly to request only the minimal required scopes.

---

## 9. Enabling Everything in a Single Script

The file `demo_cli.py` in this folder is a **standalone CLI script** you can run multiple times for customer demos. It requires no web browser — everything runs in the terminal.

```bash
# Install dependencies (one-time setup)
pip install msal requests

# Run the demo script
python demo_cli.py
```

The script will:
1. Ask you: Create Blueprint or Create Agent Identity?
2. Ask for the minimal required inputs (tenant domain, display name, etc.)
3. Show you the device code URL + code to authenticate
4. Run all the Graph API steps with live progress output
5. Print the final IDs at the end

---

## 10. Running the Web UI Tool

```bash
# From the AgentID folder
cd backend
pip install -r requirements.txt
py -m uvicorn main:app --host 0.0.0.0 --port 8000

# Open in browser
# http://localhost:8000
```

The web UI is served as static files from the `frontend/` folder directly by FastAPI.

---

## 11. FAQ / Troubleshooting

### "No sponsor specified" error
The `/me` call failed silently (usually a scope issue) and `user_id` was `None`. Ensure `User.Read` is included in the scopes and the signed-in user has a valid Entra profile.

### "AADSTS650053: scope doesn't exist"
You requested an app-only permission (`Application.ReadWrite.OwnedBy`) as a delegated scope. These are different permission types. This tool only uses delegated scopes.

### "Invalid client secret" (AADSTS7000215) immediately after addPassword
Azure AD replicates new credentials with a short delay. The tool now retries automatically up to 5 times. If it still fails, wait 30 seconds and try again.

### "Blueprint not found (403)" on Track 2
The signed-in user is not an owner of that Blueprint. Either sign in with the account that created it, or go to Entra portal → App registrations → select the Blueprint → Owners → add yourself.

### "AADSTS7000215" with a blueprint ID you didn't create
You may have entered the **Object ID** instead of the **App ID (Client ID)**. These look similar (both are GUIDs) but are different fields. In Entra portal → App registrations → select the app → Overview → look for **Application (client) ID**, not Object ID.

### Frontier API returns 403 with "Access denied"
Your tenant is not enrolled in the Microsoft 365 Frontier program, or the `AgentID-CLI-Tool` app registration does not have admin consent for the Frontier scopes in your tenant.
