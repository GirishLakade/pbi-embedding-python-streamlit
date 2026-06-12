"""
Power BI Quick Create — Streamlit Embed App
============================================
Embeds a Power BI Quick Create report for any dataset / workspace,
using the signed-in user's AAD token (User Owns Data flow).

Authentication options:
  1. Device Code Flow  — recommended; works from localhost, Azure Web App, etc.
  2. Paste Bearer Token — fallback / dev mode (grab from browser DevTools)
"""

from __future__ import annotations

import threading

import msal
import requests
import streamlit as st

# ── Page config ────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Power BI Quick Create",
    page_icon="📊",
    layout="wide",
)

# ── Constants ──────────────────────────────────────────────────────────
PBI_SCOPES   = ["https://analysis.windows.net/powerbi/api/.default"]
PBI_API_BASE = "https://api.powerbi.com/v1.0/myorg"

# ── Session-state defaults ─────────────────────────────────────────────
_DEFAULTS: dict = {
    "access_token": None,   # str | None
    "auth_flow":    None,   # dict | None  — MSAL device-flow payload
    "auth_bucket":  None,   # dict | None  — {token, error, done}
    "embed_ready":  False,
}
for _k, _v in _DEFAULTS.items():
    st.session_state.setdefault(_k, _v)


# ═══════════════════════════════════════════════════════════════════════
# Auth helpers
# ═══════════════════════════════════════════════════════════════════════

def _build_pca(client_id: str, tenant_id: str) -> msal.PublicClientApplication:
    return msal.PublicClientApplication(
        client_id,
        authority=f"https://login.microsoftonline.com/{tenant_id}",
    )


def _token_worker(
    pca: msal.PublicClientApplication,
    flow: dict,
    bucket: dict,
) -> None:
    """
    Runs in a daemon thread.
    Blocks (polls) until the user completes sign-in or the flow expires.
    Deposits result into the shared `bucket` dict so the main thread can read it.
    """
    try:
        result = pca.acquire_token_by_device_flow(flow)
        if "access_token" in result:
            bucket["token"] = result["access_token"]
        else:
            bucket["error"] = result.get("error_description", "Authentication failed.")
    except Exception as exc:  # noqa: BLE001
        bucket["error"] = str(exc)
    finally:
        bucket["done"] = True


def start_device_flow(client_id: str, tenant_id: str) -> None:
    """Kick off device-code flow and store state in session."""
    pca    = _build_pca(client_id, tenant_id)
    flow   = pca.initiate_device_flow(scopes=PBI_SCOPES)
    bucket: dict = {"token": None, "error": None, "done": False}

    threading.Thread(
        target=_token_worker,
        args=(pca, flow, bucket),
        daemon=True,
    ).start()

    st.session_state.auth_flow   = flow
    st.session_state.auth_bucket = bucket


# ═══════════════════════════════════════════════════════════════════════
# Power BI REST API helper
# ═══════════════════════════════════════════════════════════════════════

def pbi_get(path: str) -> dict:
    headers = {"Authorization": f"Bearer {st.session_state.access_token}"}
    r = requests.get(f"{PBI_API_BASE}{path}", headers=headers, timeout=15)
    r.raise_for_status()
    return r.json()


# ═══════════════════════════════════════════════════════════════════════
# Embed HTML builder
# ═══════════════════════════════════════════════════════════════════════

def build_embed_html(token: str, dataset_id: str, workspace_id: str, height: int) -> str:
    """
    Returns a self-contained HTML page that loads the Power BI JS SDK and
    calls powerbi.quickCreate() with the user's AAD token.

    Quick Create auto-generates a visual from the given dataset — no
    pre-existing report or embed token needed.

    window.powerbi  → default Service singleton created by the CDN script
    TokenType.Aad   → user-owned-data flow; your AAD token IS the credential
    """
    return f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <!--
    powerbi-client CDN — provides:
      window['powerbi-client'].models  (TokenType, etc.)
      window.powerbi                   (pre-created Service instance)
  -->
  <script src="https://cdn.jsdelivr.net/npm/powerbi-client@2.22.3/dist/powerbi.js"></script>
  <style>
    *, *::before, *::after {{ box-sizing: border-box; margin: 0; padding: 0; }}
    html, body {{ height: 100%; overflow: hidden; background: transparent; }}
    #pbi-root  {{ width: 100%; height: {height}px; }}
    #pbi-error {{
      display: none; padding: 1rem;
      color: #922; background: #fef2f2;
      font: 13px/1.6 'Segoe UI', sans-serif; border-radius: 6px;
    }}
  </style>
</head>
<body>
  <div id="pbi-root"></div>
  <div id="pbi-error"></div>

  <script>
  (function () {{
    'use strict';

    var models = window['powerbi-client'].models;
    var pbi    = window.powerbi;   // pre-created Service singleton from CDN

    var root   = document.getElementById('pbi-root');
    var errDiv = document.getElementById('pbi-error');

    function showError(msg) {{
      errDiv.style.display = 'block';
      errDiv.textContent   = '\u26A0\uFE0F  ' + msg;
    }}

    if (!pbi) {{
      showError('powerbi-client SDK failed to load. Check network / CSP headers.');
      return;
    }}

    /*
     * Quick Create configuration
     * --------------------------
     * type        : 'quickCreate'   → tells the SDK this is a Quick Create embed
     * tokenType   : TokenType.Aad   → pass the raw AAD token; no GenerateToken call needed
     * accessToken : user's AAD JWT  → acquired via MSAL Device Code or pasted manually
     * datasetId   : the semantic model to auto-visualise
     * groupId     : the workspace containing that dataset
     * embedUrl    : base Quick Create embed endpoint; SDK appends query params
     */
    var cfg = {{
      type        : 'quickCreate',
      tokenType   : models.TokenType.Aad,
      accessToken : '{token}',
      datasetId   : '{dataset_id}',
      groupId     : '{workspace_id}',
      embedUrl    : 'https://app.powerbi.com/reportEmbed?quickCreate=true'
    }};

    try {{
      var report = pbi.quickCreate(root, cfg);

      report.on('error',    function (ev) {{
        showError('Power BI error: ' + JSON.stringify(ev.detail));
      }});
      report.on('loaded',   function () {{ console.log('[PBI] Quick Create loaded.'); }});
      report.on('rendered', function () {{ console.log('[PBI] Quick Create rendered.'); }});

    }} catch (err) {{
      showError('Embed initialisation error: ' + err.message);
    }}
  }})();
  </script>
</body>
</html>"""


# ═══════════════════════════════════════════════════════════════════════
# Sidebar
# ═══════════════════════════════════════════════════════════════════════

with st.sidebar:
    st.title("⚙️ Azure AD Config")

    client_id: str = st.text_input(
        "Client ID",
        value=st.secrets.get("CLIENT_ID", ""),
        help="Application (client) ID of your Azure AD app registration.",
    )
    tenant_id: str = st.text_input(
        "Tenant ID",
        value=st.secrets.get("TENANT_ID", "common"),
        help="Your Azure AD tenant ID, or 'common' for multi-tenant.",
    )

    st.divider()

    # Auth status pill
    if st.session_state.access_token:
        st.success("🔐 Signed in")
        if st.button("Sign Out", use_container_width=True):
            for k in _DEFAULTS:
                st.session_state[k] = _DEFAULTS[k]
            st.rerun()
    else:
        st.warning("🔓 Not signed in")

    st.divider()
    st.caption(
        "**Scopes requested**\n\n"
        "`analysis.windows.net/powerbi/api/.default`\n\n"
        "Tokens are held in session memory only — never written to disk."
    )


# ═══════════════════════════════════════════════════════════════════════
# Main layout
# ═══════════════════════════════════════════════════════════════════════

st.title("📊 Power BI Quick Create")
st.caption(
    "Auto-generate a report visual from any dataset in your workspace. "
    "Uses your own AAD identity — no service principal needed."
)

# ─────────────────────────────────────────────────────────────────────
# STEP 1 — Authentication
# ─────────────────────────────────────────────────────────────────────
with st.expander("① Authenticate", expanded=not bool(st.session_state.access_token)):

    tab_device, tab_paste = st.tabs(["🔑 Device Code Flow", "📋 Paste Token (dev)"])

    # ── Device Code tab ──────────────────────────────────────────────
    with tab_device:
        if st.session_state.access_token:
            st.success("✅ Already authenticated. Collapse this section and continue.")

        elif not st.session_state.auth_flow:
            st.markdown(
                "Uses **OAuth 2.0 Device Code** — no redirect URI needed. "
                "Works from localhost, Azure Web Apps, Codespaces, etc."
            )
            disabled = not (client_id and tenant_id)
            if st.button("▶ Start Sign-in", type="primary", disabled=disabled):
                with st.spinner("Initiating device flow…"):
                    start_device_flow(client_id, tenant_id)
                st.rerun()
            if disabled:
                st.caption("⬅ Enter Client ID and Tenant ID in the sidebar first.")

        else:
            flow = st.session_state.auth_flow
            st.info(
                f"**Step 1** — Open &nbsp;[{flow['verification_uri']}]({flow['verification_uri']}) in a new tab.  \n"
                f"**Step 2** — Enter code &nbsp;`{flow['user_code']}` and sign in with your Microsoft account.  \n"
                f"**Step 3** — Return here and click **Check Status**."
            )
            c1, c2, _ = st.columns([1.2, 1.2, 5])
            with c1:
                if st.button("✅ Check Status", type="primary"):
                    b = st.session_state.auth_bucket or {}
                    if b.get("done"):
                        if b.get("token"):
                            st.session_state.access_token = b["token"]
                            st.session_state.auth_flow    = None
                            st.session_state.auth_bucket  = None
                            st.success("Authenticated! 🎉")
                            st.rerun()
                        else:
                            st.error(f"Auth failed: {b.get('error', 'Unknown error')}")
                    else:
                        st.warning("Still waiting — complete sign-in in your browser, then check again.")
            with c2:
                if st.button("🔄 Restart"):
                    st.session_state.auth_flow   = None
                    st.session_state.auth_bucket = None
                    st.rerun()

    # ── Paste-token tab (dev/fallback) ────────────────────────────────
    with tab_paste:
        st.caption(
            "**How to get your token:**  \n"
            "Open Power BI in your browser → F12 DevTools → Network tab → "
            "any request to `api.powerbi.com` → **Authorization** header.  \n"
            "Copy everything **after** `Bearer ` (don't include `Bearer ` itself)."
        )
        raw_token = st.text_area(
            "Bearer token",
            height=110,
            placeholder="eyJ0eXAiOiJKV1QiLCJhbGciOiJSUzI1NiIs...",
        )
        if st.button("💾 Use This Token"):
            cleaned = raw_token.strip().removeprefix("Bearer ").strip()
            if cleaned:
                st.session_state.access_token = cleaned
                st.session_state.embed_ready  = False
                st.success("Token stored in session state.")
                st.rerun()
            else:
                st.error("Token cannot be empty.")


# ─────────────────────────────────────────────────────────────────────
# STEP 2 — Dataset & Workspace
# ─────────────────────────────────────────────────────────────────────
with st.expander("② Dataset & Workspace", expanded=True):

    col_ws, col_ds = st.columns(2)
    with col_ws:
        workspace_id: str = st.text_input(
            "Workspace ID (groupId)",
            key="workspace_id",
            placeholder="xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx",
            help="Found in the Power BI URL: `app.powerbi.com/groups/{workspaceId}/...`",
        )
    with col_ds:
        dataset_id: str = st.text_input(
            "Dataset ID (Semantic Model ID)",
            key="dataset_id",
            placeholder="xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx",
            help="Workspace → Datasets ⋯ → Settings → Dataset ID",
        )

    # Optional: browse datasets in workspace via REST API
    if workspace_id and st.session_state.access_token:
        if st.button("🗂 Browse datasets in this workspace"):
            try:
                resp = pbi_get(f"/groups/{workspace_id}/datasets")
                rows = [
                    {
                        "Name":           d["name"],
                        "Dataset ID":     d["id"],
                        "Configured By":  d.get("configuredBy", ""),
                        "Is Refreshable": d.get("isRefreshable", False),
                    }
                    for d in resp.get("value", [])
                ]
                if rows:
                    st.dataframe(rows, use_container_width=True, hide_index=True)
                    st.caption("Copy a Dataset ID from the table above and paste it into the field.")
                else:
                    st.info("No datasets found in this workspace (or you lack access).")
            except requests.HTTPError as exc:
                st.error(f"Power BI API {exc.response.status_code}: {exc.response.text[:300]}")
            except Exception as exc:  # noqa: BLE001
                st.error(str(exc))
    elif workspace_id and not st.session_state.access_token:
        st.caption("Authenticate first to browse datasets.")


# ─────────────────────────────────────────────────────────────────────
# STEP 3 — Embed
# ─────────────────────────────────────────────────────────────────────
st.header("③ Quick Create Report")

_token = st.session_state.access_token
_ws_id = st.session_state.get("workspace_id", "")
_ds_id = st.session_state.get("dataset_id",  "")

if not (_token and _ws_id and _ds_id):
    missing = []
    if not _token: missing.append("Sign in (① Authenticate)")
    if not _ws_id: missing.append("Workspace ID (②)")
    if not _ds_id: missing.append("Dataset ID (②)")
    st.info("⬆ Still needed: " + " · ".join(missing))

else:
    embed_height: int = st.slider(
        "Frame height", min_value=400, max_value=1200, value=720, step=40, format="%dpx"
    )

    if st.button("🚀 Launch Quick Create", type="primary", use_container_width=False):
        st.session_state.embed_ready = True

    if st.session_state.embed_ready:
        html = build_embed_html(_token, _ds_id, _ws_id, embed_height)
        st.components.v1.html(html, height=embed_height + 4, scrolling=False)
        st.caption(
            "⚠️ AAD tokens expire in ~60 min. "
            "If the embed goes blank, sign out, re-authenticate, and reload."
        )
