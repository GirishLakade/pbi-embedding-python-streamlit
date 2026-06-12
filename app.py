import streamlit as st
import streamlit.components.v1 as components
import msal

# --- 1. Configuration (Replace with your actual Azure AD App details) ---
CLIENT_ID = "YOUR_AZURE_AD_CLIENT_ID"
CLIENT_SECRET = "YOUR_AZURE_AD_CLIENT_SECRET"
TENANT_ID = "YOUR_AZURE_AD_TENANT_ID"
AUTHORITY = f"https://login.microsoftonline.com/{TENANT_ID}"
# The default scope for Power BI REST APIs
SCOPE = ["https://analysis.windows.net/powerbi/api/.default"]

def get_aad_token():
    """Fetches an AAD token securely using the MSAL library."""
    app = msal.ConfidentialClientApplication(
        CLIENT_ID, authority=AUTHORITY, client_credential=CLIENT_SECRET
    )
    result = app.acquire_token_for_client(scopes=SCOPE)
    
    if "access_token" in result:
        return result["access_token"]
    else:
        st.error(f"Failed to obtain token: {result.get('error_description')}")
        return None

# --- 2. Streamlit UI ---
st.title("Power BI Quick Create App")

# Collect inputs from the user
workspace_id = st.text_input("Enter Workspace ID:")
dataset_id = st.text_input("Enter Dataset ID:")

if st.button("Generate Quick Create Report"):
    if not workspace_id or not dataset_id:
        st.warning("Please provide both the Workspace ID and Dataset ID.")
    else:
        with st.spinner("Authenticating with Azure AD..."):
            token = get_aad_token()
            
        if token:
            st.success("Authentication successful! Rendering Power BI...")
            
            # --- 3. JavaScript / HTML Payload ---
            # We use the official powerbi-client library via CDN to handle the iframe natively.
            html_code = f"""
            <!DOCTYPE html>
            <html>
            <head>
                <script src="https://cdn.jsdelivr.net/npm/powerbi-client@2.23.1/dist/powerbi.min.js"></script>
                <style>
                    #quickCreateContainer {{
                        height: 600px;
                        width: 100%;
                        border: 1px solid #e0e0e0;
                        border-radius: 8px;
                    }}
                </style>
            </head>
            <body>
                <div id="quickCreateContainer"></div>
                <script>
                    // Access the Power BI models object
                    var models = window['powerbi-client'].models;

                    // Configure the Quick Create payload
                    var config = {{
                        type: 'quickCreate',
                        accessToken: '{token}',
                        tokenType: models.TokenType.Aad,
                        datasetId: '{dataset_id}',
                        embedUrl: 'https://app.powerbi.com/quickcreate',
                    }};

                    // Grab the container and trigger the embed
                    var container = document.getElementById('quickCreateContainer');
                    var quickCreate = powerbi.quickCreate(container, config);

                    // Optional: Listen for events for debugging
                    quickCreate.on("loaded", function() {{
                        console.log("Quick Create loaded successfully.");
                    }});

                    quickCreate.on("error", function(event) {{
                        console.error("Error rendering Power BI:", event.detail);
                    }});
                </script>
            </body>
            </html>
            """
            
            # Render the HTML block natively in Streamlit
            components.html(html_code, height=650)
