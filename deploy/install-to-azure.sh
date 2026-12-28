#!/usr/bin/env bash
set -euo pipefail

echo ""
echo "=============================================================="
echo "  Webtual Meeting Assistant — 1-Click Customer Azure Installer"
echo "=============================================================="
echo ""

# Check Azure CLI login
if ! az account show >/dev/null 2>&1; then
  echo "❌ Not logged into Azure CLI. Please run 'az login' or use Azure Cloud Shell."
  exit 1
fi

TENANT_ID=$(az account show --query tenantId -o tsv)
SUB_NAME=$(az account show --query name -o tsv)
SIGNED_IN_UPN=$(az ad signed-in-user show --query userPrincipalName -o tsv 2>/dev/null || echo "")

RAND_SUFFIX=$((1000 + RANDOM % 9000))
DEFAULT_RG="rg-meeting-assistant"
DEFAULT_LOC="eastus"
DEFAULT_APP="meeting-assistant-${RAND_SUFFIX}"

echo "📌 Active Subscription : ${SUB_NAME}"
echo "📌 Tenant ID           : ${TENANT_ID}"
echo ""

read -r -p "Resource Group name [${DEFAULT_RG}]: " RG_NAME < /dev/tty || true
RG_NAME="${RG_NAME:-$DEFAULT_RG}"

read -r -p "Azure Region [${DEFAULT_LOC}]: " LOCATION < /dev/tty || true
LOCATION="${LOCATION:-$DEFAULT_LOC}"

read -r -p "Unique Web App name [${DEFAULT_APP}]: " APP_NAME < /dev/tty || true
APP_NAME="${APP_NAME:-$DEFAULT_APP}"

if [ -n "${SIGNED_IN_UPN}" ]; then
  read -r -p "Default Organizer Email [${SIGNED_IN_UPN}]: " ORG_EMAIL < /dev/tty || true
  ORG_EMAIL="${ORG_EMAIL:-$SIGNED_IN_UPN}"
else
  read -r -p "Default Organizer Email (e.g. admin@yourcompany.com): " ORG_EMAIL < /dev/tty || true
fi

if [ -z "${ORG_EMAIL}" ]; then
  echo "❌ Default Organizer Email is required."
  exit 1
fi

APP_URL="https://${APP_NAME}.azurewebsites.net"
PLAN_NAME="asp-${APP_NAME}"
OPENAI_NAME="oai-${APP_NAME}"
DEPLOYMENT_NAME="gpt-4.1-mini"
REPO_URL="https://github.com/RinaDaslaniya154/Webtual-Meeting-Assistant.git"

echo ""
echo "⏳ 1/6 Creating Resource Group (${RG_NAME} in ${LOCATION})..."
az group create --name "${RG_NAME}" --location "${LOCATION}" --output none

echo "⏳ 2/6 Creating Entra ID App Registration & Microsoft Graph Permissions..."
GRAPH_API_ID="00000003-0000-0000-c000-000000000000"
# Application roles: Calendars.ReadWrite, Mail.Read, User.Read.All, OnlineMeetings.ReadWrite.All, OnlineMeetingTranscript.Read.All
# Delegated scope: User.Read
REQ_ACCESS=$(cat <<JSON
[{
  "resourceAppId": "${GRAPH_API_ID}",
  "resourceAccess": [
    {"id": "ef54d2bf-783f-4e0f-bca1-3210c0444d99", "type": "Role"},
    {"id": "810c84a8-4a9e-49e6-bf7d-12d183f40d01", "type": "Role"},
    {"id": "df021288-bdef-4463-88db-98f22de89214", "type": "Role"},
    {"id": "c1684f21-1984-47fa-9d61-2dc8c296bb70", "type": "Role"},
    {"id": "a4a80d8d-2583-427f-879e-1f6127c72245", "type": "Role"},
    {"id": "e1fe6dd8-ba31-4d61-89e7-88639da4683d", "type": "Scope"}
  ]
}]
JSON
)

CLIENT_ID=$(az ad app create \
  --display-name "Meeting Assistant (${APP_NAME})" \
  --sign-in-audience "AzureADMyOrg" \
  --web-redirect-uris "${APP_URL}/auth/callback" \
  --required-resource-accesses "${REQ_ACCESS}" \
  --query appId -o tsv)

CLIENT_SECRET=$(az ad app credential reset \
  --id "${CLIENT_ID}" \
  --display-name "meeting-assistant-secret" \
  --years 2 \
  --query password -o tsv)

az ad sp create --id "${CLIENT_ID}" --output none >/dev/null 2>&1 || true

echo "   🔐 Granting Admin Consent for Microsoft Graph permissions..."
if ! az ad app permission admin-consent --id "${CLIENT_ID}" >/dev/null 2>&1; then
  echo "   ⚠️  Auto admin-consent skipped (requires Global Admin). Ask your Global Admin to click 'Grant admin consent' in Azure Portal for App ID: ${CLIENT_ID}"
fi

echo "⏳ 3/6 Creating Azure OpenAI (${OPENAI_NAME}) & deploying ${DEPLOYMENT_NAME}..."
az cognitiveservices account create \
  --name "${OPENAI_NAME}" \
  --resource-group "${RG_NAME}" \
  --location "${LOCATION}" \
  --kind OpenAI \
  --sku S0 \
  --custom-domain "${OPENAI_NAME}" \
  --output none

az cognitiveservices account deployment create \
  --name "${OPENAI_NAME}" \
  --resource-group "${RG_NAME}" \
  --deployment-name "${DEPLOYMENT_NAME}" \
  --model-name "gpt-4.1-mini" \
  --model-version "2025-04-14" \
  --model-format OpenAI \
  --sku-capacity 10 \
  --sku-name "Standard" \
  --output none || echo "   ⚠️  Model deployment skipped or quota limited — you can deploy gpt-4.1-mini / gpt-4o in Azure AI Foundry."

AZURE_OPENAI_ENDPOINT=$(az cognitiveservices account show --name "${OPENAI_NAME}" --resource-group "${RG_NAME}" --query properties.endpoint -o tsv)
AZURE_OPENAI_KEY=$(az cognitiveservices account keys list --name "${OPENAI_NAME}" --resource-group "${RG_NAME}" --query key1 -o tsv)

echo "⏳ 4/6 Creating Azure App Service Plan & Web App (${APP_NAME})..."
az appservice plan create \
  --name "${PLAN_NAME}" \
  --resource-group "${RG_NAME}" \
  --location "${LOCATION}" \
  --is-linux \
  --sku B1 \
  --output none

az webapp create \
  --name "${APP_NAME}" \
  --resource-group "${RG_NAME}" \
  --plan "${PLAN_NAME}" \
  --runtime "NODE:22-lts" \
  --output none

echo "⏳ 5/6 Setting Environment Variables & Deploying Code..."
az webapp config appsettings set \
  --name "${APP_NAME}" \
  --resource-group "${RG_NAME}" \
  --settings \
    APP_BASE_URL="${APP_URL}" \
    TENANT_ID="${TENANT_ID}" \
    CLIENT_ID="${CLIENT_ID}" \
    CLIENT_SECRET="${CLIENT_SECRET}" \
    DEFAULT_ORGANIZER_EMAIL="${ORG_EMAIL}" \
    AZURE_OPENAI_ENDPOINT="${AZURE_OPENAI_ENDPOINT}" \
    AZURE_OPENAI_KEY="${AZURE_OPENAI_KEY}" \
    AZURE_OPENAI_DEPLOYMENT="${DEPLOYMENT_NAME}" \
  --output none

az webapp deployment source config \
  --name "${APP_NAME}" \
  --resource-group "${RG_NAME}" \
  --repo-url "${REPO_URL}" \
  --branch main \
  --manual-integration \
  --output none

echo "⏳ 6/6 Building Teams App Package (teams-app-${APP_NAME}.zip)..."
TMP_DIR=$(mktemp -d)
curl -sL "https://raw.githubusercontent.com/RinaDaslaniya154/Webtual-Meeting-Assistant/main/teams-app/manifest.json" -o "${TMP_DIR}/manifest.json"
curl -sL "https://raw.githubusercontent.com/RinaDaslaniya154/Webtual-Meeting-Assistant/main/teams-app/color.png" -o "${TMP_DIR}/color.png"
curl -sL "https://raw.githubusercontent.com/RinaDaslaniya154/Webtual-Meeting-Assistant/main/teams-app/outline.png" -o "${TMP_DIR}/outline.png"

sed -i "s|https://webtual-meeting-assistant-bjgagmhbcwdbhkhj.centralindia-01.azurewebsites.net/|${APP_URL}/|g" "${TMP_DIR}/manifest.json"
sed -i "s|webtual-meeting-assistant-bjgagmhbcwdbhkhj.centralindia-01.azurewebsites.net|${APP_NAME}.azurewebsites.net|g" "${TMP_DIR}/manifest.json"

ZIP_OUT="${HOME}/teams-app-${APP_NAME}.zip"
(cd "${TMP_DIR}" && zip -q "${ZIP_OUT}" manifest.json color.png outline.png)
rm -rf "${TMP_DIR}"

echo ""
echo "=============================================================="
echo "  ✅ Deployment Complete in Your Azure Subscription!"
echo "=============================================================="
echo "🌐 Web App URL   : ${APP_URL}"
echo "🆔 Client ID     : ${CLIENT_ID}"
echo "📦 Teams Package : ${ZIP_OUT}"
echo ""
echo "👉 Next Steps:"
echo "1. Download '${ZIP_OUT}' (in Cloud Shell click Upload/Download -> Download -> ${ZIP_OUT})"
echo "2. Upload it in Microsoft Teams -> Apps -> Manage your apps -> Upload an app"
echo "3. (Optional for Call Transcript Summary) Run in Teams Admin PowerShell:"
echo "   Connect-MicrosoftTeams"
echo "   New-CsApplicationAccessPolicy -Identity \"MeetingAssistant-Transcript-Policy\" -AppIds \"${CLIENT_ID}\" -Description \"Allow Meeting Assistant to read meeting transcripts\""
echo "   Grant-CsApplicationAccessPolicy -PolicyName \"MeetingAssistant-Transcript-Policy\" -Global"
echo "=============================================================="
