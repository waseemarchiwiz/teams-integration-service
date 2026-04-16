import dotenv from "dotenv";
dotenv.config();

export const PORT = process.env.TEAMS_BRIDGE_PORT || 3002;
// Microsoft app configuration
export const MICROSOFT_APP_TYPE =
  process.env.MICROSOFT_APP_TYPE || "SingleTenant";

export const MICROSOFT_APP_ID = process.env.MICROSOFT_APP_ID || "";
export const MICROSOFT_APP_SECRET = process.env.MICROSOFT_APP_SECRET || "";
export const MICROSOFT_APP_TENANT_ID =
  process.env.MICROSOFT_APP_TENANT_ID || "";

// Chat woot configuration
export const CHATWOOT_BASE_URL = (process.env.CHATWOOT_BASE_URL || "").replace(
  /\/+$/,
  "",
);
export const CHATWOOT_API_TOKEN = process.env.CHATWOOT_API_TOKEN || "";
export const CHATWOOT_ACCOUNT_ID = process.env.CHATWOOT_ACCOUNT_ID || "1";
export const CHATWOOT_TEAMS_INBOX_IDENTIFIER =
  process.env.CHATWOOT_TEAMS_INBOX_IDENTIFIER || "";
