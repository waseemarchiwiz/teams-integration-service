import fs from "fs";
import path from "path";
import axios from "axios";
import jwt from "jsonwebtoken";
import jwksClient from "jwks-rsa";

import {
  MICROSOFT_APP_ID,
  MICROSOFT_APP_SECRET,
  MICROSOFT_APP_TENANT_ID,
  CHATWOOT_BASE_URL,
  CHATWOOT_TEAMS_INBOX_IDENTIFIER,
} from "./config.js";

const DATA_DIR = "/home/azureuser/teams-bridge-data";
const STATE_FILE = path.join(DATA_DIR, "state.json");

if (!fs.existsSync(DATA_DIR)) {
  fs.mkdirSync(DATA_DIR, { recursive: true });
}

function emptyState() {
  return { contacts: {}, conversations: {}, references: {} };
}

function normalizeState(state) {
  return {
    contacts: state?.contacts || {},
    conversations: state?.conversations || {},
    references: state?.references || {},
  };
}

export function loadState() {
  try {
    const parsed = JSON.parse(fs.readFileSync(STATE_FILE, "utf8"));
    return normalizeState(parsed);
  } catch {
    return emptyState();
  }
}

export function saveState(state) {
  fs.writeFileSync(
    STATE_FILE,
    JSON.stringify(normalizeState(state), null, 2),
    "utf8",
  );
}

const openIdClient = jwksClient({
  jwksUri: "https://login.botframework.com/v1/.well-known/keys",
  cache: true,
  cacheMaxAge: 86400000,
});

function getSigningKey(header, callback) {
  openIdClient.getSigningKey(header.kid, (err, key) => {
    if (err) return callback(err);
    callback(null, key.getPublicKey());
  });
}

function safeError(err) {
  return {
    status: err?.response?.status,
    data: err?.response?.data,
    message: err?.message,
  };
}

function isNotFound(err) {
  return err?.response?.status === 404;
}

function normalizeText(value) {
  return typeof value === "string" ? value.trim() : "";
}

function buildConversationKey(userInfo) {
  return `${userInfo.teamsUserId}:${userInfo.conversationId || "default"}`;
}

function buildLegacyConversationKey(userInfo) {
  return userInfo.teamsUserId;
}

function buildExternalContactIdentifier(userInfo) {
  return `teams:${userInfo.teamsUserId}`;
}

function updateReference(state, conversationId, userInfo, conversationKey) {
  state.references[String(conversationId)] = {
    teamsUserId: userInfo.teamsUserId,
    teamsConversationId: userInfo.conversationId,
    serviceUrl: userInfo.serviceUrl,
    userName: userInfo.teamsUserName,
    conversationKey,
  };
}

async function chatwootGet(url) {
  return axios.get(url, {
    headers: { "Content-Type": "application/json" },
  });
}

async function chatwootPost(url, payload) {
  return axios.post(url, payload, {
    headers: { "Content-Type": "application/json" },
  });
}

async function contactExists(contactIdentifier) {
  const url = `${CHATWOOT_BASE_URL}/public/api/v1/inboxes/${CHATWOOT_TEAMS_INBOX_IDENTIFIER}/contacts/${contactIdentifier}`;

  try {
    await chatwootGet(url);
    return true;
  } catch (err) {
    if (isNotFound(err)) return false;
    throw err;
  }
}

async function conversationExists(contactIdentifier, conversationId) {
  const url = `${CHATWOOT_BASE_URL}/public/api/v1/inboxes/${CHATWOOT_TEAMS_INBOX_IDENTIFIER}/contacts/${contactIdentifier}/conversations`;

  try {
    const resp = await chatwootGet(url);
    const list = Array.isArray(resp.data) ? resp.data : [];
    return list.some((item) => String(item.id) === String(conversationId));
  } catch (err) {
    if (isNotFound(err)) return false;
    throw err;
  }
}

function clearConversationEntries(
  state,
  userInfo,
  cachedConversationId = null,
) {
  const key = buildConversationKey(userInfo);
  const legacyKey = buildLegacyConversationKey(userInfo);

  delete state.conversations[key];
  delete state.conversations[legacyKey];

  if (cachedConversationId) {
    delete state.references[String(cachedConversationId)];
  }

  saveState(state);
}

export async function verifyBotToken(authHeader) {
  if (!authHeader || !authHeader.startsWith("Bearer ")) return false;
  const token = authHeader.substring(7);

  return new Promise((resolve) => {
    jwt.verify(
      token,
      getSigningKey,
      {
        issuer: [
          "https://api.botframework.com",
          "https://sts.windows.net/d6d49420-f39b-4df7-a1dc-d59a935871db/",
          "https://login.microsoftonline.com/d6d49420-f39b-4df7-a1dc-d59a935871db/v2.0",
        ],
        audience: MICROSOFT_APP_ID,
        algorithms: ["RS256"],
      },
      (err) => {
        if (err) {
          console.warn("Token verification failed:", err.message);
          resolve(false);
        } else {
          resolve(true);
        }
      },
    );
  });
}

let cachedToken = null;
let tokenExpiry = 0;

export async function getBotToken() {
  if (cachedToken && Date.now() < tokenExpiry - 60000) {
    return cachedToken;
  }

  const resp = await axios.post(
    `https://login.microsoftonline.com/${MICROSOFT_APP_TENANT_ID}/oauth2/v2.0/token`,
    new URLSearchParams({
      grant_type: "client_credentials",
      client_id: MICROSOFT_APP_ID,
      client_secret: MICROSOFT_APP_SECRET,
      scope: "https://api.botframework.com/.default",
    }).toString(),
    {
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
    },
  );

  cachedToken = resp.data.access_token;
  tokenExpiry = Date.now() + resp.data.expires_in * 1000;
  return cachedToken;
}

export async function sendToTeams(serviceUrl, conversationId, text) {
  const content = normalizeText(text);
  if (!content) return null;

  if (!serviceUrl || !conversationId) {
    throw new Error("Missing serviceUrl or conversationId for Teams send");
  }

  const token = await getBotToken();
  const url = `${serviceUrl.replace(/\/+$/, "")}/v3/conversations/${conversationId}/activities`;

  try {
    console.log("Sending to Teams", {
      url,
      conversationId,
      serviceUrl,
      text: content,
    });

    const resp = await axios.post(
      url,
      { type: "message", text: content },
      {
        headers: {
          Authorization: `Bearer ${token}`,
          "Content-Type": "application/json",
        },
      },
    );

    return resp.data;
  } catch (err) {
    console.error("sendToTeams failed:", {
      url,
      conversationId,
      serviceUrl,
      ...safeError(err),
    });
    throw err;
  }
}

export function extractTeamsUser(activity) {
  const from = activity.from || {};

  return {
    teamsUserId: from.id || "",
    teamsUserName: from.name || "Teams User",
    teamsAadObjectId: from.aadObjectId || "",
    conversationId: activity.conversation?.id || "",
    serviceUrl: activity.serviceUrl || "",
    text: normalizeText(activity.text || ""),
    timestamp: activity.timestamp || new Date().toISOString(),
  };
}

export async function createOrGetContact(userInfo, state) {
  if (!userInfo.teamsUserId) {
    throw new Error("Missing Teams user id");
  }

  const key = userInfo.teamsUserId;
  const cached = state.contacts[key]?.contactIdentifier;

  if (cached) {
    const exists = await contactExists(cached);
    if (exists) {
      console.log("Using cached Chatwoot contact", {
        teamsUserId: key,
        contactIdentifier: cached,
      });
      return cached;
    }

    console.warn("Cached Chatwoot contact is stale, recreating", {
      teamsUserId: key,
      contactIdentifier: cached,
    });
    delete state.contacts[key];
    saveState(state);
  }

  const url = `${CHATWOOT_BASE_URL}/public/api/v1/inboxes/${CHATWOOT_TEAMS_INBOX_IDENTIFIER}/contacts`;
  const payload = {
    identifier: buildExternalContactIdentifier(userInfo),
    name: userInfo.teamsUserName,
    custom_attributes: {
      source: "microsoft-teams",
      teams_user_id: userInfo.teamsUserId,
      teams_aad_id: userInfo.teamsAadObjectId,
    },
  };

  try {
    console.log("Creating Chatwoot contact", { url, payload });

    const resp = await chatwootPost(url, payload);
    const contactIdentifier = resp.data.source_id;

    state.contacts[key] = {
      contactIdentifier,
      name: userInfo.teamsUserName,
      identifier: payload.identifier,
    };
    saveState(state);

    return contactIdentifier;
  } catch (err) {
    console.error("createOrGetContact failed:", safeError(err));
    throw err;
  }
}

export async function createOrGetConversation(
  contactIdentifier,
  userInfo,
  state,
) {
  if (!contactIdentifier) {
    throw new Error("Missing Chatwoot contactIdentifier");
  }

  const key = buildConversationKey(userInfo);
  const legacyKey = buildLegacyConversationKey(userInfo);
  const cachedEntry =
    state.conversations[key] || state.conversations[legacyKey];

  if (cachedEntry?.conversationId) {
    const exists = await conversationExists(
      contactIdentifier,
      cachedEntry.conversationId,
    );

    if (exists) {
      console.log("Using cached Chatwoot conversation", {
        conversationKey: key,
        conversationId: cachedEntry.conversationId,
        teamsConversationId: userInfo.conversationId,
      });

      state.conversations[key] = {
        ...cachedEntry,
        contactIdentifier,
        teamsConversationId: userInfo.conversationId,
        serviceUrl: userInfo.serviceUrl,
        userName: userInfo.teamsUserName,
        teamsUserId: userInfo.teamsUserId,
      };

      if (legacyKey !== key) {
        delete state.conversations[legacyKey];
      }

      updateReference(state, cachedEntry.conversationId, userInfo, key);
      saveState(state);

      return cachedEntry.conversationId;
    }

    console.warn("Cached Chatwoot conversation is stale, recreating", {
      conversationKey: key,
      cachedConversationId: cachedEntry.conversationId,
      contactIdentifier,
    });

    clearConversationEntries(state, userInfo, cachedEntry.conversationId);
  }

  const url = `${CHATWOOT_BASE_URL}/public/api/v1/inboxes/${CHATWOOT_TEAMS_INBOX_IDENTIFIER}/contacts/${contactIdentifier}/conversations`;
  const payload = {
    custom_attributes: {
      source: "microsoft-teams",
      teams_conversation_id: userInfo.conversationId,
      teams_user_id: userInfo.teamsUserId,
    },
  };

  try {
    console.log("Creating Chatwoot conversation", {
      url,
      payload,
      contactIdentifier,
      teamsConversationId: userInfo.conversationId,
    });

    const resp = await chatwootPost(url, payload);
    const conversationId = resp.data.id;

    state.conversations[key] = {
      conversationId,
      contactIdentifier,
      teamsConversationId: userInfo.conversationId,
      serviceUrl: userInfo.serviceUrl,
      userName: userInfo.teamsUserName,
      teamsUserId: userInfo.teamsUserId,
    };

    if (legacyKey !== key) {
      delete state.conversations[legacyKey];
    }

    updateReference(state, conversationId, userInfo, key);
    saveState(state);

    return conversationId;
  } catch (err) {
    console.error("createOrGetConversation failed:", {
      contactIdentifier,
      teamsConversationId: userInfo.conversationId,
      ...safeError(err),
    });
    throw err;
  }
}

export async function postCustomerMessage(
  contactIdentifier,
  conversationId,
  content,
) {
  const messageContent = normalizeText(content);
  if (!messageContent) return null;

  const url = `${CHATWOOT_BASE_URL}/public/api/v1/inboxes/${CHATWOOT_TEAMS_INBOX_IDENTIFIER}/contacts/${contactIdentifier}/conversations/${conversationId}/messages`;

  try {
    console.log("Posting Chatwoot customer message", {
      url,
      contactIdentifier,
      conversationId,
      content: messageContent,
    });

    const resp = await chatwootPost(url, { content: messageContent });
    return resp.data;
  } catch (err) {
    console.error("postCustomerMessage failed:", {
      contactIdentifier,
      conversationId,
      content: messageContent,
      ...safeError(err),
    });
    throw err;
  }
}

const processedWebhookMessages = new Map();

function buildWebhookDedupKey({
  messageId,
  conversationId,
  normalizedType,
  content,
  createdAt,
}) {
  if (messageId) {
    return `id:${messageId}`;
  }

  return `fallback:${conversationId}:${normalizedType}:${content}:${createdAt || ""}`;
}

function isDuplicateWebhook(dedupKey) {
  if (!dedupKey) return false;

  const now = Date.now();
  const ttlMs = 2 * 60 * 1000;

  for (const [key, ts] of processedWebhookMessages.entries()) {
    if (now - ts > ttlMs) {
      processedWebhookMessages.delete(key);
    }
  }

  if (processedWebhookMessages.has(dedupKey)) {
    return true;
  }

  processedWebhookMessages.set(dedupKey, now);
  return false;
}

export async function handleChatwootWebhook(body, state) {
  if (body.event !== "message_created") return null;

  const message =
    body?.data && Object.keys(body.data).length ? body.data : body;

  const rawType = message.message_type;
  const normalizedType =
    typeof rawType === "string" ? rawType.toLowerCase() : rawType;

  const conversationId = String(
    message.conversation_id ||
      message.conversation?.id ||
      body.conversation?.id ||
      body.id ||
      "",
  );

  const messageId = String(message.id || "");
  const content = normalizeText(message.content || "");
  const createdAt = String(
    message.created_at || body.created_at || message.timestamp || "",
  );
  const dedupKey = buildWebhookDedupKey({
    messageId,
    conversationId,
    normalizedType,
    content,
    createdAt,
  });

  console.log("Chatwoot webhook received", {
    event: body.event,
    conversationId,
    messageId,
    rawMessageType: rawType,
    content,
    dedupKey,
  });

  const isOutgoing =
    normalizedType === "outgoing" ||
    normalizedType === 1 ||
    normalizedType === "1";

  if (!isOutgoing) {
    return null;
  }

  if (!conversationId) {
    console.log("Chatwoot webhook missing conversation id");
    return null;
  }

  if (!content) {
    console.log(`Empty Chatwoot content for conversation ${conversationId}`);
    return null;
  }

  if (isDuplicateWebhook(dedupKey)) {
    console.log(`Duplicate webhook ignored: ${dedupKey}`);
    return { ignored: true, duplicate: true, conversationId };
  }

  const ref = state.references[conversationId];
  if (!ref) {
    console.log(`No Teams reference for conversation ${conversationId}`);
    return null;
  }

  await sendToTeams(ref.serviceUrl, ref.teamsConversationId, content);
  console.log(`Agent reply sent to Teams: conversation ${conversationId}`);
  return { sent: true, conversationId };
}

export function handleConversationResolved(body, state) {
  if (body.event !== "conversation_status_changed") return;

  const status = body.data?.status || body.data?.current_status;
  if (status !== "resolved") return;

  const conversationId = String(body.data?.id || "");
  const ref = state.references[conversationId];
  if (!ref) return;

  if (ref.conversationKey && state.conversations[ref.conversationKey]) {
    delete state.conversations[ref.conversationKey];
  }

  if (ref.teamsUserId && state.conversations[ref.teamsUserId]) {
    delete state.conversations[ref.teamsUserId];
  }

  delete state.references[conversationId];
  saveState(state);

  console.log(
    `Conversation ${conversationId} resolved — cleared Teams mapping`,
  );
}
