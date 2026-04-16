import express from "express";

import {
  PORT,
  MICROSOFT_APP_ID,
  MICROSOFT_APP_SECRET,
  CHATWOOT_BASE_URL,
  CHATWOOT_TEAMS_INBOX_IDENTIFIER,
} from "./config.js";

import {
  verifyBotToken,
  extractTeamsUser,
  createOrGetContact,
  createOrGetConversation,
  postCustomerMessage,
  handleChatwootWebhook,
  handleConversationResolved,
  loadState,
} from "./utils.js";

const app = express();

if (!MICROSOFT_APP_ID || !MICROSOFT_APP_SECRET) {
  console.error("Missing MICROSOFT_APP_ID or MICROSOFT_APP_SECRET");
  process.exit(1);
}

if (!CHATWOOT_BASE_URL || !CHATWOOT_TEAMS_INBOX_IDENTIFIER) {
  console.error("Missing CHATWOOT_BASE_URL or CHATWOOT_TEAMS_INBOX_IDENTIFIER");
  process.exit(1);
}

app.get("/", (_req, res) => {
  res.json({
    service: "teams-chatwoot-bridge",
    version: "1.0",
    status: "running",
  });
});

app.get("/health", (_req, res) => {
  res.json({ status: "ok", time: new Date().toISOString() });
});

app.get("/debug/teams-state", (_req, res) => {
  const state = loadState();
  res.json({
    totalContacts: Object.keys(state.contacts).length,
    totalConversations: Object.keys(state.conversations).length,
    totalReferences: Object.keys(state.references).length,
  });
});

app.post("/api/teams/messages", express.json(), async (req, res) => {
  const activity = req.body;

  const authHeader = req.headers.authorization || "";
  const isValid = await verifyBotToken(authHeader);

  if (!isValid) {
    console.warn("Invalid Bot Framework token — rejected");
    return res.status(401).json({ error: "Unauthorized" });
  }

  if (activity.type !== "message") {
    console.log(`Ignored activity type: ${activity.type}`);
    return res.status(200).json({ ok: true });
  }

  try {
    const userInfo = extractTeamsUser(activity);
    const state = loadState();

    console.log(
      `Teams message from ${userInfo.teamsUserName}: "${userInfo.text}"`,
    );

    const contactIdentifier = await createOrGetContact(userInfo, state);
    const conversationId = await createOrGetConversation(
      contactIdentifier,
      userInfo,
      state,
    );

    await postCustomerMessage(contactIdentifier, conversationId, userInfo.text);

    console.log(
      `Teams → Chatwoot: ${userInfo.teamsUserName} → conversation ${conversationId}`,
    );

    return res.status(200).json({ ok: true });
  } catch (err) {
    console.error(
      "Teams message failed:",
      err?.response?.data || err.message || err,
    );
    return res.status(500).json({ error: "Processing failed" });
  }
});

app.post("/api/chatwoot/webhook", express.json(), async (req, res) => {
  const body = req.body;

  try {
    const state = loadState();

    if (body.event === "message_created") {
      const result = await handleChatwootWebhook(body, state);
      if (result) return res.status(200).json({ sent: true });
    }

    if (body.event === "conversation_status_changed") {
      handleConversationResolved(body, state);
    }

    return res.status(200).json({ ok: true });
  } catch (err) {
    console.error(
      "Chatwoot webhook failed:",
      err?.response?.data || err.message || err,
    );
    return res.status(500).json({ error: "Processing failed" });
  }
});

app.listen(PORT, () => {
  console.log(`teams-chatwoot-bridge v1.0 listening on :${PORT}`);
  console.log(`Bot App ID: ${MICROSOFT_APP_ID}`);
  console.log(`Chatwoot: ${CHATWOOT_BASE_URL}`);
  console.log(`Inbox: ${CHATWOOT_TEAMS_INBOX_IDENTIFIER}`);
});
