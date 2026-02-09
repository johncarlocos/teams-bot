import { stripMentionsText, TokenCredentials } from "@microsoft/teams.api";
import { App } from "@microsoft/teams.apps";
import { LocalStorage } from "@microsoft/teams.common";
import config from "./config";
import { ManagedIdentityCredential } from "@azure/identity";
import { askAI } from "./src/openai";
import { appendL0Event } from "./src/memory";

// -----------------------------
// Storage for conversation state
// -----------------------------
const storage = new LocalStorage();

const createTokenFactory = () => {
  return async (scope: string | string[], tenantId?: string): Promise<string> => {
    const managedIdentityCredential = new ManagedIdentityCredential({
      clientId: process.env.CLIENT_ID,
    });
    const scopes = Array.isArray(scope) ? scope : [scope];
    const tokenResponse = await managedIdentityCredential.getToken(scopes, { tenantId });
    return tokenResponse.token;
  };
};

const tokenCredentials: TokenCredentials = {
  clientId: process.env.CLIENT_ID || "",
  token: createTokenFactory(),
};

const credentialOptions =
  config.MicrosoftAppType === "UserAssignedMsi"
    ? { ...tokenCredentials }
    : undefined;

const app = new App({
  ...credentialOptions,
  storage,
});

interface ConversationState {
  count: number;
}

const getConversationState = (conversationId: string): ConversationState => {
  let state = storage.get(conversationId);
  if (!state) {
    state = { count: 0 };
    storage.set(conversationId, state);
  }
  return state;
};

// ===================================================
// MAIN MESSAGE HANDLER
// ===================================================
app.on("message", async (context) => {
  const activity = context.activity;
  const text: string = stripMentionsText(activity).trim();
  const conversationId = activity.conversation.id;

  if (!text) {
    await context.send("Please mention me with a message.");
    return;
  }

  const state = getConversationState(conversationId);
  state.count++;

  let aiReply = "";

  try {
    // --- AI FIRST (critical) ---
    aiReply = await askAI({
      userMessage: text,
      projectState: "Project is in initial PoC phase.",
      teamRoles: "User is a team member.",
      rules: "Provide clear, structured updates. Follow project rules.",
      recentMemory: "No recent memory available.",
    });

    await context.send(aiReply);

  } catch (err) {
    console.error("AI ERROR:", err);
    await context.send("⚠️ Error calling AI.");
    return;
  }

  // --- L0 LOGGING AFTER RESPONSE (fire-and-forget) ---
  try {
    await appendL0Event({
      type: "user_message",
      conversationId,
      from: { name: activity.from?.name },
      text,
    });

    await appendL0Event({
      type: "bot_reply",
      conversationId,
      from: { name: "Bot" },
      text: aiReply,
      model: process.env.AI_MODEL,
    });
  } catch (logErr) {
    console.error("L0 LOGGING ERROR:", logErr);
    // Do NOT block the bot response
  }
});

export default app;
