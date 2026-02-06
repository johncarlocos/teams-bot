import { stripMentionsText, TokenCredentials } from "@microsoft/teams.api";
import { App } from "@microsoft/teams.apps";
import { LocalStorage } from "@microsoft/teams.common";
import config from "./config";
import { ManagedIdentityCredential } from "@azure/identity";
import { askAI } from "./src/openai";

// -----------------------------
// Storage for conversation state
// -----------------------------
const storage = new LocalStorage();

// -----------------------------
// Token factory (for Azure hosting later)
// -----------------------------
const createTokenFactory = () => {
  return async (scope: string | string[], tenantId?: string): Promise<string> => {
    const managedIdentityCredential = new ManagedIdentityCredential({
      clientId: process.env.CLIENT_ID,
    });

    const scopes = Array.isArray(scope) ? scope : [scope];

    const tokenResponse = await managedIdentityCredential.getToken(scopes, {
      tenantId: tenantId,
    });

    return tokenResponse.token;
  };
};

// -----------------------------
// Authentication config
// -----------------------------
const tokenCredentials: TokenCredentials = {
  clientId: process.env.CLIENT_ID || "",
  token: createTokenFactory(),
};

const credentialOptions =
  config.MicrosoftAppType === "UserAssignedMsi"
    ? { ...tokenCredentials }
    : undefined;

// -----------------------------
// Create Teams app
// -----------------------------
const app = new App({
  ...credentialOptions,
  storage,
});

// -----------------------------
// Conversation state interface
// -----------------------------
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
// MAIN MESSAGE HANDLER (AI PROJECT MANAGER RESPONSE)
// ===================================================
app.on("message", async (context) => {
  const activity = context.activity;

  // Remove @bot mention text
  const text: string = stripMentionsText(activity).trim();

  // -----------------------------
  // Commands (optional debug tools)
  // -----------------------------
  if (text === "/reset") {
    storage.delete(activity.conversation.id);
    await context.send("Conversation state reset.");
    return;
  }

  if (text === "/state") {
    const state = getConversationState(activity.conversation.id);
    await context.send(JSON.stringify(state));
    return;
  }

  if (!text) {
    await context.send("Please mention me with a message.");
    return;
  }

  // -----------------------------
  // Update simple counter state
  // -----------------------------
  const state = getConversationState(activity.conversation.id);
  state.count++;

  try {
    // -----------------------------
    // Ask OpenAI
    // -----------------------------
    const aiReply = await askAI({
      userMessage: text,

      // Phase 1 (initial): static placeholders
      projectState: "Project is in initial PoC phase.",
      teamRoles: "User is a team member.",
      rules: "Provide clear, structured updates. Follow project rules.",
      recentMemory: "No recent memory available.",
    });

    // -----------------------------
    // Send response
    // -----------------------------
    await context.send(aiReply);
  } catch (err) {
    console.error("AI ERROR:", err);
    await context.send("⚠️ Error calling AI.");
  }
});

export default app;
