import OpenAI from "openai";
import "dotenv/config";

const client = new OpenAI({
  apiKey: process.env.OPENAI_API_KEY!,
});

export async function askAI(userMessage: string): Promise<string> {
  const response = await client.responses.create({
    model: process.env.AI_MODEL || "gpt-5.2",
    input: [
      {
        role: "system",
        content: "You are a disciplined AI project manager. Be calm, firm, and structured."
      },
      {
        role: "user",
        content: userMessage
      }
    ],
  });

  // Extract text safely
  const output = response.output_text;

  if (!output) {
    return "⚠️ No response generated.";
  }

  return output;
}
