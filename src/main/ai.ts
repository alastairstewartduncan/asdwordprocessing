// AI text generation. Runs in the main process so the API key stays out of the page.
import Anthropic from "@anthropic-ai/sdk";
import type { AiRequest } from "../shared/types";
import { getApiKey, getSettings } from "./settings";

// Models that accept server-side refusal fallbacks.
const FALLBACK_MODELS = new Set(["claude-opus-5-5", "claude-sonnet-5-5"]);

export async function streamAi(
  req: AiRequest,
  signal: AbortSignal,
  onText: (text: string) => void,
): Promise<void> {
  const settings = await getSettings();
  if (settings.ai.provider === "ollama") {
    return streamOllama(req, settings.ai.ollamaUrl, settings.ai.ollamaModel, signal, onText);
  }
  const apiKey = await getApiKey();
  if (!apiKey) {
    throw new Error("No Anthropic API key is set. Open AI ▸ AI Settings to add one, or switch to a local Ollama model.");
  }
  return streamClaude(req, apiKey, settings.ai.anthropicModel, signal, onText);
}

async function streamClaude(
  req: AiRequest,
  apiKey: string,
  model: string,
  signal: AbortSignal,
  onText: (text: string) => void,
): Promise<void> {
  const client = new Anthropic({ apiKey });
  const useFallback = FALLBACK_MODELS.has(model);
  const stream = client.beta.messages.stream(
    {
      model,
      max_tokens: 32000,
      // Writing help should feel quick; low effort keeps latency down.
      output_config: { effort: "low" },
      system: req.system,
      messages: [{ role: "user", content: req.prompt }],
      ...(useFallback
        ? { betas: ["server-side-fallback-2026-07-01"], fallbacks: "default" as const }
        : {}),
    },
    { signal },
  );

  for await (const event of stream) {
    if (event.type === "content_block_delta" && event.delta.type === "text_delta") {
      onText(event.delta.text);
    }
  }
  const final = await stream.finalMessage();
  if (final.stop_reason === "refusal") {
    throw new Error("The AI declined this request. Try rewording it.");
  }
}

async function streamOllama(
  req: AiRequest,
  baseUrl: string,
  model: string,
  signal: AbortSignal,
  onText: (text: string) => void,
): Promise<void> {
  if (!model) throw new Error("Choose an Ollama model in AI ▸ AI Settings first.");
  const res = await fetch(new URL("/api/chat", baseUrl), {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      model,
      stream: true,
      messages: [
        { role: "system", content: req.system },
        { role: "user", content: req.prompt },
      ],
    }),
    signal,
  });
  if (!res.ok || !res.body) {
    throw new Error(`Ollama returned ${res.status}. Is Ollama running at ${baseUrl}?`);
  }
  const reader = res.body.getReader();
  const decoder = new TextDecoder();
  let buffer = "";
  for (;;) {
    const { value, done } = await reader.read();
    if (done) break;
    buffer += decoder.decode(value, { stream: true });
    let nl: number;
    while ((nl = buffer.indexOf("\n")) >= 0) {
      const line = buffer.slice(0, nl).trim();
      buffer = buffer.slice(nl + 1);
      if (!line) continue;
      const msg = JSON.parse(line);
      if (msg.error) throw new Error(msg.error);
      if (msg.message?.content) onText(msg.message.content);
    }
  }
}

export async function listOllamaModels(url: string): Promise<string[]> {
  const res = await fetch(new URL("/api/tags", url), { signal: AbortSignal.timeout(4000) });
  if (!res.ok) throw new Error(`Ollama returned ${res.status}`);
  const body = (await res.json()) as { models?: { name: string }[] };
  return (body.models ?? []).map((m) => m.name);
}
