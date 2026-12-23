
export interface AiSpellingSuggestion {
  original: string;
  replacement: string;
  explanation: string;
  start: number;
  length: number;
  confidence: number;
}

export interface AiSpellingResult {
  suggestions: AiSpellingSuggestion[];
}

const AI_SERVICE_URL = "http://127.0.0.1:8765";

export async function checkSpellingWithAI(
  text: string
): Promise<AiSpellingResult> {
  const response = await fetch(
    `${AI_SERVICE_URL}/api/spelling/check`,
    {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
      },
      body: JSON.stringify({ text }),
    }
  );

  if (!response.ok) {
    throw new Error(
      `Dịch vụ AI trả về lỗi HTTP ${response.status}`
    );
  }

  return (await response.json()) as AiSpellingResult;
}
