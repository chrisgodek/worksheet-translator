// Thin client for the Google Cloud Translation API (v2, simple API-key auth).
window.App = window.App || {};

(function () {
  const ENDPOINT = "https://translation.googleapis.com/language/translate/v2";
  const MAX_STRINGS_PER_REQUEST = 100;
  const MAX_CHARS_PER_REQUEST = 15000;
  const MAX_RETRIES = 3;

  function chunk(texts) {
    const chunks = [];
    let current = [];
    let currentChars = 0;

    for (const text of texts) {
      const wouldOverflow =
        current.length >= MAX_STRINGS_PER_REQUEST ||
        (current.length > 0 && currentChars + text.length > MAX_CHARS_PER_REQUEST);

      if (wouldOverflow) {
        chunks.push(current);
        current = [];
        currentChars = 0;
      }
      current.push(text);
      currentChars += text.length;
    }
    if (current.length) chunks.push(current);
    return chunks;
  }

  async function translateChunk(texts, target, apiKey, attempt = 1) {
    const res = await fetch(ENDPOINT + "?key=" + encodeURIComponent(apiKey), {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ q: texts, target, format: "text" }),
    });

    if (!res.ok) {
      const body = await res.text().catch(() => "");
      const retriable = res.status === 429 || res.status >= 500;
      if (retriable && attempt < MAX_RETRIES) {
        await new Promise((r) => setTimeout(r, 500 * attempt));
        return translateChunk(texts, target, apiKey, attempt + 1);
      }
      throw new Error("Google Translate API error (" + res.status + "): " + body.slice(0, 300));
    }

    const json = await res.json();
    return json.data.translations.map((t) => t.translatedText);
  }

  // texts: string[] -> Promise<string[]> (translated, same order/length)
  async function translateBatch(texts, target, apiKey, onProgress) {
    if (!apiKey) throw new Error("Missing Google Translate API key.");
    if (texts.length === 0) return [];

    const chunks = chunk(texts);
    const results = [];
    for (let i = 0; i < chunks.length; i++) {
      const translated = await translateChunk(chunks[i], target, apiKey);
      results.push(...translated);
      if (onProgress) onProgress(results.length, texts.length);
    }
    return results;
  }

  App.translate = { translateBatch };
})();
