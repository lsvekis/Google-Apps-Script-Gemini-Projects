function reviewCode(code) {
  if (!code || !code.trim()) return "Paste some Apps Script code first.";

  const prompt = [
    "You are a senior Google Apps Script reviewer.",
    "Review this Apps Script code for bugs, performance, security, and best practices.",
    "Return JSON ONLY with this structure:",
    "{",
    "\"summary\": \"overall summary\",",
    "\"strengths\": [\"strength\"],",
    "\"bugs\": [\"bug or risk\"],",
    "\"performance\": [\"performance suggestion\"],",
    "\"security\": [\"security suggestion\"],",
    "\"bestPractices\": [\"best practice\"],",
    "\"refactoredCode\": \"improved Apps Script code\"",
    "}",
    "Code:",
    code
  ].join("\n");

  let result;
  try {
    result = callGemini(prompt, "");
  } catch (e) {
    return "Gemini error: " + e;
  }

  result = String(result || "").trim().replace(/```json/i, "").replace(/```/g, "").trim();

  let review;
  try {
    review = JSON.parse(result);
  } catch (e) {
    Logger.log(result);
    return "Could not parse Gemini output. Check logs.";
  }

  return createReviewDoc_(review);
}