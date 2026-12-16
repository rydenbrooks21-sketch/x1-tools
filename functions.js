/* global CustomFunctions, OfficeRuntime */

var DEFAULT_MODEL = "claude-haiku-5-5";
var SYSTEM =
  "You answer questions that were typed into a spreadsheet cell. " +
  "Reply in plain text only, with no markdown, headings or bullet symbols. " +
  "Be accurate and brief: one to four sentences unless the question clearly needs more.";

// Small string hash, used to key saved answers.
function hash(s) {
  var h1 = 0xdeadbeef, h2 = 0x41c6ce57, ch;
  for (var i = 0; i < s.length; i++) {
    ch = s.charCodeAt(i);
    h1 = Math.imul(h1 ^ ch, 2654435761);
    h2 = Math.imul(h2 ^ ch, 1597334677);
  }
  h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507) ^ Math.imul(h2 ^ (h2 >>> 13), 3266489909);
  h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507) ^ Math.imul(h1 ^ (h1 >>> 13), 3266489909);
  return (4294967296 * (2097151 & h2) + (h1 >>> 0)).toString(36);
}

function valueError(message) {
  return new CustomFunctions.Error(CustomFunctions.ErrorCode.invalidValue, message);
}
function unavailable(message) {
  return new CustomFunctions.Error(CustomFunctions.ErrorCode.notAvailable, message);
}

async function store(op, a, b) {
  try {
    return await OfficeRuntime.storage[op](a, b);
  } catch (e) {
    return null;
  }
}

/**
 * =QA.ASK(A1) sends the text in A1 to Claude and returns the reply.
 * Saved answers are reused, so recalculating the sheet does not ask again.
 */
async function ask(question, model, invocation) {
  var q = question === null || question === undefined ? "" : String(question).trim();
  if (!q) return "";

  var key = await store("getItem", "apiKey");
  if (!key) throw valueError("No API key saved. Open the add-in settings pane and add one.");

  var chosen = (model && String(model).trim()) || (await store("getItem", "model")) || DEFAULT_MODEL;
  var cacheKey = "a:" + hash(chosen + "\n" + q);
  var saved = await store("getItem", cacheKey);
  if (saved !== null && saved !== undefined) return saved;

  var controller = new AbortController();
  if (invocation) invocation.onCanceled = function () { controller.abort(); };

  var res;
  try {
    res = await fetch("https://api.anthropic.com/v1/messages", {
      method: "POST",
      signal: controller.signal,
      headers: {
        "content-type": "application/json",
        "x-api-key": key,
        "anthropic-version": "2023-06-01",
        "anthropic-dangerous-direct-browser-access": "true"
      },
      body: JSON.stringify({
        model: chosen,
        max_tokens: 1024,
        system: SYSTEM,
        messages: [{ role: "user", content: q }]
      })
    });
  } catch (e) {
    if (controller.signal.aborted) throw unavailable("Cancelled");
    throw unavailable("Could not reach the service. Check your connection.");
  }

  var data = null;
  try { data = await res.json(); } catch (e) { /* leave null */ }

  if (!res.ok) {
    var detail = (data && data.error && data.error.message) || "Request failed (" + res.status + ")";
    if (res.status === 401) throw valueError("The API key was rejected. Check it in the settings pane.");
    if (res.status === 429 || res.status >= 500) throw unavailable(detail);
    throw valueError(detail);
  }

  var text = ((data && data.content) || [])
    .filter(function (b) { return b.type === "text"; })
    .map(function (b) { return b.text; })
    .join("")
    .trim();
  if (!text) throw unavailable("Empty reply");
  if (text.length > 32000) text = text.slice(0, 32000);

  await store("setItem", cacheKey, text);
  return text;
}

CustomFunctions.associate("ASK", ask);
