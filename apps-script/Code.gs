/**
 * Macro Log — Google Apps Script Backend
 *
 * Provides two locked endpoints (using ?key=<SYNC_KEY>):
 *   1. GET  -> Returns { ok: true, state } from the MacroLogState tab.
 *   2. POST -> Either:
 *        - { action: "analyze", imageBase64?, mimeType?, note?, refineFrom?, localHour? }
 *          Calls Gemini (default: gemini-4-hydrogen) server-side using GEMINI_API_KEY
 *          from Script Properties and returns structured food macro estimates.
 *        - { state: { ... } } (default sync)
 *          Saves full JSON state (chunked across rows to stay under Sheets' 50k cell cap)
 *          and updates readable Meals and Weights summary tabs.
 *
 * Required Script Properties (Project Settings -> Script Properties):
 *   - SYNC_KEY       : Random secret passphrase (letters/numbers/hyphens, no spaces)
 *   - GEMINI_API_KEY : Your Google AI Studio Gemini API key (for AI photo/text logging)
 * Optional Script Properties:
 *   - GEMINI_MODEL   : Defaults to "gemini-4-hydrogen"
 */

var STATE_TAB = "MacroLogState";
var MEALS_TAB = "Meals";
var WEIGHTS_TAB = "Weights";
var CHUNK_SIZE = 40000;

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getProp_(name) {
  return (PropertiesService.getScriptProperties().getProperty(name) || "").trim();
}

function checkKey_(e) {
  var expected = getProp_("SYNC_KEY");
  if (!expected) {
    return jsonOut_({ ok: false, error: "SYNC_KEY is not set in Apps Script Project Settings -> Script Properties." });
  }
  var supplied = (e && e.parameter && e.parameter.key) ? String(e.parameter.key) : "";
  if (supplied !== expected) {
    return jsonOut_({ ok: false, error: "Unauthorized" });
  }
  return null;
}

function ensureSheet_(ss, name) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  return sheet;
}

function readState_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(STATE_TAB);
  if (!sheet) return null;
  var lastRow = sheet.getLastRow();
  if (lastRow < 1) return null;
  var values = sheet.getRange(1, 1, lastRow, 1).getValues();
  var raw = "";
  for (var i = 0; i < values.length; i++) {
    if (values[i][0]) raw += String(values[i][0]);
  }
  if (!raw) return null;
  return JSON.parse(raw);
}

function writeState_(state) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var stateSheet = ensureSheet_(ss, STATE_TAB);
  var raw = JSON.stringify(state);
  var chunks = [];
  for (var i = 0; i < raw.length; i += CHUNK_SIZE) {
    chunks.push([raw.slice(i, i + CHUNK_SIZE)]);
  }
  stateSheet.clearContents();
  if (chunks.length > 0) {
    stateSheet.getRange(1, 1, chunks.length, 1).setValues(chunks);
  }
  writeMealsTab_(ss, state.meals || []);
  writeWeightsTab_(ss, state.weights || []);
}

function writeMealsTab_(ss, meals) {
  var sheet = ensureSheet_(ss, MEALS_TAB);
  var rows = [[
    "Date", "Time", "Slot", "Meal", "Calories",
    "Protein (g)", "Carbs (g)", "Fat (g)", "Fiber (g)", "Source", "Items"
  ]];
  var sorted = meals.slice().sort(function(a, b) {
    var ka = (a.date || "") + " " + (a.time || "");
    var kb = (b.date || "") + " " + (b.time || "");
    return ka < kb ? 1 : (ka > kb ? -1 : 0);
  });
  for (var i = 0; i < sorted.length; i++) {
    var m = sorted[i];
    var t = sumMeal_(m);
    var itemList = (m.items || []).map(function(it) {
      return it.name + (it.portion ? " (" + it.portion + ")" : "");
    }).join("; ");
    rows.push([
      m.date || "",
      m.time || "",
      m.slot || "",
      m.name || "",
      Math.round(t.cal),
      round1_(t.p),
      round1_(t.c),
      round1_(t.f),
      round1_(t.fib),
      m.source || "manual",
      itemList
    ]);
  }
  sheet.clearContents();
  sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sheet.setFrozenRows(1);
}

function writeWeightsTab_(ss, weights) {
  var sheet = ensureSheet_(ss, WEIGHTS_TAB);
  var rows = [["Date", "Weight (lb)", "Body Fat (%)", "Lean Mass (lb)", "Note"]];
  var sorted = weights.slice().sort(function(a, b) {
    return (a.date || "") < (b.date || "") ? 1 : ((a.date || "") > (b.date || "") ? -1 : 0);
  });
  for (var i = 0; i < sorted.length; i++) {
    var w = sorted[i];
    var lbm = (w.weight && w.bf) ? round1_(w.weight * (1 - w.bf / 100)) : "";
    rows.push([
      w.date || "",
      w.weight != null ? w.weight : "",
      w.bf != null ? w.bf : "",
      lbm,
      w.note || ""
    ]);
  }
  sheet.clearContents();
  sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sheet.setFrozenRows(1);
}

function sumMeal_(m) {
  var mult = Number(m.mult || 1);
  var out = { cal: 0, p: 0, c: 0, f: 0, fib: 0 };
  var items = m.items || [];
  for (var i = 0; i < items.length; i++) {
    var it = items[i];
    out.cal += (Number(it.cal) || 0) * mult;
    out.p += (Number(it.p) || 0) * mult;
    out.c += (Number(it.c) || 0) * mult;
    out.f += (Number(it.f) || 0) * mult;
    out.fib += (Number(it.fib) || 0) * mult;
  }
  return out;
}

function round1_(n) {
  return Math.round((Number(n) || 0) * 10) / 10;
}

function extractInteractionText_(res) {
  if (!res) return "";
  if (typeof res.output_text === "string" && res.output_text) return res.output_text;
  var steps = res.steps || [];
  var texts = [];
  for (var i = steps.length - 1; i >= 0; i--) {
    var st = steps[i];
    if (st && st.type === "model_output" && Array.isArray(st.content)) {
      var chunk = [];
      for (var j = 0; j < st.content.length; j++) {
        if (st.content[j] && st.content[j].type === "text" && st.content[j].text) {
          chunk.push(st.content[j].text);
        }
      }
      if (chunk.length > 0) {
        texts.unshift(chunk.join(""));
        break;
      }
    }
  }
  if (texts.length > 0) return texts.join("\n");
  if (Array.isArray(res.outputs)) {
    for (var k = res.outputs.length - 1; k >= 0; k--) {
      if (res.outputs[k] && res.outputs[k].text) return res.outputs[k].text;
    }
  }
  return "";
}

function analyzeFood_(body) {
  var apiKey = getProp_("GEMINI_API_KEY");
  if (!apiKey) {
    return jsonOut_({
      ok: false,
      error: "GEMINI_API_KEY is not set in Apps Script Project Settings -> Script Properties."
    });
  }
  var model = getProp_("GEMINI_MODEL") || "gemini-4-hydrogen";

  var systemInstruction =
    "You are an expert registered dietitian and sports nutritionist. " +
    "Estimate realistic calories and macronutrients from meal photos, nutrition labels, or meal descriptions. " +
    "Break composite plates into distinct edible items (include cooking oils, butter, sauces, dressings, and cheeses when visible or implied). " +
    "If the image is a nutrition facts label, read the exact numbers per serving and note the serving size. " +
    "Make sure calories are consistent with 4*protein + 4*carbs + 9*fat (within ~10% accounting for fiber/alcohol). " +
    "Return valid JSON only matching the requested schema.";

  var promptLines = [];
  if (body.refineFrom) {
    promptLines.push("Current meal estimate to refine (JSON): " + JSON.stringify(body.refineFrom));
    promptLines.push("User correction / refinement: " + String(body.note || ""));
    promptLines.push("Return the full updated meal breakdown reflecting the user's correction.");
  } else {
    promptLines.push("Analyze this meal and break it into individual food items with realistic portions and macros.");
    if (body.note) {
      promptLines.push("User context / meal description: " + String(body.note));
    }
  }
  if (body.localHour != null) {
    promptLines.push("Local hour of day (0-23): " + String(body.localHour) + ". Pick the best slot from breakfast, lunch, dinner, snack, post_workout.");
  }

  var inputParts = [{ type: "text", text: promptLines.join("\n") }];
  if (body.imageBase64) {
    inputParts.push({
      type: "image",
      data: String(body.imageBase64),
      mime_type: String(body.mimeType || "image/jpeg")
    });
  }

  var schema = {
    type: "object",
    properties: {
      mealName: { type: "string", description: "Short descriptive title for the meal, e.g. 'Grilled Ribeye, Rice & Broccoli'" },
      slot: { type: "string", enum: ["breakfast", "lunch", "dinner", "snack", "post_workout"] },
      confidence: { type: "string", enum: ["high", "medium", "low"] },
      notes: { type: "string", description: "One brief note on portion assumptions or hidden fats/sauces." },
      items: {
        type: "array",
        minItems: 1,
        items: {
          type: "object",
          properties: {
            name: { type: "string" },
            portion: { type: "string", description: "Clear portion estimate, e.g. '6 oz cooked' or '1 cup'" },
            cal: { type: "number" },
            p: { type: "number", description: "Protein in grams" },
            c: { type: "number", description: "Total carbs in grams" },
            f: { type: "number", description: "Fat in grams" },
            fib: { type: "number", description: "Dietary fiber in grams" }
          },
          required: ["name", "portion", "cal", "p", "c", "f", "fib"]
        }
      }
    },
    required: ["mealName", "slot", "confidence", "notes", "items"]
  };

  var payload = {
    model: model,
    store: false,
    system_instruction: systemInstruction,
    input: inputParts,
    response_format: {
      type: "text",
      mime_type: "application/json",
      schema: schema
    }
  };

  var resp = UrlFetchApp.fetch("https://generativelanguage.googleapis.com/v1/interactions", {
    method: "post",
    contentType: "application/json",
    headers: { "x-goog-api-key": apiKey },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  var code = resp.getResponseCode();
  var text = resp.getContentText();
  if (code < 200 || code >= 300) {
    return jsonOut_({ ok: false, error: "Gemini API HTTP " + code + ": " + text.slice(0, 300) });
  }

  var parsed = JSON.parse(text);
  var outText = extractInteractionText_(parsed).trim().replace(/^```(?:json)?|```$/gm, "").trim();
  if (!outText) {
    return jsonOut_({ ok: false, error: "Gemini returned an empty response." });
  }
  var analysis = JSON.parse(outText);
  return jsonOut_({ ok: true, analysis: analysis });
}

function doGet(e) {
  var denied = checkKey_(e);
  if (denied) return denied;
  try {
    var state = readState_();
    return jsonOut_({ ok: true, state: state });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  var denied = checkKey_(e);
  if (denied) return denied;
  try {
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    var body = JSON.parse(raw);
    if (body && body.action === "analyze") {
      return analyzeFood_(body);
    }
    if (!body || !body.state || typeof body.state !== "object") {
      return jsonOut_({ ok: false, error: "Missing state object" });
    }
    writeState_(body.state);
    return jsonOut_({ ok: true });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err) });
  }
}
