// MathML -> spoken text with Speech Rule Engine (the engine MathJax uses).
// Usage: node math_speech.js input.json   where input.json = {"locale":"en","items":["<math>..</math>", ...]}
// Prints a JSON array of speech strings (same order). Needs speech-rule-engine in A11Y_TOOLS/node_modules.
const path = require("path");
const fs = require("fs");
const { createRequire } = require("module");
const os = require("os");

const tools = process.env.A11Y_TOOLS || path.join(os.homedir(), ".openscholar-a11y-tools");
const req = createRequire(path.join(tools, "node_modules", "noop.js"));
const sre = req("speech-rule-engine");

const input = JSON.parse(fs.readFileSync(process.argv[2], "utf8"));
const locale = (input.locale || "en").split("-")[0].toLowerCase();

(async () => {
  let loc = locale;
  try {
    // Log_LnAsNaturalLog: "ln" is spoken "natural log" (ClearSpeak default spells it "l n").
    sre.setupEngine({ domain: "clearspeak", locale: loc, modality: "speech", style: "Log_LnAsNaturalLog" });
    await sre.engineReady();
  } catch (e) {
    loc = "en";
    sre.setupEngine({ domain: "clearspeak", locale: "en", modality: "speech", style: "Log_LnAsNaturalLog" });
    await sre.engineReady();
  }
  const out = input.items.map((m) => {
    try { return sre.toSpeech(m).replace(/\s+/g, " ").trim(); } catch (e) { return null; }
  });
  process.stdout.write(JSON.stringify({ locale: loc, speech: out }));
})();
