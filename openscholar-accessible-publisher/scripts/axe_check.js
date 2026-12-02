// Run axe-core (WCAG 2.0/2.1 A and AA rules) on a local HTML file in headless Chrome/Edge.
//   node axe_check.js <file.html> <axe.min.js>
// Run with cwd = the tools folder (puppeteer-core is resolved from there) and
// PUPPETEER_EXECUTABLE_PATH set (see _common.node_env). Prints JSON on stdout.
const path = require("path");
const fs = require("fs");
const { createRequire } = require("module");
const req = createRequire(path.join(process.cwd(), "node_modules", "_"));
let puppeteer;
try { puppeteer = req("puppeteer-core"); } catch { puppeteer = req("puppeteer"); }

(async () => {
  const [file, axePath] = process.argv.slice(2);
  const browser = await puppeteer.launch({ headless: true, executablePath: process.env.PUPPETEER_EXECUTABLE_PATH,
    args: ["--allow-file-access-from-files"] });
  try {
    const page = await browser.newPage();
    await page.goto("file:///" + file.replace(/\\/g, "/"), { waitUntil: "load" });
    await page.addScriptTag({ content: fs.readFileSync(axePath, "utf8") });
    const r = await page.evaluate(async () => {
      const out = await window.axe.run(document, { runOnly: { type: "tag", values: ["wcag2a", "wcag2aa", "wcag21a", "wcag21aa", "best-practice"] } });
      return {
        violations: out.violations.map(v => ({ id: v.id, impact: v.impact, help: v.help,
          nodes: v.nodes.map(n => ({ target: n.target.map(String), html: n.html.slice(0, 200) })) })),
        passes: out.passes.length,
      };
    });
    process.stdout.write(JSON.stringify(r));
  } finally {
    await browser.close();
  }
})().catch(e => { process.stderr.write(String(e && e.stack || e)); process.exit(1); });
