import assert from "node:assert/strict";
import { chromium } from "@playwright/test";
import { createServer } from "node:http";
import { readFile, stat } from "node:fs/promises";
import path from "node:path";

if (!process.argv[2]) throw new Error("Usage: node simplification-browser-smoke.mjs <published-wwwroot>");
const root = path.resolve(process.argv[2]);
const fixture = JSON.parse(await readFile(new URL("./simplification-fixture.json", import.meta.url), "utf8"));
const mime = new Map([[".html", "text/html"], [".js", "text/javascript"], [".wasm", "application/wasm"], [".json", "application/json"]]);
const server = createServer(async (request, response) => {
  try {
    const url = new URL(request.url ?? "/", "http://127.0.0.1");
    if (url.pathname === "/simplification-smoke.html") {
      response.setHeader("Content-Type", "text/html");
      response.end("<!doctype html><title>DOCX simplification smoke</title>");
      return;
    }
    const target = path.resolve(root, `.${decodeURIComponent(url.pathname)}`);
    if (!target.startsWith(root + path.sep) || !(await stat(target)).isFile()) throw new Error("Invalid path");
    response.setHeader("Content-Type", mime.get(path.extname(target)) ?? "application/octet-stream");
    response.end(await readFile(target));
  } catch {
    response.statusCode = 404;
    response.end("Not found");
  }
});
await new Promise(resolve => server.listen(0, "127.0.0.1", resolve));
let browser;
try {
  browser = await chromium.launch({ headless: true });
  const page = await browser.newPage();
  await page.goto(`http://127.0.0.1:${server.address().port}/simplification-smoke.html`);
  const result = await page.evaluate(async ({ base64 }) => {
    const { createDocxport } = await import("/index.js");
    const api = await createDocxport({ assetBaseUrl: new URL("/", location.href) });
    const input = Uint8Array.from(atob(base64), c => c.charCodeAt(0));
    const unchanged = await api.simplifyDocx(input.buffer);
    const cleaned = await api.simplifyDocx(input, { removeProofErrors: true });
    const twice = await api.simplifyDocx(cleaned.documentBytes, { removeProofErrors: true });
    const resolved = await api.resolveDocx(input, { fields: { mode: "none" }, simplification: { removeProofErrors: true } });
    const resolvedCheck = await api.simplifyDocx(resolved, { removeProofErrors: true });
    const text = await api.export(cleaned.documentBytes, { format: "text", fields: { mode: "none" } });
    return {
      binary: cleaned.documentBytes instanceof Uint8Array,
      unchanged: input.every((b, i) => unchanged.documentBytes[i] === b) && unchanged.documentBytes.length === input.length,
      idempotent: cleaned.documentBytes.length === twice.documentBytes.length && cleaned.documentBytes.every((b, i) => twice.documentBytes[i] === b),
      report: cleaned.report,
      secondReport: twice.report,
      resolvedReport: resolvedCheck.report,
      text
    };
  }, fixture);
  assert.equal(result.binary, true);
  assert.equal(result.unchanged, true);
  assert.equal(result.idempotent, true);
  assert.equal(result.report.runsMerged, 1);
  assert.equal(result.report.textNodesMerged, 1);
  assert.equal(result.report.proofErrorsRemoved, 2);
  assert.equal(result.secondReport.partsChanged, 0);
  assert.equal(result.resolvedReport.partsChanged, 0);
  assert.match(result.text, /Hello world/);
  console.log("DOCX simplification browser/WASM smoke passed", result.report);
} finally {
  await browser?.close();
  await new Promise(resolve => server.close(resolve));
}
