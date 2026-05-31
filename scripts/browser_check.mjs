import fs from "node:fs";
import path from "node:path";
import { chromium } from "/Users/raihancarjasti/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/.pnpm/playwright@1.60.0/node_modules/playwright/index.mjs";

const root = "/Users/raihancarjasti/Documents/payroll-laundry";
const outDir = path.join(root, "render", "web_app_check");
fs.mkdirSync(outDir, { recursive: true });

const chromePath = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome";
const launchOptions = fs.existsSync(chromePath)
  ? { headless: true, executablePath: chromePath }
  : { headless: true };

const browser = await chromium.launch(launchOptions);
const page = await browser.newPage({ viewport: { width: 1440, height: 1000 }, acceptDownloads: true });

const messages = [];
page.on("console", (msg) => {
  if (msg.type() === "error") messages.push(msg.text());
});
page.on("pageerror", (error) => messages.push(error.message));

await page.goto("http://127.0.0.1:8766", { waitUntil: "networkidle" });
await page.setInputFiles("#reportFile", "/Users/raihancarjasti/Downloads/OrderReport_from_2026-05-01 (1).pdf");
await page.waitForSelector("text=PDF kebaca", { timeout: 10000 });
await page.waitForTimeout(1000);
await page.fill("#absentDate", "2026-05-27");
await page.click("#addAbsent");
await page.waitForTimeout(1000);
const totalText = await page.locator("#totalPay").innerText();
if (!totalText.includes("1.163.000")) {
  throw new Error(`Unexpected total after absence: ${totalText}`);
}

await page.click("#generateBtn");
await page.waitForSelector("text=DOCX siap", { timeout: 15000 });
const docxDownload = page.waitForEvent("download");
await page.click("#downloadLink");
const docx = await docxDownload;
const docxPath = path.join(outDir, await docx.suggestedFilename());
await docx.saveAs(docxPath);

await page.screenshot({ path: path.join(outDir, "desktop-filled.png"), fullPage: true });

await page.click('[data-format="pdf"]');
await page.click("#generateBtn");
await page.waitForSelector("text=PDF siap", { timeout: 20000 });
const pdfDownload = page.waitForEvent("download");
await page.click("#downloadLink");
const pdf = await pdfDownload;
const pdfPath = path.join(outDir, await pdf.suggestedFilename());
await pdf.saveAs(pdfPath);

const mobile = await browser.newPage({ viewport: { width: 390, height: 900 } });
await mobile.goto("http://127.0.0.1:8766", { waitUntil: "networkidle" });
await mobile.screenshot({ path: path.join(outDir, "mobile-empty.png"), fullPage: true });

await browser.close();

console.log(
  JSON.stringify(
    {
      ok: true,
      docxPath,
      pdfPath,
      screenshots: {
        desktop: path.join(outDir, "desktop-filled.png"),
        mobile: path.join(outDir, "mobile-empty.png"),
      },
      consoleErrors: messages,
    },
    null,
    2,
  ),
);
