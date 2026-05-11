import { chromium } from "playwright";
import path from "path";

const browser = await chromium.launch();
const page = await browser.newPage();
try {
  await page.goto("http://127.0.0.1:4173", { timeout: 10000 });
  await page.waitForLoadState("networkidle", { timeout: 10000 });
  
  const introPath = path.resolve("Intro.pptx");
  const fileInput = await page.$(".open-file-input");
  await fileInput.setInputFiles(introPath);
  await page.waitForSelector(".slides-content .slide", { timeout: 15000 });
  
  // Check what navigation exists
  const html = await page.evaluate(() => document.body.innerHTML.slice(0, 5000));
  console.log("HTML:", html);
} catch(e) {
  console.error("Error:", e.message);
}
await browser.close();
