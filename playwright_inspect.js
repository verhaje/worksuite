const { chromium } = require("playwright");
(async () => {
  const browser = await chromium.launch();
  const page = await browser.newPage();
  try {
    await page.goto("http://127.0.0.1:4173", { timeout: 10000 });
    const title = await page.title();
    console.log("title:", title);
    await page.waitForSelector(".slides-content .slide", { timeout: 10000 });
    const slides = await page.$$(".slides-content .slide");
    console.log("Total slides:", slides.length);
    const url = page.url();
    console.log("URL:", url);
  } catch(e) {
    console.error("Error:", e.message);
  }
  await browser.close();
})();
