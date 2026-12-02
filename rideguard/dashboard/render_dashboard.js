// Render the mock fleet dashboard to a crisp PNG for the deck.
//   node dashboard/render_dashboard.js  ->  assets/photos/dashboard_screen.png (3200x2000)
const path = require("path");
const { chromium } = require("playwright");

(async () => {
  const browser = await chromium.launch();
  const page = await browser.newPage({ viewport: { width: 1600, height: 1000 }, deviceScaleFactor: 2 });
  await page.goto("file://" + path.join(__dirname, "fleet_dashboard.html"));
  await page.evaluate(() => document.fonts.ready);
  const out = path.join(__dirname, "..", "assets", "photos", "dashboard_screen.png");
  await page.screenshot({ path: out });
  await browser.close();
  console.log("wrote", out);
})();
