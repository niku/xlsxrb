import { chromium } from "playwright";

const baseUrl = (process.env.PLAYGROUND_URL || "http://127.0.0.1:8080").replace(/\/+$/, "");
const timeoutMs = Number(process.env.PLAYGROUND_TIMEOUT_MS || 90_000);

function assert(condition, message) {
  if (!condition) {
    throw new Error(message);
  }
}

async function main() {
  const browser = await chromium.launch({ headless: true });
  const pageErrors = [];
  const consoleErrors = [];

  try {
    const context = await browser.newContext({ viewport: { width: 1440, height: 900 } });
    const page = await context.newPage();

    page.on("pageerror", (err) => {
      pageErrors.push(err.message);
    });
    page.on("console", (msg) => {
      if (msg.type() === "error") {
        consoleErrors.push(msg.text());
      }
    });

    await page.goto(`${baseUrl}/preview.html`, { waitUntil: "domcontentloaded", timeout: timeoutMs });

    const isolated = await page.evaluate(() => window.crossOriginIsolated === true);
    assert(isolated, "Expected window.crossOriginIsolated === true under COOP/COEP headers");

    await page.waitForSelector("#btnPreview:not([disabled])", { timeout: timeoutMs });

    const hasSalesReport = await page.locator('#exampleSelector option[value="sales_report"]').count();
    if (hasSalesReport > 0) {
      await page.selectOption("#exampleSelector", "sales_report");
    }

    await page.click("#btnPreview");
    await page.waitForSelector("#btnDownload:not([disabled])", { timeout: timeoutMs });

    await page.click("#subtabXml");
    await page.waitForSelector('#previewPane[data-subtab="xml"]', { timeout: 10_000 });
    await page.waitForFunction(
      () => document.querySelectorAll("#xmlFileList .xml-file-item").length > 0,
      null,
      { timeout: 15_000 }
    );
    await page.waitForSelector("#btnCopyXml:not([disabled])", { timeout: 10_000 });

    const xmlCount = await page.locator("#xmlFileList .xml-file-item").count();

    await page.goto(`${baseUrl}/docs/visual/VisualGallery_md.html`, { waitUntil: "networkidle", timeout: timeoutMs });
    const cardCount = await page.locator(".gallery-card").count();
    assert(cardCount > 0, `Expected Visual Gallery cards to render, found ${cardCount}`);

    const brokenImages = await page.evaluate(() => {
      const imgs = Array.from(document.querySelectorAll(".gallery-card img")).slice(0, 12);
      return imgs
        .filter((img) => !img.complete || img.naturalWidth <= 0)
        .map((img) => img.getAttribute("src"));
    });
    assert(brokenImages.length === 0, `Broken gallery card images: ${brokenImages.join(", ")}`);

    assert(pageErrors.length === 0, `Uncaught pageerror events: ${pageErrors.join("; ")}`);
    assert(consoleErrors.length === 0, `Console errors: ${consoleErrors.join("; ")}`);

    console.log(
      `Playwright smoke passed: crossOriginIsolated=true, xml_entries=${xmlCount}, gallery_cards=${cardCount}`
    );
  } finally {
    await browser.close();
  }
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
