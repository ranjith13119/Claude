import { chromium } from "playwright";
import { mkdirSync, writeFileSync } from "fs";
import { join, dirname } from "path";
import { fileURLToPath } from "url";

const __dirname = dirname(fileURLToPath(import.meta.url));
const OUT = join(__dirname, "ui-review-screenshots");
mkdirSync(OUT, { recursive: true });

const BASE = "http://localhost:5173";

async function shot(page, name, opts = {}) {
  const path = join(OUT, `${name}.png`);
  await page.screenshot({ path, fullPage: opts.fullPage ?? true });
  console.log(`  ✓ ${name}.png`);
  return path;
}

async function main() {
  const browser = await chromium.launch({ headless: true });
  const ctx = await browser.newContext({
    deviceScaleFactor: 2,
    viewport: { width: 1440, height: 900 },
  });

  // ── Sessions List (Home) ──────────────────────────────
  console.log("\n[1/4] Sessions List Page");
  const page1 = await ctx.newPage();
  await page1.goto(BASE, { waitUntil: "networkidle" });
  await page1.waitForTimeout(500);
  await shot(page1, "01-sessions-list-full");
  // Interaction: open a filter dropdown
  await page1.locator("select").first().selectOption("2026");
  await page1.waitForTimeout(300);
  await shot(page1, "02-sessions-list-filtered-2026");
  await page1.close();

  // ── Session Detail / Board ────────────────────────────
  console.log("\n[2/4] Session Detail Board");
  const page2 = await ctx.newPage();
  await page2.goto(BASE, { waitUntil: "networkidle" });
  // Click the first session card
  await page2.locator("a[aria-label^='Open']").first().click();
  await page2.waitForURL("**/sessions/**", { timeout: 10000 });
  await page2.waitForTimeout(800);
  await shot(page2, "03-session-board-full");
  // Scroll the scrollable area horizontally to show more columns
  const scrollContainer = page2.locator("overflow-x-auto").first();
  if (await scrollContainer.isVisible()) {
    await page2.evaluate(() => {
      const el = document.querySelector(".overflow-x-auto");
      if (el) el.scrollLeft = el.scrollWidth;
    });
    await page2.waitForTimeout(300);
    await shot(page2, "04-session-board-scrolled");
  }
  await page2.close();

  // ── Interactive States ────────────────────────────────
  console.log("\n[3/4] Interactive States");
  const page3 = await ctx.newPage();
  await page3.goto(BASE, { waitUntil: "networkidle" });
  await page3.locator("a[aria-label^='Open']").first().click();
  await page3.waitForURL("**/sessions/**", { timeout: 10000 });
  await page3.waitForTimeout(800);

  // Hover the first position column header area
  const firstCol = page3.locator(".w-\\[340px\\]").first();
  if (await firstCol.isVisible()) {
    await firstCol.hover();
    await page3.waitForTimeout(300);
  }
  await shot(page3, "05-session-board-hover-state", { fullPage: false });

  // Open an "Add Nominee" input
  const addBtn = page3.locator("button:has-text('Add Nominee')").first();
  if (await addBtn.isVisible()) {
    await addBtn.click();
    await page3.waitForTimeout(300);
    await shot(page3, "06-add-nominee-inline-form", { fullPage: false });
  }

  // Click "To be Discussed" tab to filter
  const discussTab = page3.locator("button:has-text('To be Discussed')");
  if (await discussTab.isVisible()) {
    await discussTab.click();
    await page3.waitForTimeout(300);
    await shot(page3, "07-board-tab-filtered-todo", { fullPage: false });
  }
  await page3.close();

  // ── Accessibility & Responsive ────────────────────────
  console.log("\n[4/4] Responsive & Accessibility Checks");
  const page4 = await ctx.newPage();
  await page4.goto(BASE, { waitUntil: "networkidle" });
  await page4.waitForTimeout(500);
  // Mobile viewport
  await page4.setViewportSize({ width: 375, height: 812 });
  await page4.waitForTimeout(300);
  await shot(page4, "08-sessions-list-mobile-375");
  // Tablet viewport
  await page4.setViewportSize({ width: 768, height: 1024 });
  await page4.waitForTimeout(300);
  await shot(page4, "09-sessions-list-tablet-768");
  await page4.close();

  // ── Accessibility Violations (basic) ──────────────────
  console.log("\n  Checking basic a11y violations...");
  const page5 = await ctx.newPage();
  await page5.goto(BASE, { waitUntil: "networkidle" });
  await page5.waitForTimeout(500);
  const violations = await page5.evaluate(() => {
    const issues = [];
    // Check for missing alt text on images
    document.querySelectorAll("img:not([alt])").forEach((el) => {
      if (el.getAttribute("role") !== "presentation")
        issues.push({ type: "Missing alt", element: el.outerHTML.slice(0, 120) });
    });
    // Check for empty buttons
    document.querySelectorAll("button").forEach((el) => {
      if (!el.textContent?.trim() && !el.getAttribute("aria-label") && !el.querySelector("svg"))
        issues.push({ type: "Empty button", element: el.outerHTML.slice(0, 120) });
    });
    // Check for low contrast (very rough: check if text color and bg are similar)
    // Check for form inputs without labels
    document.querySelectorAll("input:not([type=hidden])").forEach((el) => {
      const id = el.id;
      if (id && !document.querySelector(`label[for="${id}"]`)) {
        if (!el.closest("label") && !el.getAttribute("aria-label"))
          issues.push({ type: "Unlabeled input", element: el.outerHTML.slice(0, 120) });
      }
    });
    // Check heading hierarchy
    const headings = [...document.querySelectorAll("h1,h2,h3,h4,h5,h6")];
    for (let i = 1; i < headings.length; i++) {
      const prev = parseInt(headings[i - 1].tagName[1]);
      const curr = parseInt(headings[i].tagName[1]);
      if (curr - prev > 1) issues.push({
        type: "Skipped heading level",
        element: `<${headings[i].tagName}> "${headings[i].textContent?.trim().slice(0, 50)}"`
      });
    }
    return issues;
  });

  // Save a11y report
  const a11yPath = join(OUT, "a11y-violations.json");
  writeFileSync(a11yPath, JSON.stringify(violations, null, 2));
  console.log(`  ✓ a11y-violations.json (${violations.length} issues found)`);

  await browser.close();
  console.log(`\n✅ All screenshots saved to: ${OUT}`);
}

main().catch((err) => {
  console.error("❌", err);
  process.exit(1);
});
