// The smoke test of the add-in's host page: the BSP of src/02 as delivered,
// Office.js replaced by test/e2e/office-stub.js, the demo app of src/01 on
// abap2UI5 in Node. It proves that the page boots, the embedded abap2UI5 app
// renders in it, and z2ui5_cci.cc.ExcelBridge (abap2UI5-addons/
// custom-controls) drives the (stubbed) Excel API -
// not that a real Excel accepts the add-in: that takes Excel and a
// Microsoft 365 tenant (README, "What is tested").
import { test, expect } from "@playwright/test";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const here = path.dirname(fileURLToPath(import.meta.url));
const STUB = fs.readFileSync(path.join(here, "office-stub.js"), "utf8");
const BSP = "/sap/bc/ui5_ui5/sap/z2ui5_xl";
const PAGE = `${BSP}/index.html`;
// the BSP's second ICF node - in the logon tests the one behind the logon
const BSP_LOGON = "/sap/bc/bsp/sap/z2ui5_xl";
const OFFICE_JS =
  /officeapis\.public\.onecdn\.static\.microsoft\/1\/office\.js/;

// host: what Office.onReady( ) reports - "Excel", or null (a browser tab).
// everywhere: the stub for every page of the browser context - the dialog
// of a logon needs it as well.
async function open(
  page,
  { host = "Excel", query = "?app=Z2UI5_CL_XL_DEMO", everywhere = false } = {},
) {
  const problems = [];
  const scope = everywhere ? page.context() : page;
  page.on("pageerror", (e) => problems.push(`pageerror: ${e.message}`));
  page.on("console", (m) => {
    const text = m.text();
    if (
      m.type() === "error" &&
      /Content.Security.Policy|Refused to/i.test(text)
    ) {
      problems.push(`csp: ${text}`);
    }
  });
  await scope.addInitScript((h) => {
    window.__stubHost = h;
  }, host);
  await scope.route(OFFICE_JS, (route) =>
    route.fulfill({ contentType: "text/javascript", body: STUB }),
  );
  await page.goto(PAGE + query);
  return problems;
}

// z2ui5_cci.cc.ExcelBridge is the community control of abap2UI5-addons/
// custom-controls, which the test server serves in place of the addon's
// classes (server.mjs, ?z2ui5-bundle=cci, or CCI_PATH for a frontend before
// 1.152.0) - not the former
// z2ui5.cc.ExcelBridge of the abap2UI5 frontend, which the view no longer
// names.
function watchBridge(page) {
  const seen = { community: false, framework: false };
  page.on("request", (r) => {
    const url = r.url();
    if (
      url.endsWith("/z2ui5_cci/cc/ExcelBridge.js") ||
      /[?&]z2ui5-bundle=cci&z2ui5-name=ExcelBridge(&|$)/.test(url)
    )
      seen.community = true;
    if (url.endsWith("/z2ui5/cc/ExcelBridge.js")) seen.framework = true;
  });
  return seen;
}

const strip = (page, text) =>
  page.locator(".sapMMsgStrip").filter({ hasText: text });

test("boots in Excel and renders the embedded app", async ({ page }) => {
  const bridge = watchBridge(page);
  const problems = await open(page);
  await expect(page.getByText("000000000000001001")).toBeVisible();
  // ExcelBridge is loaded with the view; available turns true once it found Excel
  await expect(page.locator('[id$="--followSwitch"]')).not.toHaveClass(
    /sapMSwtDisabled/,
  );
  expect(bridge.community).toBe(true);
  expect(bridge.framework).toBe(false);
  await expect(page.getByText("Gearbox GX-400")).toBeVisible();
  await expect(page.locator("#z2ui5xl-message")).toBeHidden();
  // office_init.js put back what Office.js took away
  expect(await page.evaluate(() => typeof window.history.pushState)).toBe(
    "function",
  );
  expect(await page.evaluate(() => typeof window.history.replaceState)).toBe(
    "function",
  );
  expect(problems).toEqual([]);
});

test("Export to Excel writes the materials as a table into a new sheet", async ({
  page,
}) => {
  const problems = await open(page);
  await expect(page.getByText("000000000000001001")).toBeVisible();
  await page.getByRole("button", { name: "Export to Excel" }).click();
  await expect(strip(page, "Written to 'Materials 1'!A1:G11")).toBeVisible();

  const excel = await page.evaluate(() => window.__excel);
  expect(excel.sheets).toEqual(["Sheet1", "Materials 1"]);
  expect(excel.tables).toEqual([{ sheet: "Materials 1", hasHeaders: true }]);
  const [write] = excel.writes;
  expect(write.values[0]).toEqual([
    "Material",
    "Description",
    "Type",
    "Quantity",
    "Unit",
    "Price (EUR)",
    "Created",
  ]);
  expect(write.values).toHaveLength(11);
  // text stays text (leading zeros), numbers stay numbers, a date is a date
  expect(write.values[1][0]).toBe("000000000000001001");
  expect(write.numberFormat[1][0]).toBe("@");
  expect(write.values[1][3]).toBe(1250);
  expect(write.numberFormat[1][3]).toBe("#,##0.000");
  expect(typeof write.values[1][6]).toBe("number");
  expect(write.numberFormat[1][6]).toBe("yyyy-mm-dd");

  // the next export goes into a sheet of its own
  await page.getByRole("button", { name: "Export to Excel" }).click();
  await expect(strip(page, "Written to 'Materials 2'!A1:G11")).toBeVisible();
  expect(problems).toEqual([]);
});

test("Take selection reads the selected cells into the app", async ({
  page,
}) => {
  const problems = await open(page);
  await expect(page.getByText("000000000000001001")).toBeVisible();
  await page.getByRole("button", { name: "Take selection" }).click();
  await expect(strip(page, "2 rows taken from Sheet1!A1:C2")).toBeVisible();
  await expect(page.getByText("MAT-2")).toBeVisible();
  // a date cell comes back as the ISO date an ABAP d takes
  await expect(page.getByText("2024-01-02")).toBeVisible();
  // one row: the status says "row", not "rows"
  await page.evaluate(() => {
    const sel = window.__excel.selection;
    sel.address = "Sheet1!A5:C5";
    sel.values = [sel.values[0]];
    sel.numberFormat = [sel.numberFormat[0]];
  });
  await page.getByRole("button", { name: "Take selection" }).click();
  await expect(strip(page, "1 row taken from Sheet1!A5:C5")).toBeVisible();
  expect(problems).toEqual([]);
});

test("Follow selection reports where the user selects", async ({ page }) => {
  const problems = await open(page);
  await expect(page.getByText("000000000000001001")).toBeVisible();
  const toggle = page.locator('[id$="--followSwitch"]');
  // enabled once ExcelBridge found Excel (available)
  await expect(toggle).not.toHaveClass(/sapMSwtDisabled/);
  await toggle.click();
  await expect
    .poll(() => page.evaluate(() => window.__excel.handlers.length))
    .toBe(1);
  await page.evaluate(() => window.__excel.select("Sheet1!D4:E9"));
  await expect(strip(page, "Selected in Excel: Sheet1!D4:E9")).toBeVisible();
  expect(problems).toEqual([]);
});

test("an Excel error reaches the app", async ({ page }) => {
  const problems = await open(page);
  await expect(page.getByText("000000000000001001")).toBeVisible();
  await page.evaluate(() => {
    window.__excel.failNext = {
      message: "The sheet is protected",
      code: "AccessDenied",
    };
  });
  await page.getByRole("button", { name: "Export to Excel" }).click();
  await expect(
    strip(page, "Excel: The sheet is protected (AccessDenied)"),
  ).toBeVisible();
  // an error without a code: the message alone, no empty "()"
  await page.evaluate(() => {
    window.__excel.failNext = { message: "Something went wrong" };
  });
  await page.getByRole("button", { name: "Export to Excel" }).click();
  await expect(strip(page, "Excel: Something went wrong")).toBeVisible();
  await expect(strip(page, "Something went wrong (")).toHaveCount(0);
  expect(problems).toEqual([]);
});

test("outside Office the app runs, says so, and Excel calls fail cleanly", async ({
  page,
}) => {
  const problems = await open(page, { host: null });
  await expect(page.locator("#z2ui5xl-message")).toContainText(
    "Not running in Excel",
  );
  await expect(page.getByText("000000000000001001")).toBeVisible();
  await page.getByRole("button", { name: "Export to Excel" }).click();
  await expect(
    strip(page, "Excel: Excel not available (NotAvailable)"),
  ).toBeVisible();
  expect(await page.evaluate(() => window.__excel.writes.length)).toBe(0);
  expect(problems).toEqual([]);
});

test("a bad app parameter starts nothing and says why", async ({ page }) => {
  await open(page, { query: "?app=%3Cscript%3E" });
  await expect(page.locator("#z2ui5xl-message")).toContainText(
    "is no ABAP class name",
  );
  await expect(page.locator(".sapMPage")).toHaveCount(0);
});

// --- the logon ---------------------------------------------------------------
// The cookie z2ui5-logon=1 makes the test server a system that asks for a
// logon (server.mjs): the abap2UI5 service and the BSP's second node answer
// only with a session, the host page itself is served without one - Excel
// on the web with an anonymous host page.
async function askForLogon(page, baseURL) {
  await page
    .context()
    .addCookies([{ name: "z2ui5-logon", value: "1", url: baseURL }]);
}

test("no session: Sign in opens the logon page in a dialog of Office, then the app starts", async ({
  page,
  baseURL,
}) => {
  await askForLogon(page, baseURL);
  const logon = `${BSP_LOGON}/auth.html`;
  const problems = await open(page, {
    everywhere: true,
    query: `?app=Z2UI5_CL_XL_DEMO&sap-client=100&logon=${encodeURIComponent(logon)}`,
  });
  const message = page.locator("#z2ui5xl-message");
  await expect(message).toContainText("You are not signed in");
  await expect(page.locator("#z2ui5xl-message-close")).toBeHidden();
  // nothing of the app before the logon
  await expect(page.locator(".sapMPage")).toHaveCount(0);

  await page.getByRole("button", { name: "Sign in" }).click();
  await expect(page.getByText("000000000000001001")).toBeVisible();
  await expect(message).toBeHidden();
  const excel = await page.evaluate(() => ({
    dialogUrl: window.__excel.dialogUrl,
    dialogClosed: window.__excel.dialogClosed,
  }));
  expect(excel.dialogUrl).toBe(
    `${baseURL}${logon}?sap-client=100&endpoint=%2Fsap%2Fbc%2Fz2ui5`,
  );
  // the task pane closed the dialog when the logon page reported
  expect(excel.dialogClosed).toBe(true);
  // the workbook is there after the logon as before
  await expect(page.locator('[id$="--followSwitch"]')).not.toHaveClass(
    /sapMSwtDisabled/,
  );
  expect(problems).toEqual([]);
});

test("no session, the logon page without a logon: it offers the SAP page, the app starts when the window is gone", async ({
  page,
  baseURL,
}) => {
  await askForLogon(page, baseURL);
  // a browser tab: no dialog of Office, a window of the browser
  const problems = await open(page, { everywhere: true, host: null });
  await expect(page.locator("#z2ui5xl-message")).toContainText(
    "You are not signed in",
  );
  const [popup] = await Promise.all([
    page.waitForEvent("popup"),
    page.getByRole("button", { name: "Sign in" }).click(),
  ]);
  // auth.html next to the host page - the default, not behind the logon
  expect(new URL(popup.url()).pathname).toBe(`${BSP}/auth.html`);
  await expect(popup.locator("#z2ui5xl-auth-status")).toContainText(
    "not behind the logon of the SAP system",
  );
  await popup.getByRole("link", { name: "Open the SAP logon" }).click();
  await popup.waitForURL(/\/sap\/bc\/z2ui5/);
  await popup.close();

  await expect(page.getByText("000000000000001001")).toBeVisible();
  await expect(page.locator("#z2ui5xl-message")).toContainText(
    "Not running in Excel",
  );
  expect(problems).toEqual([]);
});
