// The host page of the abap2UI5 Excel add-in - the task pane's document.
//
// Office.js has to run in the top document of the task pane, and the
// system's own abap2UI5 page loads no foreign script (and locks itself with
// frameOptions trusted). So the add-in brings this page: Office.js in its
// head, the system's UI5, and the abap2UI5 app embedded with
// z2ui5.embed.Container (@abap2ui5/embed-control), which loads the
// frontend from <endpoint>?z2ui5-bundle of this same server. The frontend
// then runs in this window - and z2ui5_cci.cc.ExcelBridge, the control for
// the workbook (abap2UI5-addons/custom-controls, served by the same
// endpoint), finds window.Office and window.Excel here.
//
// URL parameters (the add-in manifest's SourceLocation carries them):
//   app        the ABAP class to start (default Z2UI5_CL_XL_DEMO)
//   endpoint   the abap2UI5 service on this server (default /sap/bc/z2ui5);
//              the control refuses anything that is not a path here
//   logon      the logon page on this server, when it is not auth.html next
//              to this page - the copy of auth.html that is behind the SAP
//              logon (see below)
//   any other  handed to the app as a startup parameter
//              (client->get( )-t_comp_params), except the sap-* parameters
//              of the system and the _host_Info Office appends
// The app also gets office_host and office_platform - what Office.onReady( )
// reported, empty outside Office.
//
// The logon: before the app starts, the page asks the service whether there
// is a session (logon.js). On the desktop the task pane is a window of its
// own and the page is served after the SAP logon, so there is one. In Excel
// on the web the task pane is a frame: where there is no session - the page
// itself is served without a logon, or the frame does not get the session's
// cookies - the page shows "Sign in" and opens the logon page in a dialog of
// Office (Office.context.ui.displayDialogAsync), a top-level window where a
// SAML logon works; the app starts when the session is there.
//
// Outside Office (a plain browser tab, for testing) the same page runs the
// same app, with a message that the workbook is not there; ExcelBridge then
// answers write( ) and read( ) with OnError. UI5 1.71 is the floor: nothing
// here is newer.
sap.ui.define(["z2ui5/embed/Container"], (Container) => {
  "use strict";

  const DEFAULT_APP = "Z2UI5_CL_XL_DEMO";
  const DEFAULT_ENDPOINT = "/sap/bc/z2ui5";
  // Office.onReady( ) never settles when Office.js is blocked half-way
  // (Microsoft, "Initialize your Office Add-in") - the app starts anyway
  const OFFICE_TIMEOUT_MS = 8000;
  // an ABAP class name, with a namespace like /ABC/ - 30 characters at most,
  // the namespace included
  const CLASS_NAME = /^(?=.{1,30}$)(\/[A-Z0-9_]{1,10}\/)?[A-Z0-9_]{1,30}$/;
  // not handed to the app: the page's own, the system's and Office's
  const RESERVED = /^(app|endpoint|logon|sap-.*|_host_info)$/i;

  function byId(id) {
    return document.getElementById(id);
  }

  // One line above the app - plain DOM and textContent, so it shows even
  // when UI5 or the frontend could not start, and never as markup.
  function showMessage(text, kind) {
    const box = byId("z2ui5xl-message");
    if (!box) return;
    byId("z2ui5xl-message-text").textContent = text;
    byId("z2ui5xl-message-action").hidden = true;
    byId("z2ui5xl-message-close").hidden = false;
    box.className = `z2ui5xlMessage z2ui5xlMessage-${kind}`;
    box.hidden = false;
  }

  // The message with one button, for the logon: a promise settled by the
  // click. No close button - the app does not start before the answer.
  function ask(text, label) {
    return new Promise((resolve) => {
      showMessage(text, "warning");
      const action = byId("z2ui5xl-message-action");
      byId("z2ui5xl-message-close").hidden = true;
      action.textContent = label;
      action.hidden = false;
      action.addEventListener("click", () => resolve(), { once: true });
    });
  }

  function hideMessage() {
    byId("z2ui5xl-message").hidden = true;
  }

  function wireMessageClose() {
    const close = byId("z2ui5xl-message-close");
    if (!close) return;
    close.addEventListener("click", () => {
      byId("z2ui5xl-message").hidden = true;
    });
  }

  // What Office.onReady( ) reports: { host, platform } - both null outside
  // Office, and null altogether when Office.js is not on the page.
  function officeInfo() {
    const ready = window.z2ui5xlOfficeReady || Promise.resolve(null);
    const timeout = new Promise((resolve) => {
      setTimeout(
        () => resolve({ host: null, platform: null, timeout: true }),
        OFFICE_TIMEOUT_MS,
      );
    });
    return Promise.race([ready.then(null, () => null), timeout]);
  }

  function readParams() {
    const query = new URLSearchParams(window.location.search);
    const params = {};
    query.forEach((value, name) => {
      if (RESERVED.test(name)) return;
      if (params[name] === undefined) params[name] = value;
      else params[name] = [].concat(params[name], value);
    });
    return {
      app: (query.get("app") || DEFAULT_APP).trim().toUpperCase(),
      endpoint: (query.get("endpoint") || DEFAULT_ENDPOINT).trim(),
      logon: query.get("logon"),
      params,
    };
  }

  function excelHost(info) {
    const Office = window.Office;
    const excel = Office && Office.HostType && Office.HostType.Excel;
    return Boolean(info && info.host && excel && info.host === excel);
  }

  // A dialog of Office: a top-level window on every platform. It is gone
  // when the logon page reports (messageParent) or the user closes it -
  // either way the service is asked again.
  function openDialog(url) {
    const ui = window.Office.context.ui;
    return new Promise((resolve) => {
      ui.displayDialogAsync(url, { height: 60, width: 30 }, (result) => {
        const dialog = result && result.value;
        if (!dialog) {
          resolve();
          return;
        }
        const types = window.Office.EventType;
        dialog.addEventHandler(types.DialogMessageReceived, () => {
          dialog.close();
          resolve();
        });
        dialog.addEventHandler(types.DialogEventReceived, () => resolve());
      });
    });
  }

  // The session of the abap2UI5 service, before the app starts (logon.js).
  function signedIn(page) {
    const logon = window.z2ui5Logon;
    if (!logon) return Promise.resolve("unknown");
    const own = new URL("auth.html", window.location.href).pathname;
    const target = new URL(
      logon.withSap(logon.path(page.logon, own)),
      window.location.origin,
    );
    target.searchParams.set("endpoint", page.endpoint);
    const Office = window.Office;
    const ui = Office && Office.context && Office.context.ui;
    const dialog = Boolean(ui && typeof ui.displayDialogAsync === "function");
    return logon.ensure({
      endpoint: logon.withSap(logon.path(page.endpoint, DEFAULT_ENDPOINT)),
      logonUrl: target.href,
      open: (url) => (dialog ? openDialog(url) : logon.openWindow(url)),
      ask,
      done: hideMessage,
    });
  }

  function start() {
    wireMessageClose();
    const page = readParams();
    if (!CLASS_NAME.test(page.app)) {
      showMessage(
        `'${page.app}' is no ABAP class name - check the URL ` +
          "parameter app in the add-in manifest.",
        "error",
      );
      return;
    }
    let info;
    officeInfo()
      .then((answer) => {
        info = answer;
        return signedIn(page);
      })
      .then(() => startApp(page, info));
  }

  function startApp(page, info) {
    if (!window.Office) {
      showMessage(
        "Office.js could not be loaded - the app runs, but " +
          "without the workbook. Is officeapis.public.onecdn.static.microsoft " +
          "reachable and allowed by the Content-Security-Policy?",
        "warning",
      );
    } else if (info && info.timeout) {
      showMessage(
        "Office did not answer - the app runs, but the workbook " +
          "may not be reachable.",
        "warning",
      );
    } else if (!excelHost(info)) {
      showMessage(
        "Not running in Excel - the app runs, but without the " +
          "workbook. Open it from the add-in's task pane in Excel.",
        "info",
      );
    }
    const params = Object.assign({}, page.params, {
      office_host: (info && info.host) || "",
      office_platform: (info && info.platform) || "",
    });
    const container = new Container("z2ui5xlContainer", {
      app: page.app,
      endpoint: page.endpoint,
      params,
      width: "100%",
      height: "100%",
    });
    container.attachComponentFailed((event) => {
      const reason = event.getParameter("reason");
      showMessage(
        `The app ${page.app} could not start: ` +
          `${(reason && reason.message) || reason}`,
        "error",
      );
    });
    container.placeAt("z2ui5xl-app");
  }

  start();
});
