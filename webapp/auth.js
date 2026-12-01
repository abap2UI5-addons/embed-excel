// The logon page (auth.html): the host page opens it in a dialog of Office
// when the abap2UI5 service has no session (host.js, logon.js).
//
// The page is meant to be served BEHIND the SAP logon: the dialog then shows
// the system's logon first - SAML, Kerberos, a password, whatever the node
// asks for, as in a browser tab - and this page only once the user is signed
// in. It checks the session and tells the task pane
// (Office.context.ui.messageParent), which closes the dialog and starts the
// app.
//
// Served WITHOUT a logon (the copy next to an anonymous host page), it finds
// no session and offers the abap2UI5 service itself as the logon: the user
// signs in there and closes the dialog by hand - the host page asks the
// service again whenever the dialog is gone.
//
// URL parameters: endpoint, the abap2UI5 service on this server (default
// /sap/bc/z2ui5); sap-client and sap-language go along.
(function () {
  "use strict";
  var DEFAULT_ENDPOINT = "/sap/bc/z2ui5";
  var logon = window.z2ui5Logon;
  var status = document.getElementById("z2ui5xl-auth-status");
  var open = document.getElementById("z2ui5xl-auth-open");
  var link = document.getElementById("z2ui5xl-auth-link");

  if (!logon) {
    status.textContent = "The page could not load its scripts.";
    return;
  }
  var endpoint = logon.withSap(
    logon.path(
      new URLSearchParams(window.location.search).get("endpoint"),
      DEFAULT_ENDPOINT,
    ),
  );
  var ready = (window.z2ui5xlOfficeReady || Promise.resolve(null)).then(
    null,
    function () {
      return null;
    },
  );

  Promise.all([ready, logon.probe(endpoint)]).then(function (answers) {
    var state = answers[1];
    if (state === "logon") {
      status.textContent =
        "This page is not behind the logon of the SAP system. Sign in on " +
        "the page below and close this window afterwards.";
      link.href = endpoint;
      open.hidden = false;
      return;
    }
    status.textContent =
      "Signed in to the SAP system - you can close this window.";
    var Office = window.Office;
    var ui = Office && Office.context && Office.context.ui;
    if (ui && typeof ui.messageParent === "function") {
      try {
        ui.messageParent("session");
      } catch (error) {
        // not a dialog of Office: the user closes the window
      }
    }
  });
})();
