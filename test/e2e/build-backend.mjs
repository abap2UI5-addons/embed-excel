#!/usr/bin/env node
// Builds the backend of the smoke test: the demo app (src/01) transpiled
// against @abap2ui5/node-runtime, the recipe of that package's README
// ("Your own apps"):
//
//   1. open-abap-core at the commit the runtime was built with (its
//      package.json, abap2ui5.openAbapCore) -> test/e2e/.deps/open-abap-core
//      (OPEN_ABAP_CORE_DIR=<a checkout at that commit> skips the fetch)
//   2. abap_transpile, in the version the runtime names, of src/01 ->
//      test/e2e/.build/output
//   3. abap2ui5-own-apps -> test/e2e/.build/apps: the class alone, its
//      imports pointed at the runtime's own modules
//   4. the control modules of abap2UI5-addons/custom-controls (its
//      app/webapp/cc) at CUSTOM_CONTROLS_COMMIT -> test/e2e/.deps/
//      custom-controls (CUSTOM_CONTROLS_DIR=<a checkout> takes them from
//      there instead): the demo's z2ui5_cci.cc.ExcelBridge is that addon's
//
// test/e2e/server.mjs imports test/e2e/.build/apps/index.mjs after the boot
// and serves the control modules from test/e2e/.deps/custom-controls.

import { execFileSync } from "node:child_process";
import fs from "node:fs";
import path from "node:path";
import { createRequire } from "node:module";
import { fileURLToPath } from "node:url";

const ROOT = path.resolve(
  path.dirname(fileURLToPath(import.meta.url)),
  "..",
  "..",
);
const require = createRequire(import.meta.url);
const runtimePkg = require("@abap2ui5/node-runtime/package.json");
const { transpiler, openAbapCore } = runtimePkg.abap2ui5;
const installed = require("@abaplint/transpiler-cli/package.json").version;
if (installed !== transpiler) {
  console.error(
    `build-backend: @abaplint/transpiler-cli ${installed} is installed, the ` +
      `runtime ${runtimePkg.version} was transpiled with ${transpiler} - pin that one`,
  );
  process.exit(1);
}

// the commit of abap2UI5-addons/custom-controls whose ExcelBridge the smoke
// test runs - move it with the addon, like the runtime pin
const CUSTOM_CONTROLS_COMMIT = "ed51c14c4fd084103bffea5d96a6f9907402cdf9";
const CUSTOM_CONTROLS_URL =
  "https://github.com/abap2UI5-addons/custom-controls";

const deps = path.join(ROOT, "test", "e2e", ".deps", "open-abap-core");
const build = path.join(ROOT, "test", "e2e", ".build");
const run = (cmd, args) =>
  execFileSync(cmd, args, { cwd: ROOT, stdio: "inherit" });

function headOf(dir) {
  try {
    return execFileSync("git", ["-C", dir, "rev-parse", "HEAD"], {
      encoding: "utf8",
      stdio: ["ignore", "pipe", "ignore"],
    }).trim();
  } catch {
    return null;
  }
}

if (headOf(deps) !== openAbapCore) {
  fs.rmSync(deps, { recursive: true, force: true });
  fs.mkdirSync(path.dirname(deps), { recursive: true });
  const given = process.env.OPEN_ABAP_CORE_DIR;
  if (given) {
    if (!fs.existsSync(path.join(given, "src"))) {
      console.error(
        `build-backend: OPEN_ABAP_CORE_DIR=${given} is no open-abap-core checkout`,
      );
      process.exit(1);
    }
    fs.cpSync(given, deps, { recursive: true });
  } else {
    run("git", ["init", "-q", deps]);
    run("git", [
      "-C",
      deps,
      "fetch",
      "-q",
      "--depth",
      "1",
      "https://github.com/open-abap/open-abap-core",
      openAbapCore,
    ]);
    run("git", ["-C", deps, "checkout", "-q", "FETCH_HEAD"]);
  }
}

// only app/webapp/cc: the repository carries some 40 MB of generated
// library classes the test does not need (a partial, sparse fetch)
const controls = path.join(ROOT, "test", "e2e", ".deps", "custom-controls");
const controlsCc = path.join(controls, "app", "webapp", "cc");
const givenControls = process.env.CUSTOM_CONTROLS_DIR;
if (givenControls) {
  const cc = path.join(givenControls, "app", "webapp", "cc");
  if (!fs.existsSync(path.join(cc, "ExcelBridge.js"))) {
    console.error(
      `build-backend: CUSTOM_CONTROLS_DIR=${givenControls} has no app/webapp/cc/ExcelBridge.js`,
    );
    process.exit(1);
  }
  fs.rmSync(controls, { recursive: true, force: true });
  fs.mkdirSync(path.dirname(controlsCc), { recursive: true });
  fs.cpSync(cc, controlsCc, { recursive: true });
} else if (headOf(controls) !== CUSTOM_CONTROLS_COMMIT) {
  fs.rmSync(controls, { recursive: true, force: true });
  run("git", ["init", "-q", controls]);
  run("git", ["-C", controls, "sparse-checkout", "set", "app/webapp/cc"]);
  run("git", [
    "-C",
    controls,
    "fetch",
    "-q",
    "--depth",
    "1",
    "--filter=blob:none",
    CUSTOM_CONTROLS_URL,
    CUSTOM_CONTROLS_COMMIT,
  ]);
  run("git", ["-C", controls, "checkout", "-q", "FETCH_HEAD"]);
}

fs.rmSync(build, { recursive: true, force: true });
fs.mkdirSync(build, { recursive: true });
const config = {
  input_folder: "src/01",
  output_folder: "test/e2e/.build/output",
  libs: [
    {
      folder: "/node_modules/@abap2ui5/node-runtime/downport",
      files: "/**/*.*",
    },
    {
      url: "https://github.com/open-abap/open-abap-core",
      folder: "/test/e2e/.deps/open-abap-core",
    },
  ],
  write_unit_tests: false,
  options: {
    ignoreSyntaxCheck: false,
    addFilenames: true,
    addCommonJS: true,
    unknownTypes: "runtimeError",
  },
};
const configFile = path.join(build, "abap_transpile.json");
fs.writeFileSync(configFile, JSON.stringify(config, null, 2));
const cli = path.dirname(
  require.resolve("@abaplint/transpiler-cli/package.json"),
);
run(process.execPath, [
  path.join(cli, "abap_transpile"),
  path.relative(ROOT, configFile),
]);
const { ownApps } = await import("@abap2ui5/node-runtime/setup/own-apps.mjs");
const res = ownApps({
  output: path.join(build, "output"),
  apps: path.join(build, "apps"),
});
fs.rmSync(path.join(build, "output"), { recursive: true, force: true });
console.log(
  `build-backend: ${res.modules.length} app module(s) in test/e2e/.build/apps ` +
    `for @abap2ui5/node-runtime ${runtimePkg.version}`,
);
