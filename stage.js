// build and stage to root overwriting source for users installing as node_module
const path = require("node:path");
const { spawnSync } = require("node:child_process");
const { cpSync } = require("node:fs");

// check this is a node_module install
const packageDir = process.cwd();
const parent = path.basename(path.dirname(packageDir));
if (parent !== "node_modules") {
  console.log("Skipping: not running from node_modules/*.");
  process.exit(0);
}

// if no ng then end
const ngCheck = spawnSync("ng", ["version"], { stdio: "ignore" });
if (ngCheck.error) throw process.exit(1);
if (ngCheck.status !== 0) process.exit(ngCheck.status);

// if build fails end
const build = spawnSync("npm", ["run", "build"], { stdio: "inherit" });
if (build.error) throw process.exit(1);
if (build.status !== 0) process.exit(build.status);

// overwrite source with dist version
cpSync("dist/sharepoint-choice", ".", {recursive: true, force: true});
