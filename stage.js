// best efforts build and stage to root overwriting source for users installing via github url 
const { spawnSync } = require("node:child_process");
const { cpSync } = require("node:fs");

// if no ng then end stage silently
const ngCheck = spawnSync("ng", ["version"], { stdio: "ignore" });
if (ngCheck.error) process.exit(0);
if (ngCheck.status !== 0) process.exit(0);

// if build fails end stage silently
const build = spawnSync("npm", ["run", "build"], { stdio: "inherit" });
if (build.error) throw process.exit(0);
if (build.status !== 0) process.exit(0);

// overwrite source with dist in node_modules
cpSync("dist/sharepoint-choice", ".", {recursive: true, force: true});
