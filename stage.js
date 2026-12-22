// build and stage to root overwriting source for users installing as node_module
const path = require("node:path");
const fs = require("node:fs");
const { spawnSync } = require("node:child_process");
const { cpSync } = require("node:fs");

// try to work out of this is being installed to node_modules
// rather than its npm install into source for development work
const packageDir = process.cwd();
const gitDir = path.join(packageDir, ".git");
const current = path.dirname(packageDir);
const parent = path.basename(current);

const zipNamed = path.basename(packageDir).toLowerCase().includes("app-forms");
const noGit = !fs.existsSync(gitDir) || !fs.statSync(gitDir).isDirectory();
const isTmp = parent === "tmp" || parent === "temp" || parent.toLowerCase().includes("temp");

if (isTmp
    || (noGit && !zipNamed)
    || parent === "node_modules") {

  // if no ng then end
  const ngCheck = spawnSync("ng", ["version"], { stdio: "ignore", shell: process.platform === "win32" });
  if (ngCheck.error) process.exit(1);
  if (ngCheck.status !== 0) process.exit(ngCheck.status);

  // if build fails end
  const build = spawnSync("npm", ["run", "build"], { stdio: "inherit", shell: process.platform === "win32" });
  if (build.error) process.exit(1);
  if (build.status !== 0) process.exit(build.status);

  // overwrite source with dist version
  cpSync("dist/sharepoint-choice", ".", {recursive: true, force: true});
}
