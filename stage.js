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

const zipNamed = current.includes("app-form");
const noGit = !fs.existsSync(gitDir) || !fs.statSync(gitDir).isDirectory();
const isTmp = parent === "tmp" || parent === "temp" || parent === "Temp";

if (isTmp
    || (noGit && !zipNamed)
    || parent === "node_modules") {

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
}
