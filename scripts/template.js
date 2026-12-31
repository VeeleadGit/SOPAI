// Usage: node scripts/template.js <tag> [owner/repo]
// Sets infra/release.json and the installer page's pinned template, rebuilds infra/azuredeploy.json and prints the setup page address.
import { execFileSync } from "node:child_process";
import { readFileSync, writeFileSync } from "node:fs";

const [tag, repoArg] = process.argv.slice(2);
if (!/^v\d+\.\d+\.\d+$/.test(tag ?? "")) {
  console.error("Usage: node scripts/template.js v1.0.0 [owner/repo]");
  process.exit(1);
}
const release = JSON.parse(readFileSync("infra/release.json", "utf8"));
const repo = repoArg ?? release.repo;
writeFileSync("infra/release.json", JSON.stringify({ repo, tag }) + "\n");

const cfgPath = "installer/installer.config.json";
const cfg = JSON.parse(readFileSync(cfgPath, "utf8"));
cfg.templateVersion = tag;
cfg.templateUrl = `https://raw.githubusercontent.com/${repo}/${tag}/infra/azuredeploy.json`;
writeFileSync(cfgPath, JSON.stringify(cfg, null, 2) + "\n");

execFileSync("az", ["bicep", "build", "--file", "infra/main.bicep", "--outfile", "infra/azuredeploy.json"],
  { stdio: "inherit", shell: process.platform === "win32" });

console.log(`\nTEMPLATE_URL=https://raw.githubusercontent.com/${repo}/${tag}/infra/azuredeploy.json`);
const [owner, name] = repo.split("/");
console.log(`INSTALLER_URL=https://${owner.toLowerCase()}.github.io/${name}/installer/`);
console.log(`\nNext: commit, then: git tag ${tag} && git push origin main ${tag}`);
