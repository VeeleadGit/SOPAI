// Usage: node scripts/template.js <tag> [owner/repo]
// Sets infra/release.json and the installer page's pinned template, rebuilds infra/azuredeploy.json and infra/grant.json and prints the Deploy to Azure link.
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

for (const [src, out] of [["main.bicep", "azuredeploy.json"], ["grant.bicep", "grant.json"]])
  execFileSync("az", ["bicep", "build", "--file", `infra/${src}`, "--outfile", `infra/${out}`],
    { stdio: "inherit", shell: process.platform === "win32" });

const raw = `https://raw.githubusercontent.com/${repo}/${tag}/infra`;
const enc = encodeURIComponent;
const link = "https://portal.azure.com/#create/Microsoft.Template/uri/" + enc(`${raw}/azuredeploy.json`) +
  "/createUIDefinitionUri/" + enc(`${raw}/createUiDefinition.json`);

console.log(`\nTEMPLATE_URL=${raw}/azuredeploy.json`);
console.log(`DEPLOY_LINK=${link}`);
const [owner, name] = repo.split("/");
console.log(`INSTALLER_URL=https://${owner.toLowerCase()}.github.io/${name}/installer/`);
console.log(`\nNext: commit, then: git tag ${tag} && git push origin main ${tag}`);
