// SOPAI part of the installer: form fields, template parameters, site access and the saved settings value.
// Parameters come from infra/azuredeploy.json (see docs/TEMPLATE.md). The policy site is the SharePoint site that
// opened this page (SPFx passes it); it is never typed by the admin.

export const defaultRegion = "eastus";
// Template parameter that holds the SharePoint site this page was opened from (checked before granting access).
export const siteParameter = "policySiteUrl";

const MODEL_API = "2024-10-01";
const RECOMMENDED = "gpt-5.4-mini";
const SITE = /^https:\/\/[a-z0-9-]+\.sharepoint\.com\/(sites|teams)\/[^/?#]+\/?$/i;
let current = null; // inputs created by renderChoices

export async function renderChoices({ arm, subscriptionId, region }, box) {
  box.replaceChildren();
  const name = field(box, "Short name for the Azure resources (3-12 lowercase letters or digits)", "input");
  name.value = name.value || "sopai";
  name.maxLength = 12;
  const capacity = field(box, "Model capacity, thousand tokens per minute (50 is enough for about 100 users)", "input");
  capacity.type = "number"; capacity.min = "10"; capacity.max = "300"; capacity.value = "50";
  const model = field(box, "AI model (only models with enough free quota in this region are listed)", "select");
  const procedure = field(box, "Procedure site address (optional; leave empty to turn Procedure AI off)", "input");
  procedure.placeholder = "https://contoso.sharepoint.com/sites/ProcedureIntelligence";
  const time = field(box, "Nightly refresh time (your local time)", "input");
  time.type = "time"; time.value = "02:00";

  const base = `/subscriptions/${subscriptionId}/providers/Microsoft.CognitiveServices/locations/${region}`;
  const [models, usages] = await Promise.all([
    arm("GET", `${base}/models?api-version=${MODEL_API}`),
    arm("GET", `${base}/usages?api-version=${MODEL_API}`),
  ]);
  const free = new Map(usages.value.map((u) => [u.name.value, u.limit - u.currentValue]));
  const rows = [];
  const seen = new Set();
  for (const m of models.value) {
    const x = m.model;
    if (m.kind !== "OpenAI" || x.capabilities?.chatCompletion !== "true" || x.lifecycleStatus !== "GenerallyAvailable") continue;
    if (!x.skus?.some((s) => s.name === "GlobalStandard")) continue;
    if (/audio|realtime|router/i.test(x.name)) continue;
    const id = `${x.name}|${x.version}`;
    if (seen.has(id)) continue;
    seen.add(id);
    rows.push({ id, name: x.name, version: x.version, quota: free.get(`OpenAI.GlobalStandard.${x.name}`) || 0 });
  }
  rows.sort((a, b) => (b.name === RECOMMENDED) - (a.name === RECOMMENDED) || a.name.localeCompare(b.name));
  const fill = () => {
    model.replaceChildren();
    const need = Number(capacity.value) || 50;
    for (const r of rows.filter((r) => r.quota >= need)) {
      const o = document.createElement("option");
      o.value = r.id;
      o.textContent = `${r.name} (${r.version})${r.name === RECOMMENDED ? ", recommended" : ""}, free quota ${r.quota}`;
      model.append(o);
    }
    if (!model.options.length) {
      const o = document.createElement("option");
      o.value = "";
      o.textContent = "No model has enough free quota in this region: pick another region or lower the capacity";
      model.append(o);
    }
  };
  capacity.addEventListener("change", fill);
  fill();
  current = { name, capacity, model, procedure, time };
}

export async function getParameters({ siteUrl }) {
  const appName = current.name.value.trim();
  if (!/^[a-z0-9]{3,12}$/.test(appName)) throw new Error("The short name must be 3-12 lowercase letters or digits.");
  const capacity = Number(current.capacity.value);
  if (!Number.isInteger(capacity) || capacity < 10 || capacity > 300) throw new Error("Capacity must be a whole number from 10 to 300.");
  if (!current.model.value) throw new Error("Pick a region where a model has enough free quota.");
  const procedureSiteUrl = current.procedure.value.trim().replace(/\/$/, "");
  if (procedureSiteUrl && !SITE.test(procedureSiteUrl)) throw new Error("The procedure site must look like https://contoso.sharepoint.com/sites/Name, or be empty.");
  if (procedureSiteUrl && new URL(procedureSiteUrl).host !== new URL(siteUrl).host) throw new Error("The procedure site must be in the same SharePoint as this site.");
  const [model, version] = current.model.value.split("|");
  return {
    resourceGroup: `rg-sopai-${appName}`,
    parameters: {
      appName: { value: appName },
      modelName: { value: model },
      modelVersion: { value: version },
      modelCapacity: { value: capacity },
      policySiteUrl: { value: siteUrl },
      procedureSiteUrl: { value: procedureSiteUrl },
      nightlySchedule: { value: toUtcCron(current.time.value || "02:00") },
      // location = the resource group's region (chosen on the page)
    },
  };
}

// Which sites the app may use, and the least role on each. Read from the deployment, so a resumed install works too.
// Policy site: manage (the app creates the AI-Processed library and writes its JSON files there).
// Procedure site: read (the app only reads the Procedures library and Procedure Steps list).
export function siteAccess(params) {
  const sites = [{ url: params.policySiteUrl, role: "manage" }];
  const same = (a, b) => a.replace(/\/+$/, "").toLowerCase() === b.replace(/\/+$/, "").toLowerCase();
  if (params.procedureSiteUrl && !same(params.procedureSiteUrl, params.policySiteUrl))
    sites.push({ url: params.procedureSiteUrl, role: "read" });
  return sites;
}

// After the setup check is ready: read the existing documents once (later changes run nightly or via /process).
// Not fatal: a large library may take longer than the browser waits; the nightly run finishes it.
export async function afterReady({ outputs, key }) {
  try {
    const r = await fetch(`${outputs.apiBaseUrl}/process`, {
      method: "POST",
      headers: { "x-functions-key": key, "Content-Type": "application/json" },
      body: "{}",
    });
    return r.ok ? null : "Documents will be read in tonight's run.";
  } catch {
    return "Documents will be read in tonight's run.";
  }
}

// The value saved in the SPFx settings row (SOPAI Settings list, row "aiBackend").
export async function settingsValue(outputs, key) {
  return {
    apiBaseUrl: outputs.apiBaseUrl,
    functionKey: key,
    functionAppName: outputs.functionAppName,
    functionAppResourceId: outputs.functionAppResourceId,
    procedureAiEnabled: outputs.procedureAiEnabled,
    installedOn: new Date().toISOString(),
  };
}

export function explainFailure(messages) {
  const all = messages.join(" ");
  if (/quota/i.test(all)) return "No model quota left in this region. Pick another model or region and install again.";
  if (/AuthorizationFailed/i.test(all)) return "You must be Owner of the Azure subscription.";
  if (/unusual activity/i.test(all)) return "Microsoft blocked creating Azure OpenAI in this subscription. Open an Azure support request with the tracking ID, or use another subscription.";
  if (/NameUnavailable|already exists|soft.?deleted/i.test(all)) return "A resource with this short name already exists or was deleted in the last 48 hours. Choose another short name.";
  if (/onedeploy|package/i.test(all)) return "The code install failed because permissions were still spreading. Open Azure setup again: it resumes.";
  return null;
}

// "HH:MM" in the admin's time zone -> NCRONTAB in UTC ("0 mm HH * * *"), which the Function App uses.
function toUtcCron(hhmm) {
  const [h, m] = hhmm.split(":").map(Number);
  const d = new Date();
  d.setHours(h, m, 0, 0);
  return `0 ${d.getUTCMinutes()} ${d.getUTCHours()} * * *`;
}

function field(box, labelText, tag) {
  const label = document.createElement("label");
  label.textContent = labelText;
  const el = document.createElement(tag);
  label.append(el);
  box.append(label);
  return el;
}
