// SOPAI Azure setup page, opened from the SPFx web part as installer/?site=<policy site address>&tenant=<tenant ID>.
// Runs only in the admin's browser: tokens never leave it, and nothing in this folder is a secret.
// Order matters: Azure resources (no app code) -> SharePoint access -> app code. If the app starts before it has
// access, Azure keeps its first sign-in (without access) for hours and the app stays locked out.
import { PublicClientApplication } from "./vendor/msal-browser.js";

const ARM = "https://management.azure.com";
const GRAPH = "https://graph.microsoft.com/v1.0";
const ARM_SCOPES = [`${ARM}/user_impersonation`];
const GRAPH_APP_ID = "00000003-0000-0000-c000-000000000000";
const ADMIN_ROLE = "62e90394-69f5-4237-9190-012177145e10"; // Global Administrator
const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const SITE = /^https:\/\/[a-z0-9-]+\.sharepoint\.com\/(sites|teams)\/[^/?#<>"']+$/i;
const DEPLOYMENT = /^sopai-\d{14}$/;
const DEPLOY_API = "api-version=2024-03-01";
const PROGRESS_ROW = "azureInstall"; // this page's own row; the app writes azureSetup itself when everything works
const MODEL_CAPACITY = 50;           // thousand tokens per minute, or less when the quota is smaller
const RECOMMENDED = "gpt-5.4-mini";
const KEEP = ["appName", "modelName", "modelVersion", "modelCapacity", "policySiteUrl", "procedureSiteUrl", "nightlySchedule"];

const $ = (id) => document.getElementById(id);
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const same = (a, b) => String(a || "").replace(/\/+$/, "").toLowerCase() === String(b || "").replace(/\/+$/, "").toLowerCase();
const squash = (s) => String(s || "").replace(/[\s_-]/g, "").toLowerCase();

function say(text, kind = "") { const m = $("message"); m.textContent = text; m.className = kind; m.hidden = !text; }
function option(select, value, label) { const o = document.createElement("option"); o.value = value; o.textContent = label; select.append(o); }
function show(id) { for (const s of ["step-signin", "step-choose", "step-progress"]) $(s).hidden = s !== id; }

// ---------- start ----------
function stop(text) { say(text, "bad"); throw new Error(text); }
const query = new URLSearchParams(location.search);
const siteUrl = (query.get("site") || "").replace(/\/+$/, "");
const tenantId = query.get("tenant") || "";
if (window.top !== window.self) stop("This page cannot run inside another page.");
if (!SITE.test(siteUrl) || !GUID.test(tenantId)) stop("Open this page with the Azure setup button in the SOPAI SharePoint app.");
const config = await (await fetch("./installer.config.json", { cache: "no-store" })).json();
const packageUrl = config.templateUrl.replace("raw.githubusercontent.com", "github.com")
  .replace(`/${config.templateVersion}/infra/azuredeploy.json`, `/releases/download/${config.templateVersion}/app.zip`);
$("site").textContent = siteUrl;
$("version").textContent = config.templateVersion;

const msal = new PublicClientApplication({
  auth: {
    clientId: config.clientId,
    authority: `https://login.microsoftonline.com/${tenantId}`,
    redirectUri: new URL("redirect.html", location.href).href,
  },
  cache: { cacheLocation: "sessionStorage" },
});
await msal.initialize();
show("step-signin");

// ---------- calls ----------
async function token(scopes) {
  const request = { account: msal.getActiveAccount(), scopes };
  try { return (await msal.acquireTokenSilent(request)).accessToken; }
  catch { return (await msal.acquireTokenPopup(request)).accessToken; }
}
async function call(url, scopes, method, body) {
  for (let attempt = 1; ; attempt++) {
    let res;
    try {
      res = await fetch(url, {
        method,
        headers: { Authorization: `Bearer ${await token(scopes)}`, ...(body ? { "Content-Type": "application/json" } : {}) },
        body: body ? JSON.stringify(body) : undefined,
      });
    } catch (e) { // connection dropped: reading again is safe, writing is not
      if (method !== "GET" || attempt >= 5) throw e;
      await sleep(5000);
      continue;
    }
    if ((res.status === 429 || res.status === 503) && attempt < 5) {
      await sleep(1000 * Math.min(Number(res.headers.get("Retry-After")) || 5 * attempt, 60));
      continue;
    }
    const text = await res.text();
    let data = null;
    try { data = text ? JSON.parse(text) : null; } catch { /* not JSON: the status decides */ }
    if (res.ok) return data;
    throw Object.assign(new Error(errorText(data?.error) || `The service answered with error ${res.status}.`), { status: res.status });
  }
}
// Azure hides the real reason in nested "details".
function errorText(e) { return e ? [e.message, ...(e.details || []).map(errorText)].filter(Boolean).join(" ") : ""; }
const arm = (method, path, body) => call(ARM + path, ARM_SCOPES, method, body);
const graph = (method, path, body) => call(path.startsWith("https:") ? path : GRAPH + path, config.graphScopes, method, body);
async function graphAll(path) {
  const rows = [];
  for (let next = path; next;) { const page = await graph("GET", next); rows.push(...page.value); next = page["@odata.nextLink"]; }
  return rows;
}

function explain(text) {
  if (/InsufficientQuota|quota/i.test(text)) return "There is not enough AI model quota left in this region. Choose another model or region and install again.";
  if (/AuthorizationFailed/i.test(text)) return "Your account may not create this in the chosen subscription. You must be Owner of it.";
  if (/unusual activity|715-123420/i.test(text)) return "Microsoft is blocking new Azure OpenAI resources in this subscription at the moment (\u201Cunusual activity\u201D). Try again tomorrow, choose another subscription, or open an Azure support request with the tracking ID.";
  if (/soft.?deleted|FlagMustBeSetForRestore|InvalidResourceGroupLocation/i.test(text)) return "This short name was used before. Choose another short name and install again.";
  return text;
}

// ---------- SharePoint sites ----------
// Lists are found by their web address inside the site, the same way the app finds them.
async function openSite(url, lists, what) {
  const u = new URL(url);
  const id = (await graph("GET", `/sites/${u.host}:${u.pathname}?$select=id`)).id;
  const all = await graphAll(`/sites/${id}/lists?$select=id,displayName,webUrl&$top=500`);
  const found = {};
  const missing = [];
  for (const [path, columns] of Object.entries(lists)) {
    const list = all.find((l) => same(decodeURIComponent(l.webUrl), `${decodeURIComponent(url)}/${path}`));
    if (!list) { missing.push(path.replace("Lists/", "")); continue; }
    found[path] = list.id;
    const have = (await graphAll(`/sites/${id}/lists/${list.id}/columns?$select=name&$top=500`)).map((c) => c.name);
    const gaps = columns.filter((c) => !have.includes(c));
    if (gaps.length) missing.push(`${path.replace("Lists/", "")} (${gaps.join(", ")})`);
  }
  if (missing.length) throw new Error(`The ${what} is missing: ${missing.join("; ")}. Finish the setup in the SOPAI SharePoint app first. Nothing was changed.`);
  return { id, all, found };
}
let policy; // { id, all, found } of the site this page was opened from
const configItems = () => `/sites/${policy.id}/lists/${policy.found[config.settings.list]}/items`;
async function readRow(key) {
  const { keyColumn: k, valueColumn: v } = config.settings;
  const row = (await graphAll(`${configItems()}?$expand=fields($select=${k},${v})&$top=999`)).find((i) => i.fields[k] === key);
  let value = {};
  try { value = JSON.parse(row?.fields[v] || "{}") || {}; } catch { /* damaged row: treat as empty */ }
  return { id: row?.id, value };
}
async function saveProgress(value) {
  const { keyColumn: k, valueColumn: v } = config.settings;
  const { id } = await readRow(PROGRESS_ROW);
  const text = JSON.stringify({ ...value, updatedOn: new Date().toISOString() });
  if (id) await graph("PATCH", `${configItems()}/${id}/fields`, { [v]: text });
  else await graph("POST", configItems(), { fields: { [k]: PROGRESS_ROW, [v]: text } });
}
// The app keeps its JSON files in this library. Created here with the admin's sign-in, so the app needs only "write".
async function addAiLibrary() {
  const name = config.aiLibrary;
  const all = await graphAll(`/sites/${policy.id}/lists?$select=id,displayName,webUrl&$top=500`);
  const has = all.some((l) => squash(l.displayName) === squash(name) ||
    squash(decodeURIComponent(new URL(l.webUrl).pathname).split("/").pop()) === squash(name));
  if (!has) await graph("POST", `/sites/${policy.id}/lists`, { displayName: name, list: { template: "documentLibrary" } });
}

function notify(status, message) {
  // No key or token here: SPFx reads its own Policy Configuration list again.
  window.opener?.postMessage({ type: "installer-result", status, version: config.templateVersion, message }, new URL(siteUrl).origin);
}

// ---------- sign in ----------
$("signin").addEventListener("click", async () => {
  const button = $("signin");
  button.disabled = true;
  button.textContent = "Checking your account and this site";
  say("");
  try {
    const result = await msal.loginPopup({ scopes: config.graphScopes, extraScopesToConsent: ARM_SCOPES, prompt: "select_account" });
    if (result.account.tenantId !== tenantId) throw new Error("That account belongs to a different organisation than this SharePoint site.");
    msal.setActiveAccount(result.account);
    const roles = await graphAll("/me/memberOf/microsoft.graph.directoryRole?$select=roleTemplateId");
    if (!roles.some((r) => r.roleTemplateId === ADMIN_ROLE)) throw new Error("Only a Global Administrator can run this setup. If your role must be activated first, activate it and sign in again. Nothing was changed.");
    policy = await openSite(siteUrl, config.lists, "SharePoint site");
    await loadSubscriptions();
    await offerResume();
    show("step-choose");
  } catch (e) {
    say(signInProblem(e), "bad");
    button.disabled = false;
    button.textContent = "Sign in with Microsoft";
  }
});
function signInProblem(e) {
  if (e.errorCode === "user_cancelled") return "The sign-in window was closed. Try again.";
  if (/popup_window_error|empty_window_error/.test(e.errorCode || "")) return "The browser blocked the sign-in window. Allow pop-ups for this page and try again.";
  if (/AADSTS(65001|65004|90094|90095)|consent/i.test(e.message)) return "Your organisation has not approved \u201CContract AI Installer\u201D. A Global Administrator must accept it in the sign-in window.";
  return e.message;
}

// ---------- choices ----------
let subscriptions = [];
let models = new Map();
async function loadSubscriptions() {
  subscriptions = (await arm("GET", "/subscriptions?api-version=2022-12-01")).value.filter((s) => s.state === "Enabled");
  if (!subscriptions.length) throw new Error("This account has no active Azure subscription. You must be Owner of a paid subscription.");
  $("subscription").replaceChildren();
  subscriptions.forEach((s) => option($("subscription"), s.subscriptionId, s.displayName));
  await loadRegions();
}
let loading = 0; // only the newest request may fill the form
async function loadRegions() {
  const turn = ++loading;
  const sub = $("subscription").value;
  $("install").disabled = true;
  const [locations, flex] = await Promise.all([
    arm("GET", `/subscriptions/${sub}/locations?api-version=2022-12-01`),
    arm("GET", `/subscriptions/${sub}/providers/Microsoft.Web/geoRegions?sku=FlexConsumption&api-version=2024-04-01`),
  ]);
  if (turn !== loading) return;
  const usable = new Set(flex.value.map((r) => r.name));
  $("region").replaceChildren();
  locations.value.filter((l) => l.metadata?.regionType === "Physical" && usable.has(l.displayName))
    .sort((a, b) => a.displayName.localeCompare(b.displayName)).forEach((l) => option($("region"), l.name, l.displayName));
  if ([...$("region").options].some((o) => o.value === "eastus2")) $("region").value = "eastus2";
  await loadModels();
}
async function loadModels() {
  const turn = ++loading;
  $("install").disabled = true;
  $("model").replaceChildren();
  option($("model"), "", "Checking available models");
  const base = `/subscriptions/${$("subscription").value}/providers/Microsoft.CognitiveServices/locations/${$("region").value}`;
  let offered = [], usage = [];
  try {
    [offered, usage] = (await Promise.all([arm("GET", `${base}/models?api-version=2024-10-01`), arm("GET", `${base}/usages?api-version=2024-10-01`)])).map((r) => r.value);
  } catch (e) { if (e.status !== 400 && e.status !== 404) throw e; /* no Azure OpenAI in this region */ }
  if (turn !== loading) return;
  const free = new Map(usage.map((u) => [u.name.value, u.limit - u.currentValue]));
  models = new Map();
  for (const { kind, model: m } of offered) {
    if (kind !== "OpenAI" || m.capabilities?.chatCompletion !== "true" || m.lifecycleStatus !== "GenerallyAvailable") continue;
    if (!m.skus?.some((s) => s.name === "GlobalStandard") || /audio|realtime|router/i.test(m.name)) continue;
    const quota = Math.floor(free.get(`OpenAI.GlobalStandard.${m.name}`) || 0);
    if (quota >= 10) models.set(`${m.name}|${m.version}`, { name: m.name, version: m.version, capacity: Math.min(quota, MODEL_CAPACITY) });
  }
  $("model").replaceChildren();
  [...models].sort(([, a], [, b]) => (b.name === RECOMMENDED) - (a.name === RECOMMENDED) || a.name.localeCompare(b.name))
    .forEach(([id, m]) => option($("model"), id, `${m.name}${m.name === RECOMMENDED ? " (recommended)" : ` (${m.version})`}`));
  if (!models.size) option($("model"), "", "None available here. Choose another region.");
  $("install").disabled = !models.size;
}
const onChange = (load) => () => { say(""); load().catch((e) => say(e.message, "bad")); };
$("subscription").addEventListener("change", onChange(loadRegions));
$("region").addEventListener("change", onChange(loadModels));
const groupName = () => `rg-${$("name").value.trim()}`;
const showGroup = () => { $("group").textContent = groupName(); };
$("name").addEventListener("input", showGroup);
showGroup();

// People who are not admins may be able to edit the list, so a saved install is offered only in the exact expected shape.
let saved = null;
async function offerResume() {
  const v = (await readRow(PROGRESS_ROW)).value;
  if (v.stage !== "running" || !subscriptions.some((s) => same(s.subscriptionId, v.subscriptionId))) return;
  if (!/^rg-[a-z0-9]{3,12}$/.test(v.resourceGroup || "") || !DEPLOYMENT.test(v.deploymentName || "")) return;
  saved = { sub: v.subscriptionId, rg: v.resourceGroup, name: v.deploymentName };
  $("resume-group").textContent = saved.rg;
  $("resume-box").hidden = false;
}
$("resume").addEventListener("click", () => run(saved));
$("form").addEventListener("submit", (e) => {
  e.preventDefault();
  if (!/^[a-z0-9]{3,12}$/.test($("name").value.trim())) { say("The short name must be 3 to 12 lowercase letters or digits.", "bad"); $("name").focus(); return; }
  const proc = $("procedure").value.trim().replace(/\/+$/, "");
  if (proc && (!SITE.test(proc) || new URL(proc).host !== new URL(siteUrl).host)) {
    say("The procedure site must be a site in this organisation's SharePoint, like https://contoso.sharepoint.com/sites/Name, or empty.", "bad");
    $("procedure").focus();
    return;
  }
  run(null);
});

// "HH:MM" in the admin's time zone -> NCRONTAB in UTC ("0 mm HH * * *"), which the Function App uses.
function toUtcCron(hhmm) {
  const [h, m] = (/^\d{2}:\d{2}$/.test(hhmm) ? hhmm : "02:00").split(":").map(Number);
  const d = new Date();
  d.setHours(h, m, 0, 0);
  return `0 ${d.getUTCMinutes()} ${d.getUTCHours()} * * *`;
}

// ---------- install ----------
const STAGES = ["Prepare the subscription", "Create the Azure resources", "Give the app access to this site", "Install the app", "Test the app and save its settings"];
let current;
function next() {
  const items = [...$("stages").children];
  if (current !== undefined) mark(items[current], "ok", "Done");
  current = current === undefined ? 0 : current + 1;
  if (items[current]) mark(items[current], "run", "Working");
}
function mark(li, kind, text) { li.className = kind; li.lastChild.textContent = text; }

async function run(resume) {
  say("");
  show("step-progress");
  current = undefined;
  $("stages").replaceChildren(...STAGES.map((text) => {
    const li = document.createElement("li"), name = document.createElement("span"), state = document.createElement("span");
    name.textContent = text; state.className = "state"; li.append(name, state);
    return li;
  }));
  $("progress-title").focus();
  let at = resume;
  try {
    next();
    if (!at) at = await startDeployment();
    next();
    const first = await waitFor(at, at.name);
    const outputs = await verify(first, at);
    if (resume) confirmResume(first, outputs, at);
    next();
    const access = await giveAccess(outputs, first);
    await addAiLibrary();
    next();
    await installCode(at, first);
    next();
    await waitUntilReady(outputs);
    await removeOldRoles(access);
    await saveProgress({ ...record(at), stage: "done" });
    next();
    $("progress-title").textContent = "Connected";
    $("progress-note").textContent = "SOPAI is ready on this site. You can close this window.";
    notify("done", "Connected");
  } catch (e) {
    const li = $("stages").children[current];
    if (li) mark(li, "bad", "Stopped");
    $("progress-title").textContent = "Setup did not finish";
    $("progress-note").textContent = "To try again, open Azure setup from the SharePoint app.";
    const text = explain(e.message);
    say(text, "bad");
    // A failed deployment cannot be continued, so do not offer it next time.
    if (at && e.final) await saveProgress({ ...record(at), stage: "failed" }).catch(() => {});
    notify("failed", text);
  }
}
const record = (at) => ({ subscriptionId: at.sub, resourceGroup: at.rg, deploymentName: at.name, templateVersion: config.templateVersion });
const deploymentPath = (at, name) => `/subscriptions/${at.sub}/resourcegroups/${at.rg}/providers/Microsoft.Resources/deployments/${name}`;
const deploymentBody = (parameters) => ({ properties: { mode: "Incremental", templateLink: { uri: config.templateUrl }, parameters } });

async function startDeployment() {
  const sub = $("subscription").value, model = models.get($("model").value), region = $("region").value, rg = groupName();
  const procedureSiteUrl = $("procedure").value.trim().replace(/\/+$/, "");
  const rights = (await arm("GET", `/subscriptions/${sub}/providers/Microsoft.Authorization/permissions?api-version=2022-04-01`)).value;
  if (!rights.some((r) => r.actions.includes("*") && !r.notActions.some((n) => /^Microsoft\.Authorization\//i.test(n))))
    throw new Error("You must be Owner of the chosen Azure subscription. Nothing was changed.");
  if (procedureSiteUrl && !same(procedureSiteUrl, siteUrl)) await openSite(procedureSiteUrl, config.procedureLists, "procedure site");
  for (const ns of config.providers) {
    const path = `/subscriptions/${sub}/providers/${ns}`;
    let state = (await arm("GET", `${path}?api-version=2021-04-01`)).registrationState;
    if (state !== "Registered") await arm("POST", `${path}/register?api-version=2021-04-01`);
    for (let i = 0; state !== "Registered"; i++) {
      if (i === 60) throw new Error(`Azure is still switching on ${ns} in this subscription. Try again in 10 minutes.`);
      await sleep(5000);
      state = (await arm("GET", `${path}?api-version=2021-04-01`)).registrationState;
    }
  }
  await arm("PUT", `/subscriptions/${sub}/resourcegroups/${rg}?api-version=2021-04-01`, { location: region });
  const at = { sub, rg, name: `sopai-${new Date().toISOString().replace(/\D/g, "").slice(0, 14)}` };
  const values = { appName: rg.slice(3), modelName: model.name, modelVersion: model.version, modelCapacity: model.capacity,
                   policySiteUrl: siteUrl, procedureSiteUrl, nightlySchedule: toUtcCron($("time").value), installCode: false };
  const body = deploymentBody(Object.fromEntries(Object.entries(values).map(([k, value]) => [k, { value }])));
  await arm("POST", `${deploymentPath(at, at.name)}/validate?${DEPLOY_API}`, body);
  await saveProgress({ ...record(at), stage: "running" });
  await arm("PUT", `${deploymentPath(at, at.name)}?${DEPLOY_API}`, body);
  return at;
}

async function waitFor(at, name) {
  const path = deploymentPath(at, name);
  for (;;) {
    let d;
    try { d = await arm("GET", `${path}?${DEPLOY_API}`); }
    catch (e) { throw e.status === 404 ? Object.assign(new Error("The earlier install no longer exists in Azure. Start a new one."), { final: true }) : e; }
    const state = d.properties.provisioningState;
    if (state === "Succeeded") return d;
    if (state === "Failed" || state === "Canceled") {
      const steps = (await arm("GET", `${path}/operations?${DEPLOY_API}`)).value.filter((o) => o.properties.provisioningState === "Failed")
        .map((o) => `${o.properties.targetResource?.resourceName || "A step"}: ${errorText(o.properties.statusMessage?.error) || "failed"}`);
      throw Object.assign(new Error(steps.join(" ") || "Azure stopped the install."), { final: true });
    }
    await sleep(10000);
  }
}

// Before giving access: this must be our template, for this site, and the identity must be the one of its Function App.
async function verify(d, at) {
  const refuse = (why) => { throw Object.assign(new Error(`This install was not accepted: ${why}. No access was given.`), { final: true }); };
  const given = (name) => d.properties.parameters?.[name]?.value;
  if (d.properties.templateLink?.uri !== config.templateUrl) refuse("it was made with a different version of this setup");
  if (!same(given("policySiteUrl"), siteUrl)) refuse("it belongs to another SharePoint site");
  const proc = given("procedureSiteUrl");
  if (proc && (!SITE.test(proc) || new URL(proc).host !== new URL(siteUrl).host)) refuse("its procedure site is outside this organisation's SharePoint");
  if (given("packageUri") !== undefined && given("packageUri") !== packageUrl) refuse("it uses different app code");
  const outputs = Object.fromEntries(Object.entries(d.properties.outputs || {}).map(([k, v]) => [k, v.value]));
  const group = `/subscriptions/${at.sub}/resourceGroups/${at.rg}/providers/Microsoft.Web/sites/`.toLowerCase();
  if (!String(outputs.functionAppResourceId).toLowerCase().startsWith(group)) refuse("its app is in another resource group");
  const app = await arm("GET", `${outputs.functionAppResourceId}?api-version=2024-04-01`);
  if (app.name !== outputs.functionAppName || app.identity?.principalId !== outputs.grantTo) refuse("its identity does not belong to its app");
  if (!same(outputs.setupCheckUrl, `https://${app.properties.defaultHostName}/api/setup/check`)) refuse("its address does not belong to its app");
  return outputs;
}

// A saved install comes from a list other people may edit: the admin approves exactly which app gets which access.
function confirmResume(first, outputs, at) {
  const proc = first.properties.parameters?.procedureSiteUrl?.value;
  const sites = [`${siteUrl} (${config.siteRole})`, ...(proc && !same(proc, siteUrl) ? [`${proc} (${config.procedureSiteRole})`] : [])];
  const sub = subscriptions.find((s) => same(s.subscriptionId, at.sub))?.displayName || at.sub;
  if (!window.confirm(`Give the app ${outputs.functionAppName} (subscription ${sub}, resource group ${at.rg}) access to:\n${sites.join("\n")}\n\nOnly continue if you started this install.`))
    throw new Error("Stopped. No access was given.");
}

// Sites.Selected alone opens nothing; the site permissions add this site (write) and the procedure site (read).
async function giveAccess(outputs, first) {
  let identity;
  for (let i = 1; !identity; i++) { // a new identity takes a moment to appear in Entra ID
    try { identity = await graph("GET", `/servicePrincipals/${outputs.grantTo}?$select=id,appId,displayName,servicePrincipalType`); }
    catch (e) { if (e.status !== 404 || i === 12) throw e; await sleep(10000); }
  }
  if (identity.servicePrincipalType !== "ManagedIdentity") throw new Error("The app's identity is not a managed identity. No access was given.");
  const graphApp = await graph("GET", `/servicePrincipals(appId='${GRAPH_APP_ID}')?$select=id,appRoles`);
  const roleId = (name) => graphApp.appRoles.find((r) => r.value === name && r.allowedMemberTypes.includes("Application"))?.id;
  const assignments = `/servicePrincipals/${identity.id}/appRoleAssignments`;
  const role = roleId(config.appRole);
  const hasRole = async () => (await graphAll(assignments)).some((a) => a.appRoleId === role && a.resourceId === graphApp.id);
  if (!(await hasRole())) {
    await graph("POST", assignments, { principalId: identity.id, resourceId: graphApp.id, appRoleId: role });
    for (let i = 1; !(await hasRole()); i++) { if (i === 12) throw new Error("Microsoft has not applied the permission yet. Open Azure setup again in 10 minutes."); await sleep(5000); }
  }
  const sites = [{ id: policy.id, role: config.siteRole }];
  const proc = first.properties.parameters?.procedureSiteUrl?.value;
  if (proc && !same(proc, siteUrl)) {
    const u = new URL(proc);
    sites.push({ id: (await graph("GET", `/sites/${u.host}:${u.pathname}?$select=id`)).id, role: config.procedureSiteRole });
  }
  const rank = (r) => ["read", "write", "manage", "fullcontrol", "owner"].indexOf(r);
  for (const site of sites) {
    const permissions = `/sites/${site.id}/permissions`;
    const mine = (await graphAll(permissions)).find((p) =>
      [...(p.grantedToIdentitiesV2 || []), ...(p.grantedToIdentities || [])].some((x) => x.application?.id === identity.appId));
    if (!mine) await graph("POST", permissions, { roles: [site.role], grantedToIdentities: [{ application: { id: identity.appId, displayName: identity.displayName } }] });
    else if (Math.max(...(mine.roles || []).map(rank)) < rank(site.role)) await graph("PATCH", `${permissions}/${mine.id}`, { roles: [site.role] });
  }
  return { assignments, old: config.removeAppRoles.map(roleId), graphId: graphApp.id };
}

// Same template again, now with the code. New role assignments can need a few minutes, so a failed try is repeated.
async function installCode(at, first) {
  const parameters = Object.fromEntries(KEEP.filter((k) => first.properties.parameters?.[k]).map((k) => [k, { value: first.properties.parameters[k].value }]));
  parameters.installCode = { value: true };
  for (let i = 1; ; i++) {
    const name = `${at.name}-code${i}`;
    try {
      const exists = await arm("GET", `${deploymentPath(at, name)}?${DEPLOY_API}`).catch((e) => { if (e.status !== 404) throw e; });
      if (!exists) await arm("PUT", `${deploymentPath(at, name)}?${DEPLOY_API}`, deploymentBody(parameters));
      await waitFor(at, name);
      return;
    } catch (e) {
      if (!e.final || i === 3) throw e;
      await sleep(60000);
    }
  }
}

// The setup check tests SharePoint and the AI model; the app then saves its own address and key (row azureSetup).
// If the app still reports no SharePoint permission after a while, it is restarted once so it signs in again.
async function waitUntilReady(outputs) {
  let open = "The app has not answered yet.";
  let restarted = false;
  for (let i = 0; i < 40; i++) {
    try {
      const keys = await arm("POST", `${outputs.functionAppResourceId}/host/default/listkeys?api-version=2024-04-01`);
      const res = await fetch(outputs.setupCheckUrl, { headers: { "x-functions-key": keys.functionKeys.default } });
      const check = await res.json();
      open = check.checks.filter((c) => !c.ok && !c.optional).map((c) => `${c.name}: ${c.detail}`).join(" ");
      if (check.ready) {
        const setup = (await readRow("azureSetup")).value;
        if (setup.stage === "done" && setup.functionAppName === outputs.functionAppName) return;
        open = setup.functionAppName && setup.functionAppName !== outputs.functionAppName
          ? "Another install is connected to this site." : "The app is saving its settings.";
      } else if (!restarted && i >= 10 && /permission/i.test(open)) {
        restarted = true;
        await arm("POST", `${outputs.functionAppResourceId}/restart?api-version=2024-04-01`);
      }
    } catch { /* still starting */ }
    await sleep(30000);
  }
  throw new Error(`Everything is installed, but the app is not ready yet. ${open} Open Azure setup again in 10 minutes to continue.`);
}

// Earlier versions had access to every site. Taken away only once the app works with this one.
async function removeOldRoles({ assignments, old, graphId }) {
  for (const a of await graphAll(assignments))
    if (a.resourceId === graphId && old.includes(a.appRoleId)) await graph("DELETE", `${assignments}/${a.id}`);
}
