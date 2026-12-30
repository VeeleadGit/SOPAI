// Installer engine (generic). Starter from the azure-oneclick-template skill: see references/installer-page.md.
// Product-specific choices and saved values live in project.js; settings live in installer.config.json.
// Runs only in the admin's browser: tokens never leave it, and nothing here is a secret.
import { PublicClientApplication } from "./vendor/msal-browser.js";
import * as project from "./project.js";

const ARM = "https://management.azure.com";
const GRAPH = "https://graph.microsoft.com/v1.0";
const ARM_SCOPES = ["https://management.azure.com/user_impersonation"];
const GRAPH_APP_ID = "00000003-0000-0000-c000-000000000000";
const ADMIN_ROLES = ["62e90394-69f5-4237-9190-012177145e10", "e8611ab8-c189-46e8-94e1-60213ab1f814"]; // Global Admin, Privileged Role Admin
const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const SITE = /^https:\/\/[a-z0-9-]+\.sharepoint\.com(\/(sites|teams)\/[^/?#]+)?\/?$/i;

const $ = (id) => document.getElementById(id);
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

function say(text, kind = "") { const m = $("message"); m.textContent = text; m.className = kind; }
function stage(text) {
  const li = document.createElement("li");
  li.textContent = text;
  $("stages").append(li);
  return { ok: (t) => { li.textContent = t || text; li.className = "ok"; }, bad: (t) => { li.textContent = t; li.className = "bad"; } };
}
function option(select, value, label) { const o = document.createElement("option"); o.value = value; o.textContent = label; select.append(o); }

// ---------- start-up checks ----------
if (window.top !== window.self) throw new Error("The installer cannot run inside a frame.");
const q = new URLSearchParams(location.search);
const siteUrl = (q.get("site") || "").replace(/\/$/, "");
const tenantId = q.get("tenant") || "";
if (!SITE.test(siteUrl) || !GUID.test(tenantId)) {
  say("Open this page from the Azure setup button in the SharePoint app.", "bad");
  $("step-signin").hidden = true;
  throw new Error("Missing or invalid site / tenant.");
}
const siteOrigin = new URL(siteUrl).origin;
const config = await (await fetch("./installer.config.json", { cache: "no-store" })).json();
if (!GUID.test(config.clientId)) {
  say("This installer is not configured yet (no installer app ID). Contact the publisher.", "bad");
  $("step-signin").hidden = true;
  throw new Error("installer.config.json has no clientId.");
}
$("product").textContent = `${config.product}: Azure setup`;
$("site").textContent = `SharePoint site: ${siteUrl} · template ${config.templateVersion}`;

const msal = new PublicClientApplication({
  auth: {
    clientId: config.clientId,
    authority: `https://login.microsoftonline.com/${tenantId}`,
    redirectUri: new URL("redirect.html", location.href).href,
  },
  cache: { cacheLocation: "sessionStorage" },
});
await msal.initialize();

// ---------- HTTP helpers ----------
async function token(scopes) {
  const account = msal.getActiveAccount();
  try { return (await msal.acquireTokenSilent({ account, scopes })).accessToken; }
  catch { return (await msal.acquireTokenPopup({ account, scopes })).accessToken; }
}
async function call(base, scopes, method, path, body, headers = {}) {
  const res = await fetch(base + path, {
    method,
    headers: { Authorization: `Bearer ${await token(scopes)}`, ...(body ? { "Content-Type": "application/json" } : {}), ...headers },
    body: body ? JSON.stringify(body) : undefined,
  });
  const text = await res.text();
  let data = null;
  try { data = text ? JSON.parse(text) : null; } catch { data = { raw: text }; }
  if (!res.ok) {
    const e = new Error(data?.error?.message || `${method} ${path}: HTTP ${res.status}`);
    e.status = res.status; e.code = data?.error?.code; e.details = data?.error?.details;
    throw e;
  }
  return data;
}
const arm = (method, path, body) => call(ARM, ARM_SCOPES, method, path, body);
const graph = (method, path, body, headers) => call(GRAPH, config.graphScopes, method, path, body, headers);
async function retry(fn, times, waitMs) {
  for (let i = 1; ; i++) {
    try { return await fn(); } catch (e) { if (i >= times) throw e; await sleep(waitMs); }
  }
}

// ---------- SharePoint site and the SPFx settings row ----------
const siteIds = new Map();
async function getSiteId(url = siteUrl) {
  if (siteIds.has(url)) return siteIds.get(url);
  const u = new URL(url);
  const path = u.pathname.replace(/\/$/, "");
  const id = (await graph("GET", path ? `/sites/${u.host}:${path}?$select=id` : `/sites/${u.host}?$select=id`)).id;
  siteIds.set(url, id);
  return id;
}
async function readSettings() {
  const s = config.settings;
  const sid = await getSiteId();
  const items = await graph("GET",
    `/sites/${sid}/lists/${encodeURIComponent(s.list)}/items?$expand=fields($select=${s.keyColumn},${s.valueColumn})` +
    `&$filter=fields/${s.keyColumn} eq '${s.key.replace(/'/g, "''")}'&$top=1`,
    null, { Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly" })
    .catch((e) => {
      if (e.status === 404) throw new Error(`The list "${s.list}" is missing on this site. Install or update the ${config.product} SharePoint app first. Nothing was changed.`);
      throw e;
    });
  const item = items.value?.[0];
  let value = {};
  try { value = item ? JSON.parse(item.fields[s.valueColumn] || "{}") : {}; } catch { value = {}; }
  return { itemId: item?.id, value };
}
async function saveSettings(patch) {
  const s = config.settings;
  const sid = await getSiteId();
  const { itemId, value } = await readSettings();
  const next = JSON.stringify({ ...value, ...patch, updatedOn: new Date().toISOString() });
  const base = `/sites/${sid}/lists/${encodeURIComponent(s.list)}/items`;
  if (itemId) await graph("PATCH", `${base}/${itemId}/fields`, { [s.valueColumn]: next });
  else await graph("POST", base, { fields: { [s.keyColumn]: s.key, [s.valueColumn]: next } });
}

function notify(status, message) {
  // Never put keys or tokens in the message: SPFx re-reads its settings list.
  window.opener?.postMessage({ type: "installer-result", status, version: config.templateVersion, message }, siteOrigin);
}

// ---------- sign in ----------
$("signin").addEventListener("click", async () => {
  try {
    $("signin").disabled = true;
    const r = await msal.loginPopup({ scopes: config.graphScopes, extraScopesToConsent: ARM_SCOPES });
    if (r.account.tenantId !== tenantId) throw new Error("You signed in to a different organisation than this SharePoint site.");
    msal.setActiveAccount(r.account);
    const roles = await graph("GET", "/me/memberOf/microsoft.graph.directoryRole?$select=roleTemplateId");
    if (!roles.value.some((x) => ADMIN_ROLES.includes(x.roleTemplateId)))
      throw new Error("Only a Global Administrator (or Privileged Role Administrator) can run this setup. Nothing was changed.");
    await showChoices();
  } catch (e) { say(e.message, "bad"); $("signin").disabled = false; }
});

// ---------- choices ----------
let resumeState = null;
let mySubscriptions = new Set();
// The settings list may be editable by non-admins: accept saved resume values only in the exact expected shape.
function validResume(v) {
  const dep = new RegExp(`^${config.deploymentPrefix.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}\\d{14}$`);
  return v && GUID.test(v.subscriptionId || "") && mySubscriptions.has(v.subscriptionId.toLowerCase()) &&
    /^[-\w.()]{1,90}$/.test(v.resourceGroup || "") && dep.test(v.deploymentName || "");
}
async function showChoices() {
  const subs = (await arm("GET", "/subscriptions?api-version=2022-12-01")).value.filter((s) => s.state === "Enabled");
  mySubscriptions = new Set(subs.map((s) => s.subscriptionId.toLowerCase()));
  if (!subs.length) throw new Error("Your account has no active Azure subscription. You must be Owner of a paid subscription.");
  subs.forEach((s) => option($("subscription"), s.subscriptionId, s.displayName));
  const loadRegions = async () => {
    $("region").replaceChildren();
    const locs = (await arm("GET", `/subscriptions/${$("subscription").value}/locations?api-version=2022-12-01`)).value
      .filter((l) => l.metadata?.regionType === "Physical").sort((a, b) => a.displayName.localeCompare(b.displayName));
    locs.forEach((l) => option($("region"), l.name, l.displayName));
    if (project.defaultRegion) $("region").value = project.defaultRegion;
    await project.renderChoices(ctx(), $("project-choices"));
  };
  $("subscription").addEventListener("change", () => loadRegions().catch((e) => say(e.message, "bad")));
  $("region").addEventListener("change", () => project.renderChoices(ctx(), $("project-choices")).catch((e) => say(e.message, "bad")));
  await loadRegions();

  const saved = (await readSettings()).value;
  if (saved.stage && saved.stage !== "done" && validResume(saved)) {
    resumeState = saved;
    $("resume").hidden = false;
    $("resume").textContent = `Resume the unfinished install (resource group ${saved.resourceGroup})`;
  }
  $("step-signin").hidden = true;
  $("step-choose").hidden = false;
}
function ctx() { return { arm, graph, subscriptionId: $("subscription").value, region: $("region").value, siteUrl, config }; }

$("install").addEventListener("click", () => run(null));
$("resume").addEventListener("click", () => {
  if (window.confirm(`Resume the install in resource group "${resumeState.resourceGroup}" (subscription ${resumeState.subscriptionId})?`)) run(resumeState);
});

// ---------- install ----------
async function run(resume) {
  $("step-choose").hidden = true;
  $("step-progress").hidden = false;
  say("Installing. Keep this window open; if it closes, open Azure setup again to resume.");
  try {
    let sub, rg, name;
    if (resume) {
      ({ subscriptionId: sub, resourceGroup: rg, deploymentName: name } = resume);
    } else {
      const c = ctx();
      const { parameters, resourceGroup } = await project.getParameters(c);
      sub = c.subscriptionId; rg = resourceGroup;
      name = `${config.deploymentPrefix}${new Date().toISOString().replace(/\D/g, "").slice(0, 14)}`;
      const body = { properties: { mode: "Incremental", templateLink: { uri: config.templateUrl }, parameters } };

      let s = stage("Preparing the subscription");
      for (const ns of config.providers) {
        const p = await arm("GET", `/subscriptions/${sub}/providers/${ns}?api-version=2021-04-01`);
        if (p.registrationState === "Registered") continue;
        await arm("POST", `/subscriptions/${sub}/providers/${ns}/register?api-version=2021-04-01`);
        await retry(async () => {
          const r = await arm("GET", `/subscriptions/${sub}/providers/${ns}?api-version=2021-04-01`);
          if (r.registrationState !== "Registered") throw new Error(`${ns} is still registering`);
        }, 30, 10000);
      }
      await arm("PUT", `/subscriptions/${sub}/resourcegroups/${rg}?api-version=2021-04-01`, { location: c.region });
      s.ok();

      s = stage("Checking the template");
      const dep = `/subscriptions/${sub}/resourcegroups/${rg}/providers/Microsoft.Resources/deployments/${name}`;
      await arm("POST", `${dep}/validate?api-version=2024-03-01`, body);
      s.ok();
      await saveSettings({ stage: "deploying", subscriptionId: sub, resourceGroup: rg, deploymentName: name, templateVersion: config.templateVersion });
      await arm("PUT", `${dep}?api-version=2024-03-01`, body);
    }

    // Deployment progress (also the resume point)
    let s = stage("Creating the Azure resources (about 5 to 10 minutes)");
    const dep = `/subscriptions/${sub}/resourcegroups/${rg}/providers/Microsoft.Resources/deployments/${name}`;
    let d;
    for (;;) {
      d = await arm("GET", `${dep}?api-version=2024-03-01`);
      const state = d.properties.provisioningState;
      if (state === "Succeeded") break;
      if (["Failed", "Canceled"].includes(state)) {
        const ops = (await arm("GET", `${dep}/operations?api-version=2024-03-01`)).value
          .filter((o) => o.properties.provisioningState === "Failed")
          .map((o) => `${o.properties.targetResource?.resourceName || "step"}: ${o.properties.statusMessage?.error?.message || "failed"}`);
        throw new Error(project.explainFailure?.(ops) || ops.join(" | ") || "The deployment failed.");
      }
      await sleep(10000);
    }
    const outputs = Object.fromEntries(Object.entries(d.properties.outputs || {}).map(([k, v]) => [k, v.value]));
    await verifyDeployment(d, outputs, sub, rg);
    s.ok();

    // Sites and roles: the product decides (project.siteAccess), default = this site with config.siteRole.
    const params = Object.fromEntries(Object.entries(d.properties.parameters || {}).map(([k, v]) => [k, v.value]));
    const sites = project.siteAccess?.(params, ctx()) || [{ url: siteUrl, role: config.siteRole }];
    if (resume) {
      // Resume details come from a list other site owners can edit: the admin approves exactly what gets access.
      const list = sites.map((x) => `  - ${x.url} (${x.role})`).join("\n");
      if (!window.confirm(`Give the app ${outputs.functionAppName} (resource group ${rg}) access to:\n${list}\n\nOnly continue if you started this install.`))
        throw new Error("Stopped. Nothing was granted.");
    }
    s = stage(sites.length > 1 ? `Giving the app access to these ${sites.length} SharePoint sites only` : "Giving the app access to this SharePoint site only");
    const access = await grantSiteAccess(outputs, sites);
    await saveSettings({ stage: "granted" });
    s.ok();

    s = stage("Reading the API address and key");
    const keys = await arm("POST", `${outputs.functionAppResourceId}/host/default/listkeys?api-version=2024-04-01`);
    const key = keys.functionKeys?.default;
    if (!key) throw new Error("The app has no default function key yet. Run Azure setup again in a few minutes.");
    s.ok();

    s = stage("Waiting for the app to be ready (permissions take 5 to 10 minutes)");
    let check = null;
    for (let i = 0; i < 15; i++) {
      try {
        const r = await fetch(outputs.setupCheckUrl, { headers: { "x-functions-key": key } });
        check = await r.json();
        if (check.ready) break;
      } catch { /* app still starting */ }
      await sleep(60000);
    }
    if (!check?.ready) {
      const open = (check?.checks || []).filter((c) => !c.ok).map((c) => `${c.name}: ${c.detail}`).join(" | ");
      throw new Error(`Installed, but not ready yet. ${open} Open Azure setup again later to finish.`);
    }
    s.ok();

    if (project.afterReady) {
      s = stage("Reading the existing documents (can take a few minutes)");
      const note = await project.afterReady({ outputs, key, ...ctx() });
      s.ok(note ? `Reading the existing documents: ${note}` : undefined);
    }

    s = stage("Saving the settings in SharePoint");
    await saveSettings({ ...(await project.settingsValue(outputs, key, ctx())), stage: "done", templateVersion: config.templateVersion });
    s.ok();

    await removeOldRoles(access);
    say("Connected. You can close this window.", "ok");
    notify("done", "Connected");
  } catch (e) {
    say(e.message, "bad");
    notify("failed", e.message);
  }
}

// Before granting anything: the deployment must be ours, for this site, and the identity must be its Function App's.
async function verifyDeployment(d, outputs, sub, rg) {
  const stop = (why) => { throw new Error(`This deployment cannot be trusted (${why}). Nothing was granted.`); };
  if (d.properties.templateLink?.uri !== config.templateUrl) stop("it was not made from this installer's template");
  const site = d.properties.parameters?.[project.siteParameter || "siteUrl"]?.value;
  if (site !== undefined && String(site).replace(/\/$/, "").toLowerCase() !== siteUrl.toLowerCase()) stop("it is for another SharePoint site");
  // Azure may list the default packageUri too, so compare with the pinned release URL rather than checking presence.
  const repo = config.templateUrl.match(/^https:\/\/raw\.githubusercontent\.com\/([^/]+\/[^/]+)\//)?.[1];
  const pkg = d.properties.parameters?.packageUri?.value;
  if (pkg !== undefined && pkg !== `https://github.com/${repo}/releases/download/${config.templateVersion}/app.zip`) stop("it uses another code package");
  const prefix = `/subscriptions/${sub}/resourceGroups/${rg}/providers/Microsoft.Web/sites/`.toLowerCase();
  if (!String(outputs.functionAppResourceId || "").toLowerCase().startsWith(prefix)) stop("the app is outside its resource group");
  const app = await arm("GET", `${outputs.functionAppResourceId}?api-version=2024-04-01`);
  if (app.name !== outputs.functionAppName || app.identity?.principalId !== outputs.grantTo) stop("the identity does not belong to the app");
}

// ---------- SharePoint access: Sites.Selected + one site permission ----------
const rank = (r) => ["read", "write", "manage", "fullcontrol"].indexOf(r);

async function grantSiteAccess(outputs, sites) {
  const mi = await retry(() => graph("GET", `/servicePrincipals/${outputs.grantTo}?$select=id,appId,displayName,servicePrincipalType`), 6, 20000);
  if (mi.servicePrincipalType !== "ManagedIdentity" || mi.displayName !== outputs.functionAppName)
    throw new Error(`The identity does not belong to ${outputs.functionAppName}. Nothing was changed.`);
  const g = await graph("GET", `/servicePrincipals(appId='${GRAPH_APP_ID}')?$select=id,appRoles`);
  const roleId = (value) => g.appRoles.find((r) => r.value === value && r.allowedMemberTypes.includes("Application"))?.id;
  const have = (await graph("GET", `/servicePrincipals/${mi.id}/appRoleAssignments`)).value;
  for (const value of config.appRoles) {
    const id = roleId(value);
    if (!id) throw new Error(`Microsoft Graph has no app role ${value}.`);
    if (!have.some((a) => a.appRoleId === id && a.resourceId === g.id))
      await graph("POST", `/servicePrincipals/${mi.id}/appRoleAssignments`, { principalId: mi.id, resourceId: g.id, appRoleId: id });
  }
  for (const { url, role } of sites) {
    if (!SITE.test(url)) throw new Error(`Not a SharePoint site address: ${url}`);
    if (new URL(url).host !== new URL(siteUrl).host) throw new Error(`${url} is not in this organisation's SharePoint.`);
    const sid = await getSiteId(url);
    const perms = (await graph("GET", `/sites/${sid}/permissions`)).value;
    const mine = perms.find((p) => [...(p.grantedToIdentitiesV2 || []), ...(p.grantedToIdentities || [])].some((x) => x.application?.id === mi.appId));
    if (!mine) {
      const body = (r) => ({ roles: [r], grantedToIdentities: [{ application: { id: mi.appId, displayName: mi.displayName } }] });
      try { await graph("POST", `/sites/${sid}/permissions`, body(role)); }
      catch (e) {
        // Some tenants accept only read/write when the permission is created: create with write, then raise it.
        if (e.status !== 400 || ["read", "write"].includes(role)) throw e;
        const created = await graph("POST", `/sites/${sid}/permissions`, body("write"));
        await graph("PATCH", `/sites/${sid}/permissions/${created.id}`, { roles: [role] });
      }
    } else if (Math.max(...(mine.roles || []).map(rank)) < rank(role))
      // Only raise, never lower: the same site can be listed twice (policy and procedure site).
      await graph("PATCH", `/sites/${sid}/permissions/${mine.id}`, { roles: [role] });
  }
  return { mi, g, roleId };
}

// Older template versions granted tenant-wide roles. Remove them only after the app is ready with the narrow ones.
async function removeOldRoles({ mi, g, roleId }) {
  const ids = (config.removeAppRoles || []).map(roleId).filter(Boolean);
  const have = (await graph("GET", `/servicePrincipals/${mi.id}/appRoleAssignments`)).value;
  for (const a of have.filter((x) => x.resourceId === g.id && ids.includes(x.appRoleId)))
    await graph("DELETE", `/servicePrincipals/${mi.id}/appRoleAssignments/${a.id}`);
}
