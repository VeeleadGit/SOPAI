# SOPAI – Policy & Procedure AI for SharePoint

AI assistants for a SharePoint policy and procedure app, running in your own Azure subscription:

- **Employee AI** – answers employee questions from published policies and procedures, with citations.
- **Management AI** – checks a new policy request against existing documents (all versions) for duplicates.
- **Procedure AI** – gives technicians the approved steps, safety checks and tools for a machine fault.

Built on Azure Functions (Python 3.12, Flex Consumption), Azure OpenAI and Microsoft Graph. No vector database:
each document becomes one JSON file (full current version + change notes of older versions).

## Install

The **Azure setup** button in the SOPAI SharePoint web part opens the setup page
(`https://veeleadgit.github.io/SOPAI/installer/?site=<site address>&tenant=<tenant ID>`). A **Global Administrator**
who is **Owner of a paid Azure subscription** signs in, chooses subscription, region and model, and clicks
**Install**. The page creates the Azure resources, gives the app access to that one SharePoint site, installs the app
and waits until it has tested SharePoint and the AI model. The app then saves its address and key in the site's
**Policy Configuration** list (row `azureSetup`, stage `done`). No command or script. Full guide:
[docs/TEMPLATE.md](docs/TEMPLATE.md).

## For the SPFx team

- [docs/spfx-requirements.md](docs/spfx-requirements.md) – SharePoint lists, columns and rules the AI needs, and what the SPFx app must provide.
- [docs/api.md](docs/api.md) – request/response formats for all endpoints.
- [docs/SPFX-DEPLOY-HANDOVER.md](docs/SPFX-DEPLOY-HANDOVER.md) – the "Azure setup" button: pop-up code, the setup page, and the rows the app saves in Policy Configuration.

## Repository layout

```
src/        Azure Functions code (function_app.py, bots.py, procedure_bot.py, processing.py, extract.py, core.py)
infra/      Bicep template (Azure resources only), compiled azuredeploy.json, release.json
installer/  the setup page (GitHub Pages), opened by the SPFx "Azure setup" button
scripts/    template.js: set version, rebuild, print the setup page address
tests/      browser test of the setup page (simulated Azure and Graph), app access tests
.github/    release workflow: builds app.zip and publishes the setup page on a v* tag
docs/       SPFx handover and requirements, API, customer guide, test report
```

## Settings the function reads (set by the template)

| Setting | Meaning |
|---|---|
| `SP_HOST`, `SP_SITE_PATH` | Policy site, e.g. `contoso.sharepoint.com`, `/sites/Policies` |
| `PI_HOST`, `PI_SITE_PATH` | Procedure site (empty = Procedure AI off) |
| `AI_LIBRARY` | Library for processed JSON (`AI-Processed`, created automatically) |
| `AOAI_ENDPOINT`, `AOAI_DEPLOYMENT` | Azure OpenAI endpoint and model deployment |
| `NIGHTLY_SCHEDULE` | Nightly refresh (NCRONTAB, UTC) |
| Optional: `POLICY_LIBRARY`, `PROCEDURE_LIBRARY`, `DEPARTMENTS_LIST`, `CATEGORIES_LIST`, `PI_PROCEDURES_LIST`, `PI_STEPS_LIST` | Override list names |
| Optional: `GRAPH_TENANT`, `GRAPH_CLIENT_ID`, `GRAPH_SECRET` | App-registration sign-in instead of the managed identity |

Never commit keys or `local.settings.json`.
