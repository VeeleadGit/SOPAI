# SOPAI – Policy & Procedure AI for SharePoint

AI assistants for a SharePoint policy and procedure app, running in your own Azure subscription:

- **Employee AI** – answers employee questions from published policies and procedures, with citations.
- **Management AI** – checks a new policy request against existing documents (all versions) for duplicates.
- **Procedure AI** – gives technicians the approved steps, safety checks and tools for a machine fault.

Built on Azure Functions (Python 3.12, Flex Consumption), Azure OpenAI and Microsoft Graph. No vector database:
each document becomes one JSON file (full current version + change notes of older versions).

## Install

The **Azure setup** button in the SOPAI SharePoint web part (or the button below) opens the Azure portal form. A
**Global Administrator** who is **Owner of a paid Azure subscription** fills it in and clicks **Create**. When it
finishes, the admin copies **`grantCommand`** from the deployment's Outputs and pastes it once into
[Azure Cloud Shell](https://shell.azure.com): that gives the app its SharePoint permission (Microsoft only allows
Graph permissions from Azure CLI, not from the portal form). About 15 minutes later the app checks every list and
the AI model and saves its address and key in the site's **Policy Configuration** list (row `azureSetup`, stage
`done`).

[![Deploy to Azure](https://aka.ms/deploytoazurebutton)](https://portal.azure.com/#create/Microsoft.Template/uri/https%3A%2F%2Fraw.githubusercontent.com%2FVeeleadGit%2FSOPAI%2Fv1.1.3%2Finfra%2Fazuredeploy.json/createUIDefinitionUri/https%3A%2F%2Fraw.githubusercontent.com%2FVeeleadGit%2FSOPAI%2Fv1.1.3%2Finfra%2FcreateUiDefinition.json)

If the portal asks "Do you trust the authors' code?", choose **Yes**. Full guide: [docs/TEMPLATE.md](docs/TEMPLATE.md).

## For the SPFx team

- [docs/spfx-requirements.md](docs/spfx-requirements.md) – SharePoint lists, columns and rules the AI needs, and what the SPFx app must provide.
- [docs/api.md](docs/api.md) – request/response formats for all endpoints.
- [docs/SPFX-DEPLOY-HANDOVER.md](docs/SPFX-DEPLOY-HANDOVER.md) – the "Azure setup" button: URL, code, and the rows the app saves in Policy Configuration.

## Repository layout

```
src/        Azure Functions code (function_app.py, bots.py, procedure_bot.py, processing.py, extract.py, core.py)
infra/      Bicep template (with the Graph permission), compiled azuredeploy.json, portal form, release.json
scripts/    template.js – set version, rebuild, print the Deploy link
installer/  older installer page (not used since v1.1.0)
.github/    release workflow – builds app.zip on a v* tag
docs/       SPFx requirements, API, template plan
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
