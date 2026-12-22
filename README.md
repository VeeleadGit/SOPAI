# SOPAI – Policy & Procedure AI for SharePoint

AI assistants for a SharePoint policy and procedure app, running in your own Azure subscription:

- **Employee AI** – answers employee questions from published policies and procedures, with citations.
- **Management AI** – checks a new policy request against existing documents (all versions) for duplicates.
- **Procedure AI** – gives technicians the approved steps, safety checks and tools for a machine fault.

Built on Azure Functions (Python 3.12, Flex Consumption), Azure OpenAI and Microsoft Graph. No vector database:
each document becomes one JSON file (full current version + change notes of older versions).

## Status

| Part | Status |
|---|---|
| Function code (`src/`) | Working – all three assistants and nightly processing |
| One-click Azure template (`infra/`) | **Planned** – see [docs/template-plan.html](docs/template-plan.html) |
| Deploy to Azure button | Added here when the template is released |

## For the SPFx team

- [docs/spfx-requirements.md](docs/spfx-requirements.md) – SharePoint lists, columns and rules the AI needs, and what the SPFx app must provide.
- [docs/api.md](docs/api.md) – request/response formats for all endpoints.

## Repository layout

```
src/        Azure Functions code (function_app.py, bots.py, procedure_bot.py, processing.py, extract.py, core.py)
infra/      Bicep template + deploy form (planned)
docs/       SPFx requirements, API, template plan
```

## Settings the function reads (filled by the template)

| Setting | Meaning |
|---|---|
| `SP_HOST`, `SP_SITE_PATH` | Policy site, e.g. `contoso.sharepoint.com`, `/sites/Policies` |
| `AI_LIBRARY` | Library for processed JSON (`AI-Processed`) |
| `PI_SITE_PATH`, `PI_STEPS_LIST`, `PI_PROCEDURES_LIST` | Procedure site and lists (optional) |
| `AOAI_ENDPOINT`, `AOAI_DEPLOYMENT` | Azure OpenAI endpoint and model deployment |
| `GRAPH_TENANT`, `GRAPH_CLIENT_ID`, `GRAPH_SECRET` | Current SharePoint sign-in; replaced by managed identity in the template release |

Never commit keys or `local.settings.json`.
