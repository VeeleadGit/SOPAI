# infra (planned)

The one-click template will live here:

- `main.bicep` – all Azure resources, settings and permissions
- `azuredeploy.json` – compiled from `main.bicep`; the file the Deploy to Azure button opens
- `createUiDefinition.json` – the deploy form (region-aware model list, SharePoint site fields)

See [../docs/template-plan.html](../docs/template-plan.html) for what it will create and the steps a customer follows.
