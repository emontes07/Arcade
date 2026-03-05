# SharePoint Provisioning (Adoption Arcade)

This folder provisions SharePoint lists/libraries for Adoption Arcade using **CLI for Microsoft 365** (`m365`).

## What it creates

From [`schema.json`](./schema.json):

- Lists
  - `Prompts`
  - `Agents`
  - `UseCases`
  - `UseCaseComments`
  - `AdminSettings` (with seeded keys)
- Library
  - `Attachments`

> Folder strategy for attachments is `/Prompts/<PromptId>/`, `/Agents/<AgentId>/`, `/UseCases/<UseCaseId>/`.  
> The library is created now; folders can be created at upload time in runtime milestone.

## Prerequisites

1. Install CLI for Microsoft 365:
   - https://pnp.github.io/cli-microsoft365/
2. Login:
   - `m365 login`
3. Have a target SharePoint site URL, for example:
   - `https://contoso.sharepoint.com/sites/AdoptionArcade`

## Validation before provisioning

```bash
m365 --version
m365 login
m365 spo web get --url "$SITE_URL"
```

PowerShell equivalent:

```powershell
m365 --version
m365 login
m365 spo web get --url $env:SITE_URL
```

## Run provisioning

### Bash (macOS/Linux)

```bash
export SITE_URL="https://contoso.sharepoint.com/sites/AdoptionArcade"
./infra/sharepoint/provision.sh
```

Or pass URL directly:

```bash
./infra/sharepoint/provision.sh "https://contoso.sharepoint.com/sites/AdoptionArcade"
```

### PowerShell (Windows/macOS)

```powershell
$env:SITE_URL = "https://contoso.sharepoint.com/sites/AdoptionArcade"
./infra/sharepoint/provision.ps1
```

Or pass URL directly:

```powershell
./infra/sharepoint/provision.ps1 -SiteUrl "https://contoso.sharepoint.com/sites/AdoptionArcade"
```

## Schema update / re-run

Provisioning is safe to re-run against the same site. Existing lists/fields print `exists` and are left in place.

```bash
SITE_URL="https://contoso.sharepoint.com/sites/AdoptionArcade" node infra/sharepoint/provision.js
```

PowerShell:

```powershell
$env:SITE_URL = "https://contoso.sharepoint.com/sites/AdoptionArcade"
node infra/sharepoint/provision.js
```

## Idempotency behavior

- If a list/library already exists, script prints `exists` and continues.
- Fields are created at **list scope** (`--listTitle`) and verified by internal name after creation.
- If a field already exists, script prints `exists` and continues.
- A field is only reported as `created` after a follow-up field list confirms it exists.
- `AdminSettings` seed keys are added only if missing.
- If any `m365` command fails, provisioning stops and exits non-zero with stdout/stderr.

## Choice fields

- `App` and `Department` choices come from `schema.json` field XML.
- Re-running provisioning **does not overwrite existing choice sets** automatically.  
  To change existing choices, update the field manually (or implement an explicit update/migration step).

## Outputs

After run:

- `infra/sharepoint/output.json` is generated with:
  - `siteUrl`
  - list names + IDs
  - library names + IDs
  - `timestamp`

A sample is provided at [`output.sample.json`](./output.sample.json).

## Post-run validation

```bash
m365 spo list list --webUrl "$SITE_URL"
```

You should see:

- Prompts
- Agents
- UseCases
- UseCaseComments
- AdminSettings
- Attachments

## Notes

- This milestone provisions schema only. Runtime SharePoint API wiring is intentionally out of scope.
- Ensure you are authenticated to the same tenant where the target site exists.
- If you ran provisioning before v1.2, you may have duplicate columns (for example `Prompt text` vs `PromptText`). Prefer `PromptText`.
- Milestone 3.1 requires `Prompts.IsOfficial` (Boolean). Re-run provisioning to add it if missing.
