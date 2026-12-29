# D365 Developers MCP

An MCP server that exposes Microsoft Dataverse / Dynamics 365 **developer** operations — metadata, data, and solutions — to MCP clients over stdio.

Built on the official [`ModelContextProtocol`](https://www.nuget.org/packages/ModelContextProtocol) C# SDK and [`Microsoft.PowerPlatform.Dataverse.Client`](https://www.nuget.org/packages/Microsoft.PowerPlatform.Dataverse.Client).

## Prerequisites

- .NET 10 SDK
- A Dataverse environment, plus either an Entra ID app registration bound to a Dataverse application user (for `ClientSecret` / `Certificate`) or a user account (for interactive `OAuth`).

## Configure authentication

Auth is selectable. Provide a full connection string, or set `DATAVERSE_AUTH_TYPE` plus its variables. If `DATAVERSE_CONNECTION_STRING` is set, it takes precedence.

**Option A — connection string** (supports any Dataverse `AuthType`):

```
DATAVERSE_CONNECTION_STRING=AuthType=ClientSecret;Url=https://YOURORG.crm.dynamics.com;ClientId=...;ClientSecret=...;
```

**Option B — discrete variables:**

| `DATAVERSE_AUTH_TYPE` | Required variables |
| --- | --- |
| `ClientSecret` (default) | `DATAVERSE_URL`, `DATAVERSE_CLIENT_ID`, `DATAVERSE_CLIENT_SECRET` |
| `Certificate` | `DATAVERSE_URL`, `DATAVERSE_CLIENT_ID`, `DATAVERSE_CERT_THUMBPRINT` |
| `OAuth` (interactive) | `DATAVERSE_URL`, `DATAVERSE_USERNAME` |

**Multiple environments:** instead of `DATAVERSE_URL`, set `DATAVERSE_ENVIRONMENTS=dev=https://dev.crm.dynamics.com;qa=https://qa.crm.dynamics.com`. The first entry is the default; `d365_use_environment` switches. Each MCP client session runs its own server process, so the choice is per session. Auth and write-safety variables apply to every environment, and one interactive sign-in (token cache) covers all environments in the tenant. All read tools for data, metadata, solutions, ribbons, scripts and plug-ins also take an optional `environment` argument to read another environment without switching the session. `DATAVERSE_CONNECTION_STRING` stays single-environment (setting it together with `DATAVERSE_ENVIRONMENTS` fails at startup).

**Interactive OAuth:** the token cache is looked up by `DATAVERSE_USERNAME`, so pick that account in the browser. Signing in as another account makes every new session prompt again; the server logs a warning and `d365_whoami` shows `oauthUser` next to `configuredUsername`.

## Build and run

```
dotnet build
dotnet test Tests/D365DevMcp.Tests
dotnet run
```

The server communicates over stdio (JSON-RPC on stdout); all logs go to stderr. On connect it sends MCP server instructions naming the configured environments, the default one and whether the session is read-only, so the client knows the scope without an extra call. Configuration errors (unknown name in `DATAVERSE_WRITE_ENVIRONMENTS`, connection string plus environments) stop the server at startup.

## Connect from an MCP client

**VS Code** — copy `mcp.example.json` to `.vscode/mcp.json` and fill in your values.

**Claude Desktop** — add to `claude_desktop_config.json`:

```json
{
  "mcpServers": {
    "d365-developers": {
      "command": "dotnet",
      "args": ["run", "--project", "C:\\path\\to\\d365-developers-mcp"],
      "env": {
        "DATAVERSE_AUTH_TYPE": "ClientSecret",
        "DATAVERSE_URL": "https://YOURORG.crm.dynamics.com",
        "DATAVERSE_CLIENT_ID": "00000000-0000-0000-0000-000000000000",
        "DATAVERSE_CLIENT_SECRET": "your-client-secret"
      }
    }
  }
}
```

For daily use on Windows, run `pwsh -File install.ps1` (PowerShell 7; Windows PowerShell 5.1 may block unsigned scripts) and point `command` at `bin\current\d365-developers-mcp.exe` instead of using `dotnet run`. Each run publishes a new release folder and moves the `bin\current` link to it, so clients never need a config change and running sessions keep their build. Restart the client (or start a new session) to get the new build; `d365_whoami` shows which one is running.

If you run the Microsoft Store / MSIX version of Claude Desktop, tools started inside the app may see a private copy of `%APPDATA%\Claude\claude_desktop_config.json`. Edit the file from Settings > Developer > Edit config or from your own terminal, then check `d365_whoami`.

## Tools

| Tool | Purpose | Key parameters |
| --- | --- | --- |
| `d365_whoami` | Confirm signed-in user, environment, write-guard status and the running server build | - |
| `d365_list_environments` | List configured environments and which is active for this session | - |
| `d365_use_environment` | Switch this session to another configured environment | `name` |
| `d365_list_tables` | List tables (logical name, display name, `isCustom` only when true), capped | `filter?`, `maxRows?`, `environment?` |
| `d365_get_table` | Get one table with its alternate keys and columns, one line each (type, lookup targets, required level, display name). Helper columns are left out and counted. With `relationships=true`: its relationships instead of the columns | `logicalName`, `filter?`, `full?`, `relationships?`, `environment?` |
| `d365_get_column` | Full detail for one column: flags, limits, formula, lookup targets, every option value with labels in all languages (local/global choices, statuscode/statecode); `{exists:false}` if missing. Always reads fresh metadata | `table`, `column`, `environment?` |
| `d365_create_column` | Add a column (String/Integer/Boolean/DateTime/Decimal/Money) | `tableLogicalName`, `schemaName`, `displayName`, `columnType`, `description?`, `maxLength?`, `required?`, `solution?` |
| `d365_create_global_optionset` | Create a global choice with initial options | `name`, `displayName`, `options`, `description?`, `solution?` |
| `d365_add_optionset_value` | Add one option to an existing global choice | `optionSetName`, `label`, `value?`, `description?`, `solution?` |
| `d365_get_optionset` | Read a global choice and its options | `name`, `environment?` |
| `d365_fetchxml` | Run a FetchXML query (paged) | `fetchXml`, `maxRows?`, `page?`, `pagingCookie?`, `environment?`, `full?` |
| `d365_get_record` | Retrieve one record by id | `table`, `id`, `columns?`, `full?`, `environment?` |
| `d365_create_record` | Create a record from JSON values | `table`, `valuesJson` |
| `d365_update_record` | Update a record by id | `table`, `id`, `valuesJson` |
| `d365_delete_record` | Delete a record by id | `table`, `id` |
| `d365_list_solutions` | List visible solutions: unmanaged ones, or all that match `filter` | `filter?`, `unmanagedOnly?`, `environment?` |
| `d365_export_solution` | Export a solution .zip to the export dir | `uniqueName`, `fileName?`, `managed?` |
| `d365_publish` | Publish specific tables (preferred) | `tables` |
| `d365_publish_all` | Publish all customizations (fallback) | — |
| `d365_ribbon` | Which rules show, hide or enable a classic ribbon button, and what it runs. `fullXml=true` writes the full merged ribbon XML to the export dir instead | `entityName?`, `button?`, `scope?`, `locationFilter?`, `fullXml?`, `environment?` |
| `d365_get_web_resource` | Read a text web resource, or only one function of a script (`find`), or compare it with a local file (`compareFile`) | `name`, `find?`, `startLine?`, `maxLines?`, `environment?`, `compareFile?` |
| `d365_plugin_trace_logs` | Recent plug-in trace logs: org trace setting, summary per plug-in/message/table, logs grouped per correlation id | `typeNameContains?`, `entity?`, `message?`, `sinceMinutes?` or `since?`, `errorsOnly?`, `correlationId?`, `top?`, `maxChars?`, `environment?` |
| `d365_list_plugin_steps` | Registered plug-in/webhook steps in execution order, with filtering attributes, images, assembly version and last-modified date (`stepId` matches trace logs and system jobs). With `column`: only the steps that run when that column is updated | `table?`, `message?`, `typeNameContains?`, `includeDisabled?`, `includeSystem?`, `maxRows?`, `environment?`, `column?` |
| `d365_system_jobs` | Failed (and waiting) system jobs: async plug-in steps, classic workflows. Identical failures are grouped: error message and `stepId` once, then regarding record and `correlationId` per job. Recorded even when tracing is Off | `nameContains?`, `entity?`, `sinceMinutes?` or `since?`, `includeWaiting?`, `top?`, `maxChars?`, `environment?` |
| `d365_audit` | Change history of one record, deleted ones included: when, who, action, and old and new value per changed column | `table`, `id`, `column?`, `top?`, `page?`, `maxChars?`, `environment?` |

Notes: results are compact JSON with null fields omitted. `d365_fetchxml` caps results at 50 rows, or 10 when the query asks for all columns (`maxRows` up to 5000) unless the query sets its own `count`/`top`; while `moreRecords` is true, call again with `page + 1` and the returned `pagingCookie`. `d365_export_solution` writes only inside `DATAVERSE_EXPORT_DIR` (default: `%LOCALAPPDATA%\d365-developers-mcp\exports`). Records show `{value, label}` for choices and money, and elsewhere only where the label adds something: a boolean with labels other than Yes/No, a date-only value, a fiscal period. A date without a label is UTC. `id` is the primary key and is not repeated as a column, text over 2000 characters is cut with a marker, and `full=true` turns all of this off. Tools leave out defaults (a plug-in step is enabled and server-only unless it says otherwise) and count what they omit (`managedOmitted`, `helperColumnsOmitted`). `d365_ribbon` lists customised buttons by default (own command, or a standard command with an own rule); `button` searches all buttons by id, because on-screen labels are not in the ribbon XML, and also reports commands whose button was removed. It shows the definitions, not the result for one user or record. A table not requested in the last minutes can take 1-2 minutes while Dataverse builds its ribbon (then about a second), so repeat the call after a client timeout. With `fullXml=true` it writes pretty-printed XML under `<export dir>\ribbon\<environment>\<entity>\` or `...\application\` (replacing the previous files) and returns only full paths + summary counts. `d365_get_web_resource` returns published content; pass a rule's `Library` as `name` and its `FunctionName` as `find`. `compareFile` takes a full local path (no network paths), ignores line endings, byte order mark and blank lines at the end, and returns the deployed text that differs but only the line range of the local file. `since` is an ISO 8601 time, UTC unless it has an offset.

## Write safety

Mutating tools (`d365_create_column`, `d365_create_record`, `d365_update_record`, `d365_delete_record`, `d365_create_global_optionset`, `d365_add_optionset_value`, `d365_publish`, `d365_publish_all`) are gated. Reads and `d365_export_solution` are never blocked. With `DATAVERSE_READONLY` set, the mutating tools are also hidden from the tool list. Run `d365_whoami` (or `d365_list_environments`, which shows `writable` per environment) to see the current status.

Order of checks: `DATAVERSE_READONLY` first; then, if set, `DATAVERSE_WRITE_ENVIRONMENTS` alone decides; otherwise the production guard.

| Variable | Effect |
| --- | --- |
| `DATAVERSE_READONLY` | Truthy (`1`/`true`/`yes`/`on`) blocks every mutating tool and hides it from the tool list. Always wins. |
| `DATAVERSE_WRITE_ENVIRONMENTS` | Comma-separated environment names from `DATAVERSE_ENVIRONMENTS` (e.g. `dev`) that may take writes. When set, every other environment is read-only and the production guard below is skipped. Unknown names are an error. Recommended over the heuristic. |
| `DATAVERSE_PRODUCTION` | Forces the environment's production flag (`true`/`false`). When unset, production is inferred by the URL-host heuristic (if enabled). |
| `DATAVERSE_PROD_HEURISTIC` | Toggles the URL-host heuristic. On by default; set falsy (`0`/`false`/`no`/`off`) to disable. When enabled, the first DNS label is split on `-` and any whole token `dev`/`test`/`uat`/`sandbox`/`sbox`/`qa`/`staging`/`stg`/`demo`/`trial`/`preview` marks it non-production (`dev-crm-contoso` is non-production; `devcontoso` is production). With it disabled and no explicit `DATAVERSE_PRODUCTION`, the environment is treated as production (fail safe). An unknown URL is always treated as production. |
| `DATAVERSE_ALLOW_PROD_WRITES` | Truthy allows mutating tools to run against a production environment. Without it, writes to production are blocked. |
| `DATAVERSE_REQUIRED_PREFIX` | Publisher prefix (e.g. `md`) that new columns and global choices must start with. Unset: any prefix. Adding a value to an existing choice is not checked. |
| `DATAVERSE_REQUIRE_SOLUTION` | Truthy makes `solution` mandatory (and not `Default`) for `d365_create_column`, `d365_create_global_optionset` and `d365_add_optionset_value`. Unset: optional. |

Tool errors reach the client as readable text: the active environment, the Dataverse message and error code, a hint for common codes (missing record/column, privileges, throttling) and the tail of any plug-in trace. No stack traces.

Dataverse exposes no production/sandbox marker on the Organization service, so the type is inferred unless you set `DATAVERSE_PRODUCTION`. Pass `solution` to `d365_create_column` to also add the new column to a specific unmanaged solution; otherwise it lands only in the Default solution (set `DATAVERSE_REQUIRE_SOLUTION` to reject that).

## Limitations

- **Writes are typed via table metadata.** Lookups take `{"logicalName":"account","id":"<guid>"}` (a bare GUID works for single-target lookups); option sets take the numeric value. Exotic column types (file, image, party list) throw a clear error.
- **Queries are FetchXML-based.** There is no OData query wrapper. FetchXML covers filters, joins, ordering, and aggregates.
- **`d365_create_column` covers six column types.** Creating tables and relationships is not included yet.
- **Global option sets: create, add option, and read are supported.** Renaming the choice and editing/removing/reordering options are not included yet. Local (column-level) choices can be read with `d365_get_column` but not changed.
- **Plug-in steps:** `includeSystem=false` keeps registrable stages and drops `Microsoft.*` assemblies and type names, so a few first-party steps with other names can still appear. Steps registered for all tables are included only when `message` or `column` is given. Power Automate flow runs are not covered; failed classic workflows show up in `d365_system_jobs`.
- **Relationships:** `d365_get_table relationships=true` lists custom relationships and counts the built-in ones (`systemOmitted`), which include business links such as contact to account; `filter` or `full=true` includes them. It shows at most 200 per kind and does not show cascade behaviour. `objectTypeCode` of a custom table differs between environments.
- **Audit:** `d365_audit` reads one record and needs the `prvReadRecordAuditHistory` and `prvReadAuditSummary` privileges. For changes across a table, query the `audit` table with `d365_fetchxml`; its `objecttypecode` filter takes the number that the `entity` table lists for the `logicalname`. Dataverse records only audited tables and columns, and deletes entries after a retention period (`retentionDays` is the current setting). The result names the editable columns that are not audited (`columnsNotAudited`), and `total` also counts the auditing on/off events listed in `auditSettingChanges`.
