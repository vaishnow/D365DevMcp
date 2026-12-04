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

**Multiple environments:** instead of `DATAVERSE_URL`, set `DATAVERSE_ENVIRONMENTS=dev=https://dev.crm.dynamics.com;qa=https://qa.crm.dynamics.com`. The first entry is the default; `d365_use_environment` switches. Each MCP client session runs its own server process, so the choice is per session. Auth and write-safety variables apply to every environment, and one interactive sign-in (token cache) covers all environments in the tenant. `DATAVERSE_CONNECTION_STRING` stays single-environment.

## Build and run

```
dotnet build
dotnet run
```

The server communicates over stdio (JSON-RPC on stdout); all logs go to stderr.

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

For distribution, run `dotnet publish` and point `command` at the built executable instead of using `dotnet run`.

## Tools

| Tool | Purpose | Key parameters |
| --- | --- | --- |
| `d365_whoami` | Confirm signed-in user, environment, and write-guard status | — |
| `d365_list_environments` | List configured environments and which is active for this session | - |
| `d365_use_environment` | Switch this session to another configured environment | `name` |
| `d365_list_tables` | List tables (entities) | `filter?` |
| `d365_get_table` | Get one table with its columns | `logicalName` |
| `d365_create_column` | Add a column (String/Integer/Boolean/DateTime/Decimal/Money) | `tableLogicalName`, `schemaName`, `displayName`, `columnType`, `description?`, `maxLength?`, `required?`, `solution?` |
| `d365_create_global_optionset` | Create a global choice with initial options | `name`, `displayName`, `options`, `description?`, `solution?` |
| `d365_add_optionset_value` | Add one option to an existing global choice | `optionSetName`, `label`, `value?`, `description?`, `solution?` |
| `d365_get_optionset` | Read a global choice and its options | `name` |
| `d365_fetchxml` | Run a FetchXML query (paged) | `fetchXml`, `maxRows?`, `page?` |
| `d365_get_record` | Retrieve one record by id | `table`, `id`, `columns?` |
| `d365_create_record` | Create a record from JSON values | `table`, `valuesJson` |
| `d365_update_record` | Update a record by id | `table`, `id`, `valuesJson` |
| `d365_delete_record` | Delete a record by id | `table`, `id` |
| `d365_list_solutions` | List visible solutions | `unmanagedOnly?` |
| `d365_export_solution` | Export a solution .zip to the export dir | `uniqueName`, `fileName?`, `managed?` |
| `d365_publish` | Publish specific tables (preferred) | `tables` |
| `d365_publish_all` | Publish all customizations (fallback) | — |
| `d365_retrieve_full_ribbon` | Write the full merged ribbon XML (entity/application) to disk | `entityName?`, `scope?`, `locationFilter?` |

Notes: `d365_fetchxml` caps results at 50 rows unless the query sets its own `count`/`top`; pass `page` while `moreRecords` is true. `d365_export_solution` writes only inside `DATAVERSE_EXPORT_DIR` (default: `%LOCALAPPDATA%\d365-developers-mcp\exports`). Read results include a `label` next to the raw value for option sets, lookups, money, dates, and booleans (from Dataverse formatted values). `d365_retrieve_full_ribbon` writes pretty-printed ribbon XML under `./instance/<entity>/` or `./instance/application/` and returns only paths + summary counts.

## Write safety

Mutating tools (`d365_create_column`, `d365_create_record`, `d365_update_record`, `d365_delete_record`, `d365_publish`, `d365_publish_all`) are gated. Reads and `d365_export_solution` are never blocked. Run `d365_whoami` to see the current status.

| Variable | Effect |
| --- | --- |
| `DATAVERSE_READONLY` | Truthy (`1`/`true`/`yes`/`on`) blocks every mutating tool. |
| `DATAVERSE_PRODUCTION` | Forces the environment's production flag (`true`/`false`). When unset, production is inferred by the URL-host heuristic (if enabled). |
| `DATAVERSE_PROD_HEURISTIC` | Toggles the URL-host heuristic. On by default; set falsy (`0`/`false`/`no`/`off`) to disable. When enabled, any of `dev`/`test`/`uat`/`sandbox`/`qa`/`staging`/`demo`/`trial`/`preview` in the host ⇒ non-production, otherwise production. With it disabled and no explicit `DATAVERSE_PRODUCTION`, the environment is treated as production (fail safe). An unknown URL is always treated as production. |
| `DATAVERSE_ALLOW_PROD_WRITES` | Truthy allows mutating tools to run against a production environment. Without it, writes to production are blocked. |

Dataverse exposes no production/sandbox marker on the Organization service, so the type is inferred unless you set `DATAVERSE_PRODUCTION`. Pass `solution` to `d365_create_column` to also add the new column to a specific unmanaged solution; otherwise it lands only in the Default solution.

## Limitations

- **Writes are typed via table metadata.** Lookups take `{"logicalName":"account","id":"<guid>"}` (a bare GUID works for single-target lookups); option sets take the numeric value. Exotic column types (file, image, party list) throw a clear error.
- **Queries are FetchXML-based.** There is no OData query wrapper. FetchXML covers filters, joins, ordering, and aggregates.
- **`d365_create_column` covers six column types.** Creating tables and relationships is not included yet.
- **Global option sets: create, add option, and read are supported.** Renaming the choice and editing/removing/reordering options are not included yet; local (column-level) choices are not covered by these tools.
