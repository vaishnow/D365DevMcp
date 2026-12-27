using System.ComponentModel;
using System.Xml.Linq;
using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Messages;
using Microsoft.Xrm.Sdk.Metadata;
using Microsoft.Xrm.Sdk.Query;
using ModelContextProtocol.Server;
using static D365DevMcp.ToolJson;

namespace D365DevMcp.Tools;

[McpServerToolType]
public static class PluginTools
{
    [McpServerTool(Name = "d365_plugin_trace_logs", ReadOnly = true), Description("Read recent plug-in / custom workflow activity trace logs (plugintracelog) to debug 'what happened on save'. Returns the org trace setting (Off/Exception/All), a summary grouped by plug-in type + message + table, and the logs grouped per correlation id (one save/operation chain) ordered by depth. Dataverse keeps trace logs about 24 hours, and they can contain record data. messageblock (the plug-in's own trace text) is only visible to System Administrators. Async failures that wrote no trace are in d365_system_jobs.")]
    public static string PluginTraceLogs(
        [Description("Optional substring of the plug-in type name, e.g. 'Leasing.Offer'.")] string? typeNameContains = null,
        [Description("Optional table logical name the operation ran on, e.g. 'md_offer'.")] string? entity = null,
        [Description("Optional message name, e.g. 'Create', 'Update'.")] string? message = null,
        [Description("How far back to look, in minutes (1-1440). Default 60.")] int sinceMinutes = 60,
        [Description("Only logs that recorded an exception. Default true.")] bool errorsOnly = true,
        [Description("Optional correlation id to fetch one operation chain.")] string? correlationId = null,
        [Description("Maximum logs to return (1-100). Default 20.")] int top = 20,
        [Description("Characters kept per exception (head) and per message block (tail). Default 2000.")] int maxChars = 2000,
        [Description("Optional environment name (see d365_list_environments) to read from instead of the session's active one. Does not switch the session.")] string? environment = null)
    {
        var (_, client) = DataverseConnection.Resolve(environment);
        sinceMinutes = Math.Clamp(sinceMinutes, 1, 1440);
        top = Math.Clamp(top, 1, 100);
        maxChars = Math.Clamp(maxChars, 200, 10000);
        // FetchXML has no last-x-minutes operator; compute the cutoff here.
        var since = DateTime.UtcNow.AddMinutes(-sinceMinutes);

        var filter = new XElement("filter", Condition("createdon", "ge", since.ToString("o")));
        if (!string.IsNullOrWhiteSpace(typeNameContains))
        {
            filter.Add(Condition("typename", "like", $"%{typeNameContains}%"));
        }
        if (!string.IsNullOrWhiteSpace(entity))
        {
            filter.Add(Condition("primaryentity", "eq", entity));
        }
        if (!string.IsNullOrWhiteSpace(message))
        {
            filter.Add(Condition("messagename", "eq", message));
        }
        if (errorsOnly)
        {
            // not-null also matches empty strings (and is slow on this memo column); like '%_%' needs real text.
            filter.Add(Condition("exceptiondetails", "like", "%_%"));
        }
        if (!string.IsNullOrWhiteSpace(correlationId))
        {
            filter.Add(Condition("correlationid", "eq", ParseGuid(correlationId).ToString()));
        }

        var fetch = new XElement("fetch", new XAttribute("top", top),
            new XElement("entity", new XAttribute("name", "plugintracelog"),
                Attributes("typename", "messagename", "primaryentity", "mode", "operationtype", "depth",
                    "performanceexecutionstarttime", "performanceexecutionduration", "correlationid", "requestid",
                    "pluginstepid", "exceptiondetails", "messageblock", "createdon"),
                filter,
                new XElement("order", new XAttribute("attribute", "createdon"), new XAttribute("descending", "true"))));
        var logs = client.RetrieveMultiple(new FetchExpression(fetch.ToString(SaveOptions.DisableFormatting))).Entities;

        var traceSetting = TraceSetting(client);
        // No messageblock on any row: the plug-ins traced nothing, or the caller is not a System Administrator.
        var messageBlockHidden = logs.Count > 0 && logs.All(l => !l.Contains("messageblock"));
        string? hint = null;
        if (logs.Count == 0)
        {
            hint = traceSetting switch
            {
                "Off" => "Plug-in trace logging is Off for this environment, so nothing is recorded. An admin can enable it in System Settings > Customization.",
                "Exception" when !errorsOnly => "Trace setting is 'Exception', so only failing executions are logged.",
                _ => errorsOnly
                    ? $"No exceptions in the last {sinceMinutes} minutes. Try errorsOnly=false or a larger sinceMinutes."
                    : $"No trace logs in the last {sinceMinutes} minutes for this filter."
            };
        }

        var summary = logs
            .GroupBy(l => (type: Str(l, "typename"), msg: Str(l, "messagename"), table: Str(l, "primaryentity")))
            .Select(g => new
            {
                typeName = g.Key.type,
                message = g.Key.msg,
                entity = g.Key.table,
                count = g.Count(),
                firstExceptionLine = g.Select(l => FirstLine(Str(l, "exceptiondetails"))).FirstOrDefault(line => line is not null)
            })
            .OrderByDescending(s => s.count)
            .ToList();

        var chains = logs
            .GroupBy(l => l.GetAttributeValue<Guid?>("correlationid"))
            .Select(g => new
            {
                correlationId = g.Key,
                logs = g
                    .OrderBy(l => l.GetAttributeValue<int?>("depth"))
                    .ThenBy(l => l.GetAttributeValue<DateTime?>("performanceexecutionstarttime"))
                    .Select(l => new
                    {
                        createdOn = l.GetAttributeValue<DateTime?>("createdon"),
                        typeName = Str(l, "typename"),
                        message = Str(l, "messagename"),
                        entity = Str(l, "primaryentity"),
                        mode = Fmt(l, "mode"),
                        operation = Fmt(l, "operationtype"),
                        depth = l.GetAttributeValue<int?>("depth"),
                        durationMs = l.GetAttributeValue<int?>("performanceexecutionduration"),
                        stepId = l.GetAttributeValue<Guid?>("pluginstepid"),
                        requestId = l.GetAttributeValue<Guid?>("requestid"),
                        exception = Head(Str(l, "exceptiondetails"), maxChars),
                        messageBlock = Tail(Str(l, "messageblock"), maxChars)
                    })
                    .ToList()
            })
            .ToList();

        var messageBlockNote = messageBlockHidden
            ? "No trace text on any log: the plug-ins traced nothing, or messageblock is not visible to non-admins."
            : null;
        return Json(new { traceSetting, since, count = logs.Count, messageBlockHidden, messageBlockNote, hint, summary, chains });
    }

    [McpServerTool(Name = "d365_list_plugin_steps", ReadOnly = true), Description("List registered plug-in / webhook steps (sdkmessageprocessingstep) with their message, table, stage, mode, rank, filtering attributes, plug-in type and images, sorted in execution order, plus the plug-in assembly version and when each step was last modified. Answers 'why did (or didn't) my logic fire' and, with environment, 'is my latest DLL in stg'. stepId matches pluginstepid in d365_plugin_trace_logs. Does not cover Power Automate flows or classic workflows. Never returns step configuration.")]
    public static string ListPluginSteps(
        [Description("Optional table logical name, e.g. 'md_offer'.")] string? table = null,
        [Description("Optional message name, e.g. 'Create', 'Update', 'Delete'.")] string? message = null,
        [Description("Optional substring of the plug-in type name, e.g. 'Leasing'.")] string? typeNameContains = null,
        [Description("Include disabled steps. Default false.")] bool includeDisabled = false,
        [Description("Include Microsoft/system steps (internal stages, Microsoft.* assemblies). Default false.")] bool includeSystem = false,
        [Description("Maximum steps to return (1-1000). Default 200.")] int maxRows = 200,
        [Description("Optional environment name (see d365_list_environments) to read from instead of the session's active one. Does not switch the session.")] string? environment = null)
    {
        var (_, client) = DataverseConnection.Resolve(environment);
        maxRows = Math.Clamp(maxRows, 1, 1000);
        var filter = new XElement("filter");
        if (!includeDisabled)
        {
            filter.Add(Condition("statecode", "eq", "0"));
        }
        if (!includeSystem)
        {
            // customizationlevel does not separate these in practice; registrable stages + non-Microsoft
            // assemblies do. Webhook / service bus steps have no plug-in type, so null must stay in.
            filter.Add(new XElement("condition", new XAttribute("attribute", "stage"), new XAttribute("operator", "in"),
                new XElement("value", 10), new XElement("value", 20), new XElement("value", 40)));
            filter.Add(new XElement("filter", new XAttribute("type", "or"),
                Condition("assemblyname", "null", entityName: "t"),
                new XElement("filter",
                    Condition("assemblyname", "not-like", "Microsoft.%", entityName: "t"),
                    Condition("typename", "not-like", "Microsoft.%", entityName: "t"))));
        }
        if (!string.IsNullOrWhiteSpace(message))
        {
            filter.Add(Condition("name", "eq", message, entityName: "m"));
        }
        if (!string.IsNullOrWhiteSpace(table))
        {
            var tableFilter = new XElement("filter", new XAttribute("type", "or"),
                Condition("primaryobjecttypecode", "eq", ObjectTypeCode(client, table), entityName: "f"));
            if (!string.IsNullOrWhiteSpace(message))
            {
                // A step registered for every table (no filter, or type 'none') fires on this table too. Only with a
                // message: without one these are mostly global custom messages and would bury the table's own steps.
                tableFilter.Add(Condition("primaryobjecttypecode", "null", entityName: "f"));
                tableFilter.Add(Condition("primaryobjecttypecode", "eq", "0", entityName: "f"));
            }
            filter.Add(tableFilter);
        }
        if (!string.IsNullOrWhiteSpace(typeNameContains))
        {
            filter.Add(Condition("typename", "like", $"%{typeNameContains}%", entityName: "t"));
        }

        var fetch = new XElement("fetch", new XAttribute("count", maxRows),
            new XElement("entity", new XAttribute("name", "sdkmessageprocessingstep"),
                Attributes("sdkmessageprocessingstepid", "name", "stage", "mode", "rank", "filteringattributes",
                    "statecode", "supporteddeployment", "asyncautodelete", "impersonatinguserid", "modifiedon"),
                Link("sdkmessage", "sdkmessageid", "sdkmessageid", "m", outer: false, "name"),
                // Outer joins: steps without a filter (all tables) and webhook/service bus steps must survive.
                Link("sdkmessagefilter", "sdkmessagefilterid", "sdkmessagefilterid", "f", outer: true, "primaryobjecttypecode"),
                Link("plugintype", "plugintypeid", "eventhandler", "t", outer: true, "typename", "assemblyname", "version"),
                filter));
        var result = client.RetrieveMultiple(new FetchExpression(fetch.ToString(SaveOptions.DisableFormatting)));
        var steps = result.Entities;

        var images = new Dictionary<Guid, List<object>>();
        foreach (var batch in steps.Select(s => s.Id).Chunk(200))
        {
            var imageFetch = new XElement("fetch",
                new XElement("entity", new XAttribute("name", "sdkmessageprocessingstepimage"),
                    Attributes("sdkmessageprocessingstepid", "name", "entityalias", "imagetype", "attributes"),
                    new XElement("filter", new XElement("condition",
                        new XAttribute("attribute", "sdkmessageprocessingstepid"), new XAttribute("operator", "in"),
                        batch.Select(id => new XElement("value", id))))));
            foreach (var image in client.RetrieveMultiple(new FetchExpression(imageFetch.ToString(SaveOptions.DisableFormatting))).Entities)
            {
                var stepId = image.GetAttributeValue<EntityReference>("sdkmessageprocessingstepid")?.Id ?? Guid.Empty;
                if (!images.TryGetValue(stepId, out var list))
                {
                    images[stepId] = list = [];
                }
                list.Add(new
                {
                    name = Str(image, "name"),
                    alias = Str(image, "entityalias"),
                    type = Fmt(image, "imagetype"),
                    attributes = Str(image, "attributes") ?? "all"
                });
            }
        }

        var rows = steps
            .Select(s =>
            {
                var stage = s.GetAttributeValue<OptionSetValue>("stage")?.Value;
                var msg = Str(s, "m.name");
                var filtering = Str(s, "filteringattributes");
                return new
                {
                    stepId = s.Id,
                    step = Str(s, "name"),
                    table = Str(s, "f.primaryobjecttypecode") ?? "(any)",
                    message = msg,
                    stage = stage switch { 10 => "PreValidation", 20 => "PreOperation", 40 => "PostOperation", _ => stage?.ToString() },
                    stageOrder = stage ?? 0,
                    mode = Fmt(s, "mode"),
                    rank = s.GetAttributeValue<int?>("rank"),
                    typeName = Str(s, "t.typename"),
                    assembly = Str(s, "t.assemblyname"),
                    version = Str(s, "t.version"),
                    modifiedOn = s.GetAttributeValue<DateTime?>("modifiedon"),
                    filteringAttributes = string.IsNullOrWhiteSpace(filtering) ? "all" : filtering,
                    enabled = s.GetAttributeValue<OptionSetValue>("statecode")?.Value == 0,
                    deployment = Fmt(s, "supporteddeployment"),
                    runAs = s.GetAttributeValue<EntityReference>("impersonatinguserid")?.Name,
                    warning = msg == "Update" && string.IsNullOrWhiteSpace(filtering)
                        ? "Runs on every Update (no filtering attributes)."
                        : null,
                    images = images.GetValueOrDefault(s.Id)
                };
            })
            .OrderBy(r => r.table).ThenBy(r => r.message).ThenBy(r => r.stageOrder).ThenBy(r => r.rank)
            .Select(r => new
            {
                r.stepId, r.step, r.table, r.message, r.stage, r.mode, r.rank, r.typeName, r.assembly, r.version, r.modifiedOn,
                r.filteringAttributes, r.enabled, r.deployment, r.runAs, r.warning, r.images
            })
            .ToList();

        return Json(new { count = rows.Count, moreRecords = result.MoreRecords, steps = rows });
    }

    [McpServerTool(Name = "d365_system_jobs", ReadOnly = true), Description("List failed (and optionally waiting/suspended) system jobs (asyncoperation): async plug-in steps, classic workflows and other background jobs. Recorded even when plug-in tracing is Off. Returns a summary grouped by job name and status, and each job with its error message, regarding record, stepId (matches d365_list_plugin_steps) and correlationId (matches d365_plugin_trace_logs).")]
    public static string SystemJobs(
        [Description("Optional substring of the job name, e.g. a plug-in type or workflow name.")] string? nameContains = null,
        [Description("Optional table logical name of the regarding record, e.g. 'md_offer'.")] string? entity = null,
        [Description("How far back to look, in minutes (1-10080). Default 1440 (24 hours).")] int sinceMinutes = 1440,
        [Description("Also include jobs that are Waiting (suspended after an error or waiting to retry). Default true.")] bool includeWaiting = true,
        [Description("Maximum jobs to return (1-100). Default 20.")] int top = 20,
        [Description("Characters kept per error message. Default 1500.")] int maxChars = 1500,
        [Description("Optional environment name (see d365_list_environments) to read from instead of the session's active one. Does not switch the session.")] string? environment = null)
    {
        var (_, client) = DataverseConnection.Resolve(environment);
        sinceMinutes = Math.Clamp(sinceMinutes, 1, 10080);
        top = Math.Clamp(top, 1, 100);
        maxChars = Math.Clamp(maxChars, 200, 10000);
        var since = DateTime.UtcNow.AddMinutes(-sinceMinutes);

        // statuscode 31 = Failed, 10 = Waiting (statecode Suspended).
        var status = new XElement("condition", new XAttribute("attribute", "statuscode"), new XAttribute("operator", "in"),
            new XElement("value", 31));
        if (includeWaiting)
        {
            status.Add(new XElement("value", 10));
        }
        var filter = new XElement("filter", Condition("createdon", "ge", since.ToString("o")), status);
        if (!string.IsNullOrWhiteSpace(nameContains))
        {
            filter.Add(Condition("name", "like", $"%{nameContains}%"));
        }
        if (!string.IsNullOrWhiteSpace(entity))
        {
            filter.Add(Condition("regardingobjecttypecode", "eq", ObjectTypeCode(client, entity)));
        }

        var fetch = new XElement("fetch", new XAttribute("top", top),
            new XElement("entity", new XAttribute("name", "asyncoperation"),
                Attributes("name", "operationtype", "statuscode", "message", "friendlymessage", "errorcode",
                    "regardingobjectid", "owningextensionid", "correlationid", "createdon", "startedon", "completedon"),
                filter,
                new XElement("order", new XAttribute("attribute", "createdon"), new XAttribute("descending", "true"))));
        var jobs = client.RetrieveMultiple(new FetchExpression(fetch.ToString(SaveOptions.DisableFormatting))).Entities;

        (string? error, string? trace) Split(Entity job) => SplitJobMessage(Str(job, "message") ?? Str(job, "friendlymessage"));

        var summary = jobs
            .GroupBy(j => (name: Str(j, "name"), status: Fmt(j, "statuscode")))
            .Select(g => new
            {
                name = g.Key.name,
                status = g.Key.status,
                count = g.Count(),
                firstErrorLine = g.Select(j => FirstLine(Split(j).error)).FirstOrDefault(line => line is not null)
            })
            .OrderByDescending(x => x.count)
            .ToList();

        var rows = jobs.Select(j =>
        {
            var regarding = j.GetAttributeValue<EntityReference>("regardingobjectid");
            var (error, trace) = Split(j);
            return new
            {
                jobId = j.Id,
                name = Str(j, "name"),
                status = Fmt(j, "statuscode"),
                operation = Fmt(j, "operationtype"),
                errorCode = j.GetAttributeValue<int?>("errorcode"),
                error = Head(error, maxChars),
                trace = Tail(trace, maxChars),
                regarding = regarding is null ? null : new { logicalName = regarding.LogicalName, id = regarding.Id, name = regarding.Name },
                stepId = j.GetAttributeValue<EntityReference>("owningextensionid")?.Id,
                correlationId = j.GetAttributeValue<Guid?>("correlationid"),
                createdOn = j.GetAttributeValue<DateTime?>("createdon"),
                startedOn = j.GetAttributeValue<DateTime?>("startedon"),
                completedOn = j.GetAttributeValue<DateTime?>("completedon")
            };
        }).ToList();

        var hint = jobs.Count == 0
            ? $"No failed{(includeWaiting ? " or waiting" : "")} system jobs in the last {sinceMinutes} minutes for this filter. Users without organization-wide read on System Jobs see only jobs they own."
            : null;
        return Json(new { since, count = rows.Count, hint, summary, jobs = rows });
    }

    // Value of the organization's plugintracelogsetting (Off / Exception / All), or "unknown" if unreadable.
    private static string TraceSetting(Microsoft.PowerPlatform.Dataverse.Client.ServiceClient client)
    {
        try
        {
            var org = client.Retrieve("organization", client.ConnectedOrgId, new ColumnSet("plugintracelogsetting"));
            return org.GetAttributeValue<OptionSetValue>("plugintracelogsetting")?.Value switch
            {
                0 => "Off",
                1 => "Exception",
                2 => "All",
                var other => other?.ToString() ?? "unknown"
            };
        }
        catch
        {
            return "unknown"; // Low-privilege users may not read the organization row.
        }
    }

    /// <summary>
    /// Async plug-in failures read "Plugin Trace: [assembly] [step] traced lines... Error Message: error".
    /// Returns the error first, and the traced lines only when the plug-in wrote any.
    /// </summary>
    internal static (string? error, string? trace) SplitJobMessage(string? text)
    {
        var at = text?.IndexOf("Error Message:", StringComparison.Ordinal) ?? -1;
        if (text is null || at < 0)
        {
            return (text, null);
        }
        var lines = text[..at].Split('\n', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries).ToList();
        if (lines.FirstOrDefault() == "Plugin Trace:")
        {
            lines.RemoveAt(0);
            // Only the platform's two bracketed header lines ([assembly: type], [stepId: step]); a plug-in's own
            // "[INFO] ..." or timestamped lines are kept.
            for (var i = 0; i < 2 && lines.Count > 0 && lines[0].StartsWith('['); i++)
            {
                lines.RemoveAt(0);
            }
        }
        var traced = string.Join('\n', lines);
        return (text[(at + "Error Message:".Length)..].Trim(), traced.Length > 0 ? traced : null);
    }

    // EntityName columns (primaryobjecttypecode, regardingobjecttypecode) are filtered by object type code, not logical name.
    private static string? ObjectTypeCode(Microsoft.PowerPlatform.Dataverse.Client.ServiceClient client, string table) =>
        ((RetrieveEntityResponse)client.Execute(new RetrieveEntityRequest
        {
            LogicalName = table,
            EntityFilters = EntityFilters.Entity
        })).EntityMetadata.ObjectTypeCode?.ToString();

    private static XElement Condition(string attribute, string op, string? value = null, string? entityName = null)
    {
        var condition = new XElement("condition", new XAttribute("attribute", attribute), new XAttribute("operator", op));
        if (value is not null)
        {
            condition.Add(new XAttribute("value", value));
        }
        if (entityName is not null)
        {
            condition.Add(new XAttribute("entityname", entityName));
        }
        return condition;
    }

    private static IEnumerable<XElement> Attributes(params string[] names) =>
        names.Select(n => new XElement("attribute", new XAttribute("name", n)));

    private static XElement Link(string name, string from, string to, string alias, bool outer, params string[] attributes)
    {
        var link = new XElement("link-entity",
            new XAttribute("name", name), new XAttribute("from", from), new XAttribute("to", to), new XAttribute("alias", alias),
            Attributes(attributes));
        if (outer)
        {
            link.Add(new XAttribute("link-type", "outer"));
        }
        return link;
    }

    private static Guid ParseGuid(string id) =>
        Guid.TryParse(id, out var guid) ? guid : throw new ArgumentException($"'{id}' is not a valid GUID.");

    private static string? Str(Entity e, string key) =>
        e.Contains(key) ? DataTools.Flatten(e[key])?.ToString() : null;

    private static string? Fmt(Entity e, string key) =>
        e.FormattedValues.Contains(key) ? e.FormattedValues[key] : null;

    private static string? FirstLine(string? text) =>
        text?.Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries).FirstOrDefault();

    private static string? Head(string? text, int max) =>
        text is null || text.Length <= max ? text : text[..max] + " ...(truncated)";

    private static string? Tail(string? text, int max) =>
        text is null || text.Length <= max ? text : "(truncated)... " + text[^max..];
}
