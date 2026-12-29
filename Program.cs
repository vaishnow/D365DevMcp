using System.Runtime.Loader;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using ModelContextProtocol;
using ModelContextProtocol.Server;
using D365DevMcp;

// Load every shipped assembly now: install.ps1 can repoint bin\current while this process runs,
// and one loaded later would then come from the new build.
foreach (var path in ((string?)AppContext.GetData("TRUSTED_PLATFORM_ASSEMBLIES") ?? "").Split(Path.PathSeparator)
    .Where(p => p.StartsWith(AppContext.BaseDirectory, StringComparison.OrdinalIgnoreCase)))
{
    AssemblyLoadContext.Default.LoadFromAssemblyPath(path);
}

var builder = Host.CreateApplicationBuilder(args);

// stdio transport speaks JSON-RPC over stdout, so all logs must go to stderr.
builder.Logging.AddConsole(consoleLogOptions =>
{
    consoleLogOptions.LogToStandardErrorThreshold = LogLevel.Trace;
});

// Dataverse clients live in DataverseConnection (one per environment, created lazily), not DI:
// the active one can switch mid-session and must not be disposed with a request scope.
// Fail at startup, not on the first write or call, when the configuration contradicts itself.
if (!string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("DATAVERSE_CONNECTION_STRING"))
    && !string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("DATAVERSE_ENVIRONMENTS")))
{
    throw new InvalidOperationException(
        "Set DATAVERSE_CONNECTION_STRING or DATAVERSE_ENVIRONMENTS, not both: the connection string would point every environment at one org.");
}
_ = WriteGuard.WriteEnvironments; // throws on a name missing from DATAVERSE_ENVIRONMENTS

builder.Services
    .AddMcpServer(options => options.ServerInstructions =
        $"Dataverse environments: {string.Join(", ", DataverseConnection.Environments.Keys)} (default '{DataverseConnection.Active}'). " +
        (WriteGuard.ReadOnly ? "Read-only session. " : "") +
        "Prefer d365_* for plug-in trace logs, plug-in steps, system jobs, record change history (audit), columns, relationships, alternate keys, option values, ribbon button rules and web resource scripts; pass 'environment' to query another environment without switching. " +
        "Form XML is out of scope here.")
    .WithStdioServerTransport()
    .WithToolsFromAssembly()
    .WithRequestFilters(filters =>
    {
        // The SDK forwards only McpException text to the client; translate everything else
        // (validation errors, Dataverse faults) so the model sees what actually went wrong.
        filters.AddCallToolFilter(next => async (request, cancellationToken) =>
        {
            try
            {
                return await next(request, cancellationToken);
            }
            catch (Exception ex) when (ex is not McpException and not OperationCanceledException)
            {
                // A per-call 'environment' argument overrides the session's active one.
                var env = request.Params?.Arguments is { } args
                    && args.TryGetValue("environment", out var value)
                    && value.ValueKind == System.Text.Json.JsonValueKind.String
                    && !string.IsNullOrWhiteSpace(value.GetString())
                        ? value.GetString()!
                        : DataverseConnection.Active;
                throw new McpException(ErrorText.Describe(ex, env), ex);
            }
        });

        // Read-only sessions don't see write tools at all (WriteGuard.Ensure still enforces).
        filters.AddListToolsFilter(next => async (request, cancellationToken) =>
        {
            var result = await next(request, cancellationToken);
            if (WriteGuard.ReadOnly)
            {
                result.Tools = result.Tools.Where(t => !WriteGuard.GuardedTools.Contains(t.Name)).ToList();
            }
            return result;
        });
    });

var app = builder.Build();

// Interactive OAuth can take minutes (browser + MFA). Warm the connection up in
// the background at startup so the first tool call doesn't hit a client timeout.
if (DataverseConnection.IsInteractiveOAuth)
{
    var logger = app.Services.GetRequiredService<ILogger<Program>>();
    _ = Task.Run(() =>
    {
        try
        {
            var client = DataverseConnection.Current;
            logger.LogInformation("Dataverse connection ready.");
            var configured = Environment.GetEnvironmentVariable("DATAVERSE_USERNAME");
            if (!string.IsNullOrWhiteSpace(client.OAuthUserId)
                && !string.Equals(client.OAuthUserId, configured, StringComparison.OrdinalIgnoreCase))
            {
                // The token cache is looked up by DATAVERSE_USERNAME, so this mismatch means a browser prompt on every start.
                logger.LogWarning(
                    "Signed in as {Actual} but DATAVERSE_USERNAME is {Configured}; every new session will prompt again. Pick the configured account in the browser, or change DATAVERSE_USERNAME.",
                    client.OAuthUserId, configured);
            }
        }
        catch (Exception ex)
        {
            logger.LogError(ex, "Dataverse warm-up sign-in failed; will retry on first tool call.");
        }
    });
}

await app.RunAsync();
