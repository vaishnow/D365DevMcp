using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using ModelContextProtocol;
using ModelContextProtocol.Server;
using D365DevMcp;

var builder = Host.CreateApplicationBuilder(args);

// stdio transport speaks JSON-RPC over stdout, so all logs must go to stderr.
builder.Logging.AddConsole(consoleLogOptions =>
{
    consoleLogOptions.LogToStandardErrorThreshold = LogLevel.Trace;
});

// Dataverse clients live in DataverseConnection (one per environment, created lazily), not DI:
// the active one can switch mid-session and must not be disposed with a request scope.
builder.Services
    .AddMcpServer()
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
                throw new McpException(ErrorText.Describe(ex, DataverseConnection.Active), ex);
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
            _ = DataverseConnection.Current;
            logger.LogInformation("Dataverse connection ready.");
        }
        catch (Exception ex)
        {
            logger.LogError(ex, "Dataverse warm-up sign-in failed; will retry on first tool call.");
        }
    });
}

await app.RunAsync();
