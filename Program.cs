using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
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
    .WithToolsFromAssembly();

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
