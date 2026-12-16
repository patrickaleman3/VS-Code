// Program.cs
// Entry point of the Azure Function app. It builds the "host" that runs the functions
// and registers (wires up) the classes the functions need.

using AmcRoundRobin;
using Microsoft.Azure.Functions.Worker;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;

var host = new HostBuilder()
    // Standard Azure Functions setup (HTTP trigger, timer trigger, logging).
    .ConfigureFunctionsWorkerDefaults()
    .ConfigureServices(services =>
    {
        // Sends logs and errors to Application Insights so you can see them in Azure.
        services.AddApplicationInsightsTelemetryWorkerService();
        services.ConfigureFunctionsApplicationInsights();

        // EncompassClient talks to the Encompass API over HTTP. AddHttpClient gives it a
        // managed HttpClient (reuses connections instead of opening a new one each call).
        services.AddHttpClient<EncompassClient>();

        // Singletons: one shared instance for the life of the app.
        services.AddSingleton<RotationStore>();     // reads/writes the rotation table
        services.AddSingleton<AssignmentService>(); // the per-loan decision logic
    })
    .Build();

host.Run(); // Start listening for webhooks and timer events.
