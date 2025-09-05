using Microsoft.Azure.Functions.Worker;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Graph;
using Azure.Data.Tables;
using Azure.Identity;

var host = new HostBuilder()
    .ConfigureFunctionsWorkerDefaults()
    .ConfigureServices(services =>
    {
        // Configure Graph SDK
        services.AddSingleton<GraphServiceClient>(provider =>
        {
            var tenantId = Environment.GetEnvironmentVariable("AZURE_TENANT_ID") ?? "dummy-tenant-id";
            var clientId = Environment.GetEnvironmentVariable("AZURE_CLIENT_ID") ?? "dummy-client-id";
            var clientSecret = Environment.GetEnvironmentVariable("AZURE_CLIENT_SECRET") ?? "dummy-secret";

            var credential = new ClientSecretCredential(tenantId, clientId, clientSecret);
            return new GraphServiceClient(credential);
        });

        // Configure Table Storage
        services.AddSingleton<TableServiceClient>(provider =>
        {
            var connectionString = Environment.GetEnvironmentVariable("AzureWebJobsStorage");
            return new TableServiceClient(connectionString);
        });

        // Configure HTTP Client
        services.AddHttpClient();
    })
    .Build();

host.Run();