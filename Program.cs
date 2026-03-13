using Microsoft.AspNetCore.Builder;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Graph.Communications.Client;
using Microsoft.Graph.Communications.Client.Authentication;
using Microsoft.Graph.Communications.Common.Telemetry;
using Microsoft.Kiota.Abstractions;
using Microsoft.Kiota.Abstractions.Authentication;
using System;
using Microsoft.Identity.Client;
using System.Net.Http.Headers;
using System.Threading;
using System.Threading.Tasks;


using TeamsRecordingBot;

var builder = WebApplication.CreateBuilder(args);

// 1. Enable Controller support (since we checked the "Use controllers" box)
builder.Services.AddControllers();

// 2. Register the Microsoft Graph Communications Client as a Singleton
// This ensures only one massive connection engine runs in the background for the whole app
builder.Services.AddSingleton<ICommunicationsClient>(serviceProvider =>
{
    var config = builder.Configuration;
    var appId = config["Bot:AppId"];
    var endpointUrl = config["Bot:PlaceCallEndpointUrl"];
    var tenantId = config["Bot:TenantId"];

    // Get cert details from your environment variables
    var certPath = config["Bot:CertificatePath"];
    var certPassword = config["Bot:CertificatePassword"];

    // Initialize the Graph SDK's internal logger
    var graphLogger = new GraphLogger("TeamsRecordingBot");

    // 1. Load the certificate from the Linux file system
    var certificate = new System.Security.Cryptography.X509Certificates.X509Certificate2(
        certPath!,
        certPassword!,
        System.Security.Cryptography.X509Certificates.X509KeyStorageFlags.MachineKeySet);

    // 2. Create the Auth Provider using the Cert instead of a Secret

    var confidentialClient = Microsoft.Identity.Client.ConfidentialClientApplicationBuilder
        .Create(appId)
        .WithTenantId(tenantId)
        .WithCertificate(certificate)
        .Build();

    var authProvider = new MsalCommsAuthenticationProvider(confidentialClient, tenantId!);

    // Start building the client
    var clientBuilder = new CommunicationsClientBuilder(
        "TeamsRecordingBot",
        appId,
        graphLogger);

    // Tell Microsoft Teams exactly where to send call events (your Caddy reverse proxy URL)
    clientBuilder.SetAuthenticationProvider(authProvider);
    clientBuilder.SetNotificationUrl(new Uri(endpointUrl!));
    clientBuilder.SetServiceBaseUrl(new Uri("https://graph.microsoft.com/v1.0"));

    // NOTE: In a full production setup, Certificate Authentication and 
    // Media Platform Settings (UDP port bindings) are chained here. 
    // We are establishing the core signaling engine first!

    return clientBuilder.Build();
});

builder.Services.AddSingleton<CallHandler>();
var app = builder.Build();
app.Services.GetRequiredService<CallHandler>();

// 3. Map the incoming HTTP requests to our dedicated Controller scripts
app.UseRouting();
app.MapControllers();

// Start the internal web server (listening on port 5000 via Docker)
app.Run();