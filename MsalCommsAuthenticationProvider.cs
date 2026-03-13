using System;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading.Tasks;
using Microsoft.Graph.Communications.Client.Authentication;  // IRequestAuthenticationProvider, RequestValidationResult
using Microsoft.Identity.Client;                              // IConfidentialClientApplication

namespace TeamsRecordingBot
{
    /// <summary>
    /// Authentication provider for the Graph Communications SDK (v1.2.0.15690).
    /// Uses MSAL confidential client (certificate) to acquire app-only tokens
    /// and attach Authorization headers to outbound requests.
    /// </summary>
    public sealed class MsalCommsAuthenticationProvider : IRequestAuthenticationProvider
    {
        private readonly IConfidentialClientApplication _cca;
        private readonly string _tenantId;
        private static readonly string[] _scopes = new[] { "https://graph.microsoft.com/.default" };

        public MsalCommsAuthenticationProvider(IConfidentialClientApplication cca, string tenantId)
        {
            _cca = cca ?? throw new ArgumentNullException(nameof(cca));
            _tenantId = tenantId ?? throw new ArgumentNullException(nameof(tenantId));
        }

        // REQUIRED by the Comms SDK interface (v1.2.0.15690):
        // Authenticate OUTBOUND requests from the SDK to Microsoft Graph.
        public async Task AuthenticateOutboundRequestAsync(HttpRequestMessage request, string tenant)
        {
            var result = await _cca
                .AcquireTokenForClient(_scopes)
                .ExecuteAsync()
                .ConfigureAwait(false);

            request.Headers.Authorization =
                new AuthenticationHeaderValue("Bearer", result.AccessToken);
        }

        // REQUIRED by the Comms SDK interface (v1.2.0.15690):
        // Validate INBOUND requests (webhooks) from Microsoft Graph/Teams.
        // For many samples, returning IsValid=true with the configured tenant is sufficient,
        // but implement signature/JWT checks here if your scenario requires it.
        public Task<RequestValidationResult> ValidateInboundRequestAsync(HttpRequestMessage request)
        {
            var result = new RequestValidationResult
            {
                IsValid = true,
                TenantId = _tenantId
            };
            return Task.FromResult(result);
        }
    }
}