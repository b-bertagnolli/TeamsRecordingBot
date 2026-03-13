using Microsoft.AspNetCore.Mvc;
using Microsoft.Graph.Communications.Client;
using System.Threading.Tasks;

namespace TeamsRecordingBot.Controllers
{
    [ApiController]
    [Route("api/calling")] // <--- This perfectly matches your Azure Webhook URL!
    public class CallController : ControllerBase
    {
        private readonly ICommunicationsClient _client;

        // Dependency Injection automatically grabs the Singleton engine we built in Program.cs
        public CallController(ICommunicationsClient client)
        {
            _client = client;
        }

        [HttpPost]
        public async Task<IActionResult> OnIncomingRequestAsync()
        {
            // 1. Translate the modern .NET 8 request into the older Graph SDK format
            var httpRequestMessage = Request.CreateRequestMessage();

            // 2. Pass the translated request directly into the Graph Communications engine
            var responseMessage = await _client.ProcessNotificationAsync(httpRequestMessage).ConfigureAwait(false);

            // 3. Send the Graph engine's success/failure code back to Microsoft Teams
            return StatusCode((int)responseMessage.StatusCode);
        }
    }
}