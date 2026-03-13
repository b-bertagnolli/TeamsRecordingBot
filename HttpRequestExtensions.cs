using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Http.Extensions;
using System;
using System.Linq;
using System.Net.Http;

namespace TeamsRecordingBot
{
    public static class HttpRequestExtensions
    {
        public static HttpRequestMessage CreateRequestMessage(this HttpRequest request)
        {
            var requestMessage = new HttpRequestMessage();
            requestMessage.Method = new HttpMethod(request.Method);
            requestMessage.RequestUri = new Uri(request.GetDisplayUrl());

            // Copy over the headers (like the Entra ID authorization tokens)
            foreach (var header in request.Headers)
            {
                requestMessage.Headers.TryAddWithoutValidation(header.Key, header.Value.ToArray());
            }

            // Copy over the raw JSON body if it exists
            if (request.ContentLength.HasValue && request.ContentLength > 0)
            {
                request.EnableBuffering();
                requestMessage.Content = new StreamContent(request.Body);

                if (request.ContentType != null)
                {
                    requestMessage.Content.Headers.TryAddWithoutValidation("Content-Type", request.ContentType);
                }
            }

            return requestMessage;
        }
    }
}