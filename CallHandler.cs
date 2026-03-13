using Azure.Storage.Blobs;
using Microsoft.Extensions.Configuration;
using Microsoft.Graph.Communications.Calls;
using Microsoft.Graph.Communications.Calls.Media;
using Microsoft.Graph.Communications.Client;
using Microsoft.Graph.Communications.Resources;
using Microsoft.Graph.Models;
using Microsoft.Skype.Bots.Media;
using System;
using System.Collections.Concurrent;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading.Tasks;

namespace TeamsRecordingBot
{
    public class CallHandler
    {
        private readonly ICommunicationsClient _client;
        private readonly IConfiguration _config;
        private readonly ConcurrentDictionary<string, FileStream> _activeStreams = new ConcurrentDictionary<string, FileStream>();

        // We added IConfiguration here so ASP.NET automatically hands us the Azure settings
        public CallHandler(ICommunicationsClient client, IConfiguration config)
        {
            _client = client;
            _config = config;
            _client.Calls().OnIncoming += Calls_OnIncoming;
        }

        private void Calls_OnIncoming(ICallCollection sender, CollectionEventArgs<ICall> args)
        {
            var call = args.AddedResources.FirstOrDefault();
            if (call != null)
            {
                // Subscribe to state changes so we know exactly when they hang up!
                call.OnUpdated += Call_OnUpdated;
                Task.Run(() => AnswerCallAsync(call));
            }
        }

        private async void Call_OnUpdated(ICall sender, ResourceEventArgs<Call> args)
        {
            // The second the call state changes to "Terminated", trigger the cleanup
            if (sender.Resource.State == CallState.Terminated)
            {
                // We fire this on a background thread so we don't block the Graph engine
                await Task.Run(() => HandleCallTerminationAsync(sender.Id));
            }
        }

        private async Task AnswerCallAsync(ICall call)
        {
            var audioSocketSettings = new AudioSocketSettings
            {
                StreamDirections = StreamDirection.Recvonly,
                SupportedAudioFormat = AudioFormat.Pcm16K
            };

            var mediaSession = _client.CreateMediaSession(audioSocketSettings);

            var audioSocket = mediaSession.AudioSocket;
            if (audioSocket != null)
            {
                audioSocket.AudioMediaReceived += (sender, args) => OnAudioMediaReceived(sender, args, call.Id);
            }

            var tempFilePath = Path.Combine(Path.GetTempPath(), $"{call.Id}.raw");
            var fileStream = new FileStream(tempFilePath, FileMode.Create, FileAccess.Write);
            _activeStreams.TryAdd(call.Id, fileStream);

            await call.AnswerAsync(mediaSession).ConfigureAwait(false);
        }

        private void OnAudioMediaReceived(object sender, AudioMediaReceivedEventArgs e, string callId)
        {
            if (_activeStreams.TryGetValue(callId, out var stream))
            {
                try
                {
                    var length = (int)e.Buffer.Length;
                    var bytes = new byte[length];

                    Marshal.Copy(e.Buffer.Data, bytes, 0, length);
                    stream.Write(bytes, 0, length);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error writing audio frame: {ex.Message}");
                }
                finally
                {
                    e.Buffer.Dispose();
                }
            }
        }

        private async Task HandleCallTerminationAsync(string callId)
        {
            // 1. Remove the file stream from our active dictionary and safely close it
            if (_activeStreams.TryRemove(callId, out var stream))
            {
                stream.Flush();
                stream.Close();
                stream.Dispose();

                var tempFilePath = Path.Combine(Path.GetTempPath(), $"{callId}.raw");

                if (File.Exists(tempFilePath))
                {
                    try
                    {
                        // 2. Grab the Azure Storage credentials from your configuration
                        var connectionString = _config["Storage:ConnectionString"];
                        var containerName = _config["Storage:RawContainerName"];

                        // 3. Connect to Azure and prep the upload
                        var blobServiceClient = new BlobServiceClient(connectionString);
                        var containerClient = blobServiceClient.GetBlobContainerClient(containerName);
                        var blobClient = containerClient.GetBlobClient($"{callId}.raw");

                        // 4. Stream the raw file straight up to the Azure cloud
                        using var uploadStream = File.OpenRead(tempFilePath);
                        await blobClient.UploadAsync(uploadStream, overwrite: true);

                        Console.WriteLine($"Successfully uploaded {callId}.raw to Azure Blob Storage!");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to upload to Azure: {ex.Message}");
                    }
                    finally
                    {
                        // 5. Delete the massive .raw file off the Linux VM so the hard drive doesn't fill up
                        File.Delete(tempFilePath);
                    }
                }
            }
        }
    }
}