using Microsoft.Graph;
using Microsoft.Graph.Models;
using Microsoft.Graph.Drives.Item.Items.Item.CreateUploadSession;
using System.Net.Http.Headers;
using System.Diagnostics;

public class UploadService
{
    private static readonly HttpClient _httpClient = new HttpClient
    {
        Timeout = TimeSpan.FromMinutes(10)
    };

    private readonly GraphServiceClient _graphClient;

    public UploadService(GraphServiceClient graphClient)
    {
        _graphClient = graphClient;
    }

    public async Task<UploadResult> UploadFileAsync(
        string driveId,
        string targetFilePath,
        Stream stream,
        FileInfo fileInfo,
        CancellationToken cancellationToken = default)
    {
        // 1. Build upload session
        var uploadProps = new CreateUploadSessionPostRequestBody
        {
            Item = new DriveItemUploadableProperties
            {
                FileSystemInfo = new Microsoft.Graph.Models.FileSystemInfo
                {
                    LastModifiedDateTime = fileInfo.LastWriteTime,
                    CreatedDateTime = fileInfo.CreationTime
                }
            }
        };

        var drive = _graphClient.Drives[driveId];
        var uploadSession = await drive.Root
            .ItemWithPath(Uri.EscapeDataString(targetFilePath).Replace("%2F", "/"))
            .CreateUploadSession
            .PostAsync(uploadProps, cancellationToken: cancellationToken);

        if (uploadSession?.UploadUrl == null)
            throw new InvalidOperationException("Failed to create upload session.");

        // 2. Chunk config
        const int chunkSize = 320 * 1024 * 10; // 10 MB
        const int maxParallelUploads = 4;

        long fileSize = stream.Length;
        int totalChunks = (int)Math.Ceiling((double)fileSize / chunkSize);
        long bytesUploaded = 0;

        var sw = Stopwatch.StartNew();

        // Replace the parallel section with this
        for (int chunkIndex = 0; chunkIndex < totalChunks; chunkIndex++)
        {
            long startByte = (long)chunkIndex * chunkSize;
            long endByte = Math.Min(startByte + chunkSize, fileSize) - 1;
            int length = (int)(endByte - startByte + 1);

            byte[] buffer = new byte[length];
            stream.Seek(startByte, SeekOrigin.Begin);
            stream.Read(buffer, 0, length);

            int attempts = 0;
            while (true)
            {
                attempts++;
                using var chunkStream = new MemoryStream(buffer, writable: false);
                try
                {
                    using var request = new HttpRequestMessage(HttpMethod.Put, uploadSession.UploadUrl)
                    {
                        Content = new StreamContent(chunkStream)
                    };

                    request.Content.Headers.ContentRange = new ContentRangeHeaderValue(startByte, endByte, fileSize);
                    request.Content.Headers.ContentLength = length;
                    request.Content.Headers.ContentType = new MediaTypeHeaderValue("application/octet-stream");

                    var response = await _httpClient.SendAsync(request, cancellationToken);

                    if (response.IsSuccessStatusCode || (int)response.StatusCode == 202)
                    {
                        long updated = Interlocked.Add(ref bytesUploaded, length);
                        double pct = (double)updated / fileSize * 100;
                        double mbps = (updated / 1024.0 / 1024.0) / sw.Elapsed.TotalSeconds;
                        Console.WriteLine($"  Chunk {chunkIndex + 1}/{totalChunks} | {pct:F1}% | {mbps:F2} MB/s");
                        break;
                    }

                    if (attempts >= 3) response.EnsureSuccessStatusCode();

                }
                catch when (attempts < 3)
                {
                    await Task.Delay(TimeSpan.FromSeconds(Math.Pow(2, attempts)), cancellationToken);
                }







            }

        }

        sw.Stop();

        double totalMb = fileSize / 1024.0 / 1024.0;
        double avgMbps = totalMb / sw.Elapsed.TotalSeconds;

        return new UploadResult
        {
            FileSizeMb = totalMb,
            ElapsedSeconds = sw.Elapsed.TotalSeconds,
            AverageMbps = avgMbps
        };
    }
}

public record UploadResult
{
    public double FileSizeMb { get; init; }
    public double ElapsedSeconds { get; init; }
    public double AverageMbps { get; init; }
}