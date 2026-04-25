using Microsoft.Extensions.Configuration;

var config = new ConfigurationBuilder()
    .AddJsonFile("appsettings.json")
    .Build();

string tenantId = config["AzureAd:TenantId"]!;
string clientId = config["AzureAd:ClientId"]!;
string clientSecret = config["AzureAd:ClientSecret"]!;
string targetUserId = config["Upload:TargetUserId"]!;
string targetFolder = config["Upload:TargetFolderPath"]!;
string localFile = config["Upload:LocalFilePath"]!;

var graphClient = GraphClientFactory.Create(tenantId, clientId, clientSecret);
var uploadService = new UploadService(graphClient);

// Resolve the user's drive ID
var drive = await graphClient.Users[targetUserId].Drive.GetAsync();
string driveId = drive!.Id!;

var fileInfo = new FileInfo(localFile);
string targetPath = targetFolder + fileInfo.Name;

Console.WriteLine($"Uploading: {fileInfo.Name} ({fileInfo.Length / 1024.0 / 1024.0:F1} MB)");
Console.WriteLine($"Target:    {targetPath}");
Console.WriteLine();

await using var stream = fileInfo.OpenRead();
var result = await uploadService.UploadFileAsync(driveId, targetPath, stream, fileInfo);

Console.WriteLine();
Console.WriteLine("=== Result ===");
Console.WriteLine($"File size:    {result.FileSizeMb:F1} MB");
Console.WriteLine($"Time:         {result.ElapsedSeconds:F1} s");
Console.WriteLine($"Avg speed:    {result.AverageMbps:F2} MB/s");