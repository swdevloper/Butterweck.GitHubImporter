using System.Net;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using ClosedXML.Excel;

namespace Butterweck.GitHubImporter;

public static class Program
{
    public static async Task Main(string[] args)
    {
        var options = ImportOptions.Parse(args);

        if (!options.IsValid)
        {
            ImportOptions.PrintHelp();
            return;
        }

        if (!File.Exists(options.ExcelPath))
        {
            Console.WriteLine($"Excel-Datei nicht gefunden: {options.ExcelPath}");
            return;
        }

        try
        {
            var userStories = ExcelBacklogReader.ReadUserStories(options.ExcelPath, options.SheetName);

            Console.WriteLine("---------------------------------------------------");
            Console.WriteLine("Butterweck GitHub Issue Importer");
            Console.WriteLine("---------------------------------------------------");
            Console.WriteLine($"Datei:          {options.ExcelPath}");
            Console.WriteLine($"Tabellenblatt:  {options.SheetName}");
            Console.WriteLine($"Repository:     {options.Owner}/{options.Repository}");
            Console.WriteLine($"Stories:        {userStories.Count}");
            Console.WriteLine($"Delay:          {options.DelayMilliseconds} ms");
            Console.WriteLine($"Dry Run:        {options.DryRun}");
            Console.WriteLine("---------------------------------------------------");
            Console.WriteLine();

            if (userStories.Count == 0)
            {
                Console.WriteLine("Keine User Stories gefunden.");
                return;
            }

            using var httpClient = GitHubClientFactory.Create(options.GitHubToken);
            var importer = new GitHubIssueImporter(httpClient, options);

            for (var i = 0; i < userStories.Count; i++)
            {
                var story = userStories[i];

                Console.Write($"[{i + 1}/{userStories.Count}] {story.Id} ... ");

                if (options.DryRun)
                {
                    Console.WriteLine("DRY-RUN");
                    Console.WriteLine($"Titel: {IssueBuilder.BuildTitle(story)}");
                    Console.WriteLine();
                    continue;
                }

                var result = await importer.CreateIssueAsync(story);

                if (result.Success)
                {
                    Console.WriteLine("OK");
                }
                else
                {
                    Console.WriteLine("FEHLER");
                    Console.WriteLine(result.ErrorMessage);
                }

                if (i < userStories.Count - 1 && options.DelayMilliseconds > 0)
                {
                    await Task.Delay(options.DelayMilliseconds);
                }
            }

            Console.WriteLine();
            Console.WriteLine("Import abgeschlossen.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Unerwarteter Fehler:");
            Console.WriteLine(ex.Message);
        }
    }
}

public sealed class ImportOptions
{
    public string ExcelPath { get; private set; } = string.Empty;
    public string Owner { get; private set; } = string.Empty;
    public string Repository { get; private set; } = string.Empty;
    public string GitHubToken { get; private set; } = string.Empty;
    public string SheetName { get; private set; } = "ProductBacklog";
    public int DelayMilliseconds { get; private set; } = 1000;
    public bool DryRun { get; private set; }
    public bool IsValid { get; private set; }

    public static ImportOptions Parse(string[] args)
    {
        var options = new ImportOptions();

        if (args.Length < 4)
        {
            options.IsValid = false;
            return options;
        }

        options.ExcelPath = args[0];
        options.Owner = args[1];
        options.Repository = args[2];
        options.GitHubToken = args[3];

        for (var i = 4; i < args.Length; i++)
        {
            var arg = args[i];

            if (arg.Equals("--dry-run", StringComparison.OrdinalIgnoreCase))
            {
                options.DryRun = true;
                continue;
            }

            if (arg.Equals("--sheet", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length)
            {
                options.SheetName = args[++i];
                continue;
            }

            if (arg.Equals("--delay", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length)
            {
                if (int.TryParse(args[++i], out var delay))
                {
                    options.DelayMilliseconds = delay;
                }

                continue;
            }
        }

        options.IsValid =
            !string.IsNullOrWhiteSpace(options.ExcelPath) &&
            !string.IsNullOrWhiteSpace(options.Owner) &&
            !string.IsNullOrWhiteSpace(options.Repository) &&
            !string.IsNullOrWhiteSpace(options.GitHubToken);

        return options;
    }

    public static void PrintHelp()
    {
        Console.WriteLine("Butterweck.GitHubImporter");
        Console.WriteLine();
        Console.WriteLine("Aufruf:");
        Console.WriteLine("  Butterweck.GitHubImporter <excelPath> <owner> <repo> <githubToken> [--sheet ProductBacklog] [--delay 1000] [--dry-run]");
        Console.WriteLine();
        Console.WriteLine("Beispiel:");
        Console.WriteLine("""  Butterweck.GitHubImporter "C:\Temp\ProductBacklog.xlsx" "meinUser" "meinRepo" "ghp_xxxxx" --sheet ProductBacklog --delay 1000""");
        Console.WriteLine();
        Console.WriteLine("Pflichtspalten in Excel:");
        Console.WriteLine("  ID, User Story, Akzeptanzkriterium, EpicId, EpicText");
    }
}

public sealed class UserStory
{
    public string Id { get; init; } = string.Empty;
    public string UserStoryText { get; init; } = string.Empty;
    public string AcceptanceCriterion { get; init; } = string.Empty;
    public string EpicId { get; init; } = string.Empty;
    public string EpicText { get; init; } = string.Empty;
}

public static class ExcelBacklogReader
{
    public static List<UserStory> ReadUserStories(string filePath, string sheetName)
    {
        using var workbook = new XLWorkbook(filePath);

        if (!workbook.Worksheets.TryGetWorksheet(sheetName, out var worksheet))
        {
            throw new InvalidOperationException($"Tabellenblatt nicht gefunden: {sheetName}");
        }

        var headerRow = worksheet.FirstRowUsed()
            ?? throw new InvalidOperationException("Die Excel-Datei enthält keine Daten.");

        var columns = headerRow.Cells()
            .ToDictionary(
                c => c.GetString().Trim(),
                c => c.Address.ColumnNumber,
                StringComparer.OrdinalIgnoreCase);

        RequireColumn(columns, "ID");
        RequireColumn(columns, "User Story");
        RequireColumn(columns, "Akzeptanzkriterium");
        RequireColumn(columns, "EpicId");
        RequireColumn(columns, "EpicText");

        var result = new List<UserStory>();

        foreach (var row in worksheet.RowsUsed().Skip(1))
        {
            var id = row.Cell(columns["ID"]).GetString().Trim();

            if (string.IsNullOrWhiteSpace(id))
            {
                continue;
            }

            result.Add(new UserStory
            {
                Id = id,
                UserStoryText = row.Cell(columns["User Story"]).GetString().Trim(),
                AcceptanceCriterion = row.Cell(columns["Akzeptanzkriterium"]).GetString().Trim(),
                EpicId = row.Cell(columns["EpicId"]).GetString().Trim(),
                EpicText = row.Cell(columns["EpicText"]).GetString().Trim()
            });
        }

        return result;
    }

    private static void RequireColumn(Dictionary<string, int> columns, string name)
    {
        if (!columns.ContainsKey(name))
        {
            throw new InvalidOperationException($"Pflichtspalte fehlt: {name}");
        }
    }
}

public static class GitHubClientFactory
{
    public static HttpClient Create(string token)
    {
        var httpClient = new HttpClient();

        httpClient.DefaultRequestHeaders.UserAgent.Add(
            new ProductInfoHeaderValue("Butterweck.GitHubImporter", "1.0"));

        httpClient.DefaultRequestHeaders.Authorization =
            new AuthenticationHeaderValue("Bearer", token);

        httpClient.DefaultRequestHeaders.Accept.Add(
            new MediaTypeWithQualityHeaderValue("application/vnd.github+json"));

        httpClient.DefaultRequestHeaders.Add("X-GitHub-Api-Version", "2022-11-28");

        return httpClient;
    }
}

public sealed class GitHubIssueImporter
{
    private readonly HttpClient _httpClient;
    private readonly ImportOptions _options;

    public GitHubIssueImporter(HttpClient httpClient, ImportOptions options)
    {
        _httpClient = httpClient;
        _options = options;
    }

    public async Task<ImportResult> CreateIssueAsync(UserStory story)
    {
        var requestBody = IssueBuilder.BuildRequest(story);
        var json = JsonSerializer.Serialize(requestBody);
        var url = $"https://api.github.com/repos/{_options.Owner}/{_options.Repository}/issues";

        var response = await PostJsonWithRetryAsync(url, json);

        if (response.IsSuccessStatusCode)
        {
            return ImportResult.Ok();
        }

        var error = await response.Content.ReadAsStringAsync();
        return ImportResult.Fail($"{response.StatusCode}: {error}");
    }

    private async Task<HttpResponseMessage> PostJsonWithRetryAsync(string url, string json)
    {
        using var content = new StringContent(json, Encoding.UTF8, "application/json");
        var response = await _httpClient.PostAsync(url, content);

        if (response.StatusCode is HttpStatusCode.Forbidden or HttpStatusCode.TooManyRequests)
        {
            var retryAfterSeconds = GetRetryAfterSeconds(response);
            Console.Write($"Rate Limit, warte {retryAfterSeconds}s ... ");

            await Task.Delay(TimeSpan.FromSeconds(retryAfterSeconds));

            using var retryContent = new StringContent(json, Encoding.UTF8, "application/json");
            response = await _httpClient.PostAsync(url, retryContent);
        }

        return response;
    }

    private static int GetRetryAfterSeconds(HttpResponseMessage response)
    {
        if (response.Headers.RetryAfter?.Delta is not null)
        {
            return Math.Max(1, (int)response.Headers.RetryAfter.Delta.Value.TotalSeconds);
        }

        return 30;
    }
}

public static class IssueBuilder
{
    public static object BuildRequest(UserStory story)
    {
        return new
        {
            title = BuildTitle(story),
            body = BuildBody(story),
            labels = BuildLabels(story)
        };
    }

    public static string BuildTitle(UserStory story)
    {
        return $"{story.Id} - {Shorten(story.UserStoryText, 90)}";
    }

    private static string BuildBody(UserStory story)
    {
        return $"""
        ## User Story

        {story.UserStoryText}

        ## Akzeptanzkriterium

        {story.AcceptanceCriterion}

        ## Epic

        **{story.EpicId}**

        {story.EpicText}

        ---

        Importiert aus Excel mit Butterweck.GitHubImporter.
        """;
    }

    private static string[] BuildLabels(UserStory story)
    {
        return
        [
            "user-story",
            story.EpicId
        ];
    }

    private static string Shorten(string text, int maxLength)
    {
        if (string.IsNullOrWhiteSpace(text))
        {
            return string.Empty;
        }

        text = text.Replace("\r", " ").Replace("\n", " ").Trim();

        return text.Length <= maxLength
            ? text
            : text[..maxLength] + "...";
    }
}

public sealed class ImportResult
{
    public bool Success { get; private init; }
    public string ErrorMessage { get; private init; } = string.Empty;

    public static ImportResult Ok()
    {
        return new ImportResult { Success = true };
    }

    public static ImportResult Fail(string errorMessage)
    {
        return new ImportResult
        {
            Success = false,
            ErrorMessage = errorMessage
        };
    }
}
