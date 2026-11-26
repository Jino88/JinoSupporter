using System.Globalization;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using PortalGNLAB.Web.Services;
using PortalGNLAB.Web.Services.BmesReports;
using PortalGNLAB.Web.Services.BmesReports.Contracts;
using Xunit;

namespace PortalGNLAB.Db.Tests;

/// <summary>
/// Golden values for the Python port of the NG Rate chain (agent-platform/PortalGNLab/pgl/bmes_report/ngrate_chain).
///
/// BmesGateway.FetchNgRecordsAsync calls BmesApi.ExecuteAsync, a static HTTP client, so the Tool answers cannot be
/// injected. Everything after the HTTP call can: this test feeds the recorded AI_TOOL_00055 answers of
/// tests/ngrate/fixtures/case_*.json through the real C# code (parameters, 3-month windows, column map,
/// NgRateService.RemoveDuplicates / LineShift filter via reflection, NgRateDataSet, HierReportBuilder, the Daily,
/// cause-share and Weekly calculation services) and serializes the tabs with BmesReportJson.
///
/// Without BMES_NGRATE_GOLDEN_OUT the test compares with the committed golden_*.json files (drift check of the C# side);
/// with BMES_NGRATE_GOLDEN_OUT=&lt;dir&gt; it writes them (the Python tests read them).
/// No network, no database: NgRateSettingsService is created without its constructor (the report only reads it when
/// the routing table is empty, which no case does).
/// </summary>
public sealed class BmesReportNgRateGoldenTests
{
    private static readonly string[] Plants = ["3200", "3220"];

    public static IEnumerable<object[]> Cases() =>
        Directory.GetFiles(FixturesDirectory(), "case_*.json")
            .OrderBy(path => path, StringComparer.Ordinal)
            .Select(path => new object[] { Path.GetFileNameWithoutExtension(path)["case_".Length..] });

    [Theory]
    [MemberData(nameof(Cases))]
    public async Task NgRateChainMatchesCommittedGolden(string caseName)
    {
        string fixtures = FixturesDirectory();
        string json = await GenerateGoldenAsync(Path.Combine(fixtures, $"case_{caseName}.json"));

        string? outDir = Environment.GetEnvironmentVariable("BMES_NGRATE_GOLDEN_OUT");
        if (!string.IsNullOrWhiteSpace(outDir))
        {
            Directory.CreateDirectory(outDir);
            await File.WriteAllTextAsync(Path.Combine(outDir, $"golden_{caseName}.json"), json + "\n");
            return;
        }

        string goldenPath = Path.Combine(fixtures, $"golden_{caseName}.json");
        Assert.True(File.Exists(goldenPath), $"{goldenPath} is missing; run once with BMES_NGRATE_GOLDEN_OUT set.");
        Assert.Equal((await File.ReadAllTextAsync(goldenPath)).TrimEnd(), json);
    }

    private static async Task<string> GenerateGoldenAsync(string casePath)
    {
        // FormatDateHeader uses dt.ToString("MM/dd"), whose "/" is the current culture's date separator
        // ("-" on a ko-KR host). Pin the invariant culture (also for the report's thread-pool threads) so the
        // golden does not depend on the machine; the Python port writes the invariant "/".
        CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;
        CultureInfo.DefaultThreadCurrentCulture = CultureInfo.InvariantCulture;
        using JsonDocument doc = JsonDocument.Parse(await File.ReadAllTextAsync(casePath));
        JsonElement root = doc.RootElement;
        JsonElement req = root.GetProperty("request");
        var read = new JsonSerializerOptions { PropertyNameCaseInsensitive = true };

        DateTime start = DateTime.Parse(req.GetProperty("startDate").GetString()!);
        DateTime end = DateTime.Parse(req.GetProperty("endDate").GetString()!);
        List<ModelGroupRecord> groups = req.GetProperty("groups").Deserialize<List<ModelGroupRecord>>(read)!;
        var weeklySettings = req.GetProperty("weeklyFormSettings")
            .Deserialize<Dictionary<string, WeeklyReportFormSettingRecord>>(read)!;
        JsonElement settings = req.GetProperty("settings");

        // ── fetch: the NgRateService / BmesGateway steps after the HTTP call ────────────────────────────
        var serverRows = new List<Dictionary<string, string>>();
        foreach (string plant in Plants)
        {
            var plantRows = new List<Dictionary<string, string>>();
            bool failed = false;
            foreach (var (windowStart, windowEnd) in BmesToolRows.SplitPeriod(start, end))
            {
                Dictionary<string, object> parameters = BmesGateway.NgRecordParameters(plant, windowStart, windowEnd);
                BmesApiResult result = BmesToolRows.ParseExecuteResponse(FindRecording(root, parameters));
                if (result.Result != "S" && !result.IsEmpty)
                {
                    failed = true; // BmesApi.ExecuteAsync throws here; FetchNgRecordsAsync reports a warning and returns null
                    break;
                }
                plantRows.AddRange(BmesGateway.NgRecordRowsFromResult(result));
            }
            if (!failed)
                serverRows.AddRange(plantRows);
        }

        serverRows = (List<Dictionary<string, string>>)Private(typeof(NgRateService), "RemoveDuplicates", serverRows)!;
        HashSet<string> selected = groups
            .SelectMany(g => g.MidGroups).SelectMany(m => m.LineShifts)
            .Where(ls => !string.IsNullOrWhiteSpace(ls)).Select(ls => ls.Trim()).ToHashSet(StringComparer.Ordinal);
        List<Dictionary<string, string>> rows = (List<Dictionary<string, string>>)Private(
            typeof(NgRateService), "FilterRowsByLineShift", serverRows, selected)!;
        Assert.NotEmpty(rows);

        string Normalize(string? text) => (string)Private(typeof(NgRateService), "NormalizeText", text ?? string.Empty)!;
        var routing = settings.GetProperty("routingRows").EnumerateArray()
            .Select(r => new NgRateRoutingEntry(
                r.GetProperty("modelName").GetString() ?? "", r.GetProperty("processCode").GetString() ?? "",
                Normalize(r.GetProperty("processName").GetString()), Normalize(r.GetProperty("processType").GetString())))
            .ToList();
        var reasons = settings.GetProperty("reasonRows").EnumerateArray()
            .Select(r => new NgRateReasonEntry(
                Normalize(r.GetProperty("processName").GetString()), Normalize(r.GetProperty("ngName").GetString()),
                r.GetProperty("reason").GetString() ?? ""))
            .ToList();
        NgRateDataSet data = NgRateDataSet.Create(rows, routing, reasons);
        NgRateDataStore.Add(data);

        // ── the chain itself ──────────────────────────────────────────────────────────────────────────
        var settingsService = (NgRateSettingsService)RuntimeHelpers.GetUninitializedObject(typeof(NgRateSettingsService));
        var reportService = new NgRateReportService(settingsService);
        var dailyLog = new LogSink();
        var weeklyLog = new LogSink();
        var request = BmesReportRequest.Create(start, end, groups, weeklySettings);

        HierReports hierarchy = await HierReportBuilder.BuildAsync(
            reportService, data.Handle, groups, dailyLog, includeMidDetailReport: true);
        var dailyService = new BmesDailyReportCalculationService(null!, null!, reportService);
        DailyTabDto dailyTab = dailyService.Project(hierarchy, groups);
        var snapshot = new BmesDailyCalculationSnapshot
        {
            Hierarchy = hierarchy,
            TrendByMid = hierarchy.ByGroup!,
            Tab = dailyTab,
            SourceDbPath = data.Handle,
        };
        CauseMonthlyTabDto causeTab = new BmesCauseMonthlyCalculationService().Calculate(request, snapshot);
        BmesWeeklyCalculationSnapshot weekly = await new BmesWeeklyReportCalculationService(reportService)
            .CalculateAsync(request, snapshot, weeklySettings, weeklyLog, CancellationToken.None);

        JsonSerializerOptions write = new(BmesReportJson.SerializerOptions) { WriteIndented = false };
        var golden = new JsonObject
        {
            ["case"] = Path.GetFileNameWithoutExtension(casePath)["case_".Length..],
            ["dailyTab"] = JsonSerializer.SerializeToNode(dailyTab, write),
            ["causeMonthlyTab"] = JsonSerializer.SerializeToNode(causeTab, write),
            ["weeklyTab"] = JsonSerializer.SerializeToNode(weekly.Tab, write),
            ["trendGroupSummary"] = JsonSerializer.SerializeToNode(hierarchy.ByGroup!.GroupSummary, write),
            ["logs"] = new JsonObject
            {
                ["daily"] = JsonSerializer.SerializeToNode(dailyLog.Normalized(), write),
                ["weekly"] = JsonSerializer.SerializeToNode(weeklyLog.Normalized(), write),
            },
        };
        return golden.ToJsonString(write);
    }

    /// <summary>The recorded answer whose parameters equal the call's (the Python FixtureToolClient rule).</summary>
    private static string FindRecording(JsonElement caseRoot, Dictionary<string, object> parameters)
    {
        foreach (JsonElement call in caseRoot.GetProperty("toolCalls").EnumerateArray())
        {
            JsonElement recorded = call.GetProperty("parameters");
            if (recorded.EnumerateObject().Count() == parameters.Count &&
                parameters.All(p => recorded.TryGetProperty(p.Key, out JsonElement v) &&
                                    v.ValueKind == JsonValueKind.String && v.GetString() == (string)p.Value))
                return call.GetProperty("payload").GetRawText();
        }
        throw new InvalidOperationException(
            "No recorded AI_TOOL_00055 answer for " + string.Join(", ", parameters.Select(p => $"{p.Key}={p.Value}")));
    }

    private static object? Private(Type type, string method, params object?[] args) =>
        type.GetMethod(method, BindingFlags.NonPublic | BindingFlags.Static)!.Invoke(null, args);

    private static string FixturesDirectory()
    {
        string? overridden = Environment.GetEnvironmentVariable("BMES_NGRATE_FIXTURES");
        if (!string.IsNullOrWhiteSpace(overridden))
            return overridden;
        for (var dir = new DirectoryInfo(AppContext.BaseDirectory); dir is not null; dir = dir.Parent)
        {
            string candidate = Path.Combine(dir.FullName, "agent-platform", "PortalGNLab", "tests", "ngrate", "fixtures");
            if (Directory.Exists(candidate))
                return candidate;
        }
        throw new DirectoryNotFoundException("agent-platform/PortalGNLab/tests/ngrate/fixtures not found above " + AppContext.BaseDirectory);
    }

    /// <summary>Collects progress lines (the reports run on thread-pool threads, so Progress&lt;T&gt; would reorder them).</summary>
    private sealed class LogSink : IProgress<string>
    {
        private readonly List<string> _lines = [];

        public void Report(string value)
        {
            lock (_lines)
                _lines.Add(value);
        }

        /// <summary>Order-independent view: timings and the data handle masked, lines of the report parts
        /// the Python port leaves out (Top10, Input/NG quantity tables) dropped, then sorted.</summary>
        public List<string> Normalized()
        {
            lock (_lines)
            {
                return _lines
                    .Where(line => !Regex.IsMatch(line, "Top 10|Worst 10|Input Qty|NG Qty"))
                    .Select(line => Regex.Replace(line, @"\d[\d,]* ms", "N ms"))
                    .Select(line => Regex.Replace(line, @"ngrate-data/\d{8}-\d{6}-\d+", "<handle>"))
                    .OrderBy(line => line, StringComparer.Ordinal)
                    .ToList();
            }
        }
    }
}
