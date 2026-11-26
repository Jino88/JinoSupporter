using System.Reflection;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Nodes;
using Microsoft.Extensions.Configuration;
using PortalGNLAB.Web.Services;
using PortalGNLAB.Web.Services.BmesReports;
using PortalGNLAB.Web.Services.BmesReports.Contracts;
using Xunit;

namespace PortalGNLAB.Db.Tests;

/// <summary>
/// Golden values for the Python port of the F-COST chain (agent-platform/PortalGNLab/pgl/bmes_report/fcost_chain).
/// Feeds saved AI_TOOL_00001 answers (views P / G / V, tests/fcost/fixtures/&lt;name&gt;.input.json) through the real
/// .NET code - BmesGateway parsers, FCostReportService, BmesFCostReportCalculationService.ProjectDataset,
/// FCostCorePartsService snapshot, BmesKpiReportCalculationService - and compares the BmesReportJson output with
/// &lt;name&gt;.golden.json. No network and no BMES: the HTTP part (BmesApi.ExecuteAsync) is replaced by the saved answers,
/// and the orchestration that needs a login (FCostService.BackfillRawAsync, FetchRawSourceRowsAsync) is repeated here
/// step by step. Set FCOST_GOLDEN_WRITE=1 to rewrite the golden files from the .NET result.
/// </summary>
public sealed class BmesReportFCostGoldenTests : IDisposable
{
    private const BindingFlags Any = BindingFlags.Static | BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic;
    private readonly string _work = Path.Combine(Path.GetTempPath(), "fcost-golden-" + Guid.NewGuid().ToString("N"));

    public BmesReportFCostGoldenTests() => Directory.CreateDirectory(_work);

    public void Dispose()
    {
        Microsoft.Data.Sqlite.SqliteConnection.ClearAllPools();
        try { Directory.Delete(_work, recursive: true); } catch { }
    }

    [Theory]
    [InlineData("mixed")]
    [InlineData("degraded")]
    public async Task FCostChainMatchesGolden(string scenario)
    {
        string dir = FindFixtures();
        JsonNode input = JsonNode.Parse(File.ReadAllText(Path.Combine(dir, scenario + ".input.json")))!;
        JsonNode actual = await Calculate(input);

        string goldenPath = Path.Combine(dir, scenario + ".golden.json");
        if (Environment.GetEnvironmentVariable("FCOST_GOLDEN_WRITE") == "1")
        {
            File.WriteAllText(goldenPath, actual.ToJsonString(new JsonSerializerOptions
            {
                WriteIndented = true,
                Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
            }) + "\n");
        }
        JsonNode golden = JsonNode.Parse(File.ReadAllText(goldenPath))!;
        Assert.Equal(golden.ToJsonString(), actual.ToJsonString());
    }

    private async Task<JsonNode> Calculate(JsonNode input)
    {
        JsonNode request = input["request"]!;
        DateTime start = DateTime.Parse(request["startDate"]!.GetValue<string>());
        DateTime end = DateTime.Parse(request["endDate"]!.GetValue<string>());
        DateTime queryDate = end > DateTime.Today ? DateTime.Today : end;
        if (end > DateTime.Today) end = DateTime.Today;
        List<ModelGroupRecord> groups = JsonSerializer.Deserialize<List<ModelGroupRecord>>(
            request["groups"]!.ToJsonString(), new JsonSerializerOptions { PropertyNameCaseInsensitive = true })!;
        var recordings = input["tool"]!.AsArray().Select(node => (Params: node!["params"]!.AsObject(), Payload: node["payload"]!)).ToList();

        BmesApiResult Execute(Dictionary<string, string> parameters)
        {
            var hit = recordings.FirstOrDefault(r => parameters.All(p =>
                r.Params[p.Key]?.GetValue<string>() == p.Value) && r.Params.Count == parameters.Count);
            if (hit.Payload is null) throw new InvalidOperationException("no fixture " + string.Join(",", parameters.Values));
            BmesApiResult result = BmesToolRows.ParseExecuteResponse(hit.Payload.ToJsonString());
            // BmesApi.ExecuteAsync: S and "no result" pass, everything else throws.
            if (result.Result == "S" || result.IsEmpty) return result;
            throw new InvalidOperationException($"{result.ToolName}: {result.Message}");
        }

        // ── Core parts (orchestrator LoadCorePartsAsync) ─────────────────────────────
        FCostCorePartsKpiSnapshot? coreParts;
        try
        {
            string coreDb = Path.Combine(_work, "core.db");
            foreach (DateTime day in Call<List<DateTime>>(typeof(FCostCorePartsService), "BuildQueryDates", start, queryDate, 21))
            {
                try
                {
                    var parsed = BmesGateway.CorePartsFromResult(Execute(
                        new() { ["ZTYPE"] = "G", ["SDATE"] = day.ToString("yyyy-MM-dd"), ["ZGUBN"] = "D", ["FACCO"] = "GN" }));
                    FCostCorePartsService.SaveParsedToDatabase(coreDb, day, parsed);
                }
                catch (Exception) { }
            }
            coreParts = FCostCorePartsService.ReadKpiRangeSnapshot(coreDb, start, queryDate);
        }
        catch (Exception)
        {
            coreParts = null;
        }

        // ── Raw pulls (FCostService.BackfillRawAsync) and the range report ──────────
        string rawDb = Path.Combine(_work, "raw.db");
        Call<object?>(typeof(FCostService), "EnsureRawDb", rawDb);
        for (DateTime day = start; day <= end; day = day.AddDays(1))
        {
            try
            {
                var fetched = BmesGateway.FCostFromResult(Execute(
                    new() { ["ZTYPE"] = "P", ["SDATE"] = day.ToString("yyyy-MM-dd"), ["ZGUBN"] = "D", ["FACCO"] = "GN" }));
                Call<object?>(typeof(FCostService), "SaveRawSuccess", rawDb, day, fetched.Rows, fetched.Columns);
            }
            catch (Exception) { }
        }
        FCostReport report = await new FCostReportService(null!).GenerateRawRangeReportAsync(
            rawDb, start, end, groupsForSubGroupRollup: groups);

        // ── Raw material breakdown (LoadRawBreakdownAsync + FetchRawBreakdownAsync, view V) ──
        var warnings = new List<ReportIssueDto>();
        BmesFcostRawBreakdownResult? raw = null;
        List<int> indexes = Call<List<int>>(typeof(BmesFCostReportCalculationService), "LatestPeriodIndexes", report);
        List<BmesFcostRawBreakdownPeriod> periods = Call<List<BmesFcostRawBreakdownPeriod>>(
            typeof(BmesFCostReportCalculationService), "BuildRawPeriods", report, indexes);
        List<BmesFcostRawBreakdownLineShift> lineShifts = Call<List<BmesFcostRawBreakdownLineShift>>(
            typeof(BmesFCostReportCalculationService), "BuildRawLineShifts", (IReadOnlyList<ModelGroupRecord>)groups);
        if (periods.Count > 0 && lineShifts.Count > 0)
        {
            try
            {
                periods = periods.Where(p => !string.IsNullOrWhiteSpace(p.Key) && p.StartDate < p.EndDateExclusive).OrderBy(p => p.Ordinal).ToList();
                lineShifts = lineShifts.Where(l => !string.IsNullOrWhiteSpace(l.LineShift))
                    .GroupBy(l => l.LineShift.Trim(), StringComparer.OrdinalIgnoreCase)
                    .Select(g => g.First() with { LineShift = g.Key }).ToList();

                var keys = new HashSet<string>(periods.Select(p => p.Key), StringComparer.Ordinal);
                var source = new List<BmesFcostRawSourceRow>();
                foreach (var group in periods.GroupBy(p => p.Kind == "Week" ? "W" : p.Kind == "Month" ? "M" : null))
                {
                    if (group.Key is null) continue;
                    List<BmesFcostRawBreakdownPeriod> pending = group.OrderByDescending(p => p.StartDate).ToList();
                    while (pending.Count > 0)
                    {
                        BmesFcostRawBreakdownPeriod newest = pending[0];
                        DateTime sdate = newest.EndDateExclusive.Date.AddDays(-1);
                        if (sdate > DateTime.Today) sdate = DateTime.Today;
                        DateTime windowStart = BmesFcostActualService.RawWindowStart(group.Key, sdate);
                        source.AddRange(BmesGateway.FcostRawRowsFromResult(Execute(
                            new() { ["ZTYPE"] = "V", ["SDATE"] = sdate.ToString("yyyy-MM-dd"), ["ZGUBN"] = group.Key, ["FACCO"] = "GN" }))
                            .Where(r => keys.Contains(r.PeriodKey)));
                        pending.RemoveAll(p => p == newest || (p.StartDate >= windowStart && p.StartDate <= sdate));
                    }
                }

                var rowsByPeriod = BmesFcostActualService.BuildRawBreakdownRows(source, periods, lineShifts, "GN", "3200");
                var perPeriod = new Dictionary<string, BmesFcostRawBreakdownResult>(StringComparer.Ordinal);
                foreach (BmesFcostRawBreakdownPeriod period in periods)
                {
                    perPeriod[period.Key] = new BmesFcostRawBreakdownResult
                    {
                        Periods = [period],
                        Rows = rowsByPeriod.GetValueOrDefault(period.Key) ?? [],
                    };
                }
                raw = Call<BmesFcostRawBreakdownResult>(typeof(BmesFcostActualService), "MergeRawBreakdownResults", periods,
                    (IReadOnlyDictionary<string, BmesFcostRawBreakdownResult>)perPeriod);
            }
            catch (Exception)
            {
                warnings.Add(new ReportIssueDto("fcost-raw-breakdown-unavailable", "FCOST raw material breakdown is unavailable.", "fcost", true));
                raw = null;
            }
        }

        // ── NG Rate trend from the Daily stage, settings, dataset ───────────────────
        NgRateReportService.NgRateReport? trend = null;
        if (input["trend"] is JsonNode trendNode)
        {
            var summary = new Dictionary<string, List<NgRateReportService.SummaryPivotRow>>();
            foreach (var group in trendNode["groupSummary"]!.AsObject())
            {
                summary[group.Key] = group.Value!.AsArray().Select(row => new NgRateReportService.SummaryPivotRow
                {
                    ProcessType = row!["processType"]!.GetValue<string>(),
                    IsTotal = row["isTotal"]!.GetValue<bool>(),
                    Ppm = row["ppm"]!.AsObject().ToDictionary(p => p.Key, p => p.Value!.GetValue<double>()),
                }).ToList();
            }
            trend = new NgRateReportService.NgRateReport { GroupSummary = summary };
        }

        var config = new ConfigurationBuilder()
            .AddInMemoryCollection(new Dictionary<string, string?> { ["Database:Path"] = Path.Combine(_work, "settings.db") })
            .Build();
        var repository = new WebRepository(config);
        foreach (var setting in request["settings"]!.AsObject())
            repository.SetSetting(setting.Key, setting.Value!.ToString());

        var calc = new BmesFCostReportCalculationService(null!, null!, null!, null!, null!, null!, null!, repository);
        FCostDatasetDto dataset = calc.ProjectDataset(report, trend, groups, raw);
        var kpiPeriods = Call<IReadOnlyList<BmesFCostKpiPeriodValue>>(
            typeof(BmesFCostReportCalculationService), "BuildKpiPeriodValues", report, dataset);

        // ── KPI tab: IPG is always unavailable on the server ────────────────────────
        var kpiWarnings = new List<ReportIssueDto>();
        KpiTabDto kpi = new BmesKpiReportCalculationService().Calculate(
            new BmesFCostCalculationSnapshot
            {
                Report = report,
                ModelGroups = groups,
                KpiPeriods = kpiPeriods,
                Dataset = dataset,
                StartDate = DateOnly.FromDateTime(start),
                EndDate = DateOnly.FromDateTime(end),
                Warnings = warnings,
            },
            coreParts,
            null,
            DateOnly.Parse(request["endDate"]!.GetValue<string>()),
            kpiWarnings);

        JsonSerializerOptions options = BmesReportJson.SerializerOptions;
        return new JsonObject
        {
            ["fcostDataset"] = JsonSerializer.SerializeToNode(dataset, options),
            ["kpiTab"] = JsonSerializer.SerializeToNode(kpi, options),
            ["fcostWarnings"] = JsonSerializer.SerializeToNode(warnings, options),
            ["kpiWarnings"] = JsonSerializer.SerializeToNode(kpiWarnings, options),
        };
    }

    private static T Call<T>(Type type, string name, params object[] args)
    {
        MethodInfo method = type.GetMethods(Any).Single(m => m.Name == name);
        try
        {
            return (T)method.Invoke(null, args)!;
        }
        catch (TargetInvocationException ex) when (ex.InnerException is not null)
        {
            throw ex.InnerException;
        }
    }

    private static string FindFixtures()
    {
        for (DirectoryInfo? dir = new(AppContext.BaseDirectory); dir is not null; dir = dir.Parent)
        {
            string candidate = Path.Combine(dir.FullName, "agent-platform", "PortalGNLab", "tests", "fcost", "fixtures");
            if (Directory.Exists(candidate)) return candidate;
        }
        throw new DirectoryNotFoundException("agent-platform/PortalGNLab/tests/fcost/fixtures not found above " + AppContext.BaseDirectory);
    }
}
