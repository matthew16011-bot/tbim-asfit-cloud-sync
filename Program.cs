using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using AsfitSummaryTool;
using ClosedXML.Excel;

Console.OutputEncoding = Encoding.UTF8;

bool isCloudMode = args.Any(a => a.Equals("--cloud", StringComparison.OrdinalIgnoreCase));
string[] posArgs = args.Where(a => !a.StartsWith("--", StringComparison.Ordinal)).ToArray();

string excelDir = @"C:\Tool\Antigravity\TBIM\Excel";
string pdfRoot = @"C:\Tool\Antigravity\TBIM\PDF";
string workTempDir = Path.Combine(Path.GetTempPath(), "AsfitSummaryTool_Cloud");

string asfitPath;
string explicitTbimArg = posArgs.Length > 1 && !string.IsNullOrWhiteSpace(posArgs[1]) ? posArgs[1] : "";
string tbimPath;
string outputPath;
string dashboardPath;

var localFilesByCore = new Dictionary<string, List<LocalDrawingFile>>(StringComparer.OrdinalIgnoreCase);
var allLocalFiles = new List<LocalDrawingFile>();

if (isCloudMode)
{
    Directory.CreateDirectory(workTempDir);
    string? spMarkupUrl = Environment.GetEnvironmentVariable("SP_MARKUP_URL");
    string? spCwUrl = Environment.GetEnvironmentVariable("SP_CW_URL");
    string? spBmeUrl = Environment.GetEnvironmentVariable("SP_BME_URL");
    string? spBelUrl = Environment.GetEnvironmentVariable("SP_BEL_URL");

    asfitPath = Path.Combine(workTempDir, "As-fit Drawings Markup Status_updated.xlsx");
    await CloudSync.DownloadMergedExcelAsync(asfitPath, spMarkupUrl);

    // If running on Windows with local TBIM\Excel available, also refresh the local copy!
    if (OperatingSystem.IsWindows() && Directory.Exists(excelDir))
    {
        try { File.Copy(asfitPath, Path.Combine(excelDir, "As-fit Drawings Markup Status_updated.xlsx"), overwrite: true); } catch { }
    }

    var remoteFiles = await CloudSync.CrawlAllReferenceDrawingsAsync(spCwUrl, spBmeUrl, spBelUrl);
    foreach (var (rel, fn) in remoteFiles)
    {
        string ext = Path.GetExtension(fn).ToLowerInvariant();
        var cores = ExtractCoreDrawings(fn);
        if (cores.Count == 0)
        {
            allLocalFiles.Add(new LocalDrawingFile
            {
                FullPath = rel, RelativePath = rel, FileName = fn, Extension = ext, CoreDrawing = ""
            });
            continue;
        }
        foreach (string core in cores)
        {
            var ldf = new LocalDrawingFile
            {
                FullPath = rel, RelativePath = rel, FileName = fn, Extension = ext, CoreDrawing = core
            };
            if (!localFilesByCore.TryGetValue(core, out var list))
            {
                list = [];
                localFilesByCore[core] = list;
            }
            list.Add(ldf);
            allLocalFiles.Add(ldf);
        }
    }

    pdfRoot = "SharePoint (CW + LTC BME + LTC BEL)";
    tbimPath = asfitPath;
    string outDir = OperatingSystem.IsWindows() && Directory.Exists(excelDir) ? excelDir : workTempDir;
    outputPath = Path.Combine(outDir, "Asfit_Drawing_Summary.xlsx");
    dashboardPath = Path.Combine(outDir, "Asfit_Drawing_Dashboard.html");
}
else
{
    string defaultAsfitUpdated = Path.Combine(excelDir, "As-fit Drawings Markup Status_updated.xlsx");
    string defaultAsfitLegacy = Path.Combine(excelDir, "As-fit Drawings Markup Status.xlsx");
    asfitPath = posArgs.Length > 0 && !string.IsNullOrWhiteSpace(posArgs[0])
        ? posArgs[0]
        : (File.Exists(defaultAsfitUpdated) ? defaultAsfitUpdated : defaultAsfitLegacy);
    tbimPath = !string.IsNullOrWhiteSpace(explicitTbimArg)
        ? explicitTbimArg
        : Path.Combine(excelDir, "TBIM Data Sheets for Plant Room Markup.xlsx");
    outputPath = posArgs.Length > 2 && !string.IsNullOrWhiteSpace(posArgs[2])
        ? posArgs[2]
        : Path.Combine(excelDir, "Asfit_Drawing_Summary.xlsx");
    dashboardPath = posArgs.Length > 3 && !string.IsNullOrWhiteSpace(posArgs[3])
        ? posArgs[3]
        : Path.Combine(Path.GetDirectoryName(outputPath) ?? excelDir, "Asfit_Drawing_Dashboard.html");
    if (posArgs.Length > 4 && !string.IsNullOrWhiteSpace(posArgs[4]))
        pdfRoot = posArgs[4];

    if (!File.Exists(asfitPath))
    {
        Console.Error.WriteLine($"ERROR: As-fit workbook not found: {asfitPath}");
        return 1;
    }

    // 0. Index local PDF & DWG drawing files under TBIM\PDF
    if (Directory.Exists(pdfRoot))
    {
        foreach (string fp in Directory.EnumerateFiles(pdfRoot, "*.*", SearchOption.AllDirectories))
        {
            string ext = Path.GetExtension(fp).ToLowerInvariant();
            if (ext != ".pdf" && ext != ".dwg") continue;
            string fn = Path.GetFileName(fp);
            string rel = Path.GetRelativePath(pdfRoot, fp);
            var cores = ExtractCoreDrawings(fn);
            if (cores.Count == 0)
            {
                allLocalFiles.Add(new LocalDrawingFile
                {
                    FullPath = fp, RelativePath = rel, FileName = fn, Extension = ext, CoreDrawing = ""
                });
                continue;
            }
            foreach (string core in cores)
            {
                var ldf = new LocalDrawingFile
                {
                    FullPath = fp, RelativePath = rel, FileName = fn, Extension = ext, CoreDrawing = core
                };
                if (!localFilesByCore.TryGetValue(core, out var list))
                {
                    list = [];
                    localFilesByCore[core] = list;
                }
                list.Add(ldf);
                allLocalFiles.Add(ldf);
            }
        }
    }
}

using var asfitStream = new FileStream(asfitPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
using var asfitWb = new XLWorkbook(asfitStream);

// Prefer embedded "Scan Link" sheet inside merged As-fit workbook when present (unless a different TBIM workbook was explicitly passed)
var embeddedScanLinkSheet = asfitWb.Worksheets.FirstOrDefault(w =>
    w.Name.Equals("Scan Link", StringComparison.OrdinalIgnoreCase)
    || w.Name.Contains("Scan Link", StringComparison.OrdinalIgnoreCase));

bool useEmbeddedScanLink = embeddedScanLinkSheet != null
    && (string.IsNullOrWhiteSpace(explicitTbimArg)
        || Path.GetFullPath(explicitTbimArg).Equals(Path.GetFullPath(asfitPath), StringComparison.OrdinalIgnoreCase));

FileStream? tbimStream = null;
XLWorkbook? tbimWb = null;
IXLWorksheet tbimSheet;
string tbimSourceDisplay;

if (useEmbeddedScanLink)
{
    tbimSheet = embeddedScanLinkSheet!;
    tbimSourceDisplay = $"{Path.GetFileName(asfitPath)} [{tbimSheet.Name}]";
    tbimPath = asfitPath;
}
else
{
    if (!File.Exists(tbimPath))
    {
        Console.Error.WriteLine($"ERROR: TBIM workbook not found (and no 'Scan Link' sheet in As-fit workbook): {tbimPath}");
        return 1;
    }
    tbimStream = new FileStream(tbimPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
    tbimWb = new XLWorkbook(tbimStream);
    tbimSheet = tbimWb.Worksheets.First();
    tbimSourceDisplay = Path.GetFileName(tbimPath);
}

// 1. Read optional Room List lookup from "LTC  (Room List)"
var roomListLookup = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
var roomListSheet = asfitWb.Worksheets.FirstOrDefault(w => w.Name.Contains("Room List", StringComparison.OrdinalIgnoreCase));
if (roomListSheet != null)
{
    int lastR = roomListSheet.LastRowUsed()?.RowNumber() ?? 0;
    for (int r = 2; r <= lastR; r++)
    {
        string rm = CleanStr(roomListSheet.Cell(r, 3).GetFormattedString());
        string desc = CleanStr(roomListSheet.Cell(r, 4).GetFormattedString());
        string dwgRef1 = CleanStr(roomListSheet.Cell(r, 5).GetFormattedString());
        string dwgRef2 = CleanStr(roomListSheet.Cell(r, 11).GetFormattedString());
        if (!string.IsNullOrWhiteSpace(rm))
        {
            foreach (var code in ExtractRoomCodes(rm))
            {
                if (!roomListLookup.ContainsKey(code))
                {
                    var refs = new[] { dwgRef1, dwgRef2 }
                        .Where(s => !string.IsNullOrWhiteSpace(s) && s != "0" && !s.Equals("N/A", StringComparison.OrdinalIgnoreCase))
                        .Distinct();
                    string info = desc + (refs.Any() ? $" ({string.Join(", ", refs)})" : "");
                    roomListLookup[code] = info.Trim();
                }
            }
        }
    }
}

// 2. Parse TBIM Point Cloud Links (from embedded "Scan Link" sheet or standalone TBIM workbook, Row >= 10)
var tbimEntries = new List<TbimLinkEntry>();
int tbimLastRow = tbimSheet.LastRowUsed()?.RowNumber() ?? 0;
for (int r = 10; r <= tbimLastRow; r++)
{
    var cellD = tbimSheet.Cell(r, 4);
    string dText = cellD.GetFormattedString().Trim();
    string dLink = cellD.HasHyperlink ? (cellD.GetHyperlink().ExternalAddress?.ToString() ?? "") : "";
    var urls = ExtractUrls($"{dText} {dLink}");
    if (urls.Count == 0) continue;

    string aVal = FormatDateCell(tbimSheet.Cell(r, 1));
    string bVal = CleanMultiline(tbimSheet.Cell(r, 2).GetFormattedString());
    string cVal = CleanMultiline(tbimSheet.Cell(r, 3).GetFormattedString());
    string eVal = CleanMultiline(tbimSheet.Cell(r, 5).GetFormattedString());
    string fVal = CleanMultiline(tbimSheet.Cell(r, 6).GetFormattedString());
    string gVal = CleanMultiline(tbimSheet.Cell(r, 7).GetFormattedString());

    var coreDwgs = ExtractCoreDrawings(bVal);
    var roomCodes = ExtractRoomCodes($"{cVal} {dText}");
    var suspectedRoomCodes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

    if (bVal.Contains("入錯") || bVal.Contains("?"))
    {
        foreach (var rc in ExtractRoomCodes(bVal))
            suspectedRoomCodes.Add(rc);
    }
    else
    {
        foreach (var rc in ExtractRoomCodes(bVal))
            roomCodes.Add(rc);
    }

    tbimEntries.Add(new TbimLinkEntry
    {
        Row = r,
        ScannedDate = aVal,
        RawDrawingNo = bVal,
        RawRoomNo = cVal,
        Urls = urls,
        Password = eVal,
        Editor = fVal,
        Remark = gVal,
        CoreDrawings = coreDwgs,
        RoomCodes = roomCodes,
        SuspectedRoomCodes = suspectedRoomCodes
    });
}

// 3. Parse As-fit Drawings Markup Status across LTC, CW, Communal, DCS
string[] zones = ["LTC", "CW", "Communal", "DCS"];
var zoneAllDrawingCounts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
var plantRecords = new List<PlantroomRecord>();

foreach (string zone in zones)
{
    var ws = asfitWb.Worksheets.FirstOrDefault(w => w.Name.Equals(zone, StringComparison.OrdinalIgnoreCase));
    if (ws == null)
    {
        Console.WriteLine($"WARNING: Sheet '{zone}' not found in As-fit workbook.");
        zoneAllDrawingCounts[zone] = 0;
        continue;
    }

    var colMap = DetectColumns(ws, 4);
    int lastRow = ws.LastRowUsed()?.RowNumber() ?? 0;
    int allDwgs = 0;

    for (int r = 5; r <= lastRow; r++)
    {
        string typeRaw = CleanStr(GetCell(ws, r, colMap, "Type"));
        string dwgNo = CleanStr(GetCell(ws, r, colMap, "Drawings List"));
        if (string.IsNullOrWhiteSpace(typeRaw)) continue;
        if (!Regex.IsMatch(typeRaw, @"^(Plantroom|Layout|Cabinet|Schematic|Diagram)$", RegexOptions.IgnoreCase))
            continue;

        allDwgs++;
        if (!typeRaw.Equals("Plantroom", StringComparison.OrdinalIgnoreCase))
            continue;

        string trade = CleanStr(GetCell(ws, r, colMap, "Trade"));
        string batch = CleanStr(GetCell(ws, r, colMap, "Batch"));
        string title = CleanMultiline(GetCell(ws, r, colMap, "Drawing Title"));
        string teams = CleanStr(GetCell(ws, r, colMap, "Teams"));
        string hand = FormatDateCell(ws.Cell(r, colMap["Hand"]));
        string pc = FormatDateCell(ws.Cell(r, colMap["PointCloud"]));
        string sent = FormatDateCell(ws.Cell(r, colMap["SentToBim"]));
        string recv = FormatDateCell(ws.Cell(r, colMap["RecvFromBim"]));
        string sub = FormatDateCell(ws.Cell(r, colMap["Submission"]));

        string coreDwg = NormalizeCoreDrawing(dwgNo);
        var rooms = ExtractRoomCodes(title);

        // Match local PDF/DWG file
        var matchedFiles = FindLocalDrawingFiles(coreDwg, title, localFilesByCore, allLocalFiles);
        bool hasDrawingFile = matchedFiles.Count > 0;
        // Prefer displaying .pdf paths first
        var orderedFiles = matchedFiles
            .OrderBy(f => f.Extension == ".pdf" ? 0 : 1)
            .ThenBy(f => f.RelativePath, StringComparer.OrdinalIgnoreCase)
            .ToList();
        string localFilesDisplay = orderedFiles.Count > 0
            ? string.Join(" ; ", orderedFiles.Where(f => f.Extension == ".pdf").DefaultIfEmpty(orderedFiles[0]).Select(f => f.RelativePath).Distinct())
            : "";

        // Match TBIM links
        var matchedExact = new List<TbimLinkEntry>();
        var matchedSuspected = new List<TbimLinkEntry>();

        foreach (var te in tbimEntries)
        {
            bool exactHit = false;
            bool suspectedHit = false;

            if (!string.IsNullOrWhiteSpace(coreDwg) && te.CoreDrawings.Contains(coreDwg))
                exactHit = true;

            if (!exactHit && rooms.Count > 0 && te.RoomCodes.Count > 0)
            {
                if (rooms.Any(rc => te.RoomCodes.Contains(rc)))
                    exactHit = true;
            }

            if (!exactHit && rooms.Count > 0)
            {
                foreach (var rc in rooms)
                {
                    if (te.RoomCodes.Any(trc => IsRoomSuffixMatch(rc, trc)))
                    {
                        if (!string.IsNullOrWhiteSpace(te.Editor) || !string.IsNullOrWhiteSpace(pc) || !string.IsNullOrWhiteSpace(hand))
                            exactHit = true;
                        else
                            suspectedHit = true;
                        break;
                    }
                }
            }

            if (!exactHit && !suspectedHit && rooms.Count > 0 && te.SuspectedRoomCodes.Count > 0)
            {
                if (rooms.Any(rc => te.SuspectedRoomCodes.Contains(rc)))
                    suspectedHit = true;
            }

            if (exactHit)
            {
                matchedExact.Add(te);
                te.ExactMatches.Add($"{zone} R{r} ({dwgNo})");
            }
            else if (suspectedHit)
            {
                matchedSuspected.Add(te);
                te.SuspectedMatches.Add($"{zone} R{r} ({dwgNo})");
            }
        }

        // Determine completion status
        bool isOngoingAsfit = Regex.IsMatch(hand, @"on\s*going", RegexOptions.IgnoreCase);
        bool isDoneAsfit = !string.IsNullOrWhiteSpace(hand) && !isOngoingAsfit;

        string tbimEditorCombined = string.Join(" ; ", matchedExact.Select(m => m.Editor).Where(s => !string.IsNullOrWhiteSpace(s)).Distinct());
        bool isDoneTbim = Regex.IsMatch(tbimEditorCombined, @"submitted|checked\s+no\s+change", RegexOptions.IgnoreCase);
        bool isOngoingTbim = !isDoneTbim && Regex.IsMatch(tbimEditorCombined, @"ongoing|on\s*going", RegexOptions.IgnoreCase);

        string overallStatus;
        if (isDoneAsfit) overallStatus = "Done (As-fit)";
        else if (isDoneTbim) overallStatus = "Done (TBIM已交待更新As-fit)";
        else if (isOngoingAsfit || isOngoingTbim) overallStatus = "Ongoing";
        else overallStatus = "Not Started";

        bool isDoneAny = isDoneAsfit || isDoneTbim;
        bool hasExactLink = matchedExact.Count > 0;
        bool hasSuspectedLink = !hasExactLink && matchedSuspected.Count > 0;
        bool hasAsfitPcOnly = !hasExactLink && !hasSuspectedLink && !string.IsNullOrWhiteSpace(pc);

        // 2x2 Resource Matrix (Has Local Drawing PDF/DWG vs Has 3D Point Cloud Link)
        string resourceStatus = (hasDrawingFile, hasExactLink) switch
        {
            (true, true) => "有圖有Link",
            (true, false) => "有圖無Link",
            (false, true) => "有Link無圖",
            (false, false) => "兩樣都無"
        };

        string linkStatus = hasExactLink ? "有Link"
            : hasSuspectedLink ? "疑似有Link (需核實)"
            : hasAsfitPcOnly ? "僅As-fit有掃描日期 (TBIM無Link)"
            : "無Link";

        // Undone Reason / Primary Classification
        string undoneReason;
        if (isDoneAsfit)
            undoneReason = "已完成";
        else if (isDoneTbim)
            undoneReason = "TBIM已交待更新";
        else if (isOngoingAsfit || isOngoingTbim)
            undoneReason = "進行中 (Ongoing)";
        else if (hasDrawingFile && hasExactLink)
            undoneReason = "有圖有Link (可即時做)";
        else if (hasDrawingFile && !hasExactLink)
            undoneReason = "有圖無Link";
        else if (!hasDrawingFile && hasExactLink)
            undoneReason = "有Link無圖";
        else
            undoneReason = "兩樣都無";

        var linksToUse = hasExactLink ? matchedExact : matchedSuspected;
        string primaryUrl = linksToUse.SelectMany(m => m.Urls).FirstOrDefault() ?? "";
        string allUrlsText = string.Join("\n", linksToUse.SelectMany(m => m.Urls).Distinct());
        string tbimRowsText = string.Join(", ", linksToUse.Select(m => $"R{m.Row}"));
        string passwordText = string.Join(", ", linksToUse.Select(m => m.Password).Where(s => !string.IsNullOrWhiteSpace(s)).Distinct());
        string noteText = hasSuspectedLink
            ? string.Join(" ; ", matchedSuspected.Select(m => $"TBIM R{m.Row}: Room={m.RawRoomNo}, Note={m.RawDrawingNo}"))
            : "";

        plantRecords.Add(new PlantroomRecord
        {
            Zone = zone,
            AsfitRow = r,
            Trade = trade,
            Batch = batch,
            DrawingNo = dwgNo,
            DrawingTitle = title,
            ExtractedRooms = string.Join(", ", rooms.OrderBy(x => x)),
            Teams = teams,
            HandMarkup = hand,
            PointCloudDate = pc,
            SentToBim = sent,
            RecvFromBim = recv,
            Submission = sub,
            TbimRows = tbimRowsText,
            TbimEditor = tbimEditorCombined,
            PrimaryUrl = primaryUrl,
            AllUrls = allUrlsText,
            Password = passwordText,
            HasDrawingFile = hasDrawingFile,
            LocalDrawingFiles = localFilesDisplay,
            HasExactLink = hasExactLink,
            HasSuspectedLink = hasSuspectedLink,
            HasAsfitPcDateOnly = hasAsfitPcOnly,
            OverallStatus = overallStatus,
            IsDone = isDoneAny,
            ResourceStatus = resourceStatus,
            LinkStatus = linkStatus,
            UndoneReason = undoneReason,
            Note = noteText
        });
    }

    zoneAllDrawingCounts[zone] = allDwgs;
}

// 4. Extra TBIM links not matching any As-fit Plantroom drawing
var extraLinks = tbimEntries
    .Where(t => t.ExactMatches.Count == 0)
    .Select(te =>
    {
        var (cat, remark) = ClassifyUnmatchedLink(te, roomListLookup);
        return new ExtraLinkRecord
        {
            TbimRow = te.Row,
            ScannedDate = te.ScannedDate,
            RoomNo = te.RawRoomNo,
            DrawingNote = te.RawDrawingNo,
            PrimaryUrl = te.Urls.FirstOrDefault() ?? "",
            AllUrls = string.Join("\n", te.Urls),
            Password = te.Password,
            Editor = te.Editor,
            Category = cat,
            Remark = remark
        };
    })
    .ToList();

string generatedAt = DateTimeOffset.UtcNow.ToOffset(TimeSpan.FromHours(8)).ToString("yyyy-MM-dd HH:mm");

// 5. Build Output Excel Workbook
using var outWb = new XLWorkbook();
outWb.Style.Font.FontName = "Microsoft JhengHei";
outWb.Style.Font.FontSize = 10;

BuildSummarySheet(outWb, zones, zoneAllDrawingCounts, asfitPath, tbimSourceDisplay, pdfRoot, generatedAt);
BuildAllPlantroomSheet(outWb, plantRecords);
BuildDoneSheet(outWb, plantRecords.Where(p => p.IsDone).ToList());
BuildUndoneBreakdownSheet(outWb, "Has_Drawing_No_Link", "有圖無 Link 清單", "#C55A11", plantRecords.Where(p => p.ResourceStatus == "有圖無Link").ToList());
BuildUndoneBreakdownSheet(outWb, "Has_Link_No_Drawing_PDF", "有 Link 無圖紙 PDF 清單", "#7030A0", plantRecords.Where(p => p.ResourceStatus == "有Link無圖").ToList());
BuildUndoneBreakdownSheet(outWb, "Neither_Drawing_Nor_Link", "兩樣都無清單 (無PDF且無Link)", "#595959", plantRecords.Where(p => p.ResourceStatus == "兩樣都無").ToList());
BuildExtraLinksSheet(outWb, extraLinks);

string savedPath = outputPath;
try
{
    outWb.SaveAs(savedPath);
}
catch (IOException)
{
    string dir = Path.GetDirectoryName(outputPath) ?? excelDir;
    string name = Path.GetFileNameWithoutExtension(outputPath);
    savedPath = Path.Combine(dir, $"{name}_{DateTime.Now:yyyyMMdd_HHmm}.xlsx");
    outWb.SaveAs(savedPath);
    Console.WriteLine($"NOTE: Default Excel output was open/locked; saved to: {savedPath}");
}

// 6. Generate Interactive HTML Dashboard
DashboardGenerator.Generate(
    dashboardPath,
    generatedAt,
    Path.GetFileName(asfitPath),
    tbimSourceDisplay,
    pdfRoot,
    zones,
    zoneAllDrawingCounts,
    plantRecords,
    extraLinks);

// 6b. Generate AES-256-GCM Encrypted Publishable HTML for Web Hosting (Cloudflare)
string toolProjectDir = Directory.Exists(@"C:\Tool\Antigravity\Tools\AsfitSummaryTool")
    ? @"C:\Tool\Antigravity\Tools\AsfitSummaryTool"
    : Directory.GetCurrentDirectory();
string publishHtmlPath = Path.Combine(toolProjectDir, "publish", "index.html");
string cfConfigPath = Path.Combine(toolProjectDir, "cloudflare-config.json");
string publishPassword = Environment.GetEnvironmentVariable("DASHBOARD_PASSWORD")
    ?? Environment.GetEnvironmentVariable("ASFIT_DASHBOARD_PASSWORD")
    ?? "tbim20261115";
string cfAccountId = Environment.GetEnvironmentVariable("CF_ACCOUNT_ID") ?? "";
string cfApiToken = Environment.GetEnvironmentVariable("CF_API_TOKEN") ?? "";
string cfWorkerName = Environment.GetEnvironmentVariable("CF_WORKER_NAME") ?? "tbim-asfit-dashboard";
bool cfEnabled = !string.IsNullOrWhiteSpace(cfAccountId) && !string.IsNullOrWhiteSpace(cfApiToken);

if (File.Exists(cfConfigPath))
{
    try
    {
        using var doc = System.Text.Json.JsonDocument.Parse(File.ReadAllText(cfConfigPath, Encoding.UTF8));
        var root = doc.RootElement;
        if (string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("DASHBOARD_PASSWORD"))
            && root.TryGetProperty("Password", out var pwdEl)
            && !string.IsNullOrWhiteSpace(pwdEl.GetString()))
            publishPassword = pwdEl.GetString()!;
        if (string.IsNullOrWhiteSpace(cfAccountId) && root.TryGetProperty("AccountId", out var accEl))
            cfAccountId = accEl.GetString() ?? "";
        if (string.IsNullOrWhiteSpace(cfApiToken) && root.TryGetProperty("ApiToken", out var tokEl))
            cfApiToken = tokEl.GetString() ?? "";
        if (string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable("CF_WORKER_NAME"))
            && root.TryGetProperty("WorkerName", out var wnEl)
            && !string.IsNullOrWhiteSpace(wnEl.GetString()))
            cfWorkerName = wnEl.GetString()!;
        if (!cfEnabled && root.TryGetProperty("Enabled", out var enEl) && enEl.ValueKind == System.Text.Json.JsonValueKind.True)
            cfEnabled = !string.IsNullOrWhiteSpace(cfAccountId) && !string.IsNullOrWhiteSpace(cfApiToken);
    }
    catch { /* fallback to env/defaults */ }
}
DashboardEncryptor.WriteEncryptedHtml(dashboardPath, publishHtmlPath, publishPassword, generatedAt);

if (isCloudMode && cfEnabled)
{
    await CloudSync.PublishToCloudflareWorkerAsync(publishHtmlPath, cfAccountId, cfApiToken, cfWorkerName);
}

tbimWb?.Dispose();
tbimStream?.Dispose();

// 7. Print Console Summary
Console.WriteLine("=============================================================================================================================");
Console.WriteLine($"Excel Summary:  {savedPath}");
Console.WriteLine($"HTML Dashboard: {dashboardPath}");
Console.WriteLine($"Web Publish:    {publishHtmlPath} (AES-256 encrypted)");
Console.WriteLine($"Generated At:   {generatedAt} | Local PDF/DWG indexed: {allLocalFiles.Count} files");
Console.WriteLine("=============================================================================================================================");
Console.WriteLine($"{"Zone",-9} | {"All",4} | {"Plant",5} | {"Done",4} | {"Sync",4} | {"Undone",6} | {"Ongng",5} | {"Ready(有圖有Link)",16} | {"有圖無Link",10} | {"有Link無圖",10} | {"兩樣都無",8}");
Console.WriteLine(new string('-', 125));
foreach (string z in zones)
{
    var list = plantRecords.Where(p => p.Zone == z).ToList();
    int done = list.Count(p => p.IsDone);
    int sync = list.Count(p => p.UndoneReason == "TBIM已交待更新");
    int undone = list.Count(p => !p.IsDone);
    int ong = list.Count(p => p.UndoneReason == "進行中 (Ongoing)");
    int ready = list.Count(p => p.UndoneReason == "有圖有Link (可即時做)");
    int noLink = list.Count(p => p.UndoneReason == "有圖無Link");
    int noPdf = list.Count(p => p.UndoneReason == "有Link無圖");
    int neither = list.Count(p => p.UndoneReason == "兩樣都無");
    Console.WriteLine($"{z,-9} | {zoneAllDrawingCounts[z],4} | {list.Count,5} | {done,4} | {sync,4} | {undone,6} | {ong,5} | {ready,16} | {noLink,10} | {noPdf,10} | {neither,8}");
}
{
    int allTot = zoneAllDrawingCounts.Values.Sum();
    int done = plantRecords.Count(p => p.IsDone);
    int sync = plantRecords.Count(p => p.UndoneReason == "TBIM已交待更新");
    int undone = plantRecords.Count(p => !p.IsDone);
    int ong = plantRecords.Count(p => p.UndoneReason == "進行中 (Ongoing)");
    int ready = plantRecords.Count(p => p.UndoneReason == "有圖有Link (可即時做)");
    int noLink = plantRecords.Count(p => p.UndoneReason == "有圖無Link");
    int noPdf = plantRecords.Count(p => p.UndoneReason == "有Link無圖");
    int neither = plantRecords.Count(p => p.UndoneReason == "兩樣都無");
    Console.WriteLine(new string('-', 125));
    Console.WriteLine($"{"TOTAL",-9} | {allTot,4} | {plantRecords.Count,5} | {done,4} | {sync,4} | {undone,6} | {ong,5} | {ready,16} | {noLink,10} | {noPdf,10} | {neither,8}");
}
Console.WriteLine($"\nTBIM Extra Links (not in As-fit Plantroom list): {extraLinks.Count}");
return 0;

// ======================= SHEET BUILDERS =======================

static void BuildSummarySheet(
    XLWorkbook wb,
    string[] zones,
    Dictionary<string, int> zoneAllCounts,
    string asfitPath,
    string tbimPath,
    string pdfRoot,
    string generatedAt)
{
    var ws = wb.Worksheets.Add("Summary");
    ws.ShowGridLines = true;

    ws.Range("A1:O1").Merge();
    ws.Cell("A1").Value = "As-fit Drawings Plantroom Markup Summary (LTC / CW / Communal / DCS)";
    ws.Cell("A1").Style.Font.Bold = true;
    ws.Cell("A1").Style.Font.FontSize = 14;
    ws.Cell("A1").Style.Font.FontColor = XLColor.White;
    ws.Cell("A1").Style.Fill.BackgroundColor = XLColor.FromHtml("#1F4E78");
    ws.Cell("A1").Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
    ws.Row(1).Height = 30;

    ws.Range("A2:O2").Merge();
    string srcText = tbimPath.StartsWith(Path.GetFileName(asfitPath), StringComparison.OrdinalIgnoreCase)
        ? tbimPath
        : $"{Path.GetFileName(asfitPath)} + {Path.GetFileName(tbimPath)}";
    ws.Cell("A2").Value = $"更新時間：{generatedAt}  |  來源：{srcText} + {pdfRoot}";
    ws.Cell("A2").Style.Font.FontSize = 9.5;
    ws.Cell("A2").Style.Font.FontColor = XLColor.FromHtml("#444444");
    ws.Cell("A2").Style.Fill.BackgroundColor = XLColor.FromHtml("#EDF2F8");
    ws.Row(2).Height = 20;

    ws.Range("A4:O4").Merge();
    ws.Cell("A4").Value = "一、Plantroom 圖紙進度與未做原因總覽（按分區，含本地 PDF 圖紙及 3D Link 核對）";
    ws.Cell("A4").Style.Font.Bold = true;
    ws.Cell("A4").Style.Font.FontSize = 11;
    ws.Cell("A4").Style.Font.FontColor = XLColor.FromHtml("#1F4E78");
    ws.Row(4).Height = 22;

    string[] headers =
    [
        "分區\n(Zone)",
        "全表圖紙\n(含Layout)",
        "Plantroom\n圖紙總數",
        "已做\n(As-fit已填)",
        "TBIM已交\n(待更新)",
        "合計已做\n(Done)",
        "完成率\n(%)",
        "合計未做\n(Not Done)",
        "未做：\n進行中",
        "未做：\n有圖有Link",
        "未做：\n有圖無Link",
        "未做：\n有Link無圖",
        "未做：\n兩樣都無",
        "全部 Plantroom\n有圖PDF數",
        "全部 Plantroom\n有3D Link數"
    ];

    for (int i = 0; i < headers.Length; i++)
    {
        var c = ws.Cell(5, i + 1);
        c.Value = headers[i];
        c.Style.Font.Bold = true;
        c.Style.Font.FontColor = XLColor.White;
        c.Style.Fill.BackgroundColor = i >= 8 && i <= 12 ? XLColor.FromHtml("#833C0C") : XLColor.FromHtml("#1F4E78");
        c.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        c.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        c.Style.Alignment.WrapText = true;
        c.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        c.Style.Border.OutsideBorderColor = XLColor.White;
    }
    ws.Row(5).Height = 34;

    // All_Plantroom columns: A=Zone, N=HasPDF(Yes/No), O=HasLink(Yes/No), R=OverallStatus, T=UndoneReason
    int startRow = 6;
    for (int idx = 0; idx < zones.Length; idx++)
    {
        int r = startRow + idx;
        string z = zones[idx];
        ws.Cell(r, 1).Value = z;
        ws.Cell(r, 1).Style.Font.Bold = true;
        ws.Cell(r, 2).Value = zoneAllCounts[z];
        ws.Cell(r, 3).FormulaA1 = $"COUNTIFS(All_Plantroom!$A:$A, A{r})";
        ws.Cell(r, 4).FormulaA1 = $"COUNTIFS(All_Plantroom!$A:$A, A{r}, All_Plantroom!$T:$T, \"已完成\")";
        ws.Cell(r, 5).FormulaA1 = $"COUNTIFS(All_Plantroom!$A:$A, A{r}, All_Plantroom!$T:$T, \"TBIM已交待更新\")";
        ws.Cell(r, 6).FormulaA1 = $"D{r}+E{r}";
        ws.Cell(r, 7).FormulaA1 = $"IF(C{r}=0,0,F{r}/C{r})";
        ws.Cell(r, 7).Style.NumberFormat.Format = "0.0%";
        ws.Cell(r, 8).FormulaA1 = $"C{r}-F{r}";
        ws.Cell(r, 9).FormulaA1 = $"COUNTIFS(All_Plantroom!$A:$A, A{r}, All_Plantroom!$T:$T, \"進行中 (Ongoing)\")";
        ws.Cell(r, 10).FormulaA1 = $"COUNTIFS(All_Plantroom!$A:$A, A{r}, All_Plantroom!$T:$T, \"有圖有Link (可即時做)\")";
        ws.Cell(r, 11).FormulaA1 = $"COUNTIFS(All_Plantroom!$A:$A, A{r}, All_Plantroom!$T:$T, \"有圖無Link\")";
        ws.Cell(r, 12).FormulaA1 = $"COUNTIFS(All_Plantroom!$A:$A, A{r}, All_Plantroom!$T:$T, \"有Link無圖\")";
        ws.Cell(r, 13).FormulaA1 = $"COUNTIFS(All_Plantroom!$A:$A, A{r}, All_Plantroom!$T:$T, \"兩樣都無\")";
        ws.Cell(r, 14).FormulaA1 = $"COUNTIFS(All_Plantroom!$A:$A, A{r}, All_Plantroom!$N:$N, \"Yes\")";
        ws.Cell(r, 15).FormulaA1 = $"COUNTIFS(All_Plantroom!$A:$A, A{r}, All_Plantroom!$O:$O, \"Yes\")";

        var rr = ws.Range(r, 1, r, 15);
        rr.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        rr.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        ws.Cell(r, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
        rr.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        rr.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
        rr.Style.Border.OutsideBorderColor = XLColor.FromHtml("#D9D9D9");
        rr.Style.Border.InsideBorderColor = XLColor.FromHtml("#D9D9D9");
        if (idx % 2 == 1) rr.Style.Fill.BackgroundColor = XLColor.FromHtml("#F7FAFC");

        ws.Cell(r, 6).Style.Fill.BackgroundColor = XLColor.FromHtml("#E2EFDA");
        ws.Cell(r, 6).Style.Font.Bold = true;
        ws.Cell(r, 8).Style.Fill.BackgroundColor = XLColor.FromHtml("#FCE4D6");
        ws.Cell(r, 8).Style.Font.Bold = true;
        ws.Cell(r, 10).Style.Fill.BackgroundColor = XLColor.FromHtml("#FFF2CC");
        ws.Cell(r, 11).Style.Fill.BackgroundColor = XLColor.FromHtml("#FCE4D6");
        ws.Cell(r, 12).Style.Fill.BackgroundColor = XLColor.FromHtml("#EFE2F8");
        ws.Cell(r, 13).Style.Fill.BackgroundColor = XLColor.FromHtml("#EDEDED");
        ws.Row(r).Height = 22;
    }

    int totRow = startRow + zones.Length;
    ws.Cell(totRow, 1).Value = "Total (總計)";
    for (int col = 2; col <= 15; col++)
    {
        string colL = XLHelper.GetColumnLetterFromNumber(col);
        if (col == 7)
        {
            ws.Cell(totRow, col).FormulaA1 = $"IF(C{totRow}=0,0,F{totRow}/C{totRow})";
            ws.Cell(totRow, col).Style.NumberFormat.Format = "0.0%";
        }
        else
        {
            ws.Cell(totRow, col).FormulaA1 = $"SUM({colL}{startRow}:{colL}{totRow - 1})";
        }
    }
    var totRange = ws.Range(totRow, 1, totRow, 15);
    totRange.Style.Font.Bold = true;
    totRange.Style.Fill.BackgroundColor = XLColor.FromHtml("#D9E1F2");
    totRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
    totRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
    ws.Cell(totRow, 1).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Left;
    totRange.Style.Border.TopBorder = XLBorderStyleValues.Medium;
    totRange.Style.Border.BottomBorder = XLBorderStyleValues.Double;
    totRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
    ws.Row(totRow).Height = 25;

    // Section 2: Extra Links not in As-fit Plantroom list
    int s2Row = totRow + 2;
    ws.Range(s2Row, 1, s2Row, 7).Merge();
    ws.Cell(s2Row, 1).Value = "二、TBIM 額外「有 Link 無對應 Plantroom 圖紙」項目摘要（詳見 Extra_TBIM_Links）";
    ws.Cell(s2Row, 1).Style.Font.Bold = true;
    ws.Cell(s2Row, 1).Style.Font.FontSize = 11;
    ws.Cell(s2Row, 1).Style.Font.FontColor = XLColor.FromHtml("#1F4E78");
    ws.Row(s2Row).Height = 22;

    int s2Hdr = s2Row + 1;
    ws.Cell(s2Hdr, 1).Value = "分類 (Category)";
    ws.Cell(s2Hdr, 2).Value = "數量";
    ws.Range(s2Hdr, 3, s2Hdr, 7).Merge();
    ws.Cell(s2Hdr, 3).Value = "說明";
    var s2HRange = ws.Range(s2Hdr, 1, s2Hdr, 7);
    s2HRange.Style.Font.Bold = true;
    s2HRange.Style.Font.FontColor = XLColor.White;
    s2HRange.Style.Fill.BackgroundColor = XLColor.FromHtml("#2F5597");
    ws.Row(s2Hdr).Height = 22;

    var s2Cats = new (string Key, string Desc)[]
    {
        ("疑似入錯房名 / 鄰近房號", "如 l02-p04-239 (疑似 DCS LB02-P03-239)、L005-P01-64A、LB1M-P04-210A"),
        ("找不到 / 無圖紙", "TBIM 表明確標註找不到或無圖紙的掃描連結"),
        ("非Plantroom / 一般房或Layout", "一般 BOH/FOH 房間、走廊、Control Room 或 Layout 圖紙範圍"),
        ("未配對房號", "TBIM 表未填圖號且房號未見於 As-fit 四區 Plantroom 清單")
    };

    for (int i = 0; i < s2Cats.Length; i++)
    {
        int r = s2Hdr + 1 + i;
        ws.Cell(r, 1).Value = s2Cats[i].Key;
        ws.Cell(r, 2).FormulaA1 = $"COUNTIF(Extra_TBIM_Links!$H:$H, \"{s2Cats[i].Key}\")";
        ws.Cell(r, 2).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        ws.Range(r, 3, r, 7).Merge();
        ws.Cell(r, 3).Value = s2Cats[i].Desc;
        var rr = ws.Range(r, 1, r, 7);
        rr.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        rr.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
        rr.Style.Border.OutsideBorderColor = XLColor.FromHtml("#D9D9D9");
        rr.Style.Border.InsideBorderColor = XLColor.FromHtml("#D9D9D9");
        ws.Row(r).Height = 21;
    }
    int s2Tot = s2Hdr + 1 + s2Cats.Length;
    ws.Cell(s2Tot, 1).Value = "合計 (Total)";
    ws.Cell(s2Tot, 2).FormulaA1 = $"SUM(B{s2Hdr + 1}:B{s2Tot - 1})";
    ws.Cell(s2Tot, 2).Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
    ws.Range(s2Tot, 3, s2Tot, 7).Merge();
    ws.Cell(s2Tot, 3).Value = "同步亦已整合至互動式網頁儀表板：Asfit_Drawing_Dashboard.html";
    var s2TotR = ws.Range(s2Tot, 1, s2Tot, 7);
    s2TotR.Style.Font.Bold = true;
    s2TotR.Style.Fill.BackgroundColor = XLColor.FromHtml("#D9E1F2");
    s2TotR.Style.Border.TopBorder = XLBorderStyleValues.Medium;
    s2TotR.Style.Border.BottomBorder = XLBorderStyleValues.Double;
    ws.Row(s2Tot).Height = 23;

    double[] widths = [26, 12, 12, 12, 12, 12, 10, 12, 11, 13, 13, 13, 12, 14, 14];
    for (int i = 0; i < widths.Length; i++) ws.Column(i + 1).Width = widths[i];
}

static void BuildAllPlantroomSheet(XLWorkbook wb, List<PlantroomRecord> records)
{
    var ws = wb.Worksheets.Add("All_Plantroom");
    string[] headers =
    [
        "Zone", "As-fit Row", "Trade", "Drawing No.", "Drawing Title",
        "Room No.", "Teams", "As-fit Hand Markup", "As-fit Point Cloud", "Sent to BIM",
        "TBIM Row", "TBIM Editor / Status", "Local PDF/DWG File",
        "Has PDF", "Has 3D Link", "3D Model Link", "Password",
        "Overall Status", "Resource Status", "Undone Reason / Action", "Remark / Check Note"
    ];
    WriteTableHeader(ws, headers, "#1F4E78");

    int r = 2;
    foreach (var rec in records)
    {
        ws.Cell(r, 1).Value = rec.Zone;
        ws.Cell(r, 2).Value = rec.AsfitRow;
        ws.Cell(r, 3).Value = rec.Trade;
        ws.Cell(r, 4).Value = rec.DrawingNo;
        ws.Cell(r, 5).Value = rec.DrawingTitle;
        ws.Cell(r, 6).Value = rec.ExtractedRooms;
        ws.Cell(r, 7).Value = rec.Teams;
        ws.Cell(r, 8).Value = rec.HandMarkup;
        ws.Cell(r, 9).Value = rec.PointCloudDate;
        ws.Cell(r, 10).Value = rec.SentToBim;
        ws.Cell(r, 11).Value = rec.TbimRows;
        ws.Cell(r, 12).Value = rec.TbimEditor;
        ws.Cell(r, 13).Value = rec.LocalDrawingFiles;
        ws.Cell(r, 14).Value = rec.HasDrawingFile ? "Yes" : "No";
        ws.Cell(r, 15).Value = rec.HasExactLink ? "Yes" : "No";
        SetLinkCell(ws.Cell(r, 16), rec.PrimaryUrl, rec.AllUrls);
        ws.Cell(r, 17).Value = rec.Password;
        ws.Cell(r, 18).Value = rec.OverallStatus;
        ws.Cell(r, 19).Value = rec.ResourceStatus;
        ws.Cell(r, 20).Value = rec.UndoneReason;
        ws.Cell(r, 21).Value = rec.Note;

        StyleStatusCell(ws.Cell(r, 18), rec.OverallStatus);
        StyleResourceCell(ws.Cell(r, 19), rec.ResourceStatus);
        StyleReasonCell(ws.Cell(r, 20), rec.UndoneReason);

        ws.Range(r, 1, r, headers.Length).Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        ws.Range(r, 1, r, headers.Length).Style.Border.InsideBorder = XLBorderStyleValues.Thin;
        ws.Range(r, 1, r, headers.Length).Style.Border.OutsideBorderColor = XLColor.FromHtml("#E0E0E0");
        ws.Range(r, 1, r, headers.Length).Style.Border.InsideBorderColor = XLColor.FromHtml("#E0E0E0");
        r++;
    }

    ws.SheetView.FreezeRows(1);
    if (r > 2) ws.Range(1, 1, r - 1, headers.Length).SetAutoFilter();
    double[] widths = [11, 10, 8, 36, 50, 18, 12, 15, 13, 12, 10, 22, 38, 9, 11, 40, 14, 24, 15, 22, 34];
    for (int i = 0; i < widths.Length; i++) ws.Column(i + 1).Width = widths[i];
}

static void BuildDoneSheet(XLWorkbook wb, List<PlantroomRecord> doneRecords)
{
    var ws = wb.Worksheets.Add("Done_Drawings");
    string[] headers =
    [
        "Zone", "As-fit Row", "Trade", "Drawing No.", "Drawing Title",
        "Room No.", "Teams", "As-fit Hand Markup", "As-fit Point Cloud", "Sent to BIM",
        "TBIM Editor", "Overall Status", "Resource Status", "Local PDF/DWG", "3D Model Link"
    ];
    WriteTableHeader(ws, headers, "#38761D");

    int r = 2;
    foreach (var rec in doneRecords)
    {
        ws.Cell(r, 1).Value = rec.Zone;
        ws.Cell(r, 2).Value = rec.AsfitRow;
        ws.Cell(r, 3).Value = rec.Trade;
        ws.Cell(r, 4).Value = rec.DrawingNo;
        ws.Cell(r, 5).Value = rec.DrawingTitle;
        ws.Cell(r, 6).Value = rec.ExtractedRooms;
        ws.Cell(r, 7).Value = rec.Teams;
        ws.Cell(r, 8).Value = rec.HandMarkup;
        ws.Cell(r, 9).Value = rec.PointCloudDate;
        ws.Cell(r, 10).Value = rec.SentToBim;
        ws.Cell(r, 11).Value = rec.TbimEditor;
        ws.Cell(r, 12).Value = rec.OverallStatus;
        ws.Cell(r, 13).Value = rec.ResourceStatus;
        ws.Cell(r, 14).Value = rec.LocalDrawingFiles;
        SetLinkCell(ws.Cell(r, 15), rec.PrimaryUrl, rec.AllUrls);
        StyleStatusCell(ws.Cell(r, 12), rec.OverallStatus);
        StyleResourceCell(ws.Cell(r, 13), rec.ResourceStatus);
        r++;
    }

    ws.SheetView.FreezeRows(1);
    if (r > 2) ws.Range(1, 1, r - 1, headers.Length).SetAutoFilter();
    double[] widths = [11, 10, 8, 36, 50, 18, 12, 15, 13, 12, 22, 24, 15, 36, 40];
    for (int i = 0; i < widths.Length; i++) ws.Column(i + 1).Width = widths[i];
}

static void BuildUndoneBreakdownSheet(XLWorkbook wb, string tabName, string _desc, string headerHex, List<PlantroomRecord> list)
{
    var ws = wb.Worksheets.Add(tabName);
    string[] headers =
    [
        "Zone", "As-fit Row", "Trade", "Drawing No.", "Drawing Title",
        "Room No.", "Overall Status", "Undone Reason", "Local PDF/DWG File",
        "3D Model Link", "Password", "As-fit PC Date", "Remark / Suspected Link"
    ];
    WriteTableHeader(ws, headers, headerHex);

    int r = 2;
    foreach (var rec in list)
    {
        ws.Cell(r, 1).Value = rec.Zone;
        ws.Cell(r, 2).Value = rec.AsfitRow;
        ws.Cell(r, 3).Value = rec.Trade;
        ws.Cell(r, 4).Value = rec.DrawingNo;
        ws.Cell(r, 5).Value = rec.DrawingTitle;
        ws.Cell(r, 6).Value = rec.ExtractedRooms;
        ws.Cell(r, 7).Value = rec.OverallStatus;
        ws.Cell(r, 8).Value = rec.UndoneReason;
        ws.Cell(r, 9).Value = rec.LocalDrawingFiles;
        SetLinkCell(ws.Cell(r, 10), rec.PrimaryUrl, rec.AllUrls);
        ws.Cell(r, 11).Value = rec.Password;
        ws.Cell(r, 12).Value = rec.PointCloudDate;
        ws.Cell(r, 13).Value = rec.Note;

        StyleStatusCell(ws.Cell(r, 7), rec.OverallStatus);
        StyleReasonCell(ws.Cell(r, 8), rec.UndoneReason);
        r++;
    }

    ws.SheetView.FreezeRows(1);
    if (r > 2) ws.Range(1, 1, r - 1, headers.Length).SetAutoFilter();
    double[] widths = [11, 10, 8, 36, 50, 18, 22, 22, 38, 40, 14, 13, 36];
    for (int i = 0; i < widths.Length; i++) ws.Column(i + 1).Width = widths[i];
}

static void BuildExtraLinksSheet(XLWorkbook wb, List<ExtraLinkRecord> extraLinks)
{
    var ws = wb.Worksheets.Add("Extra_TBIM_Links");
    string[] headers =
    [
        "TBIM Row", "Scanned Date", "Room No.", "TBIM Drawing No. / Note",
        "3D Model Link", "Password", "Editor", "Category", "Remark / Room List Reference"
    ];
    WriteTableHeader(ws, headers, "#7030A0");

    int r = 2;
    foreach (var e in extraLinks)
    {
        ws.Cell(r, 1).Value = e.TbimRow;
        ws.Cell(r, 2).Value = e.ScannedDate;
        ws.Cell(r, 3).Value = e.RoomNo;
        ws.Cell(r, 4).Value = e.DrawingNote;
        SetLinkCell(ws.Cell(r, 5), e.PrimaryUrl, e.AllUrls);
        ws.Cell(r, 6).Value = e.Password;
        ws.Cell(r, 7).Value = e.Editor;
        ws.Cell(r, 8).Value = e.Category;
        ws.Cell(r, 9).Value = e.Remark;
        r++;
    }

    ws.SheetView.FreezeRows(1);
    if (r > 2) ws.Range(1, 1, r - 1, headers.Length).SetAutoFilter();
    double[] widths = [10, 14, 24, 38, 46, 15, 22, 26, 46];
    for (int i = 0; i < widths.Length; i++) ws.Column(i + 1).Width = widths[i];
}

// ======================= MATCHING & STYLING HELPERS =======================

static List<LocalDrawingFile> FindLocalDrawingFiles(
    string coreDwg,
    string drawingTitle,
    Dictionary<string, List<LocalDrawingFile>> filesByCore,
    List<LocalDrawingFile> allLocalFiles)
{
    if (!string.IsNullOrWhiteSpace(coreDwg) && filesByCore.TryGetValue(coreDwg, out var exact))
        return exact;

    // Special fallback for non-standard filenames (e.g., "Pumpcell no. 22 & 28 CSD.pdf" matching "LB01 Pumpcell No.22&28")
    if (drawingTitle.Contains("Pumpcell", StringComparison.OrdinalIgnoreCase))
    {
        var nums = Regex.Matches(drawingTitle, @"\d+").Select(m => m.Value).ToList();
        var hits = allLocalFiles.Where(f =>
            f.FileName.Contains("Pumpcell", StringComparison.OrdinalIgnoreCase)
            && nums.Count >= 2
            && nums.Skip(1).All(n => f.FileName.Contains(n))).ToList();
        if (hits.Count > 0) return hits;
    }
    return [];
}

static void WriteTableHeader(IXLWorksheet ws, string[] headers, string hexBg)
{
    for (int i = 0; i < headers.Length; i++)
    {
        var c = ws.Cell(1, i + 1);
        c.Value = headers[i];
        c.Style.Font.Bold = true;
        c.Style.Font.FontColor = XLColor.White;
        c.Style.Fill.BackgroundColor = XLColor.FromHtml(hexBg);
        c.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        c.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        c.Style.Alignment.WrapText = true;
    }
    ws.Row(1).Height = 26;
}

static void SetLinkCell(IXLCell cell, string primaryUrl, string displayUrls)
{
    if (string.IsNullOrWhiteSpace(primaryUrl)) return;
    cell.Value = displayUrls;
    if (Uri.TryCreate(primaryUrl, UriKind.Absolute, out var uri))
    {
        cell.SetHyperlink(new XLHyperlink(uri));
        cell.Style.Font.FontColor = XLColor.FromHtml("#0563C1");
        cell.Style.Font.Underline = XLFontUnderlineValues.Single;
    }
}

static void StyleStatusCell(IXLCell cell, string status)
{
    if (status == "Done (As-fit)")
    {
        cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#E2EFDA");
        cell.Style.Font.FontColor = XLColor.FromHtml("#274E13");
        cell.Style.Font.Bold = true;
    }
    else if (status.StartsWith("Done (TBIM"))
    {
        cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#D9EAD3");
        cell.Style.Font.FontColor = XLColor.FromHtml("#1F4E78");
        cell.Style.Font.Bold = true;
    }
    else if (status == "Ongoing")
    {
        cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#DDEBF7");
        cell.Style.Font.FontColor = XLColor.FromHtml("#1F4E78");
        cell.Style.Font.Bold = true;
    }
    else
    {
        cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#F4F4F4");
        cell.Style.Font.FontColor = XLColor.FromHtml("#595959");
    }
}

static void StyleResourceCell(IXLCell cell, string res)
{
    switch (res)
    {
        case "有圖有Link":
            cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#E2EFDA");
            cell.Style.Font.FontColor = XLColor.FromHtml("#274E13");
            break;
        case "有圖無Link":
            cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#FCE4D6");
            cell.Style.Font.FontColor = XLColor.FromHtml("#833C0C");
            break;
        case "有Link無圖":
            cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#EFE2F8");
            cell.Style.Font.FontColor = XLColor.FromHtml("#5B2C6F");
            break;
        default:
            cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#EDEDED");
            cell.Style.Font.FontColor = XLColor.FromHtml("#595959");
            break;
    }
}

static void StyleReasonCell(IXLCell cell, string reason)
{
    switch (reason)
    {
        case "已完成":
            cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#E2EFDA");
            cell.Style.Font.FontColor = XLColor.FromHtml("#274E13");
            break;
        case "TBIM已交待更新":
            cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#CFE2F3");
            cell.Style.Font.FontColor = XLColor.FromHtml("#0B5394");
            cell.Style.Font.Bold = true;
            break;
        case "進行中 (Ongoing)":
            cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#DDEBF7");
            cell.Style.Font.FontColor = XLColor.FromHtml("#1F4E78");
            cell.Style.Font.Bold = true;
            break;
        case "有圖有Link (可即時做)":
            cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#FFE699");
            cell.Style.Font.FontColor = XLColor.FromHtml("#7F6000");
            cell.Style.Font.Bold = true;
            break;
        case "有圖無Link":
            cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#FCE4D6");
            cell.Style.Font.FontColor = XLColor.FromHtml("#833C0C");
            break;
        case "有Link無圖":
            cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#EFE2F8");
            cell.Style.Font.FontColor = XLColor.FromHtml("#5B2C6F");
            break;
        default:
            cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#EDEDED");
            cell.Style.Font.FontColor = XLColor.FromHtml("#595959");
            break;
    }
}

static (string Category, string Remark) ClassifyUnmatchedLink(TbimLinkEntry te, Dictionary<string, string> roomListLookup)
{
    var remarks = new List<string>();
    if (te.SuspectedMatches.Count > 0)
        remarks.Add($"疑似對應: {string.Join("; ", te.SuspectedMatches)}");

    foreach (var rc in te.RoomCodes)
    {
        if (roomListLookup.TryGetValue(rc, out var info) && !string.IsNullOrWhiteSpace(info))
            remarks.Add($"Room List ({rc}): {info}");
    }

    string combined = $"{te.RawDrawingNo} {te.Editor}";
    if (te.SuspectedMatches.Count > 0 || te.RawDrawingNo.Contains("入錯"))
        return ("疑似入錯房名 / 鄰近房號", string.Join(" | ", remarks));

    if (combined.Contains("找不到") || combined.Contains("無圖紙"))
        return ("找不到 / 無圖紙", string.Join(" | ", remarks));

    if (Regex.IsMatch(te.RawDrawingNo, @"DWG-\d{4}|ROOM|\bRM\b|CORRIDOR|OFFICE|AREA|GARAGE|LOBBY|STORAGE|WARDROBE|ZONE|SEF|MAF", RegexOptions.IgnoreCase)
        && !Regex.IsMatch(te.RawDrawingNo, @"^3A", RegexOptions.IgnoreCase))
    {
        return ("非Plantroom / 一般房或Layout", string.Join(" | ", remarks));
    }

    return ("未配對房號", string.Join(" | ", remarks));
}

static Dictionary<string, int> DetectColumns(IXLWorksheet ws, int headerRow)
{
    var map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase)
    {
        ["Trade"] = 3, ["Batch"] = 2, ["Drawings List"] = 4, ["Drawing Title"] = 5,
        ["Type"] = 6, ["Teams"] = 7, ["Hand"] = 8, ["PointCloud"] = 9,
        ["SentToBim"] = 10, ["RecvFromBim"] = 11, ["Submission"] = 12
    };

    int lastCol = Math.Min(ws.LastColumnUsed()?.ColumnNumber() ?? 14, 20);
    for (int c = 1; c <= lastCol; c++)
    {
        string h = CleanMultiline(ws.Cell(headerRow, c).GetFormattedString());
        if (h.Equals("Trade", StringComparison.OrdinalIgnoreCase)) map["Trade"] = c;
        else if (h.Equals("Batch", StringComparison.OrdinalIgnoreCase)) map["Batch"] = c;
        else if (h.Contains("Drawings List", StringComparison.OrdinalIgnoreCase)) map["Drawings List"] = c;
        else if (h.Contains("Drawing Title", StringComparison.OrdinalIgnoreCase)) map["Drawing Title"] = c;
        else if (h.Equals("Type", StringComparison.OrdinalIgnoreCase)) map["Type"] = c;
        else if (h.Contains("Teams", StringComparison.OrdinalIgnoreCase)) map["Teams"] = c;
        else if (h.Contains("by Hand", StringComparison.OrdinalIgnoreCase)) map["Hand"] = c;
        else if (h.Contains("Point Cloud", StringComparison.OrdinalIgnoreCase)) map["PointCloud"] = c;
        else if (h.Contains("Sent to BIM", StringComparison.OrdinalIgnoreCase)) map["SentToBim"] = c;
        else if (h.Contains("Received from", StringComparison.OrdinalIgnoreCase)) map["RecvFromBim"] = c;
        else if (h.Contains("Submission", StringComparison.OrdinalIgnoreCase)) map["Submission"] = c;
    }
    return map;
}

static string GetCell(IXLWorksheet ws, int row, Dictionary<string, int> map, string key)
    => map.TryGetValue(key, out int col) ? ws.Cell(row, col).GetFormattedString() : "";

static string CleanStr(string? s) => string.IsNullOrWhiteSpace(s) ? "" : s.Trim();

static string CleanMultiline(string? s)
    => string.IsNullOrWhiteSpace(s) ? "" : Regex.Replace(s.Trim(), @"[\r\n]+", " / ");

static string FormatDateCell(IXLCell cell)
{
    if (cell.IsEmpty()) return "";
    if (cell.DataType == XLDataType.DateTime)
        return cell.GetDateTime().ToString("yyyy-MM-dd");
    if (cell.DataType == XLDataType.Number)
    {
        double num = cell.GetDouble();
        if (num >= 20200101 && num <= 20351231)
        {
            string s8 = ((long)Math.Round(num)).ToString();
            if (DateTime.TryParseExact(s8, "yyyyMMdd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var dt8))
                return dt8.ToString("yyyy-MM-dd");
        }
        if (num > 40000 && num < 55000)
            return DateTime.FromOADate(num).ToString("yyyy-MM-dd");
        return num.ToString(CultureInfo.InvariantCulture);
    }
    string text = CleanMultiline(cell.GetFormattedString());
    if (Regex.IsMatch(text, @"^\d{8}$") && DateTime.TryParseExact(text, "yyyyMMdd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var dtText))
        return dtText.ToString("yyyy-MM-dd");
    return text;
}

static List<string> ExtractUrls(string text)
{
    var list = new List<string>();
    foreach (Match m in Regex.Matches(text, @"https?://[^\s,;]+", RegexOptions.IgnoreCase))
    {
        string u = m.Value.Trim().TrimEnd('/', ')', ']');
        if (!list.Contains(u, StringComparer.OrdinalIgnoreCase))
            list.Add(u);
    }
    return list;
}

static string NormalizeCoreDrawing(string dwg)
{
    if (string.IsNullOrWhiteSpace(dwg)) return "";
    string s = dwg.Trim().ToUpperInvariant().Replace('_', '-');
    s = Regex.Replace(s, @"-WS\d(-\d{2})?$", "");
    return s;
}

static HashSet<string> ExtractCoreDrawings(string text)
{
    var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    if (string.IsNullOrWhiteSpace(text)) return set;
    string u = text.ToUpperInvariant();
    foreach (Match m in Regex.Matches(u, @"3A[A-Z0-9]+[-_][A-Z]{3}[-_][A-Z]{3}[-_](?:DWG|CSD)[-_]\d{4}[-_][A-Z0-9]+[-_][A-Z0-9]+[-_]WS\d(?:[-_]\d{2})?"))
    {
        string core = NormalizeCoreDrawing(m.Value);
        if (!string.IsNullOrWhiteSpace(core)) set.Add(core);
    }
    return set;
}

static HashSet<string> ExtractRoomCodes(string text)
{
    var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    if (string.IsNullOrWhiteSpace(text)) return set;
    string u = Regex.Replace(text.ToUpperInvariant(), @"\s*-\s*", "-");

    foreach (Match m in Regex.Matches(u, @"(?<![A-Z0-9])(LB0[12]|LB1M|L00[0-6M]|L0[0-6])-(P\d{2}[A-Z]?)-(\d{2,3}[A-Z]?)(?:-(\d{2,3}[A-Z]?))?(?![A-Z0-9])"))
    {
        string lvl = NormalizeLevel(m.Groups[1].Value);
        string zone = m.Groups[2].Value;
        string r1 = PadRoomNum(m.Groups[3].Value);
        string r2 = m.Groups[4].Success ? PadRoomNum(m.Groups[4].Value) : "";

        set.Add($"{lvl}-{zone}-{r1}");
        if (!string.IsNullOrWhiteSpace(r2))
            set.Add($"{lvl}-{zone}-{r2}");
    }

    foreach (Match m in Regex.Matches(u, @"(?<![A-Z0-9])B[12]-[12]-\d{3}[A-Z]?(?![A-Z0-9])"))
        set.Add(m.Value);

    return set;
}

static bool IsRoomSuffixMatch(string asfitRoom, string tbimRoom)
{
    if (asfitRoom.Equals(tbimRoom, StringComparison.OrdinalIgnoreCase)) return true;
    string aBase = Regex.Replace(asfitRoom, @"[A-Z]$", "");
    string tBase = Regex.Replace(tbimRoom, @"[A-Z]$", "");
    return aBase.Equals(tBase, StringComparison.OrdinalIgnoreCase) && aBase.Length >= 8;
}

static string NormalizeLevel(string lvl)
{
    if (Regex.IsMatch(lvl, @"^L0([3-6])$")) return "L00" + lvl[2];
    if (lvl == "L00") return "L000";
    if (lvl == "L02") return "LB02";
    return lvl;
}

static string PadRoomNum(string num)
{
    var m = Regex.Match(num, @"^(\d{2})([A-Z]?)$");
    return m.Success ? $"0{m.Groups[1].Value}{m.Groups[2].Value}" : num;
}
