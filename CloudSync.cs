using System.Net;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Web;

namespace AsfitSummaryTool;

public static class CloudSync
{
    public const string DefaultMarkupSubmissionUrl =
        "https://gammon-my.sharepoint.com/:f:/g/personal/leolui_gammonconstruction_com/IgAmIR3V7qJuQo1dr4DJj-0iAdQ_x0w7xxvyrmeTMKpKLAw?e=GdacdZ";

    public const string DefaultCwRefUrl =
        "https://gammon-my.sharepoint.com/:f:/g/personal/edwinliu_gammonconstruction_com/IgCMzYnrk2jnTpHkkAu32TBPAcUK8DnzEa_k1t3y868MQD8?e=3EqihX";

    public const string DefaultLtcBmeRefUrl =
        "https://gammon-my.sharepoint.com/:f:/g/personal/henrycheng_gammonconstruction_com/IgCBamcKd69LTKjldjjZKEVuAQ6b1p063cyc-6w83_Ya3Yc?e=qCcPTi";

    public const string DefaultLtcBelRefUrl =
        "https://gammon-my.sharepoint.com/:f:/g/personal/henrycheng_gammonconstruction_com/IgBbYYjZV2AzSZqGhZ60lZDdAcF1_BwzicMqJY9ksqr0n-s?e=RnXIDF";

    private sealed record SharePointSession(HttpClient Client, string SiteBase, string RootFolderRelativeUrl);

    private static async Task<SharePointSession> OpenAnonymousShareAsync(string shareUrl)
    {
        var cookies = new CookieContainer();
        var handler = new HttpClientHandler
        {
            CookieContainer = cookies,
            AllowAutoRedirect = true,
            MaxAutomaticRedirections = 10,
            AutomaticDecompression = DecompressionMethods.GZip | DecompressionMethods.Deflate
        };
        var client = new HttpClient(handler) { Timeout = TimeSpan.FromSeconds(60) };
        client.DefaultRequestHeaders.UserAgent.ParseAdd("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AsfitSummaryTool/1.0");

        using var resp = await client.GetAsync(shareUrl);
        resp.EnsureSuccessStatusCode();

        Uri finalUri = resp.RequestMessage?.RequestUri
            ?? throw new InvalidOperationException($"Could not resolve redirect URI for {shareUrl}");

        var qs = HttpUtility.ParseQueryString(finalUri.Query);
        string? folderId = qs["id"];
        if (string.IsNullOrWhiteSpace(folderId))
            throw new InvalidOperationException($"Could not extract 'id' folder path from SharePoint redirect: {finalUri}");

        string[] segs = finalUri.AbsolutePath.Split('/', StringSplitOptions.RemoveEmptyEntries);
        if (segs.Length < 2)
            throw new InvalidOperationException($"Unexpected SharePoint path: {finalUri.AbsolutePath}");

        string siteBase = $"{finalUri.Scheme}://{finalUri.Host}/{segs[0]}/{segs[1]}";
        return new SharePointSession(client, siteBase, folderId);
    }

    private static string EncodeSpServerRelativeUrl(string path)
        => Uri.EscapeDataString(path.Replace("'", "''"));

    public static async Task<string> DownloadMergedExcelAsync(string destinationPath, string? shareUrl = null)
    {
        string url = string.IsNullOrWhiteSpace(shareUrl) ? DefaultMarkupSubmissionUrl : shareUrl;
        var sp = await OpenAnonymousShareAsync(url);
        using var _ = sp.Client;

        string ltcFolder = $"{sp.RootFolderRelativeUrl}/LTC";
        string excelRelPath = $"{ltcFolder}/As-fit Drawings Markup Status_updated.xlsx";

        // Verify file exists and log last modified time
        string filesApi = $"{sp.SiteBase}/_api/web/GetFolderByServerRelativeUrl('{EncodeSpServerRelativeUrl(ltcFolder)}')/Files?$select=Name,Length,TimeLastModified";
        using var req = new HttpRequestMessage(HttpMethod.Get, filesApi);
        req.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));
        req.Headers.TryAddWithoutValidation("Accept", "application/json;odata=nometadata");

        using var listResp = await sp.Client.SendAsync(req);
        listResp.EnsureSuccessStatusCode();
        using var doc = JsonDocument.Parse(await listResp.Content.ReadAsStringAsync());

        string? foundName = null;
        string lastMod = "";
        foreach (var item in doc.RootElement.GetProperty("value").EnumerateArray())
        {
            string name = item.GetProperty("Name").GetString() ?? "";
            if (name.Equals("As-fit Drawings Markup Status_updated.xlsx", StringComparison.OrdinalIgnoreCase))
            {
                foundName = name;
                lastMod = item.TryGetProperty("TimeLastModified", out var tm) ? (tm.GetString() ?? "") : "";
                break;
            }
        }
        if (foundName == null)
        {
            // Fallback: find any .xlsx containing "As-fit Drawings Markup Status"
            foreach (var item in doc.RootElement.GetProperty("value").EnumerateArray())
            {
                string name = item.GetProperty("Name").GetString() ?? "";
                if (name.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase)
                    && name.Contains("As-fit Drawings Markup Status", StringComparison.OrdinalIgnoreCase))
                {
                    foundName = name;
                    lastMod = item.TryGetProperty("TimeLastModified", out var tm) ? (tm.GetString() ?? "") : "";
                    excelRelPath = $"{ltcFolder}/{name}";
                    break;
                }
            }
        }
        if (foundName == null)
            throw new FileNotFoundException("Could not find As-fit Drawings Markup Status_updated.xlsx in SharePoint LTC folder.");

        string dlUrl = $"{sp.SiteBase}/_api/web/GetFileByServerRelativeUrl('{EncodeSpServerRelativeUrl(excelRelPath)}')/$value";
        byte[] bytes = await sp.Client.GetByteArrayAsync(dlUrl);

        string? dir = Path.GetDirectoryName(destinationPath);
        if (!string.IsNullOrWhiteSpace(dir)) Directory.CreateDirectory(dir);
        await File.WriteAllBytesAsync(destinationPath, bytes);

        Console.WriteLine($"[CloudSync] Downloaded {foundName} ({bytes.Length:N0} bytes, SharePoint modified: {lastMod})");
        return destinationPath;
    }

    public static async Task<List<(string RelativePath, string FileName)>> CrawlAllReferenceDrawingsAsync(
        string? cwUrl = null,
        string? bmeUrl = null,
        string? belUrl = null)
    {
        var results = new List<(string RelativePath, string FileName)>();

        // 1. CW Reference Drawing -> specifically "To TBIM" subfolder (Carriageway, Communal, DCS, ICT)
        await CrawlShareFolderAsync(
            string.IsNullOrWhiteSpace(cwUrl) ? DefaultCwRefUrl : cwUrl,
            subFolderSuffix: "To TBIM",
            displayPrefix: "",
            results);

        // 2. LTC Reference Drawing - BME -> root + Plant Room Details
        await CrawlShareFolderAsync(
            string.IsNullOrWhiteSpace(bmeUrl) ? DefaultLtcBmeRefUrl : bmeUrl,
            subFolderSuffix: "",
            displayPrefix: "BME Shop Drawing",
            results);

        // 3. LTC Reference Drawing - BEL -> root
        await CrawlShareFolderAsync(
            string.IsNullOrWhiteSpace(belUrl) ? DefaultLtcBelRefUrl : belUrl,
            subFolderSuffix: "",
            displayPrefix: "BEL Drawing",
            results);

        Console.WriteLine($"[CloudSync] Indexed {results.Count} remote PDF/DWG files across 3 SharePoint reference links.");
        return results;
    }

    private static async Task CrawlShareFolderAsync(
        string shareUrl,
        string subFolderSuffix,
        string displayPrefix,
        List<(string RelativePath, string FileName)> results)
    {
        var sp = await OpenAnonymousShareAsync(shareUrl);
        using var _ = sp.Client;

        string startPath = string.IsNullOrWhiteSpace(subFolderSuffix)
            ? sp.RootFolderRelativeUrl
            : $"{sp.RootFolderRelativeUrl}/{subFolderSuffix}";

        var queue = new Queue<(string ServerRelPath, string DisplayRel)>();
        queue.Enqueue((startPath, displayPrefix));

        while (queue.Count > 0)
        {
            var (curPath, curDisp) = queue.Dequeue();
            string enc = EncodeSpServerRelativeUrl(curPath);

            // Fetch files in this folder
            string filesUrl = $"{sp.SiteBase}/_api/web/GetFolderByServerRelativeUrl('{enc}')/Files?$select=Name";
            using (var req = new HttpRequestMessage(HttpMethod.Get, filesUrl))
            {
                req.Headers.TryAddWithoutValidation("Accept", "application/json;odata=nometadata");
                using var resp = await sp.Client.SendAsync(req);
                if (resp.IsSuccessStatusCode)
                {
                    using var doc = JsonDocument.Parse(await resp.Content.ReadAsStringAsync());
                    foreach (var f in doc.RootElement.GetProperty("value").EnumerateArray())
                    {
                        string name = f.GetProperty("Name").GetString() ?? "";
                        string ext = Path.GetExtension(name).ToLowerInvariant();
                        if (ext == ".pdf" || ext == ".dwg")
                        {
                            string rel = string.IsNullOrEmpty(curDisp) ? name : $"{curDisp}\\{name}";
                            results.Add((rel, name));
                        }
                    }
                }
            }

            // Fetch subfolders
            string foldersUrl = $"{sp.SiteBase}/_api/web/GetFolderByServerRelativeUrl('{enc}')/Folders?$select=Name,ServerRelativeUrl,ItemCount";
            using (var req = new HttpRequestMessage(HttpMethod.Get, foldersUrl))
            {
                req.Headers.TryAddWithoutValidation("Accept", "application/json;odata=nometadata");
                using var resp = await sp.Client.SendAsync(req);
                if (resp.IsSuccessStatusCode)
                {
                    using var doc = JsonDocument.Parse(await resp.Content.ReadAsStringAsync());
                    foreach (var d in doc.RootElement.GetProperty("value").EnumerateArray())
                    {
                        string name = d.GetProperty("Name").GetString() ?? "";
                        if (name.Equals("Forms", StringComparison.OrdinalIgnoreCase)) continue;
                        int itemCount = d.TryGetProperty("ItemCount", out var ic) ? ic.GetInt32() : 1;
                        if (itemCount == 0) continue;
                        string srvUrl = d.GetProperty("ServerRelativeUrl").GetString() ?? $"{curPath}/{name}";
                        string nextDisp = string.IsNullOrEmpty(curDisp) ? name : $"{curDisp}\\{name}";
                        queue.Enqueue((srvUrl, nextDisp));
                    }
                }
            }
        }
    }

    public static async Task<string> PublishToCloudflareWorkerAsync(
        string encryptedHtmlPath,
        string accountId,
        string apiToken,
        string workerName)
    {
        string htmlRaw = await File.ReadAllTextAsync(encryptedHtmlPath, Encoding.UTF8);
        string htmlB64 = Convert.ToBase64String(Encoding.UTF8.GetBytes(htmlRaw));

        string workerJs = $$"""
const HTML_B64 = "{{htmlB64}}";
let cachedBytes = null;

function getHtmlBytes() {
  if (!cachedBytes) {
    const bin = atob(HTML_B64);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    cachedBytes = bytes;
  }
  return cachedBytes;
}

export default {
  async fetch(request) {
    const url = new URL(request.url);
    if (url.pathname === "/robots.txt") {
      return new Response("User-agent: *\nDisallow: /\n", {
        headers: { "content-type": "text/plain; charset=utf-8" }
      });
    }
    return new Response(getHtmlBytes(), {
      status: 200,
      headers: {
        "content-type": "text/html; charset=utf-8",
        "cache-control": "no-store, no-cache, must-revalidate, max-age=0",
        "x-robots-tag": "noindex, nofollow"
      }
    });
  }
};
""";

        using var client = new HttpClient { Timeout = TimeSpan.FromSeconds(60) };
        client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", apiToken.Trim());

        string scriptName = string.IsNullOrWhiteSpace(workerName) ? "tbim-asfit-dashboard" : workerName.Trim().ToLowerInvariant();
        string putUrl = $"https://api.cloudflare.com/client/v4/accounts/{accountId.Trim()}/workers/scripts/{scriptName}";

        using var multipart = new MultipartFormDataContent();
        var metaContent = new StringContent(
            """{"main_module":"worker.js","compatibility_date":"2026-06-01"}""",
            Encoding.UTF8,
            "application/json");
        multipart.Add(metaContent, "metadata");

        var jsContent = new ByteArrayContent(Encoding.UTF8.GetBytes(workerJs));
        jsContent.Headers.ContentType = MediaTypeHeaderValue.Parse("application/javascript+module");
        multipart.Add(jsContent, "worker.js", "worker.js");

        using var putResp = await client.PutAsync(putUrl, multipart);
        string putBody = await putResp.Content.ReadAsStringAsync();
        if (!putResp.IsSuccessStatusCode)
            throw new InvalidOperationException($"Cloudflare Worker upload failed (HTTP {(int)putResp.StatusCode}): {putBody}");

        // Ensure workers.dev subdomain route is enabled
        string subEnableUrl = $"https://api.cloudflare.com/client/v4/accounts/{accountId.Trim()}/workers/scripts/{scriptName}/subdomain";
        using var subResp = await client.PostAsync(
            subEnableUrl,
            new StringContent("""{"enabled":true}""", Encoding.UTF8, "application/json"));
        _ = await subResp.Content.ReadAsStringAsync();

        // Retrieve live subdomain URL
        string liveUrl = "";
        string subInfoUrl = $"https://api.cloudflare.com/client/v4/accounts/{accountId.Trim()}/workers/subdomain";
        using var infoResp = await client.GetAsync(subInfoUrl);
        if (infoResp.IsSuccessStatusCode)
        {
            using var doc = JsonDocument.Parse(await infoResp.Content.ReadAsStringAsync());
            if (doc.RootElement.TryGetProperty("result", out var res)
                && res.TryGetProperty("subdomain", out var subEl))
            {
                string? sub = subEl.GetString();
                if (!string.IsNullOrWhiteSpace(sub))
                    liveUrl = $"https://{scriptName}.{sub}.workers.dev/";
            }
        }

        Console.WriteLine($"[CloudSync] Published encrypted dashboard to Cloudflare! Live URL: {liveUrl}");
        return liveUrl;
    }
}
