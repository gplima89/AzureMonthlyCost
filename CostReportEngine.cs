// CostReportEngine.cs
// Companion engine for Get-AzureCostReport.ps1. Compiled at runtime with Add-Type.
// Performs the CPU/memory heavy work: HTTP I/O, JSON page conversion, streaming CSV
// aggregation of cost line items, and analytics (movers, anomalies, forecasts).
// Licensed under the MIT License. See LICENSE.

using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;

namespace AzCostReport
{
    internal static class Util
    {
        public static readonly CultureInfo Inv = CultureInfo.InvariantCulture;

        public static string Lower(string s)
        {
            return string.IsNullOrEmpty(s) ? "" : s.Trim().ToLowerInvariant();
        }

        public static string Trim(string s)
        {
            return string.IsNullOrEmpty(s) ? "" : s.Trim();
        }

        public static bool TryNum(string s, out double v)
        {
            v = 0;
            if (string.IsNullOrWhiteSpace(s)) return false;
            return double.TryParse(s.Trim(), NumberStyles.Float, Inv, out v);
        }

        public static string SubFromId(string id)
        {
            const string p = "/subscriptions/";
            if (string.IsNullOrEmpty(id) || !id.StartsWith(p, StringComparison.OrdinalIgnoreCase)) return "";
            int e = id.IndexOf('/', p.Length);
            return (e < 0 ? id.Substring(p.Length) : id.Substring(p.Length, e - p.Length)).ToLowerInvariant();
        }

        public static string RgFromId(string id)
        {
            const string p = "/resourcegroups/";
            if (string.IsNullOrEmpty(id)) return "";
            int i = id.IndexOf(p, StringComparison.OrdinalIgnoreCase);
            if (i < 0) return "";
            int s = i + p.Length;
            int e = id.IndexOf('/', s);
            return (e < 0 ? id.Substring(s) : id.Substring(s, e - s)).ToLowerInvariant();
        }

        // /subscriptions/x/resourceGroups/rg/providers/Microsoft.Sql/servers/s1/databases/db1 -> microsoft.sql/servers/databases
        public static string TypeFromId(string id)
        {
            if (string.IsNullOrEmpty(id)) return "";
            const string p = "/providers/";
            int i = id.LastIndexOf(p, StringComparison.OrdinalIgnoreCase);
            if (i < 0)
            {
                if (id.IndexOf("/resourcegroups/", StringComparison.OrdinalIgnoreCase) >= 0) return "microsoft.resources/resourcegroups";
                if (id.StartsWith("/subscriptions/", StringComparison.OrdinalIgnoreCase)) return "microsoft.resources/subscriptions";
                return "";
            }
            var parts = id.Substring(i + p.Length).Split('/', StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length == 0) return "";
            if (parts.Length == 1) return parts[0].ToLowerInvariant();
            var sb = new StringBuilder(parts[0]);
            for (int k = 1; k < parts.Length; k += 2) sb.Append('/').Append(parts[k]);
            return sb.ToString().ToLowerInvariant();
        }

        public static string NameFromId(string id)
        {
            if (string.IsNullOrEmpty(id)) return "";
            var t = id.TrimEnd('/');
            int i = t.LastIndexOf('/');
            return i < 0 ? t : t.Substring(i + 1);
        }

        public static string NormLoc(string s)
        {
            return string.IsNullOrWhiteSpace(s) ? "" : s.Replace(" ", "").Trim().ToLowerInvariant();
        }

        public static string JsonStr(JsonElement row, string name)
        {
            if (row.ValueKind != JsonValueKind.Object || !row.TryGetProperty(name, out var v)) return "";
            switch (v.ValueKind)
            {
                case JsonValueKind.String: return v.GetString() ?? "";
                case JsonValueKind.Null:
                case JsonValueKind.Undefined: return "";
                default: return v.GetRawText();
            }
        }

        public static TextReader OpenText(string path)
        {
            var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 1 << 20);
            int b1 = fs.ReadByte(), b2 = fs.ReadByte();
            fs.Position = 0;
            Stream s = (b1 == 0x1f && b2 == 0x8b) ? (Stream)new GZipStream(fs, CompressionMode.Decompress) : fs;
            return new StreamReader(s, new UTF8Encoding(false), true, 1 << 20);
        }

        // Returns (year*12 + month-1) or int.MinValue when the value cannot be parsed.
        public static int MonthKeyFromDate(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return int.MinValue;
            s = s.Trim();
            int y, m;
            try
            {
                if (s.Length >= 7 && s[4] == '-')
                {
                    y = int.Parse(s.Substring(0, 4), Inv); m = int.Parse(s.Substring(5, 2), Inv);
                }
                else if (s.IndexOf('/') > 0)
                {
                    var p = s.Split('/');
                    if (p.Length < 3) return int.MinValue;
                    if (p[0].Length == 4) { y = int.Parse(p[0], Inv); m = int.Parse(p[1], Inv); }
                    else { m = int.Parse(p[0], Inv); y = int.Parse(p[2].Substring(0, 4), Inv); }
                }
                else if (s.Length >= 8 && char.IsDigit(s[0]) && char.IsDigit(s[7]))
                {
                    y = int.Parse(s.Substring(0, 4), Inv); m = int.Parse(s.Substring(4, 2), Inv);
                }
                else return int.MinValue;
            }
            catch (FormatException) { return int.MinValue; }
            catch (ArgumentOutOfRangeException) { return int.MinValue; }
            if (m < 1 || m > 12 || y < 2000 || y > 2200) return int.MinValue;
            return y * 12 + m - 1;
        }

        // Extracts selected tag values (case-insensitive keys) from billing tag strings.
        // EA format: "env": "prod","owner": "x"   MCA format: {"env":"prod"}
        public static void ExtractTags(string raw, string[] keys, string[] outVals)
        {
            Array.Clear(outVals, 0, outVals.Length);
            if (keys.Length == 0 || string.IsNullOrWhiteSpace(raw)) return;
            string s = raw.Trim();
            if (s.Length < 2 || s == "{}") return;
            if (s[0] != '{') s = "{" + s + "}";
            try
            {
                using (var doc = JsonDocument.Parse(s))
                {
                    if (doc.RootElement.ValueKind != JsonValueKind.Object) return;
                    foreach (var p in doc.RootElement.EnumerateObject())
                    {
                        string name = p.Name.Trim();
                        for (int i = 0; i < keys.Length; i++)
                        {
                            if (outVals[i] == null && string.Equals(name, keys[i], StringComparison.OrdinalIgnoreCase))
                                outVals[i] = p.Value.ValueKind == JsonValueKind.String ? (p.Value.GetString() ?? "") : p.Value.GetRawText();
                        }
                    }
                }
            }
            catch (JsonException)
            {
                for (int i = 0; i < keys.Length; i++)
                {
                    var m = Regex.Match(s, "\"\\s*" + Regex.Escape(keys[i]) + "\\s*\"\\s*:\\s*\"((?:[^\"\\\\]|\\\\.)*)\"", RegexOptions.IgnoreCase);
                    if (m.Success) outVals[i] = m.Groups[1].Value;
                }
            }
        }
    }

    public static class Csv
    {
        static readonly char[] Special = new[] { ',', '"', '\r', '\n' };

        public static string Escape(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return s.IndexOfAny(Special) >= 0 ? "\"" + s.Replace("\"", "\"\"") + "\"" : s;
        }

        // Spreadsheet formula-injection defense for user-facing CSV text cells.
        public static string EscapeSafe(string s)
        {
            if (!string.IsNullOrEmpty(s) && "=+-@\t\r".IndexOf(s[0]) >= 0) s = "'" + s;
            return Escape(s);
        }

        public static string Num(double d)
        {
            return d.ToString("R", Util.Inv);
        }

        public static void WriteDataTable(DataTable dt, string path)
        {
            using (var w = new StreamWriter(path, false, new UTF8Encoding(true), 1 << 20))
            {
                w.WriteLine(string.Join(",", dt.Columns.Cast<DataColumn>().Select(c => Escape(c.ColumnName))));
                var sb = new StringBuilder(1024);
                foreach (DataRow r in dt.Rows)
                {
                    sb.Clear();
                    for (int i = 0; i < dt.Columns.Count; i++)
                    {
                        if (i > 0) sb.Append(',');
                        object v = r[i];
                        if (v == null || v == DBNull.Value) continue;
                        if (v is double d) sb.Append(Num(d));
                        else if (v is int n) sb.Append(n.ToString(Util.Inv));
                        else if (v is long l) sb.Append(l.ToString(Util.Inv));
                        else sb.Append(EscapeSafe(Convert.ToString(v, Util.Inv)));
                    }
                    w.WriteLine(sb.ToString());
                }
            }
        }
    }

    // RFC 4180 reader that only materializes requested columns.
    public sealed class CsvReader
    {
        readonly TextReader reader;
        readonly char[] buf = new char[1 << 16];
        int len, pos;
        readonly StringBuilder sb = new StringBuilder(256);

        public CsvReader(TextReader r) { reader = r; }

        int Peek()
        {
            if (pos >= len)
            {
                len = reader.Read(buf, 0, buf.Length);
                pos = 0;
                if (len <= 0) { len = 0; return -1; }
            }
            return buf[pos];
        }

        int Read()
        {
            int c = Peek();
            if (c >= 0) pos++;
            return c;
        }

        bool SkipBlankLines()
        {
            while (true)
            {
                int c = Peek();
                if (c < 0) return false;
                if (c == '\r' || c == '\n') { pos++; continue; }
                return true;
            }
        }

        // Reads all fields of the next non-blank record (used for headers).
        public bool ReadAll(List<string> fields)
        {
            fields.Clear();
            if (!SkipBlankLines()) return false;
            while (true)
            {
                fields.Add(ReadField(true));
                int c = Read();
                if (c == ',') continue;
                if (c == '\r' && Peek() == '\n') Read();
                return true;
            }
        }

        // Fills 'fields' (length = header count). Unrequested columns are skipped (null).
        public bool ReadRecord(string[] fields, bool[] need)
        {
            if (!SkipBlankLines()) return false;
            Array.Clear(fields, 0, fields.Length);
            ReadRecordCoreArray(fields, need);
            return true;
        }

        int ReadRecordCoreArray(string[] fields, bool[] need)
        {
            int idx = 0;
            while (true)
            {
                bool keep = idx < fields.Length && idx < need.Length && need[idx];
                string val = ReadField(keep);
                if (keep) fields[idx] = val;
                idx++;
                int c = Read();
                if (c == ',') continue;
                if (c == '\r' && Peek() == '\n') Read();
                return idx;
            }
        }

        string ReadField(bool keep)
        {
            sb.Clear();
            int c = Peek();
            if (c == '"')
            {
                Read();
                while (true)
                {
                    c = Read();
                    if (c < 0) break;
                    if (c == '"')
                    {
                        if (Peek() == '"') { Read(); if (keep) sb.Append('"'); }
                        else break;
                    }
                    else if (keep) sb.Append((char)c);
                }
                while (true)
                {
                    c = Peek();
                    if (c == ',' || c == '\r' || c == '\n' || c < 0) break;
                    pos++;
                    if (keep) sb.Append((char)c);
                }
            }
            else
            {
                while (true)
                {
                    c = Peek();
                    if (c == ',' || c == '\r' || c == '\n' || c < 0) break;
                    pos++;
                    if (keep) sb.Append((char)c);
                }
            }
            return keep ? sb.ToString() : null;
        }
    }

    public sealed class HttpResult
    {
        public int Status { get; set; }
        public string Body { get; set; }
        public string Error { get; set; }
        public long Bytes { get; set; }
        public double ElapsedMs { get; set; }
        public Dictionary<string, string> Headers { get; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        public string GetHeader(string name)
        {
            return Headers.TryGetValue(name, out var v) ? v : null;
        }

        // Longest wait across Retry-After and the Cost Management / Consumption / ARG specific headers.
        public double GetRetryAfterSeconds()
        {
            double max = -1;
            foreach (var kv in Headers)
            {
                string k = kv.Key.ToLowerInvariant();
                string full = (kv.Value ?? "").Trim();
                if (k.EndsWith("retry-after"))
                {
                    string first = full.Split(',')[0].Trim();
                    if (double.TryParse(first, NumberStyles.Float, Util.Inv, out var s)) max = Math.Max(max, s);
                    else if (DateTimeOffset.TryParse(full, Util.Inv, DateTimeStyles.AssumeUniversal, out var d)) max = Math.Max(max, (d - DateTimeOffset.UtcNow).TotalSeconds);
                }
                else if (k == "x-ms-user-quota-resets-after" && Status == 429)
                {
                    if (TimeSpan.TryParse(full.Split(',')[0].Trim(), Util.Inv, out var ts)) max = Math.Max(max, ts.TotalSeconds);
                }
            }
            return max;
        }

        // True when the throttle applies to the whole tenant/client (not only this scope).
        public bool IsTenantWideThrottle()
        {
            foreach (var k in Headers.Keys)
            {
                string l = k.ToLowerInvariant();
                if (!l.EndsWith("retry-after") && l != "x-ms-user-quota-resets-after") continue;
                if (l.Contains("qpu") || l.Contains("tenant") || l.Contains("clienttype") || l.Contains("x-ms-user-quota")) return true;
            }
            return false;
        }

        public string ShortBody(int max = 1500)
        {
            if (!string.IsNullOrEmpty(Error)) return Error;
            if (string.IsNullOrEmpty(Body)) return "";
            return Body.Length > max ? Body.Substring(0, max) + "..." : Body;
        }
    }

    public static class Http
    {
        static readonly HttpClient Client = CreateClient();

        static HttpClient CreateClient()
        {
            var handler = new SocketsHttpHandler
            {
                AutomaticDecompression = DecompressionMethods.GZip | DecompressionMethods.Deflate,
                PooledConnectionLifetime = TimeSpan.FromMinutes(5),
                MaxConnectionsPerServer = 64
            };
            var c = new HttpClient(handler) { Timeout = Timeout.InfiniteTimeSpan };
            c.DefaultRequestHeaders.UserAgent.ParseAdd("AzureCostReport/1.0");
            return c;
        }

        static string Describe(Exception ex)
        {
            var sb = new StringBuilder();
            for (var e = ex; e != null; e = e.InnerException)
            {
                if (sb.Length > 0) sb.Append(" --> ");
                sb.Append(e.GetType().Name).Append(": ").Append(e.Message);
            }
            return sb.ToString();
        }

        static void CopyHeaders(HttpResponseMessage resp, HttpResult r)
        {
            foreach (var h in resp.Headers) r.Headers[h.Key] = string.Join(",", h.Value);
            foreach (var h in resp.Content.Headers) r.Headers[h.Key] = string.Join(",", h.Value);
        }

        public static async Task<HttpResult> SendAsync(string method, string url, string bearerToken, string jsonBody, int timeoutSeconds)
        {
            var r = new HttpResult();
            var sw = System.Diagnostics.Stopwatch.StartNew();
            try
            {
                using (var cts = new CancellationTokenSource(TimeSpan.FromSeconds(Math.Max(5, timeoutSeconds))))
                using (var req = new HttpRequestMessage(new HttpMethod(method), url))
                {
                    if (!string.IsNullOrEmpty(bearerToken)) req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", bearerToken);
                    if (jsonBody != null) req.Content = new StringContent(jsonBody, Encoding.UTF8, "application/json");
                    using (var resp = await Client.SendAsync(req, HttpCompletionOption.ResponseContentRead, cts.Token).ConfigureAwait(false))
                    {
                        r.Status = (int)resp.StatusCode;
                        CopyHeaders(resp, r);
                        r.Body = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
                    }
                }
            }
            catch (Exception ex) { r.Status = 0; r.Error = Describe(ex); }
            r.ElapsedMs = sw.Elapsed.TotalMilliseconds;
            return r;
        }

        public static HttpResult Send(string method, string url, string bearerToken, string jsonBody, int timeoutSeconds)
        {
            return SendAsync(method, url, bearerToken, jsonBody, timeoutSeconds).GetAwaiter().GetResult();
        }

        // Streams a (SAS) blob to disk. Never sends the ARM bearer token.
        public static async Task<HttpResult> DownloadAsync(string url, string path, int timeoutSeconds)
        {
            var r = new HttpResult();
            var sw = System.Diagnostics.Stopwatch.StartNew();
            string tmp = path + ".partial";
            try
            {
                using (var cts = new CancellationTokenSource(TimeSpan.FromSeconds(Math.Max(30, timeoutSeconds))))
                using (var req = new HttpRequestMessage(HttpMethod.Get, url))
                using (var resp = await Client.SendAsync(req, HttpCompletionOption.ResponseHeadersRead, cts.Token).ConfigureAwait(false))
                {
                    r.Status = (int)resp.StatusCode;
                    CopyHeaders(resp, r);
                    if (!resp.IsSuccessStatusCode)
                    {
                        r.Body = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
                        return r;
                    }
                    using (var src = await resp.Content.ReadAsStreamAsync().ConfigureAwait(false))
                    using (var fs = new FileStream(tmp, FileMode.Create, FileAccess.Write, FileShare.None, 1 << 20, true))
                    {
                        await src.CopyToAsync(fs, 1 << 20, cts.Token).ConfigureAwait(false);
                    }
                    File.Move(tmp, path, true);
                    r.Bytes = new FileInfo(path).Length;
                }
            }
            catch (Exception ex)
            {
                r.Status = 0; r.Error = Describe(ex);
                try { if (File.Exists(tmp)) File.Delete(tmp); } catch { }
            }
            r.ElapsedMs = sw.Elapsed.TotalMilliseconds;
            return r;
        }
    }

    public sealed class QueryPageResult
    {
        public int Rows { get; set; }
        public string NextLink { get; set; }
        public string Header { get; set; }
    }

    // Converts a Cost Management Query API page to CSV. Columns are mapped by name, never by position.
    public static class QueryPage
    {
        static bool IsDateColumn(string n)
        {
            return n.Equals("BillingMonth", StringComparison.OrdinalIgnoreCase) || n.Equals("UsageDate", StringComparison.OrdinalIgnoreCase)
                || n.Equals("UsageMonth", StringComparison.OrdinalIgnoreCase) || n.Equals("Date", StringComparison.OrdinalIgnoreCase);
        }

        static string NormalizeDate(JsonElement cell)
        {
            string s = cell.ValueKind == JsonValueKind.Number ? cell.GetRawText() : (cell.ValueKind == JsonValueKind.String ? cell.GetString() ?? "" : "");
            s = s.Trim();
            if (s.Length >= 10 && s[4] == '-') return s.Substring(0, 10);
            if (s.Length >= 8 && s.Take(8).All(char.IsDigit)) return s.Substring(0, 4) + "-" + s.Substring(4, 2) + "-" + s.Substring(6, 2);
            return s;
        }

        public static QueryPageResult Convert(string json, TextWriter writer, bool writeHeader)
        {
            using (var doc = JsonDocument.Parse(json))
            {
                var root = doc.RootElement;
                if (!root.TryGetProperty("properties", out var props) || props.ValueKind != JsonValueKind.Object)
                    throw new InvalidDataException("Cost Management response has no 'properties' object.");
                if (!props.TryGetProperty("columns", out var cols) || cols.ValueKind != JsonValueKind.Array)
                    throw new InvalidDataException("Cost Management response has no 'properties.columns' array.");
                if (!props.TryGetProperty("rows", out var rows) || rows.ValueKind != JsonValueKind.Array)
                    throw new InvalidDataException("Cost Management response has no 'properties.rows' array.");
                var names = new List<string>();
                var isDate = new List<bool>();
                foreach (var c in cols.EnumerateArray())
                {
                    string n = Util.JsonStr(c, "name");
                    bool d = IsDateColumn(n);
                    names.Add(d ? "Date" : n);
                    isDate.Add(d);
                }
                if (names.Count == 0) throw new InvalidDataException("Cost Management response has an empty column list.");
                string header = string.Join(",", names.Select(Csv.Escape));
                if (writeHeader) writer.WriteLine(header);
                int count = 0;
                var sb = new StringBuilder(512);
                foreach (var row in rows.EnumerateArray())
                {
                    sb.Clear();
                    int i = 0;
                    foreach (var cell in row.EnumerateArray())
                    {
                        if (i > 0) sb.Append(',');
                        if (i < isDate.Count && isDate[i]) sb.Append(NormalizeDate(cell));
                        else if (cell.ValueKind == JsonValueKind.Number) sb.Append(cell.GetRawText());
                        else if (cell.ValueKind == JsonValueKind.String) sb.Append(Csv.Escape(cell.GetString()));
                        else if (cell.ValueKind != JsonValueKind.Null) sb.Append(Csv.Escape(cell.GetRawText()));
                        i++;
                    }
                    if (i != names.Count) throw new InvalidDataException("Row has " + i + " cells but the page declares " + names.Count + " columns.");
                    writer.WriteLine(sb.ToString());
                    count++;
                }
                string next = null;
                if (props.TryGetProperty("nextLink", out var nl) && nl.ValueKind == JsonValueKind.String) next = nl.GetString();
                if (string.IsNullOrWhiteSpace(next)) next = null;
                return new QueryPageResult { Rows = count, NextLink = next, Header = header };
            }
        }
    }

    public sealed class Matcher
    {
        readonly HashSet<string> exact = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        readonly List<Regex> wild = new List<Regex>();
        readonly Func<string, string> norm;

        public Matcher(IEnumerable<string> patterns, Func<string, string> normalize)
        {
            norm = normalize ?? (x => (x ?? "").Trim());
            foreach (var raw in patterns ?? Enumerable.Empty<string>())
            {
                if (string.IsNullOrWhiteSpace(raw)) continue;
                string p = norm(raw);
                if (p.IndexOf('*') >= 0 || p.IndexOf('?') >= 0)
                    wild.Add(new Regex("^" + Regex.Escape(p).Replace("\\*", ".*").Replace("\\?", ".") + "$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant));
                else exact.Add(p);
            }
        }

        public bool IsEmpty { get { return exact.Count == 0 && wild.Count == 0; } }

        public bool IsMatch(string value)
        {
            string v = norm(value ?? "");
            if (exact.Contains(v)) return true;
            foreach (var r in wild) if (r.IsMatch(v)) return true;
            return false;
        }
    }

    public sealed class IngestStats
    {
        public string Path { get; set; }
        public long Rows { get; set; }
        public long Kept { get; set; }
        public long Filtered { get; set; }
        public long OutOfWindow { get; set; }
        public long BadCost { get; set; }
        public string CostColumn { get; set; }
        public string Notes { get; set; }
    }

    public sealed class ArgPageResult
    {
        public int Count { get; set; }
        public long TotalRecords { get; set; }
        public string SkipToken { get; set; }
        public bool Truncated { get; set; }
        public int Duplicates { get; set; }
    }

    sealed class Series
    {
        public string Sub, ResKey, Service, Currency;
        public double[] V;
    }

    sealed class ResMeta
    {
        public string Sub, Rg, Location, Type, Name, ResourceId, Service;
        public bool NoResource;
        public string[] Tags;
        public int[] TagMonth;
    }

    sealed class InvItem
    {
        public string Name, Type, Location, Rg, Sub, Kind, Sku, SkuBasis, Orphan, PowerState;
        public string[] Tags;
    }

    sealed class SubInfo
    {
        public string Name, MG, MGPath, State, Offer;
    }

    sealed class ResInfo
    {
        public string Key, Sub, Rg, Type, Name, Location, Sku, Exists, Orphan, ResourceId;
        public string[] Tags;
    }

    public sealed partial class CostEngine
    {
        const char S = '\u001f';
        public string[] MonthLabels { get; private set; }
        public int MonthCount { get { return MonthLabels.Length; } }
        public int CompleteMonths { get; private set; }
        public string[] TagNames { get; private set; }
        public string AnalysisCurrency { get; private set; }
        public bool InventoryLoaded { get; set; }
        public bool DetailHasBreakdown { get; private set; }
        public bool HasScopeSummary { get { return scopeTotals.Count > 0; } }
        public long TotalRows, KeptRows, FilteredRows, OutOfWindowRows, BadCostRows;
        public int FilesIngested;
        readonly int startKey;

        HashSet<string> allowedSubs;
        readonly HashSet<string> excludedSubs = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        readonly Dictionary<string, Matcher> filters = new Dictionary<string, Matcher>(StringComparer.OrdinalIgnoreCase);
        readonly List<KeyValuePair<string, Matcher>> tagFilters = new List<KeyValuePair<string, Matcher>>();
        string[] extractKeys = new string[0];
        int[] tagFilterIdx = new int[0];
        bool prepared;

        readonly Dictionary<string, int> seriesIndex = new Dictionary<string, int>(StringComparer.Ordinal);
        readonly List<Series> series = new List<Series>();
        readonly Dictionary<string, ResMeta> meta = new Dictionary<string, ResMeta>(StringComparer.Ordinal);
        readonly Dictionary<string, double[]> breakdown = new Dictionary<string, double[]>(StringComparer.Ordinal);
        readonly Dictionary<string, double[]> payg = new Dictionary<string, double[]>(StringComparer.Ordinal);
        readonly Dictionary<string, double[]> paygCost = new Dictionary<string, double[]>(StringComparer.Ordinal);
        readonly double[] usd;
        bool hasUsd;
        readonly Dictionary<string, InvItem> inventory = new Dictionary<string, InvItem>(StringComparer.Ordinal);
        readonly Dictionary<string, SubInfo> subs = new Dictionary<string, SubInfo>(StringComparer.Ordinal);
        readonly Dictionary<string, string> subNamesFromData = new Dictionary<string, string>(StringComparer.Ordinal);
        readonly Dictionary<string, double[]> scopeTotals = new Dictionary<string, double[]>(StringComparer.Ordinal);
        readonly Dictionary<string, double[]> scopeDims = new Dictionary<string, double[]>(StringComparer.Ordinal);
        readonly Dictionary<string, string> pool = new Dictionary<string, string>(StringComparer.Ordinal);

        public CostEngine(int startYear, int startMonth, int monthCount, int completeMonths, string[] tagNames)
        {
            if (monthCount < 1) throw new ArgumentOutOfRangeException(nameof(monthCount));
            startKey = startYear * 12 + startMonth - 1;
            MonthLabels = new string[monthCount];
            for (int i = 0; i < monthCount; i++)
            {
                int k = startKey + i;
                MonthLabels[i] = (k / 12).ToString("0000", Util.Inv) + "-" + (k % 12 + 1).ToString("00", Util.Inv);
            }
            CompleteMonths = Math.Max(0, Math.Min(completeMonths, monthCount));
            TagNames = (tagNames ?? new string[0]).Where(t => !string.IsNullOrWhiteSpace(t)).Select(t => t.Trim())
                .Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
            usd = new double[monthCount];
            AnalysisCurrency = "";
        }

        string Intern(string s)
        {
            if (s == null) return "";
            if (pool.TryGetValue(s, out var v)) return v;
            pool[s] = s;
            return s;
        }

        // ---------- configuration ----------
        public void SetSubscriptionInfo(string id, string name, string mg, string mgPath, string state, string offer)
        {
            subs[Util.Lower(id)] = new SubInfo { Name = name ?? "", MG = mg ?? "", MGPath = mgPath ?? "", State = state ?? "", Offer = offer ?? "" };
        }

        public void RestrictToSubscriptions(string[] ids)
        {
            allowedSubs = new HashSet<string>((ids ?? new string[0]).Select(Util.Lower), StringComparer.OrdinalIgnoreCase);
        }

        public void ExcludeSubscriptions(string[] ids)
        {
            foreach (var i in ids ?? new string[0]) excludedSubs.Add(Util.Lower(i));
        }

        // field: ResourceGroup, ResourceType, Location, Service, PricingModel, ChargeType, PublisherType
        public void SetFilter(string field, string[] patterns)
        {
            Func<string, string> n = field.Equals("Location", StringComparison.OrdinalIgnoreCase) ? (Func<string, string>)Util.NormLoc : (x => (x ?? "").Trim());
            var m = new Matcher(patterns, n);
            if (!m.IsEmpty) filters[field] = m;
            prepared = false;
        }

        public void AddTagFilter(string key, string[] values)
        {
            if (string.IsNullOrWhiteSpace(key)) return;
            var vals = (values == null || values.Length == 0) ? new[] { "*" } : values;
            tagFilters.Add(new KeyValuePair<string, Matcher>(key.Trim(), new Matcher(vals, null)));
            prepared = false;
        }

        Matcher F(string name)
        {
            return filters.TryGetValue(name, out var m) ? m : null;
        }

        void Prepare()
        {
            if (prepared) return;
            var keys = new List<string>(TagNames);
            foreach (var tf in tagFilters) if (!keys.Contains(tf.Key, StringComparer.OrdinalIgnoreCase)) keys.Add(tf.Key);
            extractKeys = keys.ToArray();
            tagFilterIdx = tagFilters.Select(tf => keys.FindIndex(k => k.Equals(tf.Key, StringComparison.OrdinalIgnoreCase))).ToArray();
            prepared = true;
        }

        static double[] GetArr(Dictionary<string, double[]> d, string key, int n)
        {
            if (!d.TryGetValue(key, out var a)) { a = new double[n]; d[key] = a; }
            return a;
        }

        // ---------- cost ingestion ----------
        public IngestStats IngestFile(string path, string defaultSubscriptionId, string defaultSubscriptionName, int defaultMonthIndex)
        {
            Prepare();
            finalized = false;
            var st = new IngestStats { Path = path };
            using (var tr = Util.OpenText(path))
            {
                var csv = new CsvReader(tr);
                var header = new List<string>();
                if (!csv.ReadAll(header)) { st.Notes = "empty file"; return st; }
                var map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < header.Count; i++)
                {
                    string h = header[i].Trim().TrimStart('\uFEFF').Trim('"');
                    if (!map.ContainsKey(h)) map[h] = i;
                }
                Func<string[], int> col = names => { foreach (var n in names) if (map.TryGetValue(n, out var ix)) return ix; return -1; };
                int cDate = col(new[] { "Date", "UsageDate", "BillingMonth", "UsageDateTime" });
                int cSub = col(new[] { "SubscriptionId", "SubscriptionGuid" });
                int cSubName = col(new[] { "SubscriptionName" });
                int cRg = col(new[] { "ResourceGroup", "ResourceGroupName" });
                int cRes = col(new[] { "ResourceId", "InstanceId" });
                int cLoc = col(new[] { "ResourceLocation", "Location" });
                int cSvc = col(new[] { "MeterCategory", "ServiceName" });
                int cPm = col(new[] { "PricingModel" });
                int cCt = col(new[] { "ChargeType" });
                int cPt = col(new[] { "PublisherType" });
                int cCost = col(new[] { "CostInBillingCurrency", "Cost", "PreTaxCost" });
                int cCur = col(new[] { "BillingCurrencyCode", "BillingCurrency", "Currency" });
                int cUsd = col(new[] { "CostInUsd", "CostUSD" });
                int cPayg = col(new[] { "PaygCostInBillingCurrency" });
                int cTags = col(new[] { "Tags" });
                if (cCost < 0) throw new InvalidDataException("No cost column (CostInBillingCurrency/Cost/PreTaxCost) in " + path + ". Columns: " + string.Join(",", header));
                st.CostColumn = header[cCost];
                if (cPm >= 0 || cCt >= 0 || cPt >= 0) DetailHasBreakdown = true;

                var need = new bool[header.Count];
                foreach (int c in new[] { cDate, cSub, cSubName, cRg, cRes, cLoc, cSvc, cPm, cCt, cPt, cCost, cCur, cUsd, cPayg, cTags }) if (c >= 0) need[c] = true;
                var f = new string[header.Count];
                var tagVals = new string[extractKeys.Length];
                Matcher fRg = F("ResourceGroup"), fType = F("ResourceType"), fLoc = F("Location"), fSvc = F("Service"),
                        fPm = F("PricingModel"), fCt = F("ChargeType"), fPt = F("PublisherType");
                string defSub = Util.Lower(defaultSubscriptionId);
                bool haveTags = cTags >= 0;
                bool tagFilterActive = tagFilters.Count > 0 && haveTags;

                while (csv.ReadRecord(f, need))
                {
                    st.Rows++;
                    string costS = cCost < f.Length ? f[cCost] : null;
                    double cost;
                    if (!Util.TryNum(costS, out cost))
                    {
                        if (string.IsNullOrWhiteSpace(costS)) cost = 0;
                        else { st.BadCost++; continue; }
                    }
                    int m = defaultMonthIndex;
                    if (cDate >= 0)
                    {
                        int key = Util.MonthKeyFromDate(f[cDate]);
                        if (key != int.MinValue) m = key - startKey;
                    }
                    if (m < 0 || m >= MonthCount) { st.OutOfWindow++; continue; }

                    string resId = cRes >= 0 ? Util.Lower(f[cRes]) : "";
                    string sub = cSub >= 0 ? Util.Lower(f[cSub]) : "";
                    if (sub.Length == 0) sub = Util.SubFromId(resId);
                    if (sub.Length == 0) sub = defSub;
                    if (sub.Length == 0) sub = "(unknown)";
                    if ((allowedSubs != null && !allowedSubs.Contains(sub)) || excludedSubs.Contains(sub)) { st.Filtered++; continue; }
                    string svc = cSvc >= 0 ? Util.Trim(f[cSvc]) : "";

                    ResMeta rm = null;
                    string resKey;
                    string rg, type;
                    if (resId.Length > 0)
                    {
                        resKey = resId;
                        if (meta.TryGetValue(resKey, out rm)) { rg = rm.Rg; type = rm.Type; }
                        else
                        {
                            rg = Util.RgFromId(resId);
                            if (rg.Length == 0 && cRg >= 0) rg = Util.Lower(f[cRg]);
                            type = Util.TypeFromId(resId);
                        }
                    }
                    else
                    {
                        rg = cRg >= 0 ? Util.Lower(f[cRg]) : "";
                        type = "";
                        resKey = "nores:" + sub + ":" + rg + ":" + svc.ToLowerInvariant();
                        meta.TryGetValue(resKey, out rm);
                    }
                    string loc = cLoc >= 0 ? Util.NormLoc(f[cLoc]) : "";
                    if (loc.Length == 0 && resId.Length > 0 && inventory.TryGetValue(resId, out var invItem)) loc = invItem.Location;
                    string pm = cPm >= 0 ? Util.Trim(f[cPm]) : "";
                    string ct = cCt >= 0 ? Util.Trim(f[cCt]) : "";
                    string pt = cPt >= 0 ? Util.Trim(f[cPt]) : "";

                    if (fRg != null && !fRg.IsMatch(rg)) { st.Filtered++; continue; }
                    if (fType != null && !fType.IsMatch(type)) { st.Filtered++; continue; }
                    if (fLoc != null && !fLoc.IsMatch(loc)) { st.Filtered++; continue; }
                    if (fSvc != null && cSvc >= 0 && !fSvc.IsMatch(svc)) { st.Filtered++; continue; }
                    if (fPm != null && cPm >= 0 && !fPm.IsMatch(pm)) { st.Filtered++; continue; }
                    if (fCt != null && cCt >= 0 && !fCt.IsMatch(ct)) { st.Filtered++; continue; }
                    if (fPt != null && cPt >= 0 && !fPt.IsMatch(pt)) { st.Filtered++; continue; }

                    if (haveTags && extractKeys.Length > 0) Util.ExtractTags(f[cTags], extractKeys, tagVals);
                    if (tagFilterActive)
                    {
                        bool pass = true;
                        for (int t = 0; t < tagFilters.Count && pass; t++)
                        {
                            string tv = tagVals[tagFilterIdx[t]];
                            if (tv == null || !tagFilters[t].Value.IsMatch(tv)) pass = false;
                        }
                        if (!pass) { st.Filtered++; continue; }
                    }

                    string cur = cCur >= 0 ? Util.Trim(f[cCur]).ToUpperInvariant() : "";
                    sub = Intern(sub); svc = Intern(svc); cur = Intern(cur);

                    string skey = sub + S + resKey + S + svc + S + cur;
                    if (!seriesIndex.TryGetValue(skey, out int si))
                    {
                        si = series.Count;
                        series.Add(new Series { Sub = sub, ResKey = resKey, Service = svc, Currency = cur, V = new double[MonthCount] });
                        seriesIndex[skey] = si;
                    }
                    series[si].V[m] += cost;

                    if (rm == null)
                    {
                        rm = new ResMeta
                        {
                            Sub = sub, Rg = Intern(rg), Type = Intern(type), ResourceId = resId, NoResource = resId.Length == 0, Service = svc,
                            Name = resId.Length > 0 ? Util.NameFromId(resId) : "(no resource) " + (svc.Length > 0 ? svc : "charges"),
                            Location = Intern(loc), Tags = new string[TagNames.Length], TagMonth = Enumerable.Repeat(-1, TagNames.Length).ToArray()
                        };
                        meta[resKey] = rm;
                    }
                    else if (rm.Location.Length == 0 && loc.Length > 0) rm.Location = Intern(loc);
                    if (haveTags)
                    {
                        for (int t = 0; t < TagNames.Length; t++)
                        {
                            if (tagVals[t] != null && m >= rm.TagMonth[t]) { rm.Tags[t] = tagVals[t]; rm.TagMonth[t] = m; }
                        }
                    }
                    if (cSubName >= 0 && !subNamesFromData.ContainsKey(sub))
                    {
                        string sn = Util.Trim(f[cSubName]);
                        if (sn.Length > 0) subNamesFromData[sub] = sn;
                    }
                    if (cPm >= 0 || cCt >= 0 || cPt >= 0)
                        GetArr(breakdown, sub + S + Intern(pm) + S + Intern(ct) + S + Intern(pt) + S + cur, MonthCount)[m] += cost;
                    if (cPayg >= 0 && Util.TryNum(f[cPayg], out double pg))
                    {
                        GetArr(payg, cur, MonthCount)[m] += pg;
                        GetArr(paygCost, cur, MonthCount)[m] += cost;
                    }
                    if (cUsd >= 0 && Util.TryNum(f[cUsd], out double u)) { usd[m] += u; hasUsd = true; }
                    st.Kept++;
                }
            }
            if (!string.IsNullOrEmpty(defaultSubscriptionId) && !string.IsNullOrEmpty(defaultSubscriptionName) && !subNamesFromData.ContainsKey(Util.Lower(defaultSubscriptionId)))
                subNamesFromData[Util.Lower(defaultSubscriptionId)] = defaultSubscriptionName;
            TotalRows += st.Rows; KeptRows += st.Kept; FilteredRows += st.Filtered; OutOfWindowRows += st.OutOfWindow; BadCostRows += st.BadCost;
            FilesIngested++;
            return st;
        }

        // Scope-level summary (Query API at management group / billing scope, grouped by SubscriptionId [+ dimension]).
        public IngestStats IngestScopeFile(string path, string dimension)
        {
            var st = new IngestStats { Path = path };
            using (var tr = Util.OpenText(path))
            {
                var csv = new CsvReader(tr);
                var header = new List<string>();
                if (!csv.ReadAll(header)) return st;
                var map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < header.Count; i++) if (!map.ContainsKey(header[i].Trim())) map[header[i].Trim()] = i;
                Func<string[], int> col = names => { foreach (var n in names) if (map.TryGetValue(n, out var ix)) return ix; return -1; };
                int cDate = col(new[] { "Date" }), cSub = col(new[] { "SubscriptionId" }), cCost = col(new[] { "Cost", "PreTaxCost", "CostInBillingCurrency" });
                int cCur = col(new[] { "Currency", "BillingCurrency" }), cDim = string.IsNullOrEmpty(dimension) ? -1 : col(new[] { dimension });
                if (cCost < 0 || cDate < 0 || cSub < 0) throw new InvalidDataException("Scope summary file " + path + " lacks Date/SubscriptionId/Cost columns.");
                var need = Enumerable.Repeat(true, header.Count).ToArray();
                var f = new string[header.Count];
                if (cDim >= 0) scopeDimNames.Add(dimension);
                while (csv.ReadRecord(f, need))
                {
                    st.Rows++;
                    if (!Util.TryNum(f[cCost], out double cost)) { st.BadCost++; continue; }
                    int key = Util.MonthKeyFromDate(f[cDate]);
                    int m = key == int.MinValue ? -1 : key - startKey;
                    if (m < 0 || m >= MonthCount) { st.OutOfWindow++; continue; }
                    string sub = Util.Lower(f[cSub]);
                    if ((allowedSubs != null && !allowedSubs.Contains(sub)) || excludedSubs.Contains(sub)) { st.Filtered++; continue; }
                    string cur = cCur >= 0 ? Util.Trim(f[cCur]).ToUpperInvariant() : "";
                    if (cDim >= 0)
                        GetArr(scopeDims, dimension + S + sub + S + Util.Trim(f[cDim]) + S + cur, MonthCount)[m] += cost;
                    if (dimension == null || dimension.Length == 0 || dimension.Equals("ChargeType", StringComparison.OrdinalIgnoreCase))
                        GetArr(scopeTotals, sub + S + cur, MonthCount)[m] += cost;
                    st.Kept++;
                }
            }
            return st;
        }
        readonly HashSet<string> scopeDimNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        // ---------- inventory (Azure Resource Graph) ----------
        public static string InventoryHeader(string[] tagNames)
        {
            var cols = new List<string> { "ResourceId", "Name", "Type", "Location", "ResourceGroup", "SubscriptionId", "Kind", "Sku", "SkuBasis", "SkuName", "SkuTier", "SkuCapacity", "PowerState", "OrphanReason", "Tags" };
            cols.AddRange(tagNames.Select(t => "Tag_" + t));
            return string.Join(",", cols.Select(Csv.Escape));
        }

        string[] SelectedTags(JsonElement tags)
        {
            var vals = new string[TagNames.Length];
            if (tags.ValueKind != JsonValueKind.Object) return vals;
            foreach (var p in tags.EnumerateObject())
                for (int i = 0; i < TagNames.Length; i++)
                    if (vals[i] == null && string.Equals(p.Name.Trim(), TagNames[i], StringComparison.OrdinalIgnoreCase))
                        vals[i] = p.Value.ValueKind == JsonValueKind.String ? p.Value.GetString() : p.Value.GetRawText();
            return vals;
        }

        public ArgPageResult IngestInventoryPage(string json, TextWriter writer)
        {
            finalized = false;
            var res = new ArgPageResult();
            using (var doc = JsonDocument.Parse(json))
            {
                var root = doc.RootElement;
                if (!root.TryGetProperty("data", out var data) || data.ValueKind != JsonValueKind.Array)
                    throw new InvalidDataException("Resource Graph response has no 'data' array (expected resultFormat objectArray).");
                if (root.TryGetProperty("totalRecords", out var tr) && tr.ValueKind == JsonValueKind.Number) res.TotalRecords = tr.GetInt64();
                if (root.TryGetProperty("$skipToken", out var sk) && sk.ValueKind == JsonValueKind.String) res.SkipToken = sk.GetString();
                if (root.TryGetProperty("resultTruncated", out var rt))
                    res.Truncated = rt.ValueKind == JsonValueKind.True || (rt.ValueKind == JsonValueKind.String && string.Equals(rt.GetString(), "true", StringComparison.OrdinalIgnoreCase));
                var sb = new StringBuilder(1024);
                foreach (var row in data.EnumerateArray())
                {
                    res.Count++;
                    string id = Util.Lower(Util.JsonStr(row, "id"));
                    if (id.Length == 0) continue;
                    if (inventory.ContainsKey(id)) { res.Duplicates++; continue; }
                    string vmSize = Util.JsonStr(row, "vmSize"), propSku = Util.JsonStr(row, "propSku"), skuName = Util.JsonStr(row, "skuName");
                    string sku, basis;
                    if (vmSize.Length > 0) { sku = vmSize; basis = "properties.hardwareProfile.vmSize"; }
                    else if (propSku.Length > 0) { sku = propSku; basis = "properties.sku.name"; }
                    else if (skuName.Length > 0) { sku = skuName; basis = "sku.name"; }
                    else { sku = ""; basis = "not exposed"; }
                    JsonElement tags = default(JsonElement);
                    bool hasTags = row.TryGetProperty("tags", out tags) && tags.ValueKind == JsonValueKind.Object;
                    var item = new InvItem
                    {
                        Name = Util.JsonStr(row, "name"), Type = Intern(Util.Lower(Util.JsonStr(row, "type"))), Location = Intern(Util.NormLoc(Util.JsonStr(row, "location"))),
                        Rg = Intern(Util.Lower(Util.JsonStr(row, "resourceGroup"))), Sub = Intern(Util.Lower(Util.JsonStr(row, "subscriptionId"))), Kind = Intern(Util.JsonStr(row, "kind")),
                        Sku = Intern(sku), SkuBasis = Intern(basis), Orphan = Intern(Util.JsonStr(row, "orphanReason")), PowerState = Intern(Util.JsonStr(row, "powerState")),
                        Tags = hasTags ? SelectedTags(tags) : new string[TagNames.Length]
                    };
                    inventory[id] = item;
                    if (writer != null)
                    {
                        sb.Clear();
                        sb.Append(Csv.Escape(id)).Append(',').Append(Csv.Escape(item.Name)).Append(',').Append(Csv.Escape(item.Type)).Append(',')
                          .Append(Csv.Escape(item.Location)).Append(',').Append(Csv.Escape(item.Rg)).Append(',').Append(Csv.Escape(item.Sub)).Append(',')
                          .Append(Csv.Escape(item.Kind)).Append(',').Append(Csv.Escape(item.Sku)).Append(',').Append(Csv.Escape(item.SkuBasis)).Append(',')
                          .Append(Csv.Escape(skuName)).Append(',').Append(Csv.Escape(Util.JsonStr(row, "skuTier"))).Append(',').Append(Csv.Escape(Util.JsonStr(row, "skuCapacity"))).Append(',')
                          .Append(Csv.Escape(item.PowerState)).Append(',').Append(Csv.Escape(item.Orphan)).Append(',').Append(Csv.Escape(hasTags ? tags.GetRawText() : ""));
                        foreach (var t in item.Tags) sb.Append(',').Append(Csv.Escape(t));
                        writer.WriteLine(sb.ToString());
                    }
                }
            }
            InventoryLoaded = true;
            return res;
        }

        public int LoadInventoryCsv(string path)
        {
            finalized = false;
            int n = 0;
            using (var tr = Util.OpenText(path))
            {
                var csv = new CsvReader(tr);
                var header = new List<string>();
                if (!csv.ReadAll(header)) { InventoryLoaded = true; return 0; }
                var map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < header.Count; i++) if (!map.ContainsKey(header[i].Trim())) map[header[i].Trim()] = i;
                Func<string, int> col = name => map.TryGetValue(name, out var ix) ? ix : -1;
                int cId = col("ResourceId");
                if (cId < 0) throw new InvalidDataException("Inventory file " + path + " has no ResourceId column.");
                var need = Enumerable.Repeat(true, header.Count).ToArray();
                var f = new string[header.Count];
                var tagIdx = TagNames.Select(t => col("Tag_" + t)).ToArray();
                Func<string, string> get = name => { int i = col(name); return i >= 0 ? (f[i] ?? "") : ""; };
                while (csv.ReadRecord(f, need))
                {
                    string id = Util.Lower(f[cId]);
                    if (id.Length == 0 || inventory.ContainsKey(id)) continue;
                    inventory[id] = new InvItem
                    {
                        Name = get("Name"), Type = Intern(Util.Lower(get("Type"))), Location = Intern(Util.NormLoc(get("Location"))), Rg = Intern(Util.Lower(get("ResourceGroup"))),
                        Sub = Intern(Util.Lower(get("SubscriptionId"))), Kind = Intern(get("Kind")), Sku = Intern(get("Sku")), SkuBasis = Intern(get("SkuBasis")),
                        Orphan = Intern(get("OrphanReason")), PowerState = Intern(get("PowerState")),
                        Tags = tagIdx.Select(i => i >= 0 && !string.IsNullOrEmpty(f[i]) ? f[i] : null).ToArray()
                    };
                    n++;
                }
            }
            InventoryLoaded = true;
            return n;
        }

        public int InventoryCount { get { return inventory.Count; } }
        public int SeriesCount { get { return series.Count; } }

        // ---------- analysis ----------
        bool finalized;
        Dictionary<string, double[]> resVec;          // resKey -> analysis-currency vector (all months)
        readonly Dictionary<string, ResInfo> infoCache = new Dictionary<string, ResInfo>(StringComparer.Ordinal);
        public string[] Currencies { get; private set; } = new string[0];
        public double[] CurrencyTotals { get; private set; } = new double[0];

        public void FinalizeData()
        {
            var totals = new Dictionary<string, double>(StringComparer.Ordinal);
            foreach (var s in series)
            {
                totals.TryGetValue(s.Currency, out double t);
                totals[s.Currency] = t + s.V.Sum();
            }
            var ordered = totals.OrderByDescending(kv => Math.Abs(kv.Value)).ToList();
            Currencies = ordered.Select(kv => kv.Key).ToArray();
            CurrencyTotals = ordered.Select(kv => kv.Value).ToArray();
            AnalysisCurrency = Currencies.Length > 0 ? Currencies[0] : "";
            resVec = new Dictionary<string, double[]>(StringComparer.Ordinal);
            foreach (var s in series)
            {
                if (s.Currency != AnalysisCurrency) continue;
                var v = GetArr(resVec, s.ResKey, MonthCount);
                for (int i = 0; i < MonthCount; i++) v[i] += s.V[i];
            }
            infoCache.Clear();
            finalized = true;
        }

        void Ensure()
        {
            if (!finalized) FinalizeData();
        }

        public string SubName(string sub)
        {
            if (subs.TryGetValue(sub, out var si) && si.Name.Length > 0) return si.Name;
            if (subNamesFromData.TryGetValue(sub, out var n)) return n;
            return sub;
        }

        public string MG(string sub)
        {
            return subs.TryGetValue(sub, out var si) && si.MG.Length > 0 ? si.MG : "(unknown)";
        }

        ResInfo Info(string resKey)
        {
            if (infoCache.TryGetValue(resKey, out var ri)) return ri;
            meta.TryGetValue(resKey, out var m);
            InvItem inv = null;
            if (m == null || !m.NoResource) inventory.TryGetValue(resKey, out inv);
            ri = new ResInfo { Key = resKey, Tags = new string[TagNames.Length] };
            if (m != null)
            {
                ri.Sub = m.Sub; ri.Rg = m.Rg; ri.Type = m.NoResource ? "(non-resource charges)" : m.Type; ri.Name = m.Name;
                ri.Location = m.Location; ri.ResourceId = m.ResourceId;
                for (int i = 0; i < TagNames.Length; i++) ri.Tags[i] = m.Tags[i];
            }
            else
            {
                ri.Sub = inv != null ? inv.Sub : Util.SubFromId(resKey); ri.Rg = inv != null ? inv.Rg : Util.RgFromId(resKey);
                ri.Type = inv != null ? inv.Type : Util.TypeFromId(resKey); ri.Name = inv != null ? inv.Name : Util.NameFromId(resKey);
                ri.Location = inv != null ? inv.Location : ""; ri.ResourceId = resKey;
            }
            if (inv != null)
            {
                if (!string.IsNullOrEmpty(inv.Name)) ri.Name = inv.Name;
                if (!string.IsNullOrEmpty(inv.Location)) ri.Location = inv.Location;
                ri.Sku = inv.Sku; ri.Orphan = inv.Orphan;
                for (int i = 0; i < TagNames.Length; i++) if (ri.Tags[i] == null) ri.Tags[i] = inv.Tags[i];
            }
            ri.Exists = (m != null && m.NoResource) ? "n/a" : (inv != null ? "Yes" : (InventoryLoaded ? "No" : "Unknown"));
            ri.Sku = ri.Sku ?? ""; ri.Orphan = ri.Orphan ?? ""; ri.Location = string.IsNullOrEmpty(ri.Location) ? "" : ri.Location;
            infoCache[resKey] = ri;
            return ri;
        }

        static string Status(double[] v, int n)
        {
            int first = -1, last = -1;
            for (int i = 0; i < n; i++) if (Math.Abs(v[i]) > 0.005) { if (first < 0) first = i; last = i; }
            if (first < 0) return "No cost";
            bool isNew = first > 0, stopped = last < n - 1;
            if (isNew && stopped) return "New & stopped";
            if (isNew) return "New";
            if (stopped) return "Stopped";
            return "Active";
        }

        double Sum(double[] v, int from, int to)
        {
            double s = 0;
            for (int i = from; i < to && i < v.Length; i++) s += v[i];
            return s;
        }

        double Change(double[] v, string method)
        {
            int n = CompleteMonths;
            if (n < 2) return 0;
            if (string.Equals(method, "Avg3", StringComparison.OrdinalIgnoreCase))
            {
                int k = Math.Max(1, Math.Min(3, n / 2));
                return Sum(v, n - k, n) / k - Sum(v, 0, k) / k;
            }
            return v[n - 1] - v[0];
        }

        double Baseline(double[] v, string method)
        {
            int n = CompleteMonths;
            if (n < 1) return 0;
            if (string.Equals(method, "Avg3", StringComparison.OrdinalIgnoreCase))
            {
                int k = Math.Max(1, Math.Min(3, n / 2));
                return Sum(v, 0, k) / k;
            }
            return v[0];
        }

        // Dimension value for grouping; returns null to skip.
        string Dim(string resKey, string sub, string service, string dim)
        {
            var ri = Info(resKey);
            switch (dim)
            {
                case "Subscription": return sub;
                case "ResourceGroup": return sub + S + (ri.Rg.Length > 0 ? ri.Rg : "(none)");
                case "ResourceType": return ri.Type.Length > 0 ? ri.Type : "(unknown)";
                case "Service": return service.Length > 0 ? service : "(unknown)";
                case "Location": return ri.Location.Length > 0 ? ri.Location : "(unknown)";
                case "ManagementGroup": return MG(sub);
                case "Resource": return resKey;
            }
            if (dim.StartsWith("Tag:", StringComparison.Ordinal))
            {
                int idx = Array.FindIndex(TagNames, t => t.Equals(dim.Substring(4), StringComparison.OrdinalIgnoreCase));
                if (idx < 0) return null;
                string v = ri.Tags[idx];
                return string.IsNullOrWhiteSpace(v) ? "(untagged)" : v.Trim();
            }
            throw new ArgumentException("Unknown dimension " + dim);
        }

        // Groups analysis-currency series by a dimension. Members tracks distinct resources/subscriptions.
        Dictionary<string, double[]> Group(string dim, Dictionary<string, HashSet<string>> members)
        {
            Ensure();
            var g = new Dictionary<string, double[]>(StringComparer.Ordinal);
            if (dim == "PricingModel" || dim == "ChargeType" || dim == "PublisherType")
            {
                int pos = dim == "PricingModel" ? 1 : (dim == "ChargeType" ? 2 : 3);
                if (DetailHasBreakdown)
                {
                    foreach (var kv in breakdown)
                    {
                        var p = kv.Key.Split(S);
                        if (p[4] != AnalysisCurrency) continue;
                        string key = p[pos].Length > 0 ? p[pos] : "(not reported)";
                        var a = GetArr(g, key, MonthCount);
                        for (int i = 0; i < MonthCount; i++) a[i] += kv.Value[i];
                        if (members != null) { if (!members.TryGetValue(key, out var hs)) members[key] = hs = new HashSet<string>(); hs.Add(p[0]); }
                    }
                }
                else
                {
                    foreach (var kv in scopeDims)
                    {
                        var p = kv.Key.Split(S);
                        if (!p[0].Equals(dim, StringComparison.OrdinalIgnoreCase) || p[3] != AnalysisCurrency) continue;
                        string key = p[2].Length > 0 ? p[2] : "(not reported)";
                        var a = GetArr(g, key, MonthCount);
                        for (int i = 0; i < MonthCount; i++) a[i] += kv.Value[i];
                        if (members != null) { if (!members.TryGetValue(key, out var hs)) members[key] = hs = new HashSet<string>(); hs.Add(p[1]); }
                    }
                }
                return g;
            }
            foreach (var s in series)
            {
                if (s.Currency != AnalysisCurrency) continue;
                string key = Dim(s.ResKey, s.Sub, s.Service, dim);
                if (key == null) continue;
                var a = GetArr(g, key, MonthCount);
                for (int i = 0; i < MonthCount; i++) a[i] += s.V[i];
                if (members != null)
                {
                    if (!members.TryGetValue(key, out var hs)) members[key] = hs = new HashSet<string>(StringComparer.Ordinal);
                    hs.Add(dim == "ManagementGroup" ? s.Sub : s.ResKey);
                }
            }
            return g;
        }

        public bool CanGroupBy(string dim)
        {
            if (dim == "PricingModel" || dim == "ChargeType" || dim == "PublisherType")
                return DetailHasBreakdown || scopeDimNames.Contains(dim);
            return true;
        }

        static DataTable NewTable(string name, params object[] cols)
        {
            var dt = new DataTable(name);
            for (int i = 0; i < cols.Length; i += 2) dt.Columns.Add((string)cols[i], (Type)cols[i + 1]);
            return dt;
        }

        string[] LabelColumns(string dim)
        {
            switch (dim)
            {
                case "Subscription": return new[] { "SubscriptionName", "SubscriptionId", "ManagementGroup" };
                case "ResourceGroup": return new[] { "SubscriptionName", "ResourceGroup" };
                case "ResourceType": return new[] { "ResourceType" };
                case "Service": return new[] { "MeterCategory" };
                case "Location": return new[] { "Location" };
                case "ManagementGroup": return new[] { "ManagementGroup" };
                case "Resource": return new[] { "ResourceType", "ResourceName", "ResourceGroup", "SubscriptionName", "Status" };
            }
            if (dim.StartsWith("Tag:", StringComparison.Ordinal)) return new[] { dim.Substring(4) };
            return new[] { dim };
        }

        object[] LabelValues(string dim, string key)
        {
            switch (dim)
            {
                case "Subscription": return new object[] { SubName(key), key, MG(key) };
                case "ResourceGroup": { var p = key.Split(S); return new object[] { SubName(p[0]), p[1] }; }
                case "Resource":
                    {
                        var ri = Info(key);
                        resVec.TryGetValue(key, out var v);
                        return new object[] { ri.Type, ri.Name, ri.Rg, SubName(ri.Sub ?? ""), v != null ? Status(v, CompleteMonths) : "" };
                    }
            }
            return new object[] { key };
        }

        string CountColumn(string dim)
        {
            switch (dim)
            {
                case "Subscription": case "ResourceGroup": case "ResourceType": case "Service": case "Location":
                    return "Resources";
                case "ManagementGroup": case "PricingModel": case "ChargeType": case "PublisherType": return "Subscriptions";
            }
            return dim.StartsWith("Tag:", StringComparison.Ordinal) ? "Resources" : null;
        }

        // Wide table: labels, [count], months, Total, Share, Change, ChangePct (analysis currency, sorted by total desc).
        public DataTable BuildGroupTable(string dim, int top)
        {
            Ensure();
            var members = new Dictionary<string, HashSet<string>>(StringComparer.Ordinal);
            var g = Group(dim, members);
            var labels = LabelColumns(dim);
            string countCol = CountColumn(dim);
            var dt = new DataTable("By" + dim.Replace(":", ""));
            foreach (var l in labels) dt.Columns.Add(l, typeof(string));
            if (countCol != null) dt.Columns.Add(countCol, typeof(int));
            foreach (var m in MonthLabels) dt.Columns.Add(m, typeof(double));
            dt.Columns.Add("Total", typeof(double));
            dt.Columns.Add("Share", typeof(double));
            dt.Columns.Add("FirstToLastChange", typeof(double));
            dt.Columns.Add("FirstToLastChangePct", typeof(double));
            double grand = g.Values.Sum(v => v.Sum());
            var rows = g.Select(kv => new { kv.Key, V = kv.Value, T = kv.Value.Sum() }).OrderByDescending(x => x.T);
            int count = 0;
            foreach (var x in rows)
            {
                if (top > 0 && count >= top) break;
                var r = dt.NewRow();
                var lv = LabelValues(dim, x.Key);
                for (int i = 0; i < labels.Length; i++) r[i] = lv[i];
                int c = labels.Length;
                if (countCol != null) r[c++] = members.TryGetValue(x.Key, out var hs) ? hs.Count : 0;
                for (int i = 0; i < MonthCount; i++) r[c++] = Math.Round(x.V[i], 2);
                r[c++] = Math.Round(x.T, 2);
                r[c++] = grand != 0 ? x.T / grand : 0;
                if (CompleteMonths >= 2)
                {
                    double ch = x.V[CompleteMonths - 1] - x.V[0];
                    r[c++] = Math.Round(ch, 2);
                    if (Math.Abs(x.V[0]) > 0.005) r[c] = ch / x.V[0]; else r[c] = DBNull.Value;
                }
                dt.Rows.Add(r);
                count++;
            }
            return dt;
        }

        public double[] GetMonthlyTotals(string currency)
        {
            var t = new double[MonthCount];
            foreach (var s in series)
                if (currency == null || s.Currency == currency)
                    for (int i = 0; i < MonthCount; i++) t[i] += s.V[i];
            return t;
        }

        public double[] GetUsdTotals() { return hasUsd ? (double[])usd.Clone() : null; }

        // Top movers with a month-by-month change breakdown (complete months only).
        public DataTable BuildMovers(string level, int top, bool increase, string method)
        {
            Ensure();
            int n = CompleteMonths;
            var members = new Dictionary<string, HashSet<string>>(StringComparer.Ordinal);
            Dictionary<string, double[]> g = level == "Resource" ? resVec : Group(level, members);
            var labels = level == "Resource" ? new[] { "ResourceType", "ResourceName", "ResourceGroup", "SubscriptionName", "Status" } : LabelColumns(level);
            var dt = new DataTable((increase ? "Increase_" : "Decrease_") + level);
            dt.Columns.Add("Rank", typeof(int));
            foreach (var l in labels) dt.Columns.Add(l, typeof(string));
            if (level == "ResourceType") dt.Columns.Add("Resources", typeof(int));
            dt.Columns.Add("Baseline", typeof(double));
            dt.Columns.Add("LastMonth", typeof(double));
            for (int i = 1; i < n; i++) dt.Columns.Add("Δ " + MonthLabels[i], typeof(double));
            dt.Columns.Add("TotalChange", typeof(double));
            dt.Columns.Add("ChangePct", typeof(double));
            dt.Columns.Add("PeriodTotal", typeof(double));
            if (level == "Resource") dt.Columns.Add("ResourceId", typeof(string));
            if (n < 2) return dt;
            var cand = g.Select(kv => new { kv.Key, V = kv.Value, C = Change(kv.Value, method) })
                        .Where(x => increase ? x.C > 0.005 : x.C < -0.005);
            cand = increase ? cand.OrderByDescending(x => x.C) : cand.OrderBy(x => x.C);
            int rank = 0;
            foreach (var x in cand.Take(top))
            {
                var r = dt.NewRow();
                int c = 0;
                r[c++] = ++rank;
                var lv = LabelValues(level, x.Key);
                for (int i = 0; i < labels.Length; i++) r[c++] = lv[i];
                if (level == "ResourceType") r[c++] = members.TryGetValue(x.Key, out var hs) ? hs.Count : 0;
                double b = Baseline(x.V, method);
                r[c++] = Math.Round(b, 2);
                r[c++] = Math.Round(x.V[n - 1], 2);
                for (int i = 1; i < n; i++) r[c++] = Math.Round(x.V[i] - x.V[i - 1], 2);
                r[c++] = Math.Round(x.C, 2);
                if (Math.Abs(b) > 0.005) r[c] = x.C / b; else r[c] = DBNull.Value;
                c++;
                r[c++] = Math.Round(Sum(x.V, 0, n), 2);
                if (level == "Resource") r[c++] = Info(x.Key).ResourceId;
                dt.Rows.Add(r);
            }
            return dt;
        }

        // Month-over-month anomalies at resource level. Returns up to 'max' rows; full list via WriteAnomaliesCsv.
        List<Tuple<string, int, double, double>> anomalies;
        public int AnomalyCount { get { return anomalies == null ? 0 : anomalies.Count; } }

        public DataTable BuildAnomalies(double pctThreshold, double minAmount, int max)
        {
            Ensure();
            int n = CompleteMonths;
            anomalies = new List<Tuple<string, int, double, double>>();
            foreach (var kv in resVec)
            {
                var v = kv.Value;
                for (int i = 1; i < n; i++)
                {
                    double d = v[i] - v[i - 1];
                    if (Math.Abs(d) < minAmount) continue;
                    if (Math.Abs(v[i - 1]) > 0.005 && Math.Abs(d) / Math.Abs(v[i - 1]) * 100.0 < pctThreshold) continue;
                    anomalies.Add(Tuple.Create(kv.Key, i, v[i - 1], v[i]));
                }
            }
            anomalies.Sort((a, b) => Math.Abs(b.Item4 - b.Item3).CompareTo(Math.Abs(a.Item4 - a.Item3)));
            return AnomalyTable(max);
        }

        DataTable AnomalyTable(int max)
        {
            var dt = NewTable("Anomalies", "Month", typeof(string), "Direction", typeof(string), "ResourceType", typeof(string), "ResourceName", typeof(string),
                "ResourceGroup", typeof(string), "SubscriptionName", typeof(string), "PreviousMonth", typeof(double), "ThisMonth", typeof(double),
                "Change", typeof(double), "ChangePct", typeof(double), "ResourceId", typeof(string));
            foreach (var a in anomalies.Take(max <= 0 ? int.MaxValue : max)) dt.Rows.Add(AnomalyValues(a));
            return dt;
        }

        object[] AnomalyValues(Tuple<string, int, double, double> a)
        {
            var ri = Info(a.Item1);
            double d = a.Item4 - a.Item3;
            string dir = Math.Abs(a.Item3) <= 0.005 ? "New spend" : (Math.Abs(a.Item4) <= 0.005 ? "Spend stopped" : (d > 0 ? "Increase" : "Decrease"));
            return new object[] { MonthLabels[a.Item2], dir, ri.Type, ri.Name, ri.Rg, SubName(ri.Sub ?? ""), Math.Round(a.Item3, 2), Math.Round(a.Item4, 2), Math.Round(d, 2),
                Math.Abs(a.Item3) > 0.005 ? (object)(d / a.Item3) : DBNull.Value, ri.ResourceId };
        }

        // Streams all anomalies (no intermediate DataTable).
        public void WriteAnomaliesCsv(string path)
        {
            if (anomalies == null) return;
            using (var w = new StreamWriter(path, false, new UTF8Encoding(true), 1 << 20))
            {
                w.WriteLine("Month,Direction,ResourceType,ResourceName,ResourceGroup,SubscriptionName,PreviousMonth,ThisMonth,Change,ChangePct,ResourceId");
                var sb = new StringBuilder(512);
                foreach (var a in anomalies)
                {
                    var v = AnomalyValues(a);
                    sb.Clear();
                    for (int i = 0; i < v.Length; i++)
                    {
                        if (i > 0) sb.Append(',');
                        if (v[i] is double d) sb.Append(Csv.Num(d)); else if (v[i] is string s) sb.Append(Csv.EscapeSafe(s));
                    }
                    w.WriteLine(sb.ToString());
                }
            }
        }

        // New resources (first cost after month 1) or stopped (no cost in last complete month).
        public DataTable BuildNewOrStopped(bool isNew, int top)
        {
            Ensure();
            int n = CompleteMonths;
            var dt = NewTable(isNew ? "NewResources" : "StoppedResources", "ResourceType", typeof(string), "ResourceName", typeof(string), "ResourceGroup", typeof(string),
                "SubscriptionName", typeof(string), "FirstCostMonth", typeof(string), "LastCostMonth", typeof(string), "LastMonthCost", typeof(double),
                "PeriodTotal", typeof(double), "ExistsInInventory", typeof(string), "ResourceId", typeof(string));
            if (n < 2) return dt;
            var list = new List<Tuple<string, int, int, double>>();
            foreach (var kv in resVec)
            {
                int first = -1, last = -1;
                for (int i = 0; i < n; i++) if (Math.Abs(kv.Value[i]) > 0.005) { if (first < 0) first = i; last = i; }
                if (first < 0) continue;
                if (isNew ? first > 0 : last < n - 1) list.Add(Tuple.Create(kv.Key, first, last, Sum(kv.Value, 0, n)));
            }
            foreach (var x in list.OrderByDescending(t => isNew ? resVec[t.Item1][n - 1] : t.Item4).Take(top <= 0 ? int.MaxValue : top))
            {
                var ri = Info(x.Item1);
                dt.Rows.Add(ri.Type, ri.Name, ri.Rg, SubName(ri.Sub ?? ""), MonthLabels[x.Item2], MonthLabels[x.Item3], Math.Round(resVec[x.Item1][n - 1], 2), Math.Round(x.Item4, 2), ri.Exists, ri.ResourceId);
            }
            return dt;
        }

        public int CountNewOrStopped(bool isNew)
        {
            Ensure();
            int n = CompleteMonths, count = 0;
            if (n < 2) return 0;
            foreach (var v in resVec.Values)
            {
                int first = -1, last = -1;
                for (int i = 0; i < n; i++) if (Math.Abs(v[i]) > 0.005) { if (first < 0) first = i; last = i; }
                if (first >= 0 && (isNew ? first > 0 : last < n - 1)) count++;
            }
            return count;
        }

        public DataTable BuildOrphans()
        {
            Ensure();
            int n = CompleteMonths;
            var dt = NewTable("Orphans", "Finding", typeof(string), "ResourceType", typeof(string), "ResourceName", typeof(string), "ResourceGroup", typeof(string),
                "SubscriptionName", typeof(string), "Location", typeof(string), "Sku", typeof(string), "LastMonthCost", typeof(double), "PeriodTotal", typeof(double), "ResourceId", typeof(string));
            var rows = new List<object[]>();
            foreach (var kv in inventory)
            {
                if (string.IsNullOrEmpty(kv.Value.Orphan)) continue;
                if (allowedSubs != null && !allowedSubs.Contains(kv.Value.Sub)) continue;
                if (excludedSubs.Contains(kv.Value.Sub)) continue;
                resVec.TryGetValue(kv.Key, out var v);
                double last = v != null && n > 0 ? v[n - 1] : 0, tot = v != null ? Sum(v, 0, n) : 0;
                rows.Add(new object[] { kv.Value.Orphan, kv.Value.Type, kv.Value.Name, kv.Value.Rg, SubName(kv.Value.Sub), kv.Value.Location, kv.Value.Sku, Math.Round(last, 2), Math.Round(tot, 2), kv.Key });
            }
            foreach (var r in rows.OrderByDescending(r => (double)r[7]).ThenBy(r => (string)r[0])) dt.Rows.Add(r);
            return dt;
        }

        // Returns {PeriodTotal, LastCompleteMonth} for a resource id (analysis currency), or null.
        public double[] GetResourceCost(string resourceId)
        {
            Ensure();
            if (!resVec.TryGetValue(Util.Lower(resourceId), out var v)) return null;
            return new[] { Sum(v, 0, CompleteMonths), CompleteMonths > 0 ? v[CompleteMonths - 1] : 0 };
        }

        // ---------- raw / pivot data ----------
        List<int> rawOrder;

        List<int> RawOrder()
        {
            if (rawOrder == null || rawOrder.Count != series.Count)
            {
                rawOrder = Enumerable.Range(0, series.Count).ToList();
                var tot = series.Select(s => s.V.Sum()).ToArray();
                rawOrder.Sort((a, b) => tot[b].CompareTo(tot[a]));
            }
            return rawOrder;
        }

        public int RawRowCount { get { return series.Count; } }

        public DataTable NewRawTable()
        {
            var dt = new DataTable("RawData");
            foreach (var c in new[] { "SubscriptionName", "SubscriptionId", "ManagementGroup", "ResourceGroup", "ResourceType", "ResourceName", "Location", "MeterCategory", "Currency", "Sku", "Status", "ExistsInInventory", "OrphanFinding" })
                dt.Columns.Add(c, typeof(string));
            foreach (var t in TagNames) dt.Columns.Add("Tag_" + t, typeof(string));
            foreach (var m in MonthLabels) dt.Columns.Add(m, typeof(double));
            dt.Columns.Add("Total", typeof(double));
            dt.Columns.Add("MonthlyAverage", typeof(double));
            dt.Columns.Add("ResourceId", typeof(string));
            return dt;
        }

        object[] RawValues(Series s)
        {
            var ri = Info(s.ResKey);
            var vals = new object[13 + TagNames.Length + MonthCount + 3];
            int c = 0;
            vals[c++] = SubName(s.Sub); vals[c++] = s.Sub; vals[c++] = MG(s.Sub); vals[c++] = ri.Rg; vals[c++] = ri.Type; vals[c++] = ri.Name; vals[c++] = ri.Location;
            vals[c++] = s.Service; vals[c++] = s.Currency; vals[c++] = ri.Sku; vals[c++] = Status(s.V, Math.Max(1, CompleteMonths)); vals[c++] = ri.Exists; vals[c++] = ri.Orphan;
            for (int t = 0; t < TagNames.Length; t++) vals[c++] = ri.Tags[t] ?? "";
            double tot = 0;
            for (int i = 0; i < MonthCount; i++) { vals[c++] = Math.Round(s.V[i], 4); tot += s.V[i]; }
            vals[c++] = Math.Round(tot, 4);
            vals[c++] = Math.Round(tot / MonthCount, 4);
            vals[c++] = ri.ResourceId ?? "";
            return vals;
        }

        // Rows sorted by total cost descending. Use start/count to split across worksheets.
        public DataTable BuildRawTable(int start, int count)
        {
            Ensure();
            var dt = NewRawTable();
            var order = RawOrder();
            int end = Math.Min(order.Count, start + count);
            dt.BeginLoadData();
            for (int i = start; i < end; i++) dt.LoadDataRow(RawValues(series[order[i]]), true);
            dt.EndLoadData();
            return dt;
        }

        public void WriteRawCsv(string path)
        {
            Ensure();
            var cols = NewRawTable().Columns.Cast<DataColumn>().ToList();
            using (var w = new StreamWriter(path, false, new UTF8Encoding(true), 1 << 20))
            {
                w.WriteLine(string.Join(",", cols.Select(c => Csv.Escape(c.ColumnName))));
                var sb = new StringBuilder(1024);
                foreach (int idx in RawOrder())
                {
                    var v = RawValues(series[idx]);
                    sb.Clear();
                    for (int i = 0; i < v.Length; i++)
                    {
                        if (i > 0) sb.Append(',');
                        if (v[i] is double d) sb.Append(Csv.Num(d)); else sb.Append(Csv.EscapeSafe((string)v[i]));
                    }
                    w.WriteLine(sb.ToString());
                }
            }
        }

        // Long format: one row per resource/meter/currency/month with non-zero cost.
        public long WriteLongCsv(string path)
        {
            Ensure();
            long n = 0;
            using (var w = new StreamWriter(path, false, new UTF8Encoding(true), 1 << 20))
            {
                w.WriteLine("Month,SubscriptionId,SubscriptionName,ResourceGroup,ResourceType,ResourceName,MeterCategory,Currency,Cost,ResourceId");
                foreach (var s in series)
                {
                    var ri = Info(s.ResKey);
                    string prefix = null;
                    for (int i = 0; i < MonthCount; i++)
                    {
                        if (s.V[i] == 0) continue;
                        if (prefix == null)
                            prefix = string.Join(",", Csv.Escape(s.Sub), Csv.EscapeSafe(SubName(s.Sub)), Csv.EscapeSafe(ri.Rg), Csv.Escape(ri.Type), Csv.EscapeSafe(ri.Name), Csv.EscapeSafe(s.Service), Csv.Escape(s.Currency));
                        w.Write(MonthLabels[i]); w.Write(','); w.Write(prefix); w.Write(','); w.Write(Csv.Num(s.V[i])); w.Write(','); w.WriteLine(Csv.Escape(ri.ResourceId));
                        n++;
                    }
                }
            }
            return n;
        }

        public string PivotLevel { get; private set; }

        // Aggregated source for pivot tables; coarsens automatically to fit one worksheet.
        public DataTable BuildPivotSource(int maxRows)
        {
            Ensure();
            string[][] levels =
            {
                new[] { "ManagementGroup", "SubscriptionName", "SubscriptionId", "ResourceGroup", "ResourceType", "Location", "MeterCategory", "Currency" },
                new[] { "ManagementGroup", "SubscriptionName", "SubscriptionId", "ResourceGroup", "ResourceType", "Currency" },
                new[] { "ManagementGroup", "SubscriptionName", "SubscriptionId", "ResourceGroup", "Currency" },
                new[] { "ManagementGroup", "SubscriptionName", "SubscriptionId", "Currency" }
            };
            foreach (var cols in levels)
            {
                var g = new Dictionary<string, double[]>(StringComparer.Ordinal);
                var labels = new Dictionary<string, string[]>(StringComparer.Ordinal);
                bool tooMany = false;
                foreach (var s in series)
                {
                    var ri = Info(s.ResKey);
                    var lv = cols.Select(c => c == "ManagementGroup" ? MG(s.Sub) : c == "SubscriptionName" ? SubName(s.Sub) : c == "SubscriptionId" ? s.Sub :
                        c == "ResourceGroup" ? ri.Rg : c == "ResourceType" ? ri.Type : c == "Location" ? ri.Location : c == "MeterCategory" ? s.Service : s.Currency).ToArray();
                    string key = string.Join(S.ToString(), lv);
                    if (!g.TryGetValue(key, out var a))
                    {
                        if (g.Count >= maxRows) { tooMany = true; break; }
                        a = new double[MonthCount]; g[key] = a; labels[key] = lv;
                    }
                    for (int i = 0; i < MonthCount; i++) a[i] += s.V[i];
                }
                if (tooMany) continue;
                var dt = new DataTable("PivotSource");
                foreach (var c in cols) dt.Columns.Add(c, typeof(string));
                foreach (var m in MonthLabels) dt.Columns.Add(m, typeof(double));
                dt.Columns.Add("Total", typeof(double));
                dt.BeginLoadData();
                foreach (var kv in g.OrderByDescending(kv => kv.Value.Sum()))
                {
                    var row = new object[cols.Length + MonthCount + 1];
                    for (int i = 0; i < cols.Length; i++) row[i] = labels[kv.Key][i];
                    for (int i = 0; i < MonthCount; i++) row[cols.Length + i] = Math.Round(kv.Value[i], 2);
                    row[row.Length - 1] = Math.Round(kv.Value.Sum(), 2);
                    dt.LoadDataRow(row, true);
                }
                dt.EndLoadData();
                PivotLevel = string.Join(" > ", cols);
                return dt;
            }
            throw new InvalidOperationException("Pivot source exceeds " + maxRows + " rows even at subscription level.");
        }

        // ---------- reconciliation ----------
        public DataTable BuildReconciliation(double tolerancePct, double toleranceAbs)
        {
            Ensure();
            var detail = new Dictionary<string, double[]>(StringComparer.Ordinal);
            foreach (var s in series) { var a = GetArr(detail, s.Sub + S + s.Currency, MonthCount); for (int i = 0; i < MonthCount; i++) a[i] += s.V[i]; }
            var dt = NewTable("Reconciliation", "SubscriptionName", typeof(string), "SubscriptionId", typeof(string), "Month", typeof(string), "Currency", typeof(string),
                "DetailCost", typeof(double), "ScopeSummaryCost", typeof(double), "Difference", typeof(double), "DifferencePct", typeof(double), "Result", typeof(string));
            var keys = new HashSet<string>(detail.Keys, StringComparer.Ordinal);
            keys.UnionWith(scopeTotals.Keys);
            foreach (var key in keys.OrderBy(k => k))
            {
                var p = key.Split(S);
                detail.TryGetValue(key, out var d);
                scopeTotals.TryGetValue(key, out var sc);
                for (int i = 0; i < MonthCount; i++)
                {
                    double dv = d != null ? d[i] : 0, sv = sc != null ? sc[i] : 0;
                    if (Math.Abs(dv) < 0.005 && Math.Abs(sv) < 0.005) continue;
                    double diff = dv - sv;
                    string res = Math.Abs(diff) <= Math.Max(toleranceAbs, Math.Abs(sv) * tolerancePct / 100.0) ? "OK" : (sc == null ? "Not in scope summary" : (d == null ? "Missing in detail" : "Mismatch"));
                    dt.Rows.Add(SubName(p[0]), p[0], MonthLabels[i], p[1], Math.Round(dv, 2), Math.Round(sv, 2), Math.Round(diff, 2), Math.Abs(sv) > 0.005 ? (object)(diff / sv) : DBNull.Value, res);
                }
            }
            return dt;
        }

        // ---------- commitments / savings ----------
        public DataTable BuildPaygComparison()
        {
            var dt = NewTable("PaygComparison", "Month", typeof(string), "Currency", typeof(string), "PayAsYouGoEquivalent", typeof(double), "ActualOrAmortizedCost", typeof(double), "EstimatedSavings", typeof(double), "SavingsPct", typeof(double));
            foreach (var kv in payg)
            {
                paygCost.TryGetValue(kv.Key, out var c);
                for (int i = 0; i < MonthCount; i++)
                {
                    double p = kv.Value[i], a = c != null ? c[i] : 0;
                    if (Math.Abs(p) < 0.005 && Math.Abs(a) < 0.005) continue;
                    dt.Rows.Add(MonthLabels[i], kv.Key, Math.Round(p, 2), Math.Round(a, 2), Math.Round(p - a, 2), Math.Abs(p) > 0.005 ? (object)((p - a) / p) : DBNull.Value);
                }
            }
            return dt;
        }

        // ---------- forecasting ----------
        public sealed class ForecastStats
        {
            public int Points { get; set; }
            public double Slope { get; set; }
            public double Intercept { get; set; }
            public double R2 { get; set; }
            public double Mape { get; set; }
            public double StdError { get; set; }
            public double RunRate { get; set; }
            public double NextPeriodLinear { get; set; }
            public double NextPeriodRunRate { get; set; }
            public string Note { get; set; }
        }

        static readonly double[] TTable = { 0, 12.706, 4.303, 3.182, 2.776, 2.571, 2.447, 2.365, 2.306, 2.262, 2.228, 2.201, 2.179, 2.160, 2.145, 2.131, 2.120, 2.110, 2.101, 2.093, 2.086, 2.080, 2.074, 2.069, 2.064, 2.060, 2.056, 2.052, 2.048, 2.045, 2.042 };

        public static ForecastStats Fit(double[] y, int horizon, out double[] fitted, out double[] fc, out double[] lo, out double[] hi)
        {
            int n = y.Length;
            var st = new ForecastStats { Points = n };
            fitted = new double[n]; fc = new double[horizon]; lo = new double[horizon]; hi = new double[horizon];
            int k = Math.Min(3, n);
            st.RunRate = k > 0 ? y.Skip(n - k).Average() : 0;
            st.NextPeriodRunRate = st.RunRate * horizon;
            if (n < 3)
            {
                for (int h = 0; h < horizon; h++) { fc[h] = st.RunRate; lo[h] = st.RunRate; hi[h] = st.RunRate; }
                for (int i = 0; i < n; i++) fitted[i] = y[i];
                st.Note = "Fewer than 3 complete months: run-rate only.";
                st.NextPeriodLinear = st.NextPeriodRunRate;
                return st;
            }
            double xm = (n + 1) / 2.0, ym = y.Average(), sxy = 0, sxx = 0;
            for (int i = 0; i < n; i++) { double x = i + 1; sxy += (x - xm) * (y[i] - ym); sxx += (x - xm) * (x - xm); }
            double b = sxx > 0 ? sxy / sxx : 0, a = ym - b * xm;
            double sse = 0, sst = 0, ape = 0; int apeN = 0;
            for (int i = 0; i < n; i++)
            {
                fitted[i] = a + b * (i + 1);
                sse += Math.Pow(y[i] - fitted[i], 2); sst += Math.Pow(y[i] - ym, 2);
                if (Math.Abs(y[i]) > 0.005) { ape += Math.Abs((y[i] - fitted[i]) / y[i]); apeN++; }
            }
            double s = Math.Sqrt(sse / Math.Max(1, n - 2));
            double t = (n - 2) < TTable.Length ? TTable[Math.Max(1, n - 2)] : 1.96;
            for (int h = 0; h < horizon; h++)
            {
                double x0 = n + h + 1;
                double f = a + b * x0;
                double se = s * Math.Sqrt(1 + 1.0 / n + Math.Pow(x0 - xm, 2) / sxx);
                fc[h] = Math.Max(0, f); lo[h] = Math.Max(0, f - t * se); hi[h] = Math.Max(0, f + t * se);
            }
            st.Slope = b; st.Intercept = a; st.R2 = sst > 0 ? 1 - sse / sst : 0; st.StdError = s; st.Mape = apeN > 0 ? ape / apeN : 0;
            st.NextPeriodLinear = fc.Sum();
            st.Note = st.R2 < 0.3 ? "Low R²: the linear trend explains little of the monthly variation; prefer the run-rate and the prediction interval." : "";
            return st;
        }

        public ForecastStats LastForecast { get; private set; }

        static string AddMonths(string label, int add)
        {
            int y = int.Parse(label.Substring(0, 4), Util.Inv), m = int.Parse(label.Substring(5, 2), Util.Inv);
            int k = y * 12 + m - 1 + add;
            return (k / 12).ToString("0000", Util.Inv) + "-" + (k % 12 + 1).ToString("00", Util.Inv);
        }

        public DataTable BuildForecastTable(int horizon)
        {
            Ensure();
            int n = CompleteMonths;
            var totals = GetMonthlyTotals(AnalysisCurrency);
            var y = totals.Take(n).ToArray();
            double[] fitted, fc, lo, hi;
            LastForecast = Fit(y, horizon, out fitted, out fc, out lo, out hi);
            var dt = NewTable("Forecast", "Month", typeof(string), "Kind", typeof(string), "ActualCost", typeof(double), "TrendLine", typeof(double),
                "LinearForecast", typeof(double), "Lower95", typeof(double), "Upper95", typeof(double), "RunRateForecast", typeof(double));
            for (int i = 0; i < n; i++) dt.Rows.Add(MonthLabels[i], "Actual", Math.Round(y[i], 2), Math.Round(fitted[i], 2), DBNull.Value, DBNull.Value, DBNull.Value, DBNull.Value);
            string lastLabel = n > 0 ? MonthLabels[n - 1] : AddMonths(MonthLabels[0], -1);
            for (int h = 0; h < horizon; h++)
            {
                string lbl = AddMonths(lastLabel, h + 1);
                int idx = Array.IndexOf(MonthLabels, lbl);
                object actual = idx >= n && idx < MonthCount ? (object)Math.Round(totals[idx], 2) : DBNull.Value;
                dt.Rows.Add(lbl, actual == DBNull.Value ? "Forecast" : "Forecast (partial actual)", actual, DBNull.Value, Math.Round(fc[h], 2), Math.Round(lo[h], 2), Math.Round(hi[h], 2), Math.Round(LastForecast.RunRate, 2));
            }
            return dt;
        }

        public DataTable BuildGroupForecast(string dim, int top, int horizon)
        {
            Ensure();
            int n = CompleteMonths;
            var members = new Dictionary<string, HashSet<string>>(StringComparer.Ordinal);
            var g = Group(dim, members);
            var labels = LabelColumns(dim);
            var dt = new DataTable("Forecast_" + dim);
            foreach (var l in labels) dt.Columns.Add(l, typeof(string));
            foreach (var c in new[] { "PeriodTotal", "LastMonth", "AvgLast3", "SlopePerMonth", "R2", "NextPeriodLinear", "NextPeriodRunRate", "ProjectedChange" }) dt.Columns.Add(c, typeof(double));
            dt.Columns.Add("Trend", typeof(string));
            foreach (var kv in g.OrderByDescending(kv => Sum(kv.Value, 0, n)).Take(top))
            {
                var y = kv.Value.Take(n).ToArray();
                double[] f1, f2, f3, f4;
                var st = Fit(y, horizon, out f1, out f2, out f3, out f4);
                double last = n > 0 ? y[n - 1] : 0;
                double rel = Math.Abs(st.RunRate) > 0.005 ? st.Slope / st.RunRate : 0;
                string trend = n < 3 ? "n/a" : (rel > 0.02 ? "Increasing" : (rel < -0.02 ? "Decreasing" : "Stable"));
                var row = new List<object>(LabelValues(dim, kv.Key).Take(labels.Length));
                row.AddRange(new object[] { Math.Round(Sum(y, 0, n), 2), Math.Round(last, 2), Math.Round(st.RunRate, 2), Math.Round(st.Slope, 2), Math.Round(st.R2, 3),
                    Math.Round(st.NextPeriodLinear, 2), Math.Round(st.NextPeriodRunRate, 2), Math.Round(st.NextPeriodLinear - Sum(y, Math.Max(0, n - horizon), n), 2), trend });
                dt.Rows.Add(row.ToArray());
            }
            return dt;
        }

        // ---------- summary metrics ----------
        public Dictionary<string, double> GetMetrics()
        {
            Ensure();
            int n = CompleteMonths;
            var m = new Dictionary<string, double>(StringComparer.Ordinal);
            var t = GetMonthlyTotals(AnalysisCurrency);
            double total = Sum(t, 0, n);
            m["CompleteMonths"] = n;
            m["TotalCost"] = total;
            m["PartialMonthCost"] = Sum(t, n, MonthCount);
            m["AverageMonthly"] = n > 0 ? total / n : 0;
            m["FirstMonthCost"] = n > 0 ? t[0] : 0;
            m["LastMonthCost"] = n > 0 ? t[n - 1] : 0;
            m["FirstToLastChange"] = n > 1 ? t[n - 1] - t[0] : 0;
            m["FirstToLastChangePct"] = n > 1 && Math.Abs(t[0]) > 0.005 ? (t[n - 1] - t[0]) / t[0] : double.NaN;
            int peak = 0, low = 0;
            for (int i = 1; i < n; i++) { if (t[i] > t[peak]) peak = i; if (t[i] < t[low]) low = i; }
            m["PeakMonthIndex"] = peak; m["PeakMonthCost"] = n > 0 ? t[peak] : 0;
            m["LowMonthIndex"] = low; m["LowMonthCost"] = n > 0 ? t[low] : 0;
            var resTotals = resVec.Where(kv => !kv.Key.StartsWith("nores:", StringComparison.Ordinal)).Select(kv => Sum(kv.Value, 0, n)).Where(v => Math.Abs(v) > 0.005).OrderByDescending(v => v).ToList();
            m["ResourcesWithCost"] = resTotals.Count;
            m["ResourceTypes"] = resVec.Keys.Where(k => !k.StartsWith("nores:", StringComparison.Ordinal)).Select(k => Info(k).Type).Distinct().Count();
            m["SubscriptionsWithCost"] = series.Where(s => s.Currency == AnalysisCurrency && Sum(s.V, 0, MonthCount) != 0).Select(s => s.Sub).Distinct().Count();
            m["NonResourceCost"] = resVec.Where(kv => kv.Key.StartsWith("nores:", StringComparison.Ordinal)).Sum(kv => Sum(kv.Value, 0, n));
            m["CostNotInInventory"] = InventoryLoaded ? resVec.Where(kv => !kv.Key.StartsWith("nores:", StringComparison.Ordinal) && !inventory.ContainsKey(kv.Key)).Sum(kv => Sum(kv.Value, 0, n)) : double.NaN;
            double resSum = resTotals.Sum(), acc = 0; int cnt = 0;
            bool p50 = false, p80 = false, p90 = false;
            foreach (var v in resTotals)
            {
                acc += v; cnt++;
                if (!p50 && acc >= resSum * 0.5) { m["Pareto50Count"] = cnt; p50 = true; }
                if (!p80 && acc >= resSum * 0.8) { m["Pareto80Count"] = cnt; p80 = true; }
                if (!p90 && acc >= resSum * 0.9) { m["Pareto90Count"] = cnt; p90 = true; break; }
            }
            for (int i = 0; i < TagNames.Length; i++)
            {
                double untagged = 0;
                foreach (var kv in resVec) { if (string.IsNullOrWhiteSpace(Info(kv.Key).Tags[i])) untagged += Sum(kv.Value, 0, n); }
                m["UntaggedShare:" + TagNames[i]] = total != 0 ? untagged / total : double.NaN;
            }
            double orphanLast = 0; int orphanCount = 0;
            foreach (var kv in inventory)
            {
                if (string.IsNullOrEmpty(kv.Value.Orphan)) continue;
                if (allowedSubs != null && !allowedSubs.Contains(kv.Value.Sub)) continue;
                if (excludedSubs.Contains(kv.Value.Sub)) continue;
                orphanCount++;
                if (n > 0 && resVec.TryGetValue(kv.Key, out var v)) orphanLast += v[n - 1];
            }
            m["OrphanCount"] = orphanCount; m["OrphanLastMonthCost"] = orphanLast;
            m["NewResources"] = CountNewOrStopped(true); m["StoppedResources"] = CountNewOrStopped(false);
            double pg = 0, pc = 0;
            foreach (var kv in payg) if (kv.Key == AnalysisCurrency) { pg += Sum(kv.Value, 0, n); if (paygCost.TryGetValue(kv.Key, out var c)) pc += Sum(c, 0, n); }
            if (pg > 0) { m["PaygEquivalent"] = pg; m["PaygSavings"] = pg - pc; }
            return m;
        }
    }
}
