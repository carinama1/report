// iPOS WhatsApp Daily Sales Report
// Engine : Windows Script Host JScript (cscript.exe) - built into Windows XP+
// Usage  : cscript //nologo send_report.js
// No external dependencies required.

// ---- DEBUG MODE ----
// Set to true to print raw SQL, raw output, and skip sending to WhatsApp.
// Set to false for normal production use.
var DEBUG = false

var env = WScript.CreateObject("WScript.Shell").Environment("Process");
// DEBUG can also be turned on via environment (DEBUG=1) without editing this file.
// In DEBUG the JSON is still built and UPLOADED, but WhatsApp/Telegram sending is skipped
// (handy for re-generating a day's report without messaging anyone).
if (/^(1|true|yes)$/i.test(String(env("DEBUG") || ""))) DEBUG = true;
var fso = WScript.CreateObject("Scripting.FileSystemObject");
var SCRIPT_DIR = fso.GetParentFolderName(WScript.ScriptFullName);

// ---- Config (set by config.bat before calling this script) ----
var DB_HOST = env("DB_HOST") || "192.168.1.120";
var DB_PORT = env("DB_PORT") || "5444";
var DB_NAME = env("DB_NAME") || "i4_SlametStore";
var DB_USER = env("DB_USER");
var DB_PASS = env("DB_PASS");
var PSQL = env("PSQL") || "D:\\Kasir Slamet\\ipgsql\\bin\\psql.exe";
var WHAPI_TOKEN = env("WHAPI_TOKEN") || "";
var WHAPI_GATE = env("WHAPI_GATE") || "";
var STORE_NAME = env("STORE_NAME") || "";   // override report store name (e.g. TOKO BALEHARJO)
var STORE_ADDR = env("STORE_ADDR") || "";   // override report store address (optional)
var GH_OWNER = env("GH_OWNER") || "";        // GitHub account that owns the viewer repo
var GH_REPO = env("GH_REPO") || "";          // the repo name (e.g. report)
var GH_BRANCH = env("GH_BRANCH") || "main";
var GH_PATH = env("GH_PATH") || "reports";   // folder in the repo for the JSON files
var GH_TOKEN = env("GH_TOKEN") || "";        // PAT with Contents:write on that repo
var TG_TOKEN = env("TG_TOKEN") || "";        // Telegram bot token from @BotFather
var TG_CHAT = env("TG_CHAT") || "";          // Telegram chat/group id to send to
var TG_ALWAYS = env("TG_ALWAYS") || "";      // "1" = always send Telegram too (not only on WhatsApp failure)

// ---- Stock report ("CEK STOK BARANG") mode ----
// STOCK_MODE=1 runs the low-stock report instead of the daily sales report:
//   query current stock vs 30-day sales -> JSON -> upload to GitHub (replaces GH_PATH/stok.json),
//   then (unless STOCK_NO_WA=1 or DEBUG) send a WhatsApp "CEK STOK BARANG" message with the viewer link.
var STOCK_MODE = /^(1|true|yes)$/i.test(String(env("STOCK_MODE") || ""));
var STOCK_NO_WA = /^(1|true|yes)$/i.test(String(env("STOCK_NO_WA") || ""));  // GitHub only, no WhatsApp (e.g. TOKO BALEHARJO)
var STOK_VIEWER_URL = env("STOK_VIEWER_URL") || "https://carinama1.github.io/report/stok_viewer.html";
var STOCK_WA_NUMBER = env("STOCK_WA_NUMBER") || "";   // number the viewer's "Perlu Restok" button sends to (default: first recipient)

// Optional overrides:
//   REPORT_DATE=YYYY-MM-DD       run for an exact date
//   REPORT_DAYS_AGO=N            run for N days ago (1 = yesterday)
// Both empty/invalid => yesterday (production default).
var REPORT_DATE = env("REPORT_DATE") || "";
var REPORT_DAYS_AGO = parseInt(env("REPORT_DAYS_AGO") || "0", 10);
var REPORT_DATE_OBJ;
var DATE_FILTER;
if (/^\d{4}-\d{2}-\d{2}$/.test(REPORT_DATE)) {
    var _dp = REPORT_DATE.split("-");
    REPORT_DATE_OBJ = new Date(parseInt(_dp[0], 10), parseInt(_dp[1], 10) - 1, parseInt(_dp[2], 10));
    DATE_FILTER = "tanggal >= DATE '" + REPORT_DATE + "' + interval '1 minute' "
        + "AND tanggal < DATE '" + REPORT_DATE + "' + interval '1 day'";
} else if (REPORT_DAYS_AGO > 0) {
    REPORT_DATE_OBJ = new Date();
    REPORT_DATE_OBJ.setDate(REPORT_DATE_OBJ.getDate() - REPORT_DAYS_AGO);
    DATE_FILTER = "tanggal >= CURRENT_DATE - interval '" + REPORT_DAYS_AGO + " day' + interval '1 minute' "
        + "AND tanggal < CURRENT_DATE - interval '" + (REPORT_DAYS_AGO - 1) + " day'";
} else {
    REPORT_DATE_OBJ = new Date();
    REPORT_DATE_OBJ.setDate(REPORT_DATE_OBJ.getDate() - 1);
    DATE_FILTER = "tanggal >= CURRENT_DATE - interval '1 day' + interval '1 minute' "
        + "AND tanggal < CURRENT_DATE";
}

// Exclude transactions from ADMIN cashier (user1 is the operator).
// Override via env EXCLUDE_USER to a different name, or set EXCLUDE_USER=NONE to disable.
// (env() returns "" for unset vars in WSH, so we default empty -> "ADMIN".)
var EXCLUDE_USER = trim(env("EXCLUDE_USER") || "ADMIN");
if (EXCLUDE_USER.toUpperCase() === "NONE") EXCLUDE_USER = "";
var USER_FILTER = EXCLUDE_USER
    ? "UPPER(COALESCE(user1,'')) <> '" + EXCLUDE_USER.replace(/'/g, "''").toUpperCase() + "'"
    : "";
// Inverse of USER_FILTER: matches ONLY the excluded user's rows, for the admin-detail view.
var EXCL_FILTER = EXCLUDE_USER
    ? "UPPER(COALESCE(user1,'')) = '" + EXCLUDE_USER.replace(/'/g, "''").toUpperCase() + "'"
    : "";

// Build recipients list from WHAPI_TO_1 .. WHAPI_TO_N (set WHAPI_TO_COUNT in config.bat).
// Falls back to plain WHAPI_TO for backwards compatibility.
var WHAPI_RECIPIENTS = [];
var _rCount = parseInt(env("WHAPI_TO_COUNT") || "0");
if (_rCount > 0) {
    for (var _i = 1; _i <= _rCount; _i++) {
        var _num = env("WHAPI_TO_" + _i);
        if (_num) WHAPI_RECIPIENTS.push(_num);
    }
} else {
    var _single = env("WHAPI_TO") || "";
    if (_single) WHAPI_RECIPIENTS.push(_single);
}

// Stock report ("CEK STOK BARANG") recipients: STOCK_TO_1..N (set STOCK_TO_COUNT).
// Falls back to the daily-sales recipients (WHAPI_RECIPIENTS) when not set.
var STOCK_RECIPIENTS = [];
var _sCount = parseInt(env("STOCK_TO_COUNT") || "0");
if (_sCount > 0) {
    for (var _si = 1; _si <= _sCount; _si++) {
        var _snum = env("STOCK_TO_" + _si);
        if (_snum) STOCK_RECIPIENTS.push(_snum);
    }
}
if (STOCK_RECIPIENTS.length === 0) STOCK_RECIPIENTS = WHAPI_RECIPIENTS;

// ---- Logging ----
var logPath = SCRIPT_DIR + "\\report_log.txt";

function log(msg) {
    var line = "[" + new Date().toLocaleString() + "] " + msg;
    try {
        var ts = fso.OpenTextFile(logPath, 8, true); // 8 = append, true = create if missing
        ts.WriteLine(line);
        ts.Close();
    } catch (e) { /* ignore log errors */ }
    WScript.Echo(line);
}

function dbg(msg) {
    if (!DEBUG) return;
    var line = "[DBG] " + msg;
    WScript.Echo(line);
    try {
        var ts = fso.OpenTextFile(logPath, 8, true);
        ts.WriteLine(line);
        ts.Close();
    } catch (e) { }
}

// ---- Helpers ----
function formatRp(n) {
    var num = Math.round(parseFloat(n) || 0);
    if (num === 0) return "Rp 0";
    var str = num.toString();
    var result = "";
    var count = 0;
    for (var i = str.length - 1; i >= 0; i--) {
        if (count > 0 && count % 3 === 0) result = "." + result;
        result = str.charAt(i) + result;  // charAt — str[i] not supported in old JScript
        count++;
    }
    return "Rp " + result;
}

function trim(s) {
    return String(s).replace(/^\s+|\s+$/g, "");
}

function pad2(n) {
    return n < 10 ? "0" + n : "" + n;
}

function formatTanggal(d) {
    var days = ["Minggu", "Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu"];
    var months = ["Januari", "Februari", "Maret", "April", "Mei", "Juni",
        "Juli", "Agustus", "September", "Oktober", "November", "Desember"];
    return days[d.getDay()] + ", " + d.getDate() + " " + months[d.getMonth()] + " " + d.getFullYear();
}

function jsonEscape(str) {
    return String(str)
        .replace(/\\/g, "\\\\")
        .replace(/"/g, '\\"')
        .replace(/\n/g, "\\n")
        .replace(/\r/g, "")
        .replace(/\t/g, " ");
}

// ---- Run psql query, return stdout as string ----
// Uses Shell.Run (truly synchronous) + temp output file to avoid the
// WSH Shell.Exec AtEndOfStream premature-EOF bug.
// Temp files go to %TEMP% (always a local C:\ path) so psql can read them
// even when this script lives on a mapped/network drive.
function runPsql(sql) {
    var shell = WScript.CreateObject("WScript.Shell");
    shell.Environment("Process").Item("PGPASSWORD") = DB_PASS;
    // Fail fast when the POS server is off/unreachable instead of hanging psql
    // (a hung psql blocks the whole script and the scheduled task gets killed).
    shell.Environment("Process").Item("PGCONNECT_TIMEOUT") = env("PGCONNECT_TIMEOUT") || "10";

    var tmpDir = shell.ExpandEnvironmentStrings("%TEMP%");
    var tmpSql = tmpDir + "\\ipos_query.sql";
    var tmpOut = tmpDir + "\\ipos_out.txt";

    // Write SQL to temp file
    try {
        var tf = fso.CreateTextFile(tmpSql, true);
        tf.Write(sql);
        tf.Close();
    } catch (e) {
        throw new Error("Cannot write temp SQL file: " + e.message);
    }

    var cmd = '"' + PSQL + '"'
        + ' -h ' + DB_HOST
        + ' -p ' + DB_PORT
        + ' -U ' + DB_USER
        + ' -d ' + DB_NAME
        + ' -t -A'               // | is default separator in -A mode; omit -F to avoid | quoting issues
        + ' -f "' + tmpSql + '"'
        + ' >"' + tmpOut + '" 2>&1';

    // cmd.exe /c strips the FIRST and LAST " in the argument string.
    // Wrapping the whole command in an extra pair of outer quotes means after
    // stripping, the inner "psql.exe" ... paths are left properly quoted.
    var comspec = shell.ExpandEnvironmentStrings("%ComSpec%");
    var fullCmd = comspec + ' /c "' + cmd + '"';

    dbg("--- runPsql ---");
    dbg("SQL : " + sql);
    dbg("CMD : " + fullCmd);

    // Shell.Run with bWaitOnReturn=true blocks until the process exits
    var exitCode = shell.Run(fullCmd, 0, true); // 0=hidden window, true=wait
    dbg("Exit: " + exitCode);

    // Read the output file
    var out = "";
    try {
        if (fso.FileExists(tmpOut)) {
            var f = fso.OpenTextFile(tmpOut, 1); // 1=ForReading
            if (!f.AtEndOfStream) out = f.ReadAll();
            f.Close();
        } else {
            dbg("WARN: output file not created: " + tmpOut);
        }
    } catch (e) {
        dbg("Error reading output file: " + e.message);
    }

    try { fso.DeleteFile(tmpSql); } catch (e) { }
    try { fso.DeleteFile(tmpOut); } catch (e) { }

    var result = trim(out);
    dbg("RAW(" + result.length + "): [" + result + "]");
    return result;
}

// ---- Detect psql connection-level / not-ready errors in output ----
// These are transient (server booting, LAN not up yet) and worth retrying;
// auth/query errors are not.
function isPsqlConnError(s) {
    return /could not connect to server|could not translate host name|Connection timed out|Connection refused|No route to host|network is unreachable|server closed the connection|the database system is (starting up|shutting down|in recovery)|could not receive data|timeout expired|password authentication failed|FATAL/i.test(s);
}

// How long to wait for the DB before giving up (minutes). The POS server may
// still be booting when the report fires at 09:00 - wait it out.
var DB_WAIT_MIN = parseInt(env("DB_WAIT_MIN") || "45", 10);

// A trivial "is the database answering?" probe.
function dbReachable() {
    try { return /^1$/.test(runPsql("SELECT 1")); } catch (e) { return false; }
}

// Wait up to maxMin minutes for the DB to answer. Returns true if reachable.
function waitForDb(maxMin) {
    var deadlineMs = new Date().getTime() + Math.max(0, maxMin) * 60000;
    var attempt = 0;
    while (true) {
        attempt++;
        if (dbReachable()) { if (attempt > 1) log("DB reachable (after " + attempt + " tries)."); return true; }
        if (new Date().getTime() >= deadlineMs) { log("DB still unreachable after " + maxMin + " min - giving up."); return false; }
        log("DB unreachable (try " + attempt + "). Waiting 60s, max " + maxMin + " min...");
        WScript.Sleep(60000);
    }
}

// Best-effort warning to every channel (used when the DB can't be reached).
function broadcast(msg) {
    for (var i = 0; i < WHAPI_RECIPIENTS.length; i++) {
        try { sendWhatsapp(msg, WHAPI_RECIPIENTS[i]); log("Warning sent to " + WHAPI_RECIPIENTS[i]); }
        catch (e) { log("Warning WA failed (" + WHAPI_RECIPIENTS[i] + "): " + e.message); }
    }
    if (TG_TOKEN && TG_CHAT) { try { sendTelegram(msg); } catch (eT) { } }
}

function dbDownWarning() {
    var s = STORE_NAME || "TOKO";
    return "⚠️ *LAPORAN TERTUNDA - " + s + "*\n" + formatTanggal(new Date()) + "\n\n"
        + "Database kasir tidak bisa dihubungi selama " + DB_WAIT_MIN + " menit, jadi laporan belum bisa dibuat.\n\n"
        + "Mohon pastikan komputer/server kasir (database) menyala dan terhubung ke jaringan.";
}

// ---- Run psql, retrying connection-level errors (bounded so it can't hang) ----
function runPsqlRetry(sql) {
    var attempt = 0, MAXA = 10;
    while (true) {
        attempt++;
        var out = runPsql(sql);
        if (!isPsqlConnError(out)) return out;
        if (attempt >= MAXA) { log("DB still unreachable after " + attempt + " tries on a query - giving up."); return out; }
        log("DB unreachable (attempt " + attempt + "/" + MAXA + "). Retrying in 60 seconds...");
        WScript.Sleep(60000);
    }
}

// ---- Upload a JSON string to catbox.moe (or litterbox for ephemeral) ----
// Target is chosen by mode:
//   "permanent" -> https://catbox.moe/user/api.php          (no expiry)
//   "72h"/"24h"/"12h"/"1h" -> litterbox (temporary bucket)
// Returns the resulting URL. Uses multipart/form-data with a text body.
// Convert a JS string to a UTF-8 byte array (no BOM). WinHttpRequest.Send(string)
// truncates large string bodies (~72 KB), so large uploads MUST be sent as bytes.
function strToUtf8Bytes(str) {
    var s = WScript.CreateObject("ADODB.Stream");
    s.Type = 2;            // adTypeText
    s.Charset = "utf-8";
    s.Open();
    s.WriteText(str);
    s.Position = 0;
    s.Type = 1;            // adTypeBinary
    s.Read(3);             // consume & discard the UTF-8 BOM WriteText prepends
    var bytes = s.Read();  // adReadAll -> the remaining bytes
    s.Close();
    return bytes;
}

// GET a URL and return its body text ("" on any error). Receiving large bodies
// is reliable in WSH (only SENDING them is the problem), so this is used to
// verify that an upload host actually stored the full file.
function httpGetText(url) {
    try {
        var h = WScript.CreateObject("WinHttp.WinHttpRequest.5.1");
        h.Open("GET", url, false);
        try { h.SetTimeouts(20000, 20000, 30000, 60000); } catch (e) { }
        h.Send();
        if (h.Status >= 200 && h.Status < 300) return String(h.ResponseText);
    } catch (e) { }
    return "";
}

// Base64-encode a UTF-8 string (for the GitHub contents API).
function toBase64(str) {
    var bytes = strToUtf8Bytes(str);
    var dom = WScript.CreateObject("MSXML2.DOMDocument");
    var node = dom.createElement("b64");
    node.dataType = "bin.base64";
    node.nodeTypedValue = bytes;
    return String(node.text).replace(/[\r\n]/g, "");
}

// Commit the report JSON to a GitHub repo via the contents API and return its
// raw.githubusercontent URL (instantly fetchable, CORS-enabled, no Pages wait).
// Needs GH_OWNER, GH_REPO, GH_TOKEN (and optional GH_BRANCH, GH_PATH) in config.bat.
// Returns "" if GitHub isn't configured; throws on an API error.
function uploadToGitHub(jsonText, filename) {
    if (!GH_OWNER || !GH_REPO || !GH_TOKEN) return "";
    var branch = GH_BRANCH || "main";
    var folder = GH_PATH || "reports";
    var path = folder + "/" + filename;
    var apiUrl = "https://api.github.com/repos/" + GH_OWNER + "/" + GH_REPO + "/contents/" + path;

    // If the file already exists we must pass its blob sha to overwrite it.
    var sha = "";
    try {
        var g = WScript.CreateObject("WinHttp.WinHttpRequest.5.1");
        g.Open("GET", apiUrl + "?ref=" + branch, false);
        try { g.SetTimeouts(20000, 20000, 30000, 60000); } catch (e) { }
        g.SetRequestHeader("Authorization", "token " + GH_TOKEN);
        g.SetRequestHeader("User-Agent", "iPOS-Reporter");
        g.SetRequestHeader("Accept", "application/vnd.github+json");
        g.Send();
        if (g.Status === 200) {
            var m = /"sha"\s*:\s*"([0-9a-f]+)"/.exec(g.ResponseText);
            if (m) sha = m[1];
        }
    } catch (eg) { }

    var b64 = toBase64(jsonText);
    var bodyObj = '{"message":"iPOS report ' + filename + '","content":"' + b64 + '","branch":"' + branch + '"'
        + (sha ? ',"sha":"' + sha + '"' : "") + "}";

    var h = WScript.CreateObject("WinHttp.WinHttpRequest.5.1");
    h.Open("PUT", apiUrl, false);
    try { h.SetTimeouts(20000, 20000, 60000, 120000); } catch (eT) { }
    h.SetRequestHeader("Authorization", "token " + GH_TOKEN);
    h.SetRequestHeader("User-Agent", "iPOS-Reporter");
    h.SetRequestHeader("Accept", "application/vnd.github+json");
    h.SetRequestHeader("Content-Type", "application/json");
    h.Send(strToUtf8Bytes(bodyObj));   // base64 body can exceed 72 KB -> send as bytes
    if (h.Status < 200 || h.Status >= 300) {
        throw new Error("GitHub HTTP " + h.Status + " - " + String(h.ResponseText).substring(0, 200));
    }
    return "https://raw.githubusercontent.com/" + GH_OWNER + "/" + GH_REPO + "/" + branch + "/" + path;
}

function multipartUpload(url, fields, fileField, filename, jsonText) {
    var boundary = "----iposReport" + new Date().getTime();
    var CRLF = "\r\n";
    var body = "";
    for (var k in fields) {
        body += "--" + boundary + CRLF
            + 'Content-Disposition: form-data; name="' + k + '"' + CRLF + CRLF
            + fields[k] + CRLF;
    }
    body += "--" + boundary + CRLF
        + 'Content-Disposition: form-data; name="' + fileField + '"; filename="' + filename + '"' + CRLF
        + "Content-Type: application/json" + CRLF + CRLF
        + jsonText + CRLF
        + "--" + boundary + "--" + CRLF;

    var bytes = strToUtf8Bytes(body);

    var http = WScript.CreateObject("WinHttp.WinHttpRequest.5.1");
    http.Open("POST", url, false);
    try { http.SetTimeouts(20000, 20000, 60000, 120000); } catch (eT) { }
    http.SetRequestHeader("Content-Type", "multipart/form-data; boundary=" + boundary);
    http.SetRequestHeader("User-Agent", "iPOS-Reporter/1.0");
    http.Send(bytes);

    if (http.Status < 200 || http.Status >= 300) {
        throw new Error("HTTP " + http.Status + " - " + String(http.ResponseText).substring(0, 160));
    }
    var resp = trim(http.ResponseText);
    if (!/^https?:\/\//i.test(resp)) {
        throw new Error("bad response: '" + resp.substring(0, 160) + "'");
    }
    return resp;
}

// Upload the report JSON, trying several hosts a few times each, and VERIFY each
// upload by downloading it back: it must be ~full length and end with "}". This
// guarantees we never hand WhatsApp a link to a truncated/empty file. Returns a
// verified URL, or "" if everything failed (report still sends, just no link).
function uploadReportJson(jsonText, filename, mode) {
    var catbox    = { name: "catbox",    url: "https://catbox.moe/user/api.php",                          field: "fileToUpload", fields: { reqtype: "fileupload" } };
    var litterbox = { name: "litterbox", url: "https://litterbox.catbox.moe/resources/internals/api.php", field: "fileToUpload", fields: { reqtype: "fileupload", time: (mode && mode !== "permanent") ? mode : "72h" } };
    var zerox     = { name: "0x0.st",    url: "https://0x0.st",                                            field: "file",         fields: {} };
    var providers = (mode && mode !== "permanent")
        ? [litterbox, catbox, zerox]
        : [catbox, litterbox, zerox];

    var wantLen = jsonText.length;
    var minLen = Math.floor(wantLen * 0.9);
    var maxAttempts = 3;

    // 1) Preferred host: commit to GitHub (reliable, we control it). Verify by reading back.
    if (GH_OWNER && GH_REPO && GH_TOKEN) {
        for (var ga = 1; ga <= maxAttempts; ga++) {
            try {
                var gu = uploadToGitHub(jsonText, filename);
                WScript.Sleep(4000);  // let the raw.githubusercontent CDN catch up
                var ggot = trim(httpGetText(gu));
                if (ggot.length >= minLen && ggot.substring(ggot.length - 1) === "}") {
                    log("Upload OK via GitHub (attempt " + ga + ", verified " + ggot.length + "/" + wantLen + " chars): " + gu);
                    return gu;
                }
                log("GitHub upload not visible yet (got " + ggot.length + "/" + wantLen + ") - will retry.");
            } catch (e) {
                log("GitHub upload failed (attempt " + ga + "/" + maxAttempts + "): " + e.message);
            }
            WScript.Sleep(3000);
        }
    }

    // 2) Fallback: free hosts (best-effort; several are often down now).
    for (var pi = 0; pi < providers.length; pi++) {
        var p = providers[pi];
        for (var attempt = 1; attempt <= maxAttempts; attempt++) {
            try {
                var u = multipartUpload(p.url, p.fields, p.field, filename, jsonText);
                var got = trim(httpGetText(u));
                if (got.length >= minLen && got.substring(got.length - 1) === "}") {
                    log("Upload OK via " + p.name + " (attempt " + attempt + ", verified " + got.length + "/" + wantLen + " chars): " + u);
                    return u;
                }
                log("Upload via " + p.name + " stored a BAD file (got " + got.length + "/" + wantLen + " chars) - discarding, will retry.");
            } catch (e) {
                log("Upload via " + p.name + " failed (attempt " + attempt + "/" + maxAttempts + "): " + e.message);
            }
            WScript.Sleep(3000);
        }
    }
    return "";
}

// ---- Send WhatsApp message to a single recipient via WHAPI ----
function sendWhatsapp(message, to) {
    if (!WHAPI_TOKEN) throw new Error("WHAPI_TOKEN is not set in config.bat");
    if (!WHAPI_GATE) throw new Error("WHAPI_GATE is not set in config.bat");
    if (!to) throw new Error("No recipient number provided");

    var gate = WHAPI_GATE.replace(/\s/g, "").replace(/\/$/, "");
    var toDigits = to.replace(/\D/g, "");
    var safe = message.length > 4090 ? message.substring(0, 4087) + "..." : message;
    var body = '{"to":"' + toDigits + '","body":"' + jsonEscape(safe) + '"}';

    var http = WScript.CreateObject("WinHttp.WinHttpRequest.5.1");
    http.Open("POST", gate + "/messages/text", false);
    try { http.SetTimeouts(20000, 20000, 30000, 60000); } catch (eT) { }
    http.SetRequestHeader("Authorization", "Bearer " + WHAPI_TOKEN);
    http.SetRequestHeader("Content-Type", "application/json; charset=utf-8");
    http.SetRequestHeader("Accept", "application/json");
    http.Send(body);

    if (http.Status < 200 || http.Status >= 300) {
        throw new Error("WHAPI HTTP " + http.Status + " - " + http.ResponseText.substring(0, 300));
    }
    return http.ResponseText;
}

// ---- Send the report to a Telegram chat/group via the Bot API ----
// Free and reliable; used as a fallback when WhatsApp fails (or always if TG_ALWAYS=1).
function sendTelegram(message) {
    if (!TG_TOKEN) throw new Error("TG_TOKEN is not set in config.bat");
    if (!TG_CHAT) throw new Error("TG_CHAT is not set in config.bat");
    var safe = message.length > 4090 ? message.substring(0, 4087) + "..." : message;  // Telegram cap is 4096
    var url = "https://api.telegram.org/bot" + TG_TOKEN + "/sendMessage";
    var body = '{"chat_id":"' + jsonEscape(String(TG_CHAT)) + '","text":"' + jsonEscape(safe) + '","disable_web_page_preview":true}';
    var http = WScript.CreateObject("WinHttp.WinHttpRequest.5.1");
    http.Open("POST", url, false);
    try { http.SetTimeouts(20000, 20000, 30000, 60000); } catch (eT) { }
    http.SetRequestHeader("Content-Type", "application/json; charset=utf-8");
    http.Send(strToUtf8Bytes(body));   // send as UTF-8 bytes so Indonesian text encodes correctly
    if (http.Status < 200 || http.Status >= 300) {
        throw new Error("Telegram HTTP " + http.Status + " - " + String(http.ResponseText).substring(0, 300));
    }
    return http.ResponseText;
}

// ================================================================
//  STOCK REPORT ("CEK STOK BARANG")
// ================================================================
function stockCsvRows(text) {
    var rows = [], row = [], f = "", q = false, i, c;
    text = String(text).replace(/\r/g, "");
    for (i = 0; i < text.length; i++) {
        c = text.charAt(i);
        if (q) { if (c === '"') { if (text.charAt(i + 1) === '"') { f += '"'; i++; } else q = false; } else f += c; }
        else { if (c === '"') q = true; else if (c === ",") { row.push(f); f = ""; } else if (c === "\n") { row.push(f); rows.push(row); row = []; f = ""; } else f += c; }
    }
    if (f !== "" || row.length) { row.push(f); rows.push(row); }
    return rows;
}

function runStockReport() {
    log("=== STOCK MODE: CEK STOK BARANG === (DEBUG=" + DEBUG + ")");

    if (!waitForDb(DB_WAIT_MIN)) {
        log("Stock: DB unreachable; skipping upload (keeping yesterday's stok.json).");
        if (!DEBUG && !STOCK_NO_WA) broadcast(dbDownWarning());
        return;
    }

    var tokoOut = runPsqlRetry("SELECT namakantor, alamat FROM tbl_kantor LIMIT 1");
    var namaToko = tokoOut ? (tokoOut.split("|")[0] || "TOKO") : "TOKO";
    if (STORE_NAME) namaToko = STORE_NAME;
    log("Store: " + namaToko);

    // Current stock (summed across any kantor) vs real cashier sales in the last 30 days.
    var sql =
        "COPY ( WITH jual AS (SELECT d.kodeitem, SUM(d.jumlah) AS terjual30 " +
        "FROM tbl_ikdt d JOIN tbl_ikhd h USING (notransaksi) " +
        "WHERE h.tanggal >= CURRENT_DATE - interval '30 days' AND UPPER(COALESCE(h.user1,'')) <> 'ADMIN' " +
        "GROUP BY d.kodeitem), " +
        "st AS (SELECT kodeitem, SUM(stok) AS stok FROM tbl_itemstok GROUP BY kodeitem) " +
        "SELECT i.kodeitem, i.namaitem, i.satuan, s.stok, j.terjual30, " +
        "CASE WHEN s.stok > 0 THEN ROUND(s.stok/(j.terjual30/30.0),1) ELSE 0 END, " +
        "CASE WHEN s.stok > 0 THEN 'hampir habis' ELSE 'habis' END " +
        "FROM jual j JOIN tbl_item i ON i.kodeitem = j.kodeitem JOIN st s ON s.kodeitem = j.kodeitem " +
        "WHERE j.terjual30 >= 3 AND (s.stok <= 0 OR s.stok/(j.terjual30/30.0) <= 14) " +
        "ORDER BY (CASE WHEN s.stok > 0 THEN 0 ELSE 1 END), " +
        "(CASE WHEN s.stok > 0 THEN s.stok/(j.terjual30/30.0) ELSE NULL END) ASC, j.terjual30 DESC " +
        ") TO STDOUT WITH CSV HEADER";
    log("Query: stock vs 30-day sales");
    var csv = runPsqlRetry(sql);

    var rows = stockCsvRows(csv);
    rows.shift();  // drop CSV header
    var items = [], nH = 0, nK = 0;
    for (var r = 0; r < rows.length; r++) {
        var c = rows[r];
        if (!c || c.length < 7) continue;
        var stt = c[6];
        items.push('{"kode":"' + jsonEscape(c[0]) + '","nama":"' + jsonEscape(c[1]) + '","sat":"' + jsonEscape(c[2])
            + '","stok":' + (parseFloat(c[3]) || 0) + ',"t30":' + (parseFloat(c[4]) || 0)
            + ',"habis":' + (parseFloat(c[5]) || 0) + ',"status":"' + jsonEscape(stt) + '"}');
        if (stt.indexOf("hampir") === 0) nH++; else nK++;
    }
    log("Items: " + items.length + " (menipis " + nH + ", habis/minus " + nK + ")");

    var now = new Date();
    var reportDate = now.getFullYear() + "-" + pad2(now.getMonth() + 1) + "-" + pad2(now.getDate());
    var waNum = (STOCK_WA_NUMBER || (WHAPI_RECIPIENTS.length ? WHAPI_RECIPIENTS[0] : "") || "6281233476375").replace(/\D/g, "");
    var jsonOut = '{"store":"' + jsonEscape(namaToko) + '","reportDate":"' + reportDate
        + '","waNumber":"' + waNum + '","items":[' + items.join(",") + "]}";

    var rawUrl = uploadToGitHub(jsonOut, "stok.json");
    if (!rawUrl) throw new Error("GitHub upload failed (set GH_OWNER/GH_REPO/GH_TOKEN in config.bat)");
    var storeKey = (/ploso/i.test(namaToko)) ? "ploso" : "baleharjo";
    var viewerUrl = STOK_VIEWER_URL + "?store=" + storeKey;
    log("Uploaded: " + rawUrl);
    log("Viewer : " + viewerUrl);

    var msg = "*CEK STOK BARANG - " + namaToko + "*\n" + formatTanggal(now) + "\n\n"
        + "Ada " + nH + " barang stok menipis dan " + nK + " barang stok habis/minus (masih laku).\n\n"
        + "Lihat & pilih barang yang perlu direstok:\n" + viewerUrl + "\n\n"
        + "_Dibuat otomatis oleh iPOS Reporter_";

    if (DEBUG) { log("DEBUG: WhatsApp SKIPPED. Message:\n" + msg); return; }
    if (STOCK_NO_WA) { log("STOCK_NO_WA=1: data uploaded to GitHub, WhatsApp skipped."); return; }
    if (STOCK_RECIPIENTS.length === 0) { log("No stock WhatsApp recipients configured; data uploaded only."); return; }

    // Weekly gate: only SEND the WhatsApp message once a week, on the configured day.
    // stok.json was already uploaded to GitHub above, so the viewer link stays fresh every day.
    // Override via config.bat: STOCK_DAY=0..6 (0=Minggu/Sun .. 6=Sabtu/Sat); STOCK_DAILY=1 forces daily.
    var _dayNames = ["Minggu", "Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu"];
    var _sendDay = parseInt(env("STOCK_DAY"), 10); if (isNaN(_sendDay) || _sendDay < 0 || _sendDay > 6) _sendDay = 1;
    if (env("STOCK_DAILY") !== "1" && now.getDay() !== _sendDay) {
        log("Weekly mode: today is " + _dayNames[now.getDay()] + ", report day is " + _dayNames[_sendDay] + ". Data uploaded to GitHub; WhatsApp skipped.");
        return;
    }

    var anyOk = false;
    for (var ri = 0; ri < STOCK_RECIPIENTS.length; ri++) {
        var sent = false, lastErr = "";
        for (var a = 1; a <= 3 && !sent; a++) {
            try {
                var resp = sendWhatsapp(msg, STOCK_RECIPIENTS[ri]);
                log("Sent to " + STOCK_RECIPIENTS[ri] + " [" + (ri + 1) + "/" + STOCK_RECIPIENTS.length + "] (attempt " + a + "). " + String(resp).substring(0, 60));
                sent = true; anyOk = true;
            } catch (eS) { lastErr = eS.message; log("Send failed (attempt " + a + "/3): " + eS.message); if (a < 3) WScript.Sleep(5000); }
        }
        if (!sent) log("GAVE UP sending to " + STOCK_RECIPIENTS[ri] + ": " + lastErr);
    }
    if (TG_TOKEN && TG_CHAT && (!anyOk || TG_ALWAYS === "1")) {
        try { sendTelegram(msg); log("Sent via Telegram."); } catch (eTg) { log("Telegram failed: " + eTg.message); }
    }
    log("=== STOCK DONE ===");
}

// ================================================================
//  MAIN
// ================================================================
try {
    if (STOCK_MODE) { runStockReport(); WScript.Quit(0); }
    log("=== iPOS WhatsApp Report START === (DEBUG=" + DEBUG + ")");
    log("Excluding user1: " + (EXCLUDE_USER || "(none)"));
    dbg("Config: " + DB_USER + "@" + DB_HOST + ":" + DB_PORT + "/" + DB_NAME);
    dbg("PSQL  : " + PSQL);
    dbg("PSQL exists: " + fso.FileExists(PSQL));

    // Preflight: the POS server may still be booting at report time. Wait for the
    // DB; if it never answers, send a clear "tertunda" warning instead of Rp 0.
    if (!waitForDb(DB_WAIT_MIN)) {
        log("DB never came up; sending 'tertunda' warning instead of a Rp 0 report.");
        if (!DEBUG) broadcast(dbDownWarning()); else log("DEBUG: would warn: " + dbDownWarning());
        WScript.Quit(2);
    }

    // 1. Store name
    log("Query 1: tbl_kantor");
    var tokoOut = runPsqlRetry("SELECT namakantor, alamat FROM tbl_kantor LIMIT 1");
    var tokoParts = tokoOut ? tokoOut.split("|") : [];
    var namaToko = tokoParts[0] || "";
    var alamatToko = tokoParts[1] || "";
    // The DB's first tbl_kantor row here is the "gudang"; STORE_NAME / STORE_ADDR
    // in config.bat override what the report shows, without touching iPOS data.
    if (STORE_NAME) namaToko = STORE_NAME;
    if (STORE_ADDR) alamatToko = STORE_ADDR;
    log("Store: [" + namaToko + "] [" + alamatToko + "]");

    // 2. Daily summary
    log("Query 2: daily summary");
    var sumOut = runPsqlRetry(
        "SELECT COUNT(*), " +
        "COALESCE(SUM(totalitem),0), " +
        "COALESCE(SUM(subtotal),0), " +
        "COALESCE(SUM(potfaktur),0), " +
        "COALESCE(SUM(pajak),0), " +
        "COALESCE(SUM(totalakhir),0) " +
        "FROM tbl_ikhd " +
        "WHERE " + DATE_FILTER + (USER_FILTER ? " AND " + USER_FILTER : "")
    );
    log("sumOut raw: [" + sumOut + "]");
    var sp = sumOut ? sumOut.split("|") : ["0", "0", "0", "0", "0", "0"];
    var totalTrx = parseInt(sp[0]) || 0;
    var totalItem = parseInt(sp[1]) || 0;
    var subtotal = parseFloat(sp[2]) || 0;
    var totalDiskon = parseFloat(sp[3]) || 0;
    var totalPajak = parseFloat(sp[4]) || 0;
    var totalAkhir = parseFloat(sp[5]) || 0;

    // Quick sanity: count ALL rows to confirm psql is working at all
    log("Query 2b: total row count sanity check");
    var totalRowsOut = runPsqlRetry("SELECT COUNT(*) FROM tbl_ikhd");
    log("Total rows in tbl_ikhd (all time): " + totalRowsOut);

    // Check what the earliest and latest tanggal look like
    log("Query 2c: date range sanity check");
    var dateRangeOut = runPsqlRetry("SELECT MIN(tanggal), MAX(tanggal), CURRENT_DATE FROM tbl_ikhd LIMIT 1");
    log("Date range (min|max|today): " + dateRangeOut);

    // 3. Payment method breakdown
    log("Query 3: payment breakdown");
    var bayarOut = runPsqlRetry(
        "SELECT COALESCE(carabayar,'Lainnya'), COUNT(*), COALESCE(SUM(totalakhir),0) " +
        "FROM tbl_ikhd " +
        "WHERE " + DATE_FILTER + (USER_FILTER ? " AND " + USER_FILTER : "") + " " +
        "GROUP BY carabayar ORDER BY 3 DESC"
    );
    log("bayarOut raw: [" + bayarOut + "]");

    // 4. Hourly breakdown
    log("Query 4: hourly");
    var hourlyOut = runPsqlRetry(
        "SELECT EXTRACT(HOUR FROM tanggal)::int, COUNT(*), COALESCE(SUM(totalakhir),0) " +
        "FROM tbl_ikhd " +
        "WHERE " + DATE_FILTER + (USER_FILTER ? " AND " + USER_FILTER : "") + " " +
        "GROUP BY 1 ORDER BY 1"
    );
    log("hourlyOut raw: [" + hourlyOut + "]");

    // 5. Cashier breakdown — ALL users including ADMIN (no USER_FILTER here).
    //    Split into ADMIN vs non-ADMIN when rendering.
    log("Query 5: kasir breakdown");
    var kasirOut = runPsqlRetry(
        "SELECT COALESCE(NULLIF(user1,''),'-'), COUNT(*), COALESCE(SUM(totalakhir),0) " +
        "FROM tbl_ikhd " +
        "WHERE " + DATE_FILTER + " " +
        "GROUP BY 1 ORDER BY 3 DESC"
    );
    log("kasirOut raw: [" + kasirOut + "]");

    // 6. Full raw records (header + line items) via CSV COPY.
    // This Postgres is 8.4 — no row_to_json/json_agg, so we parse CSV client-side.
    log("Query 6: raw header records (tbl_ikhd)");
    var hdrCsv = runPsqlRetry(
        "COPY (SELECT * FROM tbl_ikhd WHERE " + DATE_FILTER +
        (USER_FILTER ? " AND " + USER_FILTER : "") +
        " ORDER BY tanggal, notransaksi) TO STDOUT WITH CSV HEADER"
    );
    log("hdrCsv length: " + hdrCsv.length);

    log("Query 7: raw item records (tbl_ikdt + tbl_item.namaitem)");
    var dtlCsv = runPsqlRetry(
        "COPY (SELECT d.*, i.namaitem FROM tbl_ikdt d " +
        "JOIN tbl_ikhd h USING (notransaksi) " +
        "LEFT JOIN tbl_item i ON i.kodeitem = d.kodeitem " +
        "WHERE " + DATE_FILTER.replace(/tanggal/g, "h.tanggal") +
        (USER_FILTER ? " AND " + USER_FILTER.replace(/user1/g, "h.user1") : "") +
        " ORDER BY d.notransaksi, d.nobaris) TO STDOUT WITH CSV HEADER"
    );
    log("dtlCsv length: " + dtlCsv.length);

    // 6b/7b. Excluded (e.g. ADMIN) records — full detail, kept separate from the
    // report totals so the viewer can offer an on-demand "lihat detail" view.
    var exclHdrCsv = "", exclDtlCsv = "";
    if (EXCL_FILTER) {
        log("Query 6b: excluded header records (" + EXCLUDE_USER + ")");
        exclHdrCsv = runPsqlRetry(
            "COPY (SELECT * FROM tbl_ikhd WHERE " + DATE_FILTER +
            " AND " + EXCL_FILTER +
            " ORDER BY tanggal, notransaksi) TO STDOUT WITH CSV HEADER"
        );
        log("exclHdrCsv length: " + exclHdrCsv.length);
        log("Query 7b: excluded item records (" + EXCLUDE_USER + ")");
        exclDtlCsv = runPsqlRetry(
            "COPY (SELECT d.*, i.namaitem FROM tbl_ikdt d " +
            "JOIN tbl_ikhd h USING (notransaksi) " +
            "LEFT JOIN tbl_item i ON i.kodeitem = d.kodeitem " +
            "WHERE " + DATE_FILTER.replace(/tanggal/g, "h.tanggal") +
            " AND " + EXCL_FILTER.replace(/user1/g, "h.user1") +
            " ORDER BY d.notransaksi, d.nobaris) TO STDOUT WITH CSV HEADER"
        );
        log("exclDtlCsv length: " + exclDtlCsv.length);
    }

    log("Data fetched. Transaksi=" + totalTrx + " Total=" + formatRp(totalAkhir));

    // ---- Build full JSON + upload FIRST so the viewer URL can be embedded in the WhatsApp message ----
    var reportDateStr = REPORT_DATE_OBJ.getFullYear() + "-"
        + pad2(REPORT_DATE_OBJ.getMonth() + 1) + "-"
        + pad2(REPORT_DATE_OBJ.getDate());

    var rawRecordsJson = buildRecordsJson(hdrCsv, dtlCsv);
    var exclRecordsJson = EXCL_FILTER ? buildRecordsJson(exclHdrCsv, exclDtlCsv) : "[]";

    var paymentJson = rowsToJsonArray(bayarOut, function (p) {
        return '{"carabayar":' + jsonStr(p[0] || "Lainnya")
            + ',"count":' + (parseInt(p[1], 10) || 0)
            + ',"total":' + jsonNum(p[2]) + '}';
    });
    var hourlyJson = rowsToJsonArray(hourlyOut, function (h) {
        return '{"hour":' + (parseInt(h[0], 10) || 0)
            + ',"count":' + (parseInt(h[1], 10) || 0)
            + ',"total":' + jsonNum(h[2]) + '}';
    });
    var kasirJson = rowsToJsonArray(kasirOut, function (k) {
        return '{"user1":' + jsonStr(k[0])
            + ',"count":' + (parseInt(k[1], 10) || 0)
            + ',"total":' + jsonNum(k[2]) + '}';
    });

    var jsonOut = "{"
        + '"generatedAt":' + jsonStr(new Date().toString())
        + ',"reportDate":' + jsonStr(reportDateStr)
        + ',"store":{"nama":' + jsonStr(namaToko) + ',"alamat":' + jsonStr(alamatToko) + "}"
        + ',"summary":{'
        + '"totalTrx":' + totalTrx
        + ',"totalItem":' + totalItem
        + ',"subtotal":' + jsonNum(subtotal)
        + ',"totalDiskon":' + jsonNum(totalDiskon)
        + ',"totalPajak":' + jsonNum(totalPajak)
        + ',"totalAkhir":' + jsonNum(totalAkhir)
        + "}"
        + ',"paymentBreakdown":' + paymentJson
        + ',"hourly":' + hourlyJson
        + ',"kasir":' + kasirJson
        + ',"records":' + (rawRecordsJson || "[]")
        + ',"excludedUser":' + jsonStr(EXCLUDE_USER)
        + ',"excludedRecords":' + (exclRecordsJson || "[]")
        + "}";

    var jsonPath = SCRIPT_DIR + "\\report_" + reportDateStr + ".json";
    try {
        var jf = fso.CreateTextFile(jsonPath, true);
        jf.Write(jsonOut);
        jf.Close();
        log("JSON exported: " + jsonPath + " (" + jsonOut.length + " bytes)");
    } catch (e) {
        log("JSON write failed: " + e.message);
    }

    // Upload and capture URL. Disabled via UPLOAD_REPORT=0; retention via UPLOAD_MODE.
    var reportUrl = "";
    var viewerUrl = "";
    var VIEWER_BASE = env("VIEWER_URL") || "https://carinama1.github.io/report/report_viewer.html";
    var doUpload = (env("UPLOAD_REPORT") || "1") !== "0";
    if (doUpload) {
        var uploadMode = env("UPLOAD_MODE") || "permanent";
        reportUrl = uploadReportJson(jsonOut, "report_" + reportDateStr + ".json", uploadMode);
        if (reportUrl) {
            viewerUrl = VIEWER_BASE + "?url=" + reportUrl;
            log("Viewer : " + viewerUrl);
            try {
                var uf = fso.OpenTextFile(SCRIPT_DIR + "\\report_urls.txt", 8, true);
                uf.WriteLine("[" + new Date().toLocaleString() + "] " + reportDateStr
                    + " (" + uploadMode + ") -> " + viewerUrl);
                uf.Close();
            } catch (eW) { }
        } else {
            log("All upload providers failed; sending report WITHOUT a viewer link.");
        }
    }

    // ---- Build message ----
    var lines = [];

    lines.push("*LAPORAN PENJUALAN HARIAN*");
    if (namaToko) lines.push(namaToko);
    if (alamatToko) lines.push(alamatToko);
    lines.push("Tanggal: " + formatTanggal(REPORT_DATE_OBJ));
    lines.push("");

    lines.push("*Ringkasan*");
    lines.push("Total Transaksi : " + totalTrx + " transaksi");
    lines.push("Total Item      : " + totalItem + " item");
    lines.push("Subtotal        : " + formatRp(subtotal));
    if (totalDiskon > 0) lines.push("Diskon          : -" + formatRp(totalDiskon));
    if (totalPajak > 0) lines.push("Pajak           : " + formatRp(totalPajak));
    lines.push("*Total Penjualan : " + formatRp(totalAkhir) + "*");
    lines.push("");

    if (bayarOut) {
        lines.push("*Rincian Pembayaran*");
        var bayarRows = bayarOut.split("\n");
        for (var i = 0; i < bayarRows.length; i++) {
            if (!bayarRows[i]) continue;
            var p = bayarRows[i].split("|");
            var cara = p[0] || "Lainnya";
            while (cara.length < 12) cara += " ";
            lines.push(cara + ": " + formatRp(p[2]) + " (" + p[1] + "x)");
        }
        lines.push("");
    }

    if (hourlyOut) {
        lines.push("*Penjualan Per Jam*");
        var hourRows = hourlyOut.split("\n");
        for (var i = 0; i < hourRows.length; i++) {
            if (!hourRows[i]) continue;
            var h = hourRows[i].split("|");
            var jam = parseInt(h[0]);
            lines.push(pad2(jam) + ":00-" + pad2(jam + 1) + ":00 : " + formatRp(h[2]) + " (" + h[1] + "x)");
        }
        lines.push("");
    }

    if (kasirOut) {
        var kasirRows = kasirOut.split("\n");
        var adminLines = [];
        var otherLines = [];
        for (var i = 0; i < kasirRows.length; i++) {
            if (!kasirRows[i]) continue;
            var k = kasirRows[i].split("|");
            var nama = k[0] || "-";
            var pad = nama;
            while (pad.length < 12) pad += " ";
            var line = pad + ": " + formatRp(k[2]) + " (" + k[1] + "x)";
            if (nama.toUpperCase() === "ADMIN") adminLines.push(line);
            else otherLines.push(line);
        }
        lines.push("*Kasir*");
        if (otherLines.length) {
            for (var oi = 0; oi < otherLines.length; oi++) lines.push(otherLines[oi]);
        }
        if (adminLines.length) {
            if (otherLines.length) lines.push("--- Admin ---");
            for (var ai = 0; ai < adminLines.length; ai++) lines.push(adminLines[ai]);
        }
        lines.push("");
    }

    if (viewerUrl) {
        lines.push("*Lihat Detail Laporan:*");
        lines.push(viewerUrl);
        lines.push("");
    }

    lines.push("_Digenerate otomatis oleh iPOS Reporter_");

    var message = lines.join("\n");
    log("Message length: " + message.length + " chars.");

    if (DEBUG) {
        log("=== DEBUG MODE: WhatsApp send SKIPPED ===");
        log("Recipients (" + WHAPI_RECIPIENTS.length + "): " + WHAPI_RECIPIENTS.join(", "));
        log("--- Message preview ---");
        WScript.Echo(message);
        log("--- End of message ---");
    } else {
        var haveTelegram = (TG_TOKEN && TG_CHAT);
        if (WHAPI_RECIPIENTS.length === 0 && !haveTelegram) {
            throw new Error("No delivery configured. Set WHAPI_TO_1 or TG_TOKEN+TG_CHAT in config.bat");
        }

        // ---- WhatsApp (via WHAPI), best-effort with retries ----
        var anyWhatsappOk = false;
        if (WHAPI_RECIPIENTS.length === 0) {
            log("No WhatsApp recipients configured - skipping WhatsApp.");
        } else {
            for (var ri = 0; ri < WHAPI_RECIPIENTS.length; ri++) {
                var sent = false, lastErr = "";
                for (var sAttempt = 1; sAttempt <= 3 && !sent; sAttempt++) {
                    try {
                        var resp = sendWhatsapp(message, WHAPI_RECIPIENTS[ri]);
                        log("Sent to " + WHAPI_RECIPIENTS[ri] + " [" + (ri + 1) + "/" + WHAPI_RECIPIENTS.length + "] (attempt " + sAttempt + "). Response: " + resp.substring(0, 80));
                        sent = true;
                        anyWhatsappOk = true;
                    } catch (eS) {
                        lastErr = eS.message;
                        log("Send to " + WHAPI_RECIPIENTS[ri] + " failed (attempt " + sAttempt + "/3): " + eS.message);
                        if (sAttempt < 3) WScript.Sleep(5000);
                    }
                }
                if (!sent) log("GAVE UP sending to " + WHAPI_RECIPIENTS[ri] + ": " + lastErr);
            }
        }

        // ---- Telegram (reliable): send when WhatsApp reached nobody, or always if TG_ALWAYS=1 ----
        if (haveTelegram && (!anyWhatsappOk || TG_ALWAYS === "1")) {
            var tgOk = false, tgErr = "";
            for (var ta = 1; ta <= 3 && !tgOk; ta++) {
                try {
                    sendTelegram(message);
                    log("Sent via Telegram (attempt " + ta + ").");
                    tgOk = true;
                } catch (eTg) {
                    tgErr = eTg.message;
                    log("Telegram send failed (attempt " + ta + "/3): " + eTg.message);
                    if (ta < 3) WScript.Sleep(5000);
                }
            }
            if (!tgOk) log("GAVE UP sending via Telegram: " + tgErr);
        } else if (!anyWhatsappOk && !haveTelegram) {
            log("WARNING: report not delivered on any channel (WhatsApp failed, Telegram not configured).");
        }

        // Cleanup: remove local JSON now that it's uploaded and sent.
        // Kept in DEBUG mode so developers can inspect the payload.
        try {
            if (fso.FileExists(jsonPath)) {
                fso.DeleteFile(jsonPath);
                log("Cleaned up: " + jsonPath);
            }
        } catch (eC) {
            log("Cleanup failed for " + jsonPath + ": " + eC.message);
        }
    }

    // ---- JSON export helpers (function declarations are hoisted within
    //      this try block, so they're usable from the upload block above) ----
    function jsonStr(s) { return '"' + jsonEscape(s == null ? "" : String(s)) + '"'; }
    function jsonNum(n) { var x = parseFloat(n); return isNaN(x) ? "0" : String(x); }

    // Minimal CSV parser (RFC 4180-ish) — handles quoted fields, "" escapes, CRLF.
    function parseCsv(text) {
        var rows = [], row = [], field = "", inQ = false, i = 0, n = text.length;
        while (i < n) {
            var c = text.charAt(i);
            if (inQ) {
                if (c === '"') {
                    if (text.charAt(i + 1) === '"') { field += '"'; i += 2; continue; }
                    inQ = false; i++; continue;
                }
                field += c; i++; continue;
            }
            if (c === '"') { inQ = true; i++; continue; }
            if (c === ',') { row.push(field); field = ""; i++; continue; }
            if (c === '\r') { i++; continue; }
            if (c === '\n') { row.push(field); rows.push(row); row = []; field = ""; i++; continue; }
            field += c; i++;
        }
        if (field !== "" || row.length > 0) { row.push(field); rows.push(row); }
        return rows;
    }

    // Value looks numeric? (int, decimal, negative)
    // Reject leading-zero integers like "004960" — those are IDs/codes, keep as strings.
    function looksNumeric(v) {
        if (v === "" || !/^-?\d+(\.\d+)?$/.test(v)) return false;
        if (/^-?0\d/.test(v)) return false;
        return true;
    }
    function rowToJsonObj(cols, vals) {
        var parts = [];
        for (var k = 0; k < cols.length; k++) {
            var v = vals[k];
            var out;
            if (v === undefined || v === "") out = "null";
            else if (looksNumeric(v)) out = v;
            else out = jsonStr(v);
            parts.push(jsonStr(cols[k]) + ":" + out);
        }
        return "{" + parts.join(",") + "}";
    }

    function rowsToJsonArray(out, mapFn) {
        if (!out) return "[]";
        var rows = out.split("\n");
        var parts = [];
        for (var i = 0; i < rows.length; i++) {
            if (!rows[i]) continue;
            parts.push(mapFn(rows[i].split("|")));
        }
        return "[" + parts.join(",") + "]";
    }

    // Build nested records: array of { header:{...}, items:[{...},...] }
    function buildRecordsJson(hdrCsv, dtlCsv) {
        var hdrRows = hdrCsv ? parseCsv(hdrCsv) : [];
        var dtlRows = dtlCsv ? parseCsv(dtlCsv) : [];
        if (hdrRows.length === 0) return "[]";

        var hdrCols = hdrRows[0];
        var dtlCols = dtlRows.length > 0 ? dtlRows[0] : [];

        // Find notransaksi column index in detail rows so we can group by it
        var dtlKeyIdx = -1;
        for (var c = 0; c < dtlCols.length; c++) {
            if (dtlCols[c] === "notransaksi") { dtlKeyIdx = c; break; }
        }

        // Group detail rows by notransaksi
        var dtlByKey = {};
        for (var r = 1; r < dtlRows.length; r++) {
            if (dtlKeyIdx < 0) break;
            var key = dtlRows[r][dtlKeyIdx];
            if (!dtlByKey[key]) dtlByKey[key] = [];
            dtlByKey[key].push(dtlRows[r]);
        }

        // Find notransaksi column in header
        var hdrKeyIdx = -1;
        for (var c2 = 0; c2 < hdrCols.length; c2++) {
            if (hdrCols[c2] === "notransaksi") { hdrKeyIdx = c2; break; }
        }

        var out = [];
        for (var r2 = 1; r2 < hdrRows.length; r2++) {
            var hRow = hdrRows[r2];
            var hKey = hdrKeyIdx >= 0 ? hRow[hdrKeyIdx] : "";
            var items = dtlByKey[hKey] || [];
            var itemParts = [];
            for (var ii = 0; ii < items.length; ii++) {
                itemParts.push(rowToJsonObj(dtlCols, items[ii]));
            }
            out.push('{"header":' + rowToJsonObj(hdrCols, hRow)
                + ',"items":[' + itemParts.join(",") + "]}");
        }
        return "[" + out.join(",") + "]";
    }

    log("=== DONE ===");
    WScript.Quit(0);

} catch (e) {
    log("ERROR: " + e.message);
    WScript.Quit(1);
}
