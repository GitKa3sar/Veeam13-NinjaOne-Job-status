// veeam13 job status
// Mattia Polidoro versione 2.9

// ============================================================================
// CONFIGURAZIONE
// ============================================================================

var shell = new ActiveXObject("WScript.Shell");
var fso = new ActiveXObject("Scripting.FileSystemObject");

var API_VERSION = "1.3-rev0";
var HTTP_TIMEOUT = 60000;
var HTTP_RESOLVE_TIMEOUT = 10000;
var HTTP_CONNECT_TIMEOUT = 10000;
var HTTP_SEND_TIMEOUT = 30000;

// Necessario per ambienti Veeam esposti con certificati self-signed/non validi.
// 13056 = ignore all ServerXMLHTTP certificate errors.
var DISABLE_CERTIFICATE_VALIDATION = true;

var MAX_JOBS = 200;
var MAX_JOBS_TO_ANALYZE = 10;
var MAX_SESSIONS_PER_JOB = 5;
var MAX_SESSIONS_TO_FETCH = 20;
var MAX_LOG_RECORDS = 500;
var MAX_TASK_SESSIONS = 500;

var PROPERTY_RAW_JOBS = "veeam13test";
var PROPERTY_STATUS = "veeam13BackupStatus";
var PROPERTY_FAILURES = "veeam13Failures";

function getEnv(name) {
  var token = "%" + name + "%";
  var value = shell.ExpandEnvironmentStrings(token);
  return value === token ? "" : value;
}

var config = {
  internalIp: getEnv("internal_ip"),
  apisPort: getEnv("apisPort"),
  user: getEnv("user"),
  passw: getEnv("passw")
};

var BASE_URL = "https://" + config.internalIp + ":" + config.apisPort;

var formData = {
  grant_type: "password",
  username: config.user,
  password: config.passw,
  refresh_token: "string",
  code: "string",
  use_short_term_refresh: "true",
  vbr_token: "string"
};

// ============================================================================
// UTILITY
// ============================================================================

function validateConfig() {
  var missing = [];
  if (!config.internalIp) missing.push("internal_ip");
  if (!config.apisPort) missing.push("apisPort");
  if (!config.user) missing.push("user");
  if (!config.passw) missing.push("passw");

  if (missing.length > 0) {
    throw new Error("Variabili ambiente mancanti: " + missing.join(", "));
  }
}

function buildFormUrlEncoded(obj) {
  var parts = [];
  for (var k in obj) {
    if (obj.hasOwnProperty(k) && obj[k] !== null && typeof obj[k] !== "undefined") {
      parts.push(encodeURIComponent(k) + "=" + encodeURIComponent(obj[k]));
    }
  }
  return parts.join("&");
}

function buildUrl(path, query) {
  var url = BASE_URL + path;
  var qs = query ? buildFormUrlEncoded(query) : "";
  return qs ? url + "?" + qs : url;
}

function parseJson(text, context) {
  try {
    if (typeof JSON !== "undefined" && JSON.parse) {
      return JSON.parse(text);
    }
  } catch (jsonError) {
    throw new Error(context + " JSON non valido: " + (jsonError.message || jsonError));
  }

  try {
    return eval("(" + text + ")");
  } catch (evalError) {
    throw new Error(context + " JSON non valido: " + (evalError.message || evalError));
  }
}

function createHttpClient() {
  var xhr = new ActiveXObject("MSXML2.ServerXMLHTTP.6.0");
  if (DISABLE_CERTIFICATE_VALIDATION) {
    xhr.setOption(2, 13056);
  }
  xhr.setTimeouts(HTTP_RESOLVE_TIMEOUT, HTTP_CONNECT_TIMEOUT, HTTP_SEND_TIMEOUT, HTTP_TIMEOUT);
  return xhr;
}

function request(method, url, headers, body, contentType) {
  var xhr = createHttpClient();
  xhr.open(method, url, false);

  if (contentType) {
    xhr.setRequestHeader("Content-Type", contentType);
  }

  if (headers) {
    for (var h in headers) {
      if (headers.hasOwnProperty(h)) {
        xhr.setRequestHeader(h, headers[h]);
      }
    }
  }

  xhr.send(body || null);
  return {
    status: xhr.status,
    text: xhr.responseText || ""
  };
}

function apiHeaders(token) {
  var headers = { "x-api-version": API_VERSION };
  if (token) {
    headers.Authorization = "Bearer " + token;
  }
  return headers;
}

function ensureSuccess(resp, context) {
  if (resp.status < 200 || resp.status >= 300) {
    throw new Error(context + " failed: HTTP " + resp.status + (resp.text ? " - " + resp.text : ""));
  }
}

function apiGetJson(path, token, query, context) {
  var resp = request("GET", buildUrl(path, query), apiHeaders(token), null, null);
  ensureSuccess(resp, context);
  return parseJson(resp.text, context);
}

function apiPostFormJson(path, headers, body, context) {
  var resp = request("POST", buildUrl(path, null), headers, body, "application/x-www-form-urlencoded");
  ensureSuccess(resp, context);
  return parseJson(resp.text, context);
}

function compactLogText(log) {
  var text = (log && log.title) ? log.title : "Log entry";
  if (log && log.description) {
    text += " - " + log.description;
  }
  return text;
}

function addLogByStatus(target, log) {
  if (!log) return;

  if (log.status === "Failed") {
    target.errorLogs.push(compactLogText(log));
  } else if (log.status === "Warning") {
    target.warningLogs.push(compactLogText(log));
  }
}

function writeTextFile(path, value) {
  var file = fso.CreateTextFile(path, true);
  file.Write(value);
  file.Close();
}

function setNinjaProperty(name, value, fileName) {
  var tempPath = fso.GetSpecialFolder(2) + "\\" + fileName;
  writeTextFile(tempPath, value);

  var escapedPath = tempPath.replace(/'/g, "''");
  var escapedName = name.replace(/'/g, "''");
  var ps = "powershell.exe -NoProfile -ExecutionPolicy Bypass -Command " +
           "\"$v=Get-Content -Raw -LiteralPath '" + escapedPath + "'; " +
           "Set-StrictMode -Off; Ninja-Property-Set -Name '" + escapedName + "' -Value $v\"";

  var rc = shell.Run(ps, 0, true);
  if (rc !== 0) {
    throw new Error("Ninja-Property-Set fallito per " + name + " con exit code " + rc);
  }
}

// ============================================================================
// VEEAM API
// ============================================================================

function getAccessToken(credentials) {
  var body = buildFormUrlEncoded(credentials);
  var json = apiPostFormJson("/api/oauth2/token", apiHeaders(null), body, "Token request");
  if (!json || !json.access_token) {
    throw new Error("Token request completata, ma access_token assente");
  }
  return json.access_token;
}

function getJobsResponse(token) {
  var resp = request("GET", buildUrl("/api/v1/jobs/states", {
    skip: "0",
    limit: String(MAX_JOBS),
    orderColumn: "Status",
    orderAsc: "true"
  }), apiHeaders(token), null, null);

  ensureSuccess(resp, "Jobs request");
  return {
    raw: resp.text,
    json: parseJson(resp.text, "Jobs request")
  };
}

function getAllLatestSessions(token, jobId) {
  var json = apiGetJson("/api/v1/sessions", token, {
    typeFilter: "BackupJob",
    jobIdFilter: jobId,
    limit: String(MAX_SESSIONS_TO_FETCH),
    orderColumn: "CreationTime",
    orderAsc: "false"
  }, "Sessions request");

  return json && json.data ? json.data : [];
}

function getSessionLogs(token, sessionId) {
  var json = apiGetJson("/api/v1/sessions/" + encodeURIComponent(sessionId) + "/logs", token, {
    limit: String(MAX_LOG_RECORDS)
  }, "Session logs request");

  return json && json.records ? json.records : [];
}

function getTaskSessions(token, sessionId) {
  var json = apiGetJson("/api/v1/sessions/" + encodeURIComponent(sessionId) + "/taskSessions", token, {
    limit: String(MAX_TASK_SESSIONS)
  }, "Task sessions request");

  return json && json.data ? json.data : [];
}

function getTaskSessionLogs(token, taskSessionId) {
  var json = apiGetJson("/api/v1/taskSessions/" + encodeURIComponent(taskSessionId) + "/logs", token, {
    limit: String(MAX_LOG_RECORDS)
  }, "Task session logs request");

  return json && json.records ? json.records : [];
}

// ============================================================================
// ANALISI
// ============================================================================

function createJobReport(job) {
  return {
    jobName: job.name || "<unnamed>",
    jobId: job.id || "",
    lastResult: job.lastResult || "Unknown",
    errorLogs: [],
    warningLogs: [],
    allVMs: {},
    diagnostics: []
  };
}

function safeFetch(report, label, fn, fallback) {
  try {
    return fn();
  } catch (e) {
    var msg = label + ": " + (e.message || e);
    report.diagnostics.push(msg);
    WScript.Echo("  [WARN] " + msg);
    return fallback;
  }
}

function analyzeLatestSession(report, token, latestSession) {
  var sessionLogs = safeFetch(report, "Log sessione non disponibili", function () {
    return getSessionLogs(token, latestSession.id);
  }, []);

  WScript.Echo("  [ANALYZE] Got " + sessionLogs.length + " total session log records");

  for (var i = 0; i < sessionLogs.length; i++) {
    addLogByStatus(report, sessionLogs[i]);
  }

  if (report.errorLogs.length === 0 && latestSession.result === "Failed") {
    report.errorLogs.push("Job finished with error - Check session logs for details");
  }
}

function analyzeTaskSessions(report, token, sessions) {
  WScript.Echo("  [ANALYZE] Aggregating VMs from sessions...");

  for (var s = 0; s < sessions.length && s < MAX_SESSIONS_PER_JOB; s++) {
    var session = sessions[s];
    var taskSessions = safeFetch(report, "Task session non disponibili per sessione " + session.id, function () {
      return getTaskSessions(token, session.id);
    }, []);

    WScript.Echo("    [SESSION " + (s + 1) + "] Found " + taskSessions.length + " VMs");

    for (var j = 0; j < taskSessions.length; j++) {
      var task = taskSessions[j];
      var vmName = task.name || "<unknown VM>";

      if (report.allVMs[vmName] && s !== 0) {
        continue;
      }

      var vmReport = {
        vmName: vmName,
        result: task.result || "Unknown",
        errorLogs: [],
        warningLogs: [],
        sessionIndex: s
      };

      var taskLogs = safeFetch(report, "Log VM non disponibili per " + vmName, function () {
        return getTaskSessionLogs(token, task.id);
      }, []);

      for (var k = 0; k < taskLogs.length; k++) {
        addLogByStatus(vmReport, taskLogs[k]);
      }

      report.allVMs[vmName] = vmReport;
    }
  }
}

function countVmStates(allVMs) {
  var counts = {
    total: 0,
    failed: 0,
    warning: 0,
    success: 0
  };

  for (var vmName in allVMs) {
    if (allVMs.hasOwnProperty(vmName)) {
      counts.total++;
      if (allVMs[vmName].errorLogs.length > 0) {
        counts.failed++;
      } else if (allVMs[vmName].warningLogs.length > 0) {
        counts.warning++;
      } else {
        counts.success++;
      }
    }
  }

  return counts;
}

function analyzeJob(token, job) {
  var report = createJobReport(job);

  WScript.Echo("  [ANALYZE] Job: " + report.jobName);

  var sessions = safeFetch(report, "Sessioni non disponibili", function () {
    return getAllLatestSessions(token, report.jobId);
  }, []);

  if (sessions.length === 0) {
    report.errorLogs.push("Nessuna sessione trovata");
    return report;
  }

  WScript.Echo("  [ANALYZE] Found " + sessions.length + " recent sessions");
  WScript.Echo("  [ANALYZE] Latest session: " + sessions[0].id + " - Result: " + sessions[0].result);

  analyzeLatestSession(report, token, sessions[0]);
  analyzeTaskSessions(report, token, sessions);

  var counts = countVmStates(report.allVMs);
  WScript.Echo("  [ANALYZE] Total VMs: " + counts.total + " (Failed: " + counts.failed + ", Warning: " + counts.warning + ")");

  return report;
}

function splitVmReports(allVMs) {
  var grouped = {
    errorVMs: [],
    warningVMs: [],
    successVMs: []
  };

  for (var vmName in allVMs) {
    if (allVMs.hasOwnProperty(vmName)) {
      var vm = allVMs[vmName];
      if (vm.errorLogs.length > 0) {
        grouped.errorVMs.push(vm);
      } else if (vm.warningLogs.length > 0) {
        grouped.warningVMs.push(vm);
      } else {
        grouped.successVMs.push(vm);
      }
    }
  }

  return grouped;
}

function appendLogLines(output, title, logs, marker) {
  if (logs.length === 0) return;

  output.push("");
  output.push(title);
  for (var i = 0; i < logs.length; i++) {
    output.push("  [" + marker + "] " + logs[i]);
  }
}

function appendVmGroup(output, title, vms, marker, includeWarnings) {
  if (vms.length === 0) return;

  output.push("  --- " + title + " (" + vms.length + ") ---");
  for (var i = 0; i < vms.length; i++) {
    var vm = vms[i];
    output.push("  VM: " + vm.vmName + " [" + marker + "]");

    for (var e = 0; e < vm.errorLogs.length; e++) {
      output.push("      [ERROR] " + vm.errorLogs[e]);
    }

    if (includeWarnings) {
      for (var w = 0; w < vm.warningLogs.length; w++) {
        output.push("      [WARNING] " + vm.warningLogs[w]);
      }
    }

    output.push("");
  }
}

function formatJobReport(report) {
  var output = [];
  var grouped = splitVmReports(report.allVMs);
  var vmCount = grouped.errorVMs.length + grouped.warningVMs.length + grouped.successVMs.length;

  output.push("==================================================> " + report.jobName + " <==================================================");
  output.push("Status: " + report.lastResult);

  appendLogLines(output, "ERRORI SESSIONE:", report.errorLogs, "ERROR");
  appendLogLines(output, "WARNING SESSIONE:", report.warningLogs, "WARNING");
  appendLogLines(output, "DIAGNOSTICA:", report.diagnostics, "INFO");

  if (vmCount > 0) {
    output.push("");
    output.push("STATO TUTTE LE VM (" + vmCount + " totali):");
    output.push("");

    appendVmGroup(output, "VM CON ERRORI", grouped.errorVMs, "ERROR", true);
    appendVmGroup(output, "VM CON WARNING", grouped.warningVMs, "WARNING", true);
    appendVmGroup(output, "VM SUCCESS", grouped.successVMs, "SUCCESS", false);
  }

  return output.join("\r\n");
}

function buildStatusSummary(jobs) {
  var lines = [];
  if (!jobs || !jobs.length) return "";

  for (var i = 0; i < jobs.length; i++) {
    var job = jobs[i];
    var name = job && job.name ? job.name : "<unnamed>";
    var last = job && job.lastResult ? job.lastResult : "<unknown>";
    lines.push(name + ": " + last);
  }

  return lines.join("\r\n");
}

function analyzeProblemJobs(token, jobs) {
  var reports = [];
  var analyzed = 0;

  if (!jobs || !jobs.length) {
    return {
      reports: reports,
      analyzed: analyzed
    };
  }

  for (var i = 0; i < jobs.length && analyzed < MAX_JOBS_TO_ANALYZE; i++) {
    var job = jobs[i];
    if (!job || (job.lastResult !== "Failed" && job.lastResult !== "Warning")) {
      continue;
    }

    analyzed++;
    WScript.Echo("\n[JOB " + analyzed + "] " + (job.name || "<unnamed>"));
    reports.push(formatJobReport(analyzeJob(token, job)));
  }

  return {
    reports: reports,
    analyzed: analyzed
  };
}

// ============================================================================
// MAIN EXECUTION
// ============================================================================

try {
  WScript.Echo("Starting Veeam13 monitoring script...");
  validateConfig();

  WScript.Echo("Authenticating...");
  var accessToken = getAccessToken(formData);
  WScript.Echo("Authentication successful");

  WScript.Echo("Fetching job states...");
  var jobsResponse = getJobsResponse(accessToken);
  var jobsJson = jobsResponse.json;
  var jobs = jobsJson && jobsJson.data ? jobsJson.data : [];
  WScript.Echo("Found " + jobs.length + " jobs");

  setNinjaProperty(PROPERTY_RAW_JOBS, jobsResponse.raw, "veeam_jobs.json");
  setNinjaProperty(PROPERTY_STATUS, buildStatusSummary(jobs), "veeam13_status.txt");

  WScript.Echo("\n=== ANALYZING JOBS ===\n");
  var result = analyzeProblemJobs(accessToken, jobs);

  if (result.reports.length === 0) {
    WScript.Echo("\nAll backups successful!");
    setNinjaProperty(PROPERTY_FAILURES, "Tutti i backup sono stati completati con successo!", "veeam13_failures.txt");
  } else {
    setNinjaProperty(PROPERTY_FAILURES, result.reports.join("\r\n\r\n"), "veeam13_failures.txt");
    WScript.Echo("\n\nAnalyzed " + result.analyzed + " jobs with issues");
  }

  WScript.Echo("\n=== Script completed successfully ===");
} catch (e) {
  WScript.Echo("CRITICAL ERROR: " + (e && e.message ? e.message : e));
  WScript.Quit(1);
}
