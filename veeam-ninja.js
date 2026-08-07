// veeam13 job status 
// Mattia Polidoro versione 2.8 

// ============================================================================
// CONFIGURAZIONE
// ============================================================================

var internal_ip = new ActiveXObject("wscript.shell").ExpandEnvironmentStrings("%internal_ip%");
var apisPort = new ActiveXObject("wscript.shell").ExpandEnvironmentStrings("%apisPort%");
var user = new ActiveXObject("wscript.shell").ExpandEnvironmentStrings("%user%");
var passw = new ActiveXObject("wscript.shell").ExpandEnvironmentStrings("%passw%");

var BASE_URL = "https://" + internal_ip + ":" + apisPort;
var API_VERSION = "1.3-rev0";
var HTTP_TIMEOUT = 60000;

// Credenziali
var formData = {
  grant_type: "password",
  username: user,
  password: passw,
  refresh_token: "string",
  code: "string",
  use_short_term_refresh: "true",
  vbr_token: "string"
};

// ============================================================================
// UTILITY FUNCTIONS
// ============================================================================

function buildFormUrlEncoded(obj) {
  var parts = [];
  for (var k in obj) {
    if (obj.hasOwnProperty(k)) {
      parts.push(encodeURIComponent(k) + "=" + encodeURIComponent(obj[k]));
    }
  }
  return parts.join("&");
}

function httpPostForm(url, extraHeaders, body) {
  var xhr = new ActiveXObject("MSXML2.ServerXMLHTTP.6.0");
  xhr.setOption(2, 13056);
  xhr.setTimeouts(10000, 10000, 30000, HTTP_TIMEOUT);
  xhr.open("POST", url, false);
  xhr.setRequestHeader("Content-Type", "application/x-www-form-urlencoded");
  if (extraHeaders) {
    for (var h in extraHeaders) {
      if (extraHeaders.hasOwnProperty(h)) {
        xhr.setRequestHeader(h, extraHeaders[h]);
      }
    }
  }
  xhr.send(body);
  return { status: xhr.status, text: xhr.responseText };
}

function httpGet(url, extraHeaders) {
  var xhr = new ActiveXObject("MSXML2.ServerXMLHTTP.6.0");
  xhr.setOption(2, 13056);
  xhr.setTimeouts(10000, 10000, 30000, HTTP_TIMEOUT);
  xhr.open("GET", url, false);
  if (extraHeaders) {
    for (var h in extraHeaders) {
      if (extraHeaders.hasOwnProperty(h)) {
        xhr.setRequestHeader(h, extraHeaders[h]);
      }
    }
  }
  xhr.send();
  return { status: xhr.status, text: xhr.responseText };
}

// ============================================================================
// VEEAM API FUNCTIONS
// ============================================================================

function getAccessToken(baseUrl, credentials) {
  var tokenUrl = baseUrl + "/api/oauth2/token";
  var tokenHeaders = { "x-api-version": API_VERSION };
  var tokenBody = buildFormUrlEncoded(credentials);
  
  try {
    var tokenResp = httpPostForm(tokenUrl, tokenHeaders, tokenBody);
    if (tokenResp.status < 200 || tokenResp.status >= 300) {
      throw new Error("Token request failed: HTTP " + tokenResp.status);
    }
    var tokenJson = eval("(" + tokenResp.text + ")");
    return tokenJson.access_token;
  } catch (e) {
    throw new Error("Token error: " + (e.message || e));
  }
}

function getAllLatestSessions(baseUrl, token, jobId) {
  try {
    var sessionsUrl = baseUrl + "/api/v1/sessions?typeFilter=BackupJob&jobIdFilter=" + jobId + "&limit=20&orderColumn=CreationTime&orderAsc=false";
    var headers = {
      "x-api-version": API_VERSION,
      "Authorization": "Bearer " + token
    };
    
    var resp = httpGet(sessionsUrl, headers);
    
    if (resp.status < 200 || resp.status >= 300) {
      return [];
    }
    
    var json = eval("(" + resp.text + ")");
    return (json && json.data) ? json.data : [];
  } catch (e) {
    return [];
  }
}

function getSessionLogs(baseUrl, token, sessionId) {
  try {
    // Prendi TUTTI i log senza filtri
    var logsUrl = baseUrl + "/api/v1/sessions/" + sessionId + "/logs?limit=500";
    var headers = {
      "x-api-version": API_VERSION,
      "Authorization": "Bearer " + token
    };
    
    var resp = httpGet(logsUrl, headers);
    
    if (resp.status < 200 || resp.status >= 300) {
      return [];
    }
    
    var json = eval("(" + resp.text + ")");
    return (json && json.records) ? json.records : [];
  } catch (e) {
    return [];
  }
}

function getTaskSessions(baseUrl, token, sessionId) {
  try {
    var taskUrl = baseUrl + "/api/v1/sessions/" + sessionId + "/taskSessions?limit=500";
    var headers = {
      "x-api-version": API_VERSION,
      "Authorization": "Bearer " + token
    };
    
    var resp = httpGet(taskUrl, headers);
    
    if (resp.status < 200 || resp.status >= 300) {
      return [];
    }
    
    var json = eval("(" + resp.text + ")");
    return (json && json.data) ? json.data : [];
  } catch (e) {
    return [];
  }
}

function getTaskSessionLogs(baseUrl, token, taskSessionId) {
  try {
    var logsUrl = baseUrl + "/api/v1/taskSessions/" + taskSessionId + "/logs?limit=500";
    var headers = {
      "x-api-version": API_VERSION,
      "Authorization": "Bearer " + token
    };
    
    var resp = httpGet(logsUrl, headers);
    
    if (resp.status < 200 || resp.status >= 300) {
      return [];
    }
    
    var json = eval("(" + resp.text + ")");
    return (json && json.records) ? json.records : [];
  } catch (e) {
    return [];
  }
}

function analyzeJob(baseUrl, token, job) {
  var report = {
    jobName: job.name || "<unnamed>",
    jobId: job.id || "",
    lastResult: job.lastResult || "Unknown",
    errorLogs: [],
    warningLogs: [],
    allVMs: {}
  };
  
  try {
    WScript.Echo("  [ANALYZE] Job: " + job.name);
    
    var sessions = getAllLatestSessions(baseUrl, token, job.id);
    
    if (sessions.length === 0) {
      report.errorLogs.push("Nessuna sessione trovata");
      return report;
    }
    
    WScript.Echo("  [ANALYZE] Found " + sessions.length + " recent sessions");
    
    var latestSession = sessions[0];
    var sessionId = latestSession.id;
    var sessionResult = latestSession.result;
    
    WScript.Echo("  [ANALYZE] Latest session: " + sessionId + " - Result: " + sessionResult);
    
    // NUOVO: Prendi TUTTI i log della sessione (non solo Failed)
    var allSessionLogs = getSessionLogs(baseUrl, token, sessionId);
    WScript.Echo("  [ANALYZE] Got " + allSessionLogs.length + " total session log records");
    
    // Filtra gli errori e warning dal log
    for (var i = 0; i < allSessionLogs.length; i++) {
      var log = allSessionLogs[i];
      var logText = log.title || "Log entry";
      if (log.description && log.description !== "") {
        logText += " - " + log.description;
      }
      
      // Categorizza per status
      if (log.status === "Failed") {
        report.errorLogs.push(logText);
      } else if (log.status === "Warning") {
        report.warningLogs.push(logText);
      }
    }
    
    // Se non ci sono errori/warning nei log ma il job è Failed, aggiungi il risultato
    if (report.errorLogs.length === 0 && sessionResult === "Failed") {
      report.errorLogs.push("Job finished with error - Check session logs for details");
    }
    
    // Aggrega VM da tutte le sessioni
    WScript.Echo("  [ANALYZE] Aggregating VMs from sessions...");
    
    for (var s = 0; s < sessions.length && s < 5; s++) {
      var sess = sessions[s];
      
      var taskSessions = getTaskSessions(baseUrl, token, sess.id);
      WScript.Echo("    [SESSION " + (s+1) + "] Found " + taskSessions.length + " VMs");
      
      for (var j = 0; j < taskSessions.length; j++) {
        var task = taskSessions[j];
        var vmName = task.name || "<unknown VM>";
        
        // Se VM non è stata vista o questa è da sessione più recente
        if (!report.allVMs[vmName] || s === 0) {
          var vmReport = {
            vmName: vmName,
            result: task.result,
            errorLogs: [],
            warningLogs: [],
            sessionIndex: s
          };
          
          // Prendi i log della VM
          var taskLogs = getTaskSessionLogs(baseUrl, token, task.id);
          
          for (var k = 0; k < taskLogs.length; k++) {
            var tlog = taskLogs[k];
            var vmLogText = tlog.title || "Log entry";
            if (tlog.description && tlog.description !== "") {
              vmLogText += " - " + tlog.description;
            }
            
            if (tlog.status === "Failed") {
              vmReport.errorLogs.push(vmLogText);
            } else if (tlog.status === "Warning") {
              vmReport.warningLogs.push(vmLogText);
            }
          }
          
          report.allVMs[vmName] = vmReport;
        }
      }
    }
    
    var totalVMs = 0;
    var failedVMs = 0;
    var warningVMs = 0;
    
    for (var vm in report.allVMs) {
      if (report.allVMs.hasOwnProperty(vm)) {
        totalVMs++;
        var v = report.allVMs[vm];
        if (v.errorLogs.length > 0) {
          failedVMs++;
        } else if (v.warningLogs.length > 0) {
          warningVMs++;
        }
      }
    }
    
    WScript.Echo("  [ANALYZE] Total VMs: " + totalVMs + " (Failed: " + failedVMs + ", Warning: " + warningVMs + ")");
    
  } catch (e) {
    report.errorLogs.push("Errore durante l'analisi: " + (e.message || e));
    WScript.Echo("  [ERROR] " + (e.message || e));
  }
  
  return report;
}

function formatJobReport(report) {
  var output = [];
  
  output.push("==================================================> " + report.jobName + " <==================================================");
  output.push("Status: " + report.lastResult);
  
  
  // Errori di sessione
  if (report.errorLogs.length > 0) {
    output.push("");
    output.push("ERRORI SESSIONE:");
    for (var i = 0; i < report.errorLogs.length; i++) {
      output.push("  [ERROR] " + report.errorLogs[i]);
    }
  }
  
  // Warning di sessione
  if (report.warningLogs.length > 0) {
    output.push("");
    output.push("WARNING SESSIONE:");
    for (var w = 0; w < report.warningLogs.length; w++) {
      output.push("  [WARNING] " + report.warningLogs[w]);
    }
  }
  
  // Dettagli VM
  var allVMsArray = [];
  for (var vmName in report.allVMs) {
    if (report.allVMs.hasOwnProperty(vmName)) {
      allVMsArray.push(report.allVMs[vmName]);
    }
  }
  
  if (allVMsArray.length > 0) {
    output.push("");
    output.push("STATO TUTTE LE VM (" + allVMsArray.length + " totali):");
    output.push("");
    
    // Separa per stato
    var errorVMs = [];
    var warningVMs = [];
    var successVMs = [];
    
    for (var j = 0; j < allVMsArray.length; j++) {
      var vm = allVMsArray[j];
      if (vm.errorLogs.length > 0) {
        errorVMs.push(vm);
      } else if (vm.warningLogs.length > 0) {
        warningVMs.push(vm);
      } else {
        successVMs.push(vm);
      }
    }
    
    // Errori VM
    if (errorVMs.length > 0) {
      output.push("  --- VM CON ERRORI (" + errorVMs.length + ") ---");
      for (var e = 0; e < errorVMs.length; e++) {
        var evm = errorVMs[e];
        output.push("  VM: " + evm.vmName + " [ERROR]");
        for (var el = 0; el < evm.errorLogs.length; el++) {
          output.push("      [ERROR] " + evm.errorLogs[el]);
        }
        for (var ew = 0; ew < evm.warningLogs.length; ew++) {
          output.push("      [WARNING] " + evm.warningLogs[ew]);
        }
        output.push("");
      }
    }
    
    // Warning VM
    if (warningVMs.length > 0) {
      output.push("  --- VM CON WARNING (" + warningVMs.length + ") ---");
      for (var wa = 0; wa < warningVMs.length; wa++) {
        var wvm = warningVMs[wa];
        output.push("  VM: " + wvm.vmName + " [WARNING]");
        for (var wl = 0; wl < wvm.warningLogs.length; wl++) {
          output.push("      [WARNING] " + wvm.warningLogs[wl]);
        }
        output.push("");
      }
    }
    
    // Success VM
    if (successVMs.length > 0) {
      output.push("  --- VM SUCCESS (" + successVMs.length + ") ---");
      for (var su = 0; su < successVMs.length; su++) {
        var svm = successVMs[su];
        output.push("  VM: " + svm.vmName + " [SUCCESS]");
      }
      output.push("");
    }
  }
  
  
  
  return output.join("\r\n");
}

// ============================================================================
// MAIN EXECUTION
// ============================================================================

try {
  WScript.Echo("Starting Veeam13 monitoring script...");
  
  WScript.Echo("Authenticating...");
  var accessToken = getAccessToken(BASE_URL, formData);
  WScript.Echo("Authentication successful");
  
  var queryParams = {
    skip: "0",
    limit: "200",
    orderColumn: "Status",
    orderAsc: "true"
  };
  var qs = buildFormUrlEncoded(queryParams);
  var jobsUrl = BASE_URL + "/api/v1/jobs/states?" + qs;
  
  var jobsHeaders = {
    "x-api-version": API_VERSION,
    "Authorization": "Bearer " + accessToken
  };
  
  WScript.Echo("Fetching job states...");
  var jobsResp = httpGet(jobsUrl, jobsHeaders);

  if (jobsResp.status < 200 || jobsResp.status >= 300) {
    WScript.Echo("Jobs request failed: HTTP " + jobsResp.status + "\n" + jobsResp.text);
    WScript.Quit(1);
  }

  var jobsJson = eval("(" + jobsResp.text + ")");
  WScript.Echo("Found " + (jobsJson.data ? jobsJson.data.length : 0) + " jobs");
  
  // ========================================================================
  // OUTPUT 1: JSON completo
  // ========================================================================
  var fso = new ActiveXObject("Scripting.FileSystemObject");
  var temp = fso.GetSpecialFolder(2) + "\\veeam_jobs.json";
  var file = fso.CreateTextFile(temp, true);
  file.Write(jobsResp.text);
  file.Close();
  
  var ps = "powershell.exe -NoProfile -ExecutionPolicy Bypass -Command " +
           "\"$v=Get-Content -Raw -LiteralPath '" + temp.replace(/'/g, "''") + "'; " +
           "Set-StrictMode -Off; Ninja-Property-Set -Name 'veeam13test' -Value $v\"";
  
  var rc2 = (new ActiveXObject("WScript.Shell")).Run(ps, 0, true);
  
  // ========================================================================
  // OUTPUT 2: Summary status
  // ========================================================================
  var lines = [];
  if (jobsJson && jobsJson.data && jobsJson.data.length) {
    for (var i = 0; i < jobsJson.data.length; i++) {
      var j = jobsJson.data[i];
      var name = (j && j.name) ? j.name : "<unnamed>";
      var last = (j && j.lastResult) ? j.lastResult : "<unknown>";
      lines.push(name + ": " + last);
    }
  }
  var summary = lines.join("\r\n");
  
  var temp2 = fso.GetSpecialFolder(2) + "\\veeam13_status.txt";
  var f = fso.CreateTextFile(temp2, true);
  f.Write(summary);
  f.Close();
  
  var shell = new ActiveXObject("WScript.Shell");
  var ps2 = "powershell.exe -NoProfile -ExecutionPolicy Bypass -Command " +
           "\"$v=Get-Content -Raw -LiteralPath '" + temp2.replace(/'/g, "''") + "'; " +
           "Ninja-Property-Set -Name 'veeam13BackupStatus' -Value $v\"";
  var rc = shell.Run(ps2, 0, true);
  
  // ========================================================================
  // OUTPUT 3: Analisi errori
  // ========================================================================
  WScript.Echo("\n=== ANALYZING JOBS ===\n");
  
  var jobReports = [];
  var maxJobsToAnalyze = 10;
  var analyzedCount = 0;
  
  if (jobsJson && jobsJson.data && jobsJson.data.length) {
    for (var m = 0; m < jobsJson.data.length && analyzedCount < maxJobsToAnalyze; m++) {
      var job = jobsJson.data[m];
      
      if (job.lastResult === "Failed" || job.lastResult === "Warning") {
        analyzedCount++;
        WScript.Echo("\n[JOB " + analyzedCount + "] " + job.name);
        
        var report = analyzeJob(BASE_URL, accessToken, job);
        var formattedReport = formatJobReport(report);
        
        jobReports.push(formattedReport);
      }
    }
  }
  
  if (jobReports.length === 0) {
    WScript.Echo("\nAll backups successful!");
    
    var successMsg = "Tutti i backup sono stati completati con successo!";
    var temp3 = fso.GetSpecialFolder(2) + "\\veeam13_failures.txt";
    var f3 = fso.CreateTextFile(temp3, true);
    f3.Write(successMsg);
    f3.Close();
    
    var ps3 = "powershell.exe -NoProfile -ExecutionPolicy Bypass -Command " +
             "\"$v=Get-Content -Raw -LiteralPath '" + temp3.replace(/'/g, "''") + "'; " +
             "Ninja-Property-Set -Name 'veeam13Failures' -Value $v\"";
    var rc3 = shell.Run(ps3, 0, true);
  } else {
    var allReports = jobReports.join("\r\n\r\n");
    var temp3 = fso.GetSpecialFolder(2) + "\\veeam13_failures.txt";
    var f3 = fso.CreateTextFile(temp3, true);
    f3.Write(allReports);
    f3.Close();
    
    var ps3 = "powershell.exe -NoProfile -ExecutionPolicy Bypass -Command " +
             "\"$v=Get-Content -Raw -LiteralPath '" + temp3.replace(/'/g, "''") + "'; " +
             "Ninja-Property-Set -Name 'veeam13Failures' -Value $v\"";
    var rc3 = shell.Run(ps3, 0, true);
    
    WScript.Echo("\n\nAnalyzed " + analyzedCount + " jobs with issues");
  }

  WScript.Echo("\n=== Script completed successfully ===");

} catch (e) {
  WScript.Echo("CRITICAL ERROR: " + (e && e.message ? e.message : e));
  WScript.Quit(1);
}
