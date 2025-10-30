// veeam13 job status 
// 

// Config
var BASE_URL = "https://0.0.0.0:9419";  // set ip 
var API_VERSION = "1.3-rev0";

// credentials
var formData = {
  grant_type: "password",
  username: "username", // set username
  password: "password", // set password
  refresh_token: "string",
  code: "string",
  use_short_term_refresh: "true",
  vbr_token: "string"
};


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
  // ignore certificates, value 13056 = all
  xhr.setOption(2, 13056);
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
  // ignore certificates
  xhr.setOption(2, 13056);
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

// Main
try {
  // 1) request token
  var tokenUrl = BASE_URL + "/api/oauth2/token";
  var tokenHeaders = { "x-api-version": API_VERSION };
  var tokenBody = buildFormUrlEncoded(formData);
  var tokenResp = httpPostForm(tokenUrl, tokenHeaders, tokenBody);

  if (tokenResp.status < 200 || tokenResp.status >= 300) {
    WScript.Echo("Token request failed: HTTP " + tokenResp.status + "\n" + tokenResp.text);
    WScript.Quit(1);
  }

  // extract token
  var tokenJson = eval("(" + tokenResp.text + ")");
  var accessToken = tokenJson.access_token;

  // debug token
  // WScript.Echo("Access Token:\n" + accessToken);

  // 2) query params
  var queryParams = {
    skip: "0",
    limit: "200",
    orderColumn: "Status",
    orderAsc: "true"
  };
  var qs = buildFormUrlEncoded(queryParams);
  var jobsUrl = BASE_URL + "/api/v1/jobs/states?" + qs;

  // 3) jobs query 
  var jobsHeaders = {
    "x-api-version": API_VERSION,
    "Authorization": "Bearer " + accessToken
  };
  var jobsResp = httpGet(jobsUrl, jobsHeaders);

  if (jobsResp.status < 200 || jobsResp.status >= 300) {
    WScript.Echo("Jobs request failed: HTTP " + jobsResp.status + "\n" + jobsResp.text);
    WScript.Quit(1);
  }

  // Parse 
  var jobsJson = eval("(" + jobsResp.text + ")");
  WScript.Echo(jobsResp.text);
  
  // create temp file + Ninja-Property-Set (powershell embedded)
  var fso = new ActiveXObject("Scripting.FileSystemObject");
  var temp = fso.GetSpecialFolder(2) + "\\veeam_jobs.json"; // 2 = TemporaryFolder
  var file = fso.CreateTextFile(temp, true);
  file.Write(jobsResp.text);
  file.Close();
  
  var ps = "powershell.exe -NoProfile -ExecutionPolicy Bypass -Command " +
           "\"$v=Get-Content -Raw -LiteralPath '" + temp.replace(/'/g, "''") + "'; " +
           "Set-StrictMode -Off; Ninja-Property-Set -Name 'veeam13test' -Value $v\"";
  
  var rc2 = (new ActiveXObject("WScript.Shell")).Run(ps, 0, true);
  
  
  
  var jobsJson = eval("(" + jobsResp.text + ")");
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
  
  
  var fso = new ActiveXObject("Scripting.FileSystemObject");
  var temp = fso.GetSpecialFolder(2) + "\\veeam13_status.txt";
  var f = fso.CreateTextFile(temp, true);
  f.Write(summary);
  f.Close();
  
  
  var shell = new ActiveXObject("WScript.Shell");
  var ps = "powershell.exe -NoProfile -ExecutionPolicy Bypass -Command " +
           "\"$v=Get-Content -Raw -LiteralPath '" + temp.replace(/'/g, "''") + "'; " +
           "Ninja-Property-Set -Name 'veeam13BackupStatus' -Value $v\"";
  var rc = shell.Run(ps, 0, true);
  if (rc !== 0) { WScript.Echo("Failed to set Veeam13BackupStatus (exit " + rc + ")"); }


  

} catch (e) {
  WScript.Echo("Error: " + (e && e.message ? e.message : e));
  WScript.Quit(1);
}