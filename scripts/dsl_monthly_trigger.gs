// Replace with a NEW Fine-Grained PAT (or set GITHUB_TOKEN in Apps Script -> Project Settings -> Script Properties)
var FALLBACK_GITHUB_TOKEN = "PASTE_NEW_FINE_GRAINED_PAT_HERE";

function triggerGitHubWorkflow() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    Logger.log("Skipped: another trigger instance is already running.");
    return;
  }

  try {
    var tz = Session.getScriptTimeZone() || "Asia/Colombo";
    var monthKey = Utilities.formatDate(new Date(), tz, "yyyy-MM");
    var props = PropertiesService.getScriptProperties();

    if (props.getProperty("LAST_DISPATCHED_MONTH") === monthKey) {
      Logger.log("Skipped: already dispatched for " + monthKey);
      scheduleNextRun();
      return;
    }

    if (runWorkflow()) {
      props.setProperty("LAST_DISPATCHED_MONTH", monthKey);
    }

    scheduleNextRun();
  } finally {
    lock.releaseLock();
  }
}

function runWorkflow() {
  var token = PropertiesService.getScriptProperties().getProperty("GITHUB_TOKEN") || FALLBACK_GITHUB_TOKEN;
  if (!token || token === "PASTE_NEW_FINE_GRAINED_PAT_HERE") {
    Logger.log("Error: GITHUB_TOKEN not set.");
    return false;
  }

  var owner = "datacollector1217-commits";
  var repo = "dsl-brand-discount-bot";
  var workflowFile = "pipeline.yml";

  var url = "https://api.github.com/repos/" + owner + "/" + repo + "/actions/workflows/" + workflowFile + "/dispatches";
  var options = {
    "method": "post",
    "contentType": "application/json",
    "headers": {
      "Authorization": "Bearer " + token,
      "Accept": "application/vnd.github+json",
      "X-GitHub-Api-Version": "2022-11-28"
    },
    "payload": JSON.stringify({ "ref": "main" }),
    "muteHttpExceptions": true
  };

  var response = UrlFetchApp.fetch(url, options);
  var code = response.getResponseCode();
  Logger.log("Workflow dispatch HTTP status: " + code);

  if (code === 204) {
    return true;
  }
  Logger.log("Dispatch failed: " + response.getContentText());
  return false;
}

function scheduleNextRun() {
  clearAllTriggers();

  var now = new Date();
  var nextMonth = now.getMonth() + 1;
  var year = now.getFullYear();
  if (nextMonth > 11) {
    nextMonth = 0;
    year++;
  }

  // Fires at 07:50 AM IST (off-peak MIS window) so the ~3.5 min workflow delivers around ~07:54 AM
  var targetDate = new Date(year, nextMonth, 1, 7, 50, 0, 0);
  ScriptApp.newTrigger("triggerGitHubWorkflow")
    .timeBased()
    .at(targetDate)
    .create();

  Logger.log("Scheduled next exact run for: " + targetDate.toString());
}

function setupFirstTrigger() {
  clearAllTriggers();

  var now = new Date();
  var targetDate;
  if (now.getDate() === 1 && (now.getHours() < 7 || (now.getHours() === 7 && now.getMinutes() < 50))) {
    targetDate = new Date(now.getFullYear(), now.getMonth(), 1, 7, 50, 0, 0);
  } else {
    var nextMonth = now.getMonth() + 1;
    var year = now.getFullYear();
    if (nextMonth > 11) {
      nextMonth = 0;
      year++;
    }
    targetDate = new Date(year, nextMonth, 1, 7, 50, 0, 0);
  }

  ScriptApp.newTrigger("triggerGitHubWorkflow")
    .timeBased()
    .at(targetDate)
    .create();

  Logger.log("Set up first exact trigger for: " + targetDate.toString());
}

function clearAllTriggers() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === "triggerGitHubWorkflow") {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
}
