/**
 * DSL Brandwise Discount Report — Monthly Exact-Time GitHub Actions Trigger
 * Repository : datacollector1217-commits/dsl-brand-discount-bot
 * Workflow   : .github/workflows/pipeline.yml (branch: main)
 * Schedule   : Exact 07:45 AM IST (Asia/Colombo) on the 1st of every month
 *              (off-peak MIS portal window; ~3m 50s runtime -> delivers ~07:49 AM IST)
 *
 * ONE-TIME SETUP (Google Apps Script):
 * 1. Create a new project at https://script.google.com named "DSL Brand Discount Trigger".
 * 2. Paste this file into Code.gs and save.
 * 3. Go to Project Settings -> Script Properties -> Add script property:
 *      Property : GITHUB_TOKEN
 *      Value    : <Fine-Grained PAT with Actions: Read & Write on dsl-brand-discount-bot>
 * 4. (Optional) Under Project Settings, set Time Zone to "(GMT+05:30) India/Colombo (Asia/Colombo)".
 * 5. Select `setupFirstTrigger` in the function dropdown and click Run (authorize once).
 */

var GITHUB_OWNER = "datacollector1217-commits";
var GITHUB_REPO = "dsl-brand-discount-bot";
var WORKFLOW_FILE = "pipeline.yml";
var WORKFLOW_REF = "main";

var TIMEZONE = "Asia/Colombo";
var TZ_OFFSET = "+05:30";
var RUN_HOUR = 7;
var RUN_MINUTE = 45;

var LAST_MONTH_PROP = "DSL_LAST_DISPATCHED_MONTH";
var TRIGGER_HANDLER = "triggerGitHubWorkflow";

// Recommended: store PAT in Project Settings -> Script Properties -> GITHUB_TOKEN (leave placeholder below).
var FALLBACK_GITHUB_TOKEN = "PASTE_NEW_FINE_GRAINED_PAT_HERE";

function triggerGitHubWorkflow() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    Logger.log("Skipped: another DSL trigger instance is already running.");
    return;
  }

  try {
    var monthKey = Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM");
    var props = PropertiesService.getScriptProperties();

    if (props.getProperty(LAST_MONTH_PROP) === monthKey) {
      Logger.log("Skipped: DSL workflow already dispatched for " + monthKey);
      scheduleNextRun();
      return;
    }

    if (runWorkflow()) {
      props.setProperty(LAST_MONTH_PROP, monthKey);
    }

    scheduleNextRun();
  } finally {
    lock.releaseLock();
  }
}

function runWorkflow() {
  var token =
    PropertiesService.getScriptProperties().getProperty("GITHUB_TOKEN") ||
    FALLBACK_GITHUB_TOKEN;

  if (!token || token === "PASTE_NEW_FINE_GRAINED_PAT_HERE") {
    Logger.log("Error: GITHUB_TOKEN is not set in Script Properties.");
    return false;
  }

  var url =
    "https://api.github.com/repos/" +
    GITHUB_OWNER +
    "/" +
    GITHUB_REPO +
    "/actions/workflows/" +
    WORKFLOW_FILE +
    "/dispatches";

  var options = {
    method: "post",
    contentType: "application/json",
    headers: {
      Authorization: "Bearer " + token.trim(),
      Accept: "application/vnd.github+json",
      "X-GitHub-Api-Version": "2022-11-28"
    },
    payload: JSON.stringify({ ref: WORKFLOW_REF }),
    muteHttpExceptions: true
  };

  var response = UrlFetchApp.fetch(url, options);
  var code = response.getResponseCode();
  Logger.log("DSL workflow dispatch HTTP status: " + code);

  if (code === 204) {
    Logger.log("SUCCESS: Dispatched " + GITHUB_OWNER + "/" + GITHUB_REPO + " (" + WORKFLOW_FILE + "@" + WORKFLOW_REF + ").");
    return true;
  }

  Logger.log("Dispatch failed (" + code + "): " + response.getContentText());
  return false;
}

/**
 * Build an exact Asia/Colombo Date object for YYYY-MM-01 07:45:00+05:30,
 * independent of the Apps Script project's default timezone.
 */
function buildColomboTargetDate(year, month1Based) {
  var mm = (month1Based < 10 ? "0" : "") + month1Based;
  var hh = (RUN_HOUR < 10 ? "0" : "") + RUN_HOUR;
  var min = (RUN_MINUTE < 10 ? "0" : "") + RUN_MINUTE;
  return new Date(year + "-" + mm + "-01T" + hh + ":" + min + ":00" + TZ_OFFSET);
}

function getColomboNowParts() {
  var now = new Date();
  return {
    year: parseInt(Utilities.formatDate(now, TIMEZONE, "yyyy"), 10),
    month: parseInt(Utilities.formatDate(now, TIMEZONE, "MM"), 10),
    day: parseInt(Utilities.formatDate(now, TIMEZONE, "dd"), 10),
    hour: parseInt(Utilities.formatDate(now, TIMEZONE, "HH"), 10),
    minute: parseInt(Utilities.formatDate(now, TIMEZONE, "mm"), 10)
  };
}

function scheduleNextRun() {
  clearAllTriggers();

  var parts = getColomboNowParts();
  var nextYear = parts.year;
  var nextMonth = parts.month + 1;
  if (nextMonth > 12) {
    nextMonth = 1;
    nextYear += 1;
  }

  // Fires at exact 07:45 AM IST (off-peak MIS window); ~3m 50s run delivers ~07:49 AM IST
  var targetDate = buildColomboTargetDate(nextYear, nextMonth);
  ScriptApp.newTrigger(TRIGGER_HANDLER)
    .timeBased()
    .at(targetDate)
    .create();

  Logger.log(
    "Scheduled next exact DSL run for: " +
      Utilities.formatDate(targetDate, TIMEZONE, "yyyy-MM-dd HH:mm:ss 'IST'")
  );
}

/**
 * Run this ONCE after creating the Apps Script project to arm the 1st-of-month 07:45 AM IST trigger.
 */
function setupFirstTrigger() {
  clearAllTriggers();

  var parts = getColomboNowParts();
  var targetYear = parts.year;
  var targetMonth = parts.month;

  var isBeforeTodayWindow =
    parts.day === 1 &&
    (parts.hour < RUN_HOUR || (parts.hour === RUN_HOUR && parts.minute < RUN_MINUTE));

  if (!isBeforeTodayWindow) {
    targetMonth += 1;
    if (targetMonth > 12) {
      targetMonth = 1;
      targetYear += 1;
    }
  }

  var targetDate = buildColomboTargetDate(targetYear, targetMonth);
  ScriptApp.newTrigger(TRIGGER_HANDLER)
    .timeBased()
    .at(targetDate)
    .create();

  Logger.log(
    "Set up first exact DSL trigger for: " +
      Utilities.formatDate(targetDate, TIMEZONE, "yyyy-MM-dd HH:mm:ss 'IST'")
  );
}

/**
 * Manual test helper: dispatches the workflow immediately without marking the monthly lock.
 */
function testDispatchNow() {
  runWorkflow();
}

/**
 * Diagnostic helper: inspect Script Properties and active triggers.
 */
function checkStatus() {
  var props = PropertiesService.getScriptProperties();
  var hasToken = Boolean(props.getProperty("GITHUB_TOKEN"));
  var lastMonth = props.getProperty(LAST_MONTH_PROP) || "(none)";
  var triggers = ScriptApp.getProjectTriggers();
  Logger.log("Repo: " + GITHUB_OWNER + "/" + GITHUB_REPO + " (" + WORKFLOW_FILE + ")");
  Logger.log("GITHUB_TOKEN in Script Properties: " + (hasToken ? "SET" : "NOT SET"));
  Logger.log(LAST_MONTH_PROP + ": " + lastMonth);
  Logger.log("Active triggers count: " + triggers.length);
}

function clearAllTriggers() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === TRIGGER_HANDLER) {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
}
