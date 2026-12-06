var SHEET_ID = '1Qv_TxvPY0_64ZVbVG2s8ZLvLyFJxtctCKsjealm23fE';
var DEFAULT_LEGACY_TOURNAMENT_ID = 'VB-2026';
var ADMIN_PASSWORD = 'admin123'; // Change your Admin Panel password here
var ALLOWED_ADMIN_PASSWORDS = ['admin123', 'RCI@2026'];

function verifyAdminPassword(pwd) {
  var input = String(pwd || "").trim();
  return input === String(ADMIN_PASSWORD || "").trim() || ALLOWED_ADMIN_PASSWORDS.indexOf(input) > -1;
}

function adminJsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getTargetSpreadsheet(ss) {
  if (ss) return ss;
  if (typeof SHEET_ID !== "undefined" && SHEET_ID) {
    return SpreadsheetApp.openById(SHEET_ID);
  }
  return SpreadsheetApp.getActiveSpreadsheet();
}

function doGet(e) {
  if (e && e.parameter && e.parameter.action) {
    try {
      var action = e.parameter.action;
      var tid = e.parameter.tournamentId || "";
      if (action === "getTournaments") return adminJsonResponse({ ok: true, data: getTournaments() });
      if (action === "getTeamsForApproval") return adminJsonResponse({ ok: true, data: getTeamsForApproval(tid) });
      if (action === "getTeams") return adminJsonResponse({ ok: true, data: getTeams(tid) });
      if (action === "getFixturesForAdmin") return adminJsonResponse({ ok: true, data: getFixturesForAdmin(tid) });
      if (action === "getTopScorersForAdmin") return adminJsonResponse({ ok: true, data: getTopScorersForAdmin(tid) });
      return adminJsonResponse({ ok: false, error: "Unknown action: " + action });
    } catch (err) {
      return adminJsonResponse({ ok: false, error: err.message });
    }
  }

  var htmlNames = ['AdminIndex', 'Index', 'Admin'];
  for (var i = 0; i < htmlNames.length; i++) {
    try {
      return HtmlService.createHtmlOutputFromFile(htmlNames[i])
          .setTitle('Admin Panel - Multi-Sport Portal')
          .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
    } catch (e) {}
  }
  return HtmlService.createHtmlOutput("<h3>Error: Could not find Admin HTML file. Make sure your HTML file in Apps Script is named AdminIndex or Index.</h3>");
}

function doPost(e) {
  try {
    var body = {};
    if (e && e.postData && typeof e.postData.contents === "string" && e.postData.contents.trim() !== "") {
      try {
        body = JSON.parse(e.postData.contents);
      } catch (parseErr) {
        return adminJsonResponse({ ok: false, error: "Invalid JSON payload: " + parseErr.message });
      }
    } else if (e && e.parameter && e.parameter.action) {
      body = {
        action: e.parameter.action,
        payload: e.parameter.payload ? JSON.parse(e.parameter.payload) : {}
      };
    } else {
      return adminJsonResponse({ ok: false, error: "Missing POST body or action parameter." });
    }

    var action = body.action;
    var payload = body.payload || {};
    if (action === "verifyAdminPassword") return adminJsonResponse({ ok: true, data: verifyAdminPassword(payload.password) });
    if (action === "createTournament") return adminJsonResponse({ ok: true, data: createTournament(payload) });
    if (action === "updateTournamentStatus") return adminJsonResponse({ ok: true, data: updateTournamentStatus(payload.row, payload.status) });
    if (action === "updateTournamentSettings") return adminJsonResponse({ ok: true, data: updateTournamentSettings(payload) });
    if (action === "updateTeamStatus") return adminJsonResponse({ ok: true, data: updateTeamStatus(payload.row, payload.status, payload.group) });
    if (action === "updatePointsTable") return adminJsonResponse({ ok: true, data: updatePointsTable(payload) });
    if (action === "addFixture") return adminJsonResponse({ ok: true, data: addFixture(payload) });
    if (action === "updateMatchScore") return adminJsonResponse({ ok: true, data: updateMatchScore(payload) });
    if (action === "recalculatePointsTable") return adminJsonResponse({ ok: true, data: recalculatePointsTable(payload.tournamentId) });
    if (action === "updateTeamLogo") return adminJsonResponse({ ok: true, data: updateTeamLogo(payload) });
    if (action === "saveTopScorer") return adminJsonResponse({ ok: true, data: saveTopScorer(payload) });
    if (action === "deleteTopScorer") return adminJsonResponse({ ok: true, data: deleteTopScorer(payload) });
    return adminJsonResponse({ ok: false, error: "Unknown action: " + action });
  } catch (err) {
    return adminJsonResponse({ ok: false, error: err && err.message ? err.message : String(err) });
  }
}

function matchesTournament(cellValue, targetId) {
  var val = String(cellValue || "").trim();
  var target = String(targetId || "").trim();
  if (val === target) return true;
  if (val === "" && target === DEFAULT_LEGACY_TOURNAMENT_ID) return true;
  return false;
}

function saveImageToDriveOrLink(linkVal, base64, mimeType, fileName) {
  if (linkVal && linkVal.trim() !== "") return linkVal.trim();
  if (base64) {
    try {
      var blob = Utilities.newBlob(
        Utilities.base64Decode(base64),
        mimeType || "image/png",
        fileName || "logo.png"
      );
      var file = DriveApp.createFile(blob);
      try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
      return "https://lh3.googleusercontent.com/d/" + file.getId();
    } catch (e) {
      return "Error uploading: " + e.message;
    }
  }
  return "";
}

function ensureTournamentsSheet(ss) {
  var targetSs = getTargetSpreadsheet(ss);
  var sheet = targetSs.getSheetByName("Tournaments");
  if (!sheet) {
    sheet = targetSs.insertSheet("Tournaments");
    sheet.appendRow([
      "Tournament ID", "Sport", "Year", "Tournament Name", "Status",
      "Deadline", "Logo URL", "Rules", "Max Players", "Max Officials", "Divisions"
    ]);
    sheet.getRange("A1:K1").setFontWeight("bold");
    sheet.appendRow([DEFAULT_LEGACY_TOURNAMENT_ID, "Volleyball", 2026, "RCI Volleyball Tournament 2026", "Active", "", "", "", 14, 3, "Both"]);
  } else if (String(sheet.getRange("K1").getValue()).trim() === "") {
    sheet.getRange("K1").setValue("Divisions").setFontWeight("bold");
  }
  return sheet;
}

function getTournaments() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ensureTournamentsSheet(ss);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  var numCols = Math.max(sheet.getLastColumn(), 11);
  var data = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();
  var tz = Session.getScriptTimeZone();
  var list = [];

  for (var i = 0; i < data.length; i++) {
    if (!data[i][0]) continue;
    var rawDeadline = data[i][5];
    var formattedDeadline = "";
    if (rawDeadline instanceof Date && !isNaN(rawDeadline.getTime())) {
      formattedDeadline = Utilities.formatDate(rawDeadline, tz, "yyyy-MM-dd'T'HH:mm");
    } else if (rawDeadline) {
      formattedDeadline = String(rawDeadline);
    }

    list.push({
      row: i + 2,
      id: String(data[i][0]).trim(),
      sport: String(data[i][1] || "Volleyball").trim(),
      year: String(data[i][2] || "").trim(),
      name: String(data[i][3] || "").trim(),
      status: String(data[i][4] || "Active").trim(),
      deadline: formattedDeadline,
      logo: String(data[i][6] || "").trim(),
      rules: String(data[i][7] || ""),
      maxPlayers: parseInt(data[i][8]) || 14,
      maxOfficials: parseInt(data[i][9]) || 3,
      divisions: String(data[i][10] || "Both").trim()
    });
  }
  list.sort(function(a, b) {
    return (parseInt(b.year) || 0) - (parseInt(a.year) || 0);
  });
  return list;
}

function createTournament(data) {
  var input = data || {};
  var sport = String(input.sport || "Volleyball").trim();
  var year = parseInt(input.year, 10) || new Date().getFullYear();
  var name = String(input.name || ("New " + sport + " Tournament " + year)).trim();
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ensureTournamentsSheet(ss);
  var prefix = sport === "Futsal" ? "FS" : (sport === "Handball" ? "HB" : "VB");
  var newId = prefix + "-" + year + "-" + Math.floor(100 + Math.random() * 900);

  sheet.appendRow([
    newId,
    sport,
    year,
    name,
    input.status || "Active",
    input.deadline || "",
    input.logoLink ? String(input.logoLink).trim() : "",
    input.rules || "",
    parseInt(input.maxPlayers, 10) || 14,
    parseInt(input.maxOfficials, 10) || 3,
    input.divisions || "Both"
  ]);
  SpreadsheetApp.flush();
  return "New tournament '" + name + "' created (ID: " + newId + ")!";
}

function updateTournamentStatus(row, newStatus) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ensureTournamentsSheet(ss);
  sheet.getRange(row, 5).setValue(newStatus);
  SpreadsheetApp.flush();
  return "Tournament status updated to " + newStatus + "!";
}

function updateTournamentSettings(data) {
  if (!data || !data.tournamentId) return "Error: No tournament selected.";
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ensureTournamentsSheet(ss);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return "Error: Tournaments sheet is empty.";
  var rows = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  var targetId = String(data.tournamentId).trim();

  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === targetId) {
      var r = i + 2;
      sheet.getRange(r, 4).setValue(String(data.name || "").trim());
      sheet.getRange(r, 5).setValue(String(data.status || "Active").trim());
      sheet.getRange(r, 6).setValue(data.deadline || "");
      sheet.getRange(r, 8).setValue(data.rules || "");
      sheet.getRange(r, 9).setValue(parseInt(data.maxPlayers) || 14);
      sheet.getRange(r, 10).setValue(parseInt(data.maxOfficials) || 3);
      sheet.getRange(r, 11).setValue(String(data.divisions || "Both").trim());

      if (data.logoBase64) {
        var uploadedUrl = saveImageToDriveOrLink("", data.logoBase64, data.logoMimeType, data.logoName);
        if (uploadedUrl && uploadedUrl.indexOf("Error") === 0) return uploadedUrl;
        if (uploadedUrl) sheet.getRange(r, 7).setValue(uploadedUrl);
      } else {
        sheet.getRange(r, 7).setValue(String(data.logoLink || "").trim());
      }

      SpreadsheetApp.flush();
      return "Tournament settings saved!";
    }
  }
  return "Error: Tournament not found (ID: " + targetId + ").";
}

function getTeamsForApproval(tournamentId) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName("Registration");
  if (!sheet || sheet.getLastRow() < 2) return [];
  var numCols = Math.max(sheet.getLastColumn(), 10);
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, numCols).getValues();
  var teams = [];

  for (var i = 0; i < data.length; i++) {
    if (!data[i][1]) continue;
    if (!matchesTournament(data[i][8], tournamentId)) continue;
    teams.push({
      row: i + 2,
      name: String(data[i][1]).trim(),
      captain: String(data[i][2] || "").trim(),
      division: String(data[i][6] || "Men's").trim(),
      status: String(data[i][7] || "Pending").trim(),
      group: String(data[i][9] || "").trim()
    });
  }
  return teams;
}

function updateTeamStatus(row, newStatus, newGroup) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName("Registration");
  sheet.getRange(row, 8).setValue(newStatus);
  if (typeof newGroup !== "undefined") {
    sheet.getRange(row, 10).setValue(String(newGroup || "").trim());
  }
  SpreadsheetApp.flush();
  return "Team updated (" + newStatus + (newGroup ? " • " + newGroup : "") + ")!";
}

function getTeams(tournamentId) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName("Registration");
  if (!sheet || sheet.getLastRow() < 2) return [];
  var numCols = Math.max(sheet.getLastColumn(), 9);
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, numCols).getValues();
  var list = [];

  for (var i = 0; i < data.length; i++) {
    if (!data[i][1]) continue;
    if (!matchesTournament(data[i][8], tournamentId)) continue;
    if (String(data[i][7] || "").trim().toLowerCase() === "approved") {
      list.push(String(data[i][1]).trim());
    }
  }
  return list;
}

function updatePointsTable(data) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName("Points Table");
  if (!sheet) {
    sheet = ss.insertSheet("Points Table");
    sheet.appendRow(["Rank", "Team", "PLD", "W", "L", "PTS", "SW/GF", "SL/GA", "SDiff/GD", "PW/D", "PL", "PDiff", "Logo", "Division", "Tournament ID", "Group"]);
  }

  var regSheet = ss.getSheetByName("Registration");
  var teamLogo = "No Logo";
  var teamDivision = "Men's";
  var teamGroup = "";

  if (regSheet && regSheet.getLastRow() >= 2) {
    var rCols = Math.max(regSheet.getLastColumn(), 10);
    var regData = regSheet.getRange(2, 1, regSheet.getLastRow() - 1, rCols).getValues();
    for (var r = 0; r < regData.length; r++) {
      if (matchesTournament(regData[r][8], data.tournamentId) && String(regData[r][1]).trim() === String(data.teamName).trim()) {
        teamLogo = regData[r][5] || "No Logo";
        teamDivision = regData[r][6] || "Men's";
        teamGroup = String(regData[r][9] || "").trim();
        break;
      }
    }
  }

  var lastRow = sheet.getLastRow();
  var foundRow = -1;
  if (lastRow >= 2) {
    var numCols = Math.max(sheet.getLastColumn(), 16);
    var existing = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();
    for (var i = 0; i < existing.length; i++) {
      if (matchesTournament(existing[i][14], data.tournamentId) && String(existing[i][1]).trim() === String(data.teamName).trim()) {
        foundRow = i + 2;
        break;
      }
    }
  }

  var rowValues = [
    "-", data.teamName, data.mPld, data.mW, data.mL, data.mPts,
    data.sW, data.sL, data.sDiff, data.pW, data.pL, data.pDiff,
    teamLogo, teamDivision, data.tournamentId, teamGroup
  ];

  if (foundRow > 0) {
    sheet.getRange(foundRow, 1, 1, 16).setValues([rowValues]);
  } else {
    sheet.appendRow(rowValues);
  }
  SpreadsheetApp.flush();
  return "Standings updated for " + data.teamName + "!";
}

function addFixture(data) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName("Fixtures");
  if (!sheet) {
    sheet = ss.insertSheet("Fixtures");
    sheet.appendRow(["Match ID", "Date", "Time", "Team A", "Team B", "Venue", "Status", "Result", "Tournament ID", "Group"]);
  }
  sheet.appendRow([
    data.matchId,
    data.date,
    data.time,
    data.teamA,
    data.teamB,
    data.venue,
    data.status,
    data.result || "-",
    data.tournamentId,
    data.group || ""
  ]);
  if (String(data.status).toLowerCase() === "completed") {
    recalculatePointsTable(data.tournamentId);
  }
  SpreadsheetApp.flush();
  return "Match scheduled successfully!";
}

function getFixturesForAdmin(tournamentId) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName("Fixtures");
  if (!sheet || sheet.getLastRow() < 2) return [];
  var numCols = Math.max(sheet.getLastColumn(), 10);
  var data = sheet.getRange(2, 1, sheet.getLastRow() - 1, numCols).getValues();
  var tz = Session.getScriptTimeZone();
  var list = [];

  for (var i = 0; i < data.length; i++) {
    if (!data[i][0] && !data[i][3]) continue;
    if (!matchesTournament(data[i][8], tournamentId)) continue;
    var dStr = (data[i][1] instanceof Date) ? Utilities.formatDate(data[i][1], tz, "yyyy-MM-dd") : String(data[i][1] || "");
    var tStr = (data[i][2] instanceof Date) ? Utilities.formatDate(data[i][2], tz, "HH:mm") : String(data[i][2] || "");
    list.push({
      row: i + 2,
      matchId: String(data[i][0] || "").trim(),
      date: dStr,
      time: tStr,
      teamA: String(data[i][3] || "").trim(),
      teamB: String(data[i][4] || "").trim(),
      venue: String(data[i][5] || "").trim(),
      status: String(data[i][6] || "Upcoming").trim(),
      result: String(data[i][7] || "-").trim(),
      group: String(data[i][9] || "").trim()
    });
  }
  return list;
}

function updateMatchScore(data) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName("Fixtures");
  if (!sheet) return "Error: Fixtures sheet not found.";

  var row = parseInt(data.row);
  if (typeof data.date !== "undefined" && data.date !== "") sheet.getRange(row, 2).setValue(String(data.date).trim());
  if (typeof data.time !== "undefined" && data.time !== "") sheet.getRange(row, 3).setValue(String(data.time).trim());
  if (data.teamA) sheet.getRange(row, 4).setValue(String(data.teamA).trim());
  if (data.teamB) sheet.getRange(row, 5).setValue(String(data.teamB).trim());

  var resultStr = "-";
  if (data.scoreA !== "" && data.scoreB !== "" && data.scoreA !== null && data.scoreB !== null) {
    resultStr = String(data.scoreA).trim() + " - " + String(data.scoreB).trim();
    if (data.setDetails && String(data.setDetails).trim() !== "") {
      resultStr += " (" + String(data.setDetails).trim() + ")";
    }
  } else if (data.rawResult) {
    resultStr = String(data.rawResult).trim();
  }

  sheet.getRange(row, 7).setValue(data.status || "Completed");
  sheet.getRange(row, 8).setValue(resultStr);

  recalculatePointsTable(data.tournamentId);
  return "Match updated & Points Table synced!";
}

/**
 * Recalculates the entire Points Table for a tournament from Completed group/league matches.
 */
function recalculatePointsTable(tournamentId) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var tourns = getTournaments();
  var tourn = null;
  for (var t = 0; t < tourns.length; t++) {
    if (tourns[t].id === String(tournamentId).trim()) { tourn = tourns[t]; break; }
  }
  var sport = tourn ? tourn.sport.toLowerCase() : "volleyball";

  var regSheet = ss.getSheetByName("Registration");
  var statsMap = {};

  if (regSheet && regSheet.getLastRow() >= 2) {
    var rCols = Math.max(regSheet.getLastColumn(), 10);
    var regData = regSheet.getRange(2, 1, regSheet.getLastRow() - 1, rCols).getValues();
    for (var i = 0; i < regData.length; i++) {
      if (!regData[i][1]) continue;
      if (!matchesTournament(regData[i][8], tournamentId)) continue;
      if (String(regData[i][7] || "").trim().toLowerCase() !== "approved") continue;
      var tName = String(regData[i][1]).trim();
      statsMap[tName.toLowerCase()] = {
        name: tName,
        pld: 0, w: 0, l: 0, d: 0, pts: 0,
        sw: 0, sl: 0, pw: 0, pl: 0,
        logo: String(regData[i][5] || "No Logo"),
        division: String(regData[i][6] || "Men's"),
        group: String(regData[i][9] || "").trim()
      };
    }
  }

  var fixSheet = ss.getSheetByName("Fixtures");
  var knockoutStages = ["knockout", "quarter-final", "semi-final", "3rd place", "final"];
  if (fixSheet && fixSheet.getLastRow() >= 2) {
    var fCols = Math.max(fixSheet.getLastColumn(), 10);
    var fixData = fixSheet.getRange(2, 1, fixSheet.getLastRow() - 1, fCols).getValues();
    for (var m = 0; m < fixData.length; m++) {
      if (!matchesTournament(fixData[m][8], tournamentId)) continue;
      if (String(fixData[m][6] || "").trim().toLowerCase() !== "completed") continue;
      var stage = String(fixData[m][9] || "").trim().toLowerCase();
      if (knockoutStages.indexOf(stage) > -1) continue;

      var teamA = String(fixData[m][3] || "").trim();
      var teamB = String(fixData[m][4] || "").trim();
      var res = String(fixData[m][7] || "").trim();
      var scoreMatch = res.match(/^\s*(\d+)\s*[-:]\s*(\d+)/);
      if (!scoreMatch) continue;

      var sA = parseInt(scoreMatch[1], 10);
      var sB = parseInt(scoreMatch[2], 10);
      var keyA = teamA.toLowerCase();
      var keyB = teamB.toLowerCase();
      if (!statsMap[keyA] || !statsMap[keyB]) continue;

      statsMap[keyA].pld++;
      statsMap[keyB].pld++;
      statsMap[keyA].sw += sA;
      statsMap[keyA].sl += sB;
      statsMap[keyB].sw += sB;
      statsMap[keyB].sl += sA;

      if (sport === "volleyball") {
        var parenMatch = res.match(/\(([^)]+)\)/);
        if (parenMatch && parenMatch[1]) {
          var sets = parenMatch[1].split(",");
          for (var s = 0; s < sets.length; s++) {
            var sp = sets[s].trim().match(/^(\d+)\s*[-:]\s*(\d+)$/);
            if (sp) {
              statsMap[keyA].pw += parseInt(sp[1], 10);
              statsMap[keyA].pl += parseInt(sp[2], 10);
              statsMap[keyB].pw += parseInt(sp[2], 10);
              statsMap[keyB].pl += parseInt(sp[1], 10);
            }
          }
        }
        if (sA > sB) {
          statsMap[keyA].w++;
          statsMap[keyB].l++;
          if (sA - sB === 1) { statsMap[keyA].pts += 2; statsMap[keyB].pts += 1; }
          else { statsMap[keyA].pts += 3; }
        } else if (sB > sA) {
          statsMap[keyB].w++;
          statsMap[keyA].l++;
          if (sB - sA === 1) { statsMap[keyB].pts += 2; statsMap[keyA].pts += 1; }
          else { statsMap[keyB].pts += 3; }
        }
      } else {
        var winPts = (sport === "handball") ? 2 : 3;
        if (sA > sB) {
          statsMap[keyA].w++; statsMap[keyA].pts += winPts;
          statsMap[keyB].l++;
        } else if (sB > sA) {
          statsMap[keyB].w++; statsMap[keyB].pts += winPts;
          statsMap[keyA].l++;
        } else {
          statsMap[keyA].d++; statsMap[keyA].pts += 1;
          statsMap[keyB].d++; statsMap[keyB].pts += 1;
        }
      }
    }
  }

  var ptsSheet = ss.getSheetByName("Points Table");
  if (!ptsSheet) {
    ptsSheet = ss.insertSheet("Points Table");
    ptsSheet.appendRow(["Rank", "Team", "PLD", "W", "L", "PTS", "SW/GF", "SL/GA", "SDiff/GD", "PW/D", "PL", "PDiff", "Logo", "Division", "Tournament ID", "Group"]);
  }

  // Keep rows belonging to OTHER tournaments intact
  var preservedRows = [];
  if (ptsSheet.getLastRow() >= 2) {
    var numCols = Math.max(ptsSheet.getLastColumn(), 16);
    var oldData = ptsSheet.getRange(2, 1, ptsSheet.getLastRow() - 1, numCols).getValues();
    for (var r = 0; r < oldData.length; r++) {
      if (!oldData[r][1]) continue;
      if (!matchesTournament(oldData[r][14], tournamentId)) {
        preservedRows.push(oldData[r].slice(0, 16));
      }
    }
  }

  var newRows = Object.keys(statsMap).map(function(k) {
    var st = statsMap[k];
    var pWCol = (sport === "volleyball") ? st.pw : st.d;
    var pLCol = (sport === "volleyball") ? st.pl : 0;
    var pDiffCol = (sport === "volleyball") ? (st.pw - st.pl) : 0;
    return [
      "-", st.name, st.pld, st.w, st.l, st.pts,
      st.sw, st.sl, st.sw - st.sl,
      pWCol, pLCol, pDiffCol,
      st.logo, st.division, tournamentId, st.group
    ];
  });

  var allRows = preservedRows.concat(newRows);
  if (ptsSheet.getLastRow() >= 2) {
    ptsSheet.getRange(2, 1, ptsSheet.getLastRow() - 1, 16).clearContent();
  }
  if (allRows.length > 0) {
    ptsSheet.getRange(2, 1, allRows.length, 16).setValues(allRows);
  }
  SpreadsheetApp.flush();
  return "Standings recalculated from completed match scores!";
}

function updateTeamLogo(data) {
  if (!data || !data.teamName) return "Error: Missing team name.";
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var logoUrl = saveImageToDriveOrLink(data.logoLink, data.logoBase64, data.logoMimeType, data.logoName);
  if (logoUrl && logoUrl.indexOf("Error") === 0) return logoUrl;

  var regSheet = ss.getSheetByName("Registration");
  if (regSheet && regSheet.getLastRow() >= 2) {
    var rCols = Math.max(regSheet.getLastColumn(), 9);
    var regData = regSheet.getRange(2, 1, regSheet.getLastRow() - 1, rCols).getValues();
    for (var i = 0; i < regData.length; i++) {
      if (matchesTournament(regData[i][8], data.tournamentId) && String(regData[i][1]).trim() === String(data.teamName).trim()) {
        regSheet.getRange(i + 2, 6).setValue(logoUrl || "No Logo");
        break;
      }
    }
  }

  var ptsSheet = ss.getSheetByName("Points Table");
  if (ptsSheet && ptsSheet.getLastRow() >= 2) {
    var pCols = Math.max(ptsSheet.getLastColumn(), 15);
    var ptsData = ptsSheet.getRange(2, 1, ptsSheet.getLastRow() - 1, pCols).getValues();
    for (var j = 0; j < ptsData.length; j++) {
      if (matchesTournament(ptsData[j][14], data.tournamentId) && String(ptsData[j][1]).trim() === String(data.teamName).trim()) {
        ptsSheet.getRange(j + 2, 13).setValue(logoUrl || "No Logo");
        break;
      }
    }
  }

  return "Team logo updated for " + data.teamName + "!";
}

function ensureTopScorersSheet(ss) {
  var sheet = ss.getSheetByName("Top Scorers");
  if (!sheet) {
    sheet = ss.insertSheet("Top Scorers");
    sheet.appendRow(["Player Name", "Team Name", "Jersey", "Goals", "Division", "Tournament ID"]);
    sheet.getRange("A1:F1").setFontWeight("bold");
  }
  return sheet;
}

function getTopScorersForAdmin(tournamentId) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ensureTopScorersSheet(ss);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  var numCols = Math.max(sheet.getLastColumn(), 6);
  var data = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();
  var list = [];

  for (var i = 0; i < data.length; i++) {
    if (!data[i][0]) continue;
    if (!matchesTournament(data[i][5], tournamentId)) continue;
    list.push({
      row: i + 2,
      playerName: String(data[i][0] || "").trim(),
      teamName: String(data[i][1] || "").trim(),
      jersey: String(data[i][2] || "-").trim(),
      goals: Number(data[i][3]) || 0,
      division: String(data[i][4] || "Men's").trim()
    });
  }

  list.sort(function(a, b) {
    return (b.goals - a.goals) || String(a.playerName).localeCompare(String(b.playerName));
  });

  return list;
}

function saveTopScorer(data) {
  if (!data || !data.tournamentId || !data.playerName || !data.teamName) {
    return "Error: Player name and team are required.";
  }
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ensureTopScorersSheet(ss);
  var pName = String(data.playerName).trim();
  var tName = String(data.teamName).trim();
  var jersey = String(data.jersey || "-").trim() || "-";
  var goals = Number(data.goals) || 0;
  var div = String(data.division || "Men's").trim() || "Men's";
  var tid = String(data.tournamentId).trim();

  var lastRow = sheet.getLastRow();
  var foundRow = -1;
  if (lastRow >= 2) {
    var numCols = Math.max(sheet.getLastColumn(), 6);
    var rows = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();
    for (var i = 0; i < rows.length; i++) {
      if (matchesTournament(rows[i][5], tid) &&
          String(rows[i][0]).trim().toLowerCase() === pName.toLowerCase() &&
          String(rows[i][1]).trim().toLowerCase() === tName.toLowerCase()) {
        foundRow = i + 2;
        break;
      }
    }
  }

  var rowVals = [pName, tName, jersey, goals, div, tid];
  if (foundRow > 0) {
    sheet.getRange(foundRow, 1, 1, 6).setValues([rowVals]);
  } else {
    sheet.appendRow(rowVals);
  }
  SpreadsheetApp.flush();
  return "Saved scorer stats for " + pName + " (" + goals + ")!";
}

function deleteTopScorer(data) {
  if (!data || !data.row) return "Error: Missing row index.";
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ensureTopScorersSheet(ss);
  var r = parseInt(data.row, 10);
  if (r >= 2 && r <= sheet.getLastRow()) {
    sheet.deleteRow(r);
    SpreadsheetApp.flush();
  }
  return "Scorer entry removed.";
}
