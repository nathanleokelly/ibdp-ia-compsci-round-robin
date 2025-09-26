function doGet(e) {
  const page = (e && e.parameter && e.parameter.page) || 'home';
  const t = HtmlService.createTemplateFromFile('home');
  t.page = page;
  return t.evaluate().setTitle('My App');
}

        /* chatgpt add and remove teams functions */

const SHEET_NAME = 'Teams';

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName('Teams') || ss.insertSheet('Teams');
}

function getTeams() {
  const sh = getSheet_();
  const vals = sh.getRange(1,1,Math.max(sh.getLastRow(),1),1).getValues()
                 .flat().filter(s => s && String(s).trim() !== '');
  return vals; // array of names
}

function getTeamsWithGroups() {
  const sh = getSheet_();
  const lastRow = Math.max(sh.getLastRow(), 1);
  const vals = sh.getRange(1, 1, lastRow, 2).getValues()
                 .filter(row => row[0] && String(row[0]).trim() !== '');
  return vals.map(row => [String(row[0]).trim(), String(row[1] || '').trim()]);
}

function addTeam(name) {
  const team = String(name || '').trim();
  if (!team) return getTeams();
  const existing = getTeams().map(s => s.toLowerCase());
  if (!existing.includes(team.toLowerCase())) getSheet_().appendRow([team, '']);
  return getTeams();
}

function removeTeam(name) {
  const sh = getSheet_();
  const team = String(name || '').trim();
  if (!team) return getTeams();
  const rows = sh.getRange(1,1,Math.max(sh.getLastRow(),1),2).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim().toLowerCase() === team.toLowerCase()) {
      sh.deleteRow(i+1);
      break;
    }
  }
  return getTeams();
}

function assignGroup(name, group) {
  const sh = getSheet_();
  const team = String(name || '').trim();
  if (!team) return;
  const rows = sh.getRange(1,1,Math.max(sh.getLastRow(),1),2).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim().toLowerCase() === team.toLowerCase()) {
      sh.getRange(i+1, 2).setValue(group);
      break;
    }
  }
}

function removeGroup(name) {
  assignGroup(name, '');
}

function storeTournamentInfo(startTime, gameLength, restTime) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('TournamentInfo');
  if (!sheet) {
    sheet = ss.insertSheet('TournamentInfo');
  }
  sheet.clear();
  sheet.appendRow(['Start Time', startTime]);
  sheet.appendRow(['Match Length', gameLength]);
  sheet.appendRow(['Min Time Between Matches', restTime]);

  // Clear teams for new tournament
  const teamsSheet = getSheet_();
  teamsSheet.clear();
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index');
}


