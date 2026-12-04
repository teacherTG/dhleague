// 기존 스포츠리그 데이터 구조에 맞춘 Apps Script 서버
// Code.gs 전체를 이 코드로 교체하고 기존 웹 앱 배포를 새 버전으로 업데이트하세요.
// ★ 수정: 같은 조·같은 날짜에 일정이 여러 개 있어도 대진(두 팀)으로 경기를 구분해 저장합니다.

// 기존 데이터 탭을 그대로 사용합니다. 새 탭 생성/데이터 이동은 하지 않습니다.
var LEAGUE_SPREADSHEET_ID = '여기에_시트_ID'; // 실제 시트 ID를 적으세요 (공개 저장소라 비워 둠)
var LEAGUE_YEAR = 2026;

function onOpen() {
  SpreadsheetApp.getUi().createMenu('⚽ 스포츠리그 관리')
    .addItem('기존 데이터 연결 확인', 'checkLeagueConnection').addToUi();
}

function getSpreadsheet_() {
  return SpreadsheetApp.openById(LEAGUE_SPREADSHEET_ID);
}

function getSheetSafe(name) {
  var sheet = getSpreadsheet_().getSheetByName(name);
  if (!sheet) throw new Error("기존 데이터 탭 '" + name + "'을 찾을 수 없습니다. 시트 이름을 확인해 주세요.");
  return sheet;
}

// 이전 설치 절차와 호환되는 읽기 전용 함수입니다.
function setupSheets() { return checkLeagueConnection(); }

function checkLeagueConnection() {
  var report = {};
  ['2', '3'].forEach(function(grade) {
    report[grade + '학년'] = {
      scheduleRows: getSheetSafe(grade + '학년_경기일정').getLastRow() - 1,
      resultRows: getSheetSafe(grade + '학년_경기결과').getLastRow() - 1,
      rosterRows: getSheetSafe(grade + '학년_선수명단').getLastRow() - 1
    };
  });
  console.log(JSON.stringify(report));
  return report;
}

function normalizeGroup_(value) {
  return String(value == null ? '' : value).trim().replace(/조$/, '').trim().toUpperCase();
}

function normalizeClass_(value) {
  return String(value == null ? '' : value).trim().replace(/반$/, '').trim();
}

function sports_(grade) { return String(grade) === '2' ? ['얼티미트', '빅발리볼'] : ['풋살', '넷볼']; }

function sport_(grade, value) {
  var found = sports_(grade).filter(function(s) { return String(value).indexOf(s) !== -1; });
  if (found.length !== 1) throw new Error('학년과 종목이 일치하지 않습니다.');
  return found[0];
}

// 9/21 같은 기존 일정과 2026-09-21 같은 결과 날짜를 같은 키로 비교합니다.
// 날짜가 '미정'인 일정은 그대로 표시하고 결과 저장은 날짜 확정 후 허용합니다.
function dateKey_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, getSpreadsheet_().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  }
  var text = String(value == null ? '' : value).trim();
  var m = text.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:\.|\s.*)?$/);
  if (!m) {
    var short = text.match(/^(\d{1,2})\s*[/.]\s*(\d{1,2})(?:\s*\([^)]*\))?$/);
    if (short) m = ['', String(LEAGUE_YEAR), short[1], short[2]];
  }
  if (!m) return text;
  var y = Number(m[1]), month = Number(m[2]), day = Number(m[3]);
  var test = new Date(Date.UTC(y, month - 1, day));
  if (test.getUTCFullYear() !== y || test.getUTCMonth() !== month - 1 || test.getUTCDate() !== day) return text;
  return y + '-' + ('0' + month).slice(-2) + '-' + ('0' + day).slice(-2);
}

function requireDate_(value) {
  var key = dateKey_(value);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(key)) throw new Error('경기 날짜를 먼저 확정해 주세요. 날짜 미정 경기는 기록을 저장할 수 없습니다.');
  var d = new Date(key + 'T00:00:00Z');
  if (isNaN(d.getTime()) || d.toISOString().slice(0, 10) !== key) throw new Error('올바른 날짜를 입력해 주세요.');
  return key;
}

function teams_(match) {
  var teams = String(match).split(/\s*vs\.?\s*/i).map(function(t) { return t.trim(); });
  if (teams.length !== 2 || !teams[0] || !teams[1]) throw new Error('대진은 1반 vs 2반 형식이어야 합니다.');
  return teams;
}

// 대진 문자열에서 두 팀을 꺼냅니다. 형식이 맞지 않으면 null.
function teamsOrNull_(match) {
  try { return teams_(match); } catch (_) { return null; }
}

// 두 팀이 같은 경기인지 확인 (순서가 바뀌어도 같은 경기로 인정). 팀 정보가 없으면 비교하지 않습니다.
function sameTeams_(a, b, x, y) {
  x = String(x == null ? '' : x).trim(); y = String(y == null ? '' : y).trim();
  if (!x && !y) return true;
  a = String(a == null ? '' : a).trim(); b = String(b == null ? '' : b).trim();
  return (a === x && b === y) || (a === y && b === x);
}

function resultRows_(grade) { return getSheetSafe(grade + '학년_경기결과').getDataRange().getValues(); }

// 경기결과 탭에서 [조 + 날짜 + 종목 + 대진]으로 경기 행을 찾습니다.
function resultIndex_(rows, grade, group, date, sport, teamA, teamB) {
  var key = dateKey_(date), sp = sport_(grade, sport), indices = [];
  for (var i = 1; i < rows.length; i++) {
    if (normalizeGroup_(rows[i][0]) === normalizeGroup_(group) && dateKey_(rows[i][1]) === key &&
        String(rows[i][2]).indexOf(sp) !== -1 && sameTeams_(rows[i][3], rows[i][4], teamA, teamB)) indices.push(i);
  }
  if (indices.length > 1) throw new Error('같은 조·날짜·종목·대진의 기록이 여러 개입니다. 원본 경기결과 탭을 확인해 주세요.');
  return indices.length ? indices[0] : -1;
}

function getSchedule(grade, group) {
  var rows = getSheetSafe(grade + '학년_경기일정').getDataRange().getValues();
  var results = resultRows_(grade), sports = sports_(grade), output = [];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    if (normalizeGroup_(r[0]) !== normalizeGroup_(group) || (!r[2] && !r[3])) continue;
    var item = { rowIdx: i + 1, group: normalizeGroup_(r[0]), date: dateKey_(r[1]), match1: r[2] || '', match2: r[3] || '', location: r[4] || '', note: r[5] || '', result1: null, result2: null };
    sports.forEach(function(sp, j) {
      var teams = teamsOrNull_(item['match' + (j + 1)]);
      if (!teams) return;
      var idx;
      try { idx = resultIndex_(results, grade, group, item.date, sp, teams[0], teams[1]); }
      catch (_) { idx = -1; } // 중복 기록이 있어도 일정 화면은 열리게 함
      if (idx >= 0) {
        var saved = results[idx];
        if (saved[5] !== '' && saved[5] != null && saved[6] !== '' && saved[6] != null) {
          var swapped = String(saved[3]).trim() !== teams[0];
          item['result' + (j + 1)] = { scoreA: swapped ? saved[6] : saved[5], scoreB: swapped ? saved[5] : saved[6] };
        }
      }
    });
    output.push(item);
  }
  return output;
}

function getClassRoster(grade, classNum) {
  var rows = getSheetSafe(grade + '학년_선수명단').getDataRange().getValues(), result = [];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    if (normalizeClass_(r[1]) === normalizeClass_(classNum)) result.push({classNum:r[1], num:r[2], name:r[3], sport:r[4]});
  }
  return result;
}

function getMatchResultDetails(grade, group, date, sport, teamA, teamB) {
  requireDate_(date);
  var rows = resultRows_(grade), idx = resultIndex_(rows, grade, group, date, sport, teamA, teamB);
  if (idx < 0) return null;
  var r = rows[idx], players = [];
  if (r[9]) {
    try { players = JSON.parse(r[9]); }
    catch (_) { throw new Error('기존 출전 기록의 JSON 형식을 확인해 주세요. 경기결과 ' + (idx + 1) + '행입니다.'); }
    if (!Array.isArray(players)) throw new Error('기존 출전 기록은 배열 형식이어야 합니다.');
  }
  return {teamA:r[3], teamB:r[4], scoreA:r[5] == null ? '' : r[5], scoreB:r[6] == null ? '' : r[6], teamA_warnings:r[7] || 0, teamB_warnings:r[8] || 0, playerDetails:players};
}

// 기존 순위 계산기에 맞는 읽기 전용 배열. 결과 탭의 모든 기록을 계산에 포함합니다.
function standingsRows_(grade) {
  var rows = resultRows_(grade), sports = sports_(grade), output = [Array(15).fill('')];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    if (!r[0] || !r[2] || !r[3] || !r[4]) continue;
    var index = sports.indexOf(sport_(grade, r[2]));
    var row = Array(15).fill('');
    row[0] = normalizeGroup_(r[0]); row[1] = dateKey_(r[1]); row[index + 2] = r[3] + ' vs ' + r[4];
    var offset = index === 0 ? 5 : 10;
    for (var j = 0; j < 4; j++) row[offset + j] = r[j + 5] == null ? '' : r[j + 5];
    output.push(row);
  }
  return output;
}

// 저장하려는 경기를 일정 탭에서 찾습니다. 같은 조·날짜에 일정이 여러 개면 대진(두 팀)으로 구분합니다.
function scheduledMatch_(grade, matchData) {
  var key = requireDate_(matchData.date), sp = sport_(grade, matchData.sport);
  var col = sports_(grade).indexOf(sp) + 2;
  var rows = getSheetSafe(grade + '학년_경기일정').getDataRange().getValues();
  var matches = rows.slice(1).filter(function(r) { return normalizeGroup_(r[0]) === normalizeGroup_(matchData.group) && dateKey_(r[1]) === key; });
  if (matches.length > 1) {
    matches = matches.filter(function(r) {
      var t = teamsOrNull_(r[col]);
      return t && sameTeams_(t[0], t[1], matchData.teamA, matchData.teamB);
    });
  }
  if (matches.length === 0) throw new Error('해당 조·날짜·대진의 일정을 찾을 수 없습니다. 새로고침 후 일정을 확인해 주세요.');
  if (matches.length > 1) throw new Error('같은 조·같은 날짜에 같은 대진(' + matches[0][col] + ') 일정이 두 개 있습니다. 둘 중 하나의 날짜를 바꿔 주세요.');
  var teams = teams_(matches[0][col]);
  if ((matchData.teamA && matchData.teamA !== teams[0]) || (matchData.teamB && matchData.teamB !== teams[1])) throw new Error('대진이 변경되었습니다. 새로고침 후 다시 입력해 주세요.');
  return {group:normalizeGroup_(matchData.group),date:key,sport:sp,teamA:teams[0],teamB:teams[1]};
}

function resultForSave_(grade, matchData) {
  var identity = scheduledMatch_(grade, matchData), sheet = getSheetSafe(grade + '학년_경기결과');
  var rows = sheet.getDataRange().getValues(), idx = resultIndex_(rows, grade, identity.group, identity.date, identity.sport, identity.teamA, identity.teamB);
  if (idx >= 0 && (String(rows[idx][3]) !== identity.teamA || String(rows[idx][4]) !== identity.teamB)) throw new Error('기존 기록의 대진과 일정이 다릅니다. 기존 기록을 확인해 주세요.');
  return {sheet:sheet,index:idx,identity:identity};
}

function nonnegative_(value) {
  if (value === '' || value == null || !Number.isInteger(Number(value)) || Number(value) < 0) throw new Error('점수와 경고 수는 0 이상의 정수여야 합니다.');
  return Number(value);
}

function saveDetailedMatchResult(grade, matchData) {
  var values = [matchData.scoreA,matchData.scoreB,matchData.teamA_warnings,matchData.teamB_warnings].map(nonnegative_);
  var target = resultForSave_(grade, matchData), id = target.identity;
  if (target.index < 0) target.sheet.appendRow([id.group,id.date,id.sport,id.teamA,id.teamB].concat(values).concat(['']));
  else target.sheet.getRange(target.index + 1, 6, 1, 4).setValues([values]);
  return {success:true,message:id.sport + ' 경기결과가 기존 경기결과 탭에 저장되었습니다.'};
}

function saveMatchAttendance(grade, matchData) {
  if (!Array.isArray(matchData.playerDetails)) throw new Error('출전 명단 형식이 올바르지 않습니다.');
  var json = JSON.stringify(matchData.playerDetails);
  var target = resultForSave_(grade, matchData), id = target.identity;
  if (target.index < 0) target.sheet.appendRow([id.group,id.date,id.sport,id.teamA,id.teamB,'','','','',json]);
  else target.sheet.getRange(target.index + 1, 10).setValue(json);
  return {success:true,message:id.sport + ' 출전 기록이 기존 경기결과 탭에 저장되었습니다.'};
}

function resetMatchResult(grade, group, date, sport, teamA, teamB) {
  requireDate_(date);
  var rows = resultRows_(grade), idx = resultIndex_(rows, grade, group, date, sport, teamA, teamB);
  if (idx >= 0) getSheetSafe(grade + '학년_경기결과').getRange(idx + 1, 6, 1, 5).clearContent();
  return {success:true,message:'선택한 경기의 점수와 출전 기록을 초기화했습니다.'};
}

function saveClassRoster(grade, classNum, sport, rosterData) {
  var sp = sport_(grade, sport), cls = normalizeClass_(classNum);
  if (!/^\d+$/.test(cls)) throw new Error('학급을 확인해 주세요.');
  if (!Array.isArray(rosterData) || rosterData.some(function(p) { return !p || typeof p.name !== 'string' || !p.name.trim(); })) throw new Error('선수 명단을 확인해 주세요.');
  var sheet = getSheetSafe(grade + '학년_선수명단'), rows = sheet.getDataRange().getValues();
  for (var i = rows.length - 1; i >= 1; i--) {
    if (normalizeClass_(rows[i][1]) === cls && String(rows[i][4]).indexOf(sp) !== -1) sheet.deleteRow(i + 1);
  }
  rosterData.forEach(function(p) { sheet.appendRow([String(grade),cls,p.num,p.name,sp]); });
  return {success:true,message:grade + '학년 ' + cls + '반 명단이 기존 선수명단 탭에 저장되었습니다.'};
}

// 같은 조에 같은 날짜 일정이 이미 있어도 날짜를 바꿀 수 있습니다. (대진으로 경기를 구분)
function updateMatchDate(grade, rowIdx, newDate) {
  var sheet = getSheetSafe(grade + '학년_경기일정');
  validateRow_(sheet, rowIdx);
  var key = requireDate_(newDate), schedules = sheet.getDataRange().getValues(), original = schedules[Number(rowIdx) - 1];
  var group = normalizeGroup_(original[0]), oldKey = dateKey_(original[1]);
  var resultSheet = getSheetSafe(grade + '학년_경기결과'), results = resultSheet.getDataRange().getValues();
  var updates = [];
  sports_(grade).forEach(function(sp, j) {
    var teams = teamsOrNull_(original[j + 2]);
    if (!teams) return;
    var idx = resultIndex_(results, grade, group, oldKey, sp, teams[0], teams[1]);
    if (idx >= 0) {
      var conflict = resultIndex_(results, grade, group, key, sp, teams[0], teams[1]);
      if (conflict >= 0 && conflict !== idx) throw new Error('새 날짜에 같은 대진(' + original[j + 2] + ')의 경기결과가 이미 있습니다.');
      updates.push(idx + 1);
    }
  });
  sheet.getRange(Number(rowIdx), 2).setValue(key);
  updates.forEach(function(row) { resultSheet.getRange(row, 2).setValue(key); });
  return {success:true,message:'경기 날짜를 수정했습니다. 해당 기존 경기결과의 날짜도 함께 변경했습니다.'};
}

function deleteScheduleRow(grade, rowIdx) {
  var sheet = getSheetSafe(grade + '학년_경기일정');
  validateRow_(sheet, rowIdx);
  var row = sheet.getDataRange().getValues()[Number(rowIdx) - 1], results = resultRows_(grade);
  if (sports_(grade).some(function(sp, j) {
    var teams = teamsOrNull_(row[j + 2]);
    if (!teams) return false;
    var idx = resultIndex_(results, grade, row[0], row[1], sp, teams[0], teams[1]);
    return idx >= 0 && results[idx].slice(5,10).some(function(v) { return v !== '' && v != null; });
  })) throw new Error('경기 기록이 있는 일정은 삭제할 수 없습니다. 필요하면 해당 경기의 전체 기록 삭제를 먼저 실행하세요.');
  sheet.deleteRow(Number(rowIdx));
  return {success:true,message:'일정을 삭제했습니다.'};
}

function jsonResponse_(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}

function requireTeacher_(password) {
  var expected = PropertiesService.getScriptProperties().getProperty('TEACHER_PASSWORD');
  if (!expected) throw new Error('Apps Script의 스크립트 속성에 TEACHER_PASSWORD를 먼저 설정해 주세요.');
  if (typeof password !== 'string' || password !== expected) throw new Error('교사 비밀번호가 올바르지 않습니다.');
}

function validateGrade_(grade) {
  if (String(grade) !== '2' && String(grade) !== '3') throw new Error('학년은 2 또는 3이어야 합니다.');
}

function validateRow_(sheet, rowIdx) {
  if (!Number.isInteger(Number(rowIdx)) || Number(rowIdx) < 2 || Number(rowIdx) > sheet.getLastRow()) {
    throw new Error('유효하지 않은 데이터 행입니다. 새로고침 후 다시 시도해 주세요.');
  }
}

function doGet(e) {
  try {
    var p = (e && e.parameter) || {};
    validateGrade_(p.grade);
    var result;
    if (p.action === 'getSchedule') result = getSchedule(p.grade, p.group);
    else if (p.action === 'getStandingsData') result = getStandingsData(p.grade, p.group);
    else if (p.action === 'getRefereeSchedule') result = getRefereeSchedule(p.grade);
    else if (p.action === 'getClassRoster') result = getClassRoster(p.grade, p.classNum);
    else if (p.action === 'getMatchResultDetails') result = getMatchResultDetails(p.grade, p.group, p.date, p.sport, p.teamA, p.teamB);
    else throw new Error('알 수 없는 GET action입니다.');
    return jsonResponse_(result);
  } catch (error) { return jsonResponse_({ success: false, error: error.message }); }
}

function doPost(e) {
  var lock;
  try {
    if (!e || !e.postData || !e.postData.contents) throw new Error('POST 데이터가 없습니다.');
    var data = JSON.parse(e.postData.contents);
    if (!data || typeof data !== 'object' || Array.isArray(data)) throw new Error('잘못된 요청입니다.');
    requireTeacher_(data.password);
    if (data.action === 'verifyTeacher') return jsonResponse_({ success: true });
    if (data.grade !== undefined) { validateGrade_(data.grade); data.grade = String(data.grade); }
    // 명단 교체 등 여러 행을 변경하는 작업이 서로 겹치지 않도록 보호합니다.
    lock = LockService.getScriptLock();
    if (!lock.tryLock(10000)) throw new Error('다른 저장 작업이 진행 중입니다. 잠시 후 다시 시도해 주세요.');
    var action = data.action;
    var result;
    if (action === 'uploadRefereeScheduleFile') result = uploadRefereeScheduleFile(data.fileData);
    else if (action === 'saveRefereeScheduleRow') result = saveRefereeScheduleRow(data.rowIdx, data.rowData);
    else if (action === 'deleteRefereeScheduleRow') result = deleteRefereeScheduleRow(data.rowIdx);
    else if (action === 'saveClassRoster') result = saveClassRoster(data.grade, data.classNum, data.sport, data.rosterData);
    else if (action === 'saveDetailedMatchResult') result = saveDetailedMatchResult(data.grade, data.matchData);
    else if (action === 'saveMatchAttendance') result = saveMatchAttendance(data.grade, data.matchData);
    else if (action === 'resetMatchResult') result = resetMatchResult(data.grade, data.group, data.date, data.sport, data.teamA, data.teamB);
    else if (action === 'updateMatchDate') result = updateMatchDate(data.grade, data.rowIdx, data.newDate);
    else if (action === 'deleteScheduleRow') result = deleteScheduleRow(data.grade, data.rowIdx);
    else if (action === 'uploadScheduleFile') result = uploadScheduleFile(data.grade, data.group, data.fileData);
    else throw new Error('알 수 없는 POST action입니다.');
    SpreadsheetApp.flush();
    return jsonResponse_(result);
  } catch (error) {
    return jsonResponse_({ success: false, error: error.message });
  } finally { if (lock && lock.hasLock()) lock.releaseLock(); }
}


function getRefereeSchedule(grade) {
  var sheet = getSheetSafe('심판일정');
  var data = sheet.getDataRange().getValues();
  var schedule = [];

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(grade)) {
      var dateStr = data[i][1];
      if (dateStr instanceof Date) {
        dateStr = Utilities.formatDate(dateStr, Session.getScriptTimeZone(), "yyyy-MM-dd");
      }
      schedule.push({
        rowIdx: i + 1, grade: data[i][0], date: dateStr, time: data[i][2],
        sport: data[i][3], match: data[i][4], referee: data[i][5], location: data[i][6], note: data[i][7]
      });
    }
  }
  return schedule;
}


function getStandingsData(grade, group) {
  var data = standingsRows_(grade);
  group = normalizeGroup_(group);

  var sport1 = grade === '2' ? '얼티미트 (남)' : '풋살 (남)';
  var sport2 = grade === '2' ? '빅발리볼 (여)' : '넷볼 (여)';

  var stats = {};
  stats[sport1] = {};
  stats[sport2] = {};
  var totalStats = {};

  function initTeam(team, sp) {
    if(!stats[sp][team]) stats[sp][team] = { played:0, win:0, draw:0, loss:0, gd:0, warnings:0, pts:0, deduction:0 };
    if(!totalStats[team]) totalStats[team] = { played:0, win:0, draw:0, loss:0, gd:0, warnings:0, pts:0, deduction:0 };
  }

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) !== String(group)) continue;

    // 매치 1 (얼티미트 / 풋살)
    if (data[i][5] !== "" && data[i][6] !== "") {
      var match1Str = data[i][2].split('vs');
      if (match1Str.length == 2) {
        var t1A = match1Str[0].trim(), t1B = match1Str[1].trim();
        var s1A = Number(data[i][5]), s1B = Number(data[i][6]);
        var w1A = Number(data[i][7]) || 0, w1B = Number(data[i][8]) || 0;

        initTeam(t1A, sport1); initTeam(t1B, sport1);
        applyMatchResult(stats[sport1], totalStats, t1A, t1B, s1A, s1B, w1A, w1B);
      }
    }

    // 매치 2 (빅발리볼 / 넷볼)
    if (data[i][10] !== "" && data[i][11] !== "") {
      var match2Str = data[i][3].split('vs');
      if (match2Str.length == 2) {
        var t2A = match2Str[0].trim(), t2B = match2Str[1].trim();
        var s2A = Number(data[i][10]), s2B = Number(data[i][11]);
        var w2A = Number(data[i][12]) || 0, w2B = Number(data[i][13]) || 0;

        initTeam(t2A, sport2); initTeam(t2B, sport2);
        applyMatchResult(stats[sport2], totalStats, t2A, t2B, s2A, s2B, w2A, w2B);
      }
    }
  }

  function applyMatchResult(spStats, totStats, teamA, teamB, scoreA, scoreB, warnA, warnB) {
    spStats[teamA].played++; spStats[teamB].played++;
    totStats[teamA].played++; totStats[teamB].played++;

    spStats[teamA].gd += (scoreA - scoreB); spStats[teamB].gd += (scoreB - scoreA);
    totStats[teamA].gd += (scoreA - scoreB); totStats[teamB].gd += (scoreB - scoreA);

    spStats[teamA].warnings += warnA; spStats[teamB].warnings += warnB;
    totStats[teamA].warnings += warnA; totStats[teamB].warnings += warnB;

    if (scoreA > scoreB) {
      spStats[teamA].win++; spStats[teamB].loss++; spStats[teamA].pts+=3;
      totStats[teamA].win++; totStats[teamB].loss++; totStats[teamA].pts+=3;
    } else if (scoreA < scoreB) {
      spStats[teamB].win++; spStats[teamA].loss++; spStats[teamB].pts+=3;
      totStats[teamB].win++; totStats[teamA].loss++; totStats[teamB].pts+=3;
    } else {
      spStats[teamA].draw++; spStats[teamB].draw++; spStats[teamA].pts+=1; spStats[teamB].pts+=1;
      totStats[teamA].draw++; totStats[teamB].draw++; totStats[teamA].pts+=1; totStats[teamB].pts+=1;
    }
  }

  // 경고 감점 처리 및 배열 변환 후 정렬
  function formatAndSort(obj) {
    var arr = Object.keys(obj).map(function(team) {
      var t = obj[team];
      t.team = team;
      t.deduction = Math.floor(t.warnings / 5);
      t.pts -= t.deduction;
      return t;
    });

    arr.sort(function(a, b) {
      if (b.pts !== a.pts) return b.pts - a.pts; // 1. 승점
      if (b.gd !== a.gd) return b.gd - a.gd;    // 2. 골득실
      return a.warnings - b.warnings;           // 3. 경고(적은팀 우선)
    });

    arr.forEach(function(item, idx) { item.rank = idx + 1; });
    return arr;
  }

  return {
    [sport1]: formatAndSort(stats[sport1]),
    [sport2]: formatAndSort(stats[sport2]),
    "종합": formatAndSort(totalStats)
  };
}



function saveRefereeScheduleRow(rowIdx, rowData) {
  var sheet = getSheetSafe('심판일정');
  validateGrade_(rowData.grade);
  if (Number(rowIdx) !== 0) validateRow_(sheet, rowIdx);
  var row = [rowData.grade, rowData.date, rowData.time, rowData.sport, rowData.match, rowData.referee, rowData.location, rowData.note];

  if (rowIdx > 0) {
    sheet.getRange(rowIdx, 1, 1, row.length).setValues([row]);
    return { success: true, message: "심판 일정이 수정되었습니다." };
  } else {
    sheet.appendRow(row);
    return { success: true, message: "새로운 심판 일정이 추가되었습니다." };
  }
}

function deleteRefereeScheduleRow(rowIdx) {
  validateRow_(getSheetSafe('심판일정'), rowIdx);
  if (rowIdx > 0) {
    getSheetSafe('심판일정').deleteRow(rowIdx);
    return { success: true, message: "심판 일정이 삭제되었습니다." };
  }
  throw new Error("유효하지 않은 행입니다.");
}


// 간단한 파일 업로드 모의 함수 (엑셀 파싱은 서버 라이브러리 필요로 인해 기본 형태만 지원)
// 실제 사용시 CSV 텍스트로 변환하여 전송하거나 구글 시트에 직접 붙여넣기를 권장합니다.
function uploadScheduleFile(grade, group, fileData) {
  // Drive API 없이 순수 base64(엑셀)를 파싱하는 것은 불가능에 가깝습니다.
  // 에러를 방지하기 위해 사용자 안내 메시지로 반환합니다.
  return {
    success: false,
    message: "[안내] 엑셀 대진표 자동 업로드 기능은 구글 고급 서비스 권한이 필요합니다.\n\n구글 시트의 [" + grade + "학년_경기일정] 탭을 열고, 엑셀 데이터를 직접 복사(Ctrl+C)하여 붙여넣기(Ctrl+V) 하시는 방법이 가장 빠르고 정확합니다!"
  };
}

function uploadRefereeScheduleFile(fileData) {
  return {
    success: false,
    message: "[안내] 엑셀 업로드 대신 구글 시트의 [심판일정] 탭에 직접 복사/붙여넣기를 이용해주세요!"
  };
}
