// ★ 교사 편집 모드 비밀번호 ★
var TEACHER_PASSWORD = '여기에_비밀번호';

function doGet(e) {
  // GitHub 화면(https://teachertg.github.io/dhleague/)에서 오는 데이터 요청
  if (e && e.parameter && e.parameter.action) {
    return handleApiRequest_(e.parameter, false);
  }

  // 웹앱 주소 뒤에 ?page=netball 을 붙이면 넷볼 전광판을 띄움
  var page = e.parameter.page;

  if (page === 'netball') {
    return HtmlService.createTemplateFromFile('NetballScoreboard')
      .evaluate()
      .setTitle('2026학년도 2학기 3학년 넷볼 스코어보드 Pro')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  // 기본 주소로 접속하면 기존 리그전 메인 화면을 띄움
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('2026학년도 2학기 2,3학년 스포츠리그')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ★ 같은 날짜 경기 구분용 공통 함수 ★
// 경기를 [조 + 날짜 + 종목 + 두 팀]으로 구분합니다. (팀 순서가 바뀌어도 같은 경기로 인정)
// 팀 이름이 전달되지 않으면 예전처럼 [조 + 날짜 + 종목]만으로 찾습니다.
// 날짜는 항상 '구글시트의 시간대'로 맞춰서 비교 (스크립트 시간대와 달라 하루씩 밀리는 문제 방지)
function tz_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || Session.getScriptTimeZone();
}

function normDate_(value) {
  return value instanceof Date
    ? Utilities.formatDate(value, tz_(), "yyyy-MM-dd")
    : String(value).trim();
}

// ★ 경기ID ★
// 같은 날짜에 같은 종목·같은 팀 경기가 여러 개 있어도 서로 섞이지 않도록
// 경기일정 시트의 각 행에 고유한 '경기ID'를 붙이고, 결과/출전명단도 이 ID로 찾습니다.
// (풋살·얼티미트 경기는 "ID-1", 넷볼·빅발리볼 경기는 "ID-2")
var MATCH_ID_HEADER_ = '경기ID';

// 시트 1행에서 '경기ID' 칸 위치(0부터)를 찾습니다. create가 true면 없을 때 맨 뒤에 만듭니다.
function idCol_(sheet, create) {
  var lastCol = Math.max(sheet.getLastColumn(), 1);
  var header = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  for (var c = 0; c < header.length; c++) {
    if (String(header[c]).trim() === MATCH_ID_HEADER_) return c;
  }
  if (!create) return -1;
  if (lastCol + 1 > sheet.getMaxColumns()) sheet.insertColumnAfter(sheet.getMaxColumns());
  sheet.getRange(1, lastCol + 1).setValue(MATCH_ID_HEADER_);
  return lastCol;
}

function newMatchId_() {
  return Utilities.getUuid().replace(/-/g, '').substring(0, 10);
}

// 경기 행 찾기: 경기ID가 같은 행을 먼저 찾고, 없으면 ID가 비어 있는 예전 기록을 [조+날짜+종목+팀]으로 찾습니다.
function findMatchRow_(data, idc, group, date, sport, teamA, teamB, matchId) {
  var id = String(matchId || '').trim();
  if (id && idc >= 0) {
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][idc] || '').trim() === id) return i;
    }
  }
  for (var j = 1; j < data.length; j++) {
    if (id && idc >= 0 && String(data[j][idc] || '').trim()) continue; // 다른 경기의 기록
    if (isSameMatch_(data[j], group, date, sport, teamA, teamB)) return j;
  }
  return -1;
}

// 기존 행 값을 유지한 채 앞쪽 칸과 경기ID 칸만 바꾼 행을 만듭니다.
function buildRow_(existing, values, idc, matchId) {
  var row = existing ? existing.slice() : [];
  var width = Math.max(row.length, values.length, idc + 1);
  while (row.length < width) row.push('');
  for (var k = 0; k < values.length; k++) row[k] = values[k];
  if (idc >= 0 && matchId) row[idc] = String(matchId).trim();
  return row;
}

function writeRow_(sheet, rowIndex0, row) {
  if (rowIndex0 > -1) {
    sheet.getRange(rowIndex0 + 1, 1, 1, row.length).setValues([row]);
  } else {
    sheet.getRange(sheet.getLastRow() + 1, 1, 1, row.length).setValues([row]);
  }
}

// 경기일정 시트에서 경기ID가 비어 있는 행에 새 ID를 채웁니다.
function ensureScheduleIds_(sheet) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var idc = idCol_(sheet, true);
    var data = sheet.getDataRange().getValues();
    var changed = false;
    var ids = [];
    for (var i = 1; i < data.length; i++) {
      var cur = String(data[i][idc] || '').trim();
      var hasContent = data[i].slice(0, 6).some(function(v) { return String(v).trim() !== ''; });
      if (!cur && hasContent) { cur = newMatchId_(); changed = true; }
      ids.push([cur]);
    }
    if (changed) sheet.getRange(2, idc + 1, ids.length, 1).setValues(ids);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

function isSameMatch_(row, group, date, sport, teamA, teamB) {
  if (String(row[0]).trim() !== String(group).trim()) return false;
  if (normDate_(row[1]) !== String(date).trim()) return false;
  if (String(row[2]).trim() !== String(sport).trim()) return false;
  var x = String(teamA || '').trim();
  var y = String(teamB || '').trim();
  if (!x && !y) return true;
  var a = String(row[3] || '').trim();
  var b = String(row[4] || '').trim();
  return (a === x && b === y) || (a === y && b === x);
}

// 1. 대진표 조회
function getSchedule(grade, groupParam) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(grade + "학년_경기일정");
  if (!sheet) return [];

  var data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];

  var schedIdc = idCol_(sheet, false);
  var missing = data.slice(1).some(function(r) {
    return (schedIdc < 0 || !String(r[schedIdc] || '').trim()) &&
      r.slice(0, 6).some(function(v) { return String(v).trim() !== ''; });
  });
  if (missing) {
    ensureScheduleIds_(sheet);
    schedIdc = idCol_(sheet, false);
    data = sheet.getDataRange().getValues();
  }

  var result = [];
  for (var i = 1; i < data.length; i++) {
    var group = data[i][0] || 'A';
    if (!groupParam || groupParam === 'ALL' || group === groupParam) {
      result.push({
        rowIdx: i + 1,
        matchId: String(data[i][schedIdc] || '').trim(),
        group: group,
        date: data[i][1] ? (data[i][1] instanceof Date ? Utilities.formatDate(data[i][1], tz_(), "yyyy-MM-dd") : String(data[i][1])) : '',
        match1: data[i][2] || '',
        match2: data[i][3] || '',
        location: data[i][4] || '강당',
        note: data[i][5] || ''
      });
    }
  }

  // 경기별 결과(점수) 붙이기: 같은 날짜라도 팀 이름으로 구분
  var resSheet = ss.getSheetByName(grade + "학년_경기결과");
  var resData = resSheet ? resSheet.getDataRange().getValues() : [];
  var resIdc = resSheet ? idCol_(resSheet, false) : -1;
  var s1 = String(grade) === '2' ? '얼티미트' : '풋살';
  var s2 = String(grade) === '2' ? '빅발리볼' : '넷볼';
  result.forEach(function(row) {
    row.matchId1 = row.matchId ? row.matchId + '-1' : '';
    row.matchId2 = row.matchId ? row.matchId + '-2' : '';
    row.result1 = findScore_(resData, resIdc, row.group, row.date, s1, row.match1, row.matchId1);
    row.result2 = findScore_(resData, resIdc, row.group, row.date, s2, row.match2, row.matchId2);
  });
  return result;
}

function findScore_(resData, idc, group, date, sport, matchStr, matchId) {
  var teams = String(matchStr || '').split(/vs/i).map(function(t) { return t.trim(); });
  if (teams.length < 2 || !teams[0] || !teams[1]) return null;
  if (!date && !matchId) return null;
  var i = findMatchRow_(resData, idc, group, date, sport, teams[0], teams[1], matchId);
  if (i < 0 || !hasScore_(resData[i])) return null;
  var swapped = String(resData[i][3]).trim() !== teams[0];
  return {
    scoreA: swapped ? resData[i][6] : resData[i][5],
    scoreB: swapped ? resData[i][5] : resData[i][6]
  };
}

function hasScore_(row) {
  return row[5] !== '' && row[5] !== null && row[6] !== '' && row[6] !== null;
}

// 2. 대진표 날짜 수정 및 삭제
function updateMatchDate(grade, rowIdx, newDate) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(grade + "학년_경기일정");
  if (!sheet) return { success: false, message: "시트를 찾을 수 없습니다." };
  sheet.getRange(rowIdx, 2).setValue(newDate);
  return { success: true, message: "날짜가 성공적으로 수정되었습니다." };
}

function deleteScheduleRow(grade, rowIdx) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(grade + "학년_경기일정");
    sheet.deleteRow(rowIdx);
    return { success: true, message: "선택한 경기 일정 행이 삭제되었습니다." };
  } catch(e) {
    return { success: false, message: "삭제 실패: " + e.toString() };
  }
}

// 3. 대진표 엑셀 업로드
function uploadScheduleFile(grade, targetGroup, base64Data) {
  try {
    var decoded = Utilities.base64Decode(base64Data);
    var blob = Utilities.newBlob(decoded, MimeType.MICROSOFT_EXCEL, 'schedule.xlsx');

    var fileResource = { name: 'temp_schedule', mimeType: MimeType.GOOGLE_SHEETS };
    var convertedFile = Drive.Files.create(fileResource, blob);
    var tempSpreadsheet = SpreadsheetApp.openById(convertedFile.id);
    var sheetData = tempSpreadsheet.getSheets()[0].getDataRange().getValues();

    DriveApp.getFileById(convertedFile.id).setTrashed(true);

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetName = grade + "학년_경기일정";
    var sheet = ss.getSheetByName(sheetName) || ss.insertSheet(sheetName);

    if (sheet.getLastRow() === 0) {
      sheet.appendRow(["조", "일자", grade === '2' ? "얼티미트" : "풋살", grade === '2' ? "빅발리볼" : "넷볼", "장소", "비고"]);
    }

    for (var i = 0; i < sheetData.length; i++) {
      var row = sheetData[i];
      if (row[0] && row[0] !== '일자' && String(row[0]).indexOf('대진표') === -1) {
        var dateStr = row[0] instanceof Date ? Utilities.formatDate(row[0], tz_(), "yyyy-MM-dd") : row[0];
        sheet.appendRow([targetGroup, dateStr, row[1] || '', row[2] || '', row[3] || '강당', row[4] || '']);
      }
    }
    return { success: true, message: grade + "학년 " + targetGroup + "조 대진표가 업로드되었습니다!" };
  } catch(e) {
    return { success: false, message: "대진표 업로드 실패: " + e.toString() };
  }
}

// 4. 선수 명단 조회 및 저장
function getClassRoster(grade, classNum) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(grade + "학년_선수명단");
  if (!sheet) return [];

  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];

  var players = [];
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(grade) && String(data[i][1]) === String(classNum)) {
      players.push({
        grade: data[i][0],
        classNum: data[i][1],
        num: data[i][2],
        name: data[i][3],
        sport: data[i][4]
      });
    }
  }
  return players;
}

function saveClassRoster(grade, classNum, sport, rosterData) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetName = grade + "학년_선수명단";
    var sheet = ss.getSheetByName(sheetName) || ss.insertSheet(sheetName);

    if (sheet.getLastRow() === 0) {
      sheet.appendRow(["학년", "반", "번호", "이름", "종목"]);
    }

    var data = sheet.getDataRange().getValues();
    for (var i = data.length - 1; i >= 1; i--) {
      var isGrade = String(data[i][0]) === String(grade);
      var isClass = String(data[i][1]) === String(classNum);
      var playerSport = String(data[i][4]).replace(/[^가-힣a-zA-Z]/g, '').trim().substring(0, 2);
      var targetSport = String(sport).replace(/[^가-힣a-zA-Z]/g, '').trim().substring(0, 2);

      if (isGrade && isClass && playerSport === targetSport) {
        sheet.deleteRow(i + 1);
      }
    }

    rosterData.forEach(function(player) {
      if (player.name && player.name.trim() !== '') {
        sheet.appendRow([grade, classNum, player.num || '', player.name.trim(), sport]);
      }
    });

    return { success: true, message: grade + "학년 " + classNum + "반 " + sport + " 명단이 저장되었습니다!" };
  } catch(e) {
    return { success: false, message: "명단 저장 실패: " + e.toString() };
  }
}

// 5. 경기 결과 상세 조회 (teamA, teamB를 주면 같은 날짜의 다른 경기와 구분)
function getMatchResultDetails(grade, group, date, sport, teamA, teamB, matchId) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(grade + "학년_경기결과");
  if (!sheet || sheet.getLastRow() === 0) return null;

  var data = sheet.getDataRange().getValues();
  var i = findMatchRow_(data, idCol_(sheet, false), group, date, sport, teamA, teamB, matchId);
  if (i < 0) return null;
  var details = [];
  try { details = data[i][9] ? JSON.parse(data[i][9]) : []; } catch (e) { details = []; }
  return {
    group: data[i][0], date: normDate_(data[i][1]), sport: data[i][2],
    teamA: data[i][3], teamB: data[i][4], scoreA: data[i][5], scoreB: data[i][6],
    teamA_warnings: data[i][7], teamB_warnings: data[i][8],
    playerDetails: details
  };
}

// 출전 체크 전용 시트(학년_출전명단) 저장
function saveMatchAttendance(grade, matchData) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    // 1) 경기 결과 시트에 데이터 동기화
    var resSheet = ss.getSheetByName(grade + "학년_경기결과") || ss.insertSheet(grade + "학년_경기결과");
    if (resSheet.getLastRow() === 0) {
      resSheet.appendRow(["조", "일시", "종목", "A팀", "B팀", "A팀점수", "B팀점수", "A팀경고수", "B팀경고수", "상세선수출석및카드기록"]);
    }

    var matchId = String(matchData.matchId || '').trim();
    var resIdc = idCol_(resSheet, !!matchId);
    var resData = resSheet.getDataRange().getValues();
    // 출전명단만 저장한 경기는 점수를 비워 둬서 순위표에 0:0 무승부로 잡히지 않게 함
    var currentScoreA = '', currentScoreB = '', currentWarnA = '', currentWarnB = '';

    var i = findMatchRow_(resData, resIdc, matchData.group, matchData.date, matchData.sport, matchData.teamA, matchData.teamB, matchId);
    if (i > -1) {
      // 팀 순서가 반대로 저장돼 있으면 점수/경고도 맞춰서 뒤집기
      var swapped = String(resData[i][3]).trim() !== String(matchData.teamA).trim();
      currentScoreA = swapped ? resData[i][6] : resData[i][5];
      currentScoreB = swapped ? resData[i][5] : resData[i][6];
      currentWarnA = swapped ? resData[i][8] : resData[i][7];
      currentWarnB = swapped ? resData[i][7] : resData[i][8];
    }

    var resRowValues = [
      matchData.group, matchData.date, matchData.sport, matchData.teamA, matchData.teamB,
      currentScoreA, currentScoreB, currentWarnA, currentWarnB,
      JSON.stringify(matchData.playerDetails)
    ];
    writeRow_(resSheet, i, buildRow_(i > -1 ? resData[i] : null, resRowValues, resIdc, matchId));

    // 2) 출전 명단 시트
    var attSheetName = grade + "학년_출전명단";
    var attSheet = ss.getSheetByName(attSheetName) || ss.insertSheet(attSheetName);

    if (attSheet.getLastRow() === 0) {
      attSheet.appendRow(["조", "일시", "종목", "A팀(반)", "B팀(반)", "출전 명단"]);
    }

    var teamGroupMap = {};
    var groupKeysOrder = [];

    if (matchData.playerDetails && matchData.playerDetails.length > 0) {
      matchData.playerDetails.forEach(function(p) {
        if (p.isAttended) {
          var groupKey = "[" + p.team + " " + p.subTeam + "]";
          if (!teamGroupMap[groupKey]) {
            teamGroupMap[groupKey] = [];
            groupKeysOrder.push(groupKey);
          }
          var cardTag = p.card === 'yellow' ? ' 🟨경고' : (p.card === 'red' ? ' 🟥퇴장' : '');

          var displayNum = String(p.num || '').replace(/[^0-9]/g, '');
          var displayName = String(p.name || '').trim();

          var playerStr = "";
          if (displayName && displayName !== displayNum && displayName !== displayNum + "번") {
            playerStr = (displayNum ? displayNum + "." : "") + displayName + cardTag;
          } else {
            playerStr = (displayNum ? displayNum + "번" : displayName) + cardTag;
          }

          teamGroupMap[groupKey].push(playerStr);
        }
      });
    }

    var groupSummaries = [];
    groupKeysOrder.forEach(function(key) {
      groupSummaries.push(key + " " + teamGroupMap[key].join(", "));
    });

    var attendedSummary = groupSummaries.length > 0 ? groupSummaries.join(" / ") : "출전 선수 없음";

    var attIdc = idCol_(attSheet, !!matchId);
    var attData = attSheet.getDataRange().getValues();
    var j = findMatchRow_(attData, attIdc, matchData.group, matchData.date, matchData.sport, matchData.teamA, matchData.teamB, matchId);

    var attRowValues = [
      matchData.group,
      matchData.date,
      matchData.sport,
      matchData.teamA,
      matchData.teamB,
      attendedSummary
    ];

    writeRow_(attSheet, j, buildRow_(j > -1 ? attData[j] : null, attRowValues, attIdc, matchId));

    return { success: true, message: "출전 명단이 구글 시트에 성공적으로 입력되었습니다!" };
  } catch(e) {
    return { success: false, message: "출전 기록 저장 실패: " + e.toString() };
  }
}

// 점수 및 경고 점수 저장
function saveDetailedMatchResult(grade, matchData) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(grade + "학년_경기결과") || ss.insertSheet(grade + "학년_경기결과");

    if (sheet.getLastRow() === 0) {
      sheet.appendRow(["조", "일시", "종목", "A팀", "B팀", "A팀점수", "B팀점수", "A팀경고수", "B팀경고수", "상세선수출석및카드기록"]);
    }

    var groupVal = String(matchData.group || 'A').trim();
    var dateVal = matchData.date ? String(matchData.date).trim() : Utilities.formatDate(new Date(), tz_(), "yyyy-MM-dd");
    var sportVal = String(matchData.sport || '넷볼').trim();
    var teamAVal = String(matchData.teamA || '1반').trim();
    var teamBVal = String(matchData.teamB || '2반').trim();

    var matchId = String(matchData.matchId || '').trim();
    var idc = idCol_(sheet, !!matchId);
    var data = sheet.getDataRange().getValues();
    var i = findMatchRow_(data, idc, groupVal, dateVal, sportVal, teamAVal, teamBVal, matchId);
    var currentPlayerDetails = i > -1 ? (data[i][9] || "[]") : "[]";

    var rowValues = [
      groupVal,
      dateVal,
      sportVal,
      teamAVal,
      teamBVal,
      parseInt(matchData.scoreA) || 0,
      parseInt(matchData.scoreB) || 0,
      parseInt(matchData.teamA_warnings) || 0,
      parseInt(matchData.teamB_warnings) || 0,
      matchData.playerDetails ? JSON.stringify(matchData.playerDetails) : currentPlayerDetails
    ];
    writeRow_(sheet, i, buildRow_(i > -1 ? data[i] : null, rowValues, idc, matchId));

    updateStandings(grade);
    return { success: true, message: "경기 결과가 정상 저장되었습니다!" };
  } catch(e) {
    return { success: false, message: "저장 실패: " + e.toString() };
  }
}

function resetMatchResult(grade, group, date, sport, teamA, teamB, matchId) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(grade + "학년_경기결과");
    if (!sheet) return { success: false, message: "기록이 없습니다." };

    var data = sheet.getDataRange().getValues();
    var i = findMatchRow_(data, idCol_(sheet, false), group, date, sport, teamA, teamB, matchId);
    if (i > -1) sheet.deleteRow(i + 1);

    // 출전명단 시트의 같은 경기 기록도 함께 지움
    var attSheet = ss.getSheetByName(grade + "학년_출전명단");
    if (attSheet && attSheet.getLastRow() > 0) {
      var attData = attSheet.getDataRange().getValues();
      var j = findMatchRow_(attData, idCol_(attSheet, false), group, date, sport, teamA, teamB, matchId);
      if (j > -1) attSheet.deleteRow(j + 1);
    }

    updateStandings(grade);
    return { success: true, message: "경기 결과가 리셋되었습니다." };
  } catch(e) {
    return { success: false, message: "리셋 실패: " + e.toString() };
  }
}

// 6. 순위표 자동 계산
function updateStandings(grade) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var resultSheet = ss.getSheetByName(grade + "학년_경기결과");
  if (!resultSheet) return;

  var data = resultSheet.getDataRange().getValues();
  var standings = { 'A': {}, 'B': {} };

  for (var i = 1; i < data.length; i++) {
    var group = String(data[i][0] || 'A').trim().toUpperCase();
    var teamA = String(data[i][3] || '').trim();
    var teamB = String(data[i][4] || '').trim();
    if (!teamA || !teamB) continue;
    if (!hasScore_(data[i])) continue;

    var scoreA = parseInt(data[i][5]) || 0;
    var scoreB = parseInt(data[i][6]) || 0;
    var warnA = parseInt(data[i][7]) || 0;
    var warnB = parseInt(data[i][8]) || 0;

    if (!standings[group]) standings[group] = {};
    if (!standings[group][teamA]) standings[group][teamA] = { played:0, win:0, draw:0, loss:0, gf:0, ga:0, warnings:0, basePts:0 };
    if (!standings[group][teamB]) standings[group][teamB] = { played:0, win:0, draw:0, loss:0, gf:0, ga:0, warnings:0, basePts:0 };

    var st = standings[group];
    st[teamA].played++; st[teamB].played++;
    st[teamA].gf += scoreA; st[teamA].ga += scoreB;
    st[teamB].gf += scoreB; st[teamB].ga += scoreA;
    st[teamA].warnings += warnA; st[teamB].warnings += warnB;

    if (scoreA > scoreB) {
      st[teamA].win++; st[teamA].basePts += 3; st[teamB].loss++;
    } else if (scoreA < scoreB) {
      st[teamB].win++; st[teamB].basePts += 3; st[teamA].loss++;
    } else {
      st[teamA].draw++; st[teamA].basePts += 1;
      st[teamB].draw++; st[teamB].basePts += 1;
    }
  }

  var rankSheet = ss.getSheetByName(grade + "학년_순위표") || ss.insertSheet(grade + "학년_순위표");
  rankSheet.clearContents();
  rankSheet.appendRow(["조", "순위", "팀", "경기수", "승", "무", "패", "득점", "실점", "득실차", "팀경고", "감점", "최종승점"]);

  ['A', 'B'].forEach(function(grp) {
    var grpTeams = standings[grp] || {};
    var sorted = Object.keys(grpTeams).map(function(team) {
      var t = grpTeams[team];
      t.team = team;
      t.gd = t.gf - t.ga;
      t.deduction = Math.floor(t.warnings / 5);
      t.pts = t.basePts - t.deduction;
      return t;
    }).sort(function(a, b) {
      if (b.pts !== a.pts) return b.pts - a.pts;
      if (b.gd !== a.gd) return b.gd - a.gd;
      return b.gf - a.gf;
    });

    sorted.forEach(function(t, idx) {
      rankSheet.appendRow([grp, idx + 1, t.team, t.played, t.win, t.draw, t.loss, t.gf, t.ga, t.gd, t.warnings, t.deduction, t.pts]);
    });
  });
}

function getGroupStandings(grade, groupParam) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(grade + "학년_순위표");
  if (!sheet) return [];
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];

  var result = [];
  for (var i = 1; i < data.length; i++) {
    var grp = data[i][0];
    if (grp === groupParam) {
      result.push({
        group: grp, rank: data[i][1], team: data[i][2], played: data[i][3],
        win: data[i][4], draw: data[i][5], loss: data[i][6],
        gf: data[i][7], ga: data[i][8], gd: data[i][9],
        warnings: data[i][10], deduction: data[i][11], pts: data[i][12]
      });
    }
  }
  return result;
}

// 7. 심판 일정 관리
function getRefereeSchedule(gradeParam) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var refSheet = ss.getSheetByName("심판일정");
  if (!refSheet) return [];

  var refData = refSheet.getDataRange().getValues();
  if (refData.length <= 1) return [];

  var targetGrade = String(gradeParam || '2');

  var schedSheet = ss.getSheetByName(targetGrade + "학년_경기일정");
  var scheduleMap = {};

  if (schedSheet) {
    var schedData = schedSheet.getDataRange().getValues();
    var s1Name = targetGrade === '2' ? '얼티미트' : '풋살';
    var s2Name = targetGrade === '2' ? '빅발리볼' : '넷볼';

    for (var s = 1; s < schedData.length; s++) {
      var grp = String(schedData[s][0] || 'A').trim();
      var dStr = schedData[s][1] ? (schedData[s][1] instanceof Date ? Utilities.formatDate(schedData[s][1], tz_(), "yyyy-MM-dd") : String(schedData[s][1]).trim()) : '';
      var m1 = String(schedData[s][2] || '').trim();
      var m2 = String(schedData[s][3] || '').trim();

      if (dStr) {
        if (m1) scheduleMap[dStr + "_" + s1Name + "_" + grp + "조"] = m1;
        if (m2) scheduleMap[dStr + "_" + s2Name + "_" + grp + "조"] = m2;
      }
    }
  }

  var result = [];

  for (var i = 1; i < refData.length; i++) {
    var rowGrade = String(refData[i][0] || '2');
    if (rowGrade === targetGrade) {
      var dateStr = refData[i][1] ? (refData[i][1] instanceof Date ? Utilities.formatDate(refData[i][1], tz_(), "yyyy-MM-dd") : String(refData[i][1])) : '';
      var sportStr = String(refData[i][3] || '').trim();
      var matchStr = String(refData[i][4] || '').trim();

      var lookupKey = dateStr + "_" + sportStr + "_" + matchStr;
      var actualMatch = scheduleMap[lookupKey] || matchStr;

      var autoLocation = refData[i][6] || '';
      if (!autoLocation || autoLocation === '체육관/운동장') {
        if (sportStr.indexOf('얼티미트') > -1 || sportStr.indexOf('풋살') > -1) {
          autoLocation = '운동장';
        } else if (sportStr.indexOf('빅발리볼') > -1 || sportStr.indexOf('넷볼') > -1) {
          autoLocation = '강당';
        } else {
          autoLocation = '운동장';
        }
      }

      result.push({
        rowIdx: i + 1,
        grade: rowGrade,
        date: dateStr,
        time: refData[i][2] || '',
        sport: sportStr,
        match: actualMatch,
        referee: refData[i][5] || '',
        location: autoLocation,
        note: refData[i][7] || ''
      });
    }
  }

  result.sort(function(a, b) {
    if (a.date !== b.date) {
      return a.date.localeCompare(b.date);
    }
    return a.time.localeCompare(b.time);
  });

  return result;
}

function saveRefereeScheduleRow(rowIdx, rowData) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("심판일정") || ss.insertSheet("심판일정");

    if (sheet.getLastRow() === 0) {
      sheet.appendRow(["학년", "일자", "시간", "종목", "대진", "심판", "장소", "비고"]);
    }

    var rowValues = [
      rowData.grade || '2', rowData.date, rowData.time, rowData.sport, rowData.match,
      rowData.referee, rowData.location, rowData.note
    ];

    if (rowIdx && rowIdx > 0) {
      sheet.getRange(rowIdx, 1, 1, rowValues.length).setValues([rowValues]);
    } else {
      sheet.appendRow(rowValues);
    }

    return { success: true, message: "심판 일정이 저장되었습니다." };
  } catch(e) {
    return { success: false, message: "저장 실패: " + e.toString() };
  }
}

function deleteRefereeScheduleRow(rowIdx) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("심판일정");
    sheet.deleteRow(rowIdx);
    return { success: true, message: "심판 일정 행이 삭제되었습니다." };
  } catch(e) {
    return { success: false, message: "삭제 실패: " + e.toString() };
  }
}

function uploadRefereeScheduleFile(base64Data) {
  try {
    var decoded = Utilities.base64Decode(base64Data);
    var blob = Utilities.newBlob(decoded, MimeType.MICROSOFT_EXCEL, 'referee_schedule.xlsx');

    var fileResource = { name: 'temp_referee_schedule', mimeType: MimeType.GOOGLE_SHEETS };
    var convertedFile = Drive.Files.create(fileResource, blob);
    var tempSpreadsheet = SpreadsheetApp.openById(convertedFile.id);
    var sheetData = tempSpreadsheet.getSheets()[0].getDataRange().getValues();

    DriveApp.getFileById(convertedFile.id).setTrashed(true);

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetName = "심판일정";
    var sheet = ss.getSheetByName(sheetName) || ss.insertSheet(sheetName);

    if (sheet.getLastRow() === 0) {
      sheet.appendRow(["학년", "일자", "시간", "종목", "대진", "심판", "장소", "비고"]);
    }

    var targetGrade = "2";
    if (sheetData[0] && String(sheetData[0][0]).indexOf("3학년") > -1) {
      targetGrade = "3";
    }

    var existingData = sheet.getDataRange().getValues();
    for (var d = existingData.length - 1; d >= 1; d--) {
      if (String(existingData[d][0]) === targetGrade) {
        sheet.deleteRow(d + 1);
      }
    }

    var headerCol2 = "5교시(A조)";
    var headerCol3 = "6교시(B조)";
    var startRow = 2;

    for (var r = 0; r < sheetData.length; r++) {
      var rowStr = sheetData[r].join(" ");
      if (rowStr.indexOf("교시") > -1) {
        headerCol2 = String(sheetData[r][2] || "5교시(A조)").trim();
        headerCol3 = String(sheetData[r][3] || "6교시(B조)").trim();
        startRow = r + 1;
        break;
      }
    }

    var lastDate = "";

    for (var i = startRow; i < sheetData.length; i++) {
      var row = sheetData[i];
      if (!row || row.length < 2) continue;

      var rawDate = row[0];
      if (rawDate !== "" && rawDate !== null && rawDate !== undefined) {
        if (rawDate instanceof Date) {
          lastDate = Utilities.formatDate(rawDate, tz_(), "yyyy-MM-dd");
        } else {
          lastDate = String(rawDate).trim();
        }
      }

      var sport = String(row[1] || "").trim();
      if (!sport || sport === "nan") continue;

      var loc = (sport.indexOf('얼티미트') > -1 || sport.indexOf('풋살') > -1) ? '운동장' : '강당';

      var ref2 = String(row[2] || "").trim();
      if (ref2 !== "" && ref2 !== "nan") {
        var match2 = headerCol2.indexOf('A') > -1 ? 'A조' : (headerCol2.indexOf('B') > -1 ? 'B조' : 'A조');
        sheet.appendRow([targetGrade, lastDate, headerCol2, sport, match2, ref2, loc, ""]);
      }

      var ref3 = String(row[3] || "").trim();
      if (ref3 !== "" && ref3 !== "nan") {
        var match3 = headerCol3.indexOf('B') > -1 ? 'B조' : (headerCol3.indexOf('A') > -1 ? 'A조' : 'B조');
        sheet.appendRow([targetGrade, lastDate, headerCol3, sport, match3, ref3, loc, ""]);
      }
    }

    return { success: true, message: targetGrade + "학년 심판 일정표가 업로드 및 정렬되었습니다!" };
  } catch(e) {
    return { success: false, message: "심판 일정 업로드 실패: " + e.toString() };
  }
}
// 넷볼 스코어보드 전용: 저장된 출전 명단 중복 출전 지원
function getNetballRosterForScoreboard(grade, group, date, teamA, teamB) {
  try {
    var resultData = getMatchResultDetails(grade, group, date, "넷볼", teamA, teamB);
    if (!resultData || !resultData.playerDetails) {
      return { success: false, message: "저장된 출전 명단이 없습니다." };
    }

    var playerDetails = resultData.playerDetails;
    var rosterA = {}, rosterB = {};

    playerDetails.forEach(function(p) {
      if (p.isAttended) {
        var num = parseInt(p.num);
        if (p.team === teamA) {
          if (!rosterA[num]) rosterA[num] = [];
          if (rosterA[num].indexOf(p.subTeam) === -1) rosterA[num].push(p.subTeam);
        } else if (p.team === teamB) {
          if (!rosterB[num]) rosterB[num] = [];
          if (rosterB[num].indexOf(p.subTeam) === -1) rosterB[num].push(p.subTeam);
        }
      }
    });

    return {
      success: true,
      teamA: rosterA,
      teamB: rosterB
    };
  } catch(e) {
    return { success: false, message: "명단 불러오기 실패: " + e.toString() };
  }
}

// 8. ★외부 점수판(Netball Scoreboard Pro) 연동을 위한 doPost 함수★
function doPost(e) {
  try {
    var requestData = JSON.parse(e.postData.contents);

    // GitHub 화면에서 오는 요청 (저장은 교사 비밀번호 필요)
    if (requestData.action && requestData.action !== 'saveScore') {
      return handleApiRequest_(requestData, true);
    }

    if (requestData.action === 'saveScore') {
      // 점수판에서 보낸 데이터를 스프레드시트에 저장하는 기존 함수 호출
      var result = saveDetailedMatchResult(requestData.grade, requestData.matchData);

      return ContentService.createTextOutput(JSON.stringify(result))
        .setMimeType(ContentService.MimeType.JSON);
    }

    return ContentService.createTextOutput(JSON.stringify({success: false, message: "알 수 없는 요청입니다."}))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({success: false, message: "에러 발생: " + error.toString()}))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ============================================================
// ★ GitHub 화면(https://teachertg.github.io/dhleague/) 연동용 API ★
// 교사 비밀번호는 맨 위 TEACHER_PASSWORD 값을 사용합니다.
// (GitHub에 올라가는 이 파일에는 실제 비밀번호를 적지 않습니다)
// ============================================================
var API_ROUTES_ = {
  // 요청 이름: [교사 비밀번호 필요 여부, 실행할 함수]
  getSchedule:               [false, function(p) { return getSchedule(p.grade, p.group); }],
  getStandingsData:          [false, function(p) { return getStandingsData(p.grade, p.group); }],
  getRefereeSchedule:        [false, function(p) { return getRefereeSchedule(p.grade); }],
  getClassRoster:            [false, function(p) { return getClassRoster(p.grade, p.classNum); }],
  getMatchResultDetails:     [false, function(p) { return getMatchResultDetails(p.grade, p.group, p.date, p.sport, p.teamA, p.teamB, p.matchId); }],
  verifyTeacher:             [true,  function(p) { return { success: true, message: "인증되었습니다." }; }],
  uploadRefereeScheduleFile: [true,  function(p) { return uploadRefereeScheduleFile(p.fileData); }],
  saveRefereeScheduleRow:    [true,  function(p) { return saveRefereeScheduleRow(p.rowIdx, p.rowData); }],
  deleteRefereeScheduleRow:  [true,  function(p) { return deleteRefereeScheduleRow(p.rowIdx); }],
  saveClassRoster:           [true,  function(p) { return saveClassRoster(p.grade, p.classNum, p.sport, p.rosterData); }],
  saveDetailedMatchResult:   [true,  function(p) { return saveDetailedMatchResult(p.grade, p.matchData); }],
  saveMatchAttendance:       [true,  function(p) { return saveMatchAttendance(p.grade, p.matchData); }],
  resetMatchResult:          [true,  function(p) { return resetMatchResult(p.grade, p.group, p.date, p.sport, p.teamA, p.teamB, p.matchId); }],
  updateMatchDate:           [true,  function(p) { return updateMatchDate(p.grade, p.rowIdx, p.newDate); }],
  deleteScheduleRow:         [true,  function(p) { return deleteScheduleRow(p.grade, p.rowIdx); }],
  uploadScheduleFile:        [true,  function(p) { return uploadScheduleFile(p.grade, p.group, p.fileData); }],
  importAllData:             [true,  function(p) { return importAllData(p.payload); }]
};

function handleApiRequest_(params, isPost) {
  var result;
  try {
    var route = API_ROUTES_[params.action];
    if (!route) throw new Error("지원하지 않는 요청입니다: " + params.action);
    var lock = null;
    if (route[0]) {
      if (!isPost) throw new Error("잘못된 요청 방식입니다.");
      var saved = PropertiesService.getScriptProperties().getProperty('TEACHER_PASSWORD') || TEACHER_PASSWORD;
      if (!saved || saved === '여기에_비밀번호') throw new Error("Code.gs 맨 위 TEACHER_PASSWORD에 교사 비밀번호를 먼저 적어 주세요.");
      if (String(params.password || '') !== String(saved)) throw new Error("교사 비밀번호가 올바르지 않습니다.");
      lock = LockService.getScriptLock();
      lock.waitLock(30000);
    }
    try { result = route[1](params); }
    finally { if (lock) lock.releaseLock(); }
  } catch (err) {
    result = { success: false, error: err.message || String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(result === undefined ? null : result))
    .setMimeType(ContentService.MimeType.JSON);
}

// 순위표: 조별로 { 종목명: [순위...], '종합': [순위...] } 형태로 계산
function getStandingsData(grade, group) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(grade + "학년_경기결과");
  if (!sheet) return {};
  var data = sheet.getDataRange().getValues();
  var targetGroup = String(group || 'A').trim().toUpperCase();
  var sportOrder = String(grade) === '2' ? ['얼티미트', '빅발리볼'] : ['풋살', '넷볼'];
  var bySport = {};
  var total = {};

  function add(table, team, gf, ga, warn) {
    if (!table[team]) table[team] = { team: team, played: 0, win: 0, draw: 0, loss: 0, gf: 0, ga: 0, warnings: 0, basePts: 0 };
    var t = table[team];
    t.played++; t.gf += gf; t.ga += ga; t.warnings += warn;
    if (gf > ga) { t.win++; t.basePts += 3; }
    else if (gf < ga) { t.loss++; }
    else { t.draw++; t.basePts += 1; }
  }

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0] || 'A').trim().toUpperCase() !== targetGroup) continue;
    var sport = String(data[i][2] || '').trim();
    var teamA = String(data[i][3] || '').trim();
    var teamB = String(data[i][4] || '').trim();
    if (!sport || !teamA || !teamB || !hasScore_(data[i])) continue;
    var sA = parseInt(data[i][5]) || 0, sB = parseInt(data[i][6]) || 0;
    var wA = parseInt(data[i][7]) || 0, wB = parseInt(data[i][8]) || 0;
    if (!bySport[sport]) bySport[sport] = {};
    add(bySport[sport], teamA, sA, sB, wA);
    add(bySport[sport], teamB, sB, sA, wB);
    add(total, teamA, sA, sB, wA);
    add(total, teamB, sB, sA, wB);
  }

  function rank(table) {
    return Object.keys(table).map(function(k) {
      var t = table[k];
      t.gd = t.gf - t.ga;
      t.deduction = Math.floor(t.warnings / 5);
      t.pts = t.basePts - t.deduction;
      return t;
    }).sort(function(a, b) {
      if (b.pts !== a.pts) return b.pts - a.pts;
      if (b.gd !== a.gd) return b.gd - a.gd;
      return b.gf - a.gf;
    }).map(function(t, idx) { t.rank = idx + 1; return t; });
  }

  var out = {};
  var sports = sportOrder.filter(function(s) { return bySport[s]; })
    .concat(Object.keys(bySport).filter(function(s) { return sportOrder.indexOf(s) === -1; }));
  sports.forEach(function(s) { out[s] = rank(bySport[s]); });
  if (sports.length > 0) out['종합'] = rank(total);
  return out;
}

// ============================================================
// ★ 예전 서버 데이터 한 번에 옮기기 (migrate.html 에서 호출) ★
// 일정·결과·출전명단·선수명단·심판일정 시트를 받은 데이터로 새로 채웁니다.
// ============================================================
function attendanceSummary_(playerDetails) {
  var map = {}, order = [];
  (playerDetails || []).forEach(function(p) {
    if (!p.isAttended) return;
    var key = "[" + p.team + " " + p.subTeam + "]";
    if (!map[key]) { map[key] = []; order.push(key); }
    var cardTag = p.card === 'yellow' ? ' 🟨경고' : (p.card === 'red' ? ' 🟥퇴장' : '');
    var num = String(p.num || '').replace(/[^0-9]/g, '');
    var name = String(p.name || '').trim();
    var str = (name && name !== num && name !== num + "번")
      ? (num ? num + "." : "") + name + cardTag
      : (num ? num + "번" : name) + cardTag;
    map[key].push(str);
  });
  var parts = order.map(function(k) { return k + " " + map[k].join(", "); });
  return parts.length > 0 ? parts.join(" / ") : "출전 선수 없음";
}

function writeSheet_(name, header, rows) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(name) || ss.insertSheet(name);
  sheet.clearContents();
  var all = [header].concat(rows.map(function(r) {
    var out = r.slice(0, header.length);
    while (out.length < header.length) out.push('');
    return out.map(function(v) { return v === null || v === undefined ? '' : v; });
  }));
  sheet.getRange(1, 1, all.length, header.length).setValues(all);
}

function importAllData(payload) {
  if (typeof payload === 'string') payload = JSON.parse(payload);
  if (!payload) return { success: false, message: "옮길 데이터가 없습니다." };
  var counts = [];
  ['2', '3'].forEach(function(g) {
    var s1 = g === '2' ? '얼티미트' : '풋살';
    var s2 = g === '2' ? '빅발리볼' : '넷볼';
    var sched = (payload.schedules && payload.schedules[g]) || [];
    writeSheet_(g + "학년_경기일정", ["조", "일자", s1, s2, "장소", "비고"],
      sched.map(function(r) { return [r.group, r.date, r.match1, r.match2, r.location, r.note]; }));

    var results = (payload.results && payload.results[g]) || [];
    writeSheet_(g + "학년_경기결과", ["조", "일시", "종목", "A팀", "B팀", "A팀점수", "B팀점수", "A팀경고수", "B팀경고수", "상세선수출석및카드기록"],
      results.map(function(r) {
        return [r.group, r.date, r.sport, r.teamA, r.teamB, r.scoreA, r.scoreB, r.teamA_warnings, r.teamB_warnings,
          JSON.stringify(r.playerDetails || [])];
      }));
    writeSheet_(g + "학년_출전명단", ["조", "일시", "종목", "A팀(반)", "B팀(반)", "출전 명단"],
      results.filter(function(r) { return r.playerDetails && r.playerDetails.length; }).map(function(r) {
        return [r.group, r.date, r.sport, r.teamA, r.teamB, attendanceSummary_(r.playerDetails)];
      }));

    var roster = (payload.rosters && payload.rosters[g]) || [];
    writeSheet_(g + "학년_선수명단", ["학년", "반", "번호", "이름", "종목"],
      roster.map(function(r) { return [g, r.classNum, r.num, r.name, r.sport]; }));

    updateStandings(g);
    counts.push(g + "학년: 일정 " + sched.length + "개, 결과 " + results.length + "개, 선수 " + roster.length + "명");
  });
  var referee = payload.referee || [];
  writeSheet_("심판일정", ["학년", "일자", "시간", "종목", "대진", "심판", "장소", "비고"],
    referee.map(function(r) { return [r.grade, r.date, r.time, r.sport, r.match, r.referee, r.location, r.note]; }));
  counts.push("심판 일정 " + referee.length + "개");
  return { success: true, message: "데이터 옮기기 완료!\n" + counts.join("\n") };
}
