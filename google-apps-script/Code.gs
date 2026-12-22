/**
 * =====================================================================
 * 실시간 피드백 톡! (Interactive WordCloud Studio) - 교사별 구글 시트 연동 API
 * Crafted by LJY Studio (배포용 오픈 에디션 v3.0)
 * =====================================================================
 * [3분 연동 방법]
 * 1. 내 구글 드라이브에서 새 Google 스프레드시트를 만듭니다.
 * 2. 상단 메뉴 [확장 프로그램] -> [Apps Script]를 클릭합니다.
 * 3. 기존 코드를 모두 지우고 이 파일의 내용을 그대로 붙여넣은 뒤 저장(Ctrl+S)합니다.
 * 4. 오른쪽 위 [배포] -> [새 배포] -> 유형: [웹 앱] 선택
 *    - 다음 사용자 권한으로 실행: 나
 *    - 액세스 권한이 있는 사용자: 모든 사용자
 * 5. 생성된 웹 앱 URL(.../exec)을 복사해 웹앱의 [선생님 관리자 모드 > 구글 시트 연동]에 붙여넣으면 완료!
 * =====================================================================
 */

var SHEET_NAME = "피드백데이터";

function getFeedbackSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(["타임스탬프", "주제", "반", "학번", "이름", "단어"]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getDefaultSettings_() {
  return {
    requireClass: true,
    requireStudentId: true,
    requireName: true,
    showNamesInResult: true
  };
}

function getAppSettings_() {
  var defaults = getDefaultSettings_();
  try {
    var raw = PropertiesService.getScriptProperties().getProperty("app_settings");
    if (!raw) return defaults;
    var parsed = JSON.parse(raw);
    return {
      requireClass: parsed.requireClass !== undefined ? !!parsed.requireClass : defaults.requireClass,
      requireStudentId: parsed.requireStudentId !== undefined ? !!parsed.requireStudentId : defaults.requireStudentId,
      requireName: parsed.requireName !== undefined ? !!parsed.requireName : defaults.requireName,
      showNamesInResult: parsed.showNamesInResult !== undefined ? !!parsed.showNamesInResult : defaults.showNamesInResult
    };
  } catch (e) {
    return defaults;
  }
}

function getTopic_() {
  var topic = PropertiesService.getScriptProperties().getProperty("current_topic");
  return topic ? topic : "오늘 수업에서 가장 기억에 남는 키워드는?";
}

function getAdminPassword_() {
  var pwd = PropertiesService.getScriptProperties().getProperty("admin_password");
  return pwd ? pwd : "1234";
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getStatistics_(targetTopic, targetClass) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  var activeTopic = getTopic_();
  var topicToQuery = targetTopic || activeTopic;
  var classToQuery = targetClass || "all";

  var result = {
    totalCount: 0,
    words: {},
    rawList: [],
    availableClasses: [],
    pastTopics: [],
    settings: getAppSettings_(),
    currentTopic: activeTopic
  };

  if (!sheet || sheet.getLastRow() < 2) {
    return result;
  }

  var lastRow = sheet.getLastRow();
  var data = sheet.getRange(2, 2, lastRow - 1, 5).getValues();
  var uniqueClasses = {};
  var uniqueTopics = {};

  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    var rowIndex = i + 2;
    var rowTopic = String(row[0] || "").trim();
    var classNum = String(row[1] || "").trim();
    var studentId = String(row[2] || "").trim();
    var name = String(row[3] || "").trim();
    var word = String(row[4] || "").trim();

    if (rowTopic) uniqueTopics[rowTopic] = true;
    if (rowTopic === topicToQuery && classNum) uniqueClasses[classNum] = true;

    if (rowTopic === topicToQuery && (classToQuery === "all" || classNum === classToQuery)) {
      if (word) {
        result.words[word] = (result.words[word] || 0) + 1;
        result.rawList.push({
          rowIndex: rowIndex,
          classNum: classNum,
          studentId: studentId,
          name: name,
          word: word
        });
      }
    }
  }

  result.totalCount = result.rawList.length;
  result.availableClasses = Object.keys(uniqueClasses).sort(function(a, b) {
    return a.localeCompare(b, "ko", { numeric: true });
  });
  result.pastTopics = Object.keys(uniqueTopics);

  result.rawList.sort(function(a, b) {
    var aId = a.studentId || "";
    var bId = b.studentId || "";
    if (!aId && !bId) return b.rowIndex - a.rowIndex;
    return aId.localeCompare(bId, "ko", { numeric: true });
  });

  return result;
}

// GET 요청 처리: 초기화(init), 통계 조회(stats), 연결 테스트(ping)
function doGet(e) {
  try {
    var params = (e && e.parameter) ? e.parameter : {};
    var action = params.action || "ping";

    if (action === "ping") {
      return jsonOut_({
        ok: true,
        service: "WordCloud Studio API (LJY)",
        version: "3.0",
        topic: getTopic_(),
        settings: getAppSettings_()
      });
    }

    if (action === "init") {
      return jsonOut_({
        ok: true,
        data: {
          topic: getTopic_(),
          settings: getAppSettings_()
        }
      });
    }

    if (action === "stats") {
      var stats = getStatistics_(params.topic, params.classNum);
      return jsonOut_({ ok: true, data: stats });
    }

    return jsonOut_({ ok: false, error: "알 수 없는 요청입니다: " + action });
  } catch (err) {
    return jsonOut_({ ok: false, error: err.message });
  }
}

// POST 요청 처리: 학생 제출 및 관리자 기능 (Content-Type: text/plain 으로 CORS 프리플라이트 없이 동작)
function doPost(e) {
  try {
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    var body = JSON.parse(raw);
    var action = body.action || "";

    // 1) 학생 응답 제출 (비밀번호 불필요)
    if (action === "submit") {
      var cleanWord = String(body.word || "").trim();
      if (!cleanWord) return jsonOut_({ ok: false, error: "키워드를 입력해주세요." });
      var sheet = getFeedbackSheet_();
      sheet.appendRow([
        new Date(),
        String(body.topic || getTopic_()).trim(),
        String(body.classNum || "").trim(),
        String(body.studentId || "").trim(),
        String(body.name || "").trim(),
        cleanWord
      ]);
      return jsonOut_({ ok: true, message: "제출 완료" });
    }

    // 2) 관리자 비밀번호 확인
    if (action === "verifyAdmin") {
      var valid = String(body.password || "") === getAdminPassword_();
      return jsonOut_({ ok: valid, error: valid ? "" : "비밀번호가 올바르지 않습니다." });
    }

    // 이하 관리자 전용 작업: 서버 측 비밀번호 검증
    if (String(body.password || "") !== getAdminPassword_()) {
      return jsonOut_({ ok: false, error: "관리자 인증에 실패했습니다." });
    }

    if (action === "setTopic") {
      var cleanTopic = String(body.topic || "").trim();
      if (!cleanTopic) return jsonOut_({ ok: false, error: "주제를 입력해주세요." });
      PropertiesService.getScriptProperties().setProperty("current_topic", cleanTopic);
      return jsonOut_({ ok: true, message: "주제가 업데이트되었습니다!", topic: cleanTopic });
    }

    if (action === "saveSettings") {
      var s = body.settings || {};
      var safe = {
        requireClass: !!s.requireClass,
        requireStudentId: !!s.requireStudentId,
        requireName: !!s.requireName,
        showNamesInResult: !!s.showNamesInResult
      };
      PropertiesService.getScriptProperties().setProperty("app_settings", JSON.stringify(safe));
      return jsonOut_({ ok: true, data: safe });
    }

    if (action === "changePassword") {
      var nextPwd = String(body.newPassword || "").trim();
      if (nextPwd.length < 4) {
        return jsonOut_({ ok: false, error: "새 비밀번호는 4자 이상으로 설정해주세요." });
      }
      PropertiesService.getScriptProperties().setProperty("admin_password", nextPwd);
      return jsonOut_({ ok: true, message: "관리자 비밀번호가 변경되었습니다!" });
    }

    if (action === "deleteRow") {
      var delSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
      if (!delSheet) return jsonOut_({ ok: false, error: "시트를 찾을 수 없습니다." });
      var idx = Number(body.rowIndex);
      if (isNaN(idx) || idx < 2 || idx > delSheet.getLastRow()) {
        return jsonOut_({ ok: false, error: "삭제할 행을 찾을 수 없습니다." });
      }
      var cellWord = String(delSheet.getRange(idx, 6).getValue() || "").trim();
      if (body.expectedWord && cellWord !== String(body.expectedWord).trim()) {
        return jsonOut_({ ok: false, error: "데이터가 변경되었습니다. 새로고침 후 다시 시도해주세요." });
      }
      delSheet.deleteRow(idx);
      return jsonOut_({ ok: true, message: "응답이 삭제되었습니다." });
    }

    if (action === "clearAll") {
      var clrSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
      if (clrSheet && clrSheet.getLastRow() > 1) {
        clrSheet.deleteRows(2, clrSheet.getLastRow() - 1);
      }
      return jsonOut_({ ok: true, message: "모든 데이터가 깔끔하게 초기화되었습니다!" });
    }

    if (action === "bulkSubmit") {
      var words = Array.isArray(body.words) ? body.words : [];
      var targetTopic = String(body.topic || getTopic_()).trim();
      var targetClass = String(body.classNum || "").trim();
      var bulkSheet = getFeedbackSheet_();
      var rowsToAdd = [];
      var now = new Date();
      for (var bi = 0; bi < words.length; bi++) {
        var bw = String(words[bi] || "").trim();
        if (bw) rowsToAdd.push([now, targetTopic, targetClass, "", "", bw]);
      }
      if (rowsToAdd.length > 0) {
        bulkSheet.getRange(bulkSheet.getLastRow() + 1, 1, rowsToAdd.length, 6).setValues(rowsToAdd);
      }
      return jsonOut_({ ok: true, count: rowsToAdd.length, message: rowsToAdd.length + "개 키워드가 시트에 추가되었습니다!" });
    }

    return jsonOut_({ ok: false, error: "알 수 없는 요청입니다: " + action });
  } catch (err) {
    return jsonOut_({ ok: false, error: err.message });
  }
}
