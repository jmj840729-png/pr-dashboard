/**
 * 구매요청 대시보드 - 구글 시트 저장 + 알림 (Google Apps Script)
 * ---------------------------------------------------------------
 * 이 코드는 구글 시트의 [확장 프로그램] → [Apps Script]에 붙여넣어 씁니다.
 * - 대시보드에서 보낸 구매요청을 'requests' 시트에 저장합니다.
 * - 새 요청이 들어오면 NOTIFY_EMAIL 로 메일을 보내고, 요청 목록을 엑셀(.xlsx) 파일로 첨부합니다.
 * - TEAMS_WEBHOOK 을 넣으면 팀즈 채널에도 알림 카드를 올립니다. (선택)
 */

// ====================== 설정 (여기만 고치세요) ======================
const NOTIFY_EMAIL = "";      // 알림 받을 메일 주소 (여러 명이면 쉼표로 구분)
const TEAMS_WEBHOOK = "";     // 팀즈 워크플로 웹훅 주소 (선택, 비워 두면 팀즈 알림 안 함)
const DASHBOARD_URL = "";     // 대시보드 주소 (메일에 링크로 넣음, 선택)
// ===================================================================

const SHEET = "requests";
const COLS = ["id", "접수일", "요청팀", "품목코드", "품명", "수량", "입고요청일", "요청자", "기타사항", "상태"];
const KEYS = ["id", "created", "team", "code", "name", "qty", "due", "who", "memo", "status"];
const STATUSES = ["접수", "발주 진행중", "입고완료"];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.appendRow(COLS);
    sh.setFrozenRows(1);
    sh.getRange("D:D").setNumberFormat("@");   // 품목코드는 글자로 (717062.0 → 숫자 변환 방지)
  }
  return sh;
}

function readAll_() {
  const values = sheet_().getDataRange().getValues().slice(1);
  return values.filter(r => r[0] !== "").map(r => {
    const o = {};
    KEYS.forEach((k, i) => o[k] = r[i]);
    o.id = Number(o.id); o.qty = Number(o.qty);
    o.status = Math.max(0, STATUSES.indexOf(o.status));
    o.created = fmtDate_(o.created); o.due = fmtDate_(o.due);
    o.code = String(o.code);
    return o;
  });
}

function fmtDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, "Asia/Seoul", "yyyy-MM-dd");
  return String(v || "");
}

function rowOf_(o) {
  return KEYS.map(k => k === "status" ? STATUSES[o.status || 0] : (o[k] ?? ""));
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// 대시보드가 목록을 읽을 때
function doGet() {
  return json_({ ok: true, items: readAll_() });
}

// 대시보드가 추가 / 수정 / 삭제할 때
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);   // 여러 명이 동시에 넣어도 꼬이지 않게
  try {
    const body = JSON.parse(e.postData.contents);
    const sh = sheet_();
    const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => Number(r[0]));

    if (body.action === "add") {
      const items = Array.isArray(body.items) ? body.items : [body.item];
      items.forEach(o => sh.appendRow(rowOf_(o)));
      SpreadsheetApp.flush();
      try { notify_(items); } catch (err) { console.error("알림 실패: " + err); }  // 알림이 실패해도 저장은 유지
    } else if (body.action === "update") {
      const r = ids.indexOf(Number(body.item.id));
      if (r > 0) sh.getRange(r + 1, 1, 1, KEYS.length).setValues([rowOf_(body.item)]);
    } else if (body.action === "remove") {
      const r = ids.indexOf(Number(body.id));
      if (r > 0) sh.deleteRow(r + 1);
    }
    return json_({ ok: true, items: readAll_() });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// 새 요청 알림: 메일(엑셀 첨부) + 팀즈(선택)
function notify_(items) {
  const when = Utilities.formatDate(new Date(), "Asia/Seoul", "yyyyMMdd_HHmm");
  const lines = items.map(o => `[${o.team}] ${o.name} (${o.code}) ${Number(o.qty).toLocaleString()}개 · 입고요청 ${o.due} · 요청 ${o.who}${o.memo ? " · " + o.memo : ""}`);

  if (NOTIFY_EMAIL) {
    const rows = items.map(o => `<tr><td>${esc_(o.team)}</td><td>${esc_(o.code)}</td><td>${esc_(o.name)}</td><td style="text-align:right">${Number(o.qty).toLocaleString()}</td><td>${esc_(o.due)}</td><td>${esc_(o.who)}</td><td>${esc_(o.memo)}</td></tr>`).join("");
    const html = `<p>구매요청 <b>${items.length}건</b>이 새로 접수됐어요.</p>
      <table border="1" cellpadding="6" style="border-collapse:collapse;font-size:13px">
      <tr style="background:#eef3f6"><th>요청팀</th><th>품목코드</th><th>품명</th><th>수량</th><th>입고요청일</th><th>요청자</th><th>기타사항</th></tr>${rows}</table>
      <p>첨부 엑셀에 전체 요청 목록이 들어 있어요.${DASHBOARD_URL ? ` <a href="${DASHBOARD_URL}">대시보드 열기</a>` : ""}</p>`;
    MailApp.sendEmail({
      to: NOTIFY_EMAIL,
      subject: `[구매요청] ${items.length}건 접수 - ${items[0].team} ${items[0].name}${items.length > 1 ? " 외" : ""}`,
      body: lines.join("\n"),
      htmlBody: html,
      attachments: [exportXlsx_(`구매요청_${when}.xlsx`)]
    });
  }

  if (TEAMS_WEBHOOK) {
    const card = {
      type: "AdaptiveCard", version: "1.4", $schema: "http://adaptivecards.io/schemas/adaptive-card.json",
      body: [{ type: "TextBlock", text: `🛒 구매요청 ${items.length}건 접수`, weight: "Bolder", size: "Medium" }]
        .concat(lines.map(t => ({ type: "TextBlock", text: t, wrap: true, spacing: "Small" }))),
      actions: DASHBOARD_URL ? [{ type: "Action.OpenUrl", title: "대시보드 열기", url: DASHBOARD_URL }] : []
    };
    UrlFetchApp.fetch(TEAMS_WEBHOOK, {
      method: "post", contentType: "application/json", muteHttpExceptions: true,
      payload: JSON.stringify({ type: "message", attachments: [{ contentType: "application/vnd.microsoft.card.adaptive", content: card }] })
    });
  }
}

// 이 구글 시트의 'requests' 시트를 엑셀 파일로 변환
function exportXlsx_(fileName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const gid = sheet_().getSheetId();
  const url = `https://docs.google.com/spreadsheets/d/${ss.getId()}/export?format=xlsx&gid=${gid}`;
  const res = UrlFetchApp.fetch(url, { headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() } });
  return res.getBlob().setName(fileName);
}

// 지우지 마세요: 엑셀 변환에 필요한 '드라이브' 권한을 처음 실행할 때 요청하게 하는 함수예요. (직접 실행할 필요 없음)
function driveScope_() { DriveApp.getRootFolder(); }

function esc_(s) {
  return String(s ?? "").replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
}

// 설정 확인용: Apps Script 편집기에서 이 함수를 골라 [실행]하면 테스트 메일이 갑니다.
function testNotify() {
  notify_([{ team: "자재", code: "TEST-001", name: "테스트 품목", qty: 10, due: fmtDate_(new Date()), who: "테스트", memo: "설정 확인용" }]);
}
