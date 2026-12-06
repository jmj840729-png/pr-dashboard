/**
 * 구매요청 대시보드 - 구글 시트 저장 + 알림 (Google Apps Script)
 * ---------------------------------------------------------------
 * 이 코드는 구글 시트의 [확장 프로그램] → [Apps Script]에 붙여넣어 씁니다.
 * - 대시보드에서 보낸 구매요청을 'requests' 시트에 저장합니다.
 * - 새 요청이 들어오면 요청 1건마다 ERP 구매입력 양식 엑셀 파일을 만들어 저장합니다.
 *   내 드라이브 "구매요청/발주날짜" 폴더에 "발주날짜_번호_품번.xlsx" (예: 20261206_001_717040.0.xlsx)
 * - NOTIFY_EMAIL 을 넣으면 메일로 알리고, 만든 엑셀 파일을 첨부합니다.
 * - TEAMS_WEBHOOK 을 넣으면 팀즈 채널에도 알림 카드를 올립니다. (선택)
 */

// ====================== 설정 (여기만 고치세요) ======================
const NOTIFY_EMAIL = "";      // 알림 받을 메일 주소 (여러 명이면 쉼표로 구분)
const TEAMS_WEBHOOK = "";     // 팀즈 워크플로 웹훅 주소 (선택, 비워 두면 팀즈 알림 안 함)
const DASHBOARD_URL = "";     // 대시보드 주소 (메일에 링크로 넣음, 선택)
// ERP 구매입력 양식 기본값
const TPL_MANAGER = "";       // 담당자
const TPL_WAREHOUSE = "";     // 입고창고
const TPL_TRADE_TYPE = "";    // 거래유형
const TPL_FX_CURRENCY = "USD"; // 해외 업체 통화
const FOLDER_NAME = "구매요청";   // 이 폴더 안에 날짜별 폴더(예: 20261206)를 만들어 저장
// ===================================================================

const SHEET = "requests";
const COLS = ["id", "접수일", "요청팀", "품목코드", "품명", "수량", "입고요청일", "요청자", "기타사항", "상태", "구매업체", "단가", "환율"];
const KEYS = ["id", "created", "team", "code", "name", "qty", "due", "who", "memo", "status", "sup", "price", "rate"];
const TPL_COLS = ["일자", "순번", "거래처코드", "거래처명", "담당자", "입고창고", "거래유형", "통화", "환율", "프로젝트",
                  "품목코드", "품목명", "규격", "수량", "단가", "외화금액", "공급가액", "부가세", "적요"];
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
    o.code = String(o.code); o.price = Number(o.price) || 0; o.rate = Number(o.rate) || 0; o.sup = String(o.sup || "");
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
      const saved = saveBySupplier_(items);   // 날짜 폴더에 구매입력 엑셀 파일 저장
      try { notify_(items, saved); } catch (err) { console.error("알림 실패: " + err); }  // 알림이 실패해도 저장은 유지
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

// ---------- 구매입력 엑셀 파일 (ERP 업로드용) ----------
const isOverseas_ = n => !!n && (!/[가-힣]/.test(n) || /수입/.test(n));

function folder_() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}
// 날짜 폴더 찾기 (구매요청/20261206, 없으면 새로 만듦)
function dayFolder_(day) {
  const root = folder_(), name = day;
  const it = root.getFoldersByName(name);
  return it.hasNext() ? it.next() : root.createFolder(name);
}
// 오늘 날짜의 다음 번호 (001, 002, ...) - 날짜가 바뀌면 001부터 다시
function nextNo_(day) {
  const props = PropertiesService.getScriptProperties();
  const key = "no_" + day, n = Number(props.getProperty(key) || 0) + 1;
  props.setProperty(key, String(n));
  return ("00" + n).slice(-3);
}
// 파일 이름에 못 쓰는 글자 정리
const safe_ = s => String(s ?? "").replace(/[\\/:*?"<>|]/g, "_").trim();
// 요청 1건 → 양식 1줄
function tplRow_(o, day) {
  const ovs = isOverseas_(o.sup), qty = Number(o.qty) || 0, price = Number(o.price) || 0, rate = ovs ? (Number(o.rate) || 0) : 0;
  const supply = Math.round(qty * price * (ovs ? (rate || 1) : 1));
  const memo = ["구매요청 " + o.team, o.who, "입고요청 " + o.due, o.memo].filter(String).join(" / ");
  return [day, 1, "", o.sup, TPL_MANAGER, TPL_WAREHOUSE, TPL_TRADE_TYPE,
          ovs ? TPL_FX_CURRENCY : "", ovs && rate ? rate : "", "", String(o.code), o.name, "", qty, price || "",
          ovs ? Math.round(qty * price * 100) / 100 : "", price ? supply : "", price ? (ovs ? 0 : Math.round(supply * 0.1)) : "", memo];
}
// 요청 1건마다 엑셀(.xlsx) 파일 1개: 구매요청/발주날짜/발주날짜_번호_품번.xlsx
function saveBySupplier_(items) {
  const day = Utilities.formatDate(new Date(), "Asia/Seoul", "yyyyMMdd");
  return items.map(o => {
    const fileName = `${day}_${nextNo_(day)}_${safe_(o.code)}`;
    // 임시 구글 시트에 양식을 채운 뒤 엑셀로 바꿔 저장하고, 임시 시트는 지움
    const tmp = SpreadsheetApp.create(fileName);
    const sh = tmp.getSheets()[0].setName("구매입력");
    sh.getRange("A:A").setNumberFormat("@"); sh.getRange("K:K").setNumberFormat("@");   // 일자·품목코드는 글자로
    sh.getRange(1, 1, 2, TPL_COLS.length).setValues([TPL_COLS, tplRow_(o, day)]);
    SpreadsheetApp.flush();
    const blob = exportXlsx_(tmp, fileName + ".xlsx");
    DriveApp.getFileById(tmp.getId()).setTrashed(true);
    const file = dayFolder_(day).createFile(blob);
    return { sup: o.sup || "업체미정", name: fileName + ".xlsx", file, blob };
  });
}

// 새 요청 알림: 메일(업체 파일 엑셀 첨부) + 팀즈(선택)
function notify_(items, saved) {
  SpreadsheetApp.flush();
  const lines = items.map(o => `[${o.team}] ${o.sup || "업체미정"} · ${o.name} (${o.code}) ${Number(o.qty).toLocaleString()}개 · 입고요청 ${o.due} · 요청 ${o.who}${o.memo ? " · " + o.memo : ""}`);

  if (NOTIFY_EMAIL) {
    const rows = items.map(o => `<tr><td>${esc_(o.sup)}</td><td>${esc_(o.team)}</td><td>${esc_(o.code)}</td><td>${esc_(o.name)}</td><td style="text-align:right">${Number(o.qty).toLocaleString()}</td><td style="text-align:right">${o.price ? Number(o.price).toLocaleString() : ""}</td><td>${esc_(o.due)}</td><td>${esc_(o.who)}</td></tr>`).join("");
    const html = `<p>구매요청 <b>${items.length}건</b>이 접수돼 ERP 구매입력 양식 파일로 저장됐어요.</p>
      <table border="1" cellpadding="6" style="border-collapse:collapse;font-size:13px">
      <tr style="background:#eef3f6"><th>구매업체</th><th>요청팀</th><th>품목코드</th><th>품명</th><th>수량</th><th>단가</th><th>입고요청일</th><th>요청자</th></tr>${rows}</table>
      <p>드라이브 "${FOLDER_NAME}/${saved[0].name.slice(0, 8)}" 폴더에 저장한 파일 (첨부): ${saved.map(x => `<a href="${x.file.getUrl()}">${esc_(x.name)}</a> (${esc_(x.sup)})`).join(" · ")}
      ${DASHBOARD_URL ? `<br><a href="${DASHBOARD_URL}">대시보드 열기</a>` : ""}</p>`;
    MailApp.sendEmail({
      to: NOTIFY_EMAIL,
      subject: `[구매요청] ${items.length}건 접수 - ${[...new Set(saved.map(x => x.sup))].join(", ")}`,
      body: lines.join("\n"),
      htmlBody: html,
      attachments: saved.map(x => x.blob)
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

// 구글 시트 파일을 엑셀(.xlsx)로 변환
function exportXlsx_(ss, fileName) {
  const url = `https://docs.google.com/spreadsheets/d/${ss.getId()}/export?format=xlsx`;
  const res = UrlFetchApp.fetch(url, { headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() } });
  return res.getBlob().setName(fileName);
}


function esc_(s) {
  return String(s ?? "").replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
}

// 설정 확인용: Apps Script 편집기에서 이 함수를 골라 [실행]하면 테스트 메일이 갑니다.
function testNotify() {
  const items = [{ team: "자재", code: "TEST-001", name: "테스트 품목", qty: 10, due: fmtDate_(new Date()), who: "테스트", memo: "설정 확인용",
                  sup: "테스트업체", price: 1000, rate: 0 }];
  notify_(items, saveBySupplier_(items));
}
