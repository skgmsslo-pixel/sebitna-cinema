/**
 * 세빛나 영화관 · 캠프 인솔 앱 — Google Sheets + Drive 백엔드 (Apps Script)
 * 업데이트 방법 (기존 URL 유지):
 * 1) Apps Script 편집기에 이 코드를 전체 덮어쓰기 후 저장(Ctrl+S)
 * 2) 우측 상단 [배포] → [배포 관리] → 연필(수정) 아이콘 → 버전: [새 버전] → [배포]
 *    (Drive 파일 저장 권한이 추가되어 한 번 더 허용 창이 뜰 수 있습니다.)
 */

const SHEETS = {
  CARS: { name: '차량등록', headers: ['ID', '차량번호', '이름', '등록일시'] },
  BUS: { name: '버스신청', headers: ['ID', '조/교사명', '탑승자명(교사, 학생)', '인원수', '등록일시'] },
  NOTICES: { name: '공지사항', headers: ['ID', '배지', '색상', '제목', '내용', '날짜'] },
  ASSIGN: { name: '버스배정', headers: ['ID', '호차/제목', '출발정보', '배정명단', '공지일'] },
  RECEIPTS: { name: '영수증업로드', headers: ['ID', '조-분반교사명', '총금액', '영수증', '은행-계좌번호', '등록일시'] }
};

function getOrCreateSheet(def) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(def.name);
  if (!sheet) {
    sheet = ss.insertSheet(def.name);
    sheet.appendRow(def.headers);
    sheet.getRange(1, 1, 1, def.headers.length).setFontWeight('bold').setBackground('#f1f5f9');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getOrCreateReceiptFolder() {
  const folderName = '세빛나_영수증_사진';
  const it = DriveApp.getFoldersByName(folderName);
  if (it.hasNext()) return it.next();
  const folder = DriveApp.createFolder(folderName);
  folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return folder;
}

function saveReceiptImage(base64DataUrl, label) {
  if (!base64DataUrl || !base64DataUrl.startsWith('data:image/')) return '';
  const parts = base64DataUrl.split(',');
  const mimeMatch = parts[0].match(/data:(image\/[^;]+);base64/);
  const mime = mimeMatch ? mimeMatch[1] : 'image/jpeg';
  const ext = mime === 'image/png' ? 'png' : 'jpg';
  const bytes = Utilities.base64Decode(parts[1]);
  const safeLabel = String(label || 'receipt').replace(/[^\w가-힣-]/g, '_');
  const fileName = safeLabel + '_' + Date.now() + '.' + ext;
  const blob = Utilities.newBlob(bytes, mime, fileName);
  const folder = getOrCreateReceiptFolder();
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getUrl();
}

function nowString() {
  return Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy.MM.dd HH:mm');
}

function todayString() {
  return Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy.MM.dd');
}

function getAllState() {
  const carRows = getOrCreateSheet(SHEETS.CARS).getDataRange().getValues().slice(1);
  const busRows = getOrCreateSheet(SHEETS.BUS).getDataRange().getValues().slice(1);
  const noticeRows = getOrCreateSheet(SHEETS.NOTICES).getDataRange().getValues().slice(1);
  const assignRows = getOrCreateSheet(SHEETS.ASSIGN).getDataRange().getValues().slice(1);
  const receiptRows = getOrCreateSheet(SHEETS.RECEIPTS).getDataRange().getValues().slice(1);

  const cars = carRows
    .filter((r) => r[0] && r[1])
    .map((r) => ({ id: String(r[0]), plate: String(r[1]), owner: String(r[2] || '') }));

  const busApplications = busRows
    .filter((r) => r[0] && r[1])
    .map((r) => ({
      id: String(r[0]),
      teacher: String(r[1]),
      passengers: String(r[2] || ''),
      count: Math.max(1, parseInt(r[3], 10) || 1)
    }));

  const extraNotices = noticeRows
    .filter((r) => r[0] && r[3])
    .map((r) => ({
      id: String(r[0]),
      pinned: false,
      badge: String(r[1] || '추가 공지'),
      tone: String(r[2] || 'indigo'),
      title: String(r[3]),
      body: String(r[4] || ''),
      date: String(r[5] || '')
    }))
    .reverse();

  const busAssignments = assignRows
    .filter((r) => r[0] && r[1])
    .map((r) => ({
      id: String(r[0]),
      busTitle: String(r[1]),
      departInfo: String(r[2] || ''),
      members: String(r[3] || ''),
      updatedAt: String(r[4] || '')
    }));

  const receipts = receiptRows
    .filter((r) => r[0] && r[1])
    .map((r) => ({
      id: String(r[0]),
      teacher: String(r[1]),
      amount: parseInt(String(r[2] || '0').replace(/[^\d]/g, ''), 10) || 0,
      receiptUrl: String(r[3] || ''),
      account: String(r[4] || ''),
      createdAt: String(r[5] || '')
    }));

  return { cars, busApplications, extraNotices, busAssignments, receipts };
}

function deleteRowById(sheetDef, id) {
  const sheet = getOrCreateSheet(sheetDef);
  const values = sheet.getDataRange().getValues();
  for (let i = values.length - 1; i >= 1; i--) {
    if (String(values[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      return true;
    }
  }
  return false;
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  try {
    return jsonResponse({ ok: true, state: getAllState() });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const body = JSON.parse(e.postData && e.postData.contents ? e.postData.contents : '{}');
    const action = body.action;

    if (action === 'addCar') {
      const plate = String(body.plate || '').trim().replace(/\s+/g, ' ');
      const owner = String(body.owner || '').trim();
      if (!plate || !owner) return jsonResponse({ ok: false, error: '차량번호와 이름을 입력해 주세요.' });

      const sheet = getOrCreateSheet(SHEETS.CARS);
      const existing = sheet.getDataRange().getValues().slice(1);
      const normalized = plate.replace(/\s/g, '');
      if (existing.some((r) => String(r[1] || '').replace(/\s/g, '') === normalized)) {
        return jsonResponse({ ok: false, error: '이미 등록된 차량번호입니다.' });
      }
      const id = 'c-' + Date.now() + '-' + Math.floor(Math.random() * 1000);
      sheet.appendRow([id, plate, owner, nowString()]);
    } else if (action === 'deleteCar') {
      deleteRowById(SHEETS.CARS, body.id);
    } else if (action === 'addBus') {
      const teacher = String(body.teacher || '').trim();
      const passengers = String(body.passengers || '').trim();
      const count = Math.max(1, parseInt(body.count, 10) || 1);
      if (!teacher || !passengers) return jsonResponse({ ok: false, error: '조/교사명과 탑승자명을 입력해 주세요.' });

      const sheet = getOrCreateSheet(SHEETS.BUS);
      const id = 'ba-' + Date.now() + '-' + Math.floor(Math.random() * 1000);
      sheet.appendRow([id, teacher, passengers, count, nowString()]);
    } else if (action === 'deleteBus') {
      deleteRowById(SHEETS.BUS, body.id);
    } else if (action === 'addNotice') {
      const title = String(body.title || '').trim();
      const text = String(body.body || '').trim();
      if (!title || !text) return jsonResponse({ ok: false, error: '제목과 내용을 입력해 주세요.' });

      const sheet = getOrCreateSheet(SHEETS.NOTICES);
      const id = 'n-' + Date.now();
      sheet.appendRow([id, '추가 공지', 'indigo', title, text, todayString()]);
    } else if (action === 'addAssign') {
      const busTitle = String(body.busTitle || '').trim();
      const departInfo = String(body.departInfo || '').trim();
      const members = String(body.members || '').trim();
      if (!busTitle || !departInfo || !members) {
        return jsonResponse({ ok: false, error: '호차, 출발 정보, 명단을 모두 입력해 주세요.' });
      }
      const sheet = getOrCreateSheet(SHEETS.ASSIGN);
      const id = 'as-' + Date.now();
      sheet.appendRow([id, busTitle, departInfo, members, todayString()]);
    } else if (action === 'deleteAssign') {
      deleteRowById(SHEETS.ASSIGN, body.id);
    } else if (action === 'addReceipt') {
      const teacher = String(body.teacher || '').trim();
      const amount = parseInt(String(body.amount || '0').replace(/[^\d]/g, ''), 10) || 0;
      const account = String(body.account || '').trim();
      if (!teacher || !amount || !account) {
        return jsonResponse({ ok: false, error: '조-분반교사명, 총금액, 은행-계좌번호를 모두 입력해 주세요.' });
      }
      let receiptUrl = '';
      if (body.receiptImage) {
        receiptUrl = saveReceiptImage(body.receiptImage, teacher);
      }
      const sheet = getOrCreateSheet(SHEETS.RECEIPTS);
      const id = 'rc-' + Date.now() + '-' + Math.floor(Math.random() * 1000);
      sheet.appendRow([id, teacher, amount, receiptUrl, account, nowString()]);
    } else if (action === 'deleteReceipt') {
      deleteRowById(SHEETS.RECEIPTS, body.id);
    } else {
      return jsonResponse({ ok: false, error: '알 수 없는 요청입니다.' });
    }

    return jsonResponse({ ok: true, state: getAllState() });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
