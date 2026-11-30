/**
 * 잠시 살아도 잘 살도록 · 드림이룸 페스타 — '나만의 아지트 지도' 백엔드
 * (구글 시트 + Apps Script 웹 앱)
 *
 * ▣ 쓰는 법
 *  1) 구글 시트 → [확장 프로그램] → [Apps Script] → 기존 코드 전부 지우고 이 파일 전체를 붙여넣기 → 저장(Ctrl+S)
 *  2) [배포] → [배포 관리] → 배포 옆 ✏️(수정) → 버전 '새 버전' → [배포]
 *     · 이렇게 하면 사이트에 넣어 둔 웹 앱 주소(/exec)가 그대로 유지됩니다.
 *     · [새 배포]로 만들면 주소가 새로 생기니, 그때는 그 새 주소를 알려주세요(사이트에 반영).
 *  3) 처음 실행할 때 권한 승인 창이 뜨면 [고급] → [(프로젝트명)(안전하지 않음)으로 이동] → [허용]
 *     (구글 드라이브 권한도 함께 승인해야 사진 저장이 됩니다)
 *  4) 에디터 위 함수 선택에서 `migrateSheetCategories` 를 골라 [실행] 한 번
 *     → 기존 행의 `reason` 안에 붙어 있던 [분류] 태그를 떼어 `category` 열로 옮기고,
 *        구 분류 이름(맛집·카페, 산책·자연, 책·문화·몰입, 취미·놀거리, 나만의 아지트)을
 *        새 5개 분류(식사·카페 / 산책·휴식 / 공부·작업 / 운동·건강 / 숨은 아지트)로 바꿉니다.
 *     · 여러 번 실행해도 안전합니다(이미 정리된 행은 그대로).
 *  5) 사진이 안 올라갈 때는 함수 선택에서 `testPhotoSave` 를 골라 [실행] → 아래 [실행 로그]에
 *     성공 주소 또는 실패 사유가 남습니다(권한·용량 문제를 바로 알 수 있습니다).
 *  6) 철새 스티커 좋아요(공감)는 이 파일을 한 번 붙여넣고 [배포]만 하면 됩니다.
 *     시트에 `likes` 열이 없으면 첫 요청 때 마지막 열에 자동으로 만들어지므로,
 *     직접 열을 만들지 않아도 됩니다. (기존 행의 값은 비어 있고 0으로 읽힙니다)
 *
 * ▣ 시트 열
 *  id | region | area | placeName | reason | nick | lat | lng | createdAt | category | imageUrl | likes
 *  - category : 둥지 = 새 5대 분류 이름, 철새 한마디 = `철새 한마디 (B5)` 형태(숫자는 철새 그림 번호)
 *  - reason   : 분류 태그를 뗀 순수 추천 이유 / 순수 댓글 본문
 *  - likes    : 이 둥지에 붙은 철새 스티커 수 (숫자, 없으면 0). 사이트의 스티커 버튼이 값을 올리고 내립니다.
 *  - 열 순서는 1행 헤더 이름을 기준으로 맞추므로, 중간에 열을 추가해도 밀리지 않습니다.
 *  - 예전처럼 reason 에 `[분류] 본문` 이 통째로 들어 있는 행도 사이트에서 그대로 읽힙니다.
 *  - 이 웹 앱은 새 글 추가와 철새 스티커(좋아요 ±1)만 받습니다. 외부 요청으로 시트 행을
 *    지울 수 없도록 삭제 기능은 빼 두었으니, 행 정리는 시트에서 직접 해 주세요.
 */

const SHEET_NAME = '시트1';                 // 시트 탭 이름 (없으면 첫 번째 시트)
const PHOTO_FOLDER_NAME = 'staywell-popup-photos';
const BASE_HEADERS = ['id', 'region', 'area', 'placeName', 'reason', 'nick', 'lat', 'lng', 'createdAt'];
const CAT_HEADER = 'category';
const PHOTO_HEADER = 'imageUrl';
const LIKES_HEADER = 'likes';
const COMMENT_REGION = '__COMMENT__';
const COMMENT_LABEL = '철새 한마디';

// 사이트와 같은 5대 분류 (이 이름 그대로 시트 category 열에 들어갑니다)
const NEW_CATS = ['식사·카페', '산책·휴식', '공부·작업', '운동·건강', '숨은 아지트'];

// 예전 분류 이름 → 새 분류
const LEGACY_CAT_MAP = {
  '맛집·카페': '식사·카페',
  '산책·자연': '산책·휴식',
  '책·문화·몰입': '공부·작업',
  '작업·독서·몰입': '공부·작업',
  '독서·작업': '공부·작업',
  '취미·놀거리': '운동·건강',
  '나만의 아지트': '숨은 아지트'
};

/* ---------------------------------------------------------------- 공통 */

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  const allHeaders = BASE_HEADERS.concat([CAT_HEADER, PHOTO_HEADER, LIKES_HEADER]);

  if (sh.getLastRow() === 0) {
    sh.appendRow(allHeaders);
    return sh;
  }

  const headers = getHeaders(sh);
  if (headers.indexOf('id') === -1) {
    // 첫 줄이 헤더가 아니면 헤더 줄을 새로 넣는다 (기존 데이터는 한 줄 아래로 내려감)
    sh.insertRowBefore(1);
    sh.getRange(1, 1, 1, allHeaders.length).setValues([allHeaders]);
    return sh;
  }

  // 없는 열(category / imageUrl / likes)은 필요할 때 스스로 만들어 둔다 — 손으로 열을 만들 필요 없음
  let cur = headers;
  [CAT_HEADER, PHOTO_HEADER, LIKES_HEADER].forEach(function (h) {
    if (cur.indexOf(h) === -1) {
      sh.getRange(1, cur.length + 1).setValue(h);
      cur = getHeaders(sh);
    }
  });
  return sh;
}

function getHeaders(sh) {
  const lastCol = Math.max(1, sh.getLastColumn());
  return sh.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) { return String(h).trim(); });
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function okOut(extra) {
  const out = { ok: true };
  if (extra) {
    Object.keys(extra).forEach(function (k) { out[k] = extra[k]; });
  }
  return jsonOut(out);
}

/* ---------------------------------------------------------------- 분류 나누기 */

// '[맛집·카페]' 같은 값을 새 5대 분류 이름으로. 모르는 값이면 빈 문자열
function normalizeCategory(v) {
  const s = String(v == null ? '' : v).trim().replace(/^\[/, '').replace(/\]$/, '').trim();
  if (!s) return '';
  const mapped = LEGACY_CAT_MAP[s] || s;
  return NEW_CATS.indexOf(mapped) > -1 ? mapped : '';
}

// reason 한 칸에 담긴 '[분류] 본문' 을 { category, reason } 으로 나눈다 (분류 태그가 없으면 category '')
function splitReason(raw) {
  const s = String(raw == null ? '' : raw);
  const m = s.match(/^\[([^\]]+)\]\s*([\s\S]*)$/);
  if (m) {
    const cat = normalizeCategory(m[1]);
    if (cat) return { category: cat, reason: m[2] };
  }
  return { category: '', reason: s };
}

// 철새 한마디: reason 의 '[B5] 본문' 을 { bird, category, reason } 으로 나눈다
function splitComment(raw, prevCategory) {
  const s = String(raw == null ? '' : raw);
  const m = s.match(/^\[B([1-6])\]\s*([\s\S]*)$/);
  if (m) {
    return { bird: 'B' + m[1], category: COMMENT_LABEL + ' (B' + m[1] + ')', reason: m[2] };
  }
  const bm = String(prevCategory == null ? '' : prevCategory).match(/B([1-6])/);
  if (bm) {
    return { bird: 'B' + bm[1], category: COMMENT_LABEL + ' (B' + bm[1] + ')', reason: s };
  }
  return { bird: '', category: COMMENT_LABEL, reason: s };
}

// 사이트의 decodeComment 와 같은 방식(해시)으로 철새 그림 번호를 정한다 — 이사 이동 없이 보던 그림 유지
function birdFromSeed(seed) {
  const s = String(seed == null ? '' : seed);
  let hash = 0;
  for (let i = 0; i < s.length; i++) hash = (hash * 31 + s.charCodeAt(i)) >>> 0;
  return 'B' + ((hash % 6) + 1);
}

/* ---------------------------------------------------------------- 읽기 */

function doGet(e) {
  const sh = getSheet();
  const headers = getHeaders(sh);
  const lastRow = sh.getLastRow();
  let items = [];

  if (lastRow > 1) {
    const values = sh.getRange(2, 1, lastRow - 1, headers.length).getValues();
    items = values.map(function (row) {
      const obj = {};
      headers.forEach(function (h, i) {
        if (h) obj[h] = row[i];
      });
      return obj;
    }).filter(function (o) {
      // 완전히 빈 줄은 내보내지 않는다
      return String(o.id || '').trim() !== '' || String(o.placeName || '').trim() !== '';
    }).map(function (o) {
      // 철새 한마디는 그림 번호를 bird 로도 함께 내려준다 (분류 열이 비어 있는 예전 행도 복원)
      if (String(o.region || '') === COMMENT_REGION) {
        const c = splitComment(o.reason, o.category);
        o.bird = c.bird || birdFromSeed(o.id || o.createdAt || o.reason);
      }
      // 철새 스티커 수: 항상 숫자로 (비어 있거나 이상한 값이면 0)
      const lv = parseInt(o[LIKES_HEADER], 10);
      o[LIKES_HEADER] = isNaN(lv) || lv < 0 ? 0 : lv;
      return o;
    });
  }

  // likesEnabled: 사이트가 '공감 저장이 되는 서버'인지 알아보는 표시
  return jsonOut({ items: items, likesEnabled: true });
}

/* ---------------------------------------------------------------- 쓰기 */

function doPost(e) {
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');

    if (data.action === 'like' || data.type === 'like') return likeRow(data);

    return addRow(data);
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

/*
 * 철새 스티커 좋아요: 한 행의 likes 를 delta(+1 / -1) 만큼 바꾸고 최신 값을 돌려준다.
 * - 사이트는 같은 장소에 모인 둥지들의 likes 를 더해서 보여주고, 새 스티커는 가장 최근 둥지 행에 붙인다.
 * - 여러 사람이 동시에 눌러도 숫자가 어긋나지 않게 LockService 로 잠그고 더한다.
 * - 0 아래로는 내려가지 않는다.
 */
function likeRow(data) {
  const id = String(data.id == null ? '' : data.id).trim();
  // 외부 요청이 임의의 큰 수(+100, -50 …)로 숫자를 조작하지 못하도록 ±1 로 고정한다
  const delta = Number(data.delta) < 0 ? -1 : 1;
  if (!id) return jsonOut({ ok: false, error: 'id 가 없습니다', likes: 0 });

  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    locked = lock.tryLock(5000);
    const sh = getSheet();
    const headers = getHeaders(sh);
    const iId = headers.indexOf('id');
    const iLikes = headers.indexOf(LIKES_HEADER);
    const lastRow = sh.getLastRow();
    if (iId === -1 || iLikes === -1 || lastRow < 2) {
      return jsonOut({ ok: false, error: 'id 또는 likes 열을 찾지 못했습니다', likes: 0 });
    }

    const ids = sh.getRange(2, iId + 1, lastRow - 1, 1).getValues();
    for (let i = ids.length - 1; i >= 0; i--) {   // 같은 id 는 가장 최근 행부터
      if (String(ids[i][0]).trim() !== id) continue;
      const cell = sh.getRange(i + 2, iLikes + 1);
      let next = (parseInt(cell.getValue(), 10) || 0) + delta;
      if (next < 0) next = 0;
      cell.setValue(next);
      SpreadsheetApp.flush();
      return jsonOut({ ok: true, id: id, likes: next });
    }
    return jsonOut({ ok: false, error: 'id 를 찾지 못했습니다', id: id, likes: 0 });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err), likes: 0 });
  } finally {
    if (locked) lock.releaseLock();
  }
}

function addRow(data) {
  const sh = getSheet();
  const headers = getHeaders(sh);
  const isComment = String(data.region || '') === COMMENT_REGION;

  let category = '';
  let reason = String(data.reason == null ? '' : data.reason);

  if (isComment) {
    const c = splitComment(data.reason, data.category);
    category = c.category;
    reason = c.reason;
    if (!c.bird) {
      // 그림 번호가 없으면 사이트와 같은 방식으로 정해 준다
      const bird = birdFromSeed(data.id || data.createdAt || reason);
      category = COMMENT_LABEL + ' (' + bird + ')';
    }
  } else {
    const given = normalizeCategory(data.category);
    const sp = splitReason(data.reason);
    category = given || sp.category;
    reason = sp.category ? sp.reason : String(data.reason == null ? '' : data.reason);
  }

  const record = {
    id: data.id,
    region: data.region,
    area: data.area,
    placeName: data.placeName,
    reason: reason,
    nick: data.nick,
    lat: data.lat,
    lng: data.lng,
    createdAt: data.createdAt,
    category: category,
    imageUrl: data.imageUrl || ''
  };

  // 사진이 함께 왔으면 드라이브에 저장하고 주소를 남긴다
  let imageError = '';
  if (data.imageData && String(data.imageData).indexOf('data:image/') === 0) {
    try {
      record.imageUrl = savePhotoToDrive(data.imageData, data.id);
    } catch (err) {
      record.imageUrl = '';   // 사진 저장이 실패해도 글은 저장한다
      imageError = String(err && err.message ? err.message : err);
      Logger.log('사진 저장 실패: ' + imageError);
    }
  }

  const row = headers.map(function (h) {
    return record[h] === undefined || record[h] === null ? '' : record[h];
  });
  sh.appendRow(row);

  return okOut({ category: record.category, imageUrl: record.imageUrl, imageError: imageError });
}

/* ---------------------------------------------------------------- 기존 행 일괄 정리 */

/**
 * 시트의 모든 행에서 [분류] 태그를 떼어 category 열로 옮긴다.
 * 구 분류 이름은 새 5대 분류로 바꾸고, 철새 한마디도 `철새 한마디 (B5)` / 순수 본문으로 나눈다.
 * 에디터에서 이 함수를 한 번 실행하면 되고, 여러 번 실행해도 안전하다.
 */
function migrateSheetCategories() {
  const sh = getSheet();
  const headers = getHeaders(sh);
  const lastRow = sh.getLastRow();
  if (lastRow < 2) {
    Logger.log('정리할 행이 없습니다.');
    return '정리할 행이 없습니다.';
  }

  const iId = headers.indexOf('id');
  const iRegion = headers.indexOf('region');
  const iReason = headers.indexOf('reason');
  const iCat = headers.indexOf(CAT_HEADER);
  if (iReason === -1 || iCat === -1) {
    Logger.log('reason 또는 category 열을 찾지 못했습니다.');
    return 'reason 또는 category 열을 찾지 못했습니다.';
  }

  const values = sh.getRange(2, 1, lastRow - 1, headers.length).getValues();
  let changed = 0;
  let nestCats = 0;
  let comments = 0;

  for (let r = 0; r < values.length; r++) {
    const row = values[r];
    const beforeCat = String(row[iCat] == null ? '' : row[iCat]);
    const beforeReason = String(row[iReason] == null ? '' : row[iReason]);

    if (String(row[iRegion] || '') === COMMENT_REGION) {
      const c = splitComment(beforeReason, beforeCat);
      let bird = c.bird;
      if (!bird) bird = birdFromSeed(row[iId] || beforeCat || beforeReason);
      row[iCat] = COMMENT_LABEL + ' (' + bird + ')';
      row[iReason] = c.reason;
      comments++;
    } else {
      const sp = splitReason(beforeReason);
      const cat = normalizeCategory(beforeCat) || sp.category;
      if (cat) {
        row[iCat] = cat;
        nestCats++;
      }
      if (sp.category) row[iReason] = sp.reason;
    }

    if (beforeCat !== String(row[iCat] == null ? '' : row[iCat]) ||
        beforeReason !== String(row[iReason] == null ? '' : row[iReason])) {
      changed++;
    }
  }

  sh.getRange(2, 1, values.length, headers.length).setValues(values);
  SpreadsheetApp.flush();

  const msg = '분류 정리 완료 — 전체 ' + values.length + '행 중 ' + changed + '행 수정 (둥지 분류 ' + nestCats + '건 · 철새 한마디 ' + comments + '건)';
  Logger.log(msg);
  return msg;
}

/* ---------------------------------------------------------------- 사진 진단 */

/**
 * 사진 저장이 안 될 때 원인을 로그로 확인하는 함수.
 * 에디터에서 이 함수를 골라 [실행] → 아래 [실행 로그]에 성공/실패와 사유가 남습니다.
 * (시험용 1×1 픽셀 그림을 하나 만들어 저장했다가 바로 휴지통으로 보내므로 폴더에 남지 않습니다)
 */
function testPhotoSave() {
  const tiny = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
  try {
    const url = savePhotoToDrive(tiny, 'diag');
    Logger.log('사진 저장 성공: ' + url);
    try { trashPhotoFile(url); } catch (e2) {}
    return url;
  } catch (err) {
    const msg = String(err && err.message ? err.message : err);
    Logger.log('사진 저장 실패: ' + msg);
    return '실패: ' + msg;
  }
}

/* ---------------------------------------------------------------- 사진(구글 드라이브) */

function getPhotoFolder() {
  const it = DriveApp.getFoldersByName(PHOTO_FOLDER_NAME);
  if (it.hasNext()) return it.next();
  return DriveApp.createFolder(PHOTO_FOLDER_NAME);
}

function savePhotoToDrive(dataUrl, nestId) {
  const m = String(dataUrl).match(/^data:(image\/[a-zA-Z0-9.+-]+);base64,([\s\S]+)$/);
  if (!m) return '';

  const mime = m[1].toLowerCase();
  const ext = mime === 'image/png' ? 'png' : (mime === 'image/webp' ? 'webp' : 'jpg');
  const bytes = Utilities.base64Decode(m[2].replace(/\s+/g, ''));
  const name = 'nest_' + String(nestId || 'photo').replace(/[^a-zA-Z0-9_-]/g, '') + '_' + Date.now() + '.' + ext;

  const file = getPhotoFolder().createFile(Utilities.newBlob(bytes, mime, name));
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (err) {
    // 공유 설정이 막힌 계정이면 아래 주소가 안 보일 수 있다 → 폴더 공유를 '링크가 있는 모든 사용자'로 두면 된다
    Logger.log('사진 공유 설정 실패: ' + err);
  }

  return 'https://lh3.googleusercontent.com/d/' + file.getId() + '=w1200';
}

function trashPhotoFile(url) {
  const s = String(url || '');
  const m = s.match(/\/d\/([a-zA-Z0-9_-]{20,})/) || s.match(/[?&]id=([a-zA-Z0-9_-]{20,})/);
  if (!m) return;
  try {
    DriveApp.getFileById(m[1]).setTrashed(true);
  } catch (err) {
    // 이미 지워졌거나 접근 권한이 없으면 그냥 넘어간다
  }
}
