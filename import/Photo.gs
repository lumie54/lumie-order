/* 르미에 방송사진 서버 — 주문 서버(Code.gs)와 완전히 따로 돈다.
 * GET  ?mode=map                                    → { ok, map: { 번호: {u:파일ID, n:상품명, p:가격, t:시각} } }
 * POST { pin, code, name, price, img(base64 JPEG) } → 사진 저장
 * POST { pin, code, name, price, id }               → 이미 올린 사진을 이 상품에 다시 연결 (상품 수정 때)
 * POST { pin, code, del:1 }                         → 그 번호의 사진 연결 해제
 * 비밀번호는 여기 안 적고, 기존 주문 서버(cmtping)에 물어봐서 확인한다. */
var ORDER_URL = "https://script.google.com/macros/s/AKfycbypIdAUuQc6P793mJFNderKR2ymg_kFJniK6cOR-M3M9ej1Nj34TeaeFNML5tRGpUFU/exec";
var KEEP_DAYS = 14;      // 이보다 오래된 사진은 주문서에 안 나옴
var MAX_B64 = 1500000;   // 사진 한 장 최대 (약 1.1MB)

// ★ 처음 한 번만 실행: 권한 허용 + 사진 폴더 만들기
function setup() {
  var id = folderId_();
  UrlFetchApp.fetch(ORDER_URL + "?mode=ylccfg", { muteHttpExceptions: true });
  console.log("준비 완료 — 드라이브 폴더: https://drive.google.com/drive/folders/" + id);
}

function folderId_() {
  var pr = PropertiesService.getScriptProperties(), id = pr.getProperty("FOLDER");
  if (id) return id;
  var f = Drive.Files.create({ name: "르미에 방송사진", mimeType: "application/vnd.google-apps.folder" });
  Drive.Permissions.create({ role: "reader", type: "anyone" }, f.id);   // 고객 주문서에서 보이게 (링크 보기 전용)
  pr.setProperty("FOLDER", f.id);
  return f.id;
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function code_(c) { return String(c || "").trim().replace(/번$/, "").toUpperCase().slice(0, 30); }

function doGet() {
  try {
    var cache = CacheService.getScriptCache(), hit = cache.get("map");
    if (hit) return ContentService.createTextOutput(hit).setMimeType(ContentService.MimeType.JSON);
    var all = PropertiesService.getScriptProperties().getProperties(), map = {}, old = Date.now() - KEEP_DAYS * 86400000;
    for (var k in all) {
      if (k.indexOf("P_") !== 0) continue;
      var v = JSON.parse(all[k]);
      if (v.t >= old) map[k.slice(2)] = v;
    }
    var s = JSON.stringify({ ok: true, map: map });
    if (s.length < 95000) cache.put("map", s, 15);
    return ContentService.createTextOutput(s).setMimeType(ContentService.MimeType.JSON);
  } catch (e) { return json_({ ok: false, msg: String(e) }); }
}

function pinOk_(pin) {
  pin = String(pin || "");
  if (!pin || pin.length > 40) return false;
  var key = "pin_" + Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, pin));
  var cache = CacheService.getScriptCache();
  if (cache.get(key)) return true;
  var r = JSON.parse(UrlFetchApp.fetch(ORDER_URL + "?mode=cmtping&pin=" + encodeURIComponent(pin), { muteHttpExceptions: true }).getContentText());
  if (!r.ok) return false;
  cache.put(key, "1", 21600);
  return true;
}

function doPost(e) {
  try {
    var p = JSON.parse(e.postData.contents);
    if (!pinOk_(p.pin)) return json_({ ok: false, auth: true, msg: "비밀번호가 맞지 않습니다" });
    var code = code_(p.code), pr = PropertiesService.getScriptProperties(), cache = CacheService.getScriptCache();
    if (!code) return json_({ ok: false, msg: "번호가 없어요" });
    if (p.del) { pr.deleteProperty("P_" + code); cache.remove("map"); return json_({ ok: true }); }

    var id = "";
    if (p.img) {
      var b = String(p.img);
      if (b.length > MAX_B64 || b.slice(0, 4) !== "/9j/") return json_({ ok: false, msg: "사진 형식이 맞지 않아요" });
      var name = Utilities.formatDate(new Date(), "Asia/Seoul", "MMdd_HHmmss") + "_" + code.replace(/[\/\\]/g, "-") + ".jpg";
      var f = Drive.Files.create({ name: name, parents: [folderId_()] }, Utilities.newBlob(Utilities.base64Decode(b), "image/jpeg", name));
      id = f.id;
    } else if (/^[\w-]{20,80}$/.test(String(p.id || ""))) id = String(p.id);
    if (!id) return json_({ ok: false, msg: "사진이 없어요" });

    var v = { u: id, n: String(p.name || "").slice(0, 100), p: Number(p.price) || 0, t: Date.now() };
    pr.setProperty("P_" + code, JSON.stringify(v));
    cache.remove("map");
    return json_({ ok: true, code: code, photo: v });
  } catch (err) { return json_({ ok: false, msg: String(err) }); }
}
