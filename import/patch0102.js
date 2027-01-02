function PATCH(code, yt){
  const R=(s,a,b)=>{ const n=s.split(a).length-1; if(n!==1) throw new Error(n+"곳: "+a.slice(0,70)); return s.replace(a,()=>b); };
  const USE = `
/* ★0102 사이즈별 재고 ------------------------------------------------------------
 * 댓글상품 '재고' 칸에 숫자가 있으면 남은 수량 = 재고 − (댓글주문 + 고객이 직접 담은 주문). 취소·대체된 주문은 뺌
 * 재고 칸이 "각1" 이면 색상·사이즈마다 1개씩 (낱장). 재고 칸이 비어 있으면 예전처럼 제한 없음
 */
function cmtNk_(v) { return cmtStr_(v).replace(/[,\\[\\]()\\s]/g, "").toLowerCase(); }
// 주문내역에서 고객이 직접 담은 상품만: "[직접추가] 4 상품(블랙/240)x1" · pay2 "4번 상품(블랙/240)x1" · "[직접입력] 101번(블랙/240)x1"
// 매니저가 넣은 주문은 "[사이즈:240]" 형식이고 댓글주문 탭에서 이미 세므로 건너뜀
function cmtParseUnits_(items) {
  var parts = String(items || "").replace(/\\s*\\[추가주문\\]\\s*/g, "").split(/,\\s*/), out = [];
  for (var i = 0; i < parts.length; i++) {
    var t = cmtStr_(parts[i]);
    if (!t || t.indexOf("[사이즈:") > -1) continue;
    t = t.replace(/^\\[직접(추가|입력)\\]\\s*/, "");
    if (t.charAt(0) === "[") continue;
    var m = t.match(/^([A-Za-z0-9\\-]+)번?(?:\\s+(.*?))?\\s*(?:\\(([^()]*)\\))?\\s*x(\\d+)$/);
    if (!m) continue;
    var op = cmtStr_(m[3]), k = op.lastIndexOf("/");
    out.push({ c: m[1].toUpperCase(), n: cmtNk_(m[2]), o: cmtNk_(k > -1 ? op.slice(0, k) : op), z: cmtNk_(k > -1 ? op.slice(k + 1) : op), one: k < 0, q: Number(m[4]) || 1 });
  }
  return out;
}
function cmtUnitHit_(row, u) {
  if (cmtStr_(row.code).toUpperCase() !== u.c) return false;
  if (!row.each && u.n && u.n !== cmtNk_(row.name)) return false;
  var col = cmtNk_(row.color), sz = false, free = !row.sizes.length;
  for (var i = 0; i < row.sizes.length; i++) { var z = cmtNk_(row.sizes[i]); if (z === u.z) sz = true; if (z === "free") free = true; }
  if (u.one) return sz ? (!col || u.o === u.z) : (col === u.o && free) || (!col && free);
  return col === u.o && (sz || (free && (!u.z || u.z === "free")));
}
function cmtUsed_(fresh) {
  var use = { direct: [], comment: [] }, bad = {};
  var sh = SpreadsheetApp.getActive().getSheetByName(ORDER_SHEET), lr = sh ? sh.getLastRow() : 0;
  if (lr > 1) {
    var v = sh.getRange(1, 1, lr, sh.getLastColumn()).getDisplayValues(), h = v[0];
    var cO = cmtHeadIdx_(h, "주문번호"), cP = cmtHeadIdx_(h, "입금확인"), cM = cmtHeadIdx_(h, "결제방법"), cI = cmtHeadIdx_(h, "주문내역");
    for (var i = 1; i < v.length; i++) {
      var paid = cP >= 0 ? cmtStr_(v[i][cP]) : "", pm = cM >= 0 ? cmtStr_(v[i][cM]) : "";
      if (paid.indexOf("취소") > -1) { if (cO >= 0 && v[i][cO]) bad[cmtStr_(v[i][cO])] = true; continue; }
      if (!paid && pm.indexOf("대체") > -1) continue;
      if (cI >= 0) use.direct = use.direct.concat(cmtParseUnits_(v[i][cI]));
    }
  }
  var rows = cmtRows_(fresh);
  for (var j = 0; j < rows.length; j++) {
    var r = rows[j];
    if (r.state.indexOf("취소") > -1 || (r.oid && bad[r.oid])) continue;
    use.comment.push({ c: cmtStr_(r.code).toUpperCase(), n: cmtNk_(r.name), o: cmtNk_(r.color), z: cmtNk_(r.size), q: r.qty });
  }
  return use;
}
function cmtApplyUse_(rows, fresh) {
  var any = false, i, j;
  for (i = 0; i < rows.length; i++) if (rows[i].stock !== null) { any = true; break; }
  if (!any) return rows;
  var use = cmtUsed_(fresh);
  for (i = 0; i < rows.length; i++) {
    var r = rows[i]; if (r.stock === null) continue;
    var d = 0, c = 0;
    for (j = 0; j < use.direct.length; j++) if (cmtUnitHit_(r, use.direct[j])) d += use.direct[j].q;
    for (j = 0; j < use.comment.length; j++) if (cmtUnitHit_(r, use.comment[j])) c += use.comment[j].q;
    r.st0 = r.stock; r.dir = d; r.stock = r.st0 - d - c;
  }
  return rows;
}
// 남은 수량 (재고 관리 안 하는 상품이면 null)
function cmtLeft_(p) {
  var o = cmtCatalogRaw_(true), u = { c: cmtStr_(p.code).toUpperCase(), n: cmtNk_(p.name), o: cmtNk_(p.color), z: cmtNk_(p.size) };
  if (!o.ok) return null;
  for (var i = 0; i < o.rows.length; i++) if (o.rows[i].stock !== null && cmtUnitHit_(o.rows[i], u)) return o.rows[i].soldout ? 0 : Math.max(0, o.rows[i].stock);
  return null;
}
// 고객이 직접 담은 주문이 남은 수량을 넘으면 표시용 문구 (doPost 가 저장하기 직전에 부름)
function cmtOverCheck_(items) {
  var us = cmtParseUnits_(items), out = [];
  if (!us.length) return out;
  var o = cmtCatalogRaw_(true); if (!o.ok) return out;
  for (var i = 0; i < o.rows.length; i++) {
    var r = o.rows[i], q = 0; if (r.stock === null) continue;
    for (var j = 0; j < us.length; j++) if (cmtUnitHit_(r, us[j])) q += us[j].q;
    if (q > r.stock) out.push(cmtCodeLabel_(r.code) + " " + [r.color, r.sizes.join("·")].join("/") + " " + q + "개(남은 " + Math.max(0, r.stock) + ")");
  }
  return out;
}

`;
  let s=code;
  s=R(s,'function cmtCatalogRaw_() {',USE+'function cmtCatalogRaw_(fresh) {');
  s=R(s,'removeAll(["cmt_rows"])','removeAll(["cmt_rows", "cmt_cat"])');
  s=R(s,`      rows.push({ code: code, name: name, color: colors[k], sizes: sizes, price: price,
                  stock: stockTxt === "" ? null : cmtNum_(stockTxt), soldout: st.indexOf("품절") > -1 });
    }
  }
  return { ok: true, tab: CMT_CFG.CAT_TAB, rows: rows };`,`      var each = /^각/.test(stockTxt), groups = [];          // ★0102 "각1" = 사이즈마다 1개
      if (each) for (var g = 0; g < sizes.length; g++) groups.push([sizes[g]]);
      if (!groups.length) groups.push(sizes);
      for (var g2 = 0; g2 < groups.length; g2++) {
        var o1 = { code: code, name: name, color: colors[k], sizes: groups[g2], price: price,
                   stock: stockTxt === "" ? null : cmtNum_(stockTxt), soldout: st.indexOf("품절") > -1 };
        if (each) o1.each = 1;
        rows.push(o1);
      }
    }
  }
  return { ok: true, tab: CMT_CFG.CAT_TAB, rows: cmtApplyUse_(rows, fresh) };`);
  s=R(s,`  try {
    var sh = cmtSheet_();
    var r = sh.getLastRow() + 1;`,`  try {
    var left = null; try { left = cmtLeft_(p); } catch (eL) {}   // ★0102 사이즈별 재고: 없으면 저장 안 함
    if (left !== null && qty > left) return { ok: false, soldout: true, left: left, msg: left > 0 ? left + "개만 남았어요" : "방금 품절됐어요" };
    var sh = cmtSheet_();
    var r = sh.getLastRow() + 1;`);
  s=R(s,`이미 " + st + " 상태예요. 주문접수 탭에서 처리해 주세요." };
`,`이미 " + st + " 상태예요. 주문접수 탭에서 처리해 주세요." };
    if (undo && rows[i].state.indexOf("취소") > -1) {   // ★0102 되살릴 때도 재고 확인
      var left = null; try { left = cmtLeft_(rows[i]); } catch (eL) {}
      if (left !== null && rows[i].qty > left) return { ok: false, msg: "그 사이 품절돼서 되살릴 수 없어요" };
    }
`);
  s=R(s,`    // ★ 플리츠2: 남은 재고보다 많이 들어온 주문은`,`    // ★0102 댓글상품 재고: 고객이 직접 담은 수량이 남은 수량보다 많으면 표시 (거의 동시에 주문한 경우)
    if (d.items && /직접추가|직접입력|셀프/.test(String(d.items) + String(d.req || ""))) {
      try {
        var cOver = cmtOverCheck_(d.items);
        if (cOver.length) row[7] = "⚠️재고초과 " + cOver.join(" / ") + (row[7] ? " | " + row[7] : "");
      } catch (exC) {}
    }
    // ★ 플리츠2: 남은 재고보다 많이 들어온 주문은`);
  s=R(s,`.remove("shoes_v1"); } catch (ex4) {}`,`.removeAll(["shoes_v1", "cmt_cat"]); } catch (ex4) {}`);
  let y=yt;
  y=R(y,`var stock = String(p.stock || "").replace(/[^0-9]/g, "");`,`var stock = String(p.stock || "").replace(/[^0-9]/g, "");
  if (String(p.each || "") === "1") stock = "각" + (stock || "1");   // ★0102 낱장: 색상·사이즈마다 1개`);
  y=R(y,`    for (var h = hit.length - 1; h >= 0; h--) sh.deleteRow(hit[h]);`,`    // ★0102 재고가 적힌 상품은 화면에서 덮어쓰면 재고가 날아가므로 막음 (낱장은 그대로 수정 가능)
    if (cQ >= 0 && !stock) for (var g = 0; g < hit.length; g++)
      if (String(sh.getRange(hit[g], cQ + 1).getDisplayValue()).trim() !== "") return { ok: false, msg: code + "번은 재고가 적힌 상품이라 여기서 못 고쳐요 — 댓글상품 탭에서 고쳐주세요" };
    for (var h = hit.length - 1; h >= 0; h--) sh.deleteRow(hit[h]);`);
  return [s,y];
}
