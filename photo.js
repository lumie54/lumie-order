/* 방송사진 공용 (prod.html · pay.html) — URL 이 비어 있으면 사진 기능 전체가 꺼지고 기존과 똑같이 동작 */
window.LumiePhoto = (() => {
  const URL_ = "https://script.google.com/macros/s/AKfycbyKen0BjD4oIGVZdSJbWdga2CJDV5vNt_ZPmlPX7IysV20QyUontJAAqeOlw6b55iJH2g/exec";
  let map = {}, sig = "", at = 0;
  const on = !!URL_;
  const codeKey = c => String(c||"").trim().replace(/번$/,"").toUpperCase();
  const nm = s => String(s||"").replace(/\s+/g,"").toLowerCase();
  const plain = n => !nm(n) || nm(n) === "상품";
  /* 번호는 방송마다 다시 쓰므로 번호만 같다고 붙이지 않음: 상품명이 같거나, 이름 없는 상품이면 가격까지 같아야 함 */
  function get(code, name, price){
    const v = map[codeKey(code)]; if(!v) return null;
    if(plain(name) && plain(v.n)) return Number(price) === Number(v.p) ? v : null;
    return nm(name) === nm(v.n) ? v : null;
  }
  const src = (v, w) => v.local || "https://lh3.googleusercontent.com/d/" + encodeURIComponent(v.u) + "=w" + w;
  const alt = (v, w) => v.u ? "https://drive.google.com/thumbnail?id=" + encodeURIComponent(v.u) + "&sz=w" + w : "";
  const esc = s => String(s).replace(/[&<>"']/g, c => "&#" + c.charCodeAt(0) + ";");
  function html(v, cls, w){ return v ? `<img class="${cls}" src="${esc(src(v,w))}" data-alt="${esc(alt(v,w))}" data-big="${esc(src(v,1000))}" alt="상품 사진" loading="lazy" onerror="LumiePhoto.fail(this)">` : ""; }
  function fail(el){ const a = el.dataset.alt; if(a){ el.dataset.alt = ""; el.src = a; } else el.remove(); }
  async function load(force){
    if(!on) return false;
    if(!force && Date.now() - at < 10000) return false;
    at = Date.now();
    const ac = new AbortController(), th = setTimeout(() => ac.abort(), 15000);
    try{
      const j = await (await fetch(URL_ + "?mode=map&t=" + Date.now(), { signal: ac.signal })).json();
      if(!j.ok) return false;
      const s = JSON.stringify(j.map); if(s === sig) return false;
      sig = s; map = j.map; return true;
    }catch(e){ return false; } finally{ clearTimeout(th); }
  }
  async function send(body){
    const ac = new AbortController(), th = setTimeout(() => ac.abort(), 60000);
    try{
      const j = await (await fetch(URL_, { method:"POST", body: JSON.stringify(body), signal: ac.signal })).json();
      if(j.ok){ if(body.del) delete map[codeKey(body.code)]; else map[j.code] = j.photo; sig = ""; }
      return j;
    }catch(e){ return { ok:false, msg:"사진 서버 연결 실패" }; } finally{ clearTimeout(th); }
  }
  /* 폰 사진(수 MB) → 긴 쪽 900px JPEG */
  function shrink(file){
    return new Promise((res, rej) => {
      const u = URL.createObjectURL(file), im = new Image();
      im.onload = () => {
        const k = Math.min(1, 900 / Math.max(im.naturalWidth, im.naturalHeight)), c = document.createElement("canvas");
        c.width = Math.max(1, Math.round(im.naturalWidth*k)); c.height = Math.max(1, Math.round(im.naturalHeight*k));
        const g = c.getContext("2d"); g.fillStyle = "#fff"; g.fillRect(0,0,c.width,c.height); g.drawImage(im,0,0,c.width,c.height);
        URL.revokeObjectURL(u); res(c.toDataURL("image/jpeg", .8));
      };
      im.onerror = () => { URL.revokeObjectURL(u); rej(new Error("사진을 읽지 못했어요")); };
      im.src = u;
    });
  }
  /* 사진 크게 보기 */
  function zoom(el){
    const d = document.createElement("div");
    d.style.cssText = "position:fixed;inset:0;background:rgba(0,0,0,.85);z-index:999;display:flex;align-items:center;justify-content:center;padding:14px";
    const i = document.createElement("img"); i.src = el.dataset.big || el.src; i.onerror = () => { i.onerror = null; i.src = el.src; };
    i.style.cssText = "max-width:100%;max-height:100%;border-radius:12px"; d.appendChild(i);
    d.onclick = () => d.remove(); document.body.appendChild(d);
  }
  return { on, get, html, fail, load, send, shrink, zoom, all: () => map, codeKey };
})();
