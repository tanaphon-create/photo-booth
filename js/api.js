// Snap Booth — talks to its own Google Apps Script web app (Google Sheet = queue, Google Drive = photos)
// Paste the web app URL (ends with /exec) below after deploying apps-script/Code.gs
export const API_URL = 'https://script.google.com/macros/s/AKfycbxgEZmQy6WsICy5wxb4NsWNUoVWCaG_G3DTBGIjQ6ccdQ7R-S2MC956vLj9wuyDaTH_QQ/exec';

export const qNo = n => 'A' + String(n).padStart(3, '0');
export const configured = () => /^https:\/\/script\.google\.com\/macros\/s\/.+\/exec$/.test(API_URL);

async function parse(r){
  let j; try { j = await r.json(); } catch { throw new Error('เซิร์ฟเวอร์ตอบกลับไม่ถูกต้อง'); }
  if (!j.ok) { const e = new Error(j.error || 'เกิดข้อผิดพลาด'); e.auth = j.auth === false; e.gone = !!j.gone; throw e; }
  return j;
}
export async function get(params){
  const r = await fetch(API_URL + '?' + new URLSearchParams(params), { cache: 'no-store' });
  return parse(r);
}
// text/plain body keeps it a "simple" request (no CORS preflight, which Apps Script can't answer)
export async function post(body){
  const r = await fetch(API_URL, { method: 'POST', body: JSON.stringify(body) });
  return parse(r);
}

// polls the public queue state; pauses while the tab is hidden
export function poll(ms, onState, onError){
  let t = null, stopped = false, busy = false;
  const tick = async () => {
    if (stopped || busy) return;
    if (document.hidden) { t = setTimeout(tick, ms); return; }
    busy = true;
    try { onState(await get({ a: 'state' })); } catch (e) { onError && onError(e); }
    busy = false;
    if (!stopped) t = setTimeout(tick, ms);
  };
  document.addEventListener('visibilitychange', () => { if (!document.hidden && !busy) { clearTimeout(t); tick(); } });
  tick();
  return { now(){ clearTimeout(t); tick(); }, stop(){ stopped = true; clearTimeout(t); } };
}
