// Cloudflare Pages Function: GET /api/sync
// Fetches the public Google Drive XLSX server-side to bypass browser CORS.
function isZip(buf) {
  if (!buf || buf.byteLength < 4) return false;
  const u = new Uint8Array(buf, 0, 4);
  return u[0] === 0x50 && u[1] === 0x4b && u[2] === 0x03 && u[3] === 0x04;
}

export async function onRequestGet(context) {
  const fileId = context.env?.GDRIVE_FILE_ID?.trim();
  if (!fileId) {
    return new Response(JSON.stringify({ error: '尚未設定 GDRIVE_FILE_ID' }), {
      status: 503,
      headers: { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' },
    });
  }
  const urls = [
    `https://drive.usercontent.google.com/download?id=${fileId}&export=download&confirm=t`,
    `https://drive.google.com/uc?export=download&id=${fileId}&confirm=t`,
  ];
  const errors = [];
  for (const url of urls) {
    try {
      const resp = await fetch(url, {
        headers: { 'User-Agent': 'Mozilla/5.0', 'Cache-Control': 'no-cache' },
        redirect: 'follow',
      });
      if (!resp.ok) {
        errors.push(`HTTP ${resp.status}`);
        continue;
      }
      const buf = await resp.arrayBuffer();
      if (!isZip(buf)) {
        errors.push('Google 未回傳有效 Excel（請確認檔案已設為「知道連結的任何人」可檢視／下載）');
        continue;
      }
      return new Response(buf, {
        status: 200,
        headers: {
          'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          'Cache-Control': 'no-store, max-age=0',
        },
      });
    } catch (e) {
      errors.push(e && e.message ? e.message : String(e));
    }
  }
  return new Response(JSON.stringify({ error: '無法取得 Google Drive Excel：' + errors.join('；') }), {
    status: 502,
    headers: { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' },
  });
}
