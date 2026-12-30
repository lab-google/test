// Netlify Function (Node.js runtime): proxied via /api/sync
// Fetches the public Google Drive XLSX server-side to bypass browser CORS.
function isZip(u8) {
  return u8 && u8.length >= 4 && u8[0] === 0x50 && u8[1] === 0x4b && u8[2] === 0x03 && u8[3] === 0x04;
}

exports.handler = async function () {
  const fileId = process.env.GDRIVE_FILE_ID?.trim();
  if (!fileId) {
    return {
      statusCode: 503,
      headers: { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' },
      body: JSON.stringify({ error: '尚未設定 GDRIVE_FILE_ID' }),
    };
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
      const ab = await resp.arrayBuffer();
      const buf = Buffer.from(ab);
      if (!isZip(buf)) {
        errors.push('Google 未回傳有效 Excel（請確認檔案已設為「知道連結的任何人」可檢視／下載）');
        continue;
      }
      return {
        statusCode: 200,
        isBase64Encoded: true,
        headers: {
          'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          'Cache-Control': 'no-store, max-age=0',
        },
        body: buf.toString('base64'),
      };
    } catch (e) {
      errors.push(e && e.message ? e.message : String(e));
    }
  }
  return {
    statusCode: 502,
    headers: { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' },
    body: JSON.stringify({ error: '無法取得 Google Drive Excel：' + errors.join('；') }),
  };
};
