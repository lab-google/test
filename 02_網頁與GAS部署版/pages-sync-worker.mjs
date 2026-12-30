// GitHub Pages has no server runtime. Fetch the current workbook from Google Drive on demand.
const pagesOrigin = 'https://lab-google.github.io';
const workbookType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const maxWorkbookBytes = 25 * 1024 * 1024;

const headers = {
  'Access-Control-Allow-Origin': pagesOrigin,
  'Cache-Control': 'no-store',
  'X-Content-Type-Options': 'nosniff',
};

function fail(error, status) {
  return Response.json({error}, {status, headers});
}

export default {
  async fetch(request, env) {
    if (new URL(request.url).pathname !== '/sync') return fail('找不到同步端點', 404);
    if (request.method !== 'GET') return fail('請使用 GET 讀取資料', 405);
    if (!env.GDRIVE_FILE_ID) return fail('同步服務尚未設定 Google Drive 檔案', 503);

    const download = new URL('https://drive.usercontent.google.com/download');
    download.search = new URLSearchParams({
      id: env.GDRIVE_FILE_ID,
      export: 'download',
      confirm: 't',
    });
    try {
      const response = await fetch(download, {cache: 'no-store', signal: AbortSignal.timeout(20000)});
      if (!response.ok || new URL(response.url).hostname === 'accounts.google.com') {
        return fail('Google Drive 未提供免登入下載，請確認原始檔的共享及下載權限', 502);
      }
      if (response.headers.get('Content-Type')?.includes('text/html') || !response.body) {
        return fail('Google Drive 未回傳試算表，請確認共享及下載權限', 502);
      }
      if (Number(response.headers.get('Content-Length')) > maxWorkbookBytes) {
        return fail('Google Drive 試算表超過 25 MB', 502);
      }
      const reader = response.body.getReader();
      const chunks = [];
      let bytes = 0;
      while (true) {
        const {value, done} = await reader.read();
        if (done) break;
        bytes += value.length;
        if (bytes > maxWorkbookBytes) {
          await reader.cancel();
          return fail('Google Drive 試算表超過 25 MB', 502);
        }
        chunks.push(value);
      }
      const workbook = new Blob(chunks, {type: workbookType});
      const signature = new Uint8Array(await workbook.slice(0, 4).arrayBuffer());
      if (signature.join(',') !== '80,75,3,4') {
        return fail('Google Drive 回傳的內容不是有效的試算表', 502);
      }
      return new Response(workbook, {headers});
    } catch (error) {
      console.warn('Google Drive 下載失敗', {name: error?.name});
      return fail('目前無法連線至 Google Drive，請稍後重試', 502);
    }
  },
};
