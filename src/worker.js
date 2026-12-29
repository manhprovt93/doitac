// Giả lập google.script.run bằng fetch('/api'), để index.html giữ nguyên.
const SHIM = `<script>
(function(){
  function runner(ok, fail){
    return new Proxy({}, {get: function(_, name){
      if(name==='withSuccessHandler') return function(h){return runner(h, fail);};
      if(name==='withFailureHandler') return function(h){return runner(ok, h);};
      return function(){
        var args=Array.prototype.slice.call(arguments);
        fetch('/api',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({method:name,args:args})})
          .then(function(r){return r.json();})
          .then(function(r){if(!r.ok)throw Error(r.error);if(ok)ok(r.data);})
          .catch(function(e){if(fail)fail(e);});
      };
    }});
  }
  window.google={script:{}};
  Object.defineProperty(window.google.script,'run',{get:function(){return runner();}});
})();
</script>`;

const MAX_BODY = 2000000; // khớp giới hạn trong doPost

function json(body, status = 200) {
  return new Response(JSON.stringify(body), {
    status,
    headers: { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'no-store' }
  });
}
const fail = (error, status) => json({ ok: false, error }, status);

async function api(request, env, url) {
  if (request.method !== 'POST') return fail('Phương thức không hợp lệ.', 405);
  const origin = request.headers.get('Origin');
  if (origin && origin !== url.origin) return fail('Nguồn truy cập không hợp lệ.', 403);
  if (!(request.headers.get('Content-Type') || '').startsWith('application/json'))
    return fail('Yêu cầu không hợp lệ.', 415);

  const body = await request.text();
  if (!body || body.length > MAX_BODY) return fail('Yêu cầu không hợp lệ.', 413);

  try {
    // Apps Script trả 302 sang googleusercontent.com, fetch tự theo.
    // Không tự gửi lại khi lỗi, tránh ghi vé hai lần.
    const upstream = await fetch(env.APPS_SCRIPT_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body,
      redirect: 'follow'
    });
    const text = await upstream.text();
    let data;
    try { data = JSON.parse(text); } catch (e) {
      console.error('Apps Script không trả JSON', upstream.status, text.slice(0, 300));
      return fail('Apps Script chưa trả dữ liệu hợp lệ. Kiểm tra bản triển khai và quyền truy cập "Bất kỳ ai".', 502);
    }
    return json(data);
  } catch (e) {
    console.error(e);
    return fail('Không kết nối được máy chủ dữ liệu. Kiểm tra lại Bill gần đây trước khi thao tác lại.', 502);
  }
}

export default {
  async fetch(request, env) {
    const url = new URL(request.url);
    if (url.pathname === '/api') return api(request, env, url);

    const asset = await env.ASSETS.fetch(request);
    if (!(asset.headers.get('Content-Type') || '').includes('text/html')) return asset;

    const headers = new Headers(asset.headers);
    headers.delete('ETag');
    headers.set('Cache-Control', 'no-store');
    headers.set('X-Frame-Options', 'DENY');
    const page = new Response(asset.body, { status: asset.status, headers });
    return new HTMLRewriter()
      .on('head', { element(head) { head.append(SHIM, { html: true }); } })
      .transform(page);
  }
};
