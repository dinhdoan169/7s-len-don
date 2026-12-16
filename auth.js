/* Khoá app bằng mật khẩu: mọi yêu cầu tới Apps Script đều kèm mật khẩu (lưu trên máy sau lần nhập đầu).
 * Apps Script kiểm tra mật khẩu; sai/thiếu thì trả { auth:false } → app hiện màn nhập mật khẩu.
 * Dùng chung cho Lên đơn, Xử lý đơn và Quản lý. Không chứa mật khẩu trong mã nguồn. */
(function () {
  const LS_KEY = '7s_key';
  const isApi = u => /^https:\/\/script\.google(usercontent)?\.com\//.test(String(u));
  const getKey = () => { try { return localStorage.getItem(LS_KEY) || ''; } catch (e) { return ''; } };
  const origFetch = window.fetch.bind(window);

  window.fetch = function (input, init) {
    let url = typeof input === 'string' ? input : input && input.url;
    if (!isApi(url)) return origFetch(input, init);
    const key = getKey();
    init = Object.assign({}, init);
    if ((init.method || 'GET').toUpperCase() === 'POST' && typeof init.body === 'string') {
      try { const d = JSON.parse(init.body); d.key = key; init.body = JSON.stringify(d); } catch (e) {}
    } else {
      url += (url.includes('?') ? '&' : '?') + 'key=' + encodeURIComponent(key);
    }
    return origFetch(url, init).then(res => {
      res.clone().json().then(j => { if (j && j.auth === false) showLock(getKey() ? 'Mật khẩu không đúng hoặc đã được đổi. Vui lòng nhập lại.' : ''); }).catch(() => {});
      return res;
    });
  };

  const CSS = `.lock{position:fixed;inset:0;z-index:200;display:flex;align-items:center;justify-content:center;padding:20px;background:linear-gradient(160deg,#ae252d,#c8343b);font:15px/1.4 -apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,Helvetica,Arial,sans-serif}
.lock form{width:100%;max-width:340px;text-align:center;color:#fff}
.lock img{height:36px;margin-bottom:14px}
.lock h2{margin:0 0 4px;font-size:20px}
.lock p{margin:0 0 16px;font-size:13px;opacity:.9}
.lock input{width:100%;box-sizing:border-box;border:0;border-radius:10px;padding:13px 14px;font:inherit;font-size:16px;outline:none;color:#303233}
.lock button{width:100%;margin-top:10px;border:0;border-radius:10px;padding:13px;font:inherit;font-size:16px;font-weight:700;background:#303233;color:#fff;cursor:pointer}
.lock button:disabled{opacity:.6}
.lock .err{min-height:20px;margin-top:10px;font-size:13px;background:rgba(0,0,0,.18);border-radius:8px;padding:6px 8px}
.lock .err:empty{background:none;padding:0}
.lock label{display:flex;gap:6px;align-items:center;justify-content:center;margin-top:10px;font-size:13px;opacity:.9}`;

  function showLock(msg) {
    if (!document.body) return document.addEventListener('DOMContentLoaded', () => showLock(msg));
    let box = document.getElementById('lockBox');
    if (!box) {
      const st = document.createElement('style'); st.textContent = CSS; document.head.appendChild(st);
      box = document.createElement('div'); box.className = 'lock'; box.id = 'lockBox';
      box.innerHTML = `<form autocomplete="on">
        <img src="icons/logo-white.png" alt="7senses">
        <h2>Nhập mật khẩu</h2>
        <p>Nhập mật khẩu cửa hàng để dùng app. Chỉ cần nhập một lần trên máy này.</p>
        <input type="password" id="lockPw" placeholder="Mật khẩu" autocomplete="current-password" required>
        <label><input type="checkbox" id="lockShow" style="width:auto"> Hiện mật khẩu</label>
        <button type="submit" id="lockBtn">Mở khoá</button>
        <div class="err" id="lockErr"></div>
      </form>`;
      document.body.appendChild(box);
      box.querySelector('#lockShow').onchange = e => { box.querySelector('#lockPw').type = e.target.checked ? 'text' : 'password'; };
      box.querySelector('form').onsubmit = async e => {
        e.preventDefault();
        const pw = box.querySelector('#lockPw').value, btn = box.querySelector('#lockBtn'), err = box.querySelector('#lockErr');
        if (!pw) return;
        btn.disabled = true; btn.textContent = 'Đang kiểm tra…'; err.textContent = '';
        try {
          const j = await check(pw);
          if (j.auth === false) { err.textContent = 'Sai mật khẩu.'; return; }
          localStorage.setItem(LS_KEY, pw);
          location.reload();
        } catch (e2) { err.textContent = 'Không kết nối được, thử lại.'; }
        finally { btn.disabled = false; btn.textContent = 'Mở khoá'; }
      };
    }
    box.querySelector('#lockErr').textContent = msg || '';
    box.classList.remove('hide'); box.style.display = 'flex';
    setTimeout(() => { const i = box.querySelector('#lockPw'); if (i) i.focus(); }, 50);
  }
  // Thử mật khẩu bằng một lần đọc danh sách (không ghi gì vào Sheet).
  function check(pw) {
    let url = '';
    try { const c = JSON.parse(localStorage.getItem('7s_config')) || {}; url = c.url || ''; } catch (e) {}
    if (!url || /AKfycbwX3bBBOABtipXp1/.test(url)) url = window.SEVEN_API || '';
    return origFetch(url + (url.includes('?') ? '&' : '?') + 'action=list&key=' + encodeURIComponent(pw)).then(r => r.json());
  }
  window.sevenLock = showLock;
  window.sevenLogout = () => { localStorage.removeItem(LS_KEY); location.reload(); };
  // Màn khoá chỉ hiện khi Apps Script trả { auth:false } (máy chưa nhập / nhập sai mật khẩu).
})();
