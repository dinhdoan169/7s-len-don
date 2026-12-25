// Giao diện Giáng sinh: tự bật từ 1/12 đến hết 6/1 (giờ VN), ngoài thời gian đó không làm gì.
(function () {
  var d = new Date(Date.now() + 7 * 3600e3), m = d.getUTCMonth() + 1, day = d.getUTCDate();
  if (!(m === 12 || (m === 1 && day <= 6))) return;
  document.documentElement.classList.add('xmas');
  var HAT = '<svg class="xhat" viewBox="0 0 24 20" aria-hidden="true"><path d="M3 15 C6 6 12 1 19 3 C17 6 17 10 18 13 Z" fill="#ff3d3d" stroke="#7a0010" stroke-width=".8"/>' +
    '<rect x="1" y="13" width="19" height="5" rx="2.5" fill="#fff" stroke="#d9d9d9" stroke-width=".5"/><circle cx="20" cy="3.5" r="3" fill="#fff"/></svg>';
  var COLORS = ['#ff4d4d', '#ffd54a', '#4cd68a', '#5ab4ff', '#ff8ad8'];
  function decorate() {
    document.querySelectorAll('header, .app>h1').forEach(function (h) {
      if (h.querySelector('.xlights')) return;
      if (getComputedStyle(h).position === 'static') h.style.position = 'relative';
      var w = document.createElement('div'); w.className = 'xlights';
      var n = Math.max(8, Math.round(h.offsetWidth / 34)), s = '';
      for (var i = 0; i < n; i++) s += '<i style="--c:' + COLORS[i % COLORS.length] + ';--d:' + (i % 3) * 0.5 + 's"></i>';
      w.innerHTML = s; h.appendChild(w);
      var logo = h.querySelector('img.logo');
      if (logo && !logo.parentNode.classList.contains('xlogo')) {
        var wrap = document.createElement('span'); wrap.className = 'xlogo';
        logo.parentNode.insertBefore(wrap, logo); wrap.appendChild(logo); wrap.insertAdjacentHTML('beforeend', HAT);
        var t = h.querySelector('h1') || (h.matches('h1') ? h.querySelector('span') : null);
        if (t && !h.querySelector('.xgreet')) t.insertAdjacentHTML('afterend', '<span class="xgreet">🎄 Merry Christmas</span>');
      }
    });
  }
  function snow() {
    if (matchMedia('(prefers-reduced-motion: reduce)').matches) return;
    var c = document.createElement('canvas'); c.id = 'xsnow'; document.body.appendChild(c);
    var x = c.getContext('2d'), W, H, dpr = Math.min(2, window.devicePixelRatio || 1), flakes = [];
    function size() { W = innerWidth; H = innerHeight; c.width = W * dpr; c.height = H * dpr; x.setTransform(dpr, 0, 0, dpr, 0, 0); }
    size(); addEventListener('resize', size);
    var N = Math.min(70, Math.round(W * H / 16000));
    for (var i = 0; i < N; i++) flakes.push({ x: Math.random() * W, y: Math.random() * H, r: 1 + Math.random() * 2.4,
      v: .3 + Math.random() * .8, a: Math.random() * 6.28, o: .35 + Math.random() * .5 });
    var last = 0;
    (function tick(t) {
      requestAnimationFrame(tick);
      if (document.hidden || t - last < 33) return; last = t; // ~30 khung/giây cho nhẹ máy
      x.clearRect(0, 0, W, H);
      flakes.forEach(function (f) {
        f.y += f.v; f.a += .02; f.x += Math.sin(f.a) * .35;
        if (f.y > H + 4) { f.y = -4; f.x = Math.random() * W; }
        x.beginPath(); x.arc(f.x, f.y, f.r, 0, 6.28);
        x.fillStyle = 'rgba(255,255,255,' + f.o + ')'; x.shadowColor = 'rgba(160,170,190,.6)'; x.shadowBlur = 2; x.fill();
      });
    })(0);
  }
  function start() { decorate(); snow(); }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start); else start();
})();
