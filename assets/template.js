(function () {
  var prog = document.getElementById('progress');
  var links = Array.prototype.slice.call(document.querySelectorAll('.toc-link'));
  var targets = links.map(function (a) { return document.querySelector(a.getAttribute('href')); });
  function update() {
    var h = document.documentElement.scrollHeight - window.innerHeight;
    prog.style.width = (h > 0 ? (window.scrollY / h * 100) : 0) + '%';
    var active = -1;
    for (var i = 0; i < targets.length; i++) {
      if (targets[i] && targets[i].getBoundingClientRect().top <= 140) active = i;
    }
    links.forEach(function (a, i) { a.classList.toggle('active', i === active); });
  }
  window.addEventListener('scroll', update, { passive: true });
  update();

  document.getElementById('menuBtn').addEventListener('click', function () {
    document.getElementById('toc').classList.toggle('open');
  });
  links.forEach(function (a) {
    a.addEventListener('click', function () { document.getElementById('toc').classList.remove('open'); });
  });

  document.querySelectorAll('.copy-btn').forEach(function (btn) {
    btn.addEventListener('click', function () {
      var code = btn.closest('.prompt-box').querySelector('code').textContent;
      function done() { btn.textContent = '已复制'; setTimeout(function () { btn.textContent = '复制'; }, 1600); }
      function fallback() {
        var ta = document.createElement('textarea');
        ta.value = code;
        ta.style.position = 'fixed'; ta.style.opacity = '0';
        document.body.appendChild(ta); ta.select();
        try { document.execCommand('copy'); done(); } catch (e) { btn.textContent = '请手动复制'; }
        document.body.removeChild(ta);
      }
      if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(code).then(done).catch(fallback);
      } else { fallback(); }
    });
  });

  var lb = document.getElementById('lightbox');
  var lbi = document.getElementById('lightboxImg');
  document.querySelectorAll('.zoomable').forEach(function (img) {
    img.addEventListener('click', function () {
      lbi.src = img.src;
      lb.classList.add('open');
    });
  });
  lb.addEventListener('click', function () { lb.classList.remove('open'); lbi.src = ''; });
  document.addEventListener('keydown', function (e) {
    if (e.key === 'Escape') { lb.classList.remove('open'); lbi.src = ''; }
  });
})();
