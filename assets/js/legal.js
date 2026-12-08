/* Demonstration bills and executive orders: an overlay that shows each PDF (drawn with PDF.js) and offers
   the Word and PDF files for download. Data comes from #law-data, written by _build/build.py. */
(function () {
  'use strict';
  var PDFJS = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js';
  var WORKER = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
  var dataEl = document.getElementById('law-data');
  var dlg = document.getElementById('law-modal');
  if (!dataEl || !dlg) return;
  var DATA = {};
  try { DATA = JSON.parse(dataEl.textContent); } catch (e) { return; }

  var $ = function (id) { return document.getElementById(id); };
  var kicker = $('law-kicker'), titleEl = $('law-title'), tabs = $('law-tabs'), pagesEl = $('law-pages');
  var count = $('law-count'), dlDocx = $('law-dl-docx'), dlPdf = $('law-dl-pdf');
  var opener = null, current = null, token = 0, pdfDoc = null, io = null, libPromise = null;

  function loadLib() {
    if (window.pdfjsLib) return Promise.resolve(window.pdfjsLib);
    if (libPromise) return libPromise;
    libPromise = new Promise(function (resolve, reject) {
      var s = document.createElement('script');
      s.src = PDFJS; s.async = true; s.crossOrigin = 'anonymous';
      s.onload = function () {
        if (!window.pdfjsLib) { reject(new Error('PDF.js missing')); return; }
        window.pdfjsLib.GlobalWorkerOptions.workerSrc = WORKER;
        resolve(window.pdfjsLib);
      };
      s.onerror = function () { libPromise = null; reject(new Error('PDF.js failed to load')); };
      document.head.appendChild(s);
    });
    return libPromise;
  }

  function teardown() {
    token++;
    if (io) { io.disconnect(); io = null; }
    pagesEl.querySelectorAll('img[data-blob]').forEach(function (img) { URL.revokeObjectURL(img.src); });
    pagesEl.innerHTML = '';
    if (pdfDoc) { pdfDoc.destroy(); pdfDoc = null; }
  }

  function fallback(doc) {
    // no PDF.js (offline, blocked): let the browser's own viewer show it, with the download links above
    pagesEl.innerHTML = '';
    var f = document.createElement('iframe');
    f.className = 'law-frame'; f.src = doc.pdf; f.title = doc.name;
    pagesEl.appendChild(f);
  }

  function renderPage(slot, n, my) {
    if (slot.dataset.state) return;
    slot.dataset.state = 'busy';
    pdfDoc.getPage(n).then(function (page) {
      if (my !== token) return;
      var base = page.getViewport({ scale: 1 });
      var w = slot.clientWidth || 800;
      var dpr = Math.min(window.devicePixelRatio || 1, 2.5);
      var scale = Math.min(2600, w * dpr * 1.25) / base.width;     // a little extra for pinch-zoom
      var vp = page.getViewport({ scale: scale });
      var canvas = document.createElement('canvas');
      canvas.width = Math.round(vp.width); canvas.height = Math.round(vp.height);
      slot.style.aspectRatio = base.width + ' / ' + base.height;
      return page.render({ canvasContext: canvas.getContext('2d'), viewport: vp }).promise.then(function () {
        if (my !== token) return;
        // hand the pixels to an <img> and free the canvas, so long documents stay light on phones
        canvas.toBlob(function (blob) {
          if (my !== token || !blob) return;
          var img = document.createElement('img');
          img.alt = 'Page ' + n; img.dataset.blob = '1';
          img.src = URL.createObjectURL(blob);
          slot.innerHTML = ''; slot.appendChild(img);
          slot.dataset.state = 'done';
          canvas.width = canvas.height = 0;
          page.cleanup();
        }, 'image/png');
      });
    }).catch(function () { if (my === token) { slot.dataset.state = ''; } });
  }

  function showDoc(i) {
    var doc = current.docs[i];
    teardown();
    var my = token;
    tabs.querySelectorAll('[role=tab]').forEach(function (t, k) {
      t.setAttribute('aria-selected', k === i ? 'true' : 'false');
      t.tabIndex = k === i ? 0 : -1;
    });
    titleEl.textContent = doc.title;
    kicker.textContent = current.fix + ' · ' + doc.kind;
    count.textContent = doc.pages ? doc.pages + (doc.pages === 1 ? ' page' : ' pages') : '';
    dlDocx.href = doc.docx; dlDocx.setAttribute('download', doc.name + '.docx');
    dlPdf.href = doc.pdf; dlPdf.setAttribute('download', doc.name + '.pdf');
    pagesEl.scrollTop = 0;
    var slots = [];
    for (var n = 1; n <= (doc.pages || 1); n++) {
      var s = document.createElement('div');
      s.className = 'law-page'; s.dataset.n = n;
      pagesEl.appendChild(s); slots.push(s);
    }
    loadLib().then(function (lib) {
      if (my !== token) return;
      return lib.getDocument({ url: doc.pdf, disableAutoFetch: true }).promise.then(function (pdf) {
        if (my !== token) { pdf.destroy(); return; }
        pdfDoc = pdf;
        return pdf.getPage(1).then(function (p1) {
          var v = p1.getViewport({ scale: 1 });
          slots.forEach(function (s) { s.style.aspectRatio = v.width + ' / ' + v.height; });
          io = new IntersectionObserver(function (entries) {
            entries.forEach(function (e) { if (e.isIntersecting) renderPage(e.target, +e.target.dataset.n, my); });
          }, { root: pagesEl, rootMargin: '900px 0px' });
          slots.forEach(function (s) { io.observe(s); });
        });
      });
    }).catch(function () { if (my === token) fallback(doc); });
  }

  function open(key, btn) {
    var docs = DATA[key];
    if (!docs || !docs.length) return;
    var fixEl = btn.closest('.fix');
    var t = fixEl && fixEl.querySelector('.fix-title');
    current = { key: key, docs: docs, fix: t ? t.textContent.trim() : '' };
    opener = btn;
    tabs.innerHTML = '';
    tabs.hidden = docs.length < 2;
    docs.forEach(function (d, i) {
      var b = document.createElement('button');
      b.type = 'button'; b.className = 'law-tab'; b.setAttribute('role', 'tab');
      b.innerHTML = '<span class="law-tab-kind"></span><span class="law-tab-title"></span>';
      b.firstChild.textContent = d.kind; b.lastChild.textContent = d.title;
      b.addEventListener('click', function () { showDoc(i); });
      tabs.appendChild(b);
    });
    document.documentElement.classList.add('law-open');
    if (typeof dlg.showModal === 'function') dlg.showModal(); else dlg.setAttribute('open', '');
    showDoc(0);
  }

  function close() {
    if (dlg.open && typeof dlg.close === 'function') dlg.close(); else dlg.removeAttribute('open');
  }
  dlg.addEventListener('close', function () {
    teardown();
    document.documentElement.classList.remove('law-open');
    if (opener) opener.focus({ preventScroll: true });
  });
  dlg.addEventListener('click', function (ev) {
    if (ev.target === dlg || ev.target.closest('[data-law-close]')) close();   // backdrop or close button
  });
  tabs.addEventListener('keydown', function (ev) {
    if (ev.key !== 'ArrowRight' && ev.key !== 'ArrowLeft') return;
    var all = Array.prototype.slice.call(tabs.querySelectorAll('[role=tab]'));
    var i = all.indexOf(document.activeElement);
    if (i < 0) return;
    var j = (i + (ev.key === 'ArrowRight' ? 1 : all.length - 1)) % all.length;
    all[j].focus(); showDoc(j);
  });
  document.addEventListener('click', function (ev) {
    var btn = ev.target.closest('.law-btn');
    if (btn) open(btn.getAttribute('data-law'), btn);
  });
  // start fetching PDF.js as soon as a reader reaches for a button
  var warm = function (ev) { if (ev.target.closest && ev.target.closest('.law-btn')) loadLib().catch(function () {}); };
  document.addEventListener('pointerover', warm, { passive: true });
  document.addEventListener('focusin', warm);
  document.addEventListener('touchstart', warm, { passive: true });
})();
