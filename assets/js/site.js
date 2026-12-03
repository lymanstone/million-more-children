/* Page behaviour: scroll reveal, accordions, footnote popovers, lazy charts. */
(function () {
  'use strict';
  var $ = function (s, r) { return (r || document).querySelector(s); };
  var $$ = function (s, r) { return Array.prototype.slice.call((r || document).querySelectorAll(s)); };
  var reduce = window.matchMedia && matchMedia('(prefers-reduced-motion: reduce)').matches;
  var chartsOn = !!(window.echarts && window.FIGS && window.IFSCharts);
  if (chartsOn) document.documentElement.classList.add('charts-on');

  /* ---------------- scroll reveal */
  var revealIO = 'IntersectionObserver' in window ? new IntersectionObserver(function (entries) {
    entries.forEach(function (e) {
      if (e.isIntersecting) { e.target.classList.add('in'); revealIO.unobserve(e.target); }
    });
  }, { rootMargin: '0px 0px -10% 0px', threshold: 0.06 }) : null;
  $$('.reveal').forEach(function (el) { revealIO ? revealIO.observe(el) : el.classList.add('in'); });

  /* ---------------- charts: draw when they scroll into view */
  var chartIO = chartsOn && 'IntersectionObserver' in window ? new IntersectionObserver(function (entries) {
    entries.forEach(function (e) {
      if (e.isIntersecting && e.target.clientWidth > 0) {
        chartIO.unobserve(e.target);
        window.IFSCharts.render(e.target);
      }
    });
  }, { rootMargin: '0px 0px -6% 0px', threshold: 0.12 }) : null;
  if (chartsOn) $$('figure.fig').forEach(function (f) { chartIO ? chartIO.observe(f) : window.IFSCharts.render(f); });

  /* ---------------- collapsibles */
  function setOpen(btn, open, opts) {
    var target = document.getElementById(btn.getAttribute('aria-controls'));
    if (!target) return;
    btn.setAttribute('aria-expanded', open ? 'true' : 'false');
    var li = btn.closest('.fix, .objection, .sub');
    if (li) li.classList.toggle('is-open', open);
    clearTimeout(target._t);
    if (open) {
      target.classList.add('open');
      target.removeAttribute('inert');
      // stop clipping only once the panel has really reached full height
      var settle = function () {
        var inner = target.firstElementChild;
        if (!target.classList.contains('open')) return;
        if (!inner || target.offsetHeight >= inner.scrollHeight - 1) target.classList.add('settled');
        else target._t = setTimeout(settle, 200);
      };
      target._t = setTimeout(settle, reduce ? 0 : 560);
      // charts inside now visible: let the observer pick them up (and force-draw if already in view)
      if (chartsOn) setTimeout(function () {
        $$('figure.fig', target).forEach(function (f) {
          if (!f.dataset.rendered) { chartIO ? (chartIO.unobserve(f), chartIO.observe(f)) : window.IFSCharts.render(f); }
        });
      }, reduce ? 0 : 280);
    } else {
      target.classList.remove('settled');
      target.classList.remove('open');
      target.setAttribute('inert', '');
    }
    if (open && !(opts && opts.noScroll)) {
      var r = btn.getBoundingClientRect();
      if (r.top < 70 || r.top > window.innerHeight * 0.55) {
        window.scrollTo({ top: window.scrollY + r.top - 80, behavior: reduce ? 'auto' : 'smooth' });
      }
    }
  }
  $$('.collapse').forEach(function (c) { if (!c.classList.contains('open')) c.setAttribute('inert', ''); });
  document.addEventListener('click', function (ev) {
    var btn = ev.target.closest('button[aria-controls]');
    if (!btn || btn.closest('.fig-legend')) return;
    var target = document.getElementById(btn.getAttribute('aria-controls'));
    if (!target || !target.classList.contains('collapse')) return;
    var open = btn.getAttribute('aria-expanded') !== 'true';
    setOpen(btn, open, { noScroll: btn.classList.contains('objections-toggle') });
    if (btn.classList.contains('objections-toggle')) {
      var sec = btn.closest('.objections');
      if (open) {
        $$('.objection', sec).forEach(function (li, i) { li.style.transitionDelay = (reduce ? 0 : 60 + i * 45) + 'ms'; });
        requestAnimationFrame(function () { sec.classList.add('opened'); });
      } else sec.classList.remove('opened');
    }
  });

  /* ---------------- open anything a #hash points into */
  function openTo(id) {
    var el = id && document.getElementById(id);
    if (!el) return;
    var c = el.closest('.collapse');
    var chain = [];
    while (c) { chain.unshift(c); c = c.parentElement && c.parentElement.closest('.collapse'); }
    chain.forEach(function (col) {
      var b = $('button[aria-controls="' + col.id + '"]');
      if (b && b.getAttribute('aria-expanded') !== 'true') {
        setOpen(b, true, { noScroll: true });
        if (b.classList.contains('objections-toggle')) b.closest('.objections').classList.add('opened');
      }
    });
    var head = el.matches('.fix, .objection') ? $('button', el) : null;
    if (head && head.getAttribute('aria-expanded') !== 'true') setOpen(head, true, { noScroll: true });
    setTimeout(function () { el.scrollIntoView({ behavior: reduce ? 'auto' : 'smooth', block: 'start' }); }, reduce ? 0 : 620);
  }
  if (location.hash.length > 1) setTimeout(function () { openTo(decodeURIComponent(location.hash.slice(1))); }, 200);
  window.addEventListener('hashchange', function () { openTo(decodeURIComponent(location.hash.slice(1))); });

  /* ---------------- top bar + progress */
  var bar = $('.progress span'), top = $('.topbar'), hero = $('.hero');
  var ticking = false;
  function onScroll() {
    ticking = false;
    var h = document.documentElement.scrollHeight - innerHeight;
    if (bar) bar.style.transform = 'scaleX(' + (h > 0 ? Math.min(1, scrollY / h) : 0) + ')';
    if (top && hero) top.classList.toggle('show', scrollY > hero.offsetHeight - 60);
  }
  window.addEventListener('scroll', function () { if (!ticking) { ticking = true; requestAnimationFrame(onScroll); } }, { passive: true });
  onScroll();

  /* ---------------- footnote popovers */
  var pop = $('#fn-pop'), current = null, hideT = null, pinned = false;
  function showNote(a) {
    var n = a.getAttribute('data-note');
    var li = document.getElementById('note-' + n);
    if (!li || !pop) return;
    clearTimeout(hideT);
    if (current && current !== a) current.setAttribute('aria-expanded', 'false');
    current = a; a.setAttribute('aria-expanded', 'true');
    pop.innerHTML = '<span class="fn-n">' + n + '</span>' + li.innerHTML;
    pop.hidden = false;
    var r = a.getBoundingClientRect();
    var pw = pop.offsetWidth, ph = pop.offsetHeight;
    var left = Math.min(Math.max(12, r.left + r.width / 2 - pw / 2), innerWidth - pw - 12);
    var above = r.top - ph - 10 > 64;
    var y = above ? r.top - ph - 10 : r.bottom + 10;
    pop.style.left = (left + scrollX) + 'px';
    pop.style.top = (y + scrollY) + 'px';
  }
  function hideNote(now) {
    clearTimeout(hideT);
    hideT = setTimeout(function () {
      if (pop) pop.hidden = true;
      if (current) current.setAttribute('aria-expanded', 'false');
      current = null;
    }, now ? 0 : 220);
  }
  document.addEventListener('click', function (ev) {
    var a = ev.target.closest('sup.fn a');
    if (a) {
      ev.preventDefault();
      if (current === a && !pop.hidden && pinned) { pinned = false; hideNote(true); }
      else { showNote(a); pinned = true; }
      return;
    }
    if (pop && !pop.hidden && !ev.target.closest('#fn-pop')) { pinned = false; hideNote(true); }
  });
  var fine = window.matchMedia && matchMedia('(hover: hover) and (pointer: fine)').matches;
  if (fine) {
    document.addEventListener('mouseover', function (ev) {
      var a = ev.target.closest && ev.target.closest('sup.fn a');
      if (a && !pinned) showNote(a);
      else if (ev.target.closest && ev.target.closest('#fn-pop')) clearTimeout(hideT);
    });
    document.addEventListener('mouseout', function (ev) {
      if (!pinned && ev.target.closest && (ev.target.closest('sup.fn a') || ev.target.closest('#fn-pop'))) hideNote(false);
    });
  }
  document.addEventListener('keydown', function (ev) { if (ev.key === 'Escape') { pinned = false; hideNote(true); } });
  window.addEventListener('resize', function () { pinned = false; hideNote(true); });
})();
