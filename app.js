/* app.js — منطق واجهة ملفاتي والاتصال بالـ Cloudflare Worker */
(() => {
  'use strict';

  const PROXY_URL = 'https://malafaty-proxy.bakrelshaar.workers.dev';
  const REQUEST_TIMEOUT_MS = 60000;

  const els = {
    themeToggle: document.getElementById('themeToggle'),
    kindBtns: [...document.querySelectorAll('.kind-btn')],
    promptInput: document.getElementById('promptInput'),
    directionSelect: document.getElementById('directionSelect'),
    generateBtn: document.getElementById('generateBtn'),
    statusBox: document.getElementById('statusBox'),
    installBtn: document.getElementById('installBtn'),
  };

  let currentKind = 'pptx';
  let deferredPrompt = null;

  function setStatus(msg, type = '') {
    if (!els.statusBox) return;
    els.statusBox.hidden = !msg;
    els.statusBox.textContent = msg || '';
    els.statusBox.className = `status ${type}`.trim();
  }

  function extractJsonObject(text) {
    const raw = String(text || '').trim();
    if (!raw) return null;
    const stripped = raw.replace(/^```(?:json)?\s*/i, '').replace(/\s*```$/i, '').trim();
    try {
      return JSON.parse(stripped);
    } catch (_) {
      const first = stripped.indexOf('{');
      const last = stripped.lastIndexOf('}');
      if (first !== -1 && last > first) {
        return JSON.parse(stripped.slice(first, last + 1));
      }
      throw new Error('تعذر قراءة JSON من استجابة النموذج.');
    }
  }

  function applyThemeProgress(t) {
    const clamped = Math.max(0, Math.min(1, t));
    document.documentElement.style.setProperty('--theme-t', clamped.toFixed(4));
    const isLight = clamped >= 0.5;
    document.body.classList.toggle('light', isLight);
    if (els.themeToggle) {
      els.themeToggle.setAttribute('aria-checked', String(!isLight));
      els.themeToggle.dataset.state = isLight ? 'light' : 'dark';
    }
  }

  function initTheme() {
    const btn = els.themeToggle;
    if (!btn) return;

    const saved = localStorage.getItem('malafaty_theme');
    let isLight = saved === 'light';
    let currentT = isLight ? 1 : 0;

    btn.classList.add('snapping');
    applyThemeProgress(currentT);

    let dragging = false;
    let moved = false;
    let startX = 0;
    let startT = currentT;
    let suppressClick = false;

    const commitTheme = (nextLight) => {
      isLight = Boolean(nextLight);
      currentT = isLight ? 1 : 0;
      btn.classList.add('snapping');
      document.documentElement.classList.remove('theme-scrubbing');
      applyThemeProgress(currentT);
      localStorage.setItem('malafaty_theme', isLight ? 'light' : 'dark');
    };

    btn.addEventListener('pointerdown', (e) => {
      if (e.button !== 0 && e.pointerType === 'mouse') return;
      dragging = true;
      moved = false;
      startX = e.clientX;
      startT = currentT;
      btn.classList.remove('snapping');
      try { btn.setPointerCapture(e.pointerId); } catch (_) {}
    });

    btn.addEventListener('pointermove', (e) => {
      if (!dragging) return;
      const dx = e.clientX - startX;
      if (!moved && Math.abs(dx) > 5) {
        moved = true;
        document.documentElement.classList.add('theme-scrubbing');
      }
      if (!moved) return;
      currentT = Math.max(0, Math.min(1, startT + dx / 34));
      applyThemeProgress(currentT);
    });

    const finishDrag = (e) => {
      if (!dragging) return;
      dragging = false;
      try { if (e && e.pointerId != null) btn.releasePointerCapture(e.pointerId); } catch (_) {}
      if (moved) {
        suppressClick = true;
        commitTheme(currentT >= 0.5);
        setTimeout(() => { suppressClick = false; }, 0);
      } else {
        commitTheme(!isLight);
      }
    };

    btn.addEventListener('pointerup', finishDrag);
    btn.addEventListener('pointercancel', finishDrag);

    // Fallback for keyboard / accessibility activation
    btn.addEventListener('click', (e) => {
      if (suppressClick || e.detail > 0) return;
      commitTheme(!isLight);
    });
  }

  function initKindSelector() {
    els.kindBtns.forEach((btn) => {
      btn.addEventListener('click', () => {
        currentKind = btn.dataset.kind || 'pptx';
        els.kindBtns.forEach((b) => b.classList.toggle('active', b === btn));
      });
    });
  }

  function initInstallPrompt() {
    window.addEventListener('beforeinstallprompt', (e) => {
      e.preventDefault();
      deferredPrompt = e;
      if (els.installBtn) els.installBtn.hidden = false;
    });

    els.installBtn?.addEventListener('click', async () => {
      if (!deferredPrompt) return;
      deferredPrompt.prompt();
      await deferredPrompt.userChoice.catch(() => {});
      deferredPrompt = null;
      els.installBtn.hidden = true;
    });
  }

  async function requestStructure(kind, prompt, direction) {
    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(), REQUEST_TIMEOUT_MS);
    try {
      const system = window.Generators.systemPrompt(kind, direction);
      const res = await fetch(PROXY_URL, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        signal: ctrl.signal,
        body: JSON.stringify({
          prompt,
          system,
          direction,
          format: kind,
        }),
      });

      const data = await res.json().catch(() => ({}));
      if (!res.ok) {
        throw new Error(data?.error || data?.message || `HTTP ${res.status}`);
      }

      const content =
        data?.text ??
        data?.output ??
        data?.response ??
        data?.content ??
        data?.choices?.[0]?.message?.content ??
        data;

      return typeof content === 'string' ? extractJsonObject(content) : content;
    } finally {
      clearTimeout(timer);
    }
  }

  async function handleGenerate() {
    const prompt = String(els.promptInput?.value || '').trim();
    const direction = els.directionSelect?.value === 'ltr' ? 'ltr' : 'rtl';

    if (!prompt) {
      setStatus('اكتب وصف الموضوع أولاً.', 'error');
      return;
    }
    if (!window.Generators) {
      setStatus('تعذر تحميل generators.js.', 'error');
      return;
    }

    els.generateBtn.disabled = true;
    setStatus('جاري توليد البنية وتحضير الملف...');

    try {
      const rawObj = await requestStructure(currentKind, prompt, direction);
      const validated = window.Generators.validate(currentKind, rawObj, direction);
      await window.Generators.generate(currentKind, validated);
      setStatus('تم إنشاء الملف وتحميله بنجاح.', 'ok');
    } catch (err) {
      const msg =
        err?.name === 'AbortError'
          ? 'انتهت مهلة الاتصال بالخادم.'
          : err?.message || 'حدث خطأ أثناء التوليد.';
      setStatus(msg, 'error');
    } finally {
      els.generateBtn.disabled = false;
    }
  }

  initTheme();
  initKindSelector();
  initInstallPrompt();
  els.generateBtn?.addEventListener('click', handleGenerate);
})();
