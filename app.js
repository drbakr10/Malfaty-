/* app.js — v6: Event delegation + install button + footer credit + smooth scrub */
(() => {
  'use strict';

  const PROXY_URL = 'https://malafaty-proxy.bakrelshaar.workers.dev';
  const REQUEST_TIMEOUT_MS = 60000;

  const I18N = {
    ar: {
      dir: 'rtl',
      appTitle: 'ملفاتي',
      langToggle: 'EN',
      whatToCreate: 'ماذا تريد أن تُنشئ؟',
      labelPptx: 'عرض تقديمي',
      labelDocx: 'مستند',
      labelXlsx: 'جدول بيانات',
      promptLabel: 'الوصف أو الموضوع',
      promptPlaceholderPptx: 'اكتب موضوع العرض التقديمي...',
      promptPlaceholderDocx: 'اكتب موضوع المستند أو التقرير...',
      promptPlaceholderXlsx: 'اكتب وصف جدول البيانات والأعمدة المطلوبة...',
      dirLabel: 'اتجاه الملف',
      optRtl: 'من اليمين لليسار (RTL)',
      optLtr: 'من اليسار لليمين (LTR)',
      installBtn: 'تثبيت التطبيق',
      generateBtn: 'توليد وتحميل الملف',
      footerCredit: 'Created by Abu Bakr El-Shaar',
      statusEmpty: 'اكتب وصف الموضوع أولاً.',
      statusNoGen: 'تعذر تحميل generators.js.',
      statusWorking: 'جاري توليد البنية وتحضير الملف...',
      statusDone: 'تم إنشاء الملف وتحميله بنجاح.',
      statusTimeout: 'انتهت مهلة الاتصال بالخادم.',
      statusInstallHelp: 'لتثبيت التطبيق: افتح قائمة المتصفح (⋮ أو زر المشاركة) واختر "تثبيت التطبيق" أو "إضافة إلى الشاشة الرئيسية".',
      statusInstalled: 'التطبيق مثبت بالفعل على جهازك.',
      statusGenericErr: 'حدث خطأ أثناء التوليد.',
    },
    en: {
      dir: 'ltr',
      appTitle: 'Malafaty',
      langToggle: 'عربي',
      whatToCreate: 'What would you like to create?',
      labelPptx: 'Presentation',
      labelDocx: 'Document',
      labelXlsx: 'Spreadsheet',
      promptLabel: 'Topic or Description',
      promptPlaceholderPptx: 'Describe your presentation topic...',
      promptPlaceholderDocx: 'Describe your document or report...',
      promptPlaceholderXlsx: 'Describe the spreadsheet and required columns...',
      dirLabel: 'File Direction',
      optRtl: 'Right to Left (RTL)',
      optLtr: 'Left to Right (LTR)',
      installBtn: 'Install App',
      generateBtn: 'Generate & Download',
      footerCredit: 'Created by Abu Bakr El-Shaar',
      statusEmpty: 'Please enter a topic or description first.',
      statusNoGen: 'Failed to load generators.js.',
      statusWorking: 'Generating structure and building file...',
      statusDone: 'File created and downloaded successfully.',
      statusTimeout: 'Server request timed out.',
      statusInstallHelp: 'To install: open your browser menu (⋮ or Share) and select "Install app" or "Add to Home Screen".',
      statusInstalled: 'The app is already installed on your device.',
      statusGenericErr: 'An error occurred during generation.',
    }
  };

  const supportsColorMix =
    typeof CSS !== 'undefined' &&
    typeof CSS.supports === 'function' &&
    CSS.supports('background', 'color-mix(in srgb, red 50%, blue)');

  let currentKind = 'pptx';
  let currentLang = localStorage.getItem('malafaty_lang') === 'en' ? 'en' : 'ar';
  let deferredPrompt = null;

  let isLight = localStorage.getItem('malafaty_theme') === 'light';
  let currentT = isLight ? 1 : 0;

  function $(id) { return document.getElementById(id); }
  function t(key) { return (I18N[currentLang] && I18N[currentLang][key]) || I18N.ar[key] || key; }

  function setStatus(msg, type = '') {
    const box = $('statusBox');
    if (!box) return;
    box.hidden = !msg;
    box.textContent = msg || '';
    box.className = 'status' + (type ? ' ' + type : '');
  }

  function setKind(kind) {
    currentKind = (kind === 'docx' || kind === 'xlsx') ? kind : 'pptx';
    const btns = document.querySelectorAll('.kind-btn');
    btns.forEach((btn) => {
      const active = btn.getAttribute('data-kind') === currentKind;
      btn.classList.toggle('active', active);
      btn.setAttribute('data-active', active ? 'true' : 'false');
      btn.setAttribute('aria-selected', active ? 'true' : 'false');
    });
    const input = $('promptInput');
    if (input) {
      if (currentKind === 'docx') input.placeholder = t('promptPlaceholderDocx');
      else if (currentKind === 'xlsx') input.placeholder = t('promptPlaceholderXlsx');
      else input.placeholder = t('promptPlaceholderPptx');
    }
  }

  function applyThemeProgress(val) {
    const clamped = Math.max(0, Math.min(1, val));
    document.documentElement.style.setProperty('--theme-t', clamped.toFixed(4));
    const lightNow = clamped >= 0.5;
    if (!supportsColorMix) {
      document.documentElement.classList.toggle('light-fallback', lightNow);
    } else {
      document.documentElement.classList.remove('light-fallback');
    }
    const btn = $('themeToggle');
    if (btn) {
      btn.setAttribute('aria-checked', String(!lightNow));
      btn.dataset.state = lightNow ? 'light' : 'dark';
    }
  }

  function commitTheme(nextLight) {
    isLight = Boolean(nextLight);
    currentT = isLight ? 1 : 0;
    document.documentElement.classList.remove('theme-scrubbing');
    applyThemeProgress(currentT);
    localStorage.setItem('malafaty_theme', isLight ? 'light' : 'dark');
  }

  function applyLanguage(lang) {
    currentLang = lang === 'en' ? 'en' : 'ar';
    localStorage.setItem('malafaty_lang', currentLang);
    const dict = I18N[currentLang];
    document.documentElement.lang = currentLang;
    document.documentElement.dir = dict.dir;

    const map = {
      appTitle: dict.appTitle,
      langToggle: dict.langToggle,
      whatToCreate: dict.whatToCreate,
      labelPptx: dict.labelPptx,
      labelDocx: dict.labelDocx,
      labelXlsx: dict.labelXlsx,
      promptLabel: dict.promptLabel,
      dirLabel: dict.dirLabel,
      optRtl: dict.optRtl,
      optLtr: dict.optLtr,
      installBtn: dict.installBtn,
      generateBtn: dict.generateBtn,
      footerCredit: dict.footerCredit,
    };
    Object.keys(map).forEach((id) => {
      const el = $(id);
      if (el) el.textContent = map[id];
    });
    const dirSelect = $('directionSelect');
    if (dirSelect) dirSelect.value = currentLang === 'en' ? 'ltr' : 'rtl';
    setKind(currentKind);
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

  async function requestStructure(kind, prompt, direction) {
    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(), REQUEST_TIMEOUT_MS);
    try {
      const system = window.Generators.systemPrompt(kind, direction);
      const res = await fetch(PROXY_URL, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        signal: ctrl.signal,
        body: JSON.stringify({ prompt, system, direction, format: kind }),
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok) throw new Error(data?.error || data?.message || 'HTTP ' + res.status);
      const content =
        data?.text ?? data?.output ?? data?.response ?? data?.content ?? data?.choices?.[0]?.message?.content ?? data;
      return typeof content === 'string' ? extractJsonObject(content) : content;
    } finally {
      clearTimeout(timer);
    }
  }

  async function handleGenerate() {
    const input = $('promptInput');
    const dirSelect = $('directionSelect');
    const genBtn = $('generateBtn');
    const prompt = String(input?.value || '').trim();
    const direction = dirSelect?.value === 'ltr' ? 'ltr' : 'rtl';

    if (!prompt) return setStatus(t('statusEmpty'), 'error');
    if (!window.Generators) return setStatus(t('statusNoGen'), 'error');

    if (genBtn) genBtn.disabled = true;
    setStatus(t('statusWorking'));

    try {
      const rawObj = await requestStructure(currentKind, prompt, direction);
      const validated = window.Generators.validate(currentKind, rawObj, direction);
      await window.Generators.generate(currentKind, validated);
      setStatus(t('statusDone'), 'ok');
    } catch (err) {
      const msg = err?.name === 'AbortError' ? t('statusTimeout') : (err?.message || t('statusGenericErr'));
      setStatus(msg, 'error');
    } finally {
      if (genBtn) genBtn.disabled = false;
    }
  }

  document.addEventListener('click', (e) => {
    const kindBtn = e.target.closest('.kind-btn');
    if (kindBtn) {
      setKind(kindBtn.getAttribute('data-kind'));
      return;
    }
    if (e.target.closest('#langToggle')) {
      applyLanguage(currentLang === 'ar' ? 'en' : 'ar');
      return;
    }
    if (e.target.closest('#installBtn')) {
      const isStandalone =
        window.matchMedia('(display-mode: standalone)').matches ||
        window.navigator.standalone === true;
      if (isStandalone) return setStatus(t('statusInstalled'), 'ok');
      if (deferredPrompt) {
        deferredPrompt.prompt();
        deferredPrompt.userChoice.catch(() => {});
        deferredPrompt = null;
      } else {
        setStatus(t('statusInstallHelp'));
      }
      return;
    }
    if (e.target.closest('#generateBtn')) {
      handleGenerate();
    }
  });

  let dragging = false;
  let moved = false;
  let startX = 0;
  let startT = currentT;
  let skipNextClick = false;

  document.addEventListener('pointerdown', (e) => {
    const btn = e.target.closest('#themeToggle');
    if (!btn) return;
    if (e.pointerType === 'mouse' && e.button !== 0) return;
    dragging = true;
    moved = false;
    startX = e.clientX;
    startT = currentT;
    try { btn.setPointerCapture(e.pointerId); } catch (_) {}
  });

  document.addEventListener('pointermove', (e) => {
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

  const finishThemePointer = (e) => {
    if (!dragging) return;
    dragging = false;
    const btn = $('themeToggle');
    try { if (btn && e && e.pointerId != null) btn.releasePointerCapture(e.pointerId); } catch (_) {}
    if (moved) {
      skipNextClick = true;
      commitTheme(currentT >= 0.5);
      setTimeout(() => { skipNextClick = false; }, 250);
    } else {
      skipNextClick = true;
      commitTheme(!isLight);
      setTimeout(() => { skipNextClick = false; }, 250);
    }
  };

  document.addEventListener('pointerup', finishThemePointer);
  document.addEventListener('pointercancel', finishThemePointer);

  document.addEventListener('click', (e) => {
    const btn = e.target.closest('#themeToggle');
    if (!btn || skipNextClick) return;
    commitTheme(!isLight);
  });

  window.addEventListener('beforeinstallprompt', (e) => {
    e.preventDefault();
    deferredPrompt = e;
  });

  window.addEventListener('appinstalled', () => {
    deferredPrompt = null;
    setStatus(t('statusInstalled'), 'ok');
  });

  applyLanguage(currentLang);
  applyThemeProgress(currentT);
})();
