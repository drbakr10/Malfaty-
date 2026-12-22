/* app.js — v7: data/json unwrap + images/data organization + live preview & slide editor */
(() => {
  'use strict';

  const PROXY_URL = 'https://malafaty-proxy.bakrelshaar.workers.dev';
  const REQUEST_TIMEOUT_MS = 120000;

  const I18N = {
    ar: {
      dir: 'rtl',
      appTitle: 'ملفاتي',
      langToggle: 'EN',
      installBtn: '⬇ تثبيت',
      whatToCreate: 'ماذا تريد أن تُنشئ؟',
      labelPptx: 'عرض تقديمي',
      labelDocx: 'مستند',
      labelXlsx: 'جدول بيانات',
      promptLabel: 'الوصف أو الموضوع',
      promptPlaceholderPptx: 'اكتب موضوع العرض التقديمي...',
      promptPlaceholderDocx: 'اكتب موضوع المستند أو التقرير...',
      promptPlaceholderXlsx: 'اكتب وصف جدول البيانات والأعمدة المطلوبة...',
      sourceDataLabel: 'بيانات / نصوص جاهزة لتنظيمها (اختياري)',
      sourceDataPlaceholder: 'الصق نقاط، جدول، أو بيانات خام ليقوم الموقع بتنظيمها داخل الشرائح...',
      uploadTitle: 'صور لإضافتها في العرض',
      uploadHint: 'يمكنك رفع صور وسيتم توزيعها تلقائياً على الشرائح مع إمكانية تغييرها في المعاينة.',
      uploadBtnText: 'اختر صور',
      dirLabel: 'اتجاه الملف',
      optRtl: 'من اليمين لليسار (RTL)',
      optLtr: 'من اليسار لليمين (LTR)',
      slidesCountLabel: 'عدد الشرائح المقترح',
      generateBtn: 'توليد ومعاينة النتيجة',
      organizeLocalBtn: 'تنظيم البيانات والصور محلياً',
      previewTitle: 'معاينة وتعديل العرض قبل التحميل',
      previewSubtitle: 'عدّل أي شريحة مباشرة ثم اضغط تحميل الملف النهائي.',
      downloadFinalBtn: 'تحميل الملف النهائي',
      assignUploadedImgBtn: 'ربط آخر صورة مرفوعة',
      clearSlideImgBtn: 'إزالة الصورة',
      addSlideBtn: '+ شريحة جديدة',
      deleteSlideBtn: 'حذف الشريحة',
      footerCredit: 'Created by Abu Bakr El-Shaar',
      statusEmpty: 'اكتب وصف الموضوع أو الصق بيانات لتنظيمها أولاً.',
      statusNoGen: 'تعذر تحميل generators.js.',
      statusWorking: 'جاري توليد البنية وتحضير المعاينة...',
      statusOrganized: 'تم تنظيم البيانات والصور في المعاينة. يمكنك التعديل ثم التحميل.',
      statusDone: 'تم إنشاء الملف وتحميله بنجاح.',
      statusTimeout: 'انتهت مهلة الاتصال بالخادم (120 ثانية). جرّب تقليل عدد الشرائح أو استخدام التنظيم المحلي.',
      statusInstallHelp: 'لتثبيت التطبيق: افتح قائمة المتصفح (⋮ أو المشاركة) واختر "تثبيت التطبيق" أو "إضافة إلى الشاشة الرئيسية".',
      statusInstalled: 'التطبيق مثبت بالفعل على جهازك.',
      statusGenericErr: 'حدث خطأ أثناء التوليد.',
      statusMinSlide: 'يجب أن يحتوي العرض على شريحة واحدة على الأقل.',
      statusNoImages: 'ارفع صورة واحدة على الأقل أولاً.',
    },
    en: {
      dir: 'ltr',
      appTitle: 'Malafaty',
      langToggle: 'عربي',
      installBtn: '⬇ Install',
      whatToCreate: 'What would you like to create?',
      labelPptx: 'Presentation',
      labelDocx: 'Document',
      labelXlsx: 'Spreadsheet',
      promptLabel: 'Topic or Description',
      promptPlaceholderPptx: 'Describe your presentation topic...',
      promptPlaceholderDocx: 'Describe your document or report...',
      promptPlaceholderXlsx: 'Describe the spreadsheet and required columns...',
      sourceDataLabel: 'Raw Data / Notes to Organize (Optional)',
      sourceDataPlaceholder: 'Paste notes, facts, or raw data to organize into slides...',
      uploadTitle: 'Images to Include in Deck',
      uploadHint: 'Upload images to auto-distribute across slides and customize in preview.',
      uploadBtnText: 'Choose Images',
      dirLabel: 'File Direction',
      optRtl: 'Right to Left (RTL)',
      optLtr: 'Left to Right (LTR)',
      slidesCountLabel: 'Suggested Slides',
      generateBtn: 'Generate & Preview',
      organizeLocalBtn: 'Organize Data & Images Locally',
      previewTitle: 'Preview & Edit Before Download',
      previewSubtitle: 'Edit any slide directly, then download the final file.',
      downloadFinalBtn: 'Download Final File',
      assignUploadedImgBtn: 'Attach Latest Image',
      clearSlideImgBtn: 'Remove Image',
      addSlideBtn: '+ Add Slide',
      deleteSlideBtn: 'Delete Slide',
      footerCredit: 'Created by Abu Bakr El-Shaar',
      statusEmpty: 'Enter a topic or paste data first.',
      statusNoGen: 'Failed to load generators.js.',
      statusWorking: 'Generating structure and preview...',
      statusOrganized: 'Data and images organized in preview. Edit and download.',
      statusDone: 'File generated and downloaded successfully.',
      statusTimeout: 'Server request timed out (120s). Try fewer slides or local organization.',
      statusInstallHelp: 'To install: open browser menu (⋮ or Share) and select "Install app" or "Add to Home Screen".',
      statusInstalled: 'App is already installed on your device.',
      statusGenericErr: 'An error occurred during generation.',
      statusMinSlide: 'At least one slide is required.',
      statusNoImages: 'Upload at least one image first.',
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

  let uploadedImages = []; // [{ name, dataUrl }]
  let draftDeck = null;    // { title, subtitle, direction, theme, slides: [...] }
  let activeSlideIdx = 0;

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
    document.querySelectorAll('.kind-btn').forEach((btn) => {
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
      installBtn: dict.installBtn,
      whatToCreate: dict.whatToCreate,
      labelPptx: dict.labelPptx,
      labelDocx: dict.labelDocx,
      labelXlsx: dict.labelXlsx,
      promptLabel: dict.promptLabel,
      sourceDataLabel: dict.sourceDataLabel,
      uploadTitle: dict.uploadTitle,
      uploadHint: dict.uploadHint,
      uploadBtnText: dict.uploadBtnText,
      dirLabel: dict.dirLabel,
      optRtl: dict.optRtl,
      optLtr: dict.optLtr,
      slidesCountLabel: dict.slidesCountLabel,
      generateBtn: dict.generateBtn,
      organizeLocalBtn: dict.organizeLocalBtn,
      previewTitle: dict.previewTitle,
      previewSubtitle: dict.previewSubtitle,
      downloadFinalBtn: dict.downloadFinalBtn,
      assignUploadedImgBtn: dict.assignUploadedImgBtn,
      clearSlideImgBtn: dict.clearSlideImgBtn,
      addSlideBtn: dict.addSlideBtn,
      deleteSlideBtn: dict.deleteSlideBtn,
      footerCredit: dict.footerCredit,
    };
    Object.keys(map).forEach((id) => {
      const el = $(id);
      if (el) el.textContent = map[id];
    });
    const srcInput = $('sourceDataInput');
    if (srcInput) srcInput.placeholder = dict.sourceDataPlaceholder;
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

  function unwrapProxyPayload(data) {
    if (!data) return null;
    if (data?.data && typeof data.data === 'object') return data.data;
    if (typeof data?.json === 'string') return extractJsonObject(data.json);
    const content =
      data?.text ?? data?.output ?? data?.response ?? data?.content ?? data?.choices?.[0]?.message?.content ?? data;
    return typeof content === 'string' ? extractJsonObject(content) : content;
  }

  function buildLocalDeck(topic, rawData, direction, slideCount) {
    const lines = String(rawData || '')
      .split(/\r?\n/)
      .map((s) => s.trim())
      .filter(Boolean);

    const chunks = [];
    const targetSlides = Math.max(2, Math.min(12, Number(slideCount) || 5));
    if (lines.length > 0) {
      const perSlide = Math.max(1, Math.ceil(lines.length / targetSlides));
      for (let i = 0; i < lines.length; i += perSlide) {
        chunks.push(lines.slice(i, i + perSlide));
      }
    } else {
      for (let i = 0; i < targetSlides; i++) {
        chunks.push([`${topic || 'Presentation'} — Point ${i + 1}`]);
      }
    }

    const slides = chunks.map((bullets, idx) => ({
      title: idx === 0 ? (topic || 'Overview') : `${topic || 'Section'} (${idx + 1})`,
      layout: idx === 0 ? 'highlight' : 'bullets',
      bullets,
      notes: '',
      imageDataUrl: uploadedImages[idx % uploadedImages.length]?.dataUrl || ''
    }));

    return {
      title: topic || 'Malafaty Presentation',
      subtitle: direction === 'rtl' ? 'عرض منظم تلقائياً' : 'Organized Presentation',
      direction,
      theme: { primary: '#6366F1', background: '#0F172A' },
      slides
    };
  }

  function attachUploadedImages(deck) {
    if (!deck || !Array.isArray(deck.slides) || !uploadedImages.length) return deck;
    deck.slides.forEach((slide, idx) => {
      if (!slide.imageDataUrl && uploadedImages[idx]) {
        slide.imageDataUrl = uploadedImages[idx].dataUrl;
      }
    });
    return deck;
  }

  function renderThumbs() {
    const box = $('thumbsContainer');
    if (!box) return;
    box.innerHTML = '';
    uploadedImages.forEach((img, i) => {
      const wrap = document.createElement('div');
      wrap.className = 'thumb-item';
      const im = document.createElement('img');
      im.src = img.dataUrl;
      im.alt = img.name;
      const rm = document.createElement('button');
      rm.type = 'button';
      rm.className = 'thumb-remove';
      rm.textContent = '×';
      rm.addEventListener('click', () => {
        uploadedImages.splice(i, 1);
        renderThumbs();
      });
      wrap.appendChild(im);
      wrap.appendChild(rm);
      box.appendChild(wrap);
    });
  }

  function renderPreview() {
    const card = $('previewCard');
    if (!card || !draftDeck || !Array.isArray(draftDeck.slides) || !draftDeck.slides.length) {
      if (card) card.hidden = true;
      return;
    }
    card.hidden = false;
    activeSlideIdx = Math.max(0, Math.min(draftDeck.slides.length - 1, activeSlideIdx));
    const slide = draftDeck.slides[activeSlideIdx];

    const tabs = $('slideTabs');
    tabs.innerHTML = '';
    draftDeck.slides.forEach((s, idx) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'slide-tab' + (idx === activeSlideIdx ? ' active' : '');
      btn.textContent = `${idx + 1}. ${(s.title || 'Slide').slice(0, 22)}`;
      btn.addEventListener('click', () => {
        activeSlideIdx = idx;
        renderPreview();
      });
      tabs.appendChild(btn);
    });

    const canvas = $('slideCanvas');
    canvas.className = 'slide-canvas ' + (draftDeck.direction === 'rtl' ? 'rtl' : 'ltr');
    canvas.style.background = draftDeck.theme?.background || '#0F172A';

    const bulletsHtml = (slide.bullets || [])
      .map((b) => `<li>${escapeHtml(b)}</li>`)
      .join('');
    const imgHtml = slide.imageDataUrl
      ? `<img class="slide-img" src="${slide.imageDataUrl}" alt="Slide image" />`
      : '';

    canvas.innerHTML = `
      <div>
        <h3>${escapeHtml(slide.title || '')}</h3>
        <div class="sub">${escapeHtml(draftDeck.title || '')}</div>
        <ul>${bulletsHtml}</ul>
      </div>
      ${imgHtml}
    `;

    $('editSlideTitle').value = slide.title || '';
    $('editSlideBullets').value = (slide.bullets || []).join('\n');
    $('editSlideNotes').value = slide.notes || '';
  }

  function escapeHtml(str) {
    return String(str || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function syncEditorToSlide() {
    if (!draftDeck || !draftDeck.slides[activeSlideIdx]) return;
    const s = draftDeck.slides[activeSlideIdx];
    s.title = $('editSlideTitle').value.trim();
    s.bullets = $('editSlideBullets').value
      .split(/\r?\n/)
      .map((x) => x.trim())
      .filter(Boolean);
    s.notes = $('editSlideNotes').value.trim();
    renderPreview();
  }

  async function requestStructure(kind, prompt, direction, sourceData, slideCount) {
    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(), REQUEST_TIMEOUT_MS);
    try {
      const baseSystem = window.Generators.systemPrompt(kind, direction);
      const extra = [];
      if (slideCount) extra.push(`Target slides: ${slideCount}.`);
      if (sourceData) extra.push(`Use and organize this source data:\n${sourceData}`);
      const system = extra.length ? `${baseSystem}\n${extra.join('\n')}` : baseSystem;

      const res = await fetch(PROXY_URL, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        signal: ctrl.signal,
        body: JSON.stringify({ prompt, system, direction, format: kind }),
      });
      const data = await res.json().catch(() => ({}));
      if (!res.ok) throw new Error(data?.error || data?.message || 'HTTP ' + res.status);
      return unwrapProxyPayload(data);
    } finally {
      clearTimeout(timer);
    }
  }

  async function handleGeneratePreview() {
    const prompt = String($('promptInput')?.value || '').trim();
    const sourceData = String($('sourceDataInput')?.value || '').trim();
    const direction = $('directionSelect')?.value === 'ltr' ? 'ltr' : 'rtl';
    const slideCount = Number($('slidesCountSelect')?.value || 5);
    const genBtn = $('generateBtn');

    if (!prompt && !sourceData) return setStatus(t('statusEmpty'), 'error');
    if (!window.Generators) return setStatus(t('statusNoGen'), 'error');

    if (currentKind !== 'pptx') {
      if (genBtn) genBtn.disabled = true;
      setStatus(t('statusWorking'));
      try {
        const rawObj = await requestStructure(currentKind, prompt || sourceData, direction, sourceData, slideCount);
        const validated = window.Generators.validate(currentKind, rawObj, direction);
        await window.Generators.generate(currentKind, validated);
        setStatus(t('statusDone'), 'ok');
      } catch (err) {
        setStatus(err?.name === 'AbortError' ? t('statusTimeout') : (err?.message || t('statusGenericErr')), 'error');
      } finally {
        if (genBtn) genBtn.disabled = false;
      }
      return;
    }

    if (genBtn) genBtn.disabled = true;
    setStatus(t('statusWorking'));
    try {
      const rawObj = await requestStructure('pptx', prompt || sourceData, direction, sourceData, slideCount);
      const validated = window.Generators.validate('pptx', rawObj, direction);
      draftDeck = attachUploadedImages({ ...validated, direction });
      activeSlideIdx = 0;
      renderPreview();
      setStatus(t('statusOrganized'), 'ok');
    } catch (err) {
      setStatus(err?.name === 'AbortError' ? t('statusTimeout') : (err?.message || t('statusGenericErr')), 'error');
    } finally {
      if (genBtn) genBtn.disabled = false;
    }
  }

  function handleOrganizeLocal() {
    const prompt = String($('promptInput')?.value || '').trim();
    const sourceData = String($('sourceDataInput')?.value || '').trim();
    const direction = $('directionSelect')?.value === 'ltr' ? 'ltr' : 'rtl';
    const slideCount = Number($('slidesCountSelect')?.value || 5);
    if (!prompt && !sourceData && !uploadedImages.length) {
      return setStatus(t('statusEmpty'), 'error');
    }
    setKind('pptx');
    draftDeck = buildLocalDeck(prompt, sourceData, direction, slideCount);
    activeSlideIdx = 0;
    renderPreview();
    setStatus(t('statusOrganized'), 'ok');
  }

  async function handleDownloadFinal() {
    if (!draftDeck || !window.Generators) return;
    const btn = $('downloadFinalBtn');
    if (btn) btn.disabled = true;
    setStatus(t('statusWorking'));
    try {
      const validated = window.Generators.validate('pptx', draftDeck, draftDeck.direction || 'rtl');
      await window.Generators.generate('pptx', validated);
      setStatus(t('statusDone'), 'ok');
    } catch (err) {
      setStatus(err?.message || t('statusGenericErr'), 'error');
    } finally {
      if (btn) btn.disabled = false;
    }
  }

  document.addEventListener('change', (e) => {
    if (e.target && e.target.id === 'imageFilesInput') {
      const files = Array.from(e.target.files || []);
      files.forEach((file) => {
        const reader = new FileReader();
        reader.onload = () => {
          uploadedImages.push({ name: file.name, dataUrl: String(reader.result || '') });
          renderThumbs();
          if (draftDeck) {
            attachUploadedImages(draftDeck);
            renderPreview();
          }
        };
        reader.readAsDataURL(file);
      });
    }
  });

  ['editSlideTitle', 'editSlideBullets', 'editSlideNotes'].forEach((id) => {
    document.addEventListener('input', (e) => {
      if (e.target && e.target.id === id) syncEditorToSlide();
    });
  });

  document.addEventListener('click', (e) => {
    const kindBtn = e.target.closest('.kind-btn');
    if (kindBtn) return setKind(kindBtn.getAttribute('data-kind'));
    if (e.target.closest('#langToggle')) return applyLanguage(currentLang === 'ar' ? 'en' : 'ar');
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
    if (e.target.closest('#generateBtn')) return handleGeneratePreview();
    if (e.target.closest('#organizeLocalBtn')) return handleOrganizeLocal();
    if (e.target.closest('#downloadFinalBtn')) return handleDownloadFinal();

    if (e.target.closest('#assignUploadedImgBtn')) {
      if (!uploadedImages.length) return setStatus(t('statusNoImages'), 'error');
      if (draftDeck && draftDeck.slides[activeSlideIdx]) {
        draftDeck.slides[activeSlideIdx].imageDataUrl = uploadedImages[uploadedImages.length - 1].dataUrl;
        renderPreview();
      }
      return;
    }
    if (e.target.closest('#clearSlideImgBtn')) {
      if (draftDeck && draftDeck.slides[activeSlideIdx]) {
        draftDeck.slides[activeSlideIdx].imageDataUrl = '';
        renderPreview();
      }
      return;
    }
    if (e.target.closest('#addSlideBtn')) {
      if (!draftDeck) return;
      draftDeck.slides.push({
        title: currentLang === 'ar' ? 'شريحة جديدة' : 'New Slide',
        layout: 'bullets',
        bullets: [currentLang === 'ar' ? 'نقطة رئيسية' : 'Key point'],
        notes: '',
        imageDataUrl: ''
      });
      activeSlideIdx = draftDeck.slides.length - 1;
      renderPreview();
      return;
    }
    if (e.target.closest('#deleteSlideBtn')) {
      if (!draftDeck) return;
      if (draftDeck.slides.length <= 1) return setStatus(t('statusMinSlide'), 'error');
      draftDeck.slides.splice(activeSlideIdx, 1);
      activeSlideIdx = Math.max(0, activeSlideIdx - 1);
      renderPreview();
    }
  });

  // Theme switch with scrub + click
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
