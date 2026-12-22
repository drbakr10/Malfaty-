/* app.js: الواجهة، المعاينة، الاتصال بالـ Worker، الثيم والسحب، والأمان */
(() => {
  'use strict';

  /* ========== الإعدادات ========== */
  const CONFIG = {
    WORKER_URL: 'https://malafaty-proxy.bakrelshaar.workers.dev',
    TOTAL_TIMEOUT_MS: 60000,    // المهلة الإجمالية للتوليد
    ATTEMPT_TIMEOUT_MS: 30000,  // المهلة لكل محاولة (أطول من SKILL لأن توليد الملفات أثقل)
    MAX_ATTEMPTS: 2,
  };
  const THEME_KEY = 'malafaty:theme';
  const OVERRIDE_KEY = 'malafaty:override';
  const THEME_COLORS = { light: '#EFEAFB', dark: '#17112E' };

  /* ========== عناصر الصفحة ========== */
  const $ = (id) => document.getElementById(id);
  const els = {
    prompt: $('prompt'),
    direction: $('direction'),
    generate: $('generateBtn'),
    download: $('downloadBtn'),
    refresh: $('refreshPreview'),
    status: $('status'),
    preview: $('preview'),
    json: $('jsonEditor'),
    toasts: $('toasts'),
    sw: $('themeSwitch'),
    metaTheme: $('meta-theme'),
    overrideBase: $('overrideBase'),
    overrideModel: $('overrideModel'),
    overrideKey: $('overrideKey'),
    saveSettings: $('saveSettings'),
    clearSettings: $('clearSettings'),
  };

  let current = null; // { kind, direction, data }
  let busy = false;

  /* ========== مساعد DOM آمن (لا innerHTML أبداً) ========== */
  function h(tag, attrs = {}, ...kids) {
    const node = document.createElement(tag);
    for (const [k, v] of Object.entries(attrs)) {
      if (v == null) continue;
      if (k === 'class') node.className = v;
      else node.setAttribute(k, v);
    }
    for (const kid of kids.flat()) {
      if (kid == null || kid === false) continue;
      node.append(kid instanceof Node ? kid : document.createTextNode(String(kid)));
    }
    return node;
  }

  function toast(msg, type = 'info') {
    const el = h('div', { class: `toast ${type}` }, msg);
    els.toasts.append(el);
    setTimeout(() => el.classList.add('hide'), 3200);
    setTimeout(() => el.remove(), 3700);
  }

  function showStatus(msg, type = 'info') {
    els.status.hidden = false;
    els.status.className = `status ${type}`;
    els.status.textContent = msg;
  }
  const hideStatus = () => { els.status.hidden = true; };

  function setBusy(v) {
    busy = v;
    els.generate.disabled = v;
    els.generate.textContent = v ? 'جارٍ التوليد…' : 'توليد الملف';
  }

  /* ========== الثيم + زرار .theme-switch ========== */
  const reduceMotion = matchMedia('(prefers-reduced-motion: reduce)');
  const currentTheme = () => (document.documentElement.dataset.theme === 'dark' ? 'dark' : 'light');

  function applyTheme(mode, { animate = false, x, y } = {}) {
    const doIt = () => {
      document.documentElement.dataset.theme = mode;
      els.sw.style.setProperty('--theme-progress', mode === 'dark' ? '1' : '0');
      els.sw.setAttribute('aria-checked', String(mode === 'dark'));
      els.metaTheme.setAttribute('content', THEME_COLORS[mode]);
    };
    if (animate && document.startViewTransition && !reduceMotion.matches) {
      const root = document.documentElement.style;
      root.setProperty('--vt-x', `${x ?? innerWidth}px`);
      root.setProperty('--vt-y', `${y ?? 0}px`);
      document.startViewTransition(doIt);
    } else {
      doIt();
    }
    try { localStorage.setItem(THEME_KEY, mode); } catch { /* تجاهل */ }
  }

  let drag = null;

  els.sw.addEventListener('pointerdown', (e) => {
    if (e.pointerType === 'mouse' && e.button !== 0) return;
    const travel = parseFloat(getComputedStyle(els.sw).getPropertyValue('--travel')) || 36;
    drag = {
      startX: e.clientX,
      startP: currentTheme() === 'dark' ? 1 : 0,
      travel,
      moved: false,
      pointerId: e.pointerId,
    };
    els.sw.setPointerCapture(e.pointerId);
    els.sw.classList.add('dragging');
    els.sw.style.touchAction = 'none'; // فقط أثناء السحب
  });

  els.sw.addEventListener('pointermove', (e) => {
    if (!drag) return;
    const dx = e.clientX - drag.startX;
    if (Math.abs(dx) > 4) drag.moved = true;
    const sign = document.documentElement.dir === 'rtl' ? -1 : 1;
    const p = Math.min(1, Math.max(0, drag.startP + (sign * dx) / drag.travel));
    els.sw.style.setProperty('--theme-progress', p.toFixed(3));
  });

  function endDrag(e) {
    if (!drag) return;
    const { moved, pointerId } = drag;
    const p = parseFloat(els.sw.style.getPropertyValue('--theme-progress')) || 0;
    let finalDark;
    if (e.type === 'pointercancel') finalDark = currentTheme() === 'dark';
    else if (moved) finalDark = p > 0.5;
    else finalDark = currentTheme() !== 'dark'; // نقرة عادية = تبديل
    drag = null;
    els.sw.classList.remove('dragging');
    els.sw.style.touchAction = '';
    if (els.sw.hasPointerCapture(pointerId)) els.sw.releasePointerCapture(pointerId);
    applyTheme(finalDark ? 'dark' : 'light', { animate: true, x: e.clientX, y: e.clientY });
  }
  els.sw.addEventListener('pointerup', endDrag);
  els.sw.addEventListener('pointercancel', endDrag);

  els.sw.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      const r = els.sw.getBoundingClientRect();
      applyTheme(currentTheme() === 'dark' ? 'light' : 'dark', {
        animate: true, x: r.left + r.width / 2, y: r.top + r.height / 2,
      });
    }
  });

  /* ========== الإعدادات الاحتياطية (localStorage) ========== */
  function readOverride() {
    try {
      const v = JSON.parse(localStorage.getItem(OVERRIDE_KEY) || 'null');
      return v && v.base && v.key && v.model ? v : null;
    } catch { return null; }
  }

  function loadSettingsUI() {
    const o = readOverride() || {};
    els.overrideBase.value = o.base || '';
    els.overrideModel.value = o.model || '';
    els.overrideKey.value = o.key || '';
  }

  els.saveSettings.addEventListener('click', () => {
    const base = els.overrideBase.value.trim();
    const model = els.overrideModel.value.trim();
    const key = els.overrideKey.value.trim();
    if (!base || !model || !key) return toast('أدخل Base URL والنموذج والمفتاح معاً، أو امسح الإعدادات', 'error');
    if (!/^https?:\/\//i.test(base)) return toast('يجب أن يبدأ Base URL بـ http:// أو https://', 'error');
    try {
      localStorage.setItem(OVERRIDE_KEY, JSON.stringify({ base, model, key }));
      toast('حُفظت الإعدادات (الوضع الاحتياطي مفعّل)', 'success');
    } catch {
      toast('تعذر الحفظ في المتصفح', 'error');
    }
  });

  els.clearSettings.addEventListener('click', () => {
    try { localStorage.removeItem(OVERRIDE_KEY); } catch { /* تجاهل */ }
    loadSettingsUI();
    toast('تم مسح الإعدادات الاحتياطية', 'success');
  });

  /* ========== الاتصال بالنموذج (Worker أولاً) ========== */
  async function postWithRetry(url, headers, body) {
    const deadline = Date.now() + CONFIG.TOTAL_TIMEOUT_MS;
    let lastError = null;

    for (let attempt = 1; attempt <= CONFIG.MAX_ATTEMPTS; attempt++) {
      const remaining = deadline - Date.now();
      if (remaining <= 0) break;

      const controller = new AbortController();
      const timer = setTimeout(
        () => controller.abort(),
        Math.min(CONFIG.ATTEMPT_TIMEOUT_MS, remaining)
      );
      try {
        const res = await fetch(url, {
          method: 'POST',
          headers,
          body: JSON.stringify(body),
          signal: controller.signal,
        });
        if (!res.ok) {
          const err = new Error('http');
          err.status = res.status;
          throw err;
        }
        return await res.json();
      } catch (err) {
        lastError = err;
        const retryable =
          err.name === 'AbortError' ||
          err.name === 'TypeError' ||
          [429, 502, 503, 504].includes(err.status);
        if (!retryable) break;
      } finally {
        clearTimeout(timer);
      }
      if (attempt < CONFIG.MAX_ATTEMPTS && Date.now() < deadline) {
        await new Promise((r) => setTimeout(r, 800 * attempt));
      }
    }
    throw lastError || new Error('timeout');
  }

  async function callModel(system, user) {
    const o = readOverride();
    const useOverride = Boolean(o);

    if (!useOverride && CONFIG.WORKER_URL.includes('YOUR-SUBDOMAIN')) {
      throw Object.assign(new Error('worker not configured'), { code: 'CONFIG' });
    }

    const url = useOverride
      ? `${o.base.replace(/\/+$/, '')}/chat/completions`
      : CONFIG.WORKER_URL;

    const headers = { 'Content-Type': 'application/json' };
    const payload = useOverride
      ? {
          model: o.model,
          messages: [
            { role: 'system', content: system },
            { role: 'user', content: user },
          ],
          temperature: 0.3,
        }
      : { system, user };
    if (useOverride) headers.Authorization = `Bearer ${o.key}`;

    const data = await postWithRetry(url, headers, payload);
    const content = useOverride ? data?.choices?.[0]?.message?.content : data?.content;
    if (!content) {
      throw Object.assign(new Error('empty'), { code: 'PARSE', message: 'لم يُرجع النموذج أي محتوى.' });
    }
    return content;
  }

  /* ========== تنظيف واستخراج JSON ========== */
  function extractJSON(raw) {
    let text = String(raw || '').trim()
      .replace(/^```(?:json)?/i, '')
      .replace(/```$/, '')
      .trim();
    const start = text.indexOf('{');
    const end = text.lastIndexOf('}');
    if (start === -1 || end <= start) {
      throw Object.assign(new Error('no json'), {
        code: 'PARSE',
        message: 'لم يُرجع النموذج JSON صالحاً. أعد المحاولة.',
      });
    }
    text = text.slice(start, end + 1);
    try {
      return JSON.parse(text);
    } catch {
      throw Object.assign(new Error('bad json'), {
        code: 'PARSE',
        message: 'تعذر تحليل الناتج. أعد التوليد أو بسّط الطلب.',
      });
    }
  }

  function friendlyError(err) {
    if (err.code === 'CONFIG') return 'لم يتم ضبط رابط الـ Worker. راجع CONFIG.WORKER_URL في app.js.';
    if (err.code === 'PARSE') return err.message;
    if (err.name === 'AbortError') return 'انتهت مهلة التوليد (60 ثانية). حاول مرة أخرى أو اختصر الطلب.';
    if (err.status === 404) return 'الرابط أو النموذج غير موجود (404). راجع إعدادات الـ Worker.';
    if (err.status === 429) return 'تم تجاوز حد الاستخدام المؤقت (429). انتظر دقيقة ثم حاول.';
    if ([502, 503, 504].includes(err.status)) return 'مزود الذكاء الاصطناعي غير متاح حالياً (502). جرّب بعد قليل.';
    if (err.name === 'TypeError') return 'تعذر الوصول إلى الخدمة. تحقق من اتصال الإنترنت أو من إعدادات الـ Worker.';
    return 'حدث خطأ غير متوقع أثناء التوليد.';
  }

  /* ========== المعاينة (آمنة بالكامل) ========== */
  function tableEl(headers, rows) {
    return h('div', { class: 'table-wrap' },
      h('table', {},
        h('thead', {}, h('tr', {}, headers.map((c) => h('th', {}, c)))),
        h('tbody', {}, rows.map((r) => h('tr', {}, r.map((c) => h('td', {}, String(c))))))
      )
    );
  }

  function renderPreview() {
    const box = els.preview;
    box.replaceChildren();
    if (!current) {
      box.append(h('p', { class: 'empty' }, 'لم يتم توليد أي محتوى بعد.'));
      return;
    }
    const { kind, data, direction } = current;
    box.setAttribute('dir', direction);

    if (kind === 'pptx') {
      box.append(h('div', { class: 'deck-title' }, data.title));
      data.slides.forEach((s, i) => box.append(
        h('article', { class: 'slide-card' },
          h('header', {}, h('span', { class: 'badge' }, `شريحة ${i + 1}`), h('strong', {}, s.title || '—')),
          h('ul', {}, s.bullets.map((b) => h('li', {}, b))),
          s.notes ? h('p', { class: 'more' }, `ملاحظات: ${s.notes}`) : null
        )
      ));
    } else if (kind === 'docx') {
      box.append(h('div', { class: 'deck-title' }, data.title));
      data.sections.forEach((s) => box.append(
        h('section', { class: 'section-card' },
          h('h3', {}, s.heading || '—'),
          s.paragraphs.map((p) => h('p', {}, p)),
          s.bullets.length ? h('ul', {}, s.bullets.map((b) => h('li', {}, b))) : null,
          s.table ? tableEl(s.table.headers, s.table.rows) : null
        )
      ));
    } else {
      box.append(h('div', { class: 'deck-title' }, data.title));
      data.sheets.forEach((s) => {
        const shown = s.rows.slice(0, 15);
        box.append(
          h('section', { class: 'sheet-card' },
            h('h3', {}, s.name),
            tableEl(s.columns, shown),
            s.rows.length > shown.length
              ? h('p', { class: 'more' }, `… و${s.rows.length - shown.length} صف إضافي`)
              : null
          )
        );
      });
    }
  }

  function setCurrent(kind, direction, data) {
    current = { kind, direction, data };
    els.json.value = JSON.stringify(data, null, 2);
    renderPreview();
    els.download.disabled = false;
  }

  /* ========== الأحداث ========== */
  async function onGenerate() {
    if (busy) return;
    const topic = els.prompt.value.trim();
    if (!topic) return toast('اكتب وصف الموضوع أولاً', 'error');

    const kind = document.querySelector('input[name="format"]:checked').value;
    const direction = els.direction.value === 'ltr' ? 'ltr' : 'rtl';

    setBusy(true);
    showStatus('جارٍ توليد المحتوى، قد يستغرق ذلك حتى دقيقة…', 'info');
    try {
      const raw = await callModel(
        Generators.systemPrompt(kind, direction),
        `الطلب:\n${topic}`
      );
      const data = Generators.validate(kind, extractJSON(raw), direction);
      setCurrent(kind, direction, data);
      hideStatus();
      toast('تم التوليد. راجع المعاينة ثم حمّل الملف.', 'success');
    } catch (err) {
      showStatus(friendlyError(err), 'error');
    } finally {
      setBusy(false);
    }
  }

  function onRefresh() {
    if (!current) return toast('لا يوجد محتوى لتحديثه بعد', 'error');
    try {
      const parsed = JSON.parse(els.json.value);
      const data = Generators.validate(current.kind, parsed, current.direction);
      setCurrent(current.kind, current.direction, data);
      hideStatus();
      toast('تم تحديث المعاينة', 'success');
    } catch {
      showStatus('JSON المعدَّل غير صالح. راجع الصياغة والمخطط ثم حاول مرة أخرى.', 'error');
    }
  }

  async function onDownload() {
    if (!current) return;
    els.download.disabled = true;
    try {
      await Generators.generate(current.kind, current.data);
      toast('بدأ التحميل', 'success');
    } catch (err) {
      showStatus(
        err.code === 'LIB'
          ? 'مكتبة إنشاء الملفات لم تُحمَّل. تحقق من اتصال الإنترنت وأعد تحميل الصفحة.'
          : 'تعذر إنشاء الملف. راجع المحتوى وحاول مرة أخرى.',
        'error'
      );
    } finally {
      els.download.disabled = false;
    }
  }

  els.generate.addEventListener('click', onGenerate);
  els.refresh.addEventListener('click', onRefresh);
  els.download.addEventListener('click', onDownload);
  els.prompt.addEventListener('keydown', (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') onGenerate();
  });

  /* ========== التهيئة ========== */
  function init() {
    let saved = null;
    try { saved = localStorage.getItem(THEME_KEY); } catch { /* تجاهل */ }
    const initial = saved || (matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light');
    applyTheme(initial);
    loadSettingsUI();
    renderPreview();
    els.download.disabled = true;
  }

  init();
})();
