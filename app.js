(() => {
  'use strict';

  const PROXY_URL = 'https://malafaty-proxy.bakrelshaar.workers.dev';
  const SETTINGS_KEY = 'malafaty:override_settings';
  const THEME_KEY = 'malafaty:theme';

  const $ = (sel) => document.querySelector(sel);
  const el = {
    prompt: $('#prompt'),
    direction: $('#direction'),
    generateBtn: $('#generateBtn'),
    overrideBase: $('#overrideBase'),
    overrideModel: $('#overrideModel'),
    overrideKey: $('#overrideKey'),
    saveSettings: $('#saveSettings'),
    clearSettings: $('#clearSettings'),
    refreshPreview: $('#refreshPreview'),
    downloadBtn: $('#downloadBtn'),
    status: $('#status'),
    preview: $('#preview'),
    jsonEditor: $('#jsonEditor'),
    themeSwitch: $('#themeSwitch'),
    toasts: $('#toasts'),
  };

  let currentData = null;
  let isBusy = false;

  const esc = (s) =>
    String(s ?? '').replace(/[&<>"']/g, (c) =>
      ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])
    );

  function toast(msg, type = 'info') {
    if (!el.toasts) return;
    const node = document.createElement('div');
    node.className = `toast ${type}`;
    node.textContent = msg;
    el.toasts.appendChild(node);
    setTimeout(() => {
      node.classList.add('hide');
      setTimeout(() => node.remove(), 450);
    }, 3200);
  }

  function setStatus(msg, type = 'info') {
    if (!el.status) return;
    if (!msg) {
      el.status.hidden = true;
      el.status.textContent = '';
      return;
    }
    el.status.hidden = false;
    el.status.className = `status ${type}`;
    el.status.textContent = msg;
  }

  function getKind() {
    return document.querySelector('input[name="format"]:checked')?.value || 'pptx';
  }

  function getDirection() {
    return el.direction?.value === 'ltr' ? 'ltr' : 'rtl';
  }

  function loadSettings() {
    try {
      const raw = localStorage.getItem(SETTINGS_KEY);
      if (!raw) return;
      const cfg = JSON.parse(raw);
      if (el.overrideBase) el.overrideBase.value = cfg.baseUrl || '';
      if (el.overrideModel) el.overrideModel.value = cfg.model || '';
      if (el.overrideKey) el.overrideKey.value = cfg.apiKey || '';
    } catch (_) {}
  }

  function saveSettings() {
    try {
      const cfg = {
        baseUrl: (el.overrideBase?.value || '').trim(),
        model: (el.overrideModel?.value || '').trim(),
        apiKey: (el.overrideKey?.value || '').trim(),
      };
      localStorage.setItem(SETTINGS_KEY, JSON.stringify(cfg));
      toast('تم حفظ الإعدادات الاحتياطية.', 'success');
    } catch (_) {
      toast('تعذر حفظ الإعدادات.', 'error');
    }
  }

  function clearSettings() {
    try {
      localStorage.removeItem(SETTINGS_KEY);
    } catch (_) {}
    if (el.overrideBase) el.overrideBase.value = '';
    if (el.overrideModel) el.overrideModel.value = '';
    if (el.overrideKey) el.overrideKey.value = '';
    toast('تم مسح الإعدادات الاحتياطية.', 'info');
  }

  function setTheme(theme) {
    const t = theme === 'dark' ? 'dark' : 'light';
    document.documentElement.dataset.theme = t;
    try {
      localStorage.setItem(THEME_KEY, t);
    } catch (_) {}
    if (el.themeSwitch) {
      el.themeSwitch.setAttribute('aria-checked', String(t === 'dark'));
      el.themeSwitch.style.setProperty('--theme-progress', t === 'dark' ? '1' : '0');
    }
    const meta = document.getElementById('meta-theme');
    if (meta) meta.setAttribute('content', t === 'dark' ? '#17112E' : '#EFEAFB');
  }

  function renderPreview(kind, data) {
    if (!el.preview) return;
    el.preview.dir = data.direction === 'ltr' ? 'ltr' : 'rtl';

    if (kind === 'pptx') {
      const slidesHtml = (data.slides || [])
        .map(
          (s, i) => `
          <article class="slide-card">
            <header>
              <span class="badge">شريحة ${i + 1}</span>
              <span class="badge">${esc(s.layout || 'bullets')}</span>
              <strong>${esc(s.title)}</strong>
            </header>
            ${s.bullets?.length ? `<ul>${s.bullets.map((b) => `<li>${esc(b)}</li>`).join('')}</ul>` : ''}
          </article>`
        )
        .join('');
      el.preview.innerHTML = `<div class="deck-title">${esc(data.title)}</div>${slidesHtml}`;
      return;
    }

    if (kind === 'docx') {
      const secHtml = (data.sections || [])
        .map((s) => {
          const tbl = s.table?.headers?.length
            ? `<div class="table-wrap"><table><thead><tr>${s.table.headers
                .map((h) => `<th>${esc(h)}</th>`)
                .join('')}</tr></thead><tbody>${(s.table.rows || [])
                .map((r) => `<tr>${r.map((c) => `<td>${esc(c)}</td>`).join('')}</tr>`)
                .join('')}</tbody></table></div>`
            : '';
          return `
            <article class="section-card">
              <h3>${esc(s.heading || 'قسم')}</h3>
              ${(s.paragraphs || []).map((p) => `<p>${esc(p)}</p>`).join('')}
              ${s.bullets?.length ? `<ul>${s.bullets.map((b) => `<li>${esc(b)}</li>`).join('')}</ul>` : ''}
              ${tbl}
            </article>`;
        })
        .join('');
      el.preview.innerHTML = `<div class="deck-title">${esc(data.title)}</div>${secHtml}`;
      return;
    }

    const sheetsHtml = (data.sheets || [])
      .map((s) => {
        const head = s.columns?.length
          ? `<thead><tr>${s.columns.map((c) => `<th>${esc(c)}</th>`).join('')}</tr></thead>`
          : '';
        const body = (s.rows || [])
          .slice(0, 25)
          .map((r) => `<tr>${r.map((c) => `<td>${esc(c)}</td>`).join('')}</tr>`)
          .join('');
        return `
          <article class="sheet-card">
            <h3>${esc(s.name)}</h3>
            <div class="table-wrap"><table>${head}<tbody>${body}</tbody></table></div>
            ${(s.rows || []).length > 25 ? `<p class="more">يتم عرض أول 25 صفاً في المعاينة.</p>` : ''}
          </article>`;
      })
      .join('');
    el.preview.innerHTML = `<div class="deck-title">${esc(data.title)}</div>${sheetsHtml}`;
  }

  async function requestStructure({ kind, direction, prompt, systemPrompt }) {
    const res = await fetch(PROXY_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ kind, direction, prompt, systemPrompt }),
    });
    const payload = await res.json().catch(() => ({}));
    if (!res.ok) {
      const details = Array.isArray(payload?.details) ? ` — ${payload.details.join(' | ')}` : '';
      throw new Error((payload?.error || `HTTP ${res.status}`) + details);
    }
    const raw = payload?.data ?? payload?.json ?? payload;
    return typeof raw === 'string' ? JSON.parse(raw) : raw;
  }

  async function handleGenerate() {
    if (isBusy) return;
    const prompt = (el.prompt?.value || '').trim();
    if (!prompt) {
      setStatus('اكتب الوصف أو الموضوع أولاً.', 'error');
      toast('اكتب الموضوع أولاً.', 'error');
      el.prompt?.focus();
      return;
    }

    const kind = getKind();
    const direction = getDirection();
    const sysPrompt = window.Generators?.systemPrompt
      ? window.Generators.systemPrompt(kind, direction)
      : '';

    isBusy = true;
    if (el.generateBtn) el.generateBtn.disabled = true;
    if (el.downloadBtn) el.downloadBtn.disabled = true;
    setStatus('جاري توليد المحتوى عبر المزودين...', 'info');

    try {
      const rawObj = await requestStructure({
        kind,
        direction,
        prompt,
        systemPrompt: sysPrompt,
      });
      const validated = window.Generators.validate(kind, rawObj, direction);
      currentData = validated;
      if (el.jsonEditor) el.jsonEditor.value = JSON.stringify(validated, null, 2);
      renderPreview(kind, validated);
      if (el.downloadBtn) el.downloadBtn.disabled = false;
      setStatus('تم التوليد بنجاح. يمكنك تعديل JSON أو تحميل الملف.', 'info');
      toast('تم توليد المحتوى بنجاح.', 'success');
    } catch (err) {
      console.error('Malafaty error:', err);
      const msg = err?.message || 'حدث خطأ أثناء التوليد.';
      setStatus(msg, 'error');
      toast(msg, 'error');
    } finally {
      isBusy = false;
      if (el.generateBtn) el.generateBtn.disabled = false;
    }
  }

  function handleRefreshPreview() {
    const kind = getKind();
    const direction = getDirection();
    try {
      const parsed = JSON.parse(el.jsonEditor?.value || '{}');
      const validated = window.Generators.validate(kind, parsed, direction);
      currentData = validated;
      renderPreview(kind, validated);
      if (el.downloadBtn) el.downloadBtn.disabled = false;
      setStatus('تم تحديث المعاينة من JSON.', 'info');
    } catch (err) {
      setStatus(`خطأ في JSON: ${err?.message || err}`, 'error');
    }
  }

  async function handleDownload() {
    if (!currentData) return;
    const kind = getKind();
    try {
      setStatus('جاري بناء الملف...', 'info');
      await window.Generators.generate(kind, currentData);
      setStatus('تم تنزيل الملف بنجاح.', 'info');
      toast('تم تنزيل الملف.', 'success');
    } catch (err) {
      const msg = err?.message || 'تعذر إنشاء الملف.';
      setStatus(msg, 'error');
      toast(msg, 'error');
    }
  }

  // تهيئة
  loadSettings();
  setTheme(document.documentElement.dataset.theme || 'light');

  el.themeSwitch?.addEventListener('click', () => {
    setTheme(document.documentElement.dataset.theme === 'dark' ? 'light' : 'dark');
  });
  el.saveSettings?.addEventListener('click', saveSettings);
  el.clearSettings?.addEventListener('click', clearSettings);
  el.generateBtn?.addEventListener('click', handleGenerate);
  el.refreshPreview?.addEventListener('click', handleRefreshPreview);
  el.downloadBtn?.addEventListener('click', handleDownload);

  el.prompt?.addEventListener('keydown', (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
      e.preventDefault();
      handleGenerate();
    }
  });
})();