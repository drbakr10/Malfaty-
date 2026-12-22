/* generators.js
 * المخططات (Schemas) + التحقق + بناء الملفات:
 * PptxGenJS للـ PPTX، و docx + FileSaver للـ DOCX، و SheetJS للـ XLSX
 */
(() => {
  'use strict';

  /* ---------- المخططات الصارمة (من SKILL.md) ---------- */
  const SCHEMAS = {
    pptx: `{"title": string, "direction": "rtl"|"ltr", "theme": {"primary": "#RRGGBB", "background": "#RRGGBB"}, "slides": [{"title": string, "bullets": [string], "notes": string (optional)}]}`,
    docx: `{"title": string, "direction": "rtl"|"ltr", "sections": [{"heading": string, "paragraphs": [string], "bullets": [string], "table": {"headers": [string], "rows": [[string]]} (optional)}]}`,
    xlsx: `{"workbookTitle": string, "sheets": [{"name": string, "columns": [string], "rows": [[string|number]]}]}`,
  };

  /* ---------- مساعدات ---------- */
  const str = (v) => (v == null ? '' : String(v).trim());
  const strArr = (v) => (Array.isArray(v) ? v.map(str).filter(Boolean) : []);
  const cap = (arr, n) => arr.slice(0, n);
  const hexColor = (v, fallback) =>
    typeof v === 'string' && /^#?[0-9a-f]{6}$/i.test(v.trim())
      ? '#' + v.trim().replace('#', '').toUpperCase()
      : fallback;
  const fail = (msg) => Object.assign(new Error(msg), { code: 'PARSE', message: msg });
  const lib = () => Object.assign(new Error('library missing'), { code: 'LIB' });

  function safeName(s) {
    const clean = String(s || '')
      .replace(/[\\/:*?"<>|\x00-\x1F]+/g, '_')
      .trim()
      .slice(0, 80);
    return clean || 'malafaty';
  }

  function safeSheetName(s) {
    return String(s)
      .replace(/[\[\]:*?\/\\]/g, ' ')
      .replace(/^'|'$/g, '')
      .trim()
      .slice(0, 31) || 'Sheet';
  }

  /* ---------- System Prompt صارم ---------- */
  function systemPrompt(kind, direction) {
    const size =
      kind === 'pptx' ? 'Use 3 to 8 slides with 3 to 6 short bullets each.'
      : kind === 'docx' ? 'Use 3 to 8 sections, each with real paragraphs.'
      : 'Use 1 to 3 sheets with consistent columns and realistic rows.';
    return [
      'You are a document-structure generator.',
      'Output ONLY one valid JSON object. No prose, no Markdown, no code fences, no comments.',
      `Follow this exact schema: ${SCHEMAS[kind]}`,
      `Set "direction" to "${direction}". Write in the language that fits the request (Arabic for RTL unless the user asks otherwise).`,
      size,
    ].join('\n');
  }

  /* ---------- التحقق والتطبيع ---------- */
  function normTable(t) {
    if (!t || !Array.isArray(t.headers) || !t.headers.length) return null;
    const headers = t.headers.map(str);
    const rows = Array.isArray(t.rows)
      ? cap(t.rows, 60).map((r) => (Array.isArray(r) ? r.map(str) : []))
      : [];
    return { headers, rows };
  }

  function validate(kind, d, direction) {
    if (!d || typeof d !== 'object' || Array.isArray(d)) throw fail('بنية JSON غير متوقعة.');
    const dir = direction === 'ltr' ? 'ltr' : 'rtl';

    if (kind === 'pptx') {
      const slides = Array.isArray(d.slides) ? cap(d.slides, 30) : [];
      if (!slides.length) throw fail('لا توجد شرائح في الناتج.');
      return {
        title: str(d.title) || 'عرض تقديمي',
        direction: dir,
        theme: {
          primary: hexColor(d.theme?.primary, '#5B3FD6'),
          background: hexColor(d.theme?.background, '#FFFFFF'),
        },
        slides: slides.map((s) => ({
          title: str(s?.title),
          bullets: cap(strArr(s?.bullets), 12),
          notes: str(s?.notes),
        })),
      };
    }

    if (kind === 'docx') {
      const sections = Array.isArray(d.sections) ? cap(d.sections, 40) : [];
      if (!sections.length) throw fail('لا توجد أقسام في الناتج.');
      return {
        title: str(d.title) || 'مستند',
        direction: dir,
        sections: sections.map((s) => ({
          heading: str(s?.heading),
          paragraphs: strArr(s?.paragraphs),
          bullets: cap(strArr(s?.bullets), 20),
          table: normTable(s?.table),
        })),
      };
    }

    if (kind === 'xlsx') {
      const sheets = Array.isArray(d.sheets) ? cap(d.sheets, 10) : [];
      if (!sheets.length) throw fail('لا توجد أوراق عمل في الناتج.');
      const used = new Set();
      return {
        title: str(d.workbookTitle) || 'جدول بيانات',
        direction: dir,
        sheets: sheets.map((s, i) => {
          const base = safeSheetName(str(s?.name) || `Sheet${i + 1}`);
          let name = base;
          let n = 2;
          while (used.has(name.toLowerCase())) name = `${base.slice(0, 27)} ${n++}`;
          used.add(name.toLowerCase());
          const rows = Array.isArray(s?.rows) ? cap(s.rows, 1000) : [];
          return {
            name,
            columns: strArr(s?.columns),
            rows: rows.map((r) =>
              Array.isArray(r)
                ? r.map((c) => (typeof c === 'number' && Number.isFinite(c) ? c : str(c)))
                : []
            ),
          };
        }),
      };
    }

    throw fail('نوع الملف غير مدعوم.');
  }

  /* ---------- التوليد ---------- */
  async function genPptx(d) {
    if (typeof PptxGenJS === 'undefined') throw lib();
    const pptx = new PptxGenJS();
    pptx.layout = 'LAYOUT_WIDE';
    pptx.title = d.title;

    const rtl = d.direction === 'rtl';
    const align = rtl ? 'right' : 'left';
    const primary = d.theme.primary.slice(1);
    const bg = d.theme.background.slice(1);

    // شريحة الغلاف
    const cover = pptx.addSlide();
    cover.background = { color: primary };
    cover.addText(d.title, {
      x: 0.8, y: 2.4, w: 11.7, h: 1.6,
      fontSize: 40, bold: true, color: 'FFFFFF', align: 'center',
      fontFace: 'Arial', rtlMode: rtl,
    });

    d.slides.forEach((s) => {
      const slide = pptx.addSlide();
      slide.background = { color: bg };
      slide.addShape(pptx.ShapeType.rect, {
        x: 0, y: 0, w: 13.33, h: 0.12, fill: { color: primary },
      });
      slide.addText(s.title || ' ', {
        x: 0.8, y: 0.4, w: 11.7, h: 1,
        fontSize: 30, bold: true, color: primary, align,
        fontFace: 'Arial', rtlMode: rtl,
      });
      if (s.bullets.length) {
        slide.addText(
          s.bullets.map((b) => ({ text: b, options: { bullet: { indent: 18 }, breakLine: true } })),
          {
            x: 0.9, y: 1.6, w: 11.5, h: 5.3,
            fontSize: 20, color: '222222', align, valign: 'top',
            fontFace: 'Arial', paraSpaceAfter: 8, rtlMode: rtl,
          }
        );
      }
      if (s.notes) slide.addNotes(s.notes);
    });

    return pptx.writeFile({ fileName: `${safeName(d.title)}.pptx` });
  }

  async function genDocx(d) {
    if (typeof docx === 'undefined' || typeof saveAs === 'undefined') throw lib();
    const {
      Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType,
      Table, TableRow, TableCell, WidthType,
    } = docx;

    const rtl = d.direction === 'rtl';
    const align = rtl ? AlignmentType.RIGHT : AlignmentType.LEFT;
    const run = (text, extra = {}) => new TextRun({ text: text || ' ', rtl, ...extra });
    const para = (text, extra = {}) =>
      new Paragraph({
        children: [run(text)],
        alignment: align,
        bidirectional: rtl,
        spacing: { after: 160 },
        ...extra,
      });

    const buildTable = (t) => {
      const cell = (text, header) =>
        new TableCell({
          ...(header ? { shading: { fill: '5B3FD6', color: 'auto' } } : {}),
          children: [
            new Paragraph({
              alignment: align,
              bidirectional: rtl,
              children: [
                new TextRun({
                  text: text || ' ',
                  bold: header,
                  color: header ? 'FFFFFF' : '000000',
                  rtl,
                }),
              ],
            }),
          ],
        });
      const rows = [
        new TableRow({ tableHeader: true, children: t.headers.map((h) => cell(h, true)) }),
        ...t.rows.map((r) => new TableRow({ children: t.headers.map((_, i) => cell(str(r[i]), false)) })),
      ];
      return new Table({
        rows,
        width: { size: 100, type: WidthType.PERCENTAGE },
        visuallyRightToLeft: rtl,
      });
    };

    const children = [
      new Paragraph({
        heading: HeadingLevel.TITLE,
        alignment: align,
        bidirectional: rtl,
        children: [run(d.title)],
      }),
    ];

    for (const s of d.sections) {
      children.push(
        new Paragraph({
          heading: HeadingLevel.HEADING_1,
          alignment: align,
          bidirectional: rtl,
          children: [run(s.heading)],
        })
      );
      s.paragraphs.forEach((p) => children.push(para(p)));
      s.bullets.forEach((b) =>
        children.push(para(b, { bullet: { level: 0 }, spacing: { after: 80 } }))
      );
      if (s.table) children.push(buildTable(s.table), para(''));
    }

    const doc = new Document({
      creator: 'ملفاتي',
      title: d.title,
      sections: [{ children }],
    });
    const blob = await Packer.toBlob(doc);
    saveAs(blob, `${safeName(d.title)}.docx`);
  }

  function genXlsx(d) {
    if (typeof XLSX === 'undefined') throw lib();
    const wb = XLSX.utils.book_new();
    wb.Props = { Title: d.title, Author: 'ملفاتي' };

    d.sheets.forEach((s) => {
      const aoa = [...(s.columns.length ? [s.columns] : []), ...s.rows];
      const ws = XLSX.utils.aoa_to_sheet(aoa);
      const widthSource = s.columns.length ? s.columns : s.rows[0] || [];
      ws['!cols'] = widthSource.map((c) => ({
        wch: Math.min(40, Math.max(10, String(c).length + 4)),
      }));
      XLSX.utils.book_append_sheet(wb, ws, s.name);
    });

    // اتجاه المصنف من اليمين لليسار عند العربية
    if (d.direction === 'rtl') {
      wb.Workbook = { ...(wb.Workbook || {}), Views: [{ RTL: true }] };
    }

    XLSX.writeFile(wb, `${safeName(d.title)}.xlsx`);
  }

  async function generate(kind, data) {
    if (kind === 'pptx') return genPptx(data);
    if (kind === 'docx') return genDocx(data);
    if (kind === 'xlsx') return genXlsx(data);
    throw fail('نوع الملف غير مدعوم.');
  }

  window.Generators = { SCHEMAS, systemPrompt, validate, generate, safeName };
})();
