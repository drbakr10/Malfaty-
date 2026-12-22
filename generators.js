/* generators.js
 * المخططات (Schemas) + التحقق + بناء الملفات:
 * PptxGenJS للـ PPTX، و docx + FileSaver للـ DOCX، و SheetJS للـ XLSX
 */
(() => {
  'use strict';

  /* ---------- المخططات الصارمة (من SKILL.md) ---------- */
  const SCHEMAS = {
    pptx: `{"title": string, "subtitle": string (optional), "imageQuery": string (optional), "direction": "rtl"|"ltr", "theme": {"primary": "#RRGGBB", "background": "#RRGGBB"}, "slides": [{"title": string, "layout": "bullets"|"cards"|"split"|"highlight" (optional), "imageQuery": string (optional), "bullets": [string], "notes": string (optional)}]}`,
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

  function clampHex(hex) {
    return String(hex || '5B3FD6').replace('#', '').toUpperCase();
  }

  function mixHex(hex, targetHex, ratio) {
    const a = parseInt(clampHex(hex), 16);
    const b = parseInt(clampHex(targetHex), 16);
    const r = Math.round(((a >> 16) & 255) * (1 - ratio) + ((b >> 16) & 255) * ratio);
    const g = Math.round(((a >> 8) & 255) * (1 - ratio) + ((b >> 8) & 255) * ratio);
    const bl = Math.round((a & 255) * (1 - ratio) + (b & 255) * ratio);
    return ((1 << 24) + (r << 16) + (g << 8) + bl).toString(16).slice(1).toUpperCase();
  }

  /* ---------- System Prompt صارم ---------- */
  function systemPrompt(kind, direction) {
    const size =
      kind === 'pptx'
        ? 'Use 4 to 8 slides with 3 to 5 concise, impactful bullets each. Vary layouts ("cards", "split", "highlight", "bullets"), include a short subtitle, and add a short English "imageQuery" (2-5 words, no text/watermarks) for the deck and each slide.'
        : kind === 'docx'
        ? 'Use 3 to 8 sections, each with real paragraphs.'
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

  const VALID_LAYOUTS = new Set(['bullets', 'cards', 'split', 'highlight']);

  function validate(kind, d, direction) {
    if (!d || typeof d !== 'object' || Array.isArray(d)) throw fail('بنية JSON غير متوقعة.');
    const dir = direction === 'ltr' ? 'ltr' : 'rtl';

    if (kind === 'pptx') {
      const slides = Array.isArray(d.slides) ? cap(d.slides, 30) : [];
      if (!slides.length) throw fail('لا توجد شرائح في الناتج.');
      const deckTitle = str(d.title) || 'عرض تقديمي';
      return {
        title: deckTitle,
        subtitle: str(d.subtitle),
        imageQuery: str(d.imageQuery) || deckTitle,
        direction: dir,
        theme: {
          primary: hexColor(d.theme?.primary, '#5B3FD6'),
          background: hexColor(d.theme?.background, '#F7F4FE'),
        },
        slides: slides.map((s, idx) => {
          const rawLayout = str(s?.layout).toLowerCase();
          const fallbackLayouts = ['split', 'cards', 'highlight', 'bullets'];
          const slideTitle = str(s?.title) || `المحور ${idx + 1}`;
          return {
            title: slideTitle,
            layout: VALID_LAYOUTS.has(rawLayout) ? rawLayout : fallbackLayouts[idx % fallbackLayouts.length],
            imageQuery: str(s?.imageQuery) || `${deckTitle} ${slideTitle}`,
            bullets: cap(strArr(s?.bullets), 8),
            notes: str(s?.notes),
          };
        }),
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

  /* ---------- جلب وتوليد صور العرض التقديمي ---------- */
  function blobToDataUrl(blob) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(String(reader.result || ''));
      reader.onerror = () => reject(new Error('read failed'));
      reader.readAsDataURL(blob);
    });
  }

  function makeFallbackVisualDataUrl(label, idx, primaryHex, accentHex) {
    if (typeof document === 'undefined') return null;
    try {
      const canvas = document.createElement('canvas');
      canvas.width = 960;
      canvas.height = 600;
      const ctx = canvas.getContext('2d');
      if (!ctx) return null;

      const grad = ctx.createLinearGradient(0, 0, canvas.width, canvas.height);
      grad.addColorStop(0, '#' + clampHex(primaryHex));
      grad.addColorStop(1, '#17112E');
      ctx.fillStyle = grad;
      ctx.fillRect(0, 0, canvas.width, canvas.height);

      ctx.globalAlpha = 0.22;
      ctx.fillStyle = '#7DD3FC';
      ctx.beginPath();
      ctx.arc(780, 120, 210, 0, Math.PI * 2);
      ctx.fill();

      ctx.globalAlpha = 0.28;
      ctx.fillStyle = '#' + clampHex(accentHex);
      ctx.beginPath();
      ctx.arc(170, 500, 175, 0, Math.PI * 2);
      ctx.fill();

      ctx.globalAlpha = 1;
      ctx.fillStyle = 'rgba(255,255,255,0.12)';
      ctx.fillRect(72, 76, 816, 448);

      ctx.fillStyle = '#' + clampHex(accentHex);
      ctx.fillRect(72, 76, 12, 448);

      ctx.fillStyle = '#FFFFFF';
      ctx.font = 'bold 42px Arial, sans-serif';
      const code = idx === 0 ? 'COVER' : `SLIDE ${String(idx).padStart(2, '0')}`;
      ctx.fillText(code, 120, 155);

      ctx.fillStyle = '#E0F2FE';
      ctx.font = '28px Arial, sans-serif';
      const cleanLabel = String(label || '').slice(0, 44);
      ctx.fillText(cleanLabel, 120, 230);

      return canvas.toDataURL('image/png');
    } catch (_) {
      return null;
    }
  }

  async function fetchSlideVisual(query, idx, primaryHex, accentHex) {
    const q = str(query);
    if (q && typeof fetch === 'function') {
      const ctrl = typeof AbortController !== 'undefined' ? new AbortController() : null;
      const timer = ctrl ? setTimeout(() => ctrl.abort(), 5000) : null;
      try {
        const searchUrl =
          'https://commons.wikimedia.org/w/api.php' +
          '?action=query&generator=search&gsrnamespace=6&gsrlimit=6&gsrsearch=' +
          encodeURIComponent(q) +
          '&prop=imageinfo&iiprop=url|mime&iiurlwidth=960&format=json&origin=*';
        const res = await fetch(searchUrl, { signal: ctrl ? ctrl.signal : undefined });
        if (res.ok) {
          const json = await res.json();
          const pages = Object.values(json?.query?.pages || {});
          const candidate = pages.find((p) => {
            const info = p?.imageinfo?.[0];
            const mime = String(info?.mime || '');
            const url = String(info?.thumburl || info?.url || '');
            return (
              url &&
              mime.startsWith('image/') &&
              !mime.includes('svg') &&
              !mime.includes('tiff')
            );
          });
          const imgUrl = candidate?.imageinfo?.[0]?.thumburl || candidate?.imageinfo?.[0]?.url;
          if (imgUrl) {
            const imgRes = await fetch(imgUrl, {
              signal: ctrl ? ctrl.signal : undefined,
              mode: 'cors',
            });
            if (imgRes.ok) {
              const blob = await imgRes.blob();
              if (blob && blob.size > 2000 && String(blob.type || '').startsWith('image/')) {
                return await blobToDataUrl(blob);
              }
            }
          }
        }
      } catch (_) {
        // يسقط تلقائياً إلى الرسم الهندسي الاحتياطي
      } finally {
        if (timer) clearTimeout(timer);
      }
    }
    return makeFallbackVisualDataUrl(q, idx, primaryHex, accentHex);
  }

  /* ---------- التوليد الاحترافي للـ PPTX ---------- */
  async function genPptx(d) {
    if (typeof PptxGenJS === 'undefined') throw lib();
    const pptx = new PptxGenJS();
    pptx.layout = 'LAYOUT_WIDE'; // 13.33 x 7.5 in
    pptx.title = d.title;
    pptx.author = 'Abu Bakr ElShaar';

    const rtl = d.direction === 'rtl';
    const align = rtl ? 'right' : 'left';
    const primary = clampHex(d.theme.primary);
    const primaryDark = mixHex(primary, '17112E', 0.45);
    const accentGold = 'F5B82E';
    const accentBlue = '0284C7';
    const softBlue = 'E0F2FE';
    const cardBg = 'FFFFFF';
    const bg = clampHex(d.theme.background) === 'FFFFFF' ? 'F7F4FE' : clampHex(d.theme.background);
    const ink = '1E1633';
    const muted = '5C4F7A';
    const border = 'DDD4F5';
    const fontFace = 'Calibri';

    const addChrome = (slide, slideNum, totalSlides) => {
      slide.background = { color: bg };
      slide.addShape(pptx.ShapeType.rect, {
        x: 0, y: 0, w: 13.33, h: 0.1, fill: { color: primary }, line: { type: 'none' },
      });
      slide.addShape(pptx.ShapeType.rect, {
        x: rtl ? 10.6 : 0, y: 0, w: 2.73, h: 0.1, fill: { color: accentGold }, line: { type: 'none' },
      });

      slide.addShape(pptx.ShapeType.line, {
        x: 0.65, y: 6.95, w: 12.03, h: 0, line: { color: border, width: 1 },
      });
      slide.addText('ملفاتي  •  Created by Abu Bakr ElShaar', {
        x: rtl ? 5.5 : 0.65, y: 7.02, w: 7.18, h: 0.35,
        fontSize: 10, color: muted, align: rtl ? 'right' : 'left',
        fontFace, rtlMode: rtl,
      });
      slide.addText(`${slideNum} / ${totalSlides}`, {
        x: rtl ? 0.65 : 10.8, y: 7.02, w: 1.88, h: 0.35,
        fontSize: 10.5, bold: true, color: primary, align: rtl ? 'left' : 'right',
        fontFace, rtlMode: false,
      });
    };

    const addHeader = (slide, s, idx) => {
      const badgeText = String(idx + 1).padStart(2, '0');
      const badgeX = rtl ? 12.0 : 0.65;
      const titleX = rtl ? 0.65 : 1.42;
      const titleW = 11.2;

      slide.addShape(pptx.ShapeType.roundRect, {
        x: badgeX, y: 0.42, w: 0.68, h: 0.56, rectRadius: 0.12,
        fill: { color: accentGold }, line: { type: 'none' },
      });
      slide.addText(badgeText, {
        x: badgeX, y: 0.45, w: 0.68, h: 0.5,
        fontSize: 16, bold: true, color: '2A1B00', align: 'center', valign: 'middle',
        fontFace, rtlMode: false,
      });

      slide.addText(s.title || ' ', {
        x: titleX, y: 0.38, w: titleW, h: 0.65,
        fontSize: 27, bold: true, color: primaryDark, align, valign: 'middle',
        fontFace, rtlMode: rtl,
      });

      slide.addShape(pptx.ShapeType.rect, {
        x: rtl ? 10.2 : 0.65, y: 1.12, w: 2.48, h: 0.05,
        fill: { color: accentBlue }, line: { type: 'none' },
      });
    };

    // 1) شريحة الغلاف الاحترافية
    const cover = pptx.addSlide();
    cover.background = { color: primaryDark };
    cover.addShape(pptx.ShapeType.rect, {
      x: 0, y: 0, w: 13.33, h: 0.16, fill: { color: accentGold }, line: { type: 'none' },
    });
    cover.addShape(pptx.ShapeType.ellipse, {
      x: rtl ? -1.4 : 10.6, y: -1.3, w: 4.2, h: 4.2,
      fill: { color: primary, transparency: 25 }, line: { type: 'none' },
    });
    cover.addShape(pptx.ShapeType.ellipse, {
      x: rtl ? 10.8 : -1.2, y: 5.2, w: 3.6, h: 3.6,
      fill: { color: accentBlue, transparency: 78 }, line: { type: 'none' },
    });

    cover.addShape(pptx.ShapeType.roundRect, {
      x: rtl ? 10.55 : 0.9, y: 1.55, w: 1.88, h: 0.44, rectRadius: 0.22,
      fill: { color: accentGold }, line: { type: 'none' },
    });
    cover.addText('MALAFATY', {
      x: rtl ? 10.55 : 0.9, y: 1.58, w: 1.88, h: 0.38,
      fontSize: 12, bold: true, color: '2A1B00', align: 'center', valign: 'middle',
      fontFace, rtlMode: false,
    });

    cover.addText(d.title, {
      x: 0.9, y: 2.25, w: 11.53, h: 1.85,
      fontSize: 44, bold: true, color: 'FFFFFF', align, valign: 'middle',
      fontFace, rtlMode: rtl,
    });

    const subtitleText =
      d.subtitle ||
      (rtl
        ? `عرض تقديمي منظم • ${d.slides.length} شرائح محتوى`
        : `Structured Presentation • ${d.slides.length} Content Slides`);
    cover.addText(subtitleText, {
      x: 0.9, y: 4.25, w: 11.53, h: 0.7,
      fontSize: 19, color: 'E2D9FF', align, valign: 'top',
      fontFace, rtlMode: rtl,
    });

    cover.addShape(pptx.ShapeType.rect, {
      x: rtl ? 10.13 : 0.9, y: 5.25, w: 2.3, h: 0.07,
      fill: { color: accentGold }, line: { type: 'none' },
    });
    cover.addText('Created by Abu Bakr ElShaar', {
      x: 0.9, y: 6.55, w: 11.53, h: 0.45,
      fontSize: 12, color: 'C4B5FD', align: rtl ? 'left' : 'right',
      fontFace, rtlMode: false,
    });

    const visuals = await Promise.all([
      fetchSlideVisual(d.imageQuery || d.title, 0, primary, accentGold),
      ...d.slides.map((s, idx) => fetchSlideVisual(s.imageQuery || s.title, idx + 1, primary, accentGold)),
    ]);
    const coverImg = visuals[0];
    if (coverImg) {
      cover.addImage({
        data: coverImg,
        x: rtl ? 0.9 : 8.35, y: 1.55, w: 4.08, h: 2.55,
        rounding: true,
      });
    }

    // 2) شرائح المحتوى بتخطيطات متنوعة
    const totalSlides = d.slides.length + 1;
    d.slides.forEach((s, idx) => {
      const slide = pptx.addSlide();
      addChrome(slide, idx + 2, totalSlides);
      addHeader(slide, s, idx);

      const bullets = s.bullets.length ? s.bullets : [rtl ? 'نقطة رئيسية' : 'Key point'];

      if (s.layout === 'cards') {
        const count = Math.min(bullets.length, 6);
        const cols = count <= 3 ? count : 2;
        const rows = Math.ceil(count / cols);
        const gapX = 0.35;
        const gapY = 0.32;
        const totalW = 12.03;
        const totalH = 5.35;
        const cardW = (totalW - gapX * (cols - 1)) / cols;
        const cardH = Math.min(2.45, (totalH - gapY * (rows - 1)) / rows);

        bullets.slice(0, count).forEach((b, i) => {
          const r = Math.floor(i / cols);
          const c = i % cols;
          const x = rtl
            ? 0.65 + (cols - 1 - c) * (cardW + gapX)
            : 0.65 + c * (cardW + gapX);
          const y = 1.42 + r * (cardH + gapY);

          slide.addShape(pptx.ShapeType.roundRect, {
            x, y, w: cardW, h: cardH, rectRadius: 0.16,
            fill: { color: cardBg },
            line: { color: border, width: 1.2 },
          });
          const barW = 0.1;
          const barX = rtl ? x + cardW - barW : x;
          slide.addShape(pptx.ShapeType.rect, {
            x: barX, y: y + 0.16, w: barW, h: cardH - 0.32,
            fill: { color: i % 2 === 0 ? primary : accentGold },
            line: { type: 'none' },
          });

          slide.addText(String(i + 1), {
            x: rtl ? x + cardW - 0.72 : x + 0.24, y: y + 0.2, w: 0.48, h: 0.42,
            fontSize: 13, bold: true, color: accentBlue, align: 'center', valign: 'middle',
            fill: { color: softBlue }, fontFace, rtlMode: false,
          });

          slide.addText(b, {
            x: rtl ? x + 0.22 : x + 0.82, y: y + 0.18, w: cardW - 1.04, h: cardH - 0.36,
            fontSize: count <= 3 ? 18 : 16, color: ink, align, valign: 'middle',
            fontFace, rtlMode: rtl,
          });
        });
      } else if (s.layout === 'split') {
        const panelW = 4.25;
        const panelX = rtl ? 8.43 : 0.65;
        const listX = rtl ? 0.65 : 5.2;
        const listW = 7.48;
        const slideImg = visuals[idx + 1];

        slide.addShape(pptx.ShapeType.roundRect, {
          x: panelX, y: 1.45, w: panelW, h: 5.2, rectRadius: 0.18,
          fill: { color: primary }, line: { type: 'none' },
        });
        if (slideImg) {
          slide.addImage({
            data: slideImg,
            x: panelX + 0.22, y: 1.67, w: panelW - 0.44, h: 2.55,
          });
        }
        slide.addText(rtl ? 'خلاصة المحور' : 'Key Takeaway', {
          x: panelX + 0.3, y: slideImg ? 4.35 : 1.85, w: panelW - 0.6, h: 0.45,
          fontSize: 16, bold: true, color: accentGold, align,
          fontFace, rtlMode: rtl,
        });
        slide.addText(bullets[0], {
          x: panelX + 0.3, y: slideImg ? 4.82 : 2.55, w: panelW - 0.6, h: slideImg ? 1.65 : 3.6,
          fontSize: 15.5, color: 'FFFFFF', align, valign: 'top',
          fontFace, rtlMode: rtl,
        });

        slide.addShape(pptx.ShapeType.roundRect, {
          x: listX, y: 1.45, w: listW, h: 5.2, rectRadius: 0.18,
          fill: { color: cardBg }, line: { color: border, width: 1.2 },
        });
        slide.addText(
          bullets.map((b, i) => ({
            text: `${i + 1}.  ${b}`,
            options: { breakLine: true, paraSpaceAfter: 16 },
          })),
          {
            x: listX + 0.4, y: 1.8, w: listW - 0.8, h: 4.5,
            fontSize: 18.5, color: ink, align, valign: 'middle',
            fontFace, rtlMode: rtl,
          }
        );
      } else if (s.layout === 'highlight') {
        const hero = bullets[0];
        const rest = bullets.slice(1);
        const slideImg = visuals[idx + 1];
        const textW = slideImg ? 8.3 : 11.33;

        slide.addShape(pptx.ShapeType.roundRect, {
          x: 0.65, y: 1.45, w: 12.03, h: 2.15, rectRadius: 0.18,
          fill: { color: softBlue }, line: { color: accentBlue, width: 1.5 },
        });
        if (slideImg) {
          slide.addImage({
            data: slideImg,
            x: rtl ? 0.9 : 9.65, y: 1.65, w: 2.78, h: 1.75,
          });
        }
        slide.addText(hero, {
          x: rtl ? 3.9 : 1.0, y: 1.65, w: textW, h: 1.75,
          fontSize: 21, bold: true, color: primaryDark, align, valign: 'middle',
          fontFace, rtlMode: rtl,
        });

        if (rest.length) {
          slide.addShape(pptx.ShapeType.roundRect, {
            x: 0.65, y: 3.82, w: 12.03, h: 2.83, rectRadius: 0.18,
            fill: { color: cardBg }, line: { color: border, width: 1.2 },
          });
          slide.addText(
            rest.map((b) => ({
              text: b,
              options: { bullet: { indent: 20 }, breakLine: true, paraSpaceAfter: 12 },
            })),
            {
              x: 1.05, y: 4.02, w: 11.23, h: 2.43,
              fontSize: 18, color: ink, align, valign: 'middle',
              fontFace, rtlMode: rtl,
            }
          );
        }
      } else {
        slide.addShape(pptx.ShapeType.roundRect, {
          x: 0.65, y: 1.45, w: 12.03, h: 5.2, rectRadius: 0.18,
          fill: { color: cardBg }, line: { color: border, width: 1.2 },
        });
        slide.addText(
          bullets.map((b) => ({
            text: b,
            options: { bullet: { indent: 22 }, breakLine: true, paraSpaceAfter: 16 },
          })),
          {
            x: 1.1, y: 1.85, w: 11.13, h: 4.4,
            fontSize: 20, color: ink, align, valign: 'middle',
            fontFace, rtlMode: rtl,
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
```[cite: 2]