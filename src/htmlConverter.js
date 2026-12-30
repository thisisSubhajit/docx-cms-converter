/**
 * Company CMS HTML Conversion Engine.
 * Converts parsed DOCX AST ({ blocks, images }) into formatted CMS HTML
 * matching company conventions (styled tables, FAQ accordions, Summary Box,
 * red callout labels, nofollow external links, centered scaled images).
 */
(function (global) {
  'use strict';

  const DEFAULT_OPTIONS = {
    mode: 'news',
    imageBaseUrl: 'https://image-static.collegedunia.com/public/image',
    internalDomains: ['collegedunia.com'],
    previewBaseUrl: 'https://html.onlineviewer.net',
    siteBaseUrl: 'https://collegedunia.com',
    examId: '',
    maxImageWidth: 1200,
    appendImageKitParams: false,
    autoStyleCta: true,
    excludeTopH1: true,
    stripHeadingBold: true,
    addHeadingIds: true,
    altOverrides: {},
    sectionClassOverrides: {},
  };

  function escapeHtml(str) {
    return String(str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;');
  }

  function escapeAttr(str) {
    return escapeHtml(str).replace(/"/g, '&quot;');
  }

  /**
   * Determines whether a hex color is an intentional red highlight vs dark/default text.
   */
  function isRedColor(hex) {
    if (!hex) return false;
    const clean = hex.replace(/^#/, '');
    if (clean.length !== 6) return false;
    const r = parseInt(clean.slice(0, 2), 16);
    const g = parseInt(clean.slice(2, 4), 16);
    const b = parseInt(clean.slice(4, 6), 16);
    return r >= 165 && g <= 85 && b <= 85;
  }

  function normalizeHref(rawHref, options, tracker) {
    if (!rawHref) return rawHref;
    let href = rawHref.trim();

    // Strip preview origin on #anchor links (e.g. https://html.onlineviewer.net/#release-date -> #release-date)
    const previewBase = (options.previewBaseUrl || '').replace(/\/+$/, '');
    if (previewBase) {
      const escaped = previewBase.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      const anchorRe = new RegExp(`^${escaped}/?#`, 'i');
      if (anchorRe.test(href)) {
        href = '#' + href.replace(anchorRe, '');
      } else if (href.toLowerCase().startsWith(previewBase.toLowerCase() + '/')) {
        const siteBase = (options.siteBaseUrl || '').replace(/\/+$/, '');
        if (siteBase) {
          href = siteBase + href.slice(previewBase.length);
          if (tracker) tracker.rewrotePreviewUrl = true;
        }
      }
    }

    // Substitute [exam_id] / %5Bexam_id%5D if provided, otherwise flag warning
    if (/(\[exam_id\]|%5Bexam_id%5D)/i.test(href)) {
      const examId = (options.examId || '').trim();
      if (examId) {
        href = href.replace(/(\[exam_id\]|%5Bexam_id%5D)/gi, encodeURIComponent(examId));
      } else if (tracker) {
        tracker.hasExamIdPlaceholder = true;
      }
    }

    return href;
  }

  function slugifyHeading(text) {
    return (text || '')
      .toLowerCase()
      .replace(/&/g, ' and ')
      .replace(/[^a-z0-9\s-]/g, '')
      .trim()
      .replace(/\s+/g, '-')
      .replace(/-+/g, '-') || 'section';
  }

  function normalizeForMatch(text) {
    return (text || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
  }
  function isInternalUrl(href, internalDomains) {
    if (!href) return true;
    if (href.startsWith('#') || href.startsWith('/')) return true;
    try {
      const u = new URL(href);
      const host = u.hostname.toLowerCase();
      return internalDomains.some((d) => {
        const dom = d.toLowerCase().trim();
        return dom && (host === dom || host.endsWith('.' + dom));
      });
    } catch {
      return false;
    }
  }

  function normalizeTokens(tokens, opts = {}) {
    const { stripBold = false, forceBoldOnLinks = false, stripColor = false, keepImages = false } = opts;
    const norm = [];

    for (const tok of tokens) {
      if (tok.type === 'br') {
        norm.push({ type: 'br' });
        continue;
      }
      if (tok.type === 'image') {
        if (keepImages) norm.push(tok);
        continue;
      }
      if (tok.type !== 'text') continue;

      const cleanText = tok.text.replace(/[\u200B\uFEFF]/g, '');
      if (!cleanText) continue;

      const bold = stripBold ? false : (tok.bold || (forceBoldOnLinks && Boolean(tok.href)));
      const red = stripColor ? false : isRedColor(tok.color);
      const item = {
        type: 'text',
        text: cleanText,
        href: tok.href || null,
        bold,
        italic: Boolean(tok.italic),
        underline: tok.href ? false : Boolean(tok.underline),
        strike: Boolean(tok.strike),
        vertAlign: tok.vertAlign || null,
        red,
      };

      const prev = norm[norm.length - 1];
      if (
        prev &&
        prev.type === 'text' &&
        prev.href === item.href &&
        prev.bold === item.bold &&
        prev.italic === item.italic &&
        prev.underline === item.underline &&
        prev.strike === item.strike &&
        prev.vertAlign === item.vertAlign &&
        prev.red === item.red
      ) {
        prev.text += item.text;
      } else {
        norm.push(item);
      }
    }

    return norm;
  }

  function renderStyledSegment(item, options) {
    let html = escapeHtml(item.text);

    if (item.vertAlign === 'superscript') html = `<sup>${html}</sup>`;
    else if (item.vertAlign === 'subscript') html = `<sub>${html}</sub>`;

    if (item.strike) html = `<s>${html}</s>`;
    if (item.underline) html = `<u>${html}</u>`;
    if (item.red) html = `<span style="color:#FF0000;">${html}</span>`;
    if (item.italic) html = `<i>${html}</i>`;
    if (item.bold) html = `<b>${html}</b>`;

    if (options.autoStyleCta && item.href && /^\s*check solutions\s*$/i.test(item.text)) {
      html = `<strong><span style="color:#FF0000;font-weight:bold;">${escapeHtml(item.text.trim())}</span></strong>`;
    }

    return html;
  }

  function renderTokens(tokens, options, renderOpts = {}, tracker = null) {
    const norm = normalizeTokens(tokens, {
      ...renderOpts,
      keepImages: Boolean(renderOpts.imageRenderer),
    });
    let out = '';
    let i = 0;

    while (i < norm.length) {
      const tok = norm[i];
      if (tok.type === 'br') {
        out += '<br />\n';
        i++;
        continue;
      }
      if (tok.type === 'image') {
        if (renderOpts.imageRenderer) {
          out += renderOpts.imageRenderer(tok);
        }
        i++;
        continue;
      }

      if (tok.href) {
        const rawHref = tok.href;
        // Group consecutive tokens sharing the same href
        let inner = '';
        let allBold = true;
        const group = [];
        while (i < norm.length && norm[i].type === 'text' && norm[i].href === rawHref) {
          group.push(norm[i]);
          if (!norm[i].bold) allBold = false;
          i++;
        }

        const href = normalizeHref(rawHref, options, tracker);

        // Special CTA table link: "Download PDF for ..."
        const combinedText = group.map((g) => g.text).join('');
        if (options.autoStyleCta && renderOpts.isCtaCell && /^\s*download pdf for\b/i.test(combinedText)) {
          const m = combinedText.match(/^(\s*download pdf for)(\s+)(.*)$/i);
          if (m) {
            inner = `<b><span style="color:#FF0000;">${escapeHtml(m[1].trim())}</span>${escapeHtml(m[2] + m[3])}</b>`;
          } else {
            inner = `<b>${escapeHtml(combinedText)}</b>`;
          }
        } else if (allBold && group.length > 1) {
          // Wrap whole link text in single <b> if every segment is bold
          const innerParts = group.map((g) => renderStyledSegment({ ...g, bold: false }, options)).join('');
          inner = `<b>${innerParts}</b>`;
        } else {
          inner = group.map((g) => renderStyledSegment(g, options)).join('');
        }

        const internal = isInternalUrl(href, options.internalDomains);
        const relAttr = internal ? '' : ' rel="nofollow"';
        out += `<a href="${escapeAttr(href)}"${relAttr} target="_blank">${inner}</a>`;
      } else {
        out += renderStyledSegment(tok, options);
        i++;
      }
    }

    return out.trim();
  }

  function tokensPlainText(tokens) {
    return tokens
      .map((t) => (t.type === 'text' ? t.text : t.type === 'br' ? '\n' : ''))
      .join('');
  }

  /**
   * Splits a token array at a given character offset in its plain text.
   */
  function splitTokensAtOffset(tokens, charOffset) {
    const left = [];
    const right = [];
    let pos = 0;

    for (const tok of tokens) {
      if (tok.type === 'br') {
        if (pos < charOffset) left.push(tok);
        else right.push(tok);
        pos += 1;
        continue;
      }
      if (tok.type !== 'text') continue;

      const len = tok.text.length;
      if (pos + len <= charOffset) {
        left.push(tok);
      } else if (pos >= charOffset) {
        right.push(tok);
      } else {
        const cut = charOffset - pos;
        const a = tok.text.slice(0, cut);
        const b = tok.text.slice(cut);
        if (a) left.push({ ...tok, text: a });
        if (b) right.push({ ...tok, text: b });
      }
      pos += len;
    }

    return [left, right];
  }

  /**
   * Strips leading prefix matching regex from tokens.
   */
  function stripLeadingRegex(tokens, regex) {
    const plain = tokensPlainText(tokens);
    const trimmedLeading = plain.length - plain.trimStart().length;
    const m = plain.trimStart().match(regex);
    if (!m) return { matched: false, tokens };
    const cut = trimmedLeading + m[0].length;
    const [, rest] = splitTokensAtOffset(tokens, cut);
    return { matched: true, matchText: m[0], tokens: rest };
  }

  function cleanImageAltTitle(title) {
    if (!title) return '';
    let t = title.trim();
    const cIdx = t.indexOf(':');
    if (cIdx !== -1 && t.length > 55) {
      return t.slice(0, cIdx).trim();
    }
    const qIdx = t.indexOf('?');
    if (qIdx !== -1) {
      return t.slice(0, qIdx).trim();
    }
    return t;
  }

  function computeImageDims(img, maxWidth) {
    const nw = img.naturalWidth || 1200;
    const nh = img.naturalHeight || 675;
    if (nw > maxWidth) {
      return {
        width: maxWidth,
        height: Math.round((nh * maxWidth) / nw),
      };
    }
    return { width: nw, height: nh };
  }

  function buildImageSrc(img, dims, options) {
    const base = (options.imageBaseUrl || '').replace(/\/+$/, '');
    let src = base ? `${base}/${img.filename}` : img.filename;
    if (options.appendImageKitParams) {
      src += `?tr=w-${dims.width},h-${dims.height},c-force`;
    }
    return src;
  }

  function renderListGroup(items, options, forceBoldOnLinks, tracker = null, imageRenderer = null) {
    // Supports flat and nested lists cleanly
    if (!items.length) return '';
    const baseType = items[0].listType || 'ul';
    const lines = [`<${baseType}>`];

    for (let i = 0; i < items.length; i++) {
      const item = items[i];
      const inner = renderTokens(item.tokens, options, { forceBoldOnLinks, imageRenderer }, tracker);
      lines.push(`\t<li>${inner}</li>`);
    }

    lines.push(`</${baseType}>`);
    return lines.join('\n');
  }

  function renderTocBox(tocItems, options, tracker) {
    const out = [
      '<table border="1" cellpadding="1" cellspacing="1" style="background-color: rgba(238, 238, 238, 0.533); border-color: rgb(204, 204, 204);">',
      '\t<tbody>',
      '\t\t<tr>',
      '\t\t\t<td>',
      '\t\t\t<p style="text-align: left;"><strong>Table of Contents</strong></p>',
      '',
      '\t\t\t<ol style="text-align: left; margin-left: 1rem;">',
    ];
    for (const item of tocItems) {
      const firstLink = item.tokens.find((t) => t.type === 'text' && t.href);
      const rawText = tokensPlainText(item.tokens).trim();
      if (firstLink) {
        const href = normalizeHref(firstLink.href, options, tracker);
        out.push(`\t\t\t\t<li><a href="${escapeAttr(href)}">${escapeHtml(rawText)}</a></li>`);
      } else {
        out.push(`\t\t\t\t<li>${escapeHtml(rawText)}</li>`);
      }
    }
    out.push('\t\t\t</ol>');
    out.push('\t\t\t</td>');
    out.push('\t\t</tr>');
    out.push('\t</tbody>');
    out.push('</table>');
    return out.join('\n');
  }

  function rowHasOnlyLinks(row) {
    const nonEmptyCells = row.filter((c) => !c.skip && c.paragraphs.some((p) => p.plainText.length > 0));
    if (!nonEmptyCells.length) return false;
    return nonEmptyCells.every((c) => {
      const toks = c.paragraphs.flatMap((p) => p.tokens).filter((t) => t.type === 'text' && t.text.trim());
      return toks.length > 0 && toks.every((t) => Boolean(t.href));
    });
  }

  function paragraphHasContent(p) {
    return p.plainText.length > 0 || p.tokens.some((t) => t.type === 'image');
  }

  function renderTable(tableBlock, options, expectLinkGrid = false, tracker = null, imageRenderer = null) {
    const rows = tableBlock.rows;
    if (!rows.length) return '';

    // Special Case 1: Key Summary 1x1 box
    if (rows.length === 1 && rows[0].length === 1) {
      const cell = rows[0][0];
      const nonEmptyPs = cell.paragraphs.filter(paragraphHasContent);
      if (nonEmptyPs.length > 0 && /^key\s+summary\s*:?/i.test(nonEmptyPs[0].plainText)) {
        const listItems = [];
        const firstStripped = stripLeadingRegex(nonEmptyPs[0].tokens, /^key\s+summary\s*:?\s*/i);
        if (tokensPlainText(firstStripped.tokens).trim()) {
          listItems.push(firstStripped.tokens);
        }
        for (let i = 1; i < nonEmptyPs.length; i++) {
          listItems.push(nonEmptyPs[i].tokens);
        }

        const out = [
          '<section class="summary-box">',
          '<h3 class="summary-box-h2" style="color: rgb(255, 0, 0);">Key Summary</h3>',
          '',
          '<ul class="summary-box-ul">',
        ];
        listItems.forEach((toks, idx) => {
          const cls = idx === 0 ? ' class="summary-box-li"' : '';
          out.push(`\t<li${cls}>${renderTokens(toks, options, {}, tracker)}</li>`);
        });
        out.push('</ul>');
        out.push('</section>');
        return { html: out.join('\n'), kind: 'summary-box' };
      }

      // Special Case 2: 1x1 "Direct Link..." CTA box (AI docs put label on P0 and URL in P1)
      if (nonEmptyPs.length >= 1 && /^direct\s+link\b/i.test(nonEmptyPs[0].plainText)) {
        const p0HasLink = nonEmptyPs[0].tokens.some((t) => Boolean(t.href));
        let foundHref = null;
        for (const p of nonEmptyPs) {
          const linkTok = p.tokens.find((t) => Boolean(t.href));
          if (linkTok) {
            foundHref = normalizeHref(linkTok.href, options, tracker);
            break;
          }
        }
        if (foundHref && !p0HasLink) {
          const p0Text = nonEmptyPs[0].plainText.trim();
          const soonMatch = p0Text.match(/^(.*?)(\s*\(Expected Soon\))\s*$/i);
          let labelHtml;
          if (soonMatch) {
            labelHtml = `${escapeHtml(soonMatch[1].trim())} <span style="color:#FF0000;"><em>${escapeHtml(soonMatch[2].trim())}</em></span>`;
          } else {
            labelHtml = escapeHtml(p0Text);
          }
          const internal = isInternalUrl(foundHref, options.internalDomains);
          const relAttr = internal ? '' : ' rel="nofollow"';
          const ctaHtml = [
            '<table class="table table-striped style_table" style="width: 100%;">',
            '\t<tbody>',
            '\t\t<tr>',
            `\t\t\t<td style="text-align: center;"><b><a href="${escapeAttr(foundHref)}"${relAttr} target="_blank">${labelHtml}</a></b></td>`,
            '\t\t</tr>',
            '\t</tbody>',
            '</table>',
          ].join('\n');
          return { html: ctaHtml, kind: 'cta-table' };
        }
      }

      // Special Case 3: Standard 1x1 CTA Link box
      const cellHtml = nonEmptyPs
        .map((p) => renderTokens(p.tokens, options, { isCtaCell: true, imageRenderer }, tracker))
        .join('<br />\n\t\t\t');
      const ctaHtml = [
        '<table class="table table-striped style_table" style="width: 100%;">',
        '\t<tbody>',
        '\t\t<tr>',
        `\t\t\t<td style="text-align: center;">${cellHtml}</td>`,
        '\t\t</tr>',
        '\t</tbody>',
        '</table>',
      ].join('\n');
      return { html: ctaHtml, kind: 'cta-table' };
    }

    const isLinkGrid =
      (expectLinkGrid && rowHasOnlyLinks(rows[0])) ||
      (rows.length >= 2 && rowHasOnlyLinks(rows[0]) && rowHasOnlyLinks(rows[1]));

    // Standard data table (or link-grid table)
    const lines = ['<table class="table table-striped style_table" style="width: 100%;">', '\t<tbody>'];
    for (let r = 0; r < rows.length; r++) {
      lines.push('\t\t<tr>');
      const isHeader = r === 0 && !isLinkGrid;
      for (const cell of rows[r]) {
        if (cell.skip) continue;
        const attrs = [];
        if (cell.rowspan > 1) attrs.push(`rowspan="${cell.rowspan}"`);
        if (cell.colspan > 1) attrs.push(`colspan="${cell.colspan}"`);
        const attrStr = attrs.length ? ' ' + attrs.join(' ') : '';

        const nonEmptyPs = cell.paragraphs.filter(paragraphHasContent);
        const content = nonEmptyPs
          .map((p) =>
            renderTokens(p.tokens, options, { stripBold: isHeader, forceBoldOnLinks: isLinkGrid, imageRenderer }, tracker)
          )
          .join('<br />\n\t\t\t');

        if (isHeader) {
          lines.push(`\t\t\t<th${attrStr}><b>${content}</b></th>`);
        } else {
          lines.push(`\t\t\t<td${attrStr}>${content}</td>`);
        }
      }
      lines.push('\t\t</tr>');
    }
    lines.push('\t</tbody>');
    lines.push('</table>');
    return { html: lines.join('\n'), kind: 'table' };
  }

  function renderFaqGroup(faqItems, options, tracker = null, imageRenderer = null) {
    if (!faqItems.length) return '';
    const out = ['<div id="faq_id">'];

    for (let i = 0; i < faqItems.length; i++) {
      const item = faqItems[i];
      const qHtml = renderTokens(item.questionTokens, options, { stripBold: true }, tracker);
      out.push(`<p class="accordio"><strong>Ques. ${qHtml}</strong></p>`);
      out.push('');
      out.push('<div class="liv">');

      item.answerBlocks.forEach((ab, idx) => {
        const ansLabel = item.answerPrefix || 'Ans.';
        if (ab.kind === 'paragraph') {
          const prefix = idx === 0 ? `<strong>${ansLabel}</strong> ` : '';
          const aHtml = renderTokens(ab.tokens, options, { imageRenderer }, tracker);
          out.push(`<p>${prefix}${aHtml}</p>`);
        } else if (ab.kind === 'list') {
          if (idx === 0) {
            out.push(`<p><strong>${ansLabel}</strong></p>`);
          }
          out.push(renderListGroup(ab.items, options, false, tracker, imageRenderer));
        }
      });

      out.push('</div>');
      if (i < faqItems.length - 1) out.push('');
    }

    out.push('</div>');
    return out.join('\n');
  }

  const Q_REGEX = /^(?:Ques\.|Ques:|Question\s*:?|Q\.|Q\s*:)\s*/i;
  const A_REGEX = /^(Ans\.|Ans:|Answer\s*:?|A\.|A:)\s*/i;
  const INLINE_ANS_REGEX = /\?\s*(Ans\.|Ans:|Answer\s*:)\s*/i;
  const CALLOUT_PREFIX_REGEX = /^(Related Links|Related Articles|Also Check|Also Read|Check)\s*:?\s*/i;
  const SOURCE_REGEX = /^Source\s*:\s*/i;
  const NOTE_REGEX = /^Note\s*:\s*/i;

  const SILO_SUBSECTION_EXCLUSIONS = /\b(release\s*date|important\s*dates|dates|how\s*to\s*download|how\s*to\s*fill|details\s*mentioned|instructions|related\s*queries|conclusion|key\s*summary|fee|fees|correction\s*window|centres|centers|statistics|link)\b/i;

  const SILO_SECTION_RULES = [
    { re: /\bfaq\b|\bfaqs\b/i, cls: 'cdcms_faqs' },
    { re: /\bsyllabus\b/i, cls: 'cdcms_syllabus' },
    { re: /\beligib/i, cls: 'cdcms_eligibility' },
    { re: /\bexam\s*pattern\b|\bpaper\s*pattern\b/i, cls: 'cdcms_exam_pattern' },
    { re: /\bapplication\s*process\b|\bhow\s*to\s*apply\b/i, cls: 'cdcms_application_process' },
    { re: /\bpreparation\b|\bhow\s*to\s*prepare\b|\bstudy\s*plan\b/i, cls: 'cdcms_preparation' },
    { re: /\bquestion\s*papers?\b|\bpyq/i, cls: 'cdcms_question_paper' },
    { re: /\bmock\s*test/i, cls: 'cdcms_mock_test' },
    { re: /\badmit\s*card\b|\bhall\s*ticket\b/i, cls: 'cdcms_admit_card' },
    { re: /\banswer\s*key/i, cls: 'cdcms_answer_keys' },
    { re: /\bmarks\s*vs\s*rank\b|\bscore\s*vs\s*percentile\b/i, cls: 'cdcms_comparison' },
    { re: /\bcut[\s-]*off/i, cls: 'cdcms_cut_off' },
    { re: /\bcounsell?ing\b/i, cls: 'cdcms_counselling' },
    { re: /\bhighlights\b/i, cls: 'cdcms_exam_highlights' },
    { re: /\bresult\b|\brank\s*card\b/i, cls: 'cdcms_result' },
  ];

  function resolveSiloSectionClass(title, usedClasses) {
    const t = title || '';
    // FAQs and Eligibility always get their semantic class; other sections skip generic sub-section headings
    if (!/\b(faq|faqs|eligib|question\s*papers?|pyq|syllabus|exam\s*pattern|mock\s*test|counsell?ing|cut[\s-]*off|answer\s*key)/i.test(t) && SILO_SUBSECTION_EXCLUSIONS.test(t)) {
      return null;
    }
    for (const rule of SILO_SECTION_RULES) {
      if (rule.re.test(t) && !usedClasses.has(rule.cls)) {
        usedClasses.add(rule.cls);
        return rule.cls;
      }
    }
    return null;
  }

  function renderSiloTocBox(tocEntries) {
    const out = [
      '<table border="1" cellpadding="1" cellspacing="1" style="background-color: rgba(238, 238, 238, 0.533); border-color: rgb(204, 204, 204);">',
      '\t<tbody>',
      '\t\t<tr>',
      '\t\t\t<td>',
      '\t\t\t<p style="text-align: left;"><strong>Table of Contents</strong></p>',
      '',
      '\t\t\t<ol style="text-align: left; margin-left: 1rem;">',
    ];
    for (const entry of tocEntries) {
      out.push(`\t\t\t\t<li><a href="#${escapeAttr(entry.id)}">${escapeHtml(entry.text)}</a></li>`);
    }
    out.push('\t\t\t</ol>');
    out.push('\t\t\t</td>');
    out.push('\t\t</tr>');
    out.push('\t</tbody>');
    out.push('</table>');
    return out.join('\n');
  }

  function detectAnswerPrefix(matchText) {
    return /^ans\s*:/i.test((matchText || '').trim()) ? 'Ans:' : 'Ans.';
  }

  function extractYouTubeVideoId(rawUrl) {
    if (!rawUrl) return null;
    try {
      const u = new URL(rawUrl.trim());
      const host = u.hostname.toLowerCase().replace(/^www\./, '').replace(/^m\./, '');
      if (host === 'youtu.be') {
        const id = u.pathname.replace(/^\/+/, '').split('/')[0];
        return /^[a-zA-Z0-9_-]{6,20}$/.test(id) ? id : null;
      }
      if (host === 'youtube.com' || host === 'youtube-nocookie.com') {
        if (u.pathname === '/watch') {
          const v = u.searchParams.get('v');
          return v && /^[a-zA-Z0-9_-]{6,20}$/.test(v) ? v : null;
        }
        const m = u.pathname.match(/^\/(?:embed|shorts|live)\/([a-zA-Z0-9_-]{6,20})/);
        if (m) return m[1];
      }
    } catch {
      return null;
    }
    return null;
  }

  function parseStandaloneYouTubeParagraph(textTokens, plainText) {
    const trimmed = (plainText || '').trim();
    if (!trimmed) return null;

    // Case 1: Markdown link syntax [Title](https://www.youtube.com/watch?v=...)
    const mdMatch = trimmed.match(/^\[([^\]]+)\]\((https?:\/\/[^\s)]+)\)\s*$/i);
    if (mdMatch) {
      const videoId = extractYouTubeVideoId(mdMatch[2]);
      if (videoId) {
        return { videoId, title: mdMatch[1].trim() || 'YouTube video player' };
      }
    }

    // Case 2: Bare YouTube URL
    if (/^https?:\/\/[^\s]+$/i.test(trimmed)) {
      const videoId = extractYouTubeVideoId(trimmed);
      if (videoId) {
        return { videoId, title: 'YouTube video player' };
      }
    }

    // Case 3: Entire paragraph is a single YouTube hyperlink
    const nonEmptyTextTokens = textTokens.filter((t) => t.type === 'text' && t.text.trim().length > 0);
    if (nonEmptyTextTokens.length > 0 && nonEmptyTextTokens.every((t) => Boolean(t.href))) {
      const firstHref = nonEmptyTextTokens[0].href;
      if (nonEmptyTextTokens.every((t) => t.href === firstHref)) {
        const videoId = extractYouTubeVideoId(firstHref);
        if (videoId) {
          const title = /^https?:\/\//i.test(trimmed) ? 'YouTube video player' : trimmed;
          return { videoId, title };
        }
      }
    }

    return null;
  }

  function trimLeadingBreaks(tokens) {
    let idx = 0;
    while (idx < tokens.length) {
      const t = tokens[idx];
      if (t.type === 'br') {
        idx++;
        continue;
      }
      if (t.type === 'text' && !t.text.trim()) {
        idx++;
        continue;
      }
      break;
    }
    const sliced = tokens.slice(idx);
    if (sliced.length && sliced[0].type === 'text') {
      sliced[0] = { ...sliced[0], text: sliced[0].text.replace(/^\s+/, '') };
    }
    return sliced;
  }

  function parseFaqParagraph(tokens) {
    const plain = tokensPlainText(tokens).trim();
    const qMatch = plain.match(Q_REGEX);
    if (!qMatch) return null;

    // Strip leading "Ques." / "Q."
    const strippedQ = trimLeadingBreaks(stripLeadingRegex(tokens, Q_REGEX).tokens);
    const strippedPlain = tokensPlainText(strippedQ);

    // Case 1: Inline "Ques. ...? Ans. ..." or "Ques. ...? Ans: ..."
    const inlineAns = strippedPlain.match(INLINE_ANS_REGEX);
    if (inlineAns) {
      const qEnd = inlineAns.index + 1; // keep '?' in question
      const aStart = inlineAns.index + inlineAns[0].length;
      const [qPart] = splitTokensAtOffset(strippedQ, qEnd);
      const [, aPart] = splitTokensAtOffset(strippedQ, aStart);
      return {
        questionTokens: qPart,
        inlineAnswerTokens: trimLeadingBreaks(aPart),
        answerPrefix: detectAnswerPrefix(inlineAns[1]),
      };
    }

    // Case 2: Inline "Ques. ...? Keep resources minimal:" (answer immediately after '?' without Ans.)
    const qMarkIdx = strippedPlain.indexOf('?');
    if (qMarkIdx !== -1) {
      const afterQ = strippedPlain.slice(qMarkIdx + 1).trim();
      if (afterQ.length > 3) {
        const [qPart, aPart] = splitTokensAtOffset(strippedQ, qMarkIdx + 1);
        return { questionTokens: qPart, inlineAnswerTokens: trimLeadingBreaks(aPart), answerPrefix: 'Ans.' };
      }
    }

    return { questionTokens: strippedQ, inlineAnswerTokens: null, answerPrefix: null };
  }

  /**
   * Main conversion entry point.
   */
  function convertDocxToHtml(parsed, userOptions = {}) {
    const options = { ...DEFAULT_OPTIONS, ...userOptions };
    const isSilo = options.mode === 'silo';
    const { blocks, images } = parsed;

    const imgById = new Map(images.map((im) => [im.id, im]));
    const htmlChunks = [];
    const warnings = [];
    const resolvedImages = [];
    const headingsOutline = [];

    const tracker = {
      rewrotePreviewUrl: false,
      hasExamIdPlaceholder: false,
    };

    const h2IdByBlockIdx = new Map();
    const h3IdByBlockIdx = new Map();
    const siloTocEntries = [];

    if (isSilo) {
      let seqId = 0;
      for (let i = 0; i < blocks.length; i++) {
        const b = blocks[i];
        if (b.type !== 'paragraph' || b.numId || !b.plainText) continue;
        if (/^table\s+of\s+contents\s*:?$/i.test(b.plainText)) continue;
        if (b.headingLevel === 2) {
          const id = String(++seqId);
          h2IdByBlockIdx.set(i, id);
          siloTocEntries.push({ id, text: b.plainText });
        } else if (b.headingLevel === 3) {
          const textTokens = b.tokens.filter((t) => t.type !== 'image');
          if (b.plainText.match(CALLOUT_PREFIX_REGEX) || parseFaqParagraph(textTokens)) continue;
          const id = String(++seqId);
          h3IdByBlockIdx.set(i, id);
        }
      }
    } else {
      // News mode: pre-scan Table of Contents anchors so <h2> ids sync with TOC #anchor links
      const tocAnchorByNormText = new Map();
      for (let i = 0; i < blocks.length; i++) {
        const b = blocks[i];
        if (b.type === 'paragraph' && /^table\s+of\s+contents\s*:?$/i.test(b.plainText)) {
          for (let j = i + 1; j < blocks.length; j++) {
            const nb = blocks[j];
            if (nb.type !== 'paragraph' || (!nb.numId && nb.plainText)) {
              if (nb.type === 'paragraph' && !nb.plainText) continue;
              break;
            }
            if (nb.numId) {
              const linkTok = nb.tokens.find((t) => t.type === 'text' && t.href);
              if (linkTok) {
                const normHref = normalizeHref(linkTok.href, options, null);
                if (normHref.startsWith('#') && normHref.length > 1) {
                  tocAnchorByNormText.set(normalizeForMatch(nb.plainText), normHref.slice(1));
                }
              }
            }
          }
        }
      }

      const usedHeadingIds = new Set();
      if (options.addHeadingIds) {
        for (let i = 0; i < blocks.length; i++) {
          const b = blocks[i];
          if (b.type === 'paragraph' && b.headingLevel === 2 && !b.numId && b.plainText) {
            const normH2 = normalizeForMatch(b.plainText);
            let id = tocAnchorByNormText.get(normH2) || '';
            if (!id) {
              for (const [tocText, anchor] of tocAnchorByNormText.entries()) {
                if (tocText.length >= 6 && (normH2.includes(tocText) || tocText.includes(normH2))) {
                  id = anchor;
                  break;
                }
              }
            }
            if (!id) {
              id = slugifyHeading(b.plainText);
            }
            let uniqueId = id;
            let n = 2;
            while (usedHeadingIds.has(uniqueId)) {
              uniqueId = `${id}-${n++}`;
            }
            usedHeadingIds.add(uniqueId);
            h2IdByBlockIdx.set(i, uniqueId);
          }
        }
      }
    }

    const siloSections = [];
    const usedSiloSemanticClasses = new Set();
    let siloFallbackNum = 2;
    let siloSectionIdx = 0;
    let currentSiloSection = isSilo
      ? { index: 0, h2Id: null, title: 'Intro', autoClassName: 'cdcms_section1', className: (options.sectionClassOverrides && options.sectionClassOverrides[0]) || 'cdcms_section1', chunks: htmlChunks }
      : null;
    let siloTocInserted = false;

    function pushChunk(chunk) {
      if (isSilo && currentSiloSection) {
        currentSiloSection.chunks.push(chunk);
      } else {
        htmlChunks.push(chunk);
      }
    }

    function openSiloH2Section(h2Title, h2Id) {
      if (!siloTocInserted && siloTocEntries.length > 0) {
        currentSiloSection.chunks.push(renderSiloTocBox(siloTocEntries));
        siloTocInserted = true;
      }
      if (currentSiloSection.chunks.length > 0) {
        siloSections.push(currentSiloSection);
      }
      siloSectionIdx += 1;
      const semantic = resolveSiloSectionClass(h2Title, usedSiloSemanticClasses);
      const autoClassName = semantic || `cdcms_section${siloFallbackNum++}`;
      const override = options.sectionClassOverrides && options.sectionClassOverrides[siloSectionIdx];
      currentSiloSection = {
        index: siloSectionIdx,
        h2Id,
        title: h2Title,
        autoClassName,
        className: (override || autoClassName).trim() || autoClassName,
        chunks: [],
      };
    }

    let articleTitle = '';
    let skippedTopH1 = false;
    let currentH2 = '';
    let expectLinkList = false;

    let pendingListItems = [];
    let pendingFaqItems = [];
    let activeFaqItem = null;

    let stats = {
      h2Count: 0,
      tableCount: 0,
      faqCount: 0,
      imageCount: 0,
      summaryBoxCount: 0,
      wordCount: 0,
    };

    function flushList() {
      if (!pendingListItems.length) return;
      if (activeFaqItem) {
        activeFaqItem.answerBlocks.push({ kind: 'list', items: pendingListItems });
      } else {
        pushChunk(renderListGroup(pendingListItems, options, expectLinkList, tracker, inlineImageRenderer));
        expectLinkList = false;
      }
      pendingListItems = [];
    }

    function flushFaq() {
      flushList();
      if (!pendingFaqItems.length) return;
      pushChunk(renderFaqGroup(pendingFaqItems, options, tracker, inlineImageRenderer));
      stats.faqCount += pendingFaqItems.length;
      pendingFaqItems = [];
      activeFaqItem = null;
    }

    function resolveAndRecordImage(it, wrapCenterDiv) {
      const img = imgById.get(it.imageId);
      if (!img) return '';
      const dims = computeImageDims(img, options.maxImageWidth);
      const autoAlt =
        img.docAlt ||
        (img.index === 1 && !currentH2 ? cleanImageAltTitle(articleTitle) : currentH2 || cleanImageAltTitle(articleTitle) || img.filename);
      const alt = options.altOverrides[img.id] !== undefined ? options.altOverrides[img.id] : autoAlt;
      const src = buildImageSrc(img, dims, options);

      resolvedImages.push({
        ...img,
        outputWidth: dims.width,
        outputHeight: dims.height,
        autoAlt,
        alt,
        src,
      });
      stats.imageCount += 1;
      const imgTag = `<img alt="${escapeAttr(alt)}" height="${dims.height}" src="${escapeAttr(src)}" width="${dims.width}" />`;
      let inner = imgTag;
      if (it.href) {
        const href = normalizeHref(it.href, options, tracker);
        const internal = isInternalUrl(href, options.internalDomains);
        const relAttr = internal ? '' : ' rel="nofollow"';
        inner = `<a href="${escapeAttr(href)}"${relAttr} target="_blank">${imgTag}</a>`;
      }
      return wrapCenterDiv ? `<div style="text-align:center">${inner}</div>` : inner;
    }

    function inlineImageRenderer(it) {
      return resolveAndRecordImage(it, true);
    }

    function emitImages(imgTokens) {
      for (const it of imgTokens) {
        const html = resolveAndRecordImage(it, true);
        if (html) pushChunk(html);
      }
    }

    function splitImagesAroundText(tokens) {
      const firstTextIdx = tokens.findIndex((t) => t.type === 'text' && t.text.trim().length > 0);
      if (firstTextIdx === -1) {
        return {
          imgBefore: tokens.filter((t) => t.type === 'image'),
          imgAfter: [],
        };
      }
      const imgBefore = [];
      const imgAfter = [];
      tokens.forEach((t, i) => {
        if (t.type !== 'image') return;
        if (i < firstTextIdx) imgBefore.push(t);
        else imgAfter.push(t);
      });
      return { imgBefore, imgAfter };
    }

    for (let idx = 0; idx < blocks.length; idx++) {
      const block = blocks[idx];

      if (block.type === 'table') {
        flushFaq();
        const res = renderTable(block, options, expectLinkList, tracker, inlineImageRenderer);
        if (res && res.html) {
          pushChunk(res.html);
          if (res.kind === 'summary-box') stats.summaryBoxCount += 1;
          else stats.tableCount += 1;
        }
        expectLinkList = false;
        continue;
      }

      // Paragraph block
      const imgTokens = block.tokens.filter((t) => t.type === 'image');
      const textTokens = block.tokens.filter((t) => t.type !== 'image');
      const hasText = tokensPlainText(textTokens).trim().length > 0;
      const { imgBefore, imgAfter } = splitImagesAroundText(block.tokens);

      // Skip empty paragraphs
      if (!hasText && imgTokens.length === 0) {
        continue;
      }

      if (hasText) {
        stats.wordCount += block.plainText.split(/\s+/).filter(Boolean).length;
      }

      // Top Heading1 -> capture as Article Title and omit if configured (preserve any images in it)
      if (block.headingLevel === 1 && !skippedTopH1) {
        articleTitle = block.plainText;
        skippedTopH1 = true;
        if (options.excludeTopH1) {
          if (imgTokens.length > 0) {
            emitImages(imgTokens);
          }
          continue;
        }
      }

      // Images-only paragraph
      if (imgTokens.length > 0 && !hasText) {
        flushFaq();
        expectLinkList = false;
        emitImages(imgTokens);
        continue;
      }

      // Table of Contents block (Heading or bold paragraph followed by #anchor list)
      if (!block.numId && /^table\s+of\s+contents\s*:?$/i.test(block.plainText)) {
        const tocItems = [];
        let j = idx + 1;
        while (j < blocks.length) {
          const nb = blocks[j];
          if (nb.type === 'paragraph' && !nb.plainText && !nb.tokens.some((t) => t.type === 'image')) {
            j++;
            continue;
          }
          if (nb.type === 'paragraph' && nb.numId) {
            tocItems.push(nb);
            j++;
            continue;
          }
          break;
        }
        if (tocItems.length > 0) {
          flushFaq();
          expectLinkList = false;
          if (imgBefore.length) emitImages(imgBefore);
          if (!isSilo) {
            pushChunk(renderTocBox(tocItems, options, tracker));
          }
          if (imgAfter.length) emitImages(imgAfter);
          idx = j - 1;
          continue;
        }
      }

      // Detect callouts & FAQ questions even if styled as Heading3/Heading4 in AI-generated docs
      if (block.headingLevel >= 3 && !block.numId) {
        const hCallout = block.plainText.match(CALLOUT_PREFIX_REGEX);
        if (hCallout) {
          // Fall through to callout handler below by NOT returning as <h3>/<h4>
        } else if (parseFaqParagraph(textTokens)) {
          // Fall through to FAQ handler below
        } else {
          flushFaq();
          expectLinkList = false;
          if (imgBefore.length) emitImages(imgBefore);
          const tag = `h${block.headingLevel}`;
          const content = renderTokens(textTokens, options, { stripBold: options.stripHeadingBold }, tracker);
          const h3Id = isSilo && block.headingLevel === 3 ? h3IdByBlockIdx.get(idx) : null;
          const idAttr = h3Id ? ` id="${escapeAttr(h3Id)}"` : '';
          pushChunk(`<${tag}${idAttr}>${content}</${tag}>`);
          headingsOutline.push({ level: block.headingLevel, text: block.plainText, id: h3Id || null });
          if (imgAfter.length) emitImages(imgAfter);
          continue;
        }
      }

      // Headings H2 (emit any leading images BEFORE updating currentH2 so alt uses previous H2)
      if (block.headingLevel === 2 && !block.numId) {
        flushFaq();
        expectLinkList = false;
        if (imgBefore.length) emitImages(imgBefore);
        const content = renderTokens(textTokens, options, {
          stripBold: options.stripHeadingBold,
        }, tracker);
        const h2Id = h2IdByBlockIdx.get(idx);
        if (isSilo) {
          openSiloH2Section(block.plainText, h2Id || null);
        }
        const idAttr = h2Id ? ` id="${escapeAttr(h2Id)}"` : '';
        pushChunk(`<h2${idAttr}>${content}</h2>`);
        currentH2 = block.plainText;
        stats.h2Count += 1;
        headingsOutline.push({ level: 2, text: block.plainText, id: h2Id || null });
        if (imgAfter.length) emitImages(imgAfter);
        continue;
      }

      // List item
      if (block.numId) {
        if (
          pendingListItems.length > 0 &&
          pendingListItems[0].listType !== block.listType
        ) {
          flushList();
        }
        pendingListItems.push({
          listType: block.listType || 'ul',
          ilvl: block.ilvl || 0,
          tokens: block.tokens,
        });
        continue;
      }

      // Not a list item -> flush pending list first
      flushList();

      // Callout labels: Related Links:, Related Articles:, Check:, Also Read:, Also Check: (standalone or inline with link)
      // Note: the callout label itself is never hyperlinked even if mistakenly linked in the .docx.
      const calloutMatch = block.plainText.match(CALLOUT_PREFIX_REGEX);
      if (calloutMatch) {
        flushFaq();
        if (imgBefore.length) emitImages(imgBefore);
        const label = calloutMatch[1];
        const normalizedLabel =
          /^related links$/i.test(label) ? 'Related Links:' :
          /^related articles$/i.test(label) ? 'Related Articles:' :
          /^also read$/i.test(label) ? 'Also Read:' :
          /^also check$/i.test(label) ? 'Also Check:' :
          'Check:';
        const stripped = stripLeadingRegex(textTokens, CALLOUT_PREFIX_REGEX).tokens;
        const hasInlineRest = tokensPlainText(stripped).trim().length > 0;
        const hasLinkInRest = stripped.some((t) => Boolean(t.href));

        if (!hasInlineRest) {
          pushChunk(`<p><b><span style="color:#FF0000;">${normalizedLabel}</span></b></p>`);
          expectLinkList = true;
          if (imgAfter.length) emitImages(imgAfter);
          continue;
        }
        if (hasLinkInRest) {
          const restHtml = renderTokens(stripped, options, { stripColor: true, forceBoldOnLinks: true }, tracker);
          pushChunk(`<p><b><span style="color:#FF0000;">${normalizedLabel}</span> </b>${restHtml}</p>`);
          expectLinkList = false;
          if (imgAfter.length) emitImages(imgAfter);
          continue;
        }
      }

      // Source: line
      if (SOURCE_REGEX.test(block.plainText)) {
        flushFaq();
        expectLinkList = false;
        if (imgBefore.length) emitImages(imgBefore);
        const stripped = stripLeadingRegex(textTokens, SOURCE_REGEX).tokens;
        const restHtml = renderTokens(stripped, options, { stripColor: true, forceBoldOnLinks: true }, tracker);
        pushChunk(
          `<p><i><b><span style="color:#FF0000;font-style:italic;">Source:</span> </b></i>${restHtml}</p>`
        );
        if (imgAfter.length) emitImages(imgAfter);
        continue;
      }

      // Silo Note: blockquote
      if (isSilo && NOTE_REGEX.test(block.plainText)) {
        flushFaq();
        expectLinkList = false;
        if (imgBefore.length) emitImages(imgBefore);
        const stripped = stripLeadingRegex(textTokens, NOTE_REGEX).tokens;
        const restHtml = renderTokens(stripped, options, { stripColor: true }, tracker);
        pushChunk(
          `<blockquote>\n<p><b><em><span style="color:#FF0000;">Note:</span></em> </b>${restHtml}</p>\n</blockquote>`
        );
        if (imgAfter.length) emitImages(imgAfter);
        continue;
      }

      // FAQ Question detection
      const faqQ = parseFaqParagraph(textTokens);
      if (faqQ) {
        expectLinkList = false;
        if (imgBefore.length) {
          flushFaq();
          emitImages(imgBefore);
        }
        const item = {
          questionTokens: faqQ.questionTokens,
          answerBlocks: [],
          answerPrefix: faqQ.answerPrefix || 'Ans.',
        };
        if (faqQ.inlineAnswerTokens && tokensPlainText(faqQ.inlineAnswerTokens).trim()) {
          item.answerBlocks.push({ kind: 'paragraph', tokens: faqQ.inlineAnswerTokens });
          warnings.push(`Auto-split inline Ques./Ans. in: "${block.plainText.slice(0, 60)}..."`);
        }
        pendingFaqItems.push(item);
        activeFaqItem = item;
        if (imgAfter.length) {
          flushFaq();
          emitImages(imgAfter);
        }
        continue;
      }

      // FAQ Answer detection (or continuation paragraph when an FAQ question has no answer yet)
      if (activeFaqItem) {
        const ansStripped = stripLeadingRegex(textTokens, A_REGEX);
        if (ansStripped.matched) {
          if (activeFaqItem.answerBlocks.length === 0) {
            activeFaqItem.answerPrefix = detectAnswerPrefix(ansStripped.matchText);
          }
          const cleanedAns = trimLeadingBreaks(ansStripped.tokens);
          if (tokensPlainText(cleanedAns).trim() || imgTokens.length > 0) {
            activeFaqItem.answerBlocks.push({
              kind: 'paragraph',
              tokens: [...imgBefore, ...cleanedAns, ...imgAfter],
            });
          }
          continue;
        }
        if (activeFaqItem.answerBlocks.length === 0) {
          activeFaqItem.answerBlocks.push({ kind: 'paragraph', tokens: block.tokens });
          continue;
        }
        // Otherwise, regular prose after a completed FAQ -> close FAQ container
        flushFaq();
      }

      expectLinkList = false;

      // Standalone YouTube embed paragraph
      if (hasText && imgTokens.length === 0) {
        const yt = parseStandaloneYouTubeParagraph(textTokens, block.plainText);
        if (yt) {
          pushChunk(
            `<p><iframe allow="accelerometer; autoplay; clipboard-write; encrypted-media; gyroscope; picture-in-picture; web-share" allowfullscreen="" frameborder="0" height="582" referrerpolicy="strict-origin-when-cross-origin" src="https://www.youtube.com/embed/${escapeAttr(yt.videoId)}" title="${escapeAttr(yt.title)}" width="1035"></iframe></p>`
          );
          continue;
        }
      }

      // Standard paragraph (preserving image order before/after text)
      if (imgBefore.length > 0) {
        emitImages(imgBefore);
      }
      if (hasText) {
        pushChunk(`<p>${renderTokens(textTokens, options, {}, tracker)}</p>`);
      }
      if (imgAfter.length > 0) {
        emitImages(imgAfter);
      }
    }

    flushFaq();

    let finalHtml;
    if (isSilo) {
      if (currentSiloSection && currentSiloSection.chunks.length > 0) {
        siloSections.push(currentSiloSection);
      }
      finalHtml = siloSections
        .map((sec) => `<div class="${escapeAttr(sec.className)}">\n${sec.chunks.join('\n\n')}\n</div>`)
        .join('\n\n');
    } else {
      finalHtml = htmlChunks.join('\n\n');
    }

    if (tracker.hasExamIdPlaceholder) {
      warnings.push('Links contain [exam_id] placeholder — enter an Exam ID above to replace it.');
    }

    return {
      html: finalHtml,
      articleTitle,
      images: resolvedImages,
      headingsOutline,
      sections: siloSections.map((s) => ({
        index: s.index,
        h2Id: s.h2Id,
        title: s.title,
        className: s.className,
        autoClassName: s.autoClassName,
      })),
      stats,
      warnings,
      hasExamIdPlaceholder: tracker.hasExamIdPlaceholder,
      rewrotePreviewUrl: tracker.rewrotePreviewUrl,
    };
  }

  global.AppHtmlConverter = { convertDocxToHtml, DEFAULT_OPTIONS };
})(window);
