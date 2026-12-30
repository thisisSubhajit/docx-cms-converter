/**
 * Client-side DOCX XML & Media Parser.
 * Parses word/document.xml, word/_rels/document.xml.rels, word/numbering.xml,
 * word/styles.xml, and word/media/* into a clean intermediate AST.
 */
(function (global) {
  'use strict';

  const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
  const V_NS = 'urn:schemas-microsoft-com:vml';

  function decodeXml(bytes) {
    if (!bytes) return null;
    const text = new TextDecoder('utf-8').decode(bytes);
    return new DOMParser().parseFromString(text, 'application/xml');
  }

  function childByTag(el, localName) {
    if (!el) return null;
    for (let i = 0; i < el.childNodes.length; i++) {
      const n = el.childNodes[i];
      if (n.nodeType === 1 && n.localName === localName) return n;
    }
    return null;
  }

  function childrenByTag(el, localName) {
    const out = [];
    if (!el) return out;
    for (let i = 0; i < el.childNodes.length; i++) {
      const n = el.childNodes[i];
      if (n.nodeType === 1 && n.localName === localName) out.push(n);
    }
    return out;
  }

  function attrW(el, name) {
    if (!el) return null;
    return el.getAttributeNS(W_NS, name) ?? el.getAttribute('w:' + name) ?? el.getAttribute(name);
  }

  function isToggleOn(el, localName) {
    const node = childByTag(el, localName);
    if (!node) return false;
    const val = attrW(node, 'val');
    if (val === null || val === undefined || val === '') return true;
    return val !== '0' && val.toLowerCase() !== 'false' && val.toLowerCase() !== 'off';
  }

  /**
   * Reads natural pixel dimensions from PNG, JPEG, GIF, or WebP binary headers.
   */
  function getImageDimensions(bytes, ext) {
    if (!bytes || bytes.length < 24) return { width: 0, height: 0 };
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

    // PNG: 89 50 4E 47 0D 0A 1A 0A, IHDR width at 16, height at 20
    if (bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47) {
      return {
        width: view.getUint32(16, false),
        height: view.getUint32(20, false),
      };
    }

    // GIF: GIF87a / GIF89a, little-endian uint16 at 6, 8
    if (bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46) {
      return {
        width: view.getUint16(6, true),
        height: view.getUint16(8, true),
      };
    }

    // JPEG: FF D8 ... scan SOF0..SOF3 / SOF5..SOF7 / SOF9..SOF11 / SOF13..SOF15
    if (bytes[0] === 0xff && bytes[1] === 0xd8) {
      let i = 2;
      while (i + 9 < bytes.length) {
        if (bytes[i] !== 0xff) {
          i++;
          continue;
        }
        const marker = bytes[i + 1];
        if (marker === 0xd8 || marker === 0xd9 || marker === 0x00 || (marker >= 0xd0 && marker <= 0xd7)) {
          i += 2;
          continue;
        }
        const len = view.getUint16(i + 2, false);
        const isSof =
          (marker >= 0xc0 && marker <= 0xc3) ||
          (marker >= 0xc5 && marker <= 0xc7) ||
          (marker >= 0xc9 && marker <= 0xcb) ||
          (marker >= 0xcd && marker <= 0xcf);
        if (isSof && i + 8 < bytes.length) {
          return {
            height: view.getUint16(i + 5, false),
            width: view.getUint16(i + 7, false),
          };
        }
        if (len < 2) break;
        i += 2 + len;
      }
    }

    // WebP: RIFF....WEBP
    if (
      ext === 'webp' ||
      (bytes[0] === 0x52 && bytes[1] === 0x49 && bytes[2] === 0x46 && bytes[3] === 0x46 &&
       bytes[8] === 0x57 && bytes[9] === 0x45 && bytes[10] === 0x42 && bytes[11] === 0x50)
    ) {
      const chunk = String.fromCharCode(bytes[12], bytes[13], bytes[14], bytes[15]);
      if (chunk === 'VP8 ' && bytes.length >= 30) {
        return {
          width: view.getUint16(26, true) & 0x3fff,
          height: view.getUint16(28, true) & 0x3fff,
        };
      }
      if (chunk === 'VP8L' && bytes.length >= 25) {
        const b = view.getUint32(21, true);
        return {
          width: (b & 0x3fff) + 1,
          height: ((b >> 14) & 0x3fff) + 1,
        };
      }
      if (chunk === 'VP8X' && bytes.length >= 30) {
        const w = (bytes[24] | (bytes[25] << 8) | (bytes[26] << 16)) + 1;
        const h = (bytes[27] | (bytes[28] << 8) | (bytes[29] << 16)) + 1;
        return { width: w, height: h };
      }
    }

    return { width: 0, height: 0 };
  }

  function guessMime(ext) {
    switch ((ext || '').toLowerCase()) {
      case 'png': return 'image/png';
      case 'jpg':
      case 'jpeg': return 'image/jpeg';
      case 'gif': return 'image/gif';
      case 'webp': return 'image/webp';
      case 'svg': return 'image/svg+xml';
      default: return 'application/octet-stream';
    }
  }

  function parseRels(relsDoc) {
    const map = new Map();
    if (!relsDoc) return map;
    const rels = relsDoc.getElementsByTagName('Relationship');
    for (let i = 0; i < rels.length; i++) {
      const r = rels[i];
      const id = r.getAttribute('Id');
      const target = r.getAttribute('Target') || '';
      const type = (r.getAttribute('Type') || '').split('/').pop();
      const targetMode = r.getAttribute('TargetMode') || '';
      map.set(id, { id, target, type, targetMode });
    }
    return map;
  }

  function parseNumbering(numDoc) {
    // Returns Map<numId, Map<ilvl, 'ul'|'ol'>>
    const result = new Map();
    if (!numDoc) return result;

    const abstractMap = new Map();
    const absNodes = numDoc.getElementsByTagNameNS(W_NS, 'abstractNum');
    for (let i = 0; i < absNodes.length; i++) {
      const abs = absNodes[i];
      const absId = attrW(abs, 'abstractNumId');
      const lvlMap = new Map();
      const lvls = childrenByTag(abs, 'lvl');
      for (const lvl of lvls) {
        const ilvl = Number(attrW(lvl, 'ilvl') || '0');
        const numFmtNode = childByTag(lvl, 'numFmt');
        const fmt = attrW(numFmtNode, 'val') || 'bullet';
        const isOrdered = ['decimal', 'lowerLetter', 'upperLetter', 'lowerRoman', 'upperRoman', 'decimalZero'].includes(fmt);
        lvlMap.set(ilvl, isOrdered ? 'ol' : 'ul');
      }
      abstractMap.set(absId, lvlMap);
    }

    const numNodes = numDoc.getElementsByTagNameNS(W_NS, 'num');
    for (let i = 0; i < numNodes.length; i++) {
      const num = numNodes[i];
      const numId = attrW(num, 'numId');
      const absRef = childByTag(num, 'abstractNumId');
      const absId = attrW(absRef, 'val');
      if (absId && abstractMap.has(absId)) {
        result.set(numId, abstractMap.get(absId));
      }
    }
    return result;
  }

  function parseStyles(stylesDoc) {
    // Map styleId -> { name, outlineLvl }
    const map = new Map();
    if (!stylesDoc) return map;
    const styleNodes = stylesDoc.getElementsByTagNameNS(W_NS, 'style');
    for (let i = 0; i < styleNodes.length; i++) {
      const st = styleNodes[i];
      const id = attrW(st, 'styleId');
      const nameNode = childByTag(st, 'name');
      const name = attrW(nameNode, 'val') || id;
      const pPr = childByTag(st, 'pPr');
      const outNode = childByTag(pPr, 'outlineLvl');
      const outlineLvl = outNode ? Number(attrW(outNode, 'val')) : null;
      map.set(id, { id, name, outlineLvl });
    }
    return map;
  }

  function normalizeHexColor(val) {
    if (!val || val.toLowerCase() === 'auto') return null;
    const hex = val.replace(/^#/, '').toUpperCase();
    if (!/^[0-9A-F]{6}$/.test(hex)) return null;
    return '#' + hex;
  }

  function extractRunFormat(rPr) {
    if (!rPr) {
      return { bold: false, italic: false, underline: false, strike: false, vertAlign: null, color: null };
    }
    const uNode = childByTag(rPr, 'u');
    const uVal = uNode ? (attrW(uNode, 'val') || 'single') : 'none';
    const colorNode = childByTag(rPr, 'color');
    const color = normalizeHexColor(attrW(colorNode, 'val'));
    const vaNode = childByTag(rPr, 'vertAlign');
    const vertAlign = vaNode ? attrW(vaNode, 'val') : null;

    return {
      bold: isToggleOn(rPr, 'b'),
      italic: isToggleOn(rPr, 'i'),
      underline: Boolean(uNode && uVal !== 'none'),
      strike: isToggleOn(rPr, 'strike') || isToggleOn(rPr, 'dstrike'),
      vertAlign: vertAlign === 'superscript' || vertAlign === 'subscript' ? vertAlign : null,
      color,
    };
  }

  function detectHeadingLevel(styleId, stylesMap) {
    if (!styleId) return 0;
    const lower = styleId.toLowerCase();
    const m = lower.match(/^heading\s*([1-6])$/);
    if (m) return Number(m[1]);
    if (lower === 'title') return 1;

    const info = stylesMap.get(styleId);
    if (info) {
      const nm = (info.name || '').toLowerCase().match(/^heading\s*([1-6])$/);
      if (nm) return Number(nm[1]);
      if ((info.name || '').toLowerCase() === 'title') return 1;
      if (info.outlineLvl !== null && info.outlineLvl >= 0 && info.outlineLvl <= 5) {
        return info.outlineLvl + 1;
      }
    }
    return 0;
  }

  /**
   * Parses a .docx ArrayBuffer into { blocks, images, meta }.
   */
  async function parseDocx(arrayBuffer, options = {}) {
    const zipFiles = await global.AppZip.readZip(arrayBuffer);

    const docXml = decodeXml(zipFiles.get('word/document.xml'));
    if (!docXml) {
      throw new Error('Invalid DOCX: word/document.xml not found.');
    }

    const relsXml = decodeXml(zipFiles.get('word/_rels/document.xml.rels'));
    const numberingXml = decodeXml(zipFiles.get('word/numbering.xml'));
    const stylesXml = decodeXml(zipFiles.get('word/styles.xml'));

    const relsMap = parseRels(relsXml);
    const numberingMap = parseNumbering(numberingXml);
    const stylesMap = parseStyles(stylesXml);

    const imagesByTarget = new Map();
    const images = [];

    function registerImage(relId, docPrDescr, docPrTitle, docPrName, cxEmu, cyEmu, href = null) {
      const rel = relsMap.get(relId);
      if (!rel || !rel.target) return null;

      let zipPath = rel.target.replace(/^\/+/, '');
      if (!zipPath.startsWith('word/')) {
        zipPath = 'word/' + zipPath.replace(/^\.\//, '');
      }

      if (imagesByTarget.has(zipPath)) {
        const existing = imagesByTarget.get(zipPath);
        return { type: 'image', imageId: existing.id, href: href || null };
      }

      const rawBytes = zipFiles.get(zipPath);
      if (!rawBytes) return null;

      const extMatch = zipPath.match(/\.([a-zA-Z0-9]+)$/);
      const ext = extMatch ? extMatch[1].toLowerCase() : 'png';
      const index = images.length + 1;
      const padded = String(index).padStart(3, '0');
      const filename = `img_${padded}.${ext}`;

      let { width, height } = getImageDimensions(rawBytes, ext);
      if ((!width || !height) && cxEmu && cyEmu) {
        width = Math.round(Number(cxEmu) / 9525);
        height = Math.round(Number(cyEmu) / 9525);
      }

      // Clean docPr alt text (ignore generic names like image1.png)
      let docAlt = (docPrDescr || docPrTitle || '').trim();
      if (/^image\d+\.\w+$/i.test(docAlt)) docAlt = '';
      if (!docAlt && docPrName && !/^image\d+\.\w+$/i.test(docPrName.trim()) && !/^Picture \d+$/i.test(docPrName.trim())) {
        docAlt = docPrName.trim();
      }

      const record = {
        id: `img_${padded}`,
        index,
        filename,
        originalPath: zipPath,
        ext,
        mime: guessMime(ext),
        rawMime: guessMime(ext),
        bytes: rawBytes,
        rawBytes,
        naturalWidth: width || 1200,
        naturalHeight: height || 675,
        rawWidth: width || 1200,
        rawHeight: height || 675,
        docAlt,
      };

      images.push(record);
      imagesByTarget.set(zipPath, record);
      return { type: 'image', imageId: record.id, href: href || null };
    }

    function extractDrawingTokens(containerEl, inheritedHref) {
      const out = [];
      const blips = containerEl.getElementsByTagNameNS(A_NS, 'blip');
      const imagedatas = containerEl.getElementsByTagNameNS(V_NS, 'imagedata');
      if (blips.length > 0) {
        const blip = blips[0];
        const embedId = blip.getAttributeNS(R_NS, 'embed') || blip.getAttribute('r:embed');
        const docPr = containerEl.getElementsByTagNameNS(WP_NS, 'docPr')[0];
        const extent = containerEl.getElementsByTagNameNS(WP_NS, 'extent')[0];
        let imgHref = inheritedHref;
        if (!imgHref && docPr) {
          const hlink = docPr.getElementsByTagNameNS(A_NS, 'hlinkClick')[0];
          const hRid = hlink && (hlink.getAttributeNS(R_NS, 'id') || hlink.getAttribute('r:id'));
          if (hRid && relsMap.has(hRid)) {
            imgHref = relsMap.get(hRid).target;
          }
        }
        const imgTok = registerImage(
          embedId,
          docPr ? docPr.getAttribute('descr') : '',
          docPr ? docPr.getAttribute('title') : '',
          docPr ? docPr.getAttribute('name') : '',
          extent ? extent.getAttribute('cx') : 0,
          extent ? extent.getAttribute('cy') : 0,
          imgHref
        );
        if (imgTok) out.push(imgTok);
      } else if (imagedatas.length > 0) {
        const idata = imagedatas[0];
        const rid = idata.getAttributeNS(R_NS, 'id') || idata.getAttribute('r:id');
        const imgTok = registerImage(rid, '', '', '', 0, 0, inheritedHref);
        if (imgTok) out.push(imgTok);
      }
      return out;
    }

    function parseInlineNodes(parentEl, inheritedHref = null) {
      const tokens = [];
      for (let i = 0; i < parentEl.childNodes.length; i++) {
        const node = parentEl.childNodes[i];
        if (node.nodeType !== 1) continue;

        if (node.localName === 'hyperlink') {
          const rid = node.getAttributeNS(R_NS, 'id') || node.getAttribute('r:id');
          const anchor = attrW(node, 'anchor');
          let href = null;
          if (rid && relsMap.has(rid)) {
            href = relsMap.get(rid).target;
          } else if (anchor) {
            href = '#' + anchor;
          }
          const inner = parseInlineNodes(node, href || inheritedHref);
          tokens.push(...inner);
          continue;
        }

        if (node.localName === 'r') {
          const rPr = childByTag(node, 'rPr');
          const fmt = extractRunFormat(rPr);

          for (let j = 0; j < node.childNodes.length; j++) {
            const rn = node.childNodes[j];
            if (rn.nodeType !== 1) continue;

            if (rn.localName === 't' || rn.localName === 'delText') {
              const text = rn.textContent || '';
              if (text.length > 0) {
                tokens.push({ type: 'text', text, href: inheritedHref, ...fmt });
              }
            } else if (rn.localName === 'br') {
              const brType = attrW(rn, 'type');
              if (brType !== 'page') {
                tokens.push({ type: 'br' });
              }
            } else if (rn.localName === 'tab') {
              tokens.push({ type: 'text', text: ' ', href: inheritedHref, ...fmt });
            } else if (rn.localName === 'drawing' || rn.localName === 'pict') {
              tokens.push(...extractDrawingTokens(rn, inheritedHref));
            } else if (rn.localName === 'AlternateContent') {
              const choice = childByTag(rn, 'Choice');
              const fallback = childByTag(rn, 'Fallback');
              const branch = choice || fallback;
              if (branch) {
                tokens.push(...extractDrawingTokens(branch, inheritedHref));
              }
            }
          }
          continue;
        }

        // Handle smartTag, sdtContent, ins, etc. recursively
        if (node.localName === 'ins' || node.localName === 'smartTag' || node.localName === 'sdt') {
          const target = node.localName === 'sdt' ? childByTag(node, 'sdtContent') : node;
          if (target) {
            tokens.push(...parseInlineNodes(target, inheritedHref));
          }
        }
      }
      return tokens;
    }

    function parseParagraph(pEl) {
      const pPr = childByTag(pEl, 'pPr');
      const pStyleNode = childByTag(pPr, 'pStyle');
      const styleId = attrW(pStyleNode, 'val') || '';
      const headingLevel = detectHeadingLevel(styleId, stylesMap);

      const jcNode = childByTag(pPr, 'jc');
      const align = jcNode ? attrW(jcNode, 'val') : null;

      let numId = null;
      let ilvl = 0;
      let listType = null;
      const numPr = childByTag(pPr, 'numPr');
      if (numPr) {
        const numIdNode = childByTag(numPr, 'numId');
        const ilvlNode = childByTag(numPr, 'ilvl');
        numId = numIdNode ? attrW(numIdNode, 'val') : null;
        ilvl = ilvlNode ? Number(attrW(ilvlNode, 'val') || '0') : 0;
        if (numId && numId !== '0') {
          const lvlMap = numberingMap.get(numId);
          listType = (lvlMap && lvlMap.get(ilvl)) || 'ul';
        } else {
          numId = null;
        }
      }

      const tokens = parseInlineNodes(pEl);
      const plainText = tokens
        .map((t) => (t.type === 'text' ? t.text : t.type === 'br' ? '\n' : ''))
        .join('')
        .trim();

      return {
        type: 'paragraph',
        styleId,
        headingLevel,
        align,
        numId,
        ilvl,
        listType,
        tokens,
        plainText,
      };
    }

    function parseTable(tblEl) {
      const rawRows = [];
      const trNodes = childrenByTag(tblEl, 'tr');

      for (const tr of trNodes) {
        const rowCells = [];
        const tcNodes = childrenByTag(tr, 'tc');
        for (const tc of tcNodes) {
          const tcPr = childByTag(tc, 'tcPr');
          const gridSpanNode = childByTag(tcPr, 'gridSpan');
          const colspan = gridSpanNode ? Math.max(1, Number(attrW(gridSpanNode, 'val') || '1')) : 1;

          const vMergeNode = childByTag(tcPr, 'vMerge');
          let vMerge = null;
          if (vMergeNode) {
            const val = attrW(vMergeNode, 'val');
            vMerge = val === 'restart' ? 'restart' : 'continue';
          }

          const paragraphs = [];
          for (let i = 0; i < tc.childNodes.length; i++) {
            const cn = tc.childNodes[i];
            if (cn.nodeType === 1 && cn.localName === 'p') {
              paragraphs.push(parseParagraph(cn));
            }
          }

          rowCells.push({ colspan, vMerge, rowspan: 1, paragraphs, skip: false });
        }
        rawRows.push(rowCells);
      }

      // Compute rowspan across vertical merges by column position
      const gridTrack = new Map(); // colIdx -> topCell
      for (let r = 0; r < rawRows.length; r++) {
        let colIdx = 0;
        for (let c = 0; c < rawRows[r].length; c++) {
          const cell = rawRows[r][c];
          if (cell.vMerge === 'continue') {
            const master = gridTrack.get(colIdx);
            if (master) {
              master.rowspan += 1;
              cell.skip = true;
            }
          } else {
            for (let k = 0; k < cell.colspan; k++) {
              gridTrack.set(colIdx + k, cell.vMerge === 'restart' ? cell : null);
            }
          }
          colIdx += cell.colspan;
        }
      }

      return {
        type: 'table',
        rows: rawRows,
      };
    }

    const body = docXml.getElementsByTagNameNS(W_NS, 'body')[0];
    if (!body) {
      throw new Error('Invalid DOCX: w:body not found.');
    }

    const blocks = [];
    for (let i = 0; i < body.childNodes.length; i++) {
      const child = body.childNodes[i];
      if (child.nodeType !== 1) continue;
      if (child.localName === 'p') {
        blocks.push(parseParagraph(child));
      } else if (child.localName === 'tbl') {
        blocks.push(parseTable(child));
      } else if (child.localName === 'sdt') {
        const sdtContent = childByTag(child, 'sdtContent');
        if (sdtContent) {
          for (let j = 0; j < sdtContent.childNodes.length; j++) {
            const sc = sdtContent.childNodes[j];
            if (sc.nodeType !== 1) continue;
            if (sc.localName === 'p') blocks.push(parseParagraph(sc));
            else if (sc.localName === 'tbl') blocks.push(parseTable(sc));
          }
        }
      }
    }

    const result = { blocks, images, extraImages: [] };
    await applyImageResizeAndJpeg(result, options.maxImageWidth || 1200);
    return result;
  }

  async function encodeCanvasImage(bytes, sourceMime, targetMime, targetWidth, targetHeight, quality) {
    if (typeof document === 'undefined' || typeof Image === 'undefined') {
      return null;
    }
    const blob = new Blob([bytes], { type: sourceMime });
    const url = URL.createObjectURL(blob);
    try {
      const img = await new Promise((resolve, reject) => {
        const el = new Image();
        el.onload = () => resolve(el);
        el.onerror = () => reject(new Error('Failed to decode image for canvas processing.'));
        el.src = url;
      });
      const w = targetWidth || img.naturalWidth || img.width;
      const h = targetHeight || img.naturalHeight || img.height;
      if (!w || !h) return null;

      const canvas = document.createElement('canvas');
      canvas.width = w;
      canvas.height = h;
      const ctx = canvas.getContext('2d');
      ctx.imageSmoothingEnabled = true;
      ctx.imageSmoothingQuality = 'high';
      if (targetMime === 'image/jpeg') {
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, w, h);
      }
      ctx.drawImage(img, 0, 0, w, h);

      const dataUrl = canvas.toDataURL(targetMime, quality);
      const b64 = dataUrl.split(',')[1];
      if (!b64) return null;
      const bin = atob(b64);
      const out = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
      return out;
    } finally {
      URL.revokeObjectURL(url);
    }
  }

  async function applyImageResizeAndJpeg(parsed, maxWidth = 1200) {
    if (!parsed || !parsed.images) return;
    const limit = Math.max(200, Number(maxWidth) || 1200);

    for (const img of parsed.images) {
      const rw = img.rawWidth || img.naturalWidth;
      const rh = img.rawHeight || img.naturalHeight;
      const rawBytes = img.rawBytes || img.bytes;
      const rawMime = img.rawMime || img.mime;

      if (rw > limit && (rawMime === 'image/png' || rawMime === 'image/jpeg' || rawMime === 'image/webp')) {
        const newW = limit;
        const newH = Math.round((rh * limit) / rw);
        const resized = await encodeCanvasImage(rawBytes, rawMime, rawMime, newW, newH, 0.92);
        if (resized) {
          img.bytes = resized;
          img.naturalWidth = newW;
          img.naturalHeight = newH;
          continue;
        }
      }
      img.bytes = rawBytes;
      img.naturalWidth = rw;
      img.naturalHeight = rh;
    }

    parsed.extraImages = [];
    if (parsed.images.length > 0) {
      const firstImg = parsed.images[0];
      const jpegBytes = await encodeCanvasImage(
        firstImg.bytes,
        firstImg.mime,
        'image/jpeg',
        firstImg.naturalWidth,
        firstImg.naturalHeight,
        0.92
      );
      if (jpegBytes) {
        const isAlreadyJpg = firstImg.ext === 'jpg' || firstImg.ext === 'jpeg';
        const filename = isAlreadyJpg ? `${firstImg.id}_copy.jpg` : `${firstImg.id}.jpg`;
        parsed.extraImages.push({
          id: `${firstImg.id}_jpg`,
          index: firstImg.index,
          filename,
          originalPath: firstImg.originalPath,
          ext: 'jpg',
          mime: 'image/jpeg',
          bytes: jpegBytes,
          naturalWidth: firstImg.naturalWidth,
          naturalHeight: firstImg.naturalHeight,
          docAlt: '',
          isDuplicate: true,
          duplicateOf: firstImg.filename,
        });
      }
    }
  }

  global.AppDocxParser = { parseDocx, applyImageResizeAndJpeg };
})(window);
