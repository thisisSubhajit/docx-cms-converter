/**
 * Main UI controller for Docx -> CMS HTML Converter.
 */
(function () {
  'use strict';

  const STORAGE_KEY = 'docx_cms_converter_settings_v1';
  const APP_MODE = document.body.dataset.mode === 'silo' ? 'silo' : 'news';

  const els = {
    fileInput: document.getElementById('fileInput'),
    fileInputEmpty: document.getElementById('fileInputEmpty'),
    dropzoneSection: document.getElementById('dropzoneSection'),
    dropzone: document.getElementById('dropzone'),
    workspaceSection: document.getElementById('workspaceSection'),
    settingsPanel: document.getElementById('settingsPanel'),
    toggleSettingsBtn: document.getElementById('toggleSettingsBtn'),
    closeSettingsBtn: document.getElementById('closeSettingsBtn'),
    doneSettingsBtn: document.getElementById('doneSettingsBtn'),
    resetSettingsBtn: document.getElementById('resetSettingsBtn'),
    loadingOverlay: document.getElementById('loadingOverlay'),
    loadingText: document.getElementById('loadingText'),
    optImageBaseUrl: document.getElementById('optImageBaseUrl'),
    optInternalDomains: document.getElementById('optInternalDomains'),
    optMaxWidth: document.getElementById('optMaxWidth'),
    optPreviewBaseUrl: document.getElementById('optPreviewBaseUrl'),
    optSiteBaseUrl: document.getElementById('optSiteBaseUrl'),
    optExcludeTopH1: document.getElementById('optExcludeTopH1'),
    optStripHeadingBold: document.getElementById('optStripHeadingBold'),
    optAddHeadingIds: document.getElementById('optAddHeadingIds'),
    optAutoStyleCta: document.getElementById('optAutoStyleCta'),
    optAppendImageKit: document.getElementById('optAppendImageKit'),
    detectedTitle: document.getElementById('detectedTitle'),
    fileNameBadge: document.getElementById('fileNameBadge'),
    copyTitleBtn: document.getElementById('copyTitleBtn'),
    statsRow: document.getElementById('statsRow'),
    warningsBar: document.getElementById('warningsBar'),
    warningsText: document.getElementById('warningsText'),
    examIdWrap: document.getElementById('examIdWrap'),
    examIdInput: document.getElementById('examIdInput'),
    previewContent: document.getElementById('previewContent'),
    imagesList: document.getElementById('imagesList'),
    imagesTabCount: document.getElementById('imagesTabCount'),
    htmlOutput: document.getElementById('htmlOutput'),
    htmlStatsLabel: document.getElementById('htmlStatsLabel'),
    copyHtmlBtn: document.getElementById('copyHtmlBtn'),
    copyHtmlBtn2: document.getElementById('copyHtmlBtn2'),
    downloadHtmlBtn: document.getElementById('downloadHtmlBtn'),
    downloadImagesBtn: document.getElementById('downloadImagesBtn'),
    downloadAllBtn: document.getElementById('downloadAllBtn'),
    toast: document.getElementById('toast'),
    tabs: document.querySelectorAll('.tab'),
    previewTab: document.getElementById('previewTab'),
    imagesTab: document.getElementById('imagesTab'),
    sectionsTab: document.getElementById('sectionsTab'),
    sectionsList: document.getElementById('sectionsList'),
    sectionsTabCount: document.getElementById('sectionsTabCount'),
  };

  let state = {
    fileName: '',
    parsed: null,
    conversion: null,
    altOverrides: {},
    sectionClassOverrides: {},
    examId: '',
    blobUrls: new Map(), // imageId -> objectURL
  };

  let toastTimer = null;
  function showToast(msg) {
    els.toast.textContent = msg;
    els.toast.classList.remove('hidden');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => els.toast.classList.add('hidden'), 2400);
  }

  function loadSettings() {
    const defaults = window.AppHtmlConverter.DEFAULT_OPTIONS;
    let saved = {};
    try {
      saved = JSON.parse(localStorage.getItem(STORAGE_KEY) || '{}');
    } catch {
      saved = {};
    }
    const merged = { ...defaults, ...saved };

    els.optImageBaseUrl.value = merged.imageBaseUrl;
    els.optInternalDomains.value = (merged.internalDomains || []).join(', ');
    els.optMaxWidth.value = merged.maxImageWidth;
    els.optPreviewBaseUrl.value = merged.previewBaseUrl;
    els.optSiteBaseUrl.value = merged.siteBaseUrl;
    els.optExcludeTopH1.checked = Boolean(merged.excludeTopH1);
    els.optStripHeadingBold.checked = Boolean(merged.stripHeadingBold);
    els.optAddHeadingIds.checked = Boolean(merged.addHeadingIds);
    els.optAutoStyleCta.checked = Boolean(merged.autoStyleCta);
    els.optAppendImageKit.checked = Boolean(merged.appendImageKitParams);
  }

  function getSettings() {
    const domains = els.optInternalDomains.value
      .split(',')
      .map((s) => s.trim())
      .filter(Boolean);
    const maxW = Math.max(200, Math.min(4000, Number(els.optMaxWidth.value) || 1200));

    return {
      mode: APP_MODE,
      imageBaseUrl: els.optImageBaseUrl.value.trim(),
      internalDomains: domains,
      previewBaseUrl: els.optPreviewBaseUrl.value.trim(),
      siteBaseUrl: els.optSiteBaseUrl.value.trim(),
      examId: state.examId,
      maxImageWidth: maxW,
      excludeTopH1: els.optExcludeTopH1.checked,
      stripHeadingBold: els.optStripHeadingBold.checked,
      addHeadingIds: els.optAddHeadingIds.checked,
      autoStyleCta: els.optAutoStyleCta.checked,
      appendImageKitParams: els.optAppendImageKit.checked,
      altOverrides: state.altOverrides,
      sectionClassOverrides: state.sectionClassOverrides,
    };
  }

  function saveSettings() {
    const s = getSettings();
    const { altOverrides, sectionClassOverrides, examId, mode, ...persist } = s;
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(persist));
    } catch {
      // Ignore storage errors
    }
  }

  function clearBlobUrls() {
    for (const url of state.blobUrls.values()) {
      URL.revokeObjectURL(url);
    }
    state.blobUrls.clear();
  }

  function createBlobUrls(images) {
    clearBlobUrls();
    for (const img of images) {
      const blob = new Blob([img.bytes], { type: img.mime });
      state.blobUrls.set(img.id, URL.createObjectURL(blob));
    }
  }

  function formatBytes(len) {
    if (len < 1024) return `${len} B`;
    if (len < 1024 * 1024) return `${(len / 1024).toFixed(1)} KB`;
    return `${(len / (1024 * 1024)).toFixed(2)} MB`;
  }

  function buildPreviewHtml(html, images) {
    // Replace configured src URLs with local object URLs inside the Live Preview only
    let preview = html;
    for (const img of images) {
      const blobUrl = state.blobUrls.get(img.id);
      if (blobUrl && img.src) {
        preview = preview.split(`src="${img.src.replace(/"/g, '&quot;')}"`).join(`src="${blobUrl}"`);
      }
    }
    return preview;
  }

  function getExportImages() {
    if (!state.parsed) return [];
    const base = state.conversion ? state.conversion.images : state.parsed.images;
    const extras = state.parsed.extraImages || [];
    if (!extras.length || !base.length) return [...base, ...extras];
    // Place the .jpg duplicate of image 1 right after image 1
    return [base[0], ...extras, ...base.slice(1)];
  }

  function renderWorkspace() {
    if (!state.parsed) return;

    const settings = getSettings();
    const conv = window.AppHtmlConverter.convertDocxToHtml(state.parsed, settings);
    state.conversion = conv;
    const exportImages = getExportImages();

    els.dropzoneSection.classList.add('hidden');
    els.workspaceSection.classList.remove('hidden');

    els.detectedTitle.textContent = conv.articleTitle || '(No Heading 1 found)';
    els.fileNameBadge.textContent = state.fileName;

    // Stats pills
    const pills = [
      `${conv.stats.wordCount} words`,
      `${conv.stats.h2Count} H2s`,
      `${conv.stats.tableCount} tables`,
      `${conv.stats.faqCount} FAQs`,
      `${exportImages.length} images`,
    ];
    if (conv.stats.summaryBoxCount > 0) {
      pills.push(`${conv.stats.summaryBoxCount} summary box`);
    }
    els.statsRow.innerHTML = pills.map((p) => `<span class="stat-pill">${p}</span>`).join('');

    // Warnings & Exam ID input
    const notes = [...conv.warnings];
    if (conv.rewrotePreviewUrl) {
      notes.push(`Rewrote ${settings.previewBaseUrl} links to ${settings.siteBaseUrl}`);
    }
    const showExamId = conv.hasExamIdPlaceholder || Boolean(state.examId);
    if (notes.length > 0 || showExamId) {
      els.warningsText.textContent = notes.length > 0 ? notes.join(' | ') : 'Exam ID applied to placeholder links.';
      els.examIdWrap.classList.toggle('hidden', !showExamId);
      els.warningsBar.classList.remove('hidden');
    } else {
      els.warningsBar.classList.add('hidden');
    }

    // HTML output
    els.htmlOutput.value = conv.html;
    const lines = conv.html ? conv.html.split('\n').length : 0;
    els.htmlStatsLabel.textContent = `${lines} lines · ${formatBytes(conv.html.length)}`;

    // Live preview
    els.previewContent.innerHTML = buildPreviewHtml(conv.html, conv.images);

    // Images panel
    els.imagesTabCount.textContent = String(exportImages.length);
    renderImagesList(exportImages);

    // Silo Sections panel
    if (els.sectionsList && els.sectionsTabCount) {
      els.sectionsTabCount.textContent = String((conv.sections || []).length);
      renderSectionsList(conv.sections || []);
    }

    // Action buttons
    els.copyHtmlBtn.disabled = false;
    els.copyHtmlBtn2.disabled = false;
    els.downloadHtmlBtn.disabled = false;
    els.downloadAllBtn.disabled = false;
    els.downloadImagesBtn.disabled = exportImages.length === 0;
  }

  function renderSectionsList(sections) {
    if (!els.sectionsList) return;
    if (!sections.length) {
      els.sectionsList.innerHTML = '<p class="muted-meta">No Silo sections detected yet.</p>';
      return;
    }

    els.sectionsList.innerHTML = '';
    for (const sec of sections) {
      const card = document.createElement('div');
      card.className = 'section-card';

      const info = document.createElement('div');
      info.className = 'section-card-info';
      const title = document.createElement('div');
      title.className = 'section-card-title';
      title.textContent = sec.h2Id ? `#${sec.h2Id} · ${sec.title}` : sec.title;
      const meta = document.createElement('div');
      meta.className = 'section-card-meta';
      meta.textContent = sec.index === 0 ? 'Intro & Table of Contents' : `Auto class: ${sec.autoClassName}`;
      info.append(title, meta);

      const edit = document.createElement('div');
      edit.className = 'section-card-edit';
      const input = document.createElement('input');
      input.type = 'text';
      input.value = sec.className;
      input.placeholder = sec.autoClassName;
      input.addEventListener('change', () => {
        const val = input.value.trim();
        if (val) state.sectionClassOverrides[sec.index] = val;
        else delete state.sectionClassOverrides[sec.index];
        renderWorkspace();
      });
      const autoBtn = document.createElement('button');
      autoBtn.type = 'button';
      autoBtn.className = 'btn btn-ghost btn-xs';
      autoBtn.textContent = 'Auto';
      autoBtn.addEventListener('click', () => {
        delete state.sectionClassOverrides[sec.index];
        renderWorkspace();
      });
      edit.append(input, autoBtn);

      card.append(info, edit);
      els.sectionsList.appendChild(card);
    }
  }

  function renderImagesList(images) {
    if (!images.length) {
      els.imagesList.innerHTML = '<p class="muted-meta">No embedded images found in this document.</p>';
      return;
    }

    els.imagesList.innerHTML = '';
    for (const img of images) {
      const card = document.createElement('div');
      card.className = 'image-card';

      const thumbWrap = document.createElement('div');
      thumbWrap.className = 'image-thumb-wrap';
      const thumb = document.createElement('img');
      thumb.src = state.blobUrls.get(img.id) || '';
      thumb.alt = img.alt || img.filename;
      thumbWrap.appendChild(thumb);

      const body = document.createElement('div');
      body.className = 'image-card-body';

      const top = document.createElement('div');
      top.className = 'image-card-top';
      const title = document.createElement('strong');
      title.textContent = img.isDuplicate ? `${img.filename} (JPG duplicate of ${img.duplicateOf})` : img.filename;
      const dlBtn = document.createElement('button');
      dlBtn.type = 'button';
      dlBtn.className = 'btn btn-ghost btn-xs';
      dlBtn.textContent = 'Download';
      dlBtn.addEventListener('click', () => {
        downloadBlob(new Blob([img.bytes], { type: img.mime }), img.filename);
      });
      top.append(title, dlBtn);

      const meta = document.createElement('div');
      meta.className = 'image-meta-line';
      if (img.isDuplicate) {
        meta.textContent = `${img.naturalWidth}×${img.naturalHeight}px · JPEG · ${formatBytes(img.bytes.length)}`;
        body.append(top, meta);
      } else {
        const scaledNote =
          img.naturalWidth !== img.outputWidth
            ? `${img.naturalWidth}×${img.naturalHeight} → ${img.outputWidth}×${img.outputHeight}px`
            : `${img.outputWidth}×${img.outputHeight}px`;
        meta.textContent = `${scaledNote} · ${formatBytes(img.bytes.length)}`;

        const altRow = document.createElement('div');
        altRow.className = 'alt-edit-row';
        const altInput = document.createElement('input');
        altInput.type = 'text';
        altInput.value = img.alt;
        altInput.placeholder = 'Image alt text...';
        altInput.addEventListener('change', () => {
          state.altOverrides[img.id] = altInput.value;
          renderWorkspace();
        });
        const resetAltBtn = document.createElement('button');
        resetAltBtn.type = 'button';
        resetAltBtn.className = 'btn btn-ghost btn-xs';
        resetAltBtn.textContent = 'Auto';
        resetAltBtn.title = 'Reset to auto-detected alt text';
        resetAltBtn.addEventListener('click', () => {
          delete state.altOverrides[img.id];
          renderWorkspace();
        });
        altRow.append(altInput, resetAltBtn);

        const srcPrev = document.createElement('div');
        srcPrev.className = 'src-preview';
        srcPrev.textContent = img.src;

        body.append(top, meta, altRow, srcPrev);
      }

      card.append(thumbWrap, body);
      els.imagesList.appendChild(card);
    }
  }

  function setLoading(active, text) {
    if (!els.loadingOverlay) return;
    if (text && els.loadingText) els.loadingText.textContent = text;
    els.loadingOverlay.classList.toggle('hidden', !active);
  }

  function flashCopied(btn) {
    if (!btn) return;
    if (!btn.dataset.origLabel) btn.dataset.origLabel = btn.textContent;
    clearTimeout(btn._copyTimer);
    btn.textContent = 'Copied!';
    btn.classList.add('btn-copied');
    btn._copyTimer = setTimeout(() => {
      btn.textContent = btn.dataset.origLabel;
      btn.classList.remove('btn-copied');
    }, 1500);
  }

  function closeSettings() {
    els.settingsPanel.classList.add('hidden');
  }

  async function handleFile(file) {
    if (!file) return;
    if (!file.name.toLowerCase().endsWith('.docx')) {
      showToast('Please select a .docx file exported from Google Docs.');
      return;
    }

    setLoading(true, `Converting ${file.name}…`);
    await new Promise((r) => requestAnimationFrame(r));
    try {
      const buf = await file.arrayBuffer();
      const settings = getSettings();
      const parsed = await window.AppDocxParser.parseDocx(buf, { maxImageWidth: settings.maxImageWidth });
      state.fileName = file.name;
      state.parsed = parsed;
      state.altOverrides = {};
      state.sectionClassOverrides = {};
      state.examId = '';
      els.examIdInput.value = '';
      createBlobUrls([...parsed.images, ...(parsed.extraImages || [])]);
      renderWorkspace();
      showToast(`Converted ${file.name}`);
    } catch (err) {
      console.error(err);
      alert(`Failed to convert ${file.name}: ${err.message}`);
    } finally {
      setLoading(false);
    }
  }

  function downloadBlob(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  function baseStem(name) {
    return (name || 'article').replace(/\.docx$/i, '');
  }

  async function copyText(text, label, btn) {
    try {
      await navigator.clipboard.writeText(text);
      flashCopied(btn);
      showToast(`${label} copied to clipboard`);
    } catch {
      els.htmlOutput.select();
      document.execCommand('copy');
      flashCopied(btn);
      showToast(`${label} copied`);
    }
  }

  // Event listeners
  els.fileInput.addEventListener('change', (e) => {
    if (e.target.files[0]) handleFile(e.target.files[0]);
    e.target.value = '';
  });

  els.fileInputEmpty.addEventListener('change', (e) => {
    if (e.target.files[0]) handleFile(e.target.files[0]);
    e.target.value = '';
  });

  // Global drag & drop on whole window
  ['dragenter', 'dragover'].forEach((evt) => {
    window.addEventListener(evt, (e) => {
      e.preventDefault();
      els.dropzone.classList.add('dragover');
    });
  });

  ['dragleave', 'drop'].forEach((evt) => {
    window.addEventListener(evt, (e) => {
      e.preventDefault();
      els.dropzone.classList.remove('dragover');
    });
  });

  window.addEventListener('drop', (e) => {
    const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
    if (file) handleFile(file);
  });

  els.toggleSettingsBtn.addEventListener('click', () => {
    els.settingsPanel.classList.toggle('hidden');
  });

  if (els.closeSettingsBtn) els.closeSettingsBtn.addEventListener('click', closeSettings);
  if (els.doneSettingsBtn) els.doneSettingsBtn.addEventListener('click', closeSettings);
  els.settingsPanel.addEventListener('click', (e) => {
    if (e.target === els.settingsPanel) closeSettings();
  });
  window.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && !els.settingsPanel.classList.contains('hidden')) {
      closeSettings();
    }
  });

  [
    els.optImageBaseUrl,
    els.optInternalDomains,
    els.optMaxWidth,
    els.optPreviewBaseUrl,
    els.optSiteBaseUrl,
    els.optExcludeTopH1,
    els.optStripHeadingBold,
    els.optAddHeadingIds,
    els.optAutoStyleCta,
    els.optAppendImageKit,
  ].forEach((input) => {
    input.addEventListener('change', async () => {
      saveSettings();
      if (input === els.optMaxWidth && state.parsed) {
        setLoading(true, 'Resizing images…');
        try {
          const s = getSettings();
          await window.AppDocxParser.applyImageResizeAndJpeg(state.parsed, s.maxImageWidth);
          createBlobUrls([...state.parsed.images, ...(state.parsed.extraImages || [])]);
        } finally {
          setLoading(false);
        }
      }
      renderWorkspace();
    });
  });

  els.examIdInput.addEventListener('input', () => {
    state.examId = els.examIdInput.value;
    renderWorkspace();
  });

  els.resetSettingsBtn.addEventListener('click', () => {
    localStorage.removeItem(STORAGE_KEY);
    loadSettings();
    renderWorkspace();
    showToast('Settings reset to defaults');
  });

  els.tabs.forEach((tabBtn) => {
    tabBtn.addEventListener('click', () => {
      const target = tabBtn.dataset.tab;
      els.tabs.forEach((b) => b.classList.toggle('active', b === tabBtn));
      els.previewTab.classList.toggle('hidden', target !== 'preview');
      if (els.sectionsTab) els.sectionsTab.classList.toggle('hidden', target !== 'sections');
      els.imagesTab.classList.toggle('hidden', target !== 'images');
    });
  });

  els.copyTitleBtn.addEventListener('click', () => {
    if (state.conversion && state.conversion.articleTitle) {
      copyText(state.conversion.articleTitle, 'Title', els.copyTitleBtn);
    }
  });

  [els.copyHtmlBtn, els.copyHtmlBtn2].forEach((btn) => {
    btn.addEventListener('click', () => {
      copyText(els.htmlOutput.value, 'HTML', btn);
    });
  });

  els.downloadHtmlBtn.addEventListener('click', () => {
    if (!state.conversion) return;
    const blob = new Blob([els.htmlOutput.value], { type: 'text/html;charset=utf-8' });
    downloadBlob(blob, `${baseStem(state.fileName)}.html`);
  });

  els.downloadImagesBtn.addEventListener('click', () => {
    const exportImages = getExportImages();
    if (!state.conversion || !exportImages.length) return;
    const entries = exportImages.map((img) => ({
      name: img.filename,
      data: img.bytes,
    }));
    const zipBlob = window.AppZip.createZipBlob(entries);
    downloadBlob(zipBlob, `${baseStem(state.fileName)}_images.zip`);
    showToast(`Downloaded ${entries.length} images (.zip)`);
  });

  els.downloadAllBtn.addEventListener('click', () => {
    if (!state.conversion) return;
    const exportImages = getExportImages();
    const entries = [
      { name: `${baseStem(state.fileName)}.html`, data: els.htmlOutput.value },
      ...exportImages.map((img) => ({
        name: `images/${img.filename}`,
        data: img.bytes,
      })),
    ];
    const zipBlob = window.AppZip.createZipBlob(entries);
    downloadBlob(zipBlob, `${baseStem(state.fileName)}_bundle.zip`);
    showToast('Downloaded HTML + images bundle (.zip)');
  });

  loadSettings();
})();
