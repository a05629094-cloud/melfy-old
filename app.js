/* صور PDF — واجهة التطبيق */
(function () {
  const $ = (id) => document.getElementById(id);
  const SPDF = window.SPDF;

  const state = {
    mode: 'images',
    files: [],          // صور
    docxFile: null,
    docxBlocks: null,
    webBlocks: null,
    lastPdf: null,
    lastName: '',
    opts: { size: 'a4', orient: 'p', margin: '1', quality: 'high', fill: 'contain' }
  };

  /* ---------- تبويبات ---------- */
  const tabs = Array.from(document.querySelectorAll('.tab'));
  function setMode(mode) {
    state.mode = mode;
    tabs.forEach((t) => t.setAttribute('aria-selected', String(t.dataset.mode === mode)));
    ['images', 'text', 'docx', 'web'].forEach((m) => { $('panel-' + m).hidden = m !== mode; });
    // «مقاس الصورة» للصور بس
    const fitBtn = document.querySelector('#segSize [data-v="fit"]');
    fitBtn.style.display = mode === 'images' ? '' : 'none';
    if (mode !== 'images' && state.opts.size === 'fit') setSeg('segSize', 'size', 'a4');
    $('fillRow').style.display = mode === 'images' ? '' : 'none';
    updateOrientVisibility();
    hideNotes();
    $('result').classList.remove('show');
  }
  tabs.forEach((t) => t.addEventListener('click', () => setMode(t.dataset.mode)));

  /* ---------- إعدادات ---------- */
  function setSeg(segId, key, val) {
    state.opts[key] = val;
    document.querySelectorAll('#' + segId + ' button').forEach((b) => {
      b.setAttribute('aria-pressed', String(b.dataset.v === val));
    });
  }
  ['segSize', 'segOrient', 'segMargin', 'segQuality', 'segFill'].forEach((id) => {
    const seg = $(id);
    const key = seg.dataset.key;
    seg.addEventListener('click', (e) => {
      const b = e.target.closest('button');
      if (!b || !b.dataset.v) return;
      setSeg(id, key, b.dataset.v);
      updateOrientVisibility();
    });
  });

  function updateOrientVisibility() {
    const hide = state.opts.size === 'fit';
    $('segOrient').closest('div').style.visibility = hide ? 'hidden' : '';
  }

  /* ---------- تنبيهات ---------- */
  function note(id, msg, kind) {
    const el = $(id);
    el.className = 'note show ' + (kind || 'warn');
    el.textContent = msg;
  }
  function hideNotes() {
    document.querySelectorAll('.note').forEach((n) => { n.className = 'note warn'; n.textContent = ''; });
  }

  /* ---------- صور ---------- */
  const imgInput = $('imgInput');
  $('imgDrop').addEventListener('click', () => imgInput.click());
  $('imgDrop').addEventListener('dragover', (e) => { e.preventDefault(); $('imgDrop').classList.add('over'); });
  $('imgDrop').addEventListener('dragleave', () => $('imgDrop').classList.remove('over'));
  $('imgDrop').addEventListener('drop', (e) => {
    e.preventDefault();
    $('imgDrop').classList.remove('over');
    addImages(Array.from(e.dataTransfer.files || []));
  });

  imgInput.addEventListener('change', () => {
    addImages(Array.from(imgInput.files || []));
    imgInput.value = '';
  });

  function addImages(list) {
    const imgs = list.filter((f) => /^image\//.test(f.type) || /\.(jpe?g|png|webp|gif|bmp|heic)$/i.test(f.name || ''));
    if (!imgs.length) { note('imgNote', 'الملفات دي مش صور. اختار صور JPG أو PNG.', 'err'); return; }
    state.files = state.files.concat(imgs);
    hideNotes();
    renderThumbs();
  }

  function renderThumbs() {
    const box = $('thumbs');
    box.innerHTML = '';
    state.files.forEach((f, i) => {
      const d = document.createElement('div');
      d.className = 'thumb';
      const url = URL.createObjectURL(f);
      const img = document.createElement('img');
      img.src = url;
      img.alt = '';
      img.onload = () => URL.revokeObjectURL(url);
      d.appendChild(img);

      const num = document.createElement('span');
      num.className = 'num';
      num.textContent = String(i + 1);
      d.appendChild(num);

      const rm = document.createElement('button');
      rm.className = 'rm';
      rm.type = 'button';
      rm.textContent = '✕';
      rm.setAttribute('aria-label', 'شيل الصورة');
      rm.onclick = () => { state.files.splice(i, 1); renderThumbs(); };
      d.appendChild(rm);

      const prev = document.createElement('button');
      prev.className = 'mv prev';
      prev.type = 'button';
      prev.textContent = '→';
      prev.disabled = i === 0;
      prev.setAttribute('aria-label', 'قدّم الصورة');
      prev.onclick = () => { const t = state.files[i - 1]; state.files[i - 1] = state.files[i]; state.files[i] = t; renderThumbs(); };
      d.appendChild(prev);

      const next = document.createElement('button');
      next.className = 'mv next';
      next.type = 'button';
      next.textContent = '←';
      next.disabled = i === state.files.length - 1;
      next.setAttribute('aria-label', 'أخّر الصورة');
      next.onclick = () => { const t = state.files[i + 1]; state.files[i + 1] = state.files[i]; state.files[i] = t; renderThumbs(); };
      d.appendChild(next);

      box.appendChild(d);
    });
    $('thumbRow').hidden = state.files.length === 0;
    $('thumbCount').textContent = state.files.length + ' صورة';
  }

  $('clearImgs').addEventListener('click', () => { state.files = []; renderThumbs(); });

  /* ---------- وورد ---------- */
  const docxInput = $('docxInput');
  $('docxDrop').addEventListener('click', () => docxInput.click());
  docxInput.addEventListener('change', async () => {
    const f = docxInput.files && docxInput.files[0];
    docxInput.value = '';
    if (!f) return;
    if (!/\.docx$/i.test(f.name)) { note('docxNote', 'اختار ملف .docx. لو الملف .doc قديم، افتحه في Word واحفظه .docx.', 'err'); return; }
    state.docxFile = f;
    state.docxBlocks = null;
    $('docxName').textContent = f.name + ' · ' + SPDF.fmtSize(f.size);
    $('docxRow').hidden = false;
    hideNotes();
    try {
      const r = await SPDF.parseDocx(f);
      state.docxBlocks = r.blocks;
      if (!r.blocks.length) note('docxNote', 'الملف مفيهوش نص أقدر أحوّله.', 'warn');
      else if (r.hasImages) note('docxNote', 'الملف فيه ' + r.imageCount + ' صورة — الصور مش بتتنقل في النسخة دي، النص والجداول بس.', 'warn');
    } catch (err) {
      state.docxBlocks = null;
      note('docxNote', err.message || 'مش قادر أقرا الملف ده.', 'err');
    }
  });
  $('clearDocx').addEventListener('click', () => {
    state.docxFile = null; state.docxBlocks = null;
    $('docxRow').hidden = true; hideNotes();
  });

  /* ---------- ويب ---------- */
  $('fetchBtn').addEventListener('click', async () => {
    const btn = $('fetchBtn');
    btn.disabled = true;
    btn.textContent = 'بجيب الصفحة…';
    try {
      const r = await SPDF.fetchPage($('urlInput').value);
      state.webBlocks = SPDF.htmlToBlocks(r.html, r.url);
      $('htmlInput').value = '';
      note('webNote', 'تم — الصفحة اتقرأت (' + state.webBlocks.length + ' عنصر). اضغط «حوّل PDF».', 'warn');
    } catch (err) {
      state.webBlocks = null;
      note('webNote', err.message || 'مش قادر أجيب الصفحة.', 'err');
    } finally {
      btn.disabled = false;
      btn.textContent = 'هات الصفحة';
    }
  });
  $('htmlInput').addEventListener('input', () => { state.webBlocks = null; });

  /* ---------- التحويل ---------- */
  const convertBtn = $('convertBtn');
  convertBtn.addEventListener('click', async () => {
    if (convertBtn.disabled) return;
    hideNotes();
    $('result').classList.remove('show');
    convertBtn.disabled = true;
    convertBtn.classList.add('busy');
    convertBtn.textContent = 'بجهّز…';
    $('progress').classList.add('show');
    setProgress(0, 'بنقرا المحتوى…');

    try {
      let pages = [];
      const opts = state.opts;

      if (state.mode === 'images') {
        if (!state.files.length) throw new Error('اختار صورة واحدة على الأقل.');
        pages = await SPDF.imagesToPages(state.files.map((f) => ({ file: f })), opts, (p) => {
          setProgress(p, 'بنجهّز الصور… ' + Math.round(p * 100) + '%');
        });
      } else if (state.mode === 'text') {
        const text = $('textInput').value.trim();
        if (!text) throw new Error('اكتب النص الأول.');
        const blocks = SPDF.parsePlainText(text);
        pages = await SPDF.blocksToPages(blocks, opts, (p) => setProgress(p, 'بنرتّب الصفحات… ' + Math.round(p * 100) + '%'));
      } else if (state.mode === 'docx') {
        if (!state.docxFile) throw new Error('اختار ملف .docx الأول.');
        if (!state.docxBlocks) {
          const r = await SPDF.parseDocx(state.docxFile);
          state.docxBlocks = r.blocks;
        }
        if (!state.docxBlocks.length) throw new Error('الملف مفيهوش نص أقدر أحوّله.');
        pages = await SPDF.blocksToPages(state.docxBlocks, opts, (p) => setProgress(p, 'بنرتّب الصفحات… ' + Math.round(p * 100) + '%'));
      } else if (state.mode === 'web') {
        let blocks = state.webBlocks;
        const pasted = $('htmlInput').value.trim();
        if (pasted) blocks = SPDF.htmlToBlocks(pasted, $('urlInput').value.trim() || location.href);
        if (!blocks && $('urlInput').value.trim()) {
          const r = await SPDF.fetchPage($('urlInput').value.trim());
          blocks = SPDF.htmlToBlocks(r.html, r.url);
        }
        if (!blocks || !blocks.length) throw new Error('مفيش محتوى. الصق رابط صفحة واضغط «هات الصفحة»، أو الصق كود HTML.');
        pages = await SPDF.blocksToPages(blocks, opts, (p) => setProgress(p, 'بنرتّب الصفحات… ' + Math.round(p * 100) + '%'));
      }

      if (!pages.length) throw new Error('مفيش صفحات تتحوّل.');
      setProgress(1, 'بنبني ملف PDF…');
      const bytes = SPDF.buildPdf(pages);
      const blob = new Blob([bytes], { type: 'application/pdf' });

      const d = new Date();
      const pad = (x) => String(x).padStart(2, '0');
      const name = 'sowar-pdf-' + d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()) + '.pdf';
      state.lastPdf = blob;
      state.lastName = name;

      $('resultName').textContent = name;
      $('resultMeta').textContent = pages.length + (pages.length === 1 ? ' صفحة' : ' صفحة') + ' · ' + SPDF.fmtSize(blob.size);
      $('result').classList.add('show');
      $('result').scrollIntoView({ behavior: 'smooth', block: 'nearest' });
      $('progress').classList.remove('show');
      if (navigator.vibrate) { try { navigator.vibrate(30); } catch (e) {} }
    } catch (err) {
      $('progress').classList.remove('show');
      const target = state.mode === 'images' ? 'imgNote' : state.mode === 'docx' ? 'docxNote' : state.mode === 'web' ? 'webNote' : null;
      if (target) note(target, err.message || 'حصلت مشكلة.', 'err');
      else alert(err.message || 'حصلت مشكلة.');
    } finally {
      convertBtn.disabled = false;
      convertBtn.classList.remove('busy');
      convertBtn.textContent = 'حوّل PDF';
    }
  });

  function setProgress(p, text) {
    $('barFill').style.width = Math.round(p * 100) + '%';
    if (text) $('progressText').textContent = text;
  }

  /* ---------- التنزيل والمشاركة ---------- */
  $('downloadBtn').addEventListener('click', () => {
    if (!state.lastPdf) return;
    const url = URL.createObjectURL(state.lastPdf);
    const a = document.createElement('a');
    a.href = url;
    a.download = state.lastName;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 8000);
  });

  $('shareBtn').addEventListener('click', async () => {
    if (!state.lastPdf) return;
    const file = new File([state.lastPdf], state.lastName, { type: 'application/pdf' });
    if (navigator.canShare && navigator.canShare({ files: [file] })) {
      try { await navigator.share({ files: [file], title: state.lastName }); } catch (e) {}
    } else {
      $('downloadBtn').click();
    }
  });

  /* ---------- التثبيت ---------- */
  let deferredPrompt = null;
  window.addEventListener('beforeinstallprompt', (e) => {
    e.preventDefault();
    deferredPrompt = e;
    $('installBtn').hidden = false;
  });
  $('installBtn').addEventListener('click', async () => {
    if (!deferredPrompt) return;
    deferredPrompt.prompt();
    try { await deferredPrompt.userChoice; } catch (e) {}
    deferredPrompt = null;
    $('installBtn').hidden = true;
  });
  window.addEventListener('appinstalled', () => { $('installBtn').hidden = true; });

  /* ---------- التشغيل ---------- */
  if ('serviceWorker' in navigator) {
    window.addEventListener('load', () => {
      navigator.serviceWorker.register('./sw.js').catch(() => {});
    });
  }
  renderThumbs();
  setMode('images');
})();
