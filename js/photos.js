// ============================================================
// warehouseMos — js/photos.js
// Sistema fotos: lightbox + miniruleta + picker fuente +
// compresión client-side antes de subir.
// ============================================================

(function() {
  'use strict';

  const MAX_DIM = 1600;
  const JPEG_Q  = 0.85;

  // ════════════════════════════════════════════════════════════════
  // [v2.11.3] Sistema robusto de carga de imágenes de Drive
  // ----------------------------------------------------------------
  // Problemas que resuelve:
  //   1. Thumbnail aún no generado por Drive (toma 30s-5min tras subir)
  //   2. Sesión Google logueada en navegador interfiriendo con permisos
  //   3. Caché HTTP del navegador cacheando respuesta negra
  //   4. Foto en negro en un dispositivo pero OK en otro
  // Estrategia:
  //   A. Listener GLOBAL de error en <img>. Detecta Drive automáticamente.
  //      Reintenta 3 veces con backoff (2s, 5s, 10s) + cache-bust.
  //   B. Fallback a preview local si el operador la subió en esta sesión.
  //   C. Placeholder visual si después de 3 retries sigue mal.
  // No requiere cambiar el HTML existente — solo importar este módulo.
  // ════════════════════════════════════════════════════════════════

  const _DRIVE_PATTERN = /(drive\.google\.com|googleusercontent\.com)/;
  const _RETRY_DELAYS  = [2000, 5000, 10000];
  const _localPreviews = new Map(); // fileId → blobURL para fallback rápido

  function _esDrive(src) {
    return !!src && _DRIVE_PATTERN.test(src);
  }

  function _fileIdDe(src) {
    if (!src) return '';
    const m = String(src).match(/[?&]id=([a-zA-Z0-9_-]+)/);
    return m ? m[1] : '';
  }

  // Permite que el caller registre un preview LOCAL para un fileId.
  // Cuando el thumbnail de Drive falla, usamos esto como fallback.
  // El caller llama esto al subir: registrarPreviewLocal(fileId, blobURL).
  function registrarPreviewLocal(fileId, blobUrl) {
    if (!fileId || !blobUrl) return;
    _localPreviews.set(fileId, blobUrl);
  }
  function obtenerPreviewLocal(fileId) {
    return _localPreviews.get(fileId) || '';
  }

  // Listener GLOBAL: captura cualquier <img> de Drive que falle al cargar
  // y aplica retry con backoff + cache-bust. Si después de N intentos
  // sigue fallando, usa fallback local o muestra placeholder.
  document.addEventListener('error', function(e) {
    const el = e.target;
    if (!(el instanceof HTMLImageElement)) return;
    if (!_esDrive(el.src)) return;
    if (el.dataset.driveFailed === 'final') return;

    const intento = parseInt(el.dataset.driveRetry || '0', 10);
    if (intento >= _RETRY_DELAYS.length) {
      // Fallback local si hay
      const fid = _fileIdDe(el.src);
      const local = obtenerPreviewLocal(fid);
      if (local) {
        el.dataset.driveFailed = 'final';
        el.src = local;
        return;
      }
      // Placeholder visual
      el.dataset.driveFailed = 'final';
      el.style.background = 'linear-gradient(135deg,#1e293b,#0f172a)';
      el.style.minHeight = '120px';
      el.style.minWidth = '120px';
      el.alt = '🖼 Foto no disponible';
      el.title = 'Drive aún procesando o sin permisos · recarga en unos minutos';
      return;
    }

    const delay = _RETRY_DELAYS[intento];
    el.dataset.driveRetry = String(intento + 1);
    setTimeout(function() {
      if (!el.isConnected) return;
      const base = (el.dataset.driveSrc || el.src).split('?')[0];
      const id   = _fileIdDe(el.dataset.driveSrc || el.src);
      el.dataset.driveSrc = el.dataset.driveSrc || el.src;
      // Cache-bust: timestamp único para forzar nueva petición.
      // sz=w1600 más confiable que w800 (Drive falla menos con mayor tamaño).
      el.src = id
        ? 'https://drive.google.com/thumbnail?id=' + id + '&sz=w1600&v=' + Date.now()
        : (base + '?v=' + Date.now());
    }, delay);
  }, true); // capture=true para interceptar antes del bubble

  // Helper opcional: convertir URL vieja (sz=w800) a la nueva (sz=w1600).
  // Útil al renderizar listas viejas — pero el listener global ya cubre el caso.
  function normalizarUrlDrive(url) {
    if (!url || !_esDrive(url)) return url;
    return String(url).replace(/[?&]sz=w\d+/, '&sz=w1600').replace('?&', '?');
  }

  // ── [sin-transform] Miniatura propia (antes: transformador render/image de Supabase) ──
  // Al subir una foto, api.js guarda al lado <ruta>.mini (200px). Las LISTAS (ancho ≤240) la piden;
  // detalle, zoom y lightbox usan el original (≤1600px, ~80-300KB). Si una foto no tiene miniatura
  // (anterior a este cambio o subida interrumpida), el listener de abajo pone el original.
  // URLs que no son de estos depósitos (Drive, externas, data:) se devuelven tal cual.
  const _SB_FOTO_RE = /^(https?:\/\/[^/]+\/storage\/v1\/object\/public\/(?:producto-fotos|wh-fotos)\/[^?#]+)([?#].*)?$/;
  const _sinMini = new Set();   // miniaturas que ya fallaron en esta sesión → no volver a pedirlas
  function thumb(url, ancho) {
    const u = String(url || '').trim();
    if (!u) return '';
    const m = u.match(_SB_FOTO_RE);
    if (!m || (ancho || 400) > 240) return u;
    const t = m[1] + '.mini' + (m[2] || '');
    return _sinMini.has(t) ? u : t;
  }

  // En captura y con stopImmediatePropagation: así el onerror del <img> (que lo borra) no llega a correr.
  document.addEventListener('error', function(e) {
    const el = e.target;
    if (!(el instanceof HTMLImageElement)) return;
    const src = el.getAttribute('src') || '';
    const i = src.indexOf('.mini');
    if (i < 0 || !_SB_FOTO_RE.test(src)) return;
    e.stopImmediatePropagation();
    if (navigator.onLine !== false) _sinMini.add(src);
    el.src = src.slice(0, i) + src.slice(i + 5);
  }, true);

  // ── Lightbox fullscreen ──
  function lightbox(urls, idx) {
    if (typeof urls === 'string') urls = [urls];
    if (!urls || !urls.length) return;
    idx = idx || 0;
    let cur = idx;

    const overlay = document.createElement('div');
    overlay.className = 'photo-lightbox';
    overlay.innerHTML = `
      <div class="photo-lightbox-bg" onclick="this.parentNode.remove()"></div>
      <button class="photo-lb-close" onclick="this.parentNode.remove()">✕</button>
      <img class="photo-lb-img" src="${urls[cur]}" />
      ${urls.length > 1 ? `
        <button class="photo-lb-prev">‹</button>
        <button class="photo-lb-next">›</button>
        <div class="photo-lb-dots">${urls.map((_,i)=>`<span class="${i===cur?'on':''}"></span>`).join('')}</div>
      ` : ''}
    `;
    document.body.appendChild(overlay);

    if (urls.length > 1) {
      const prev = overlay.querySelector('.photo-lb-prev');
      const next = overlay.querySelector('.photo-lb-next');
      const img  = overlay.querySelector('.photo-lb-img');
      const dots = overlay.querySelectorAll('.photo-lb-dots span');
      const goto = i => {
        cur = (i + urls.length) % urls.length;
        img.src = urls[cur];
        dots.forEach((d, j) => d.classList.toggle('on', j === cur));
      };
      prev.onclick = () => goto(cur - 1);
      next.onclick = () => goto(cur + 1);
      let startX = 0;
      img.addEventListener('touchstart', e => { startX = e.touches[0].clientX; });
      img.addEventListener('touchend',   e => {
        const dx = e.changedTouches[0].clientX - startX;
        if (Math.abs(dx) > 50) goto(cur + (dx < 0 ? 1 : -1));
      });
    }
  }

  // ── Miniruleta (carousel autoplay) ──
  // Renderiza HTML del carousel.
  function carouselHTML(urls, opts) {
    opts = opts || {};
    if (!urls || !urls.length) return '';
    const dataAttr = 'data-pcarousel="' + urls.length + '"';
    const dataUrls = 'data-urls="' + urls.map(u => u.replace(/"/g,'&quot;')).join('|') + '"';
    const size = opts.size || 'md';
    return `
      <div class="pcarousel pcar-${size}" ${dataAttr} ${dataUrls}>
        <img class="pcar-img" src="${urls[0]}" loading="lazy"/>
        ${urls.length > 1 ? `<div class="pcar-dots">${urls.map((_,i)=>`<span class="${i===0?'on':''}"></span>`).join('')}</div>` : ''}
      </div>
    `;
  }

  // [perf] initCarousels eliminada: estaba exportada pero NUNCA se llamaba, y su
  // tick no tenía guard isConnected → habría sido un leak no-recuperable si
  // alguien la cableaba. La auto-rotación viva es _initFotoRot (app.js).

  // ── Compresión client-side antes de subir ──
  function comprimir(file) {
    return new Promise((res, rej) => {
      const reader = new FileReader();
      reader.onload = () => {
        const img = new Image();
        img.onload = () => {
          let w = img.width, h = img.height;
          if (w > MAX_DIM || h > MAX_DIM) {
            if (w > h) { h = Math.round(h * MAX_DIM / w); w = MAX_DIM; }
            else        { w = Math.round(w * MAX_DIM / h); h = MAX_DIM; }
          }
          const canvas = document.createElement('canvas');
          canvas.width = w; canvas.height = h;
          canvas.getContext('2d').drawImage(img, 0, 0, w, h);
          const dataUrl = canvas.toDataURL('image/jpeg', JPEG_Q);
          const b64 = dataUrl.split(',')[1];
          res({ base64: b64, mime: 'image/jpeg', size: b64.length });
        };
        img.onerror = rej;
        img.src = reader.result;
      };
      reader.onerror = rej;
      reader.readAsDataURL(file);
    });
  }

  // ── Subir a Drive vía GAS endpoint genérico ──
  async function subir(entidad, idEntidad, file) {
    const c = await comprimir(file);
    const res = await API.post('subirFotoEntidad', {
      entidad, idEntidad,
      base64: c.base64, mimeType: c.mime
    });
    if (!res || !res.ok) throw new Error((res && res.error) || 'upload falló');
    return res.data;
  }

  // ── Picker de fuente al crear guía desde preingreso ──
  // opts: { fotosPreingreso: [url,...], onChoose: ({source, url|file}) => void }
  function abrirPickerFuente(opts) {
    const overlay = document.getElementById('overlayPhotoSource');
    const modal   = document.getElementById('modalPhotoSource');
    if (!overlay || !modal) return;
    const lista = document.getElementById('photoSourceFromPre');
    if (lista) {
      const urls = opts.fotosPreingreso || [];
      lista.innerHTML = urls.length
        ? urls.map((u, i) => `<button class="ps-thumb" data-url="${u}"><img src="${u}"/></button>`).join('')
        : '<p style="color:#64748b;font-size:12px;text-align:center;width:100%">Sin fotos en el preingreso.</p>';
      lista.querySelectorAll('.ps-thumb').forEach(b => {
        b.onclick = () => {
          lista.querySelectorAll('.ps-thumb').forEach(x => x.classList.remove('sel'));
          b.classList.add('sel');
          modal._picked = { source: 'pre', url: b.dataset.url };
        };
      });
    }
    const camBtn = document.getElementById('photoSourceCam');
    const galBtn = document.getElementById('photoSourceGal');
    const noBtn  = document.getElementById('photoSourceNone');
    const okBtn  = document.getElementById('photoSourceOk');
    const fileInput = document.getElementById('photoSourceFile');
    if (camBtn) camBtn.onclick = () => { fileInput.accept = 'image/*'; fileInput.capture = 'environment'; fileInput.click(); };
    if (galBtn) galBtn.onclick = () => { fileInput.accept = 'image/*'; fileInput.removeAttribute('capture'); fileInput.click(); };
    if (fileInput) fileInput.onchange = e => {
      const f = e.target.files && e.target.files[0];
      if (f) modal._picked = { source: 'file', file: f };
    };
    if (noBtn) noBtn.onclick = () => { modal._picked = { source: 'none' }; };
    if (okBtn) okBtn.onclick = () => {
      const picked = modal._picked || { source: 'none' };
      overlay.style.display = 'none';
      modal.classList.remove('open');
      if (typeof opts.onChoose === 'function') opts.onChoose(picked);
    };
    overlay.style.display = 'block';
    modal.classList.add('open');
    modal._picked = null;
  }

  function cerrarPickerFuente() {
    const overlay = document.getElementById('overlayPhotoSource');
    const modal   = document.getElementById('modalPhotoSource');
    if (overlay) overlay.style.display = 'none';
    if (modal) modal.classList.remove('open');
  }

  // ── Preview local: blob URL inmediato sin esperar a Drive ──
  // El operador ve su foto al instante después de seleccionarla, no
  // depende del thumbnail de Drive. Devolver { blobUrl, revocar() }
  // para que el caller libere memoria cuando ya no la necesite.
  function previewLocal(file) {
    if (!file) return { blobUrl: '', revocar: function(){} };
    try {
      const blobUrl = URL.createObjectURL(file);
      return {
        blobUrl,
        revocar: function() { try { URL.revokeObjectURL(blobUrl); } catch(_){} }
      };
    } catch(_) {
      return { blobUrl: '', revocar: function(){} };
    }
  }

  window.Photos = {
    thumb,
    lightbox, carouselHTML,
    comprimir, subir,
    abrirPickerFuente, cerrarPickerFuente,
    // v2.11.3 — robustez Drive
    normalizarUrlDrive, registrarPreviewLocal, obtenerPreviewLocal, previewLocal
  };
})();
