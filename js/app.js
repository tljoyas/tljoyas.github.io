/**
 * Aplicación del Catálogo de Joyas
 * Lee directamente catalogo.xlsx (hojas Productos y Configuracion),
 * renderiza la grilla editorial, la vista detalle y los enlaces directos a WhatsApp.
 */

(() => {
  const EXCEL_URL = './catalogo.xlsx';

  const DEFAULT_CONFIG = {
    nombre_tienda: 'Aura Joyas',
    subtitulo: 'Joyería fina minimalista · Colección atemporal',
    whatsapp: '56945155998',
    moneda: 'CLP',
    mensaje_whatsapp: 'Hola! Me interesa la joya "{nombre}" ({precio}). ¿Está disponible?',
    instagram: '',
    ubicacion: 'Santiago, Chile',
  };

  const WA_ICON_SVG = `
    <svg viewBox="0 0 24 24" fill="currentColor" aria-hidden="true">
      <path d="M20.52 3.48A11.86 11.86 0 0 0 12.06 0C5.49 0 .14 5.35.14 11.92c0 2.1.55 4.15 1.59 5.96L0 24l6.29-1.65a11.88 11.88 0 0 0 5.77 1.47h.01c6.57 0 11.92-5.35 11.92-11.92 0-3.18-1.24-6.18-3.47-8.42ZM12.07 21.8h-.01a9.87 9.87 0 0 1-5.04-1.38l-.36-.21-3.73.98 1-3.64-.24-.37a9.85 9.85 0 0 1-1.52-5.26c0-5.45 4.44-9.89 9.9-9.89 2.64 0 5.13 1.03 6.99 2.9a9.83 9.83 0 0 1 2.9 7c0 5.45-4.44 9.87-9.89 9.87Zm5.42-7.4c-.3-.15-1.76-.87-2.03-.97-.27-.1-.47-.15-.67.15-.2.3-.77.97-.94 1.17-.17.2-.35.22-.64.08-.3-.15-1.25-.46-2.38-1.47-.88-.78-1.47-1.75-1.65-2.05-.17-.3-.02-.46.13-.61.13-.13.3-.35.45-.52.15-.17.2-.3.3-.5.1-.2.05-.37-.02-.52-.08-.15-.67-1.62-.92-2.22-.24-.58-.49-.5-.67-.51h-.57c-.2 0-.52.08-.8.37-.27.3-1.04 1.02-1.04 2.49s1.07 2.89 1.22 3.09c.15.2 2.1 3.21 5.09 4.5.71.31 1.27.49 1.7.63.72.23 1.37.2 1.88.12.57-.09 1.76-.72 2.01-1.42.25-.7.25-1.29.17-1.42-.07-.12-.27-.2-.57-.35Z"/>
    </svg>
  `;

  const PLACEHOLDER_IMG =
    "data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 600 600'%3E%3Crect width='600' height='600' fill='%23f3eee7'/%3E%3Ccircle cx='300' cy='280' r='82' fill='none' stroke='%23b48d4e' stroke-width='4' opacity='0.55'/%3E%3Cpolygon points='300,170 326,204 300,224 274,204' fill='%23b48d4e' opacity='0.45'/%3E%3Ctext x='300' y='420' text-anchor='middle' font-family='Georgia,serif' font-size='22' fill='%238a8075'%3ESin imagen%3C/text%3E%3C/svg%3E";

  const state = {
    config: { ...DEFAULT_CONFIG },
    products: [],
    filtered: [],
    selectedGender: 'Todos',
    selectedCategory: 'Todas',
    searchQuery: '',
    sortBy: 'featured',
    activeProduct: null,
  };

  // Referencias DOM
  const dom = {
    brandName: document.getElementById('brand-name'),
    brandTagline: document.getElementById('brand-tagline'),
    headerWaBtn: document.getElementById('header-wa-btn'),
    heroSubtitle: document.getElementById('hero-subtitle'),
    controlsSection: document.getElementById('controls-section'),
    genderBar: document.getElementById('gender-bar'),
    genderTabs: document.getElementById('gender-tabs'),
    categoryPills: document.getElementById('category-pills'),
    searchInput: document.getElementById('search-input'),
    sortSelect: document.getElementById('sort-select'),
    catalogCount: document.getElementById('catalog-count'),
    catalogGrid: document.getElementById('catalog-grid'),
    stateContainer: document.getElementById('state-container'),
    floatingWa: document.getElementById('floating-wa'),
    footerBrand: document.getElementById('footer-brand'),
    footerMeta: document.getElementById('footer-meta'),
    fileInput: document.getElementById('xlsx-file-input'),
    toast: document.getElementById('toast'),
    // Modal
    modal: document.getElementById('detail-modal'),
    modalClose: document.getElementById('modal-close'),
    detailMainImg: document.getElementById('detail-main-img'),
    detailThumbs: document.getElementById('detail-thumbs'),
    detailCategory: document.getElementById('detail-category'),
    detailStatus: document.getElementById('detail-status'),
    detailTitle: document.getElementById('detail-title'),
    detailPriceValue: document.getElementById('detail-price-value'),
    detailPriceCurrency: document.getElementById('detail-price-currency'),
    detailDescription: document.getElementById('detail-description'),
    detailSpec: document.getElementById('detail-spec'),
    detailSpecText: document.getElementById('detail-spec-text'),
    detailNote: document.getElementById('detail-note'),
    detailWaBtn: document.getElementById('detail-wa-btn'),
    detailShareBtn: document.getElementById('detail-share-btn'),
    detailPrev: document.getElementById('detail-prev'),
    detailNext: document.getElementById('detail-next'),
  };

  /* ========================================================================
     Utilidades de normalización y formato
     ======================================================================== */

  function normalizeKey(str) {
    return String(str || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toLowerCase()
      .trim()
      .replace(/[\s\-]+/g, '_');
  }

  function slugify(str) {
    return String(str || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, '-')
      .replace(/^-+|-+$/g, '') || 'joya';
  }

  function escapeHtml(str) {
    return String(str || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function parsePrice(raw) {
    if (typeof raw === 'number' && Number.isFinite(raw)) return raw;
    const str = String(raw || '').trim();
    if (!str) return 0;
    // Si tiene punto como separador de miles en CLP (ej. $48.990 o 48.990)
    const digitsOnly = str.replace(/[^\d.,]/g, '');
    if (/^\d{1,3}(\.\d{3})+$/.test(digitsOnly)) {
      return Number(digitsOnly.replace(/\./g, ''));
    }
    if (/^\d{1,3}(,\d{3})+$/.test(digitsOnly)) {
      return Number(digitsOnly.replace(/,/g, ''));
    }
    const normalized = digitsOnly.replace(/\./g, '').replace(',', '.');
    const num = Number(normalized);
    return Number.isFinite(num) ? num : 0;
  }

  function formatPrice(amount) {
    const currency = (state.config.moneda || 'CLP').toUpperCase();
    if (!Number.isFinite(amount) || amount <= 0) {
      return 'Consultar precio';
    }
    if (currency === 'CLP') {
      return `$${Math.round(amount).toLocaleString('es-CL')}`;
    }
    try {
      return new Intl.NumberFormat('es-CL', {
        style: 'currency',
        currency,
        maximumFractionDigits: currency === 'CLP' ? 0 : 2,
      }).format(amount);
    } catch {
      return `$${Math.round(amount).toLocaleString('es-CL')}`;
    }
  }

  function parseBool(raw, defaultValue = false) {
    const v = normalizeKey(raw);
    if (!v) return defaultValue;
    if (['si', 'yes', 'true', '1', 'disponible', 'activo', 'x'].includes(v)) return true;
    if (['no', 'false', '0', 'agotado', 'sin_stock'].includes(v)) return false;
    return defaultValue;
  }

  function normalizeGender(raw) {
    const k = normalizeKey(raw);
    if (!k) return '';
    if (['hombre', 'hombres', 'masculino', 'caballero', 'caballeros', 'el', 'men', 'man', 'male', 'h'].includes(k)) {
      return 'Hombre';
    }
    if (['mujer', 'mujeres', 'femenino', 'dama', 'damas', 'ella', 'women', 'woman', 'female', 'f'].includes(k)) {
      return 'Mujer';
    }
    if (['unisex', 'ambos', 'todos', 'todas', 'mixto', 'u'].includes(k)) {
      return 'Unisex';
    }
    return String(raw).trim();
  }

  function matchesGender(product, selectedGender) {
    if (selectedGender === 'Todos') return true;
    if (!product.genero) return false;
    if (product.genero === 'Unisex') return true;
    return product.genero === selectedGender;
  }

  function formatMetaLabel(product) {
    const parts = [product.categoria, product.genero].filter(Boolean);
    return parts.join(' · ');
  }

  function resolveImagePath(raw) {
    const val = String(raw || '').trim();
    if (!val) return PLACEHOLDER_IMG;
    if (/^(https?:\/\/|data:|\.\/|\/)/i.test(val)) return val;
    if (val.includes('/')) return val;
    return `imagenes/${val}`;
  }

  function cleanPhone(raw) {
    return String(raw || '').replace(/[^\d]/g, '');
  }

  function buildWhatsAppUrl(message) {
    const phone = cleanPhone(state.config.whatsapp);
    const encoded = encodeURIComponent(message);
    return phone ? `https://wa.me/${phone}?text=${encoded}` : `https://wa.me/?text=${encoded}`;
  }

  function buildProductWhatsAppUrl(product, extraNote = '') {
    const formattedPrice = formatPrice(product.precio);
    const template =
      state.config.mensaje_whatsapp ||
      DEFAULT_CONFIG.mensaje_whatsapp;

    let message = template
      .replace(/\{nombre\}/gi, product.nombre)
      .replace(/\{precio\}/gi, formattedPrice);

    if (extraNote && extraNote.trim()) {
      message += `\nConsulta adicional: ${extraNote.trim()}`;
    }

    if (window.location.protocol.startsWith('http')) {
      const shareUrl = `${window.location.origin}${window.location.pathname}#joya=${product.slug}`;
      message += `\nVer pieza: ${shareUrl}`;
    }

    return buildWhatsAppUrl(message);
  }

  function showToast(text) {
    dom.toast.textContent = text;
    dom.toast.classList.add('is-visible');
    clearTimeout(showToast._timer);
    showToast._timer = setTimeout(() => {
      dom.toast.classList.remove('is-visible');
    }, 2400);
  }

  /* ========================================================================
     Interpretación de hojas del Excel
     ======================================================================== */

  function extractField(normalizedRow, aliases) {
    for (const alias of aliases) {
      if (normalizedRow[alias] !== undefined && normalizedRow[alias] !== '') {
        return normalizedRow[alias];
      }
    }
    return '';
  }

  function parseWorkbookData(workbook) {
    const { sheetNames, sheets } = workbook;

    // 1. Buscar hoja de configuración (opcional)
    const configSheetName = sheetNames.find((n) => {
      const k = normalizeKey(n);
      return k === 'configuracion' || k === 'config' || k === 'ajustes';
    });

    const parsedConfig = { ...DEFAULT_CONFIG };
    if (configSheetName) {
      const rows = sheets[configSheetName] || [];
      for (let i = 1; i < rows.length; i++) {
        const key = normalizeKey(rows[i][0]);
        const val = rows[i][1] !== undefined ? String(rows[i][1]).trim() : '';
        if (key && val !== '') {
          parsedConfig[key] = val;
        }
      }
    }

    // 2. Buscar hoja de productos (o usar la primera hoja disponible)
    const productsSheetName =
      sheetNames.find((n) => {
        const k = normalizeKey(n);
        return k === 'productos' || k === 'catalogo' || k === 'joyas';
      }) || sheetNames.find((n) => n !== configSheetName) || sheetNames[0];

    const rawObjects = XlsxReader.rowsToObjects(sheets[productsSheetName] || []);
    const slugCounts = new Map();

    const products = rawObjects
      .map((obj, idx) => {
        const norm = {};
        for (const [k, v] of Object.entries(obj)) {
          norm[normalizeKey(k)] = v;
        }

        const nombre = extractField(norm, ['nombre', 'producto', 'titulo', 'joya', 'name']);
        const foto = extractField(norm, ['foto', 'imagen', 'foto_1', 'foto1', 'image', 'img', 'foto_url']);
        const precioRaw = extractField(norm, ['precio', 'valor', 'price']);
        const descripcion = extractField(norm, ['descripcion', 'detalle', 'detalles', 'description']);
        const generoRaw = extractField(norm, ['genero', 'sexo', 'para', 'publico', 'linea', 'gender']);
        const categoria = extractField(norm, ['categoria', 'tipo', 'coleccion', 'category']);
        const material = extractField(norm, ['material', 'materiales', 'especificaciones', 'ficha']);
        const disponibleRaw = extractField(norm, ['disponible', 'stock', 'estado']);
        const destacadoRaw = extractField(norm, ['destacado', 'favorito', 'featured']);

        if (!nombre) return null;

        // Galería opcional (Foto, Foto2, Foto3...)
        const photos = [resolveImagePath(foto)];
        for (const extraKey of ['foto2', 'foto_2', 'imagen2', 'foto3', 'foto_3', 'imagen3']) {
          if (norm[extraKey]) {
            photos.push(resolveImagePath(norm[extraKey]));
          }
        }

        const baseSlug = slugify(nombre);
        const count = (slugCounts.get(baseSlug) || 0) + 1;
        slugCounts.set(baseSlug, count);
        const slug = count === 1 ? baseSlug : `${baseSlug}-${count}`;

        return {
          id: idx + 1,
          slug,
          nombre,
          fotos: photos,
          precio: parsePrice(precioRaw),
          descripcion: descripcion || 'Pieza seleccionada de nuestra colección. Consúltanos por WhatsApp para conocer medidas y detalles.',
          genero: normalizeGender(generoRaw),
          categoria,
          material,
          disponible: parseBool(disponibleRaw, true),
          destacado: parseBool(destacadoRaw, false),
        };
      })
      .filter(Boolean);

    return { config: parsedConfig, products };
  }

  /* ========================================================================
     Renderizado de marca, filtros, grilla y vista detalle
     ======================================================================== */

  function applyBranding() {
    const cfg = state.config;
    document.title = `${cfg.nombre_tienda} — Catálogo`;
    dom.brandName.textContent = cfg.nombre_tienda;
    dom.brandTagline.textContent = cfg.subtitulo || '';
    dom.footerBrand.textContent = cfg.nombre_tienda;

    const generalMsg = `Hola ${cfg.nombre_tienda}! Vengo desde el catálogo web y me gustaría hacer una consulta.`;
    const generalWaUrl = buildWhatsAppUrl(generalMsg);
    dom.headerWaBtn.href = generalWaUrl;
    dom.floatingWa.href = generalWaUrl;

    const metaItems = [];
    if (cfg.ubicacion) {
      metaItems.push(`<span>${escapeHtml(cfg.ubicacion)}</span>`);
    }
    if (cfg.instagram) {
      const handle = cfg.instagram.replace(/^@/, '');
      metaItems.push(
        `<a href="https://instagram.com/${encodeURIComponent(handle)}" target="_blank" rel="noopener noreferrer">@${escapeHtml(handle)}</a>`
      );
    }
    metaItems.push(
      `<a href="${escapeHtml(generalWaUrl)}" target="_blank" rel="noopener noreferrer">WhatsApp directo</a>`
    );
    dom.footerMeta.innerHTML = metaItems.join('');
  }

  function getAvailableGenders() {
    const present = new Set(state.products.map((p) => p.genero).filter(Boolean));
    if (present.size === 0) return [];

    const options = ['Todos'];
    const hasUnisex = present.has('Unisex');
    if (present.has('Mujer') || hasUnisex) options.push('Mujer');
    if (present.has('Hombre') || hasUnisex) options.push('Hombre');

    for (const g of present) {
      if (g !== 'Mujer' && g !== 'Hombre' && g !== 'Unisex') {
        options.push(g);
      }
    }
    return options;
  }

  function renderGenderTabs() {
    const genders = getAvailableGenders();

    if (genders.length === 0) {
      dom.genderTabs.innerHTML = '';
      dom.genderBar.hidden = true;
      return;
    }

    dom.genderBar.hidden = false;
    dom.genderTabs.innerHTML = genders
      .map((gender) => {
        const active = gender === state.selectedGender ? ' is-active' : '';
        const count = state.products.filter((p) => matchesGender(p, gender)).length;
        return `
          <button
            type="button"
            class="gender-tab${active}"
            data-gender="${escapeHtml(gender)}"
            role="tab"
            aria-selected="${gender === state.selectedGender}"
          >
            <span>${escapeHtml(gender)}</span>
            <span class="gender-tab-count">${count}</span>
          </button>
        `;
      })
      .join('');
  }

  function renderCategoryPills() {
    const scopedProducts = state.products.filter((p) => matchesGender(p, state.selectedGender));
    const categories = Array.from(
      new Set(scopedProducts.map((p) => p.categoria).filter(Boolean))
    );

    if (state.selectedCategory !== 'Todas' && !categories.includes(state.selectedCategory)) {
      state.selectedCategory = 'Todas';
    }

    if (categories.length === 0) {
      dom.categoryPills.innerHTML = '';
      dom.categoryPills.hidden = true;
      return;
    }

    dom.categoryPills.hidden = false;
    const allCats = ['Todas', ...categories];
    dom.categoryPills.innerHTML = allCats
      .map((cat) => {
        const active = cat === state.selectedCategory ? ' is-active' : '';
        return `<button type="button" class="pill-btn${active}" data-category="${escapeHtml(cat)}" role="tab" aria-selected="${cat === state.selectedCategory}">${escapeHtml(cat)}</button>`;
      })
      .join('');
  }

  function filterAndSortProducts() {
    const q = normalizeKey(state.searchQuery);

    let list = state.products.filter((p) => {
      if (!matchesGender(p, state.selectedGender)) return false;
      const matchCat =
        state.selectedCategory === 'Todas' || p.categoria === state.selectedCategory;
      if (!matchCat) return false;
      if (!q) return true;
      const haystack = normalizeKey(`${p.nombre} ${p.descripcion} ${p.genero} ${p.categoria} ${p.material}`);
      return haystack.includes(q);
    });

    if (state.sortBy === 'price-asc') {
      list = [...list].sort((a, b) => a.precio - b.precio);
    } else if (state.sortBy === 'price-desc') {
      list = [...list].sort((a, b) => b.precio - a.precio);
    } else if (state.sortBy === 'name-asc') {
      list = [...list].sort((a, b) => a.nombre.localeCompare(b.nombre, 'es'));
    } else {
      list = [...list].sort((a, b) => Number(b.destacado) - Number(a.destacado) || a.id - b.id);
    }

    state.filtered = list;
    renderGrid();
  }

  function renderGrid() {
    const items = state.filtered;
    const total = state.products.length;
    const activeFilters = [];
    if (state.selectedGender !== 'Todos') activeFilters.push(state.selectedGender);
    if (state.selectedCategory !== 'Todas') activeFilters.push(state.selectedCategory);
    const filterSuffix = activeFilters.length ? ` · ${activeFilters.join(' › ')}` : '';

    dom.catalogCount.textContent =
      items.length === total && !activeFilters.length
        ? `${total} ${total === 1 ? 'pieza disponible' : 'piezas en colección'}`
        : `Mostrando ${items.length} ${items.length === 1 ? 'pieza' : 'piezas'}${filterSuffix}`;

    if (items.length === 0) {
      dom.catalogGrid.innerHTML = '';
      dom.stateContainer.innerHTML = `
        <div class="state-panel">
          <h2>No encontramos coincidencias</h2>
          <p>Prueba con otra palabra o selecciona "Todos" para ver el catálogo completo.</p>
          <button type="button" class="dropzone-btn" id="reset-filters-btn">Ver todas las joyas</button>
        </div>
      `;
      const resetBtn = document.getElementById('reset-filters-btn');
      if (resetBtn) {
        resetBtn.addEventListener('click', () => {
          state.selectedGender = 'Todos';
          state.selectedCategory = 'Todas';
          state.searchQuery = '';
          dom.searchInput.value = '';
          renderGenderTabs();
          renderCategoryPills();
          filterAndSortProducts();
        });
      }
      return;
    }

    dom.stateContainer.innerHTML = '';
    dom.catalogGrid.innerHTML = items
      .map((product) => {
        const waUrl = buildProductWhatsAppUrl(product);
        const badges = [];
        if (!product.disponible) {
          badges.push('<span class="badge badge-soldout">Agotado</span>');
        } else if (product.destacado) {
          badges.push('<span class="badge badge-featured">Destacado</span>');
        }
        const metaLabel = formatMetaLabel(product);

        return `
          <article class="product-card" data-slug="${escapeHtml(product.slug)}" tabindex="0" role="button" aria-label="Ver detalle de ${escapeHtml(product.nombre)}">
            <div class="card-media">
              <img
                src="${escapeHtml(product.fotos[0])}"
                alt="${escapeHtml(product.nombre)}"
                loading="lazy"
                onerror="this.onerror=null;this.src='${PLACEHOLDER_IMG}'"
              />
              ${badges.length ? `<div class="card-badges">${badges.join('')}</div>` : ''}
              <span class="card-view-hint">Ver detalle</span>
            </div>

            <div class="card-body">
              ${metaLabel ? `<span class="card-category">${escapeHtml(metaLabel)}</span>` : ''}
              <h2 class="card-title">${escapeHtml(product.nombre)}</h2>
              <p class="card-price">${escapeHtml(formatPrice(product.precio))}</p>

              <div class="card-actions">
                <a
                  href="${escapeHtml(waUrl)}"
                  class="btn-wa-card"
                  target="_blank"
                  rel="noopener noreferrer"
                  data-stop-card="true"
                  aria-label="Escribir por WhatsApp sobre ${escapeHtml(product.nombre)}"
                >
                  ${WA_ICON_SVG}
                  <span>WhatsApp</span>
                </a>
                <button type="button" class="btn-detail-card" data-open-detail="${escapeHtml(product.slug)}">
                  Ver más
                </button>
              </div>
            </div>
          </article>
        `;
      })
      .join('');
  }

  function renderLoadingSkeletons() {
    dom.stateContainer.innerHTML = '';
    dom.catalogGrid.innerHTML = Array.from({ length: 6 })
      .map(
        () => `
        <div class="skeleton-card" aria-hidden="true">
          <div class="skeleton-img"></div>
          <div class="skeleton-body">
            <div class="skeleton-line w-60"></div>
            <div class="skeleton-line w-40"></div>
            <div class="skeleton-line w-full"></div>
          </div>
        </div>
      `
      )
      .join('');
  }

  function renderLocalFallback(errorDetail) {
    dom.controlsSection.hidden = true;
    dom.catalogGrid.innerHTML = '';
    const isFileProtocol = window.location.protocol === 'file:';

    dom.stateContainer.innerHTML = `
      <div class="state-panel">
        <div class="state-icon">
          <svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">
            <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"></path>
            <polyline points="14 2 14 8 20 8"></polyline>
            <line x1="16" y1="13" x2="8" y2="13"></line>
            <line x1="16" y1="17" x2="8" y2="17"></line>
          </svg>
        </div>
        <h2>${isFileProtocol ? 'Carga tu archivo catalogo.xlsx' : 'No se pudo cargar catalogo.xlsx'}</h2>
        <p>
          ${
            isFileProtocol
              ? 'Abriste la página directamente como archivo local (file://). Selecciona <strong>catalogo.xlsx</strong> o arrástralo aquí para ver tu catálogo al instante.'
              : `Ocurrió un problema al leer <strong>catalogo.xlsx</strong> (${escapeHtml(errorDetail)}). Puedes seleccionarlo manualmente abajo.`
          }
        </p>
        <button type="button" class="dropzone-btn" id="pick-excel-btn">
          Seleccionar catalogo.xlsx
        </button>
        <p class="state-hint">
          Consejo: para que cargue automáticamente al abrir y recargar, ejecuta <code>./iniciar.sh</code> (o <code>python3 -m http.server 8000</code>) dentro de la carpeta del proyecto, o súbelo a GitHub Pages / Netlify.
        </p>
      </div>
    `;

    const pickBtn = document.getElementById('pick-excel-btn');
    if (pickBtn) {
      pickBtn.addEventListener('click', () => dom.fileInput.click());
    }
  }

  /* ========================================================================
     Vista Detalle (Modal)
     ======================================================================== */

  function updateDetailWhatsAppLink() {
    if (!state.activeProduct) return;
    dom.detailWaBtn.href = buildProductWhatsAppUrl(state.activeProduct, dom.detailNote.value);
  }

  function openDetail(product, updateHash = true) {
    if (!product) return;
    state.activeProduct = product;

    // Galería principal
    dom.detailMainImg.src = product.fotos[0];
    dom.detailMainImg.alt = product.nombre;
    dom.detailMainImg.onerror = () => {
      dom.detailMainImg.onerror = null;
      dom.detailMainImg.src = PLACEHOLDER_IMG;
    };

    if (product.fotos.length > 1) {
      dom.detailThumbs.hidden = false;
      dom.detailThumbs.innerHTML = product.fotos
        .map(
          (src, idx) => `
          <button type="button" class="detail-thumb${idx === 0 ? ' is-active' : ''}" data-thumb-src="${escapeHtml(src)}" aria-label="Ver foto ${idx + 1}">
            <img src="${escapeHtml(src)}" alt="${escapeHtml(product.nombre)}" onerror="this.onerror=null;this.src='${PLACEHOLDER_IMG}'" />
          </button>
        `
        )
        .join('');
    } else {
      dom.detailThumbs.hidden = true;
      dom.detailThumbs.innerHTML = '';
    }

    // Textos y metadatos
    dom.detailCategory.textContent = formatMetaLabel(product) || 'Colección';
    dom.detailStatus.textContent = product.disponible ? 'Disponible' : 'Agotado';
    dom.detailStatus.classList.toggle('is-soldout', !product.disponible);
    dom.detailTitle.textContent = product.nombre;
    dom.detailPriceValue.textContent = formatPrice(product.precio);
    dom.detailPriceCurrency.textContent =
      product.precio > 0 ? (state.config.moneda || 'CLP').toUpperCase() : '';
    dom.detailDescription.textContent = product.descripcion;

    if (product.material) {
      dom.detailSpec.hidden = false;
      dom.detailSpecText.textContent = product.material;
    } else {
      dom.detailSpec.hidden = true;
    }

    dom.detailNote.value = '';
    updateDetailWhatsAppLink();

    // Navegación entre joyas filtradas
    const list = state.filtered.length ? state.filtered : state.products;
    const currentIdx = list.findIndex((p) => p.slug === product.slug);
    dom.detailPrev.disabled = currentIdx <= 0;
    dom.detailNext.disabled = currentIdx === -1 || currentIdx >= list.length - 1;

    // Mostrar modal
    dom.modal.classList.add('is-open');
    dom.modal.setAttribute('aria-hidden', 'false');
    document.body.classList.add('modal-open');

    if (updateHash && window.location.hash !== `#joya=${product.slug}`) {
      history.pushState(null, '', `#joya=${product.slug}`);
    }
  }

  function closeDetail(updateHash = true) {
    if (!state.activeProduct) return;
    state.activeProduct = null;
    dom.modal.classList.remove('is-open');
    dom.modal.setAttribute('aria-hidden', 'true');
    document.body.classList.remove('modal-open');

    if (updateHash && window.location.hash.startsWith('#joya=')) {
      history.pushState(null, '', window.location.pathname + window.location.search);
    }
  }

  function navigateDetail(direction) {
    if (!state.activeProduct) return;
    const list = state.filtered.length ? state.filtered : state.products;
    const idx = list.findIndex((p) => p.slug === state.activeProduct.slug);
    const next = list[idx + direction];
    if (next) openDetail(next, true);
  }

  function syncFromHash() {
    const hash = window.location.hash || '';
    const match = hash.match(/^#joya=(.+)$/);
    if (match) {
      const slug = decodeURIComponent(match[1]);
      const found = state.products.find((p) => p.slug === slug);
      if (found) {
        openDetail(found, false);
        return;
      }
    }
    closeDetail(false);
  }

  /* ========================================================================
     Carga del archivo catalogo.xlsx
     ======================================================================== */

  async function loadFromArrayBuffer(buffer) {
    const workbook = await XlsxReader.parseArrayBuffer(buffer);
    const { config, products } = parseWorkbookData(workbook);

    state.config = config;
    state.products = products;
    state.selectedGender = 'Todos';
    state.selectedCategory = 'Todas';
    state.searchQuery = '';
    dom.searchInput.value = '';

    applyBranding();

    if (products.length === 0) {
      dom.controlsSection.hidden = true;
      dom.catalogGrid.innerHTML = '';
      dom.stateContainer.innerHTML = `
        <div class="state-panel">
          <h2>Tu catálogo aún no tiene productos</h2>
          <p>Abre <strong>catalogo.xlsx</strong>, agrega filas con <strong>Nombre, Foto, Precio y Descripcion</strong> y recarga la página.</p>
        </div>
      `;
      return;
    }

    dom.controlsSection.hidden = false;
    renderGenderTabs();
    renderCategoryPills();
    filterAndSortProducts();
    syncFromHash();
  }

  async function loadDefaultExcel() {
    renderLoadingSkeletons();
    try {
      const response = await fetch(`${EXCEL_URL}?v=${Date.now()}`, { cache: 'no-store' });
      if (!response.ok) {
        throw new Error(`HTTP ${response.status}`);
      }
      const buffer = await response.arrayBuffer();
      await loadFromArrayBuffer(buffer);
    } catch (err) {
      console.warn('No se pudo cargar catalogo.xlsx vía fetch:', err);
      renderLocalFallback(err.message || 'error de lectura');
    }
  }

  /* ========================================================================
     Eventos
     ======================================================================== */

  function bindEvents() {
    // Clic en tarjetas del catálogo
    dom.catalogGrid.addEventListener('click', (e) => {
      if (e.target.closest('[data-stop-card="true"]')) {
        return; // Dejar que el enlace de WhatsApp se abra directo
      }
      const card = e.target.closest('.product-card');
      if (!card) return;
      const slug = card.dataset.slug;
      const product = state.products.find((p) => p.slug === slug);
      if (product) openDetail(product, true);
    });

    // Teclado accesible en tarjetas
    dom.catalogGrid.addEventListener('keydown', (e) => {
      if (e.key !== 'Enter' && e.key !== ' ') return;
      if (e.target.closest('a, button')) return;
      const card = e.target.closest('.product-card');
      if (!card) return;
      e.preventDefault();
      const product = state.products.find((p) => p.slug === card.dataset.slug);
      if (product) openDetail(product, true);
    });

    // Filtro de género (Hombre / Mujer / Todos)
    dom.genderTabs.addEventListener('click', (e) => {
      const btn = e.target.closest('.gender-tab');
      if (!btn) return;
      state.selectedGender = btn.dataset.gender;
      renderGenderTabs();
      renderCategoryPills();
      filterAndSortProducts();
    });

    // Filtros de categoría
    dom.categoryPills.addEventListener('click', (e) => {
      const btn = e.target.closest('.pill-btn');
      if (!btn) return;
      state.selectedCategory = btn.dataset.category;
      renderCategoryPills();
      filterAndSortProducts();
    });

    // Búsqueda y ordenamiento
    dom.searchInput.addEventListener('input', (e) => {
      state.searchQuery = e.target.value;
      filterAndSortProducts();
    });

    dom.sortSelect.addEventListener('change', (e) => {
      state.sortBy = e.target.value;
      filterAndSortProducts();
    });

    // Modal: cerrar, miniaturas, nota WhatsApp, compartir y flechas
    dom.modalClose.addEventListener('click', () => closeDetail(true));

    dom.modal.addEventListener('click', (e) => {
      if (e.target === dom.modal) closeDetail(true);
    });

    dom.detailThumbs.addEventListener('click', (e) => {
      const btn = e.target.closest('.detail-thumb');
      if (!btn) return;
      dom.detailMainImg.src = btn.dataset.thumbSrc;
      dom.detailThumbs.querySelectorAll('.detail-thumb').forEach((el) => {
        el.classList.toggle('is-active', el === btn);
      });
    });

    dom.detailNote.addEventListener('input', updateDetailWhatsAppLink);

    dom.detailShareBtn.addEventListener('click', async () => {
      if (!state.activeProduct) return;
      const url = `${window.location.origin}${window.location.pathname}#joya=${state.activeProduct.slug}`;
      try {
        await navigator.clipboard.writeText(url);
        showToast('Enlace de la joya copiado');
      } catch {
        showToast('Copia la URL desde la barra del navegador');
      }
    });

    dom.detailPrev.addEventListener('click', () => navigateDetail(-1));
    dom.detailNext.addEventListener('click', () => navigateDetail(1));

    document.addEventListener('keydown', (e) => {
      if (!state.activeProduct) return;
      if (e.key === 'Escape') closeDetail(true);
      if (e.key === 'ArrowLeft') navigateDetail(-1);
      if (e.key === 'ArrowRight') navigateDetail(1);
    });

    window.addEventListener('hashchange', syncFromHash);

    // Selector de archivo .xlsx (fallback file:// o pruebas)
    dom.fileInput.addEventListener('change', async (e) => {
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      try {
        const buffer = await file.arrayBuffer();
        await loadFromArrayBuffer(buffer);
        showToast(`Catálogo cargado desde ${file.name}`);
      } catch (err) {
        showToast('No se pudo leer el archivo Excel seleccionado');
        console.error(err);
      } finally {
        dom.fileInput.value = '';
      }
    });

    // Arrastrar y soltar .xlsx sobre la ventana
    document.addEventListener('dragover', (e) => {
      e.preventDefault();
    });

    document.addEventListener('drop', async (e) => {
      e.preventDefault();
      const file = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
      if (!file || !file.name.toLowerCase().endsWith('.xlsx')) return;
      try {
        const buffer = await file.arrayBuffer();
        await loadFromArrayBuffer(buffer);
        showToast(`Catálogo actualizado desde ${file.name}`);
      } catch (err) {
        showToast('Error al leer el archivo .xlsx');
        console.error(err);
      }
    });
  }

  // Inicialización
  bindEvents();
  loadDefaultExcel();
})();
