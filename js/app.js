/* ============================================================================
 * Dictionnaire des Métadonnées – Module DHIS2 custom (HISPCI)
 * ----------------------------------------------------------------------------
 *  - 5 dictionnaires : options, options de catégorie, combinaisons de
 *    catégories, éléments de données, indicateurs
 *  - Recherche plein-texte (name/code/shortName)
 *  - Filtre thématique (option set, catégorie, groupe DE, groupe indicateurs)
 *  - Vue par défaut : les 100 dernières métadonnées (lastUpdated desc)
 *  - Export Excel : vue courante (thématique) ou dictionnaire complet,
 *    + export global (classeur 5 feuilles) depuis le tableau de bord
 *  - Tableau de bord dynamique (compteurs + graphiques Chart.js)
 *  - Résolution des UID dans les formules d'indicateurs (client-side)
 * ========================================================================== */

'use strict';

/* --------------------------------------------------------------------------
 * 0. Base API (same-origin : la session DHIS2 de l'utilisateur est réutilisée)
 * ------------------------------------------------------------------------ */
const API = (() => {
  const href = window.location.href;
  const idx = href.indexOf('/api/apps/');
  if (idx > -1) return href.substring(0, idx) + '/api';
  // mode dev (servi hors DHIS2) : adapter si besoin
  return '../../../api';
})();

const PAGE_SIZE = 100; // « les 100 dernières métadonnées »

async function apiGet(path, params = {}) {
  const url = new URL(API + '/' + path.replace(/^\//, ''), window.location.href);
  Object.entries(params).forEach(([k, v]) => {
    if (v !== undefined && v !== null && v !== '') url.searchParams.append(k, v);
  });
  const r = await fetch(url, { credentials: 'same-origin', headers: { Accept: 'application/json' } });
  if (!r.ok) throw new Error('API ' + r.status + ' – ' + path);
  return r.json();
}

/* --------------------------------------------------------------------------
 * 1. Configuration des menus / dictionnaires
 * ------------------------------------------------------------------------ */
const MENUS = {
  options: {
    label: 'Options',
    resource: 'options',
    fields: 'id,name,code,description,sortOrder,optionSet[id,name],lastUpdated',
    columns: [
      { key: 'name', label: 'Nom' },
      { key: 'code', label: 'Code' },
      { key: 'description', label: 'Description', cls: 'desc' },
      { key: 'optionSet', label: "Ensemble d'options", render: o => o.optionSet ? o.optionSet.name : '—' },
      { key: 'sortOrder', label: 'Ordre' },
      { key: 'id', label: 'UID', cls: 'uid' },
      { key: 'lastUpdated', label: 'Mise à jour', render: o => fmtDate(o.lastUpdated) },
    ],
    theme: { label: "Ensemble d'options", resource: 'optionSets', filterField: 'optionSet.id' },
    searchFields: ['name', 'code'],
  },

  categoryOptions: {
    label: 'Options de catégorie',
    resource: 'categoryOptions',
    fields: 'id,name,shortName,code,description,categories[id,name],startDate,endDate,lastUpdated',
    columns: [
      { key: 'name', label: 'Nom' },
      { key: 'shortName', label: 'Nom court' },
      { key: 'code', label: 'Code' },
      { key: 'description', label: 'Description', cls: 'desc' },
      { key: 'categories', label: 'Catégorie(s)', render: o => badges((o.categories || []).map(c => c.name)), html: true },
      { key: 'id', label: 'UID', cls: 'uid' },
      { key: 'lastUpdated', label: 'Mise à jour', render: o => fmtDate(o.lastUpdated) },
    ],
    theme: { label: 'Catégorie', resource: 'categories', filterField: 'categories.id' },
    searchFields: ['name', 'code', 'shortName'],
  },

  categories: {
    label: 'Catégories',
    resource: 'categories',
    fields: 'id,name,shortName,code,description,dataDimensionType,dataDimension,' +
            'categoryOptions[id,name],lastUpdated',
    columns: [
      { key: 'name', label: 'Nom' },
      { key: 'shortName', label: 'Nom court' },
      { key: 'code', label: 'Code' },
      { key: 'description', label: 'Description', cls: 'desc' },
      { key: 'dataDimensionType', label: 'Type de dimension' },
      { key: 'categoryOptions', label: 'Options de catégorie', render: o => badges((o.categoryOptions || []).map(c => c.name)), html: true },
      { key: 'id', label: 'UID', cls: 'uid' },
      { key: 'lastUpdated', label: 'Mise à jour', render: o => fmtDate(o.lastUpdated) },
    ],
    theme: { label: 'Type de dimension', options: [
      { id: 'DISAGGREGATION', name: 'Désagrégation' },
      { id: 'ATTRIBUTE', name: 'Attribut' },
    ], filterField: 'dataDimensionType' },
    searchFields: ['name', 'code', 'shortName'],
  },

  categoryCombos: {
    label: 'Combinaisons de catégories',
    resource: 'categoryCombos',
    fields: 'id,name,code,description,dataDimensionType,skipTotal,categories[id,name],lastUpdated',
    columns: [
      { key: 'name', label: 'Nom' },
      { key: 'code', label: 'Code' },
      { key: 'description', label: 'Description', cls: 'desc' },
      { key: 'dataDimensionType', label: 'Type de dimension' },
      { key: 'categories', label: 'Catégories composantes', render: o => badges((o.categories || []).map(c => c.name)), html: true },
      { key: 'id', label: 'UID', cls: 'uid' },
      { key: 'lastUpdated', label: 'Mise à jour', render: o => fmtDate(o.lastUpdated) },
    ],
    theme: { label: 'Type de dimension', options: [
      { id: 'DISAGGREGATION', name: 'Désagrégation' },
      { id: 'ATTRIBUTE', name: 'Attribut' },
    ], filterField: 'dataDimensionType' },
    searchFields: ['name', 'code'],
  },

  dataElements: {
    label: 'Éléments de données',
    resource: 'dataElements',
    fields: 'id,name,shortName,code,description,valueType,domainType,aggregationType,' +
            'categoryCombo[id,name],dataElementGroups[id,name],lastUpdated',
    columns: [
      { key: 'name', label: 'Nom' },
      { key: 'shortName', label: 'Nom court' },
      { key: 'code', label: 'Code' },
      { key: 'description', label: 'Description', cls: 'desc' },
      { key: 'valueType', label: 'Type de valeur' },
      { key: 'domainType', label: 'Domaine' },
      { key: 'aggregationType', label: 'Agrégation' },
      { key: 'categoryCombo', label: 'Comb. de catégories', render: o => o.categoryCombo ? o.categoryCombo.name : '—' },
      { key: 'dataElementGroups', label: 'Groupe(s)', render: o => badges((o.dataElementGroups || []).map(g => g.name)), html: true },
      { key: 'id', label: 'UID', cls: 'uid' },
      { key: 'lastUpdated', label: 'Mise à jour', render: o => fmtDate(o.lastUpdated) },
    ],
    theme: { label: "Groupe d'éléments de données", resource: 'dataElementGroups', filterField: 'dataElementGroups.id' },
    searchFields: ['name', 'code', 'shortName'],
  },

  indicators: {
    label: 'Indicateurs',
    resource: 'indicators',
    fields: 'id,name,shortName,code,description,annualized,indicatorType[id,name,factor],' +
            'numerator,denominator,numeratorDescription,denominatorDescription,' +
            'indicatorGroups[id,name],lastUpdated',
    columns: [
      { key: 'name', label: 'Nom' },
      { key: 'indicatorType', label: 'Type', render: o => o.indicatorType ? `${o.indicatorType.name} (×${o.indicatorType.factor})` : '—' },
      { key: 'description', label: 'Description', cls: 'desc' },
      { key: 'numerator', label: 'Numérateur (résolu)', cls: 'formula', render: o => resolveExpr(o.numerator) },
      { key: 'denominator', label: 'Dénominateur (résolu)', cls: 'formula', render: o => resolveExpr(o.denominator) },
      { key: 'indicatorGroups', label: 'Groupe(s)', render: o => badges((o.indicatorGroups || []).map(g => g.name)), html: true },
      { key: 'id', label: 'UID', cls: 'uid' },
      { key: 'lastUpdated', label: 'Mise à jour', render: o => fmtDate(o.lastUpdated) },
    ],
    theme: { label: "Groupe d'indicateurs", resource: 'indicatorGroups', filterField: 'indicatorGroups.id' },
    searchFields: ['name', 'code', 'shortName'],
    needsResolver: true,
  },
};

/* --------------------------------------------------------------------------
 * 2. Résolveur d'expressions d'indicateurs (UID -> libellés lisibles)
 * ------------------------------------------------------------------------ */
const CACHE = {};        // caches id->name par ressource
let resolverReady = false;

async function loadNameMap(resource, fields = 'id,name') {
  if (CACHE[resource]) return CACHE[resource];
  const data = await apiGet(resource + '.json', { fields, paging: 'false' });
  const map = {};
  (data[resource] || []).forEach(r => { map[r.id] = r.name; if (r.value !== undefined) map[r.id] = { name: r.name, value: r.value }; });
  CACHE[resource] = map;
  return map;
}

async function ensureResolver() {
  if (resolverReady) return;
  toast('Chargement des tables de correspondance (résolution des formules)…');
  await Promise.all([
    loadNameMap('dataElements'),
    loadNameMap('categoryOptionCombos'),
    loadNameMap('programs'),
    loadNameMap('programIndicators'),
    loadNameMap('trackedEntityAttributes'),
    loadNameMap('dataSets'),
    loadNameMap('constants', 'id,name,value'),
    loadNameMap('organisationUnitGroups'),
    loadNameMap('indicators'),
  ]);
  resolverReady = true;
}

const TOKEN_RE = /(OUG|[#DAIRCN])\{([^}]*)\}|(\[days\])/g;
const RATE_METRICS = {
  REPORTING_RATE: 'taux de complétude',
  REPORTING_RATE_ON_TIME: 'complétude à temps',
  ACTUAL_REPORTS: 'rapports reçus',
  ACTUAL_REPORTS_ON_TIME: 'rapports reçus à temps',
  EXPECTED_REPORTS: 'rapports attendus',
};

function nm(resource, uid) {
  const m = CACHE[resource] || {};
  const v = m[uid];
  if (v === undefined) return '«UID? ' + uid + '»';
  return typeof v === 'object' ? v.name : v;
}

function resolveExpr(expr) {
  if (!expr) return '(vide)';
  if (!resolverReady) return expr; // brut tant que les caches ne sont pas prêts
  return expr.replace(TOKEN_RE, (m, prefix, body, days) => {
    if (days) return '«jours de la période»';
    const p = (body || '').split('.');
    switch (prefix) {
      case '#': {
        const de = nm('dataElements', p[0]);
        if (p.length === 1) return '"' + de + '"';
        const coc = nm('categoryOptionCombos', p[1]);
        if (p.length === 2) return '"' + de + ' [' + coc + ']"';
        return '"' + de + ' [' + coc + '; AOC: ' + nm('categoryOptionCombos', p[2]) + ']"';
      }
      case 'D': return '"' + nm('programs', p[0]) + ' → ' + nm('dataElements', p[1] || '') + '"';
      case 'A': return '"' + nm('programs', p[0]) + ' → attr: ' + nm('trackedEntityAttributes', p[1] || '') + '"';
      case 'I': return '"IP: ' + nm('programIndicators', p[0]) + '"';
      case 'R': return '"' + nm('dataSets', p[0]) + ' (' + (RATE_METRICS[p[1]] || p[1] || '?') + ')"';
      case 'C': {
        const c = (CACHE.constants || {})[p[0]];
        if (c && typeof c === 'object') return '«const: ' + c.name + ' = ' + c.value + '»';
        return '«const: ' + nm('constants', p[0]) + '»';
      }
      case 'N': return '"[indicateur] ' + nm('indicators', p[0]) + '"';
      case 'OUG': return '«effectif groupe UO: ' + nm('organisationUnitGroups', p[0]) + '»';
      default: return m;
    }
  });
}

/* --------------------------------------------------------------------------
 * 3. Helpers UI
 * ------------------------------------------------------------------------ */
const $ = sel => document.querySelector(sel);
const el = (tag, attrs = {}, html = '') => {
  const e = document.createElement(tag);
  Object.entries(attrs).forEach(([k, v]) => e.setAttribute(k, v));
  if (html) e.innerHTML = html;
  return e;
};
const esc = s => String(s == null ? '' : s)
  .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const fmtDate = d => d ? d.substring(0, 10) : '—';
const badges = names => names && names.length
  ? names.map(n => '<span class="badge">' + esc(n) + '</span>').join('') : '—';
const fmtNum = n => Number(n || 0).toLocaleString('fr-FR');

function toast(msg, ms = 2600) {
  const t = $('#toast');
  t.textContent = msg;
  t.classList.add('show');
  clearTimeout(t._h);
  t._h = setTimeout(() => t.classList.remove('show'), ms);
}

/* --------------------------------------------------------------------------
 * 4. Récupération des listes
 * ------------------------------------------------------------------------ */
function buildFilters(menuKey, search, themeVal) {
  const cfg = MENUS[menuKey];
  const filters = [];
  if (search) {
    // identifiable = name|code|shortName|id (token) → simple et efficace
    filters.push('identifiable:token:' + search);
  }
  if (themeVal) filters.push(cfg.theme.filterField + ':eq:' + themeVal);
  return filters;
}

async function fetchList(menuKey, { search = '', themeVal = '', all = false } = {}) {
  const cfg = MENUS[menuKey];
  const params = {
    fields: cfg.fields,
    order: 'lastUpdated:desc',
  };
  const filters = buildFilters(menuKey, search, themeVal);
  filters.forEach((f, i) => { params['filter' + (i ? '_' + i : '')] = f; });
  // fetch API ne permet pas 2 clés identiques via objet → construire à la main
  const url = new URL(API + '/' + cfg.resource + '.json', window.location.href);
  url.searchParams.set('fields', cfg.fields);
  url.searchParams.set('order', 'lastUpdated:desc');
  filters.forEach(f => url.searchParams.append('filter', f));
  if (all) url.searchParams.set('paging', 'false');
  else { url.searchParams.set('pageSize', PAGE_SIZE); url.searchParams.set('page', 1); url.searchParams.set('totalPages', 'true'); }
  const r = await fetch(url, { credentials: 'same-origin', headers: { Accept: 'application/json' } });
  if (!r.ok) throw new Error('API ' + r.status);
  const data = await r.json();
  return { rows: data[cfg.resource] || [], pager: data.pager || null };
}

/* --------------------------------------------------------------------------
 * 5. Export Excel (SheetJS)
 * ------------------------------------------------------------------------ */
function rowsToAOA(menuKey, rows) {
  const cfg = MENUS[menuKey];
  const header = cfg.columns.map(c => c.label);
  // colonnes brutes supplémentaires pour les indicateurs
  const extra = cfg.needsResolver ? ['Numérateur (brut)', 'Dénominateur (brut)', 'Num. libellé', 'Dén. libellé'] : [];
  const aoa = [header.concat(extra)];
  rows.forEach(o => {
    const line = cfg.columns.map(c => {
      let v = c.render ? c.render(o) : o[c.key];
      v = String(v == null ? '' : v).replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
      return v;
    });
    if (cfg.needsResolver) {
      line.push(o.numerator || '', o.denominator || '',
                o.numeratorDescription || '', o.denominatorDescription || '');
    }
    aoa.push(line);
  });
  return aoa;
}

function sheetFromAOA(aoa) {
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!cols'] = aoa[0].map((_, i) => {
    const w = Math.min(60, Math.max(12, ...aoa.slice(0, 200).map(r => String(r[i] || '').length)));
    return { wch: w };
  });
  return ws;
}

async function exportMenu(menuKey, { search, themeVal, themeName, scopeAll }) {
  const cfg = MENUS[menuKey];
  toast('Export en cours… récupération des données');
  if (cfg.needsResolver) await ensureResolver();
  const { rows } = await fetchList(menuKey, {
    search: scopeAll ? '' : search,
    themeVal: scopeAll ? '' : themeVal,
    all: true,
  });
  const wb = XLSX.utils.book_new();
  const ws = sheetFromAOA(rowsToAOA(menuKey, rows));
  XLSX.utils.book_append_sheet(wb, ws, cfg.label.substring(0, 31));
  const scope = scopeAll ? 'complet' : (themeName ? slug(themeName) : 'filtre');
  const fname = 'dictionnaire_' + menuKey + '_' + scope + '_' + today() + '.xlsx';
  XLSX.writeFile(wb, fname);
  toast('Exporté : ' + fname + ' (' + rows.length + ' lignes)');
}

async function exportAllDictionaries() {
  toast('Export global : récupération des 5 dictionnaires…', 6000);
  await ensureResolver();
  const wb = XLSX.utils.book_new();
  for (const key of Object.keys(MENUS)) {
    const { rows } = await fetchList(key, { all: true });
    XLSX.utils.book_append_sheet(wb, sheetFromAOA(rowsToAOA(key, rows)), MENUS[key].label.substring(0, 31));
  }
  const fname = 'dictionnaire_metadonnees_complet_' + today() + '.xlsx';
  XLSX.writeFile(wb, fname);
  toast('Classeur complet exporté : ' + fname);
}

/* --- Export Word (gabarit rapport HISPCI) --- */
const plainVal = (col, obj) => {
  let v = col.render ? col.render(obj) : obj[col.key];
  v = String(v == null ? '' : v);
  if (v.indexOf('<') > -1) {
    // HTML (badges) -> segments de texte joints par « · »
    v = v.replace(/<[^>]+>/g, '\u0000')
         .split('\u0000').map(s => s.trim()).filter(Boolean).join(' · ');
  }
  return v.replace(/\s+/g, ' ').trim() || '—';
};

const INDICATOR_LEGEND = [
  '"Nom" : un élément de données (les crochets [ ] indiquent la désagrégation)',
  '"Programme → élément" : donnée issue d\'un programme (event / tracker)',
  '"IP: …" : un program indicator ; «const: …» : une constante DHIS2',
  '«effectif groupe UO: …» : comptage d\'un groupe d\'unités d\'organisation',
  '«jours de la période» : le jeton [days]',
];

async function exportMenuWord(menuKey, { search, themeVal, themeName, scopeAll }) {
  const cfg = MENUS[menuKey];
  toast('Export Word en cours… récupération des données');
  if (cfg.needsResolver) await ensureResolver();
  const { rows } = await fetchList(menuKey, {
    search: scopeAll ? '' : search,
    themeVal: scopeAll ? '' : themeVal,
    all: true,
  });
  if (rows.length > 1500) toast('⚠ ' + rows.length + ' fiches : la génération peut prendre un moment…', 5000);

  // Table de synthèse : 4 premières colonnes + UID
  const synthCols = cfg.columns.filter(c => c.key !== 'lastUpdated' && c.key !== 'description').slice(0, 4)
    .concat(cfg.columns.filter(c => c.key === 'id'));
  const seen = new Set();
  const uniqSynth = synthCols.filter(c => !seen.has(c.key) && seen.add(c.key));

  const fiches = rows.map(o => {
    const fields = cfg.columns.map(c => ({
      label: c.label,
      value: plainVal(c, o),
      bold: c.cls === 'formula',
    }));
    if (cfg.needsResolver) {
      if (o.numeratorDescription) fields.push({ label: 'Numérateur (libellé)', value: o.numeratorDescription });
      fields.push({ label: 'Numérateur (brut)', value: o.numerator || '—' });
      if (o.denominatorDescription) fields.push({ label: 'Dénominateur (libellé)', value: o.denominatorDescription });
      fields.push({ label: 'Dénominateur (brut)', value: o.denominator || '—' });
    }
    return { title: o.name || '(sans nom)', fields };
  });

  const scopeLabel = scopeAll ? 'dictionnaire complet'
    : (themeName && themeVal ? 'thématique « ' + themeName + ' »' : (search ? 'recherche « ' + search + ' »' : 'dictionnaire complet'));
  const fname = 'dictionnaire_' + menuKey + '_' + (scopeAll ? 'complet' : (themeName && themeVal ? slug(themeName) : 'filtre')) + '_' + today() + '.docx';

  await WordExport.download({
    menuLabel: cfg.label,
    title: 'Dictionnaire des ' + cfg.label.toLowerCase(),
    subtitle: "Métadonnées de l'instance DHIS2",
    fileName: fname,
    instanceLabel: SYS.name,
    version: SYS.version,
    user: SYS.user,
    scopeLabel,
    synthesisHeader: uniqSynth.map(c => c.label),
    synthesisRows: rows.map(o => uniqSynth.map(c => plainVal(c, o))),
    fiches,
    legend: cfg.needsResolver ? INDICATOR_LEGEND : null,
  });
  toast('Exporté : ' + fname + ' (' + rows.length + ' fiches)');
}

const today = () => new Date().toISOString().substring(0, 10);
const slug = s => String(s).normalize('NFD').replace(/[\u0300-\u036f]/g, '')
  .replace(/[^a-zA-Z0-9]+/g, '_').substring(0, 40);

/* --------------------------------------------------------------------------
 * 6. Vues : liste d'un dictionnaire
 * ------------------------------------------------------------------------ */
const state = { view: 'dashboard', search: '', themeVal: '', themeName: '' };

async function renderListView(menuKey) {
  const cfg = MENUS[menuKey];
  const view = $('#view');
  view.innerHTML = '';
  $('#view-title').textContent = 'Dictionnaire · ' + cfg.label;
  $('#topbar-actions').innerHTML = '';

  /* --- toolbar --- */
  const tb = el('div', { class: 'toolbar' });
  const input = el('input', { type: 'text', placeholder: 'Rechercher (nom, code, UID)…', value: state.search });
  tb.appendChild(input);

  const select = el('select');
  select.appendChild(el('option', { value: '' }, '— Toutes les thématiques (' + cfg.theme.label + ') —'));
  tb.appendChild(select);

  const btnXlsAll   = el('button', { class: 'btn secondary', title: 'Excel : dictionnaire complet' }, '⬇ Excel (complet)');
  const btnDocAll   = el('button', { class: 'btn', title: 'Word HISPCI : dictionnaire complet' }, '⬇ Word (complet)');
  tb.appendChild(el('div', { class: 'spacer' }));
  tb.appendChild(btnXlsAll);
  tb.appendChild(btnDocAll);
  view.appendChild(tb);

  const hint = el('div', { class: 'hint', style: 'margin:-6px 0 10px 2px' },
    'Vue par défaut : les <b>' + PAGE_SIZE + ' dernières métadonnées</b> (tri « dernière mise à jour »).');
  view.appendChild(hint);

  const tableWrap = el('div', { class: 'table-wrap' });
  view.appendChild(tableWrap);

  /* --- alimentation du sélecteur thématique --- */
  if (cfg.theme.resource) {
    apiGet(cfg.theme.resource + '.json', { fields: 'id,name', paging: 'false', order: 'name:asc' })
      .then(d => (d[cfg.theme.resource] || []).forEach(g => {
        const o = el('option', { value: g.id }, esc(g.name));
        if (g.id === state.themeVal) o.selected = true;
        select.appendChild(o);
      }))
      .catch(() => {});
  } else if (cfg.theme.options) {
    cfg.theme.options.forEach(g => {
      const o = el('option', { value: g.id }, esc(g.name));
      if (g.id === state.themeVal) o.selected = true;
      select.appendChild(o);
    });
  }

  /* --- chargement + rendu du tableau --- */
  async function refresh() {
    tableWrap.innerHTML = '<div class="loader">Chargement</div>';
    try {
      if (cfg.needsResolver) await ensureResolver();
      const { rows, pager } = await fetchList(menuKey, { search: state.search, themeVal: state.themeVal });
      if (!rows.length) { tableWrap.innerHTML = '<div class="empty">Aucune métadonnée trouvée.</div>'; return; }
      let html = '<table><thead><tr>';
      cfg.columns.forEach(c => { html += '<th>' + esc(c.label) + '</th>'; });
      html += '</tr></thead><tbody>';
      rows.forEach(o => {
        html += '<tr>';
        cfg.columns.forEach(c => {
          let cell;
          if (c.render) {
            const raw = c.render(o);
            // seules les colonnes "badges" produisent du HTML (contrôlé) ;
            // tout le reste (formules résolues incluses) est échappé.
            cell = c.html ? raw : esc(String(raw == null ? '—' : raw));
          } else {
            cell = esc(String(o[c.key] == null ? '—' : o[c.key]));
          }
          html += '<td class="' + (c.cls || '') + '">' + (cell || '—') + '</td>';
        });
        html += '</tr>';
      });
      html += '</tbody></table>';
      tableWrap.innerHTML = html;
      const total = pager ? pager.total : rows.length;
      hint.innerHTML = 'Affichage de <b>' + rows.length + '</b> métadonnées sur <b>' + fmtNum(total) +
        '</b> au total — les ' + PAGE_SIZE + ' plus récentes (tri « dernière mise à jour »).';
    } catch (e) {
      tableWrap.innerHTML = '<div class="empty">Erreur : ' + esc(e.message) + '</div>';
    }
  }

  /* --- events --- */
  let debounce;
  input.addEventListener('input', () => {
    clearTimeout(debounce);
    debounce = setTimeout(() => { state.search = input.value.trim(); refresh(); }, 350);
  });
  select.addEventListener('change', () => {
    state.themeVal = select.value;
    state.themeName = select.selectedOptions[0] ? select.selectedOptions[0].textContent : '';
    refresh();
  });
  btnXlsAll.addEventListener('click', async () => {
    btnXlsAll.disabled = true;
    try { await exportMenu(menuKey, { scopeAll: true }); }
    catch (e) { toast('Erreur export : ' + e.message); }
    btnXlsAll.disabled = false;
  });
  btnDocAll.addEventListener('click', async () => {
    btnDocAll.disabled = true;
    try { await exportMenuWord(menuKey, { scopeAll: true }); }
    catch (e) { toast('Erreur export Word : ' + e.message); }
    btnDocAll.disabled = false;
  });

  refresh();
}

/* --------------------------------------------------------------------------
 * 7. Vue : tableau de bord dynamique
 * ------------------------------------------------------------------------ */
let charts = [];

async function renderDashboard() {
  const view = $('#view');
  $('#view-title').textContent = 'Tableau de bord des métadonnées';
  charts.forEach(c => c.destroy()); charts = [];

  $('#topbar-actions').innerHTML = '';
  const btnAll = el('button', { class: 'btn' }, '⬇ Exporter tout le dictionnaire (Excel, 5 feuilles)');
  btnAll.addEventListener('click', async () => {
    btnAll.disabled = true;
    try { await exportAllDictionaries(); } catch (e) { toast('Erreur : ' + e.message); }
    btnAll.disabled = false;
  });
  $('#topbar-actions').appendChild(btnAll);

  view.innerHTML = '<div class="cards" id="cards"></div>' +
    '<div class="charts">' +
    '  <div class="chart-box"><h3>Top 10 des groupes d\'indicateurs</h3><canvas id="ch-ind"></canvas></div>' +
    '  <div class="chart-box"><h3>Éléments de données par type de valeur</h3><canvas id="ch-de"></canvas></div>' +
    '  <div class="chart-box"><h3>Métadonnées mises à jour (30 derniers jours)</h3><canvas id="ch-upd"></canvas></div>' +
    '  <div class="chart-box"><h3>Répartition globale des métadonnées</h3><canvas id="ch-glob"></canvas></div>' +
    '</div>';

  const cards = $('#cards');
  const BRAND = ['#8B1A4A', '#C0395A', '#D96A85', '#E8A0B4', '#3D0A1A', '#A64D6E'];

  /* --- cartes compteurs (1 requête légère par type) --- */
  const totals = {};
  await Promise.all(Object.keys(MENUS).map(async key => {
    try {
      const d = await apiGet(MENUS[key].resource + '.json', { fields: 'id', pageSize: 1, totalPages: 'true' });
      totals[key] = d.pager ? d.pager.total : 0;
    } catch (e) { totals[key] = null; }
  }));
  Object.keys(MENUS).forEach(key => {
    const c = el('div', { class: 'card' });
    c.innerHTML = '<div class="num">' + (totals[key] == null ? '?' : fmtNum(totals[key])) + '</div>' +
                  '<div class="lbl">' + esc(MENUS[key].label) + '</div>';
    c.addEventListener('click', () => switchView(key));
    cards.appendChild(c);
  });

  /* --- graphique 1 : top 10 groupes d'indicateurs --- */
  try {
    const d = await apiGet('indicatorGroups.json', { fields: 'name,indicators~size~rename(n)', paging: 'false' });
    let rows = (d.indicatorGroups || []).map(g => ({ name: g.name, n: g.n != null ? g.n : (g.indicators || []).length }));
    rows = rows.sort((a, b) => b.n - a.n).slice(0, 10);
    charts.push(new Chart($('#ch-ind'), {
      type: 'bar',
      data: { labels: rows.map(r => r.name), datasets: [{ label: 'Indicateurs', data: rows.map(r => r.n), backgroundColor: '#8B1A4A' }] },
      options: { indexAxis: 'y', plugins: { legend: { display: false } }, responsive: true },
    }));
  } catch (e) { /* silencieux */ }

  /* --- graphique 2 : éléments de données par type de valeur --- */
  try {
    const d = await apiGet('dataElements.json', { fields: 'valueType', paging: 'false' });
    const counts = {};
    (d.dataElements || []).forEach(x => { counts[x.valueType] = (counts[x.valueType] || 0) + 1; });
    const labels = Object.keys(counts).sort((a, b) => counts[b] - counts[a]);
    charts.push(new Chart($('#ch-de'), {
      type: 'doughnut',
      data: { labels, datasets: [{ data: labels.map(l => counts[l]), backgroundColor: labels.map((_, i) => BRAND[i % BRAND.length]) }] },
      options: { plugins: { legend: { position: 'right' } } },
    }));
  } catch (e) { /* silencieux */ }

  /* --- graphique 3 : activité de mise à jour sur 30 jours --- */
  try {
    const since = new Date(Date.now() - 30 * 864e5).toISOString().substring(0, 10);
    const updCounts = {};
    await Promise.all(Object.keys(MENUS).map(async key => {
      const url = new URL(API + '/' + MENUS[key].resource + '.json', window.location.href);
      url.searchParams.set('fields', 'id');
      url.searchParams.set('pageSize', 1);
      url.searchParams.set('totalPages', 'true');
      url.searchParams.append('filter', 'lastUpdated:ge:' + since);
      const r = await fetch(url, { credentials: 'same-origin' });
      const d = await r.json();
      updCounts[key] = d.pager ? d.pager.total : 0;
    }));
    charts.push(new Chart($('#ch-upd'), {
      type: 'bar',
      data: {
        labels: Object.keys(MENUS).map(k => MENUS[k].label),
        datasets: [{ label: 'Mises à jour (30 j)', data: Object.keys(MENUS).map(k => updCounts[k]), backgroundColor: '#C0395A' }],
      },
      options: { plugins: { legend: { display: false } } },
    }));
  } catch (e) { /* silencieux */ }

  /* --- graphique 4 : répartition globale --- */
  const labs = Object.keys(MENUS).map(k => MENUS[k].label);
  charts.push(new Chart($('#ch-glob'), {
    type: 'pie',
    data: { labels: labs, datasets: [{ data: Object.keys(MENUS).map(k => totals[k] || 0), backgroundColor: labs.map((_, i) => BRAND[i % BRAND.length]) }] },
    options: { plugins: { legend: { position: 'right' } } },
  }));
}

/* --------------------------------------------------------------------------
 * 8. Navigation
 * ------------------------------------------------------------------------ */
function switchView(viewKey) {
  state.view = viewKey;
  state.search = '';
  state.themeVal = '';
  state.themeName = '';
  document.querySelectorAll('.menu-item').forEach(b =>
    b.classList.toggle('active', b.dataset.view === viewKey));
  if (viewKey === 'dashboard') { renderDashboard(); return; }
  if (!MENUS[viewKey]) {
    $('#view').innerHTML = '<div class="empty">Vue inconnue : ' + esc(viewKey) +
      '. Si le module vient d\'être mis à jour, videz le cache du navigateur (Ctrl+Maj+R).</div>';
    return;
  }
  renderListView(viewKey);
}

document.querySelectorAll('.menu-item').forEach(b =>
  b.addEventListener('click', () => switchView(b.dataset.view)));

/* --------------------------------------------------------------------------
 * 9. Démarrage : info instance + vue par défaut
 * ------------------------------------------------------------------------ */
/* --------------------------------------------------------------------------
 * 9bis. Bande de navigation DHIS2 (retour + menu applications)
 * ------------------------------------------------------------------------ */
function initDhis2Band() {
  const root = API.replace(/\/api\/?$/, '/');   // racine de l'instance
  $('#back-dhis2').href = root;
  $('#dhis2-home').href = root;

  const btn = $('#apps-btn');
  const menu = $('#apps-menu');

  btn.addEventListener('click', async (ev) => {
    ev.stopPropagation();
    if (!menu.classList.contains('hidden')) { menu.classList.add('hidden'); return; }
    if (!menu.dataset.loaded) {
      menu.innerHTML = '<div class="apps-title">Chargement…</div>';
      try {
        // Endpoint utilisé par la header bar officielle DHIS2 (2.35+)
        const d = await apiGet('apps/menu');
        const modules = d.modules || [];
        if (!modules.length) throw new Error('vide');
        menu.innerHTML = '<div class="apps-title">Applications</div>' +
          modules.map(mo => {
            let href = mo.defaultAction || '#';
            if (href && !/^https?:\/\//.test(href)) href = root + href.replace(/^\//, '');
            return '<a href="' + esc(href) + '">' + esc(mo.displayName || mo.name) + '</a>';
          }).join('');
        menu.dataset.loaded = '1';
      } catch (e) {
        // repli : lien accueil uniquement (endpoint absent sur cette version)
        menu.innerHTML = '<div class="apps-title">Applications</div>' +
          '<a href="' + esc(root) + '">Accueil DHIS2</a>';
        menu.dataset.loaded = '1';
      }
    }
    menu.classList.remove('hidden');
  });
  document.addEventListener('click', () => menu.classList.add('hidden'));
}

const SYS = { name: 'DHIS2', version: '?', user: '—' };

(async function init() {
  initDhis2Band();
  try {
    const info = await apiGet('system/info.json');
    const me = await apiGet('me.json', { fields: 'name' });
    SYS.name = info.systemName || 'DHIS2';
    SYS.version = info.version || '?';
    SYS.user = me.name || '—';
    $('#instance-info').textContent = SYS.name + ' · v' + SYS.version + ' · ' + SYS.user;
  } catch (e) {
    $('#instance-info').textContent = 'API non joignable (' + e.message + ')';
  }
  renderDashboard();
})();
