// fretes.js v1.8.169 — novembro aceita o piso novo e, se a cobrança ainda for a antiga, o piso anterior
const FRETES_JS_VERSION = '1.8.169';
/**
 * Bump when a stored quinzenal pack needs a one-time repair on load (persisted as pack.cleanup.version).
 * v2: period of every stored file re-derived from its own Dt CTE / Data coleta (backup slot per version first).
 */
const QZ_PACK_CLEANUP_VERSION = 2;
/** Pre-repair copy of the quinzenal pack (written once per company, never overwritten). */
const QZ_PACK_BACKUP_SLOT = 'fretes_quinzenal_backup_v1';
/** Copy of the stored pack before this version's one-time repair (`fretes_quinzenal_backup_pre_v1.8.1xx`). */
const QZ_PACK_VERSION_BACKUP_SLOT = `fretes_quinzenal_backup_pre_v${FRETES_JS_VERSION}`;
/**
 * A file is a full-month report (split by date into 1ªQ + 2ªQ) when the smaller half of its month holds at least
 * this share of the dated lines. Real quinzenais: late CT-e ≤ 23% (DFB 1ªQ Fev/2026: 65 of 279 dated 18–21 Feb).
 */
const QZ_PERIOD_SPLIT_SHARE = 0.35;
/** Unilog report operator → company whose Fretes pack owns it. */
const QZ_OPERATOR_COMPANY = { DELTA: 'DFB', QBRASIL: 'QB' };
const QZ_OPERATOR_LABEL = { DELTA: 'DELTA', QBRASIL: 'Q-BRASIL' };
/** Unilog ops started ~10 Nov 2025 — coverage table ignores months before this (YYYY-MM). */
const FRETES_OPS_START_MES = '2025-11';
/**
 * Bump when ZFACT valorNF/dtEmissao column semantics change.
 * v9: on restore, FORCE AP from stored docVal + scrub shared/repeating ghost faces (no AP);
 *     auto-persist corrected map (no manual Processar). Multi-CT-e: identical pago rows → take once.
 *     Also zero lineSum on scrub so pick/×N deflate cannot resurrect ghosts.
 * v8: FORCE valorNF = Val.total incl.imp. once/NF (never lose to modest lineSum gap, e.g. 449796 vs 442314).
 * v7: cloud maps may still hold SUM(face)×lines (NF 99977≈11.2M) — sanitize on load; user must Processar ZFACT.
 * (Do NOT auto-reparse multi-MB Excel on open — Chrome OOM.)
 */
const SAP_NF_MAP_PARSER_VERSION = 9;

/** Max JSON bytes before base64 (~6 MB raw → ~8 MB b64 in Supabase text column). */
const QZ_PERSIST_MAX_JSON_BYTES = 6 * 1024 * 1024;

const sb = db;

const $ = id => document.getElementById('fte-' + id);

let fteInited = false;
let sapNfMap = {};
/** Provenance of merged ZFACT loads (persisted with sap map pack). */
let sapMapSourceFiles = [];
/** Company whose cloud SAP map is already merged into sapNfMap — persist must not write before this. */
let _sapMapCloudMergedCo = null;
/** Cloud chunk state at last load/persist: { co, hashes:{chunk:hash}, keys:{chunk:Set}, manifestUpdatedAt, legacyUploadedAt }. */
let _sapChunkState = null;
let lastCtePack = null;

let currentNFs = [];
let currentSummary = null;
let activeSubPanel = null;
let currentUploadId = null;
let isSaving = false;
let tableSort = { col: 'diff', dir: -1 };
let subTableSort = { col: 'diff', dir: -1 };
let monthSort = { col: 'mesRef', dir: 1 };
let selectedMonth = '';
let monthlyRows = [];
let fteYearFilter = '';
let _fteSkipAutosave = false;
let _fteLoadedCompany = null;
let activeCteSub = 'resumo';
let fteCteFileName = '';
let fteCteBuffer = null;
let fteSapFileName = '';
let fteSapBuffer = null;
let fteSapMapNeedsReprocess = false;
let fteQzPendingFiles = [];
let quinzenalPack = null;
let _fteLoadSavedPromise = null;
let qzExpandedMonths = new Set();
/** 'conciliacao' | 'quinzenal' | null — drives Análise CT-e source + CT-e vs QZ confronto behaviour */
let cteAnalysisSource = null;

function hasConciliacaoCte() {
  return cteAnalysisSource === 'conciliacao' && currentNFs.length > 0;
}

function hasCteAnalysisData() {
  return currentNFs.length > 0;
}

/** Yield to the browser so menus stay responsive during heavy Fretes restore. */
function fteYield(label) {
  if (label) {
    try { fteSetProcessing(true, label); } catch (_) {}
  }
  return new Promise(resolve => {
    try {
      requestAnimationFrame(() => setTimeout(resolve, 0));
    } catch (_) {
      setTimeout(resolve, 0);
    }
  });
}

function fteMarkCompanyLoaded() {
  _fteLoadedCompany = fteCompany();
}

/** QZ pack and/or Análise CT-e rows — Resumo/Análise need this; SAP map alone is not enough. */
function fteHasAnalysisData() {
  return !!(quinzenalPack?.files?.length || currentNFs.length);
}

function fteCompany() {
  return typeof company !== 'undefined' ? company : 'DFB';
}

/** Q-BRASIL não tem B2C e pode não ter vendas nas duas quinzenas — o mês conta por inteiro. */
function fteIsQbrasil() {
  return fteCompany() === 'QB';
}

/** Lista fechada com a Unilog (CT-e já aceites, crédito de devoluções, desconto SAP, transferências 4555…). É da DFB. */
function fteAjustesDfb() {
  return fteCompany() === 'DFB';
}

/** Wait until Supabase probe finished (avoid silent empty restore while still "conectando…"). */
function fteDbLooksReady() {
  if (typeof window.isDbReady === 'function') return !!window.isDbReady();
  try { if (document.documentElement.dataset.dbOk === '1') return true; } catch (_) {}
  const dot = document.getElementById('dbDot');
  if (dot?.classList.contains('ok')) return true;
  const lbl = (document.getElementById('dbLbl')?.textContent || '').trim();
  if (/^offline$/i.test(lbl)) return false;
  if (/Supabase OK/i.test(lbl) || /^OK\b/i.test(lbl) || /OK\s*·\s*proxy/i.test(lbl)) return true;
  return false;
}
async function fteWaitForDb(maxMs = 8000) {
  if (typeof window.waitForDb === 'function') return window.waitForDb(maxMs);
  const start = Date.now();
  while (Date.now() - start < maxMs) {
    if (fteDbLooksReady()) return true;
    if (typeof window.isDbOffline === 'function' ? window.isDbOffline() : /^offline$/i.test((document.getElementById('dbLbl')?.textContent || '').trim())) {
      return false;
    }
    await fteYield();
  }
  return fteDbLooksReady();
}

/** Show loading inside the visible analysis empty panel (Carregamento spinner is hidden when tab≠carregamento). */
function fteShowAnalysisLoading(tab, label) {
  const msg = label || 'A carregar Fretes da cloud…';
  const html = `<div class="empty-i"><span class="spin" style="width:22px;height:22px;border-width:3px"></span></div><div><strong>${msg}</strong></div><div style="font-size:11px;margin-top:8px">Quinzenais + mapa SAP — não é preciso voltar a carregar os Excels.</div>`;
  const map = {
    'analise-cte': 'cteEmpty',
    'analise-b2c': 'b2cEmpty',
    'cte-vs-qz': 'b2bEmpty',
    'resumo-total': 'resumoEmpty',
    'ctrl-nf': 'nfUniEmpty'
  };
  const emptyId = map[tab];
  if (!emptyId) return;
  const empty = $(emptyId);
  const contentMap = {
    cteEmpty: 'cteContent',
    b2cEmpty: 'b2cContent',
    b2bEmpty: 'b2bContent',
    resumoEmpty: 'resumoContent',
    nfUniEmpty: 'nfUniContent'
  };
  const content = $(contentMap[emptyId]);
  if (empty) {
    empty.style.display = 'block';
    empty.innerHTML = html;
  }
  if (content) content.style.display = 'none';
}

function fteCteSlot() {
  return typeof EXCEL_SLOTS !== 'undefined' ? EXCEL_SLOTS.FRETES_CTE : 'fretes_cte';
}

function fteSapSlot() {
  return typeof EXCEL_SLOTS !== 'undefined' ? EXCEL_SLOTS.FRETES_SAP_NF : 'fretes_sap_nf';
}

/**
 * Legacy single-row accumulated SAP NF map (≤ v1.8.110). Read once to migrate (and to fold in
 * writes from old open tabs); never written by v1.8.111+.
 */
function fteSapMapSlot() {
  return typeof EXCEL_SLOTS !== 'undefined' ? EXCEL_SLOTS.FRETES_SAP_MAP : 'fretes_sap_map';
}

/** Accumulated SAP NF map v2: one row per emission month (`fretes_sap_map_m_YYYY-MM` / `_nodate`) + index row. */
const SAP_MAP_FORMAT = 2;
const SAP_MAP_CHUNK_PREFIX = 'fretes_sap_map_m_';

function fteSapMapIdxSlot() {
  return 'fretes_sap_map_idx';
}

function fteSapMapChunkSlot(chunk) {
  return SAP_MAP_CHUNK_PREFIX + chunk;
}

function fteQuinzenalSlot() {
  return typeof EXCEL_SLOTS !== 'undefined' ? EXCEL_SLOTS.FRETES_QUINZENAL : 'fretes_quinzenal';
}

function setCteZoneLoaded(name) {
  const fn = $('cteFn');
  const zone = $('cteZone');
  if (fn) fn.textContent = name ? '✓ ' + name : '';
  zone?.classList.toggle('loaded', !!name);
  checkFteBtn();
}

function setSapZoneLoaded(name) {
  const fn = $('sapFn');
  const zone = $('sapZone');
  if (name) fteSapFileName = name;
  if (fn) fn.textContent = name ? '✓ ' + name : '';
  zone?.classList.toggle('loaded', !!name);
  invalidateZfactMonthsCache();
  checkFteBtn();
}

function fteSetProcessing(active, label) {
  const spin = $('procSpin');
  const btn = $('procBtn');
  const loadBtn = $('loadLastBtn');
  const note = $('procNote');
  if (spin) {
    spin.hidden = !active;
    spin.style.display = active ? 'inline-flex' : 'none';
  }
  if (note) {
    if (active && label) {
      note.textContent = label;
      note.hidden = false;
      note.style.display = 'inline';
    } else {
      note.textContent = '';
      note.hidden = true;
      note.style.display = 'none';
    }
  }
  if (btn) btn.disabled = active || !(fteCteBuffer || fteSapBuffer || fteQzPendingFiles.length || quinzenalPack?.files?.length);
  if (loadBtn) loadBtn.disabled = !!active;
}

function checkFteBtn() {
  const btn = $('procBtn');
  if (btn) btn.disabled = !(fteCteBuffer || fteSapBuffer || fteQzPendingFiles.length || quinzenalPack?.files?.length);
}

const FTE_TAB_IDS = ['carregamento', 'analise-cte', 'analise-b2c', 'cte-vs-qz', 'resumo-total', 'ctrl-nf'];

const FTE_ANALYSIS_TABS = new Set(['analise-cte', 'analise-b2c', 'cte-vs-qz', 'resumo-total', 'ctrl-nf']);

function fteRenderActiveTab(tab) {
  if (tab === 'analise-cte') renderCteSubPanels();
  else if (tab === 'analise-b2c') renderB2cAnalysisTab();
  else if (tab === 'cte-vs-qz') renderB2bCompareTab();
  else if (tab === 'resumo-total') renderResumoTotal();
  else if (tab === 'ctrl-nf') renderCtrlNfTab();
}

function syncFteQbChrome() {
  const qb = fteIsQbrasil();
  document.querySelectorAll('.fte-tab[data-tab="analise-b2c"]').forEach(el => {
    el.style.display = qb ? 'none' : '';
  });
  const qzTitle = document.querySelector('#fte-tab-carregamento .sl');
  if (qzTitle) qzTitle.textContent = qb
    ? 'Relatórios quinzenais Unilog (B2B)'
    : 'Relatórios quinzenais Unilog (B2B + B2C)';
}

function switchFteTab(tab) {
  if (fteIsQbrasil() && tab === 'analise-b2c') tab = 'resumo-total';
  syncFteQbChrome();
  document.querySelectorAll('.fte-tab').forEach(x => {
    x.classList.toggle('active', x.dataset.tab === tab);
  });
  FTE_TAB_IDS.forEach(id => {
    const el = $('tab-' + id);
    if (el) el.style.display = id === tab ? 'block' : 'none';
  });
  // Analysis tabs need cloud data — lazy restore (never on Carregamento alone).
  if (FTE_ANALYSIS_TABS.has(tab) && typeof fteNeedsCloudReload === 'function' && fteNeedsCloudReload()) {
    fteSetProcessing(true, 'A carregar Fretes…');
    fteShowAnalysisLoading(tab, 'A carregar Fretes da cloud…');
    const paintThenLoad = () => {
      loadSavedFretesFiles(true).then(() => {
        fteRenderActiveTab(tab);
        // SAP map alone is not enough for Resumo/Análise — surface failure even if ok===true.
        if (!fteHasAnalysisData()) {
          fteToastError('Quinzenais não restaurados da cloud — usa «Carregar último guardado» em Carregamento.');
        }
      }).catch(e => {
        console.warn('[fretes] lazy tab load', e);
        fteToastError('Erro ao carregar Fretes: ' + (e?.message || e));
      })
        .finally(() => { try { fteSetProcessing(false); } catch (_) {} });
    };
    try { requestAnimationFrame(() => setTimeout(paintThenLoad, 0)); }
    catch (_) { setTimeout(paintThenLoad, 0); }
    return;
  }
  fteRenderActiveTab(tab);
}

function switchCteSub(sub) {
  activeCteSub = sub || 'resumo';
  document.querySelectorAll('.fte-cte-subtabs .qz-subtab').forEach(x => {
    x.classList.toggle('active', x.dataset.cteSub === activeCteSub);
  });
  renderCteSubPanels();
  if (activeCteSub === 'mensal') renderMonthlyTable();
}

function renderCteSubPanels() {
  syncCteNfSearchInputs($('searchNF'));
  const hasData = currentNFs.length > 0;
  const empty = $('cteEmpty');
  const content = $('cteContent');
  if (empty) {
    empty.style.display = hasData ? 'none' : 'block';
    if (!hasData) {
      empty.innerHTML = '<div class="empty-i">📊</div><div>Carrega <strong>quinzenais B2B</strong> + <strong>ZFACT</strong> na aba <strong>Carregamento de dados</strong></div>';
    }
  }
  if (content) content.style.display = hasData ? 'block' : 'none';
  if (!hasData) return;
  ['resumo', 'detalhe', 'anomalias', 'errosret', 'mensal', 'qzdup', 'overcharge', 'devexp', 'unilog'].forEach(sub => {
    const el = $('cte-sub-' + sub);
    if (el) el.style.display = activeCteSub === sub ? 'block' : 'none';
  });
  updateQzDupTabCount();
  updateOverchargeTabCount();
  updateDevExpTabCount();
  updateUnilogClaimTabCount();
  updateErrosRetiradosTabCount();
  if (activeCteSub === 'resumo') {
    renderSubPanels();
    renderDevDeltaCteBox();
  }
  if (activeCteSub === 'detalhe') renderTable();
  if (activeCteSub === 'devexp') renderDevExplainPanel();
  if (activeCteSub === 'mensal') renderMonthlyTable();
  if (activeCteSub === 'qzdup') renderQzDupPanel();
  if (activeCteSub === 'overcharge') renderOverchargePanel();
  if (activeCteSub === 'unilog') renderUnilogClaimPanel();
  if (activeCteSub === 'anomalias') renderAnomaliesPanel();
  if (activeCteSub === 'errosret') renderErrosRetiradosPanel();
}

async function applyFretesFileLabelsFromMeta() {
  // Metadata only — never select file_data (QZ packs are multi-MB and freeze the UI).
  const fetchMeta = typeof fetchExcelFileMeta === 'function' ? fetchExcelFileMeta : fetchExcelFiles;
  if (typeof fetchMeta !== 'function') return;
  try {
    if (typeof syncCompanyDepotMap === 'function') syncCompanyDepotMap();
    const m = await fetchMeta([fteCteSlot(), fteSapSlot(), fteQuinzenalSlot()]);
    const cte = m[fteCteSlot()];
    const sap = m[fteSapSlot()];
    if (fteCteBuffer || cte?.file_name) setCteZoneLoaded(fteCteFileName || cte?.file_name || '');
    else setCteZoneLoaded('');
    if (fteSapBuffer || sap?.file_name) {
      if (!fteSapFileName && sap?.file_name) fteSapFileName = sap.file_name;
      setSapZoneLoaded(fteSapFileName || sap?.file_name || '');
    } else setSapZoneLoaded('');
    syncQzUploadZone();
    updateQzFileNote();
    updateFretesFileStatus(m);
    renderLoadCoverageSummary();
  } catch (e) { /* offline */ }
}

function quinzenalPackCounts(pack) {
  if (!pack?.files?.length) return null;
  return {
    total: pack.files.length,
    b2c: pack.files.filter(f => f.canal === 'B2C').length,
    b2b: pack.files.filter(f => f.canal === 'B2B').length
  };
}

function quinzenalExcelStatusPart(rec) {
  // NEVER parseQuinzenalPackFromRec here — that JSON.parse of multi-MB packs freezes menus.
  const counts = quinzenalPackCounts(quinzenalPack);
  const dt = typeof fmtExcelFileDate === 'function' ? fmtExcelFileDate(rec?.uploaded_at) : '';
  if (counts?.total) {
    const n = counts.total;
    return `Quinzenais: ${n} ficheiro${n !== 1 ? 's' : ''}${dt ? ' (' + dt + ')' : ''}`;
  }
  if (rec?.file_name) return `Quinzenais: ${rec.file_name}${dt ? ' (' + dt + ')' : ''}`;
  return '';
}

function parseQuinzenalPackFromRec(rec) {
  if (!rec?.file_data || typeof base64ToArrayBuffer !== 'function') return null;
  try {
    const b64 = rec.file_data;
    rec.file_data = null; // drop base64 ASAP — pack JSON stays in quinzenalPack
    const pack = JSON.parse(new TextDecoder().decode(base64ToArrayBuffer(b64)));
    if (pack?.fileBinaries) delete pack.fileBinaries; // never keep 38 xlsx binaries in RAM
    return pack;
  } catch (err) {
    console.error('[fretes] parse quinzenal pack', err);
    return null;
  }
}

function persistDateValue(v) {
  if (v == null || v === '') return null;
  const d = parseSapBrDate(v);
  if (d) return dateToYmd(d);
  if (typeof v === 'string' && /^\d{4}-\d{2}-\d{2}/.test(v.trim())) return v.trim().slice(0, 10);
  return v;
}

function slimB2bRowForPersist(r) {
  if (!r) return r;
  return {
    nf: r.nf, nfKey: r.nfKey, valorNF: r.valorNF, pago: r.pago, nCte: r.nCte,
    transportador: r.transportador, destinatario: r.destinatario,
    modalidade: r.modalidade || '', uf: r.uf || '',
    mesKey: r.mesKey, mesLabel: r.mesLabel,
    quinzenaKey: r.quinzenaKey, quinzenaLabel: r.quinzenaLabel, fileName: r.fileName,
    operator: r.operator || undefined,
    dtNF: persistDateValue(r.dtNF),
    dtNFQz: persistDateValue(r.dtNFQz || r.dtNF),
    temDevolucao: !!r.temDevolucao,
    ctes: Array.isArray(r.ctes) ? r.ctes.map(c => ({
      numCte: c.numCte, dtCte: persistDateValue(c.dtCte), pago: num(c.pago),
      devolucao: !!c.devolucao, tipoOp: c.tipoOp || '', peso: num(c.peso), uf: c.uf || ''
    })) : undefined
  };
}

function slimB2cRowForPersist(r) {
  if (!r) return r;
  return {
    nf: r.nf, pedido: r.pedido, dtColeta: persistDateValue(r.dtColeta) || r.dtColeta,
    dtNF: persistDateValue(r.dtNF) || r.dtNF,
    dtCte: persistDateValue(r.dtCte) || undefined,
    numCte: r.numCte, transportador: r.transportador, destinatario: r.destinatario,
    valorProdutos: r.valorProdutos, valorNF: r.valorNF, pago: r.pago, zona: r.zona,
    quinzenaKey: r.quinzenaKey, quinzenaLabel: r.quinzenaLabel, fileName: r.fileName,
    operator: r.operator || undefined,
    mesKey: r.mesKey, mesLabel: r.mesLabel
  };
}

function slimQuinzenalPackForPersist(pack) {
  if (!pack) return null;
  return {
    version: pack.version || 2,
    updatedAt: new Date().toISOString(),
    cleanup: pack.cleanup || undefined,
    files: pack.files || [],
    failedFiles: pack.failedFiles || [],
    b2bRows: (pack.b2bRows || []).map(slimB2bRowForPersist),
    b2cRows: (pack.b2cRows || []).map(slimB2cRowForPersist)
  };
}

function fmtByteSize(n) {
  if (!n || n < 1024) return (n || 0) + ' B';
  if (n < 1024 * 1024) return (n / 1024).toFixed(1) + ' KB';
  return (n / (1024 * 1024)).toFixed(2) + ' MB';
}

/**
 * Merge quinzenal packs — partial upload must NEVER wipe other months/files.
 * Unit of replace = fileName (one Excel = one quinzena report):
 * - Same fileName → replace that file's rows/meta (re-upload).
 * - Different fileName → keep both (1ªQ+2ªQ of same month accumulate; Fev–Ago stay).
 * - Same operator+canal+quinzenaKey → replace (renamed re-upload); DELTA never replaces Q-BRASIL.
 * - Export (LOGISTICA EXTERNA) and quinzenal report never replace each other: they coexist and
 *   pruneQzExportOverlaps drops the export's CT-e already in a quinzenal (same NF + Num. CTE).
 * Do NOT drop rows by NF across files — an NF in Jan must not erase Fev/other quinzenas.
 */
function qzFileReplaceKey(f) {
  const qk = f?.quinzenaKey || '';
  const canal = f?.canal || '';
  return qk && canal ? `${qzOperatorOf(f)}|${canal}|${qk}|${f?.format === 'export' ? 'export' : 'qz'}` : '';
}

/** Original Excel name — an export split per quinzena keeps it in sourceFileName. */
function qzSourceFileName(f) {
  return f?.sourceFileName || f?.fileName || '';
}

/** One half of a report split by date (month export or full-month quinzenal), not a renamed re-send. */
function qzIsSplitPart(f) {
  return !!(f?.periodSplit || (f?.format === 'export' && f.exportPeriod === 'mes' && f.sourceFileName && f.sourceFileName !== f.fileName));
}

/** Same report regardless of copy/revision suffix: "X rev01.xlsx" ≡ "X rev01 (3).xlsx" ≡ "X - Cópia.xlsx". */
function qzReportNameKey(name) {
  const s = String(name || '');
  return s ? stripQzNameSuffixes(s.replace(/\.xlsx?$/i, '')).normalize('NFC').toLowerCase() : '';
}

/** Dated lines of a stored file: B2B one per CT-e (Dt CTE, NF's Dt NF), B2C one per row (Data CT-e / coleta / NF). */
function qzStoredFileLines(f, rowsByFile) {
  const rows = rowsByFile.get(f.fileName) || [];
  if (f.canal !== 'B2B') return rows;
  return rows.flatMap(r => (r.ctes?.length
    ? r.ctes.map(c => ({ dtCte: c.dtCte, dtNF: r.dtNF, pago: c.pago }))
    : [{ dtNF: r.dtNF, pago: r.pago }]));
}

/**
 * Re-derive the period of every stored file from the dates of its own lines (idempotent). The file keeps its
 * rows and billed total; only mesKey / quinzenaKey (file + rows) move when the dates disagree with what it was
 * saved under. Stored full-month files are not split here — they get a warning to re-upload.
 */
function rederiveQzFilePeriods(pack) {
  const changed = [];
  const byFile = canalRows => {
    const m = new Map();
    (canalRows || []).forEach(r => {
      if (!m.has(r.fileName)) m.set(r.fileName, []);
      m.get(r.fileName).push(r);
    });
    return m;
  };
  const b2bByFile = byFile(pack?.b2bRows);
  const b2cByFile = byFile(pack?.b2cRows);
  (pack?.files || []).forEach(f => {
    const rowsByFile = f.canal === 'B2B' ? b2bByFile : b2cByFile;
    const splitPart = qzIsSplitPart(f);
    const per = qzPeriodFromLines(qzStoredFileLines(f, rowsByFile), f.canal, {
      monthOnly: f.format === 'export' && f.exportPeriod === 'mes' && !splitPart
    });
    if (!per) return;
    const namedPeriod = !!(f.nameQuinzenaKey || f.footerQuinzenaKey);
    const spanKeys = (!namedPeriod && !splitPart) ? qzSpanQuinzenaKeys(per) : [];
    if (spanKeys.length >= 2) {
      const splitChange = qzSplitStoredSpanFile(pack, f, spanKeys);
      if (splitChange) {
        changed.push(splitChange);
        console.log('[fretes] qz span months', f.fileName, '→', splitChange.toLabel);
      }
      return;
    }
    const qk = per.quinzenaKey;
    const out = { n: 0, v: 0, byKey: {} };
    Object.entries(per.by).forEach(([k, b]) => {
      if (k === qk) return;
      out.n += b.n;
      out.v += b.v;
      out.byKey[k] = b.n;
    });
    const warnings = (f.periodWarnings || []).filter(w => !/fora da quinzena|volta a carregar para dividir/.test(w));
    if (out.n) warnings.push(qzOutlierNote(out, f.canal, per.field));
    if (per.split && !splitPart) warnings.push(`Ficheiro com o mês inteiro (${per.field}) — volta a carregar para dividir em 1ªQ + 2ªQ`);
    f.periodSource = 'datas';
    f.periodField = per.field;
    f.foraQz = out.n ? { n: out.n, pago: out.v } : undefined;
    if (qk !== f.quinzenaKey) {
      const from = f.quinzenaKey || f.mesKey || '';
      const p = qzPeriodFields(qk);
      const patch = { mesKey: p.mesKey, mesLabel: p.mesLabel, quinzenaKey: qk, quinzenaLabel: p.quinzenaLabel };
      warnings.unshift(`Guardado como ${from ? qzKeyLabel(from) : 'sem quinzena'}, datas (${per.field}) indicam ${p.quinzenaLabel} — corrigido para ${p.quinzenaLabel}`);
      Object.assign(f, patch);
      (rowsByFile.get(f.fileName) || []).forEach(r => Object.assign(r, patch));
      changed.push({ fileName: f.fileName, canal: f.canal, from, to: qk, totalPago: num(f.totalPago) });
      console.log('[fretes] qz period by date', f.fileName, from, '→', qk, per.by);
    }
    f.periodWarnings = warnings.length ? warnings : undefined;
  });
  return changed;
}

/**
 * An export overlapping a quinzenal report is the same CT-e, not double billing: drop from export rows
 * every CT-e (operator + NF + Num. CTE) already in a quinzenal file or in an earlier export.
 * Quinzenal rows are never touched (their pago is scaled to the authoritative Resumo).
 */
function pruneQzExportOverlaps(pack) {
  const files = pack?.files || [];
  const exportNames = new Set(files.filter(f => f.format === 'export').map(f => f.fileName));
  if (!exportNames.size) return 0;
  const cteKey = (r, c) => {
    const k = qzCteNumKey(c);
    const nf = r.nfKey || normNFKey(r.nf);
    return k && nf ? `${qzOperatorOf(r)}|${nf}|${k}` : '';
  };
  const seen = new Set();
  (pack.b2bRows || []).forEach(r => {
    if (exportNames.has(r.fileName)) return;
    (r.ctes || []).forEach(c => { const k = cteKey(r, c); if (k) seen.add(k); });
  });
  const skipped = new Map();
  let removed = 0;
  pack.b2bRows = (pack.b2bRows || []).filter(r => {
    if (!exportNames.has(r.fileName) || !Array.isArray(r.ctes)) return true;
    const keep = [];
    r.ctes.forEach(c => {
      const k = cteKey(r, c);
      if (k && seen.has(k)) {
        const s = skipped.get(r.fileName) || { n: 0, pago: 0 };
        s.n++;
        s.pago += num(c.pago);
        skipped.set(r.fileName, s);
        removed++;
        return;
      }
      if (k) seen.add(k);
      keep.push(c);
    });
    if (keep.length === r.ctes.length) return true;
    r.ctes = keep;
    r.pago = keep.reduce((s, c) => s + num(c.pago), 0);
    r.nCte = keep.length;
    r.temDevolucao = keep.some(c => c.devolucao);
    return keep.length > 0;
  });
  files.forEach(f => {
    const s = skipped.get(f.fileName);
    if (!s) return;
    const rows = pack.b2bRows.filter(r => r.fileName === f.fileName);
    f.overlapSkippedCte = (f.overlapSkippedCte || 0) + s.n;
    f.overlapSkippedPago = (f.overlapSkippedPago || 0) + s.pago;
    f.nfCount = rows.length;
    f.totalCte = rows.reduce((t, r) => t + num(r.nCte), 0);
    f.totalPago = rows.reduce((t, r) => t + num(r.pago), 0);
  });
  if (removed) console.log('[fretes] qz export overlap', removed, 'CT-e já em quinzenais — contados 1×', [...skipped.entries()]);
  return removed;
}

function mergeQuinzenalPacks(prev, next) {
  if (!prev?.files?.length) return next;
  if (!next?.files?.length) return prev;
  const replaceNames = new Set((next.files || []).map(f => qzReportNameKey(qzSourceFileName(f))).filter(Boolean));
  const replaceQzKeys = new Set((next.files || []).map(qzFileReplaceKey).filter(Boolean));
  const nextPeriodsByName = new Map();
  (next.files || []).forEach(f => {
    const k = qzReportNameKey(qzSourceFileName(f));
    if (!k) return;
    if (!nextPeriodsByName.has(k)) nextPeriodsByName.set(k, new Set());
    nextPeriodsByName.get(k).add(f.quinzenaKey || '');
  });
  const prevFileByName = new Map((prev.files || []).map(f => [f.fileName, f]));
  // Same name replaces only within the same period (a re-send named "1ªQ" whose dates say 2ªQ must not drop
  // the real 1ªQ), a stored copy without period, or another date-split part of the same report.
  const sameReport = f => {
    const periods = nextPeriodsByName.get(qzReportNameKey(qzSourceFileName(f)));
    if (!periods) return false;
    return !f.quinzenaKey || periods.has(f.quinzenaKey) || periods.has('') || qzIsSplitPart(f);
  };
  const fileReplaced = f => !!(replaceQzKeys.has(qzFileReplaceKey(f)) || sameReport(f));
  const keepPrevFile = f => !fileReplaced(f);
  // fileName links rows to their file: an incoming file named like a kept one of another period gets the period appended.
  const keptNames = new Set((prev.files || []).filter(keepPrevFile).map(f => f.fileName));
  (next.files || []).forEach(f => {
    if (!keptNames.has(f.fileName)) return;
    const old = f.fileName;
    const ext = (String(old).match(/\.xlsx?$/i) || ['.xlsx'])[0];
    f.sourceFileName = f.sourceFileName || old;
    f.fileName = `${String(old).replace(/\.xlsx?$/i, '')} [${f.quinzenaLabel || f.quinzenaKey || 'sem quinzena'}]${ext}`;
    [...(next.b2bRows || []), ...(next.b2cRows || [])].forEach(r => { if (r.fileName === old) r.fileName = f.fileName; });
    console.warn('[fretes] qz name clash with another period — renamed', old, '→', f.fileName);
  });
  const keepPrevRow = canal => r => {
    const fm = prevFileByName.get(r.fileName);
    return !fileReplaced({
      fileName: r.fileName,
      sourceFileName: fm?.sourceFileName,
      format: fm?.format,
      quinzenaKey: r.quinzenaKey || fm?.quinzenaKey,
      canal: fm?.canal || canal,
      operator: r.operator || fm?.operator
    });
  };
  const b2bRows = [
    ...(prev.b2bRows || []).filter(keepPrevRow('B2B')),
    ...(next.b2bRows || [])
  ];
  const b2cRows = [
    ...(prev.b2cRows || []).filter(keepPrevRow('B2C')),
    ...(next.b2cRows || [])
  ];
  const files = [
    ...(prev.files || []).filter(keepPrevFile),
    ...(next.files || [])
  ];
  const failKeys = new Set((next.failedFiles || []).map(f => f.fileName));
  const failedFiles = [
    ...(prev.failedFiles || []).filter(f => !failKeys.has(f.fileName) && !replaceNames.has(qzReportNameKey(f.fileName))),
    ...(next.failedFiles || [])
  ];
  const pack = {
    version: 2,
    updatedAt: new Date().toISOString(),
    cleanup: prev.cleanup || next.cleanup,
    files, failedFiles, b2bRows, b2cRows
  };
  pruneQzExportOverlaps(pack);
  pack.b2bCompare = buildB2BCompare(pack.b2bRows);
  pack.b2bMonthTotals = buildB2BMonthTotals(pack.b2bRows);
  pack.b2bQuinzenaTotals = buildB2BQuinzenaTotals(pack.b2bRows);
  pack.b2cMonthTotals = buildB2CMonthTotals(b2cRows);
  pack.b2cQuinzenaTotals = buildB2CQuinzenaTotals(b2cRows);
  pack.b2cRegionTotals = buildB2CRegionTotals(b2cRows);
  return pack;
}

function qzOperatorFromText(s) {
  const t = String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  if (/q[\s._-]?brasil/i.test(t)) return 'QBRASIL';
  if (/delta/i.test(t)) return 'DELTA';
  return '';
}

/** Operator of a file meta / row: explicit field, else file name, else DELTA (legacy DFB packs). */
function qzOperatorOf(x) {
  return x?.operator || qzOperatorFromText(x?.fileName) || 'DELTA';
}

function qzCompanyOperator(co) {
  return Object.keys(QZ_OPERATOR_COMPANY).find(op => QZ_OPERATOR_COMPANY[op] === co) || 'DELTA';
}

function qzOperatorCompany(op) {
  return QZ_OPERATOR_COMPANY[op] || 'DFB';
}

/** Name without operator token → look at the first rows of each sheet (Q-BRASIL wins over a "Delta" client name). */
function detectQzOperatorFromWorkbook(wb) {
  const texts = [];
  for (const name of wb?.SheetNames || []) {
    const ws = wb.Sheets[name];
    if (!ws?.['!ref']) continue;
    const rg = XLSX.utils.decode_range(ws['!ref']);
    rg.e.r = Math.min(rg.e.r, rg.s.r + 14);
    const raw = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, range: rg });
    raw.forEach(row => { if (Array.isArray(row)) texts.push(row.filter(c => c != null).join(' ')); });
  }
  const all = texts.join(' ');
  if (qzOperatorFromText(all) === 'QBRASIL') return 'QBRASIL';
  return /delta/i.test(all) ? 'DELTA' : '';
}

function qzCteNumKey(c) {
  const n = c?.numCte;
  return n !== null && n !== undefined && String(n).trim() !== '' ? String(n).trim() : '';
}

/**
 * Pre-1.8.107 buildB2BCompare shared row.ctes with the pack and appended the NF's other-file CT-e
 * on every render. The row's own CT-e are the first nCte entries (their pago sums to row.pago).
 */
function repairQzB2bRowCtes(r) {
  const ctes = Array.isArray(r?.ctes) ? r.ctes : null;
  const n = Math.round(num(r?.nCte));
  if (!ctes || !(n > 0) || ctes.length <= n) return false;
  const target = num(r.pago);
  const eps = Math.max(0.05, Math.abs(target) * 0.0005);
  const prefixSum = ctes.slice(0, n).reduce((s, c) => s + num(c.pago), 0);
  const tailHasNums = ctes.slice(n).every(c => qzCteNumKey(c));
  let keep;
  if (tailHasNums && Math.abs(prefixSum - target) <= eps) {
    keep = ctes.slice(0, n);
  } else {
    const seen = new Set();
    keep = ctes.filter(c => {
      const k = qzCteNumKey(c);
      if (!k) return true;
      if (seen.has(k)) return false;
      seen.add(k);
      return true;
    });
    if (keep.length === ctes.length) return false;
  }
  r.ctes = keep.map(c => ({ ...c }));
  return true;
}

/** Idempotent in-RAM repair + operator annotation. */
function cleanQuinzenalPackRows(pack) {
  const stats = { fixedRows: 0, before: 0, after: 0 };
  if (!pack) return stats;
  const fileOp = new Map();
  (pack.files || []).forEach(f => {
    f.operator = qzOperatorOf(f);
    fileOp.set(f.fileName, f.operator);
  });
  (pack.b2bRows || []).forEach(r => {
    stats.before += r.ctes?.length || 0;
    if (repairQzB2bRowCtes(r)) stats.fixedRows++;
    stats.after += r.ctes?.length || 0;
    r.operator = r.operator || fileOp.get(r.fileName) || qzOperatorOf(r);
  });
  (pack.b2cRows || []).forEach(r => {
    r.operator = r.operator || fileOp.get(r.fileName) || qzOperatorOf(r);
  });
  pruneQzExportOverlaps(pack);
  stats.periodChanged = rederiveQzFilePeriods(pack);
  return stats;
}

/** Files/rows of operators other than ownOp, grouped by operator (pack not mutated). */
function splitQzPackForeignOperators(pack, ownOp) {
  const byOp = new Map();
  const part = op => {
    if (!byOp.has(op)) byOp.set(op, { version: 2, files: [], failedFiles: [], b2bRows: [], b2cRows: [] });
    return byOp.get(op);
  };
  (pack?.files || []).forEach(f => { const op = qzOperatorOf(f); if (op !== ownOp) part(op).files.push(f); });
  (pack?.b2bRows || []).forEach(r => { const op = qzOperatorOf(r); if (op !== ownOp) part(op).b2bRows.push(r); });
  (pack?.b2cRows || []).forEach(r => { const op = qzOperatorOf(r); if (op !== ownOp) part(op).b2cRows.push(r); });
  return byOp;
}

function removeQzPartFromPack(pack, part) {
  const names = new Set((part.files || []).map(f => f.fileName));
  const rowNames = new Set([...(part.b2bRows || []), ...(part.b2cRows || [])].map(r => r.fileName));
  pack.files = (pack.files || []).filter(f => !names.has(f.fileName));
  pack.b2bRows = (pack.b2bRows || []).filter(r => !rowNames.has(r.fileName) && !names.has(r.fileName));
  pack.b2cRows = (pack.b2cRows || []).filter(r => !rowNames.has(r.fileName) && !names.has(r.fileName));
}

async function fetchExcelRecForCompany(co, slot, withData) {
  const cols = withData ? 'slot,file_name,uploaded_at,file_data' : 'slot,file_name,uploaded_at';
  const { data, error } = await sb.from('logistica_excel_files').select(cols).eq('company', co).eq('slot', slot);
  if (error) throw error;
  return (data || [])[0] || null;
}

async function upsertExcelB64ForCompany(co, slot, fileName, b64) {
  const { error } = await sb.from('logistica_excel_files').upsert(
    { company: co, slot, file_name: fileName, uploaded_at: new Date().toISOString(), file_data: b64 },
    { onConflict: 'company,slot' }
  );
  if (error) throw error;
  const rec = await fetchExcelRecForCompany(co, slot, false);
  if (rec?.file_name !== fileName) throw new Error(`gravação não confirmada (${co}/${slot})`);
}

/** Keep the stored pack exactly as it was before the first repair — never overwritten afterwards. */
async function backupQuinzenalPackOnce(co, rawB64, rawName) {
  if (!rawB64) return false;
  const existing = await fetchExcelRecForCompany(co, QZ_PACK_BACKUP_SLOT, false);
  if (existing?.file_name) return true;
  const name = `backup_pre_v${FRETES_JS_VERSION}_${rawName || 'quinzenal.json'}`;
  await upsertExcelB64ForCompany(co, QZ_PACK_BACKUP_SLOT, name, rawB64);
  console.log('[fretes] quinzenal backup', co, QZ_PACK_BACKUP_SLOT, name, 'b64len', rawB64.length);
  return true;
}

/** Stored pack as it was before this version's one-time repair (slot per version, written once). */
async function backupQuinzenalPackForVersion(co, rawB64, rawName) {
  if (!rawB64) return false;
  const existing = await fetchExcelRecForCompany(co, QZ_PACK_VERSION_BACKUP_SLOT, false);
  if (existing?.file_name) return true;
  const name = `backup_pre_v${FRETES_JS_VERSION}_${rawName || 'quinzenal.json'}`;
  await upsertExcelB64ForCompany(co, QZ_PACK_VERSION_BACKUP_SLOT, name, rawB64);
  console.log('[fretes] quinzenal backup', co, QZ_PACK_VERSION_BACKUP_SLOT, name, 'b64len', rawB64.length);
  return true;
}

function qzPeriodChangedNote(changed) {
  return (changed || []).map(c => `${c.fileName}: ${c.from ? qzKeyLabel(c.from) : 'sem quinzena'} → ${c.toLabel || qzKeyLabel(c.to)}`).join(' · ');
}

/** Partir um ficheiro já guardado (sem quinzena no nome) cujas datas cobrem vários meses. */
function qzSplitStoredSpanFile(pack, f, keys) {
  const keySet = new Set(keys);
  const listName = f.canal === 'B2C' ? 'b2cRows' : 'b2bRows';
  const rows = (pack[listName] || []).filter(r => r.fileName === f.fileName);
  if (!rows.length) return null;
  const buckets = new Map(keys.map(k => [k, []]));
  const fallback = keys[0];
  const qkOf = (dtCte, dtNF) => {
    const d = parseSapBrDate(dtCte) || parseSapBrDate(dtNF);
    const qk = d ? qzKeyOfDate(d) : '';
    return keySet.has(qk) ? qk : fallback;
  };
  if (f.canal === 'B2B') {
    rows.forEach(r => {
      const groups = new Map();
      const ctes = Array.isArray(r.ctes) && r.ctes.length ? r.ctes : null;
      if (ctes) {
        ctes.forEach(c => {
          const qk = qkOf(c.dtCte, r.dtNF);
          if (!groups.has(qk)) groups.set(qk, []);
          groups.get(qk).push(c);
        });
      } else {
        groups.set(qkOf(null, r.dtNF), []);
      }
      groups.forEach((ctesPart, qk) => {
        const p = qzPeriodFields(qk);
        const pago = ctesPart.length ? ctesPart.reduce((s, c) => s + num(c.pago), 0) : num(r.pago);
        buckets.get(qk).push({
          ...r,
          ctes: ctesPart,
          pago,
          nCte: ctesPart.length || r.nCte || 1,
          temDevolucao: ctesPart.some(c => c.devolucao) || (!ctesPart.length && !!r.temDevolucao),
          fileName: qzSpanPartFileName(f.fileName, p),
          mesKey: p.mesKey,
          mesLabel: p.mesLabel,
          quinzenaKey: p.quinzenaKey,
          quinzenaLabel: p.quinzenaLabel
        });
      });
    });
  } else {
    rows.forEach(r => {
      const qk = qkOf(r.dtCte, r.dtColeta || r.dtNF);
      const p = qzPeriodFields(qk);
      buckets.get(qk).push({
        ...r,
        fileName: qzSpanPartFileName(f.fileName, p),
        mesKey: p.mesKey,
        mesLabel: p.mesLabel,
        quinzenaKey: p.quinzenaKey,
        quinzenaLabel: p.quinzenaLabel
      });
    });
  }
  const newFiles = [];
  const newRows = [];
  keys.forEach(qk => {
    const partRows = buckets.get(qk) || [];
    if (!partRows.length) return;
    const p = qzPeriodFields(qk);
    const pago = partRows.reduce((s, r) => s + num(r.pago), 0);
    newRows.push(...partRows);
    newFiles.push({
      ...f,
      fileName: qzSpanPartFileName(f.fileName, p),
      sourceFileName: f.sourceFileName || f.fileName,
      periodSplit: true,
      periodSource: 'datas',
      mesKey: p.mesKey,
      mesLabel: p.mesLabel,
      quinzenaKey: p.quinzenaKey,
      quinzenaLabel: p.quinzenaLabel,
      rowCount: partRows.length,
      nfCount: partRows.length,
      totalPago: pago,
      totalCte: partRows.reduce((s, r) => s + num(r.nCte), 0),
      resumoTotalFrete: null,
      resumoImpostos: null,
      resumoTotalComImpostos: pago,
      resumoTotalValorNF: partRows.reduce((s, r) => s + num(r.valorNF), 0),
      periodWarnings: [`Vários meses no mesmo ficheiro — cada cobrança ficou no seu mês (${p.quinzenaLabel})`],
      foraQz: undefined
    });
  });
  if (newFiles.length < 2) return null;
  pack[listName] = (pack[listName] || []).filter(r => r.fileName !== f.fileName).concat(newRows);
  pack.files = (pack.files || []).filter(x => x.fileName !== f.fileName).concat(newFiles);
  return {
    fileName: f.fileName,
    canal: f.canal,
    from: f.quinzenaKey || f.mesKey || '',
    to: keys[keys.length - 1],
    toLabel: keys.map(qzKeyLabel).join(' + '),
    totalPago: num(f.totalPago)
  };
}

function qzSpanPartFileName(fileName, p) {
  const ext = (String(fileName).match(/\.xlsx?$/i) || ['.xlsx'])[0];
  const stem = String(fileName).replace(/\.xlsx?$/i, '');
  return `${stem} (${p.quinzenaLabel || p.quinzenaKey})${ext}`;
}

function encodeQuinzenalPackB64(pack) {
  const json = JSON.stringify(slimQuinzenalPackForPersist(pack));
  const buf = new TextEncoder().encode(json).buffer;
  if (buf.byteLength > QZ_PERSIST_MAX_JSON_BYTES) {
    throw new Error(`pack demasiado grande (${fmtByteSize(buf.byteLength)})`);
  }
  return arrayBufferToBase64(buf);
}

/** Merge a quinzenal part into another company's cloud pack (merge-not-wipe; backup first). */
async function mergeQzPartIntoCompanyPack(targetCo, part) {
  const slot = fteQuinzenalSlot();
  const rec = await fetchExcelRecForCompany(targetCo, slot, true);
  let prev = null;
  if (rec?.file_data) {
    await backupQuinzenalPackOnce(targetCo, rec.file_data, rec.file_name);
    prev = JSON.parse(new TextDecoder().decode(base64ToArrayBuffer(rec.file_data)));
    if (prev?.fileBinaries) delete prev.fileBinaries;
    if (num(prev?.cleanup?.version) < QZ_PACK_CLEANUP_VERSION) await backupQuinzenalPackForVersion(targetCo, rec.file_data, rec.file_name);
    const st = cleanQuinzenalPackRows(prev);
    if (st.periodChanged?.length) {
      console.log('[fretes] quinzenal period by date', targetCo, st.periodChanged);
      prev.cleanup = { ...(prev.cleanup || {}), periodByDate: [...(prev.cleanup?.periodByDate || []), ...st.periodChanged] };
    }
  }
  const merged = prev?.files?.length ? mergeQuinzenalPacks(prev, part) : { ...part };
  merged.cleanup = { ...(prev?.cleanup || {}), version: QZ_PACK_CLEANUP_VERSION, at: new Date().toISOString() };
  const counts = quinzenalPackCounts(merged) || { total: 0, b2c: 0, b2b: 0 };
  const fileName = `quinzenal_${counts.total}_${counts.b2c}B2C_${counts.b2b}B2B.json`;
  await upsertExcelB64ForCompany(targetCo, slot, fileName, encodeQuinzenalPackB64(merged));
  console.log('[fretes] quinzenal merged into', targetCo, 'files', (part.files || []).map(f => f.fileName), '→', fileName);
  return { fileName, counts };
}

/**
 * One-time repair of a restored pack: trim CT-e copies, move other operators' files to their company,
 * persist once (pack.cleanup.version) after a backup of the original stored pack.
 */
/** B2B files whose Resumo was not read — pago still = Total Frete s/ impostos. */
function repairQzPackMissingTax(pack) {
  const factor = QZ_UNILOG_TAX_GROSSUP;
  const fixed = [];
  (pack.files || []).forEach(f => {
    if (f.canal !== 'B2B') return;
    if (num(f.resumoTotalComImpostos) > 0.01) return;
    if (num(f.taxFactor) > 1.02) return;
    const dados = num(f.totalPagoDados) > 0.01 ? num(f.totalPagoDados) : num(f.totalPago);
    if (!(dados > 0.01)) return;
    if (num(f.totalPago) > dados * 1.05) return;
    const names = new Set([f.fileName, f.sourceFileName].filter(Boolean));
    (pack.b2bRows || []).forEach(r => {
      if (!names.has(r.fileName)) return;
      r.pago = num(r.pago) * factor;
      (r.ctes || []).forEach(c => { c.pago = num(c.pago) * factor; });
      r.taxFactor = factor;
    });
    f.resumoTotalFrete = dados;
    f.resumoImpostos = dados * (factor - 1);
    f.resumoTotalComImpostos = dados * factor;
    f.totalPago = dados * factor;
    f.taxFactor = factor;
    f.taxDerived = true;
    f.taxRepaired = true;
    fixed.push(f.fileName);
  });
  return fixed;
}

async function migrateQuinzenalPackOnLoad(pack, rawB64, rawName) {
  if (!pack?.files?.length) return;
  const co = fteCompany();
  const ownOp = qzCompanyOperator(co);
  const stats = cleanQuinzenalPackRows(pack);
  const foreign = splitQzPackForeignOperators(pack, ownOp);
  const versionRepair = num(pack.cleanup?.version) < QZ_PACK_CLEANUP_VERSION;
  const periodChanged = stats.periodChanged || [];
  const taxFixed = repairQzPackMissingTax(pack);
  if (!versionRepair && !periodChanged.length && !foreign.size && !taxFixed.length) return;
  try {
    await backupQuinzenalPackOnce(co, rawB64, rawName);
    if (versionRepair || periodChanged.length) await backupQuinzenalPackForVersion(co, rawB64, rawName);
  } catch (err) {
    console.error('[fretes] quinzenal backup failed — repair kept in RAM only', co, err);
    return;
  }
  const moved = [];
  for (const [op, part] of foreign) {
    const target = qzOperatorCompany(op);
    if (target === co || !part.files.length) continue;
    try {
      await mergeQzPartIntoCompanyPack(target, part);
      removeQzPartFromPack(pack, part);
      moved.push({ operator: op, company: target, files: part.files.map(f => f.fileName) });
    } catch (err) {
      console.error('[fretes] move quinzenal files to', target, 'failed — kept in', co, err);
      fteToastError(`Não foi possível mover ${part.files.length} quinzenal(is) ${QZ_OPERATOR_LABEL[op] || op} para ${target}: ${err.message || err}`);
    }
  }
  pack.cleanup = {
    ...(pack.cleanup || {}),
    version: QZ_PACK_CLEANUP_VERSION,
    at: new Date().toISOString(),
    fixedRows: (pack.cleanup?.fixedRows || 0) + stats.fixedRows,
    removedCteCopies: (pack.cleanup?.removedCteCopies || 0) + (stats.before - stats.after),
    moved: [...(pack.cleanup?.moved || []), ...moved],
    periodByDate: [...(pack.cleanup?.periodByDate || []), ...periodChanged.map(c => ({ ...c, at: new Date().toISOString() }))],
    taxRepaired: [...(pack.cleanup?.taxRepaired || []), ...taxFixed]
  };
  const ok = await persistQuinzenalPack(pack, { silent: true });
  console.log('[fretes] quinzenal repair', co, 'persisted', ok, 'fixedRows', stats.fixedRows,
    'ctes', stats.before, '→', stats.after, 'moved', moved, 'periodByDate', periodChanged, 'tax', taxFixed);
  const parts = [];
  if (periodChanged.length) parts.push(`período corrigido pelas datas em ${periodChanged.length} ficheiro(s) (${qzPeriodChangedNote(periodChanged)})`);
  if (stats.fixedRows) parts.push(`${stats.before - stats.after} cópias de CT-e removidas em ${stats.fixedRows} NF`);
  moved.forEach(m => parts.push(`${m.files.length} quinzenal(is) ${QZ_OPERATOR_LABEL[m.operator] || m.operator} movidos para ${m.company}`));
  if (taxFixed.length) parts.push(`impostos 11,25% aplicados em ${taxFixed.length} quinzenal(is) sem Resumo`);
  if (parts.length && ok) fteToast('Quinzenais corrigidos e guardados: ' + parts.join(' · ') + ' (backup na cloud).');
}

/** Restore the pre-repair pack from the backup slot (manual recovery from the console). */
async function restoreQuinzenalBackup(co = fteCompany()) {
  const rec = await fetchExcelRecForCompany(co, QZ_PACK_BACKUP_SLOT, true);
  if (!rec?.file_data) throw new Error(`sem backup para ${co}`);
  const name = String(rec.file_name || '').replace(/^backup_pre_v[\d.]+_/, '') || 'quinzenal_restored.json';
  await upsertExcelB64ForCompany(co, fteQuinzenalSlot(), name, rec.file_data);
  if (co === fteCompany()) reloadFretesForCompany();
  return name;
}

/** Append quinzenal picks (multi-select / second picker) instead of replacing the buffer. */
function addQzPendingFiles(fileList) {
  const incoming = Array.from(fileList || []).filter(f => f && f.name);
  if (!incoming.length) return;
  const byName = new Map((fteQzPendingFiles || []).map(f => [f.name, f]));
  incoming.forEach(f => byName.set(f.name, f));
  fteQzPendingFiles = [...byName.values()];
  syncQzUploadZone();
}

function updateFretesFileStatus(meta) {
  const el = $('fileStatus');
  if (!el) return;
  const apply = (m) => {
    const cte = m?.[fteCteSlot()];
    const sap = m?.[fteSapSlot()];
    const parts = [];
    if (typeof excelStatusPart === 'function') {
      const c = excelStatusPart(cte, 'CT-e:');
      const s = excelStatusPart(sap, 'SAP:');
      if (c) parts.push(c);
      if (s) parts.push(s);
    } else {
      if (cte?.file_name) parts.push('CT-e: ' + cte.file_name);
      if (sap?.file_name) parts.push('SAP: ' + sap.file_name);
    }
    const qzPart = quinzenalExcelStatusPart(m?.[fteQuinzenalSlot()]);
    if (qzPart) parts.push(qzPart);
    if (parts.length) {
      el.textContent = parts.join(' · ');
      el.style.display = 'block';
    } else {
      el.textContent = '';
      el.style.display = 'none';
    }
  };
  if (meta) {
    apply(meta);
    return;
  }
  const fetchMeta = typeof fetchExcelFileMeta === 'function' ? fetchExcelFileMeta : fetchExcelFiles;
  if (typeof fetchMeta !== 'function') return;
  fetchMeta([fteCteSlot(), fteSapSlot(), fteQuinzenalSlot()]).then(apply).catch(() => {
    el.style.display = 'none';
  });
}

/** Cached ZFACT month keys derived from sapNfMap dtEmissao — invalidate on map change. */
let _zfactMonthsCache = null;

function invalidateZfactMonthsCache() {
  _zfactMonthsCache = null;
}

function mesKeyFromDtEmissao(dt) {
  if (!dt) return null;
  let d = dt;
  if (!(d instanceof Date)) {
    d = (typeof parseSapBrDate === 'function' ? parseSapBrDate(dt) : null)
      || (typeof dt === 'string' || typeof dt === 'number' ? new Date(dt) : null);
  }
  if (!d || isNaN(d.getTime())) return null;
  const k = monthKey(d);
  return k && k !== 'sem-data' ? k : null;
}

/** Short + full month tokens for ZFACT filenames ("jan a Agosto", "nov a dez"). */
const ZFACT_FILE_MES_TOKENS = {
  janeiro: 1, jan: 1, fevereiro: 2, fev: 2, marco: 3, março: 3, mar: 3,
  abril: 4, abr: 4, maio: 5, mai: 5, junho: 6, jun: 6, julho: 7, jul: 7,
  agosto: 8, ago: 8, setembro: 9, set: 9, outubro: 10, out: 10,
  novembro: 11, nov: 11, dezembro: 12, dez: 12
};

/**
 * Derive YYYY-MM keys from ZFACT filename ranges when map dates are incomplete.
 * Examples: "vendas zfact jan a Agosto.XLSX", "vendas zfact nov a dez.XLSX".
 */
function parseZfactFileNameMonths(name) {
  const set = new Set();
  const raw = String(name || '');
  if (!raw) return set;
  const norm = raw.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  const base = norm.replace(/\.xlsx?$/i, '');
  let ano = null;
  const ym = base.match(/(20\d{2})/);
  if (ym) ano = parseInt(ym[1], 10);
  const found = [];
  // Longer tokens first so "janeiro" wins over "jan"
  const tokens = Object.keys(ZFACT_FILE_MES_TOKENS).sort((a, b) => b.length - a.length);
  const usedSpans = [];
  tokens.forEach(tok => {
    const re = new RegExp(`(?:^|[^a-z])(${tok})(?:[^a-z]|$)`, 'i');
    const m = base.match(re);
    if (!m) return;
    const idx = m.index + m[0].indexOf(m[1]);
    if (usedSpans.some(([a, b]) => idx < b && idx + tok.length > a)) return;
    usedSpans.push([idx, idx + tok.length]);
    found.push({ mes: ZFACT_FILE_MES_TOKENS[tok], idx });
  });
  found.sort((a, b) => a.idx - b.idx);
  const months = [...new Set(found.map(f => f.mes))].sort((a, b) => a - b);
  if (!months.length) return set;
  const isRange = /\ba\b/.test(base) && months.length >= 1;
  if (!ano) {
    // nov/dez alone → ops start year 2025; jan–ago style → 2026
    ano = (months[0] >= 11 && months[months.length - 1] >= 11) ? 2025 : 2026;
  }
  if (isRange && months.length >= 1) {
    const lo = months[0];
    const hi = months[months.length - 1];
    if (hi >= lo) {
      for (let m = lo; m <= hi; m++) set.add(`${ano}-${String(m).padStart(2, '0')}`);
    } else {
      // e.g. nov a fev crossing year — uncommon for these filenames
      for (let m = lo; m <= 12; m++) set.add(`${ano}-${String(m).padStart(2, '0')}`);
      for (let m = 1; m <= hi; m++) set.add(`${ano + 1}-${String(m).padStart(2, '0')}`);
    }
  } else {
    months.forEach(m => set.add(`${ano}-${String(m).padStart(2, '0')}`));
  }
  return set;
}

function collectZfactFilenameMonthHints() {
  const set = new Set();
  const names = new Set();
  if (fteSapFileName) names.add(fteSapFileName);
  (sapMapSourceFiles || []).forEach(f => { if (f?.fileName) names.add(f.fileName); });
  names.forEach(n => parseZfactFileNameMonths(n).forEach(k => set.add(k)));
  return set;
}

function getZfactMonthsSet() {
  if (_zfactMonthsCache) return _zfactMonthsCache;
  const set = new Set();
  const map = sapNfMap || {};
  const keys = Object.keys(map);
  for (let i = 0; i < keys.length; i++) {
    const k = mesKeyFromDtEmissao(map[keys[i]]?.dtEmissao);
    if (k) set.add(k);
  }
  // Fallback: currentNFs with SAP / analysis dates when map empty
  if (!set.size && currentNFs?.length) {
    currentNFs.forEach(nf => {
      const k = mesKeyFromDtEmissao(nf.dtNF || nf.dtEmissao)
        || (nf.mesRef && nf.mesRef !== 'sem-data' ? nf.mesRef : null);
      if (k) set.add(k);
    });
  }
  // Filename range hint (e.g. "jan a Agosto") fills gaps when map dates were not parsed
  collectZfactFilenameMonthHints().forEach(k => set.add(k));
  _zfactMonthsCache = set;
  return set;
}

function enumerateMesKeysInclusive(minKey, maxKey) {
  const a = String(minKey || '').match(/^(\d{4})-(\d{2})$/);
  const b = String(maxKey || '').match(/^(\d{4})-(\d{2})$/);
  if (!a || !b) return [];
  let y = +a[1], m = +a[2];
  const y2 = +b[1], m2 = +b[2];
  const out = [];
  // Safety: never synthesize more than 36 months
  for (let i = 0; i < 36; i++) {
    out.push(`${y}-${String(m).padStart(2, '0')}`);
    if (y === y2 && m === m2) break;
    m++;
    if (m > 12) { m = 1; y++; }
  }
  return out;
}

function resolveFretesOpsStartMes(allKeys) {
  // Prefer earliest Nov in loaded data at/after default ops start; else constant.
  const novs = [...(allKeys || [])].filter(k => /^\d{4}-11$/.test(k)).sort();
  const fromData = novs.find(k => k >= FRETES_OPS_START_MES);
  return fromData || FRETES_OPS_START_MES;
}

function covQzMark(qs, opts) {
  if (!qs || !qs.size) return { text: '—', cls: 'cov-miss', title: 'Sem quinzenal' };
  if (opts?.monthComplete) return { text: '✓', cls: 'cov-ok', title: 'Mês completo — a Q-BRASIL pode não ter as duas quinzenas' };
  const has1 = qs.has(1);
  const has2 = qs.has(2);
  const hasUnk = [...qs].some(q => q !== 1 && q !== 2);
  if (has1 && has2) return { text: '✓', cls: 'cov-ok', title: '1ªQ + 2ªQ' };
  if (has1 && !has2) return { text: '1ªQ', cls: 'cov-partial', title: 'Só 1ª quinzena' };
  if (has2 && !has1) {
    if (opts?.allowSecondQuinzenaOnly) {
      return { text: '2ªQ', cls: 'cov-ok', title: 'Só 2ªQ — esperado (ops desde 10 Nov)' };
    }
    return { text: '2ªQ', cls: 'cov-partial', title: 'Só 2ª quinzena' };
  }
  if (hasUnk) return { text: '✓', cls: 'cov-ok', title: 'Ficheiro(s) no mês' };
  return { text: '—', cls: 'cov-miss', title: 'Sem quinzenal' };
}

function quinzenaFromFileMeta(f) {
  if (!f) return 0;
  const q = Number(f.quinzena);
  if (q === 1 || q === 2) return q;
  const qk = String(f.quinzenaKey || '');
  const m = qk.match(/-Q([12])$/i);
  if (m) return Number(m[1]);
  const label = String(f.quinzenaLabel || '');
  if (/1\s*ª?\s*Q/i.test(label)) return 1;
  if (/2\s*ª?\s*Q/i.test(label)) return 2;
  return 0;
}

function buildLoadCoverageRows() {
  const b2b = new Map(); // mesKey -> Set(quinzena)
  const b2c = new Map();
  const addQz = (mesKey, canal, quinzena) => {
    if (!mesKey || mesKey === 'sem-mes') return;
    const map = canal === 'B2B' ? b2b : (canal === 'B2C' ? b2c : null);
    if (!map) return;
    if (!map.has(mesKey)) map.set(mesKey, new Set());
    const q = Number(quinzena);
    map.get(mesKey).add(Number.isFinite(q) && q > 0 ? q : 0);
  };
  (quinzenalPack?.files || []).forEach(f => {
    addQz(f.mesKey, f.canal, quinzenaFromFileMeta(f));
  });
  (fteQzPendingFiles || []).forEach(file => {
    const meta = parseQuinzenalFileName(file.name || file.fileName || '');
    addQz(meta.mesKey, meta.canal, meta.quinzena);
  });
  const zfact = getZfactMonthsSet();
  const allKeys = new Set([...b2b.keys(), ...b2c.keys(), ...zfact]);
  if (!allKeys.size) return [];
  const opsStart = resolveFretesOpsStartMes(allKeys);
  const sorted = [...allKeys]
    .filter(k => /^\d{4}-\d{2}$/.test(k) && k >= opsStart)
    .sort();
  if (!sorted.length) return [];
  const span = enumerateMesKeysInclusive(sorted[0], sorted[sorted.length - 1]);
  const keys = (span.length && span.length <= 36 ? span : sorted).filter(k => k >= opsStart);
  const qb = fteIsQbrasil();
  return keys.map(mesKey => {
    // Ops-start Nov only: Unilog 2ªQ-only is expected (not later Novembers)
    const allow2qOnly = mesKey === FRETES_OPS_START_MES;
    const b2bMark = covQzMark(b2b.get(mesKey), { allowSecondQuinzenaOnly: allow2qOnly, monthComplete: qb });
    const b2cMark = qb ? null : covQzMark(b2c.get(mesKey), { allowSecondQuinzenaOnly: allow2qOnly });
    const hasZ = zfact.has(mesKey);
    const zMark = hasZ
      ? { text: '✓', cls: 'cov-ok', title: 'NFs ZFACT neste mês' }
      : { text: '—', cls: 'cov-miss', title: 'Sem ZFACT neste mês' };
    const hasQz = b2bMark.text !== '—' || (b2cMark && b2cMark.text !== '—');
    const partialQz = b2bMark.cls === 'cov-partial' || (b2cMark && b2cMark.cls === 'cov-partial');
    const canalGap = !qb && ((b2bMark.text !== '—') !== (b2cMark.text !== '—'));
    const crossGap = hasQz !== hasZ;
    return {
      mesKey,
      mesLabel: fmtMesLabel(mesKey),
      year: mesKey.slice(0, 4),
      b2b: b2bMark,
      b2c: b2cMark,
      zfact: zMark,
      gap: canalGap || crossGap || partialQz
    };
  });
}

function renderLoadCoverageSummary() {
  const el = $('coverageSummary');
  if (!el) return;
  const rows = buildLoadCoverageRows();
  if (!rows.length) {
    el.style.display = 'none';
    el.innerHTML = '';
    return;
  }
  const gaps = rows.filter(r => r.gap).length;
  let lastYear = '';
  const body = rows.map(r => {
    let yearRow = '';
    if (r.year !== lastYear) {
      lastYear = r.year;
      yearRow = `<tr class="cov-year"><td colspan="${fteIsQbrasil() ? 3 : 4}">${r.year}</td></tr>`;
    }
    const cell = (m) => `<td class="cov-cell ${m.cls}" title="${m.title || ''}">${m.text}</td>`;
    const qb = fteIsQbrasil();
    return `${yearRow}<tr class="${r.gap ? 'cov-gap' : ''}">
      <td class="cov-mes">${r.mesLabel}</td>
      ${cell(r.b2b)}${qb ? '' : cell(r.b2c)}${cell(r.zfact)}
    </tr>`;
  }).join('');
  const qb = fteIsQbrasil();
  el.style.display = 'block';
  el.innerHTML = `
    <div class="fte-cov-head">
      <div class="fte-cov-title">Cobertura por mês</div>
      <div class="fte-cov-hint">${rows.length} mês(es)${gaps ? ` · ${gaps} com lacuna` : ' · completo'}</div>
    </div>
    <div class="fte-cov-tbl-wrap">
      <table class="fte-cov-tbl">
        <thead><tr>
          <th>Mês</th><th style="text-align:center">B2B</th>${qb ? '' : '<th style="text-align:center">B2C</th>'}<th style="text-align:center">ZFACT</th>
        </tr></thead>
        <tbody>${body}</tbody>
      </table>
    </div>
    <div class="fte-cov-foot">${qb
      ? 'Q-BRASIL: o mês conta por inteiro mesmo que falte uma quinzena. Não há B2C. Linhas a amarelo: falta B2B ou Unilog sem ZFACT (e vice-versa).'
      : `Cobertura desde ${fmtMesLabel(FRETES_OPS_START_MES)} (início da operação ~10 Nov). Linhas a amarelo: falta B2B ou B2C, só uma quinzena (excepto Nov inicial: só 2ªQ é esperado), ou Unilog sem ZFACT (e vice-versa).`}</div>`;
  syncFteQbChrome();
}

async function persistFretesFile(slot, fileName, arrayBuffer) {
  if (typeof upsertExcelBinary !== 'function') {
    fteToastError('Persistência Excel indisponível — recarrega a página.');
    return false;
  }
  const byteLen = arrayBuffer?.byteLength || 0;
  console.log('[fretes] persist', fteCompany(), slot, fileName, 'bytes', byteLen);
  try {
    await upsertExcelBinary(slot, fileName, arrayBuffer);
    updateFretesFileStatus();
    console.log('[fretes] persist ok', fteCompany(), slot, fileName);
    return true;
  } catch (err) {
    console.error('[fretes] persist', fteCompany(), slot, err);
    if (typeof isExcelFilesTableMissing === 'function' && isExcelFilesTableMissing(err)) {
      fteToastError('Tabela logistica_excel_files em falta no Supabase.');
    } else {
      fteToastError('Erro ao guardar Excel: ' + (err.message || err));
    }
    return false;
  }
}

const NF_COLUMNS = [
  { key: 'nf', label: 'Nota Fiscal', type: 'string' },
  { key: 'dtNF', label: 'Data NF', type: 'date', title: 'Data de emissão (SAP, se carregado)' },
  { key: 'cliente', label: 'Cliente', type: 'string', title: 'Nome do cliente no SAP. Se a NF ainda não está no ZFACT, usa o destinatário da Unilog.' },
  { key: 'transportador', label: 'Transportador', type: 'string' },
  { key: 'modalidade', label: 'Modal.', type: 'string' },
  { key: 'valorNF', label: 'Valor NF (Unilog)', type: 'number', right: true, title: 'Valor da NF no Excel Unilog' },
  { key: 'valorSAP', label: 'Valor SAP', type: 'number', right: true, title: 'Valor da NF no Excel SAP' },
  { key: 'valorDiff', label: 'Δ SAP', type: 'number', right: true, title: 'Diferença valor SAP − Unilog' },
  { key: 'nCte', label: 'Qtd CT-e', type: 'number', right: true, title: 'Quantidade de CT-e para esta NF/cobrança (col. E do Excel Unilog)' },
  { key: 'pago', label: 'Pago', type: 'number', right: true },
  { key: 'esperado', label: 'Esperado', type: 'number', right: true, title: '6% da NF com impostos, mais frete mínimo e TDE quando se aplicam.' },
  { key: 'aceite', label: 'Válido', type: 'number', right: true, title: 'Excedente aceite nesta NF. O cartão de adicionais soma só devolução e reentrega. Mínimo e TDE já estão no esperado.' },
  { key: 'diff', label: 'Não esperado', type: 'number', right: true, title: 'Pago − esperado (6% + impostos, mínimo e TDE) − valor aceite. Não é Δ SAP vs Unilog.' },
  { key: 'pct', label: '% pago', type: 'number', right: true },
  { key: 'status', label: 'Estado', type: 'status' },
  { key: 'custoOk', label: 'OK', type: 'number', right: true, title: 'Custo adicional válido — sai do não esperado.' },
  { key: 'custoKo', label: 'KO', type: 'number', right: true, title: 'Custo não aceite — a reclamar / enviar à Unilog.' }
];

const SUB_COLUMNS = [
  { key: 'nf', label: 'NF', type: 'string' },
  { key: 'dtNF', label: 'Data NF', type: 'date' },
  { key: 'cliente', label: 'Cliente', type: 'string' },
  { key: 'transportador', label: 'Transportador', type: 'string' },
  { key: 'nCte', label: 'Qtd CT-e', type: 'number' },
  { key: 'valorNF', label: 'Valor Unilog', type: 'number', right: true },
  { key: 'valorSAP', label: 'Valor SAP', type: 'number', right: true },
  { key: 'valorDiff', label: 'Δ SAP', type: 'number', right: true },
  { key: 'pago', label: 'Pago', type: 'number', right: true },
  { key: 'esperado', label: 'Esperado', type: 'number', right: true },
  { key: 'aceite', label: 'Válido', type: 'number', right: true, title: 'Adicional válido: devolução ou reentrega aceite. O mínimo e a TDE já estão no esperado.' },
  { key: 'diff', label: 'Não esperado', type: 'number', right: true, title: 'Pago − esperado − adicionais válidos.' },
  { key: 'pct', label: '% pago', type: 'number', right: true },
  { key: 'custoOk', label: 'OK', type: 'number', right: true, title: 'Custo adicional válido — sai do não esperado.' },
  { key: 'custoKo', label: 'KO', type: 'number', right: true, title: 'Custo não aceite — a reclamar Unilog.' }
];

const SAP_ANOMALY_TYPE = 'NF não encontrada no SAP';

const ANOMALY_COLUMNS = [
  { key: 'nf', label: 'Nota Fiscal', type: 'string' },
  { key: 'cliente', label: 'Cliente (Unilog)', type: 'string' },
  { key: 'dtNF', label: 'Data', type: 'date', title: 'Data NF no Unilog (SAP indisponível)' },
  { key: 'valorNF', label: 'Valor NF Unilog', type: 'number', right: true },
  { key: 'transportador', label: 'Transportador', type: 'string' },
  { key: 'nCte', label: 'Qtd CT-e', type: 'number', right: true },
  { key: 'pago', label: 'Valor pago', type: 'number', right: true },
  { key: 'status', label: 'Estado frete', type: 'status' },
  { key: 'sapAnomalyType', label: 'Tipo anomalia', type: 'string' },
  { key: 'sapAnomalyReason', label: 'Explicação', type: 'string' }
];

const MONTH_COLUMNS = [
  { key: 'mesRef', label: 'Mês', type: 'mesRef' },
  { key: 'totalNF', label: 'NFs', type: 'number', right: true },
  { key: 'totalValorNF', label: 'Faturação', type: 'number', right: true },
  { key: 'totalPago', label: 'Pago', type: 'number', right: true },
  { key: 'totalEsperado', label: 'Esperado', type: 'number', right: true, title: '6% com impostos, mais frete mínimo e TDE.' },
  { key: 'excesso', label: 'Excesso', type: 'number', right: true },
  { key: 'pctPagoSobreNF', label: '% pago/NF', type: 'number', right: true },
  { key: 'qtd_fix165', label: 'Sobr. R$165', type: 'number', right: true },
  { key: 'qtd_min', label: 'Tarifa mín.', type: 'number', right: true },
  { key: 'qtd_flag', label: 'Investigar', type: 'number', right: true }
];

const MESES_PT = ['Jan', 'Fev', 'Mar', 'Abr', 'Mai', 'Jun', 'Jul', 'Ago', 'Set', 'Out', 'Nov', 'Dez'];

const FIELD_ALIASES = {
  nf: ['nota fiscal', 'nf', 'n nota fiscal', 'num nota fiscal', 'num. nota fiscal', 'nota fiscal numero', 'notafiscal'],
  valorNF: ['valor nf', 'valor da nf', 'valor nota fiscal', 'vl nf', 'valor nf r$'],
  transportador: ['transportador', 'transportadora', 'nome transportador', 'transp'],
  modalidade: ['modalidade', 'modal', 'mod'],
  dtNF: [
    'dt nf', 'data nf', 'datanf', 'data da nf', 'data nota fiscal', 'dt nota fiscal',
    'data emissao', 'data de emissao', 'data emissão', 'data de emissão',
    'dt emissao', 'dt emissão', 'emissao nf', 'emissão nf',
    'data emissao nf', 'data emissão nf', 'datas de emissao nf', 'datas de emissão nf'
  ],
  numCte: ['num. cte', 'num cte', 'numero cte', 'n cte-e', 'num cte-e', 'numero do cte', 'numero do cte-e', 'chave cte', 'chave cte-e', 'numero cte-e', 'n cte e', 'num cte e', 'no cte-e', 'n. cte-e'],
  qtdCte: ['qtd cte', 'qtd. cte', 'qtd ct-e', 'qtd. ct-e', 'quantidade cte', 'quantidade ct-e', 'quantidade de cte', 'quantidade de ct-e', 'n ctes', 'numero ctes', 'total cte', 'total ct-e', 'total de cte', 'qtd cobranca', 'qtd cobrança', 'quantidade cobranca', 'quantidade cobrança', 'nº cte', 'no cte', 'n. cte', 'n cte'],
  dtCte: ['dt cte', 'dt ct-e', 'dt. cte', 'dt. ct-e', 'data cte', 'data ct-e', 'data cte-e', 'dt cte-e', 'data do cte', 'data do ct-e', 'data cte e'],
  pago: ['total fatura rev.', 'total fatura rev', 'total fatura', 'valor fatura', 'valor pago', 'total pago', 'vl pago', 'frete pago', 'valor cte', 'valor do frete'],
  devolucao: ['devolucao', 'devolução', 'e devolucao', 'retorno'],
  tipoOp: ['tipo operacao', 'tipo operação', 'tipo op', 'operacao'],
  peso: ['peso', 'peso kg', 'peso (kg)']
};

/** Line-level billing (sum per NF). Doc-level totals repeat on every row — never sum those. */
const SAP_LINE_VALOR_ALIASES = [
  'valor bruto', 'vl bruto', 'val bruto', 'vlr bruto', 'vlr.bruto', 'val.bruto',
  'valor linha', 'vl linha', 'valor item',
  'val faturamento', 'valor faturamento', 'valor mercadoria', 'netwr'
];
/**
 * ZFACT NFe export col AP — "Val.total incl.imp." — matches Unilog Valor NF.
 * Prefer over Valor líquido (AI) / Valor Bruto when present (e.g. NF 100934: AP 6673.50 vs AI 6951.56).
 */
const SAP_NF_TOTAL_INCL_IMP_ALIASES = [
  'val.total incl.imp.', 'val.total incl.imp', 'val total incl imp', 'val.total incl imp',
  'valor total incl.imp', 'valor total incl imp', 'valor total incluindo', 'valor total com imposto',
  'total incl.imp', 'total incl.imp.', 'total incluindo imposto', 'total com imposto',
  'vnf', 'valor total da nf-e', 'valor total nfe'
];
const SAP_DOC_VALOR_ALIASES = [
  ...SAP_NF_TOTAL_INCL_IMP_ALIASES,
  'doc total', 'doc. total', 'doctotal', 'valor documento', 'valor total', 'total nf', 'total documento',
  'total do documento', 'total geral', 'valor nf', 'valor da nf', 'valor nota fiscal', 'vl nf',
  'vl documento', 'vlr total', 'vlr documento', 'montante documento', 'montante doc',
  'amount', 'valor moeda', 'valor em brl', 'total brl', 'total moeda',
  'valor da fatura', 'valor fatura', 'invoice total', 'billing value'
];
/** Líquido / net — never treat as NF face doc total (Unilog Valor NF is gross/doc face). */
const SAP_NET_VALOR_ALIASES = [
  'valor liquido', 'vl liquido', 'valor liquido item', 'net value', 'netwr', 'valor mercadoria'
];
/** Last resort only — never preferred over Valor Bruto / doc total. */
const SAP_VALOR_FALLBACK_ALIASES = ['vl total', 'kwert', 'montante'];
/**
 * Never use as NF billing base — ZFACT Valor Líquido (col AI / classic J) ≠ Unilog Valor NF;
 * also impostos, taxa 5,5%, frete, unit prices.
 */
const SAP_VALOR_EXCLUDE_ALIASES = [
  'valor liquido', 'vl liquido', 'vlr liquido', 'liquido', 'valor liquido item',
  'imposto', 'impostos', 'icms', 'pis', 'cofins', 'ipi', 'iss',
  'taxa', 'frete', 'fee', 'armazenagem', 'comissao', 'comissão',
  '5,5', '5.5', 'percentual', '%', 'valor unitario', 'preco unitario', 'preço unitário',
  'preco liq', 'preço líq', 'preco liquido'
];
/** ZFACT export: D=Nota Fiscal (3), N=valor bruto (13) — only a fallback when headers missing. */
const SAP_ZFACT_BRUTO_COL = 13;
/** Typical ZFACT Valor Líquido column (0-based) — never treat as NF billing. */
const SAP_ZFACT_LIQUIDO_COL = 9;
/** ZFACT NFe export: AP = Val.total incl.imp. (Excel col 42 → 0-based 41) — matches Unilog. */
const SAP_ZFACT_TOTAL_INCL_IMP_COL = 41;
/** ISO currency suffixes seen in SAP GUI Excel exports (e.g. "4 992,26 BRL"). */
const SAP_CURRENCY_SUFFIX_RE = /(?:BRL|USD|EUR|GBP|JPY|CHF|CAD|AUD|CNY|MXN|ARS|CLP|COP|PEN)\s*$/i;

const SAP_NF_PREFERRED_ALIASES = [
  'nota fiscal', 'n nota fiscal', 'num nota fiscal', 'num. nota fiscal', 'notafiscal',
  'nº nf', 'numero nf', 'nº da nf', 'numero da nf', 'nf-e', 'nfe', 'nº nf-e', 'numero nf-e',
  'referencia', 'referência', 'reference', 'xblnr', 'assignment'
];
const SAP_NF_WEAK_ALIASES = [
  'docnum', 'nº doc', 'num doc', 'n documento', 'no documento', 'numero documento', 'número documento',
  'billing document', 'documento de faturamento'
];

const SAP_ALIASES = {
  // Prefer Unilog-facing NF / referência over SAP DocNum (VBELN) — docnum last.
  nf: [...SAP_NF_PREFERRED_ALIASES, 'nf', ...SAP_NF_WEAK_ALIASES],
  dtEmissao: [
    'dt emissao', 'data emissao', 'dt emissão', 'data emissão', 'data doc', 'dt nf', 'data nf', 'data nota fiscal',
    // Wide ZFACT NFe export (col AQ/AR): "Data de criação" — values often sit one col to the right
    'data de criacao', 'data de criação', 'data criacao', 'data criação', 'dt criacao', 'dt criação', 'criado em'
  ],
  cliente: [
    'cliente', 'nome cliente', 'razao social', 'razão social', 'destinatario', 'destinatário', 'cardname', 'nome do cliente',
    'nome', 'id parceiro', 'parceiro'
  ],
  material: ['material', 'cod material', 'cod. material', 'codigo material', 'item code', 'cod item', 'cod. item', 'nº item', 'num item', 'item no', 'produto'],
  valorNF: [...SAP_LINE_VALOR_ALIASES, ...SAP_DOC_VALOR_ALIASES, ...SAP_VALOR_FALLBACK_ALIASES]
};

/** SAP NF export layout: col B=cliente, C=data emissão, D=NF (0-based indices). */
const SAP_COL_IDX_DEFAULT = { cliente: 1, dtEmissao: 2, nf: 3, valorNF: 4 };
let activeSapColIdx = { ...SAP_COL_IDX_DEFAULT };

function fteToast(msg) {
  if (typeof toast === 'function') toast(msg, 'success');
}

function fteToastError(msg) {
  if (typeof toast === 'function') toast(msg, 'error');
}

/** SheetJS CE (0.18.x) cannot decrypt ECMA-376 / MIP-encrypted Office files. */
function isEncryptedXlsxError(err) {
  const m = String(err?.message || err || '');
  return /encryptioninfo|encrypted file|password|agile encryption|office crypto|file is password-protected|encryptedpackage|dataspace/i.test(m);
}

/** OLE CFB magic + EncryptedPackage/DataSpaces = MIP / password-encrypted OOXML (not readable by SheetJS CE). */
function isEncryptedOfficeArrayBuffer(data) {
  try {
    if (!data) return false;
    const u8 = data instanceof Uint8Array ? data : new Uint8Array(data);
    if (u8.length < 8) return false;
    // D0 CF 11 E0 A1 B1 1A E1 — OLE Compound File
    if (!(u8[0] === 0xD0 && u8[1] === 0xCF && u8[2] === 0x11 && u8[3] === 0xE0)) return false;
    const ascii = new TextDecoder('latin1').decode(u8);
    if (/EncryptedPackage/i.test(ascii)) return true;
    // CFB directory names are UTF-16LE
    let utf16 = '';
    const n = Math.min(u8.length - 1, 2 * 1024 * 1024);
    for (let i = 0; i < n; i += 2) utf16 += String.fromCharCode(u8[i] | (u8[i + 1] << 8));
    return /EncryptedPackage|DataSpaces/i.test(utf16);
  } catch (_) {
    return false;
  }
}

function encryptedOfficeUserMessage(context) {
  const kind = context === 'qz' ? 'quinzenal' : (context === 'sap' ? 'SAP/ZFACT' : 'Excel');
  return `Ficheiro ${kind} ENCRIPTADO (rótulo de sensibilidade / MIP / password) — o browser não consegue ler. `
    + 'Abre no Excel → Ficheiro → Informações → remove o rótulo/proteção → Guardar Como .xlsx sem proteção '
    + '(ou copia as folhas Resumo+Dados para um livro novo sem rótulo) e volta a Processar.';
}

function formatXlsxReadError(err, context) {
  if (isEncryptedXlsxError(err) || /encrypted/i.test(String(err?.message || err || ''))) {
    return encryptedOfficeUserMessage(context);
  }
  const prefix = context === 'sap' ? 'Erro a ler SAP'
    : (context === 'qz' ? 'Erro a ler quinzenal' : 'Erro a ler o ficheiro');
  return prefix + ': ' + String(err?.message || err || 'ficheiro inválido');
}

function setSapLoadStatus(msg, ok) {
  const el = $('sapLoadStatus') || $('sapFn');
  if (!el) return;
  el.textContent = msg || '';
  if (el.id === 'fte-sapFn' && !msg) return;
  el.style.color = ok === false ? 'var(--red)' : (ok === true ? 'var(--green)' : 'var(--muted)');
}

function setLoadbar(msg, isError) {
  const el = $('loadbar');
  if (!el) return;
  el.style.display = 'block';
  el.textContent = msg;
  el.style.color = isError ? 'var(--red)' : 'var(--muted)';
}

function readWorkbookFromArrayBuffer(data, opts) {
  return XLSX.read(data, { type: 'array', cellDates: true, ...opts });
}

/** SAP NF: raw serials/strings — avoid cellDates (SheetJS UTC Date → 1969/1970 display bugs). */
function readSapWorkbookFromArrayBuffer(data) {
  return XLSX.read(data, { type: 'array', cellDates: false });
}

const SAP_DATE_MIN_YEAR = 1990;
const SAP_DATE_MAX_YEAR = 2100;

function isPlausibleSapDate(d) {
  if (!d || !(d instanceof Date) || isNaN(d.getTime())) return false;
  const y = d.getFullYear();
  return y >= SAP_DATE_MIN_YEAR && y <= SAP_DATE_MAX_YEAR;
}

function sapDateFromParts(yr, mo, dd) {
  if (yr < SAP_DATE_MIN_YEAR || yr > SAP_DATE_MAX_YEAR || mo < 1 || mo > 12 || dd < 1 || dd > 31) return null;
  const d = new Date(yr, mo - 1, dd);
  if (isNaN(d.getTime()) || d.getFullYear() !== yr || d.getMonth() !== mo - 1 || d.getDate() !== dd) return null;
  d.setHours(0, 0, 0, 0);
  return d;
}

function sapDateFromExcelSerial(serial) {
  if (typeof XLSX === 'undefined' || !XLSX.SSF) return null;
  if (serial === null || serial === undefined || serial === '' || serial <= 0 || serial >= 1000000) return null;
  const dc = XLSX.SSF.parse_date_code(serial);
  if (!dc || dc.y < SAP_DATE_MIN_YEAR || dc.y > SAP_DATE_MAX_YEAR) return null;
  return sapDateFromParts(dc.y, dc.m, dc.d);
}

function updateSaveStatus(msg, ok) {
  const el = $('saveStatus');
  if (!el) return;
  el.textContent = msg || '';
  el.style.color = ok === false ? 'var(--redflag)' : 'var(--gray)';
}

function showResultsView(opts = {}) {
  const lb = $('loadbar');
  if (lb) lb.style.display = 'none';
  renderCteSubPanels();
  const shouldSwitch = opts.switchTab !== false && !_fteSkipAutosave && currentNFs.length;
  if (shouldSwitch) switchFteTab('analise-cte');
}

function fmtMoney(v) { return 'R$ ' + (v || 0).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); }
function fmtPct(v) { return (v * 100).toFixed(1) + '%'; }

function normCol(s) {
  return String(s || '').trim().toLowerCase()
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/\s+/g, ' ');
}

/**
 * Canonical NF key for Unilog ↔ SAP matching.
 * Strips optional série suffix (-1, -2, -A…) and leading zeros from the numeric part.
 * Same normalization on both sides.
 *
 * Unit samples (all → "97723"):
 *   "97723", "00097723", "97723-1", "00097723-2", "0000097723-1", 97723, 97723.0
 */
function normNFKey(nf) {
  if (nf === null || nf === undefined || nf === '') return '';
  if (typeof nf === 'number' && !isNaN(nf)) {
    nf = Math.abs(nf - Math.round(nf)) < 1e-6 ? String(Math.round(nf)) : String(nf);
  }
  let s = String(nf).trim();
  const floatMatch = s.match(/^(\d+)\.0+$/);
  if (floatMatch) s = floatMatch[1];
  const dashIdx = s.indexOf('-');
  const base = dashIdx >= 0 ? s.slice(0, dashIdx) : s;
  const digits = base.replace(/\D/g, '');
  if (!digits) return '';
  return digits.replace(/^0+/, '') || '0';
}

/** Console self-check for normNFKey — run once at module load. */
function _debugNormNFKeySamples() {
  const samples = [
    ['97723', '97723'],
    ['00097723', '97723'],
    ['97723-1', '97723'],
    ['97723-2', '97723'],
    ['00097723-2', '97723'],
    ['0000097723-1', '97723'],
    ['97723-A', '97723'],
    [97723, '97723'],
    [97723.0, '97723'],
    ['97723.0', '97723']
  ];
  const mismatches = samples.filter(([raw, exp]) => normNFKey(raw) !== exp);
  if (mismatches.length) {
    console.warn('[normNFKey] sample mismatches:', mismatches.map(([raw, exp]) => ({
      raw, got: normNFKey(raw), expected: exp
    })));
  } else {
    console.debug('[normNFKey] samples OK:', samples.map(([raw]) => ({ raw, key: normNFKey(raw) })));
  }
}
_debugNormNFKeySamples();

function lookupSapEntry(nf) {
  const key = normNFKey(nf);
  if (!key) return null;
  return sapNfMap[key] || null;
}

function countSapMatches(nfList) {
  if (!nfList?.length || !Object.keys(sapNfMap).length) return 0;
  return nfList.filter(nf => lookupSapEntry(nf.nf)).length;
}

function logSapKeyDebug(nfList) {
  const uniSample = (nfList || []).slice(0, 5).map(n => ({
    raw: n.nf,
    key: normNFKey(n.nf)
  }));
  const sapSample = [...new Set(Object.keys(sapNfMap))].slice(0, 5);
  console.debug('[SAP match] sample Unilog NF keys:', uniSample, 'sample SAP map keys:', sapSample);
}

function findField(row, field) {
  const aliases = FIELD_ALIASES[field];
  const entries = Object.entries(row);
  for (const alias of aliases) {
    const hit = entries.find(([k]) => normCol(k) === alias);
    if (hit && hit[1] !== null && hit[1] !== undefined && hit[1] !== '') return hit[1];
  }
  for (const alias of aliases) {
    const hit = entries.find(([k]) => {
      const nk = normCol(k);
      return nk.includes(alias) || alias.includes(nk);
    });
    if (hit && hit[1] !== null && hit[1] !== undefined && hit[1] !== '') return hit[1];
  }
  return null;
}

function sapHeaderMatchesField(hdr, aliases) {
  const h = normCol(hdr);
  if (!h) return false;
  return aliases.some(alias => h === alias || h.includes(alias) || alias.includes(h));
}

function sapHeaderIsExcluded(hdr) {
  const h = normCol(hdr);
  if (!h) return false;
  // AP / Val.total incl.imp. must never be excluded just because the label contains "imposto(s)".
  if (h.includes('incl.imp') || h.includes('incl imp') || h.includes('incluindo imposto')
      || h.includes('incluindo imp') || h.includes('total incl') || h.includes('com imposto')) {
    return false;
  }
  // Only header-contains-alias (not alias-contains-header) — avoids excluding bare "Valor"
  // because exclude list has "valor liquido".
  return SAP_VALOR_EXCLUDE_ALIASES.some(alias => h === alias || h.includes(alias));
}

function findSapFieldKeyByAliases(row, aliases, opts = {}) {
  const entries = Object.entries(row);
  const skipExcluded = opts.skipExcluded !== false;
  const keyOk = (k) => !skipExcluded || !sapHeaderIsExcluded(k);
  for (const alias of aliases) {
    const hit = entries.find(([k]) => keyOk(k) && normCol(k) === alias);
    if (hit && hit[1] !== null && hit[1] !== undefined && hit[1] !== '') return hit[0];
  }
  for (const alias of aliases) {
    const hit = entries.find(([k]) => {
      if (!keyOk(k)) return false;
      const nk = normCol(k);
      return nk.includes(alias) || alias.includes(nk);
    });
    if (hit && hit[1] !== null && hit[1] !== undefined && hit[1] !== '') return hit[0];
  }
  return null;
}

function findSapFieldByAliases(row, aliases) {
  const key = findSapFieldKeyByAliases(row, aliases);
  if (!key) return null;
  const v = row[key];
  return v !== null && v !== undefined && v !== '' ? v : null;
}

function findSapField(row, field) {
  return findSapFieldByAliases(row, SAP_ALIASES[field]);
}

/** Prefer exact / strong "Val.total incl.imp." headers over fuzzy alias.includes(short name). */
function findSapInclImpFieldKey(row) {
  const entries = Object.entries(row || {});
  for (const [k, v] of entries) {
    if (v === null || v === undefined || v === '') continue;
    if (isSapTotalInclImpHeader(k)) return k;
  }
  // Exact alias match first (avoid "Total" / short keys matching via alias.includes).
  for (const alias of SAP_NF_TOTAL_INCL_IMP_ALIASES) {
    const hit = entries.find(([k, v]) => {
      if (v === null || v === undefined || v === '') return false;
      return normCol(k) === alias;
    });
    if (hit) return hit[0];
  }
  for (const alias of SAP_NF_TOTAL_INCL_IMP_ALIASES) {
    if (alias.length < 10) continue; // skip short aliases like 'vnf' for fuzzy
    const hit = entries.find(([k, v]) => {
      if (v === null || v === undefined || v === '') return false;
      if (sapHeaderIsExcluded(k) && !isSapTotalInclImpHeader(k)) return false;
      const nk = normCol(k);
      if (nk.includes(alias)) return true;
      // Only allow alias⊇header when header itself looks like an incl.imp. / NF total label.
      if (alias.includes(nk) && (nk.includes('incl') || nk.includes('imp') || nk.includes('val.total')
          || nk.includes('valor total') || nk.length >= 14)) return true;
      return false;
    });
    if (hit) return hit[0];
  }
  return null;
}

function findSapValorFields(row) {
  // Prefer Unilog-matching total (AP / Val.total incl.imp.) over generic doc aliases.
  const preferredDocKey = findSapInclImpFieldKey(row);
  const docKey = preferredDocKey || findSapFieldKeyByAliases(row, SAP_DOC_VALOR_ALIASES);
  const doc = docKey ? row[docKey] : null;
  let lineKey = findSapFieldKeyByAliases(row, SAP_LINE_VALOR_ALIASES);
  if (lineKey && docKey && lineKey === docKey) lineKey = null;
  const line = lineKey ? row[lineKey] : null;
  const fallback = !line && !doc ? findSapFieldByAliases(row, SAP_VALOR_FALLBACK_ALIASES) : null;
  // Doc total (AP) is the NF billing base when present — primary must not be líquido/bruto alone.
  return {
    line,
    doc,
    fallback,
    primary: doc || line || fallback,
    fromInclImp: !!(preferredDocKey && doc != null && doc !== '')
  };
}

function isSapTotalInclImpHeader(hdr) {
  const h = normCol(hdr);
  if (!h || sapHeaderIsExcluded(hdr)) return false;
  if (h.includes('incl.imp') || h.includes('incl imp') || h.includes('incluindo imposto')) return true;
  return sapHeaderMatchesField(hdr, SAP_NF_TOTAL_INCL_IMP_ALIASES);
}

function resolveSapValorColFromHeader(headerRow) {
  let lineCol = null;
  let docCol = null;
  let preferredDocCol = null;
  const isBrutoHeader = (hdr) => {
    const h = normCol(hdr);
    if (!h || sapHeaderIsExcluded(hdr)) return false;
    if (h === 'valor bruto' || h.startsWith('valor bruto')) return true;
    if (h.includes('valor bruto') || h.includes('vl bruto') || h.includes('vlr bruto') || h.includes('val bruto')) return true;
    return SAP_LINE_VALOR_ALIASES.some(a => h === a || h.startsWith(a + ' '));
  };
  (headerRow || []).forEach((hdr, j) => {
    if (isBrutoHeader(hdr)) lineCol = j;
  });
  if (lineCol == null) {
    (headerRow || []).forEach((hdr, j) => {
      if (sapHeaderIsExcluded(hdr)) return;
      if (sapHeaderMatchesField(hdr, SAP_LINE_VALOR_ALIASES)) lineCol = j;
    });
  }
  (headerRow || []).forEach((hdr, j) => {
    if (sapHeaderIsExcluded(hdr)) return;
    // Col AP "Val.total incl.imp." — Unilog-matching NF total (beats generic "valor total").
    if (isSapTotalInclImpHeader(hdr)) preferredDocCol = j;
    else if (sapHeaderMatchesField(hdr, SAP_NET_VALOR_ALIASES)) return; // never líquido as doc
    else if (sapHeaderMatchesField(hdr, SAP_DOC_VALOR_ALIASES)) docCol = j;
  });
  if (preferredDocCol != null) docCol = preferredDocCol;
  if (lineCol != null && lineCol === docCol) lineCol = null;
  return { lineCol, docCol };
}

/** Prefer Nota Fiscal / referência over DocNum when both headers exist. */
function resolveSapNfColFromHeader(headerRow) {
  if (!headerRow || !headerRow.length) return null;
  let prefer = null;
  let weak = null;
  headerRow.forEach((hdr, j) => {
    const h = normCol(hdr);
    if (!h) return;
    if (prefer == null && SAP_NF_PREFERRED_ALIASES.some(a => h === a || h.includes(a) || a.includes(h))) {
      prefer = j;
    }
    if (weak == null && SAP_NF_WEAK_ALIASES.some(a => h === a || h.includes(a) || a.includes(h))) {
      weak = j;
    }
  });
  return prefer != null ? prefer : weak;
}

function normalizeRow(row) {
  return {
    nf: findField(row, 'nf'),
    valorNF: findField(row, 'valorNF'),
    transportador: findField(row, 'transportador'),
    modalidade: findField(row, 'modalidade'),
    dtNF: findField(row, 'dtNF'),
    numCte: findField(row, 'numCte'),
    qtdCte: findField(row, 'qtdCte'),
    dtCte: findField(row, 'dtCte'),
    pago: findField(row, 'pago'),
    devolucao: findField(row, 'devolucao'),
    tipoOp: findField(row, 'tipoOp'),
    peso: findField(row, 'peso')
  };
}

/** Normalize 2-digit years (Excel BR often uses 26 → 2026). */
function sapNormalizeYear(yr) {
  if (yr >= 0 && yr < 100) return yr >= 70 ? 1900 + yr : 2000 + yr;
  return yr;
}

/** Persist/restore-safe date string YYYY-MM-DD (local calendar day). */
function dateToYmd(d) {
  if (!d || !(d instanceof Date) || isNaN(d.getTime())) return null;
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

function parseSapBrDate(v) {
  if (v === null || v === undefined || v === '') return null;
  if (v instanceof Date && !isNaN(v.getTime())) {
    const d = new Date(v.getFullYear(), v.getMonth(), v.getDate());
    d.setHours(0, 0, 0, 0);
    return isPlausibleSapDate(d) ? d : null;
  }
  if (typeof v === 'number' && !isNaN(v)) {
    if (v <= 0) return null;
    if (v >= 1e12) {
      const d = new Date(v);
      if (isPlausibleSapDate(d)) {
        d.setHours(0, 0, 0, 0);
        return d;
      }
      return null;
    }
    return sapDateFromExcelSerial(v);
  }
  const s = String(v).trim();
  if (!s) return null;
  // ISO datetime from JSON.stringify(Date) — must run before parseFloat("2026-…") serial trap
  const iso = s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[T\s].*)?$/);
  if (iso) {
    const d = sapDateFromParts(parseInt(iso[1], 10), parseInt(iso[2], 10), parseInt(iso[3], 10));
    if (d) return d;
  }
  const dotParts = s.split('.');
  if (dotParts.length === 3 && dotParts.every(p => /^\d+$/.test(p))) {
    const dd = parseInt(dotParts[0], 10), mo = parseInt(dotParts[1], 10), yr = sapNormalizeYear(parseInt(dotParts[2], 10));
    const d = sapDateFromParts(yr, mo, dd);
    if (d) return d;
  }
  const slashParts = s.split('/');
  if (slashParts.length >= 3) {
    const yr = sapNormalizeYear(parseInt(String(slashParts[2]).trim(), 10));
    const mo = parseInt(slashParts[1], 10);
    const dd = parseInt(slashParts[0], 10);
    const d = sapDateFromParts(yr, mo, dd);
    if (d) return d;
  }
  const m = s.match(/^(\d{2})[.\-/](\d{2})[.\-/](\d{2,4})$/) || s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (m) {
    const yr = m[1].length === 4 ? parseInt(m[1], 10) : sapNormalizeYear(parseInt(m[3], 10));
    const mo = parseInt(m[2], 10);
    const dd = m[1].length === 4 ? parseInt(m[3], 10) : parseInt(m[1], 10);
    const d = sapDateFromParts(yr, mo, dd);
    if (d) return d;
  }
  // Excel serial as string — only if the whole token is numeric (avoid "2026-07-15…" → 2026)
  if (/^\d+([.,]\d+)?$/.test(s)) {
    const serial = parseFloat(s.replace(',', '.'));
    if (!isNaN(serial) && serial >= 1 && serial < 1000000) {
      const d = sapDateFromExcelSerial(serial);
      if (d) return d;
    }
  }
  return null;
}

function isSapHeaderAtCol(headerRow, colIdx, field) {
  const h = normCol(headerRow?.[colIdx]);
  if (!h) return false;
  return SAP_ALIASES[field].some(alias => h === alias || h.includes(alias) || alias.includes(h));
}

function looksLikeSapNfCell(v) {
  if (v === null || v === undefined || v === '') return false;
  const key = normNFKey(v);
  return key.length >= 4 && key.length <= 12;
}

/** Max plausible NF billing amount in ZFACT warehouse exports (R$). */
const SAP_VALOR_MAX = 5_000_000;
/** Near-equal Unilog vs SAP (cent rounding) — do not show / flag as Δ. */
const SAP_VALOR_NEAR_EPS = 0.05;

function hasSapValorFormatting(v) {
  const raw = String(v).trim();
  if (!raw) return false;
  if (/R\$/i.test(raw) || SAP_CURRENCY_SUFFIX_RE.test(raw)) return true;
  const s = raw.replace(/[\s\u00a0\u202f]/g, '');
  return /^R\$/i.test(s) || s.includes(',') || SAP_CURRENCY_SUFFIX_RE.test(s);
}

/** Reject SAP doc entry / NF identifiers mistaken for monetary valor (no R$/comma/currency). */
function looksLikeSapDocOrNfNumber(v) {
  if (v === null || v === undefined || v === '') return false;
  if (hasSapValorFormatting(v)) return false;
  const key = normNFKey(v);
  if (key.length >= 8) return true;
  const s = String(v).trim().replace(/[\s\u00a0\u202f]/g, '').replace(/^R\$/i, '');
  if (/^\d{7,}$/.test(s)) return true;
  if (typeof v === 'number' && Number.isInteger(v) && Math.abs(v) >= 1_000_000) return true;
  return false;
}

/** Parse NF monetary values from SAP/ZFACT exports (BR format, R$, "N BRL", thousands). */
function parseSapNum(v) {
  if (v === null || v === undefined || v === '') return 0;
  if (typeof v === 'number' && Number.isFinite(v)) return v;
  let s = String(v).trim().replace(/[\s\u00a0\u202f]/g, '');
  if (!s || s === '-') return 0;
  s = s.replace(/^R\$/i, '');
  s = s.replace(SAP_CURRENCY_SUFFIX_RE, '');
  if (!s || s === '-') return 0;
  if (s.includes(',')) {
    const n = parseFloat(s.replace(/\./g, '').replace(',', '.'));
    return Number.isFinite(n) ? n : 0;
  }
  if (s.includes('.')) {
    const parts = s.split('.');
    if (parts.length > 2) {
      const n = parseFloat(s.replace(/\./g, ''));
      return Number.isFinite(n) ? n : 0;
    }
    const intPart = parts[0];
    const fracPart = parts[1] || '';
    if (!fracPart || /^0+$/.test(fracPart)) {
      const n = parseFloat(intPart);
      return Number.isFinite(n) ? n : 0;
    }
    if (intPart !== '0' && fracPart.length === 3 && intPart.length >= 1 && intPart.length <= 3) {
      const n = parseFloat(intPart + fracPart);
      if (Number.isFinite(n)) return n;
    }
    const n = parseFloat(s);
    return Number.isFinite(n) ? n : 0;
  }
  const n = parseFloat(s);
  return Number.isFinite(n) ? n : 0;
}

function looksLikeSapValorCell(v, opts = {}) {
  if (v === null || v === undefined || v === '') return false;
  const n = parseSapNum(v);
  if (n === 0 || Math.abs(n) > SAP_VALOR_MAX) return false;
  if (looksLikeSapDocOrNfNumber(v)) return false;
  const s = String(v).trim().replace(/[\s\u00a0\u202f]/g, '');
  if (/^R\$/i.test(s) || s.includes(',') || SAP_CURRENCY_SUFFIX_RE.test(s) || SAP_CURRENCY_SUFFIX_RE.test(String(v))) {
    return true;
  }
  // Valor bruto column (header / ZFACT col N): accept whole reais stored as integers
  // (e.g. NF 99642 TIMOR R$786 — Excel serial 786 was dropped, sum became 1977 not 2763).
  if (opts.trustColumn) {
    if (typeof v === 'number' && Number.isInteger(v) && v >= 1e9) return false;
    return true;
  }
  // Heuristic column scan only: reject bare 1–3 digit integers (likely qty, not R$).
  if (/^\d{1,3}$/.test(s) && n < 1000) return false;
  return n >= 10 || s.includes('.') || (typeof v === 'number' && !Number.isInteger(v));
}

/** True when cell looks like SAP currency export "4 992,26 BRL". */
function looksLikeSapCurrencyAmount(v) {
  if (v === null || v === undefined || v === '') return false;
  const raw = String(v).trim();
  if (!SAP_CURRENCY_SUFFIX_RE.test(raw) && !/^R\$/i.test(raw)) return false;
  return looksLikeSapValorCell(v, { trustColumn: true });
}

/** Console self-check for SAP valor heuristics — run once at module load. */
function _debugSapValorSamples() {
  const accept = [
    [43200, true],
    ['43.200,00', true],
    ['43200', true],
    [1234.56, true],
    ['1.234,56', true],
    [999999, true],
    [786, true],
    ['786,00', true],
    [-6000, true],
    ['-6.000,00', true],
    ['-6000,00', true],
    ['4 992,26 BRL', true],
    ['4\u00a0992,26 BRL', true],
    ['4992,26BRL', true]
  ];
  const reject = [
    [9540067078, false],
    ['9540067078', false],
    ['9.540.067.078,00', false],
    [9540067312, false],
    [9540067546, false],
    [0, false],
    ['', false],
    ['0,00', false],
    ['0,00 BRL', false]
  ];
  const all = [...accept, ...reject];
  const mismatches = all.filter(([v, exp]) => looksLikeSapValorCell(v, { trustColumn: true }) !== exp);
  if (mismatches.length) {
    console.warn('[SAP valor] sample mismatches:', mismatches.map(([v, exp]) => ({
      v, expected: exp, got: looksLikeSapValorCell(v, { trustColumn: true }), parsed: parseSapNum(v)
    })));
  } else {
    console.debug('[SAP valor] samples OK:', accept.length + reject.length, 'cases');
  }
  const brlOk = Math.abs(parseSapNum('4 992,26 BRL') - 4992.26) < 0.001
    && Math.abs(parseSapNum('4\u00a0992,26 BRL') - 4992.26) < 0.001;
  if (!brlOk) console.warn('[SAP valor] BRL parse failed', parseSapNum('4 992,26 BRL'));
}
_debugSapValorSamples();

/** ZFACT: prefer col AP Val.total incl.imp.; never Valor Líquido (AI/J); bruto N only as line fallback. */
function pickSapValorFromLine(line, colIdx, headerRow) {
  const idx = colIdx || activeSapColIdx;
  if (!idx || !Array.isArray(line)) return { line: null, doc: null };

  const headerValor = resolveSapValorColFromHeader(headerRow);
  const out = { line: null, doc: null, fromInclImp: false };
  const nfKey = normNFKey(line[idx.nf]);
  const isSameNf = (v) => nfKey && normNFKey(v) === nfKey;
  const colExcluded = (j) => {
    if (headerRow && sapHeaderIsExcluded(headerRow[j])) return true;
    // Classic ZFACT layout without usable headers: col J = líquido (not NF total).
    if ((!headerRow || !headerRow.length) && j === SAP_ZFACT_LIQUIDO_COL) return true;
    return false;
  };

  const tryLine = (v) => {
    if (v != null && v !== '' && !isSameNf(v) && looksLikeSapValorCell(v, { trustColumn: true })) {
      out.line = v;
    }
  };
  const tryDoc = (v) => {
    if (v != null && v !== '' && !isSameNf(v) && looksLikeSapValorCell(v, { trustColumn: true })) {
      out.doc = v;
    }
  };

  // Prefer Unilog-matching doc total (AP / Val.total incl.imp.) before line bruto.
  if (headerValor.docCol != null && !colExcluded(headerValor.docCol)) {
    tryDoc(line[headerValor.docCol]);
    if (out.doc != null && headerRow && isSapTotalInclImpHeader(headerRow[headerValor.docCol])) {
      out.fromInclImp = true;
    }
  }
  if (!out.doc && line.length > SAP_ZFACT_TOTAL_INCL_IMP_COL && !colExcluded(SAP_ZFACT_TOTAL_INCL_IMP_COL)) {
    const apHdr = headerRow?.[SAP_ZFACT_TOTAL_INCL_IMP_COL];
    if (!headerRow?.length || isSapTotalInclImpHeader(apHdr)) {
      tryDoc(line[SAP_ZFACT_TOTAL_INCL_IMP_COL]);
      if (out.doc != null) out.fromInclImp = true;
    }
  }

  if (headerValor.lineCol != null && !colExcluded(headerValor.lineCol)) tryLine(line[headerValor.lineCol]);

  // Hardcoded col N only when it actually holds a non-zero amount (wide exports shift columns).
  if (!out.line && line.length > SAP_ZFACT_BRUTO_COL && !colExcluded(SAP_ZFACT_BRUTO_COL)) {
    tryLine(line[SAP_ZFACT_BRUTO_COL]);
  }

  if (!out.line && idx.valorNF != null && idx.valorNF !== headerValor.docCol && !colExcluded(idx.valorNF)) {
    tryLine(line[idx.valorNF]);
  }

  // SAP GUI exports often put the NF total as "4 992,26 BRL" without a matching header alias.
  // Prefer the largest currency cell (doc face), not a smaller net/partial BRL earlier in the row.
  if (!out.doc) {
    let best = null;
    let bestAbs = 0;
    for (let j = 0; j < line.length; j++) {
      if (colExcluded(j)) continue;
      const cell = line[j];
      if (!looksLikeSapCurrencyAmount(cell) || isSameNf(cell)) continue;
      const abs = Math.abs(parseSapNum(cell));
      if (abs > bestAbs) {
        bestAbs = abs;
        best = cell;
      }
    }
    if (best != null) tryDoc(best);
  }

  // When line bruto is missing/zero but a repeating currency doc total exists, keep doc only.
  if (out.line && out.doc && sapValoresClose(parseSapNum(out.line), parseSapNum(out.doc))) out.line = null;
  return out;
}

(function _debugPickSapValorWideRow() {
  const wideLine = new Array(20).fill(null);
  wideLine[1] = 'CENCOSUD BRASIL COMERCIAL S.A';
  wideLine[2] = '07/07/2026';
  wideLine[3] = '100796';
  wideLine[9] = '354,45'; // Valor Líquido (col J) — must NOT become NF total
  wideLine[13] = '0,00';
  wideLine[14] = '0,00';
  wideLine[15] = '354,45';
  wideLine[17] = '4 992,26 BRL';
  const picked = pickSapValorFromLine(wideLine, { cliente: 1, dtEmissao: 2, nf: 3, valorNF: 13 }, []);
  const pickedDoc = parseSapNum(picked.doc);
  if (Math.abs(pickedDoc - 4992.26) > 0.01) {
    console.warn('[SAP valor] wide-row BRL doc pick failed', picked, pickedDoc);
  } else {
    console.debug('[SAP valor] wide-row BRL doc pick OK', pickedDoc);
  }
  // Headered ZFACT: Valor Líquido + Valor Bruto — always prefer bruto / BRL doc, never líquido.
  const hdr = new Array(20).fill(null);
  hdr[1] = 'Cliente'; hdr[2] = 'Dt.emissão'; hdr[3] = 'Nota Fiscal';
  hdr[9] = 'Valor Líquido'; hdr[13] = 'Valor Bruto'; hdr[17] = 'Valor em BRL';
  const lineBruto = new Array(20).fill(null);
  lineBruto[1] = 'CLIENTE X'; lineBruto[2] = '01/05/2026'; lineBruto[3] = '99635';
  lineBruto[9] = '40.000,00'; lineBruto[13] = '49.937,37'; lineBruto[17] = '49 937,37 BRL';
  const pickedHdr = pickSapValorFromLine(lineBruto, { cliente: 1, dtEmissao: 2, nf: 3, valorNF: 13 }, hdr);
  const lineN = parseSapNum(pickedHdr.line);
  const docN = parseSapNum(pickedHdr.doc);
  const liquidoUsed = Math.abs(lineN - 40000) < 0.01 && Math.abs(docN - 49937.37) > 0.01;
  if (liquidoUsed || (Math.abs(lineN - 49937.37) > 0.01 && Math.abs(docN - 49937.37) > 0.01)) {
    console.warn('[SAP valor] líquido trap — expected bruto/doc 49937.37, got', pickedHdr, lineN, docN);
  } else {
    console.debug('[SAP valor] líquido trap OK', { line: lineN, doc: docN });
  }
  const resolved = resolveSapValorColFromHeader(hdr);
  if (resolved.lineCol !== 13) {
    console.warn('[SAP valor] bruto header col expected 13, got', resolved);
  }
  // NF 100934 / ZFACT NFe: AI Valor líquido 6951.56 ≠ Unilog; AP Val.total incl.imp. 6673.50 matches.
  const hdrAp = new Array(45).fill(null);
  hdrAp[0] = 'Nº da nota fiscal eletrônica';
  hdrAp[14] = 'Nome';
  hdrAp[24] = 'Material';
  hdrAp[34] = 'Valor líquido';
  hdrAp[41] = 'Val.total incl.imp.';
  const line100934 = new Array(45).fill(null);
  line100934[0] = '100934';
  line100934[14] = 'CLIENTE Y';
  line100934[24] = '7801547';
  line100934[34] = '6 951,56';
  line100934[41] = '6 673,50';
  const pickedAp = pickSapValorFromLine(line100934, { cliente: 14, dtEmissao: 43, nf: 0, valorNF: 41 }, hdrAp);
  const apDoc = parseSapNum(pickedAp.doc);
  const apLine = parseSapNum(pickedAp.line);
  const resolvedAp = resolveSapValorColFromHeader(hdrAp);
  if (resolvedAp.docCol !== 41 || Math.abs(apDoc - 6673.5) > 0.01 || Math.abs(apLine - 6951.56) < 0.01) {
    console.warn('[SAP valor] AP/Val.total trap — expected doc 6673.50 not líquido 6951.56, got',
      { resolvedAp, pickedAp, apDoc, apLine });
  } else {
    console.debug('[SAP valor] AP/Val.total incl.imp. OK', apDoc);
  }
})();

function looksLikeSapDataRow(line, colIdx) {
  const idx = colIdx || activeSapColIdx;
  if (!Array.isArray(line) || line.length <= idx.nf) return false;
  if (!looksLikeSapNfCell(line[idx.nf])) return false;
  const cliente = line[idx.cliente];
  const dtRaw = line[idx.dtEmissao];
  const hasCliente = cliente !== null && cliente !== undefined && String(cliente).trim() !== '';
  const hasDate = !!parseSapBrDate(dtRaw);
  return hasCliente || hasDate;
}

function hasSapPositionalCols(line, colIdx) {
  const idx = colIdx || activeSapColIdx;
  if (!Array.isArray(line) || line.length <= idx.nf) return false;
  return looksLikeSapNfCell(line[idx.nf]);
}

function applySapColPositionalFallback(row, line, headerRow, standardLayout, colIdx) {
  const idx = colIdx || activeSapColIdx;
  if (!line || !hasSapPositionalCols(line, idx)) return row;

  const nf = line[idx.nf];
  const cliente = line[idx.cliente];
  const dtRaw = line[idx.dtEmissao];
  const picked = pickSapValorFromLine(line, idx, headerRow);

  if (nf !== null && nf !== undefined && String(nf).trim() !== '') row.nf = nf;
  if (cliente !== null && cliente !== undefined && String(cliente).trim() !== '') {
    row.cliente = String(cliente).trim();
  }
  const parsed = parseSapBrDate(dtRaw);
  if (parsed) {
    row.dtEmissao = parsed;
    row._sapDateSource = 'colC';
  }
  if (picked.line != null && picked.line !== '') {
    const dupDoc = row.valorDoc != null && row.valorDoc !== ''
      && sapValoresClose(sapParsedValor(picked.line), sapParsedValor(row.valorDoc));
    if (!dupDoc && (!row.valorLine || !looksLikeSapValorCell(row.valorLine, { trustColumn: true }))) {
      row.valorLine = picked.line;
    }
  }
  if (picked.doc != null && picked.doc !== '') {
    if (!row.valorDoc || !looksLikeSapValorCell(row.valorDoc, { trustColumn: true })) row.valorDoc = picked.doc;
    if (picked.fromInclImp) row.docFromInclImp = true;
  }
  // Doc total (AP) is the Unilog-matching NF value — prefer over line bruto.
  row.valorNF = row.valorDoc ?? row.valorLine ?? row.valorNF;
  row._sapPositionalLayout = true;
  return row;
}

function isStandardSapNfLayout(headerRow, sampleRows, colIdx) {
  const idx = colIdx || activeSapColIdx;
  if (headerRow &&
      isSapHeaderAtCol(headerRow, idx.cliente, 'cliente') &&
      isSapHeaderAtCol(headerRow, idx.dtEmissao, 'dtEmissao') &&
      isSapHeaderAtCol(headerRow, idx.nf, 'nf')) return true;
  let hits = 0;
  for (const line of (sampleRows || []).slice(0, 5)) {
    if (looksLikeSapDataRow(line, idx)) hits++;
  }
  return hits >= 2;
}

function countParseableSapDatesInCol(dataLines, col, sample = 20) {
  if (col == null || col < 0) return 0;
  let n = 0;
  for (const line of (dataLines || []).slice(0, sample)) {
    if (parseSapBrDate(line?.[col])) n++;
  }
  return n;
}

/**
 * Wide ZFACT NFe: header "Data de criação" may sit on AQ while Excel serials are on AR.
 * Prefer the column (header / neighbour / scan) with the most parseable dates.
 */
function resolveSapDtEmissaoCol(headerRow, dataLines) {
  let hdrCol = null;
  (headerRow || []).forEach((h, j) => {
    if (hdrCol == null && isSapHeaderAtCol(headerRow, j, 'dtEmissao')) hdrCol = j;
  });
  const candidates = new Set();
  if (hdrCol != null) {
    candidates.add(hdrCol);
    if (hdrCol + 1 < 80) candidates.add(hdrCol + 1);
    if (hdrCol - 1 >= 0) candidates.add(hdrCol - 1);
  }
  candidates.add(2);  // classic col C
  candidates.add(43); // wide ZFACT AR (Data/criação serials)
  let best = hdrCol != null ? hdrCol : 2;
  let bestN = countParseableSapDatesInCol(dataLines, best);
  candidates.forEach(c => {
    const n = countParseableSapDatesInCol(dataLines, c);
    if (n > bestN) { bestN = n; best = c; }
  });
  if (bestN < 3) {
    const width = Math.min(60, Math.max(0, ...(dataLines || []).slice(0, 8).map(l => (l && l.length) || 0)));
    for (let c = 0; c < width; c++) {
      const n = countParseableSapDatesInCol(dataLines, c);
      if (n > bestN) { bestN = n; best = c; }
    }
  }
  return best;
}

function resolveSapClienteColFromHeader(headerRow) {
  if (!headerRow || !headerRow.length) return null;
  let prefer = null;
  let weak = null;
  headerRow.forEach((hdr, j) => {
    const h = normCol(hdr);
    if (!h) return;
    if (prefer == null && (h === 'nome' || h === 'nome cliente' || h === 'cliente' || h === 'cardname')) prefer = j;
    if (weak == null && SAP_ALIASES.cliente.some(a => h === a || h.includes(a) || a.includes(h))) weak = j;
  });
  return prefer != null ? prefer : weak;
}

function scoreSapLayout(dataLines, colIdx, headerRow) {
  let hits = 0;
  let dateHits = 0;
  let valorHits = 0;
  for (const line of (dataLines || []).slice(0, 15)) {
    if (looksLikeSapDataRow(line, colIdx)) hits++;
    if (parseSapBrDate(line?.[colIdx.dtEmissao])) dateHits++;
    const v = pickSapValorFromLine(line, colIdx, headerRow);
    if (looksLikeSapValorCell(v.line || v.doc)) valorHits++;
  }
  // Date hits weigh heavily — B/C/D without dates must not beat wide AR layouts.
  return { hits, dateHits, valorHits, score: hits * 10 + dateHits * 25 + valorHits };
}

function finalizeSapColIdx(candidate, headerRow, dataLines, headerValor, headerNfCol, headerClienteCol) {
  const out = { ...candidate };
  if (headerNfCol != null) out.nf = headerNfCol;
  if (headerClienteCol != null) out.cliente = headerClienteCol;
  if (headerValor.docCol != null) out.valorNF = headerValor.docCol;
  else if (headerValor.lineCol != null && out.valorNF == null) out.valorNF = headerValor.lineCol;
  out.dtEmissao = resolveSapDtEmissaoCol(headerRow, dataLines);
  return out;
}

function resolveSapColIdx(headerRow, dataLines) {
  const headerValor = resolveSapValorColFromHeader(headerRow);
  const headerNfCol = resolveSapNfColFromHeader(headerRow);
  const headerClienteCol = resolveSapClienteColFromHeader(headerRow);
  const valorCol = headerValor.docCol ?? headerValor.lineCol ?? SAP_ZFACT_BRUTO_COL;
  const dtCol = resolveSapDtEmissaoCol(headerRow, dataLines);
  const layouts = [
    { cliente: headerClienteCol ?? 13, dtEmissao: dtCol, nf: headerNfCol ?? 21, valorNF: valorCol, label: 'wide ZFACT Nome/Data/Doc' },
    { cliente: 1, dtEmissao: 2, nf: 3, valorNF: valorCol, label: 'B/C/D + valor (ZFACT)' },
    { cliente: 1, dtEmissao: 2, nf: 3, valorNF: headerValor.lineCol ?? 4, label: 'B/C/D/E' },
    { cliente: 1, dtEmissao: 2, nf: 3, valorNF: headerValor.lineCol ?? 5, label: 'B/C/D/F' },
    { cliente: 1, dtEmissao: 2, nf: 3, valorNF: headerValor.lineCol ?? 6, label: 'B/C/D/G' },
    { cliente: 0, dtEmissao: 1, nf: 2, valorNF: headerValor.lineCol ?? 3, label: 'A/B/C/D' },
    { cliente: 2, dtEmissao: 3, nf: 4, valorNF: headerValor.lineCol ?? 5, label: 'C/D/E/F' },
    { cliente: 2, dtEmissao: 3, nf: 4, valorNF: headerValor.lineCol ?? 6, label: 'C/D/E/G' },
    { cliente: 13, dtEmissao: 43, nf: 21, valorNF: valorCol, label: 'N/AR/V (ZFACT NFe)' }
  ];
  for (const layout of layouts) {
    const nfCol = headerNfCol != null ? headerNfCol : layout.nf;
    const candidate = finalizeSapColIdx(
      { ...layout, nf: nfCol },
      headerRow, dataLines, headerValor, headerNfCol, headerClienteCol
    );
    if (headerRow &&
        isSapHeaderAtCol(headerRow, candidate.cliente, 'cliente') &&
        (isSapHeaderAtCol(headerRow, candidate.dtEmissao, 'dtEmissao')
          || isSapHeaderAtCol(headerRow, (candidate.dtEmissao || 1) - 1, 'dtEmissao')
          || countParseableSapDatesInCol(dataLines, candidate.dtEmissao) >= 3) &&
        (headerNfCol != null || isSapHeaderAtCol(headerRow, candidate.nf, 'nf'))) {
      console.debug('[SAP NF] Layout por cabeçalho:', candidate.label,
        `dtCol=${candidate.dtEmissao}`,
        headerNfCol != null ? `(NF col ${headerNfCol})` : '',
        headerValor.docCol != null ? `(Val.total/AP col ${headerValor.docCol})` : '',
        headerValor.lineCol != null ? `(valor bruto col ${headerValor.lineCol})` : '');
      return candidate;
    }
  }
  let best = finalizeSapColIdx(layouts[0], headerRow, dataLines, headerValor, headerNfCol, headerClienteCol);
  let bestResult = { hits: 0, dateHits: 0, valorHits: 0, score: 0 };
  for (const layout of layouts) {
    const candidate = finalizeSapColIdx(
      headerNfCol != null ? { ...layout, nf: headerNfCol } : layout,
      headerRow, dataLines, headerValor, headerNfCol, headerClienteCol
    );
    const r = scoreSapLayout(dataLines, candidate, headerRow);
    if (r.score > bestResult.score
      || (r.score === bestResult.score && r.dateHits > bestResult.dateHits)
      || (r.score === bestResult.score && r.dateHits === bestResult.dateHits && r.hits > bestResult.hits)) {
      bestResult = r;
      best = candidate;
    }
  }
  if (bestResult.hits >= 2 || (bestResult.hits >= 1 && bestResult.valorHits >= 1) || bestResult.dateHits >= 3) {
    console.debug('[SAP NF] Layout detectado por dados:', best.label,
      `(${bestResult.hits} linhas, ${bestResult.dateHits} datas, ${bestResult.valorHits} valores, dtCol=${best.dtEmissao})`);
    return best;
  }
  console.debug('[SAP NF] Layout padrão B/C/D (fallback) + dt scan');
  return finalizeSapColIdx({ ...SAP_COL_IDX_DEFAULT }, headerRow, dataLines, headerValor, headerNfCol, headerClienteCol);
}

function logSapRowDebug(line, row, idx, colIdx) {
  const c = colIdx || activeSapColIdx;
  const b = line?.[c.cliente];
  const dt = line?.[c.dtEmissao];
  const d = line?.[c.nf];
  console.debug(`[SAP NF] row ${idx + 1} raw B/C/D:`, b, dt, d,
    '→ parsed:', row?.cliente || '(vazio)', row?.dtEmissao || '(vazio)', row?.nf || '(vazio)');
}

function summarizeSapDateSources(rows) {
  const counts = {};
  rows.forEach(r => {
    const src = r._sapDateSource || (r._sapPositionalLayout ? 'colC' : 'alias');
    counts[src] = (counts[src] || 0) + 1;
  });
  return counts;
}

function parseSapSheetRows(sheet) {
  const raw = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: null });
  if (!raw.length) return { rows: [], headers: [] };

  let headerIdx = raw.findIndex(row => Array.isArray(row) && isSapHeaderRow(row));
  let dataStart = headerIdx >= 0 ? headerIdx + 1 : 0;
  let headerRow = headerIdx >= 0 ? (raw[headerIdx] || []) : [];

  if (headerIdx < 0 && (looksLikeSapDataRow(raw[0]) || hasSapPositionalCols(raw[0]))) {
    dataStart = 0;
    headerRow = [];
  } else if (headerIdx < 0) {
    headerIdx = 0;
    headerRow = raw[0] || [];
    dataStart = 1;
  }

  const headers = headerRow.map(h => String(h || '').trim()).filter(Boolean);
  const dataLines = [];
  for (let i = dataStart; i < raw.length; i++) {
    const line = raw[i];
    if (!Array.isArray(line) || line.every(c => c === null || c === undefined || c === '')) continue;
    dataLines.push(line);
  }

  activeSapColIdx = resolveSapColIdx(headerRow, dataLines);
  const standardLayout = isStandardSapNfLayout(headerRow, dataLines, activeSapColIdx);
  const hasMaterialCol = (headerRow || []).some(h => sapHeaderMatchesField(h, SAP_ALIASES.material));
  if (standardLayout) {
    console.debug('[SAP NF] Layout padrão: col. B=cliente, C=data emissão, D=nota fiscal');
  }

  const rows = [];
  for (let i = 0; i < dataLines.length; i++) {
    const line = dataLines[i];
    const obj = {};
    headerRow.forEach((h, j) => { if (h) obj[h] = line[j] ?? null; });
    let row = normalizeSapRow(obj);
    row._hasMaterialCol = hasMaterialCol;
    row = applySapColPositionalFallback(row, line, headerRow, standardLayout, activeSapColIdx);
    row = sanitizeSapRowValors(row);
    if (i < 3) logSapRowDebug(line, row, i, activeSapColIdx);
    rows.push(row);
  }
  return { rows, headers };
}

function normalizeSapRow(row) {
  const dtRaw = findSapField(row, 'dtEmissao');
  const valores = findSapValorFields(row);
  const materialRaw = findSapField(row, 'material');
  return {
    nf: findSapField(row, 'nf'),
    dtEmissao: parseSapBrDate(dtRaw),
    cliente: findSapField(row, 'cliente'),
    material: materialRaw != null && materialRaw !== '' ? String(materialRaw).trim() : '',
    valorLine: valores.line,
    valorDoc: valores.doc,
    valorNF: valores.primary,
    docFromInclImp: !!valores.fromInclImp
  };
}

function isHeaderRow(cells) {
  const normalized = cells.map(c => normCol(c));
  return FIELD_ALIASES.nf.some(alias => normalized.some(c => c === alias || c.includes(alias) || alias.includes(c)));
}

function isSapHeaderRow(cells) {
  const normalized = cells.map(c => normCol(c));
  return SAP_ALIASES.nf.some(alias => normalized.some(c => c === alias || c.includes(alias) || alias.includes(c)));
}

function isQtdCteHeader(hdr) {
  const h = normCol(hdr);
  if (!h) return true;
  if (h.includes('qtd') || h.includes('quant')) return true;
  return FIELD_ALIASES.qtdCte.some(a => h === a || h.includes(a) || a.includes(h));
}

function applyColEQtdFallback(row, line, headerRow) {
  const eHdr = headerRow?.[4];
  const eVal = line?.[4];
  if (eVal === null || eVal === undefined || eVal === '') return row;
  if (row.qtdCte !== null && row.qtdCte !== undefined && row.qtdCte !== '') return row;
  if (!isQtdCteHeader(eHdr)) return row;
  row.qtdCte = eVal;
  return row;
}

function parseSheetRows(sheet, normalizeFn, headerFn, rowHook) {
  const raw = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: null });
  if (!raw.length) return { rows: [], headers: [] };

  let headerIdx = raw.findIndex(row => Array.isArray(row) && headerFn(row));
  if (headerIdx < 0) headerIdx = 0;

  const headerRow = raw[headerIdx] || [];
  const headers = headerRow.map(h => String(h || '').trim()).filter(Boolean);
  const rows = [];
  for (let i = headerIdx + 1; i < raw.length; i++) {
    const line = raw[i];
    if (!Array.isArray(line) || line.every(c => c === null || c === undefined || c === '')) continue;
    const obj = {};
    headerRow.forEach((h, j) => { if (h) obj[h] = line[j] ?? null; });
    let row = normalizeFn(obj);
    if (rowHook) row = rowHook(row, line, headerRow);
    row = applyColEQtdFallback(row, line, headerRow);
    rows.push(row);
  }
  return { rows, headers };
}

function countValidRows(rows) {
  return rows.filter(r => r.nf !== null && r.nf !== undefined && String(r.nf).trim() !== '').length;
}

function loadRowsFromWorkbook(wb) {
  const preferred = ['Export', 'Dados', 'Data', 'Conciliacao', 'Conciliação', 'Board'];
  const names = [...new Set([...preferred.filter(n => wb.SheetNames.includes(n)), ...wb.SheetNames])];
  let best = { rows: [], sheetName: names[0], headers: [], valid: 0 };

  for (const name of names) {
    const parsed = parseSheetRows(wb.Sheets[name], normalizeRow, isHeaderRow);
    const valid = countValidRows(parsed.rows);
    if (valid > best.valid) best = { rows: parsed.rows, sheetName: name, headers: parsed.headers, valid };
  }
  return best;
}

function loadSapRowsFromWorkbook(wb) {
  const preferred = ['SAP', 'Notas', 'NFs', 'Export', 'Dados', 'Data'];
  const names = [...new Set([...preferred.filter(n => wb.SheetNames.includes(n)), ...wb.SheetNames])];
  let best = { rows: [], sheetName: names[0], headers: [], valid: 0 };

  for (const name of names) {
    const parsed = parseSapSheetRows(wb.Sheets[name]);
    const valid = countValidRows(parsed.rows);
    if (valid > best.valid) best = { rows: parsed.rows, sheetName: name, headers: parsed.headers, valid };
  }
  return best;
}

/** Skip header/subtotal rows when ZFACT has a material/item column. */
function sapRowIsBillableLine(r) {
  if (!r._hasMaterialCol) return true;
  return !!(r.material && String(r.material).trim());
}

function sapParsedValor(v) {
  if (!looksLikeSapValorCell(v, { trustColumn: true })) return 0;
  return parseSapNum(v);
}

/** Line-level valor bruto from ZFACT row — validated before aggregation. */
function sapRowLineValor(r) {
  return sapParsedValor(r.valorLine ?? (!r.valorDoc ? r.valorNF : null));
}

/** Doc-level NF total — same on every line; must not be summed across rows. */
function sapRowDocValor(r) {
  return sapParsedValor(r.valorDoc);
}

function sapValoresClose(a, b, eps = 0.01) {
  return Math.abs(a - b) < eps;
}

/** Drop valorLine when it duplicates valorDoc (doc total mistaken for line bruto). */
function sanitizeSapRowValors(r) {
  const doc = sapParsedValor(r.valorDoc);
  const line = sapParsedValor(r.valorLine);
  if (doc > 0 && line > 0 && sapValoresClose(line, doc)) r.valorLine = null;
  return r;
}

function finalizeSapNfValor(acc) {
  const vals = acc.lineVals || [];
  const lineSum = acc.lineSum;
  const doc = acc.docVal > 0 ? acc.docVal : 0;

  // FORCE: programmed ZFACT col "Val.total incl.imp." (AP) = Unilog face — once per NF.
  // Never lose to SUM(valor bruto) even when the gap is modest (NF 99977: 449796 vs 442314.49).
  if (acc.docFromInclImp && doc > 0) return doc;

  // Unilog "Valor NF" = invoice face (gross). ZFACT may expose:
  // - lineSum = SUM valor bruto (face) OR partial líquido lines
  // - docVal  = AP incl.imp. / repeating "N BRL" (often face, sometimes net without tax)
  // Rule: partial lines (sum << doc) → doc once (never SUM AP); modest bruto > net → lineSum.
  // NEVER sum identical repeating doc/face amounts × line count (NF 99977: 442k × 25 ≈ 11M).
  if (vals.length > 0) {
    const allIdentical = vals.every(v => sapValoresClose(v, vals[0]));
    const nearDocCount = doc > 0
      ? vals.filter(v => sapValoresClose(v, doc, Math.max(0.05, Math.abs(doc) * 0.002))).length
      : 0;

    // Doc total repeated as line bruto on every row — take once.
    if (allIdentical && doc > 0 && sapValoresClose(vals[0], doc)) return doc;
    if (nearDocCount >= 2 && nearDocCount === vals.length) return doc;

    if (doc > 0) {
      if (sapValoresClose(lineSum, doc, 0.05)) return doc;
      const ref = Math.max(Math.abs(doc), Math.abs(lineSum), 1);
      const gap = Math.abs(lineSum - doc) / ref;
      if (gap > 0.02) {
        // Partial líquido lines (e.g. 354+620 vs 4 992 BRL) → doc is the NF face.
        if (lineSum < doc) return doc;
        // Inflated: identical (or near-doc) "lines" summed ×N — take doc once.
        // Real bruto>net premium is small (NF 101267 ~6%); ×1.5+ is classic doc×lines bug.
        if (lineSum > doc * 1.5) {
          if (allIdentical || nearDocCount >= 2) return doc;
          if (lineSum > doc * 3) return doc;
        }
        // Bruto/line face > smaller net/BRL doc (NF 101267: 2259,34 vs 2121,44) → lineSum.
        return lineSum;
      }
    }

    // Identical values on every row without a usable doc — repeating face, take once.
    // Keep summing short material lists (2 equal billable lines / same-price SKUs).
    if (allIdentical && vals.length > 1) {
      if (!(acc.hasMaterialCol && vals.length <= 2)) return vals[0];
    }

    // ZFACT with material/item lines: SUM every billable line (even equal bruto / same SKU).
    if (acc.hasMaterialCol) return lineSum;

    return lineSum;
  }

  // Doc only (e.g. AP Val.total incl.imp. with líquido excluded from lines) — once, never sum.
  if (doc > 0) return doc;

  if (acc.fallbackVals.length) {
    const fb = acc.fallbackVals;
    // Repeating document-level fallback on every line — once, never sum.
    if (fb.every(v => sapValoresClose(v, fb[0]))) return fb[0];
    return Math.max(...fb);
  }
  return 0;
}

/** Among SAP candidates, prefer the amount closest to Unilog NF face (not líquido). */
function pickSapValorNearUnilog(sap, unilogVal) {
  if (!sap) return null;
  const u = num(unilogVal);
  const docN = num(sap.docVal);
  const valorN = num(sap.valorNF);

  // Programmed AP / Val.total incl.imp. — always wins (Unilog face).
  if (sap.docFromInclImp && docN > 0) return docN;
  // Doc matches Unilog within cent tolerance → Δ=0 candidate.
  if (u > 0 && docN > 0 && Math.abs(docN - u) <= SAP_VALOR_NEAR_EPS) return docN;

  // No trusted face (ghost scrubbed / empty AP) — do NOT invent from inflated lineSum.
  if (!(valorN > 0) && !(docN > 0)) return null;

  const candidates = [];
  const add = (v) => {
    const n = num(v);
    if (!(n > 0)) return;
    if (candidates.some(c => sapValoresClose(c, n))) return;
    candidates.push(n);
  };
  add(sap.valorNF);
  // lineSum only when we already have a usable valor/doc (never alone — resurrects ghosts).
  if (valorN > 0 || docN > 0) add(sap.lineSum);
  add(sap.docVal);
  if (!candidates.length) return sap.valorNF ?? null;
  if (!(u > 0)) return sap.valorNF ?? candidates[0];
  let best = candidates[0];
  let bestDiff = Math.abs(best - u);
  for (let i = 1; i < candidates.length; i++) {
    const c = candidates[i];
    const d = Math.abs(c - u);
    if (d < bestDiff - 1e-9) {
      best = c;
      bestDiff = d;
    }
  }
  // Inflated sum (doc×lines): if |sap| > 3×|unilog| and a once-doc candidate is near Unilog, use it.
  if (Math.abs(best) > 3 * Math.abs(u)) {
    let nearBest = null;
    let nearDiff = Infinity;
    for (const c of candidates) {
      if (Math.abs(c) > 3 * Math.abs(u)) continue;
      const d = Math.abs(c - u);
      if (d <= Math.abs(u) * 0.5 && d < nearDiff) {
        nearBest = c;
        nearDiff = d;
      }
    }
    if (nearBest != null) return nearBest;
  }
  return best;
}

const SAP_NF_DEBUG_KEYS = new Set(['99635', '99636', '99641', '99642', '99633', '18596', '2223', '18591', '99977']);

/** GROUP BY NF key → doc total (AP) once per NF; else SUM valor bruto of billable lines. */
function buildSapNfMap(rows) {
  const map = {};

  function ensureAcc(r, key) {
    if (!map[key]) {
      map[key] = {
        nf: r.nf,
        cliente: r.cliente ? String(r.cliente).trim() : '',
        dtEmissao: parseSapBrDate(r.dtEmissao),
        lineSum: 0,
        lineCount: 0,
        lineVals: [],
        docVal: 0,
        docFromInclImp: false,
        fallbackVals: [],
        hasMaterialCol: false,
        materialKeys: new Set()
      };
    }
    return map[key];
  }

  // Pass 1: doc total from every row (incl. NF header rows without material).
  rows.forEach(r => {
    r = sanitizeSapRowValors(r);
    const nf = r.nf;
    if (nf === null || nf === undefined || String(nf).trim() === '') return;
    const key = normNFKey(nf);
    if (!key) return;
    const docValor = sapRowDocValor(r);
    if (docValor > 0) {
      const acc = ensureAcc(r, key);
      acc.docVal = Math.max(acc.docVal, docValor);
      if (r.docFromInclImp) acc.docFromInclImp = true;
    }
  });

  rows.forEach(r => {
    r = sanitizeSapRowValors(r);
    const nf = r.nf;
    if (nf === null || nf === undefined || String(nf).trim() === '') return;
    if (!sapRowIsBillableLine(r)) return;
    const key = normNFKey(nf);
    if (!key) return;

    const lineValor = sapRowLineValor(r);
    const docValor = sapRowDocValor(r);
    const cliente = r.cliente ? String(r.cliente).trim() : '';
    const dtEmissao = parseSapBrDate(r.dtEmissao);

    const acc = ensureAcc(r, key);

    if (r._hasMaterialCol) acc.hasMaterialCol = true;
    if (r._hasMaterialCol && r.material) {
      const matKey = String(r.material).trim();
      if (matKey) acc.materialKeys.add(matKey);
    }

    if (docValor > 0) {
      acc.docVal = Math.max(acc.docVal, docValor);
      if (r.docFromInclImp) acc.docFromInclImp = true;
    }
    if (lineValor !== 0) {
      // Never accumulate a line that duplicates the NF doc total (repeats on every item row).
      const docRef = docValor > 0 ? docValor : acc.docVal;
      if (!(docRef > 0 && sapValoresClose(lineValor, docRef))) {
        acc.lineSum += lineValor;
        acc.lineCount++;
        acc.lineVals.push(lineValor);
      }
    } else if (!r.valorLine && !r.valorDoc && r.valorNF) {
      const fb = sapParsedValor(r.valorNF);
      if (fb > 0) acc.fallbackVals.push(fb);
    }

    if (!acc.cliente && cliente) acc.cliente = cliente;
    if (!acc.dtEmissao && dtEmissao) acc.dtEmissao = dtEmissao;
  });

  const multiLine = Object.values(map).filter(e => e.lineCount > 1).length;
  if (multiLine) {
    console.debug('[SAP NF] ZFACT agregação: %d NFs com várias linhas (valor bruto somado) de %d NFs únicas',
      multiLine, Object.keys(map).length);
  }

  Object.keys(map).forEach(key => {
    const acc = map[key];
    const valorNF = finalizeSapNfValor(acc);
    if (SAP_NF_DEBUG_KEYS.has(key)) {
      console.debug('[SAP NF] buildSapNfMap debug', key, {
        nf: acc.nf,
        lineCount: acc.lineCount,
        lineVals: acc.lineVals,
        lineSum: acc.lineSum,
        docVal: acc.docVal,
        fallbackVals: acc.fallbackVals,
        valorNF
      });
    }
    map[key] = {
      nf: acc.nf,
      cliente: acc.cliente,
      dtEmissao: acc.dtEmissao,
      valorNF,
      lineSum: acc.lineSum || 0,
      docVal: acc.docVal || 0,
      docFromInclImp: !!acc.docFromInclImp
    };
  });
  return map;
}

/** Console self-check — ZFACT aggregation must match Unilog NF total semantics. */
function _debugBuildSapNfMapAggregation() {
  const rows = [
    { nf: '97723', cliente: 'A', dtEmissao: '01/01/2025', valorLine: '1.000,00' },
    { nf: '97723-1', cliente: 'A', dtEmissao: '01/01/2025', valorLine: '2.500,50' },
    { nf: '88888', cliente: 'B', dtEmissao: '02/01/2025', valorLine: 9540067078 },
    { nf: '88888', cliente: 'B', dtEmissao: '02/01/2025', valorLine: '500,00' },
    { nf: '99999', cliente: 'C', dtEmissao: '03/01/2025', valorLine: '' },
    { nf: '99635', cliente: 'RALLU', dtEmissao: '01/05/2026', valorDoc: '49.937,37' },
    { nf: '99635', cliente: 'RALLU', dtEmissao: '01/05/2026', valorDoc: '49.937,37' },
    { nf: '99635', cliente: 'RALLU', dtEmissao: '01/05/2026', valorDoc: '49.937,37' },
    { nf: '99635', cliente: 'RALLU', dtEmissao: '01/05/2026', valorLine: '10.000,00' },
    { nf: '99635', cliente: 'RALLU', dtEmissao: '01/05/2026', valorLine: '20.000,00' },
    { nf: '99635', cliente: 'RALLU', dtEmissao: '01/05/2026', valorLine: '19.937,37' }
  ];
  const map = buildSapNfMap(rows);
  const mapDocOnly = buildSapNfMap([
    { nf: '99635', valorDoc: '49.937,37' },
    { nf: '99635', valorDoc: '49.937,37' },
    { nf: '99635', valorDoc: '49.937,37' }
  ]);
  const mapBrutoRepeat = buildSapNfMap([
    { nf: '99635', valorLine: '49.937,37' },
    { nf: '99635', valorLine: '49.937,37' },
    { nf: '99635', valorLine: '49.937,37' },
    { nf: '99635', valorLine: '49.937,37' }
  ]);
  const mapDupPositional = buildSapNfMap([
    { nf: '99635', valorLine: '49.937,37', valorDoc: '49.937,37' },
    { nf: '99635', valorLine: '49.937,37', valorDoc: '49.937,37' },
    { nf: '99635', valorLine: '49.937,37', valorDoc: '49.937,37' },
    { nf: '99635', valorLine: '49.937,37', valorDoc: '49.937,37' }
  ]);
  const mapLineDocSameRow = buildSapNfMap([
    { nf: '99635', valorLine: '10.000,00', valorDoc: '49.937,37' },
    { nf: '99635', valorLine: '20.000,00', valorDoc: '49.937,37' },
    { nf: '99635', valorLine: '19.937,37', valorDoc: '49.937,37' }
  ]);
  const mapInflatedRepeat = buildSapNfMap([
    { nf: '99635', valorLine: '49.937,37' },
    { nf: '99635', valorLine: '49.937,37' },
    { nf: '99635', valorLine: '49.937,37' },
    { nf: '99635', valorLine: '25.000,00' }
  ]);
  const map99635brutoZfact = buildSapNfMap([
    { nf: '000099635-2', _hasMaterialCol: true, material: 'SKU1', valorLine: '641,50' },
    { nf: '000099635-2', _hasMaterialCol: true, material: 'SKU2', valorLine: '1.453,33' },
    { nf: '000099635-2', _hasMaterialCol: true, material: 'SKU3', valorLine: '4.542,08' },
    { nf: '000099635-2', _hasMaterialCol: true, material: 'SKU4', valorLine: '43.300,46' }
  ]);
  const map99635feeLines = buildSapNfMap([
    { nf: '99635', _hasMaterialCol: true, material: 'SKU1', valorLine: '641,50' },
    { nf: '99635', _hasMaterialCol: true, material: 'SKU2', valorLine: '10.000,00' },
    { nf: '99635', _hasMaterialCol: true, material: 'SKU3', valorLine: '39.295,87' }
  ]);
  const map99636bruto = buildSapNfMap([
    { nf: '99636', _hasMaterialCol: true, material: 'SKU1', valorLine: '30.000,00' },
    { nf: '99636', _hasMaterialCol: true, material: 'SKU2', valorLine: '28.266,08' }
  ]);
  const map99636lineDoc = buildSapNfMap([
    { nf: '99636', _hasMaterialCol: true, material: 'SKU1', valorLine: '30.000,00', valorDoc: '58.266,08' },
    { nf: '99636', _hasMaterialCol: true, material: 'SKU2', valorLine: '28.266,08', valorDoc: '58.266,08' }
  ]);
  const map2223 = buildSapNfMap([
    { nf: '2223', material: 'X', valorLine: '12.345,67' }
  ]);
  const map18591 = buildSapNfMap([
    { nf: '000018591', material: 'Y', valorLine: '8.500,00' },
    { nf: '000018591', material: 'Z', valorLine: '1.200,50' }
  ]);
  const map99641 = buildSapNfMap([
    { nf: '000099641-2', _hasMaterialCol: true, material: '', valorLine: '0,00' },
    { nf: '000099641-2', _hasMaterialCol: true, material: 'SKU-A', valorLine: '331,90' },
    { nf: '000099641-2', _hasMaterialCol: true, material: 'SKU-B', valorLine: '331,90' }
  ]);
  const map99641sameMat = buildSapNfMap([
    { nf: '000099641-2', _hasMaterialCol: true, material: 'SKU-A', valorLine: '331,90' },
    { nf: '000099641-2', _hasMaterialCol: true, material: 'SKU-A', valorLine: '331,90' }
  ]);
  const map99642 = buildSapNfMap([
    { nf: '000099642-2', _hasMaterialCol: true, material: '7806814 CUBA', valorLine: '0,00' },
    { nf: '000099642-2', _hasMaterialCol: true, material: '7806814 CUBA', valorLine: 308.91 },
    { nf: '000099642-2', _hasMaterialCol: true, material: '7806814 CUBA', valorLine: 679.59 },
    { nf: '000099642-2', _hasMaterialCol: true, material: '7801734 COLÔMBIA', valorLine: '0,00' },
    { nf: '000099642-2', _hasMaterialCol: true, material: '7801734 COLÔMBIA', valorLine: 988.5 },
    { nf: '000099642-2', _hasMaterialCol: true, material: '7802415 TIMOR', valorLine: '0,00' },
    { nf: '000099642-2', _hasMaterialCol: true, material: '7802415 TIMOR', valorLine: 786 }
  ]);
  // NF 18596: doc 7079 (+11540) cancelled by doc 7310 (-11540); doc 7312 (+24346) is the NF total.
  const map18596 = buildSapNfMap([
    { nf: '000018596-004', _hasMaterialCol: true, material: 'SKU-A', valorLine: '11.540,00' },
    { nf: '000018596-004', _hasMaterialCol: true, material: 'SKU-A', valorLine: '-11.540,00' },
    { nf: '000018596-004', _hasMaterialCol: true, material: 'SKU-B', valorLine: '24.346,00' }
  ]);
  const map18596multi = buildSapNfMap([
    { nf: '000018596-004', _hasMaterialCol: true, material: 'M1', valorLine: '6.000,00' },
    { nf: '000018596-004', _hasMaterialCol: true, material: 'M2', valorLine: '6.000,00' },
    { nf: '000018596-004', _hasMaterialCol: true, material: 'M1', valorLine: '-6.000,00' },
    { nf: '000018596-004', _hasMaterialCol: true, material: 'M2', valorLine: '-6.000,00' },
    { nf: '000018596-004', _hasMaterialCol: true, material: 'M3', valorLine: '24.346,00' }
  ]);
  // NF 100796 / ZFACT: valor bruto cols are 0,00; NF total repeats as "4 992,26 BRL" (use once).
  const map100796brl = buildSapNfMap([
    { nf: '100796', _hasMaterialCol: true, material: 'DELTA Q', valorLine: '0,00', valorDoc: '4 992,26 BRL' },
    { nf: '100796', _hasMaterialCol: true, material: 'DELTA QH', valorLine: '0,00', valorDoc: '4 992,26 BRL' },
    { nf: '100796', _hasMaterialCol: true, material: 'COLOMBIA', valorLine: '0,00', valorDoc: '4\u00a0992,26 BRL' }
  ]);
  // Same NF: line nets present + repeating BRL doc total → sum lines (or doc if lines empty).
  const map100796lines = buildSapNfMap([
    { nf: '100796', _hasMaterialCol: true, material: 'A', valorLine: '354,45', valorDoc: '4 992,26 BRL' },
    { nf: '100796', _hasMaterialCol: true, material: 'B', valorLine: '620,29', valorDoc: '4 992,26 BRL' },
    { nf: '100796', _hasMaterialCol: true, material: 'C', valorLine: '4017,52', valorDoc: '4 992,26 BRL' }
  ]);
  // Partial líquido lines (≠ NF total) + BRL doc → must use doc once, not 354+620.
  const map100796partial = buildSapNfMap([
    { nf: '100796', _hasMaterialCol: true, material: 'DELTA Q', valorLine: '354,45', valorDoc: '4 992,26 BRL' },
    { nf: '100796', _hasMaterialCol: true, material: 'DELTA QH', valorLine: '620,29', valorDoc: '4 992,26 BRL' }
  ]);
  // NF 101267: bruto line face 2259,34 vs smaller net/BRL doc 2121,44 → prefer Unilog face (lineSum).
  const map101267 = buildSapNfMap([
    { nf: '101267', _hasMaterialCol: true, material: 'A', valorLine: '1.200,00', valorDoc: '2.121,44 BRL' },
    { nf: '101267', _hasMaterialCol: true, material: 'B', valorLine: '1.059,34', valorDoc: '2.121,44 BRL' }
  ]);
  const map101267netOnly = buildSapNfMap([
    { nf: '101267', _hasMaterialCol: true, material: 'A', valorLine: '1.060,72', valorDoc: '2.121,44 BRL' },
    { nf: '101267', _hasMaterialCol: true, material: 'B', valorLine: '1.060,72', valorDoc: '2.121,44 BRL' }
  ]);
  const ok97723 = Math.abs((map['97723']?.valorNF || 0) - 3500.5) < 0.01;
  const ok88888 = Math.abs((map['88888']?.valorNF || 0) - 500) < 0.01;
  const ok99999 = map['99999']?.valorNF === 0;
  const ok99635lines = Math.abs((map['99635']?.valorNF || 0) - 49937.37) < 0.01;
  const ok99635doc = Math.abs((mapDocOnly['99635']?.valorNF || 0) - 49937.37) < 0.01;
  const ok99635repeat = Math.abs((mapBrutoRepeat['99635']?.valorNF || 0) - 49937.37) < 0.01;
  const ok99635dupPos = Math.abs((mapDupPositional['99635']?.valorNF || 0) - 49937.37) < 0.01;
  const ok99635lineDoc = Math.abs((mapLineDocSameRow['99635']?.valorNF || 0) - 49937.37) < 0.01;
  const ok99635inflate = Math.abs((mapInflatedRepeat['99635']?.valorNF || 0) - 174812.11) < 0.01;
  const ok99635brutoZfact = Math.abs((map99635brutoZfact['99635']?.valorNF || 0) - 49937.37) < 0.01;
  const ok99635feeLines = Math.abs((map99635feeLines['99635']?.valorNF || 0) - 49937.37) < 0.01;
  const ok99636bruto = Math.abs((map99636bruto['99636']?.valorNF || 0) - 58266.08) < 0.01;
  const ok99636lineDoc = Math.abs((map99636lineDoc['99636']?.valorNF || 0) - 58266.08) < 0.01;
  const ok2223 = Math.abs((map2223['2223']?.valorNF || 0) - 12345.67) < 0.01;
  const ok18591 = Math.abs((map18591['18591']?.valorNF || 0) - 9700.5) < 0.01;
  const ok99641 = Math.abs((map99641['99641']?.valorNF || 0) - 663.8) < 0.01;
  const ok99641sameMat = Math.abs((map99641sameMat['99641']?.valorNF || 0) - 663.8) < 0.01;
  const ok99642 = Math.abs((map99642['99642']?.valorNF || 0) - 2763) < 0.01;
  const ok18596 = Math.abs((map18596['18596']?.valorNF || 0) - 24346) < 0.01;
  const ok18596multi = Math.abs((map18596multi['18596']?.valorNF || 0) - 24346) < 0.01;
  const ok100796brl = Math.abs((map100796brl['100796']?.valorNF || 0) - 4992.26) < 0.01;
  const ok100796lines = Math.abs((map100796lines['100796']?.valorNF || 0) - 4992.26) < 0.01;
  const ok100796partial = Math.abs((map100796partial['100796']?.valorNF || 0) - 4992.26) < 0.01;
  const map100934 = buildSapNfMap([normalizeSapRow({
    'Nº da nota fiscal eletrônica': '100934',
    Nome: 'CLIENTE Y',
    Material: '7801547',
    'Valor líquido': '6 951,56',
    'Val.total incl.imp.': '6 673,50'
  })]);
  const ok100934ap = Math.abs((map100934['100934']?.valorNF || 0) - 6673.5) < 0.01;
  // NF 99977: AP Val.total incl.imp. repeats on every item line — take once, never ×N.
  const rows99977 = [];
  for (let i = 0; i < 25; i++) {
    rows99977.push({
      nf: '99977',
      _hasMaterialCol: true,
      material: 'SKU-' + i,
      valorDoc: '442.314,49',
      docFromInclImp: true,
      valorLine: String(1000 + i * 10) + ',00'
    });
  }
  const map99977 = buildSapNfMap(rows99977);
  const ok99977apOnce = Math.abs((map99977['99977']?.valorNF || 0) - 442314.49) < 0.01;
  // Screenshot bug: Valor Bruto = full face on every material line (×25 → ~11M). Take once.
  const map99977brutoFaceRepeat = buildSapNfMap(Array.from({ length: 25 }, (_, i) => ({
    nf: '99977',
    _hasMaterialCol: true,
    material: 'SKU-' + i,
    valorLine: '442.314,49',
    valorDoc: '442.314,49',
    docFromInclImp: true
  })));
  const ok99977brutoFace = Math.abs((map99977brutoFaceRepeat['99977']?.valorNF || 0) - 442314.49) < 0.01;
  // Same pattern with slightly different repeating line face vs Unilog/doc (11244900/25 = 449796).
  const map99977lineInflate = buildSapNfMap(Array.from({ length: 25 }, (_, i) => ({
    nf: '99977',
    _hasMaterialCol: true,
    material: 'SKU-' + i,
    valorLine: '449.796,00',
    valorDoc: '442.314,49',
    docFromInclImp: true
  })));
  const ok99977lineInflate = Math.abs((map99977lineInflate['99977']?.valorNF || 0) - 442314.49) < 0.01;
  // CRITICAL: SUM(bruto)=449796 vs AP 442314.49 (gap ~1.7% < 2%) must still FORCE AP — not lineSum.
  const map99977modestGap = buildSapNfMap([
    { nf: '99977', _hasMaterialCol: true, material: 'A', valorLine: '200.000,00', valorDoc: '442 314,49', docFromInclImp: true },
    { nf: '99977', _hasMaterialCol: true, material: 'B', valorLine: '249.796,00', valorDoc: '442 314,49', docFromInclImp: true }
  ]);
  const ok99977modestGap = Math.abs((map99977modestGap['99977']?.valorNF || 0) - 442314.49) < 0.01
    && Math.abs((map99977modestGap['99977']?.lineSum || 0) - 449796) < 0.01;
  const near99977 = pickSapValorNearUnilog(
    { valorNF: 449796, lineSum: 449796, docVal: 442314.49, docFromInclImp: true },
    442314.49
  );
  const ok99977near = Math.abs((near99977 || 0) - 442314.49) < 0.01;
  // Space thousands in Val.total incl.imp. (Excel "442 314,49").
  const map99977space = buildSapNfMap(Array.from({ length: 3 }, (_, i) => normalizeSapRow({
    'Nº da nota fiscal eletrônica': '99977',
    Nome: 'ARC',
    Material: 'M' + i,
    'Valor Bruto': String(100000 + i * 1000) + ',00',
    'Val.total incl.imp.': '442 314,49'
  })));
  const ok99977space = Math.abs((map99977space['99977']?.valorNF || 0) - 442314.49) < 0.01
    && !!map99977space['99977']?.docFromInclImp;
  // Repeating face without doc column — still take once when ≥3 identical material lines.
  const map99977noDoc = buildSapNfMap(Array.from({ length: 25 }, (_, i) => ({
    nf: '99977',
    _hasMaterialCol: true,
    material: 'SKU-' + i,
    valorLine: '442.314,49'
  })));
  const ok99977noDoc = Math.abs((map99977noDoc['99977']?.valorNF || 0) - 442314.49) < 0.01;
  const map99977normalize = buildSapNfMap(Array.from({ length: 25 }, (_, i) => normalizeSapRow({
    'Nº da nota fiscal eletrônica': '99977',
    Nome: 'ARC TRANSPORTE',
    Material: 'MAT-' + i,
    'Valor Bruto': '1.000,00',
    'Val.total incl.imp.': '442.314,49'
  })));
  const ok99977norm = Math.abs((map99977normalize['99977']?.valorNF || 0) - 442314.49) < 0.01
    && !!map99977normalize['99977']?.docFromInclImp;
  // Header with "impostos" must still count as AP doc total (not excluded).
  const map99977imp = buildSapNfMap([normalizeSapRow({
    'Nº da nota fiscal eletrônica': '99977',
    Nome: 'ARC',
    Material: 'X',
    'Val.total incluindo impostos': '442.314,49'
  })]);
  const ok99977impHdr = Math.abs((map99977imp['99977']?.valorNF || 0) - 442314.49) < 0.01;
  const ok101267 = Math.abs((map101267['101267']?.valorNF || 0) - 2259.34) < 0.01;
  const near101267 = pickSapValorNearUnilog(
    { valorNF: 2121.44, lineSum: 2259.34, docVal: 2121.44 },
    2259.34
  );
  const ok101267near = Math.abs((near101267 || 0) - 2259.34) < 0.01;
  // When lineSum equals net doc, keep doc (no better face candidate in map alone).
  const ok101267netOnly = Math.abs((map101267netOnly['101267']?.valorNF || 0) - 2121.44) < 0.01;
  if (!ok97723 || !ok88888 || !ok99999 || !ok99635lines || !ok99635doc || !ok99635repeat || !ok99635dupPos
      || !ok99635lineDoc || !ok99635inflate || !ok99635brutoZfact || !ok99635feeLines || !ok99636bruto
      || !ok99636lineDoc || !ok2223 || !ok18591 || !ok99641 || !ok99641sameMat || !ok99642
      || !ok18596 || !ok18596multi || !ok100796brl || !ok100796lines || !ok100796partial || !ok100934ap
      || !ok99977apOnce || !ok99977brutoFace || !ok99977lineInflate || !ok99977modestGap || !ok99977near
      || !ok99977space || !ok99977noDoc || !ok99977norm || !ok99977impHdr
      || !ok101267 || !ok101267near || !ok101267netOnly) {
    console.warn('[SAP NF] buildSapNfMap aggregation mismatches:', {
      ok97723, got97723: map['97723']?.valorNF,
      ok88888, got88888: map['88888']?.valorNF,
      ok99999, got99999: map['99999']?.valorNF,
      ok99635lines, got99635lines: map['99635']?.valorNF,
      ok99635doc, got99635doc: mapDocOnly['99635']?.valorNF,
      ok99635repeat, got99635repeat: mapBrutoRepeat['99635']?.valorNF,
      ok99635dupPos, got99635dupPos: mapDupPositional['99635']?.valorNF,
      ok99635lineDoc, got99635lineDoc: mapLineDocSameRow['99635']?.valorNF,
      ok99635inflate, got99635inflate: mapInflatedRepeat['99635']?.valorNF,
      ok99635brutoZfact, got99635brutoZfact: map99635brutoZfact['99635']?.valorNF,
      ok99635feeLines, got99635feeLines: map99635feeLines['99635']?.valorNF,
      ok99636bruto, got99636bruto: map99636bruto['99636']?.valorNF,
      ok99636lineDoc, got99636lineDoc: map99636lineDoc['99636']?.valorNF,
      ok2223, got2223: map2223['2223']?.valorNF,
      ok18591, got18591: map18591['18591']?.valorNF,
      ok99641, got99641: map99641['99641']?.valorNF,
      ok99641sameMat, got99641sameMat: map99641sameMat['99641']?.valorNF,
      ok99642, got99642: map99642['99642']?.valorNF,
      ok18596, got18596: map18596['18596']?.valorNF,
      ok18596multi, got18596multi: map18596multi['18596']?.valorNF,
      ok100796brl, got100796brl: map100796brl['100796']?.valorNF,
      ok100796lines, got100796lines: map100796lines['100796']?.valorNF,
      ok100796partial, got100796partial: map100796partial['100796']?.valorNF,
      ok100934ap, got100934ap: map100934['100934']?.valorNF,
      ok99977apOnce, got99977: map99977['99977']?.valorNF,
      ok99977brutoFace, got99977brutoFace: map99977brutoFaceRepeat['99977']?.valorNF,
      ok99977lineInflate, got99977lineInflate: map99977lineInflate['99977']?.valorNF,
      ok99977modestGap, got99977modestGap: map99977modestGap['99977']?.valorNF,
      ok99977near, got99977near: near99977,
      ok99977space, got99977space: map99977space['99977']?.valorNF,
      ok99977noDoc, got99977noDoc: map99977noDoc['99977']?.valorNF,
      ok99977norm, got99977norm: map99977normalize['99977']?.valorNF,
      ok99977impHdr, got99977impHdr: map99977imp['99977']?.valorNF,
      ok101267, got101267: map101267['101267']?.valorNF,
      ok101267near, got101267near: near101267,
      ok101267netOnly, got101267netOnly: map101267netOnly['101267']?.valorNF
    });
  } else {
    console.debug('[SAP NF] buildSapNfMap aggregation OK');
  }

  // Ghost faces: same bruto-once on ≥3 NFs without AP must be scrubbed (screenshot 12 Δ).
  const ghostMap = {
    '99977': { valorNF: 449796, lineSum: 11244900, docVal: 0, docFromInclImp: false },
    '100070': { valorNF: 449796, lineSum: 9895512, docVal: 0, docFromInclImp: false },
    '100476': { valorNF: 449796, lineSum: 6297144, docVal: 0, docFromInclImp: false },
    '97767': { valorNF: 194644.25, lineSum: 4671462, docVal: 0, docFromInclImp: false },
    '97830': { valorNF: 194644.25, lineSum: 4671462, docVal: 0, docFromInclImp: false },
    '101466': { valorNF: 194644.25, lineSum: 8564347, docVal: 0, docFromInclImp: false },
    '100934': { valorNF: 6673.5, lineSum: 6673.5, docVal: 6673.5, docFromInclImp: true }
  };
  const nGhost = scrubSharedGhostSapFaces(ghostMap);
  const okGhostScrub = nGhost >= 6
    && parseSapNum(ghostMap['99977'].valorNF) === 0
    && parseSapNum(ghostMap['99977'].lineSum) === 0
    && parseSapNum(ghostMap['97767'].valorNF) === 0
    && parseSapNum(ghostMap['100934'].valorNF) === 6673.5;
  if (!okGhostScrub) console.warn('[SAP NF] ghost scrub failed', nGhost, ghostMap['99977'], ghostMap['100934']);

  // Unique NF repeating face without AP (lineSum = valor×N) must also clear.
  const alone = {
    '98019': { valorNF: 447886, lineSum: 8061948, docVal: 0, docFromInclImp: false }
  };
  const nAlone = scrubRepeatingNoApFaces(alone);
  const okAlone = nAlone === 1 && parseSapNum(alone['98019'].valorNF) === 0;
  if (!okAlone) console.warn('[SAP NF] repeating no-AP scrub failed', alone['98019']);

  // pick must not resurrect from lineSum when valorNF scrubbed.
  const nearGhost = pickSapValorNearUnilog(
    { valorNF: 0, lineSum: 11244900, docVal: 0, docFromInclImp: false },
    442314.49
  );
  const okNoResurrect = nearGhost == null;
  if (!okNoResurrect) console.warn('[SAP NF] lineSum resurrected scrubbed ghost', nearGhost);

  // FORCE refinalize from stored docVal when AP present but valorNF still bruto.
  const refMap = {
    '99977': { valorNF: 449796, lineSum: 449796, docVal: 442314.49, docFromInclImp: true }
  };
  const nRef = refinalizeSapMapFromStoredFields(refMap);
  const okRefinalize = nRef === 1 && Math.abs(parseSapNum(refMap['99977'].valorNF) - 442314.49) < 0.01;
  if (!okRefinalize) console.warn('[SAP NF] refinalize stored AP failed', refMap['99977']);
}
_debugBuildSapNfMapAggregation();

/** Relevant SAP vs Unilog NF value gap: abs diff > R$1 AND > 0.5% of the larger value. */
const SAP_VALOR_DIFF_MIN_ABS = 1.0;
const SAP_VALOR_DIFF_MIN_PCT = 0.005;

function isRelevantValorDiff(unilogVal, sapVal) {
  const u = num(unilogVal);
  const s = num(sapVal);
  const diff = Math.abs(s - u);
  if (diff <= SAP_VALOR_NEAR_EPS) return false;
  if (diff <= SAP_VALOR_DIFF_MIN_ABS) return false;
  const ref = Math.max(Math.abs(s), Math.abs(u), 1);
  return (diff / ref) > SAP_VALOR_DIFF_MIN_PCT;
}

/** Map object last seen non-empty — NFs are never deleted in place, so "loaded" holds until sapNfMap is reassigned. */
let _sapLoadedRef = null;

function isSapLoaded() {
  // Hot path (per CT-e row): enumerating a 30k+ NF map on every call froze Análise CT-e for ~20 s.
  if (_sapLoadedRef === sapNfMap) return true;
  if (!Object.keys(sapNfMap).length) return false;
  _sapLoadedRef = sapNfMap;
  return true;
}

function buildSapMissingReason(nf) {
  const parts = [
    'NF presente no Unilog mas não encontrada no export SAP (chave normalizada com série/zeros).'
  ];
  if (nf.nCte > 0 && nf.pago > 0) {
    parts.push(
      `Unilog emitiu ${nf.nCte} CT-e com ${fmtMoney(nf.pago)} pago — verificar se a NF existe no SAP ou se o CT-e está associado a NF errada/inexistente (ex.: transporte não realizado).`
    );
  } else if (nf.nCte > 0) {
    parts.push(
      `Unilog regista ${nf.nCte} CT-e sem valor pago — possível CT-e emitido sem transporte ou NF inexistente no SAP.`
    );
  } else {
    parts.push('Sem CT-e associado no Unilog — confirmar se a NF deveria existir no SAP.');
  }
  return parts.join(' ');
}

function applySapToNf(nf) {
  if (nf.valorUnilog === undefined || nf.valorUnilog === null) {
    nf.valorUnilog = num(nf.valorNF);
  }

  const sapLoaded = isSapLoaded();
  const sap = sapLoaded ? lookupSapEntry(nf.nf) : null;
  nf.sapFound = sapLoaded && !!sap;
  nf.sapMissing = sapLoaded && !sap;
  nf.sapAnomalyType = nf.sapMissing ? SAP_ANOMALY_TYPE : '';
  nf.sapAnomalyReason = nf.sapMissing ? buildSapMissingReason(nf) : '';

  if (!sap) {
    if (!String(nf.cliente || '').trim() && nf.destinatario) nf.cliente = String(nf.destinatario).trim();
    nf.valorSAP = null;
    nf.valorDiff = null;
    nf.sapValorMismatch = false;
    return nf;
  }

  if (sap.cliente) nf.cliente = sap.cliente;
  else if (!String(nf.cliente || '').trim() && nf.destinatario) nf.cliente = String(nf.destinatario).trim();

  // Keep quinzenal Data NF before SAP overwrite (month bucketing fallback)
  if (nf.dtNF && !nf.dtNFQz && !nf.dtSAP) {
    nf.dtNFQz = persistDateValue(nf.dtNF) || nf.dtNF;
  }
  const sapDt = parseSapBrDate(sap.dtEmissao);
  if (sapDt) {
    nf.dtSAP = sapDt;
    nf.dtNF = sapDt;
    delete nf.mesRef;
    delete nf.dtRef;
  }

  const unilogVal = nf.valorUnilog;
  nf.valorSAP = pickSapValorNearUnilog(sap, unilogVal);
  let sapVal = num(nf.valorSAP);

  // No usable SAP face (ghost scrubbed / empty AP) — NF exists but valor unknown; not a Δ.
  if (!(sapVal > 0)) {
    nf.valorSAP = null;
    nf.valorDiff = null;
    nf.sapValorMismatch = false;
    return nf;
  }

  // Stale cloud map safety: valorNF was SUM of repeating face × N lines (e.g. 442k×25≈11M).
  // Only deflate when AP/doc exists OR valorNF itself is the inflated sum — never invent face from bare lineSum.
  if (unilogVal > 0 && sapVal > unilogVal * 2.5 && (num(sap.docVal) > 0 || num(sap.valorNF) > unilogVal * 2.5)) {
    const ratio = sapVal / unilogVal;
    const nRep = Math.round(ratio);
    if (nRep >= 3 && nRep <= 100 && Math.abs(ratio - nRep) / nRep < 0.05) {
      const once = sapVal / nRep;
      console.warn('[SAP NF] deflated summed valor', nf.nf, sapVal, '÷', nRep, '→', once);
      sapVal = once;
      nf.valorSAP = once;
    }
  }

  if ((!nf.valorNF || nf.valorNF === 0) && sapVal) {
    nf.valorNF = sapVal;
    nf.pct = nf.valorNF > 0 ? nf.pago / nf.valorNF : 0;
    const esperadoBase = cteEsperado(nf.valorNF);
    const judged = (nf.nCte === 1 || nf.pagoCoalescedOnce) ? analyzeSingleCteMotivo(nf.pago, esperadoBase, nf.pct, nf.uf, nf.mesKey || nf.dtNF) : null;
    nf.esperado = esperadoBase;
    nf.esperadoBase = esperadoBase;
    if (judged?.tde || judged?.freteMin) {
      nf.tde = !!judged.tde;
      nf.freteMin = !!judged.freteMin;
      nf.freteMinExtra = num(judged.freteMinExtra);
      nf.freteMinUf = judged.freteMinUf || '';
      nf.freteMinBase = num(judged.freteMinBase);
      nf.status = 'ok';
      nf.motivo = judged.motivo;
    } else if (judged) {
      nf.tde = false;
      nf.freteMin = false;
      nf.freteMinExtra = 0;
      nf.status = judged.status;
      nf.motivo = judged.motivo;
    }
    settleAceite(nf);
  }

  const rawDiff = sapVal - unilogVal;
  // Cent-level rounding (4.992,25 vs 4.992,26) is not a SAP↔Unilog difference.
  if (Math.abs(rawDiff) <= SAP_VALOR_NEAR_EPS) {
    nf.valorDiff = 0;
    nf.sapValorMismatch = false;
  } else {
    nf.valorDiff = rawDiff;
    nf.sapValorMismatch = isRelevantValorDiff(unilogVal, sapVal);
  }

  return nf;
}

function applySapToList(list) {
  return list.map(nf => {
    applySapToNf(nf);
    return enrichNF(nf);
  });
}

function processArrayBufferCte(arrayBuffer, fileName, opts = {}) {
  try {
    const wb = readWorkbookFromArrayBuffer(arrayBuffer);
    const { rows, sheetName, headers } = loadRowsFromWorkbook(wb);
    if (!rows.length) {
      const msg = 'Nenhuma linha de dados encontrada. Folhas: ' + wb.SheetNames.join(', ');
      if (!opts.silent) {
        setLoadbar(msg, false);
        fteToastError(msg);
      }
      return false;
    }
    if (!opts.silent) setLoadbar('A ler ' + fileName + ' ...', false);
    processRows(rows, fileName, sheetName, headers, { source: 'conciliacao' });
    return true;
  } catch (err) {
    console.error(err);
    const msg = formatXlsxReadError(err, 'cte');
    if (!opts.silent) {
      setLoadbar(msg, true);
      fteToastError(msg);
    }
    return false;
  }
}

/** Async CT-e parse — yields during processRowsAsync so Processar e Guardar stays responsive. */
async function processArrayBufferCteAsync(arrayBuffer, fileName, opts = {}) {
  try {
    await fteYield('A ler Excel CT-e…');
    const wb = readWorkbookFromArrayBuffer(arrayBuffer);
    const { rows, sheetName, headers } = loadRowsFromWorkbook(wb);
    if (!rows.length) {
      const msg = 'Nenhuma linha de dados encontrada. Folhas: ' + wb.SheetNames.join(', ');
      if (!opts.silent) {
        setLoadbar(msg, false);
        fteToastError(msg);
      }
      return false;
    }
    if (!opts.silent) setLoadbar('A ler ' + fileName + ' ...', false);
    await processRowsAsync(rows, fileName, sheetName, headers, { source: 'conciliacao', autosave: opts.autosave });
    return true;
  } catch (err) {
    console.error(err);
    const msg = formatXlsxReadError(err, 'cte');
    if (!opts.silent) {
      setLoadbar(msg, true);
      fteToastError(msg);
    }
    return false;
  }
}

/** Merge SAP NF maps by normalized NF key — next overwrites; prev keys absent from next are kept. */
function mergeSapNfMaps(prev, next) {
  if (!next || !Object.keys(next).length) return prev && typeof prev === 'object' ? prev : {};
  if (!prev || !Object.keys(prev).length) return { ...next };
  const out = { ...prev };
  Object.keys(next).forEach(k => {
    const inc = next[k];
    const old = out[k];
    if (!old) {
      out[k] = inc;
      return;
    }
    const incValor = parseSapNum(inc?.valorNF);
    const oldValor = parseSapNum(old?.valorNF);
    const scrubbed = inc && Object.prototype.hasOwnProperty.call(inc, '_ghostFaceScrubbed');
    out[k] = {
      nf: inc?.nf != null && String(inc.nf).trim() !== '' ? inc.nf : old.nf,
      cliente: (inc?.cliente && String(inc.cliente).trim()) || old.cliente || '',
      // Never wipe a known emissão date with a blank incoming parse (wide ZFACT layout bugs).
      dtEmissao: inc?.dtEmissao || old.dtEmissao || null,
      // Ghost scrub sets valorNF=0 on purpose — do not resurrect old bogus face.
      valorNF: scrubbed ? 0 : (incValor > 0 ? inc.valorNF : (oldValor > 0 ? old.valorNF : (inc?.valorNF ?? old.valorNF))),
      lineSum: scrubbed ? 0 : (num(inc?.lineSum) > 0 ? inc.lineSum : (num(old?.lineSum) || 0)),
      docVal: num(inc?.docVal) > 0 ? inc.docVal : (num(old?.docVal) || 0),
      docFromInclImp: !!(inc?.docFromInclImp || old?.docFromInclImp)
    };
  });
  return out;
}

function trackSapMapSourceFile(fileName, nfCount) {
  const name = fileName || 'sap.xlsx';
  sapMapSourceFiles = [
    ...(sapMapSourceFiles || []).filter(f => f.fileName !== name),
    { fileName: name, nfCount: nfCount || 0, mergedAt: new Date().toISOString() }
  ];
}

function reviveSapNfMapEntry(e) {
  if (!e || typeof e !== 'object') return null;
  let dt = e.dtEmissao || null;
  if (dt && !(dt instanceof Date)) {
    dt = (typeof parseSapBrDate === 'function' ? parseSapBrDate(dt) : null)
      || (typeof dt === 'string' || typeof dt === 'number' ? new Date(dt) : null);
    if (dt && isNaN(dt.getTime())) dt = null;
  }
  return {
    nf: e.nf,
    cliente: e.cliente || '',
    dtEmissao: dt,
    valorNF: e.valorNF,
    lineSum: e.lineSum || 0,
    docVal: e.docVal || 0,
    docFromInclImp: !!e.docFromInclImp
  };
}

function reviveSapNfMap(raw) {
  const map = {};
  if (!raw || typeof raw !== 'object') return map;
  Object.keys(raw).forEach(k => {
    const entry = reviveSapNfMapEntry(raw[k]);
    if (entry) map[k] = entry;
  });
  return map;
}

/** Chunked revive — large accumulated SAP maps must not block the UI for seconds. */
async function reviveSapNfMapAsync(raw) {
  const map = {};
  if (!raw || typeof raw !== 'object') return map;
  const keys = Object.keys(raw);
  const CHUNK = 2500;
  for (let i = 0; i < keys.length; i += CHUNK) {
    const end = Math.min(i + CHUNK, keys.length);
    for (let j = i; j < end; j++) {
      const entry = reviveSapNfMapEntry(raw[keys[j]]);
      if (entry) map[keys[j]] = entry;
    }
    if (end < keys.length) await fteYield(`A indexar mapa SAP… ${end}/${keys.length}`);
  }
  return map;
}

function slimSapNfMapForPersist(map) {
  const out = {};
  Object.keys(map || {}).forEach(k => {
    const e = map[k];
    if (!e) return;
    let dt = e.dtEmissao || null;
    if (dt instanceof Date && !isNaN(dt.getTime())) dt = dateToYmd(dt) || dt.toISOString().slice(0, 10);
    else if (typeof dt === 'string' && /^\d{4}-\d{2}-\d{2}/.test(dt.trim())) dt = dt.trim().slice(0, 10);
    else if (dt != null && typeof dt !== 'string') {
      const parsed = parseSapBrDate(dt);
      dt = parsed ? (dateToYmd(parsed) || String(dt)) : String(dt);
    }
    out[k] = {
      nf: e.nf,
      cliente: e.cliente || '',
      dtEmissao: dt,
      valorNF: e.valorNF,
      lineSum: e.lineSum || 0,
      docVal: e.docVal || 0,
      docFromInclImp: !!e.docFromInclImp
    };
  });
  return out;
}

/** NF count of the legacy single-row map from its file name (`sap_nf_map_<N>.json`) — metadata only. */
async function fetchCloudSapMapNfCount() {
  if (typeof fetchExcelFileMeta !== 'function') return 0;
  try {
    const meta = await fetchExcelFileMeta([fteSapMapSlot()]);
    const m = String(meta?.[fteSapMapSlot()]?.file_name || '').match(/sap_nf_map_(\d+)\.json$/i);
    return m ? parseInt(m[1], 10) : 0;
  } catch (err) {
    console.warn('[fretes] sap map meta', err);
    return 0;
  }
}

/**
 * Merge the cloud accumulated map into RAM once per company (RAM wins on shared NFs).
 * Returns false only when a cloud map exists but could not be read — callers must then not persist.
 */
async function ensureCloudSapMapMerged() {
  const co = fteCompany();
  if (_sapMapCloudMergedCo === co) return true;
  await loadSavedSapNfMap(null, { silent: true, preferRam: true });
  return _sapMapCloudMergedCo === co;
}

/** FNV-1a 32-bit — detects unchanged month chunks so a merge only rewrites the months it touched. */
function fteHash32(s) {
  let h = 0x811c9dc5;
  for (let i = 0; i < s.length; i++) {
    h ^= s.charCodeAt(i);
    h = Math.imul(h, 0x01000193);
  }
  return (h >>> 0).toString(16);
}

function sapMapChunkKey(dt) {
  return typeof dt === 'string' && /^\d{4}-\d{2}/.test(dt) ? dt.slice(0, 7) : 'nodate';
}

function decodeExcelRecText(rec) {
  if (!rec?.file_data || typeof base64ToArrayBuffer !== 'function') return null;
  const b64 = rec.file_data;
  rec.file_data = null;
  return new TextDecoder().decode(base64ToArrayBuffer(b64));
}

async function fetchCloudSapManifest() {
  const meta = await fetchExcelFiles([fteSapMapIdxSlot()]);
  const text = decodeExcelRecText(meta[fteSapMapIdxSlot()]);
  return text ? JSON.parse(text) : null;
}

/**
 * Read the cloud SAP map in whichever format exists. Throws on network errors.
 * format 'chunks': v2 month rows (+ legacy row folded in when an old tab wrote it after migration).
 * format 'legacy': only the ≤ v1.8.110 single row — caller migrates by persisting.
 */
async function fetchCloudSapMapRaw() {
  const out = {
    format: null, raw: null, files: [], version: SAP_NF_MAP_PARSER_VERSION,
    hashes: {}, keys: {}, manifest: null, legacyRaw: null, legacyUploadedAt: null,
    needsPersist: false, label: ''
  };
  const allMeta = await fetchExcelFileMeta();
  const legacySlot = fteSapMapSlot();
  const idxSlot = fteSapMapIdxSlot();
  const legacyMeta = allMeta?.[legacySlot] || null;
  const chunkSlots = Object.keys(allMeta || {}).filter(s => s.startsWith(SAP_MAP_CHUNK_PREFIX)).sort();

  if (chunkSlots.length || allMeta?.[idxSlot]) {
    out.format = 'chunks';
    const slots = [idxSlot, ...chunkSlots];
    const groups = [];
    for (let i = 0; i < slots.length; i += 3) groups.push(slots.slice(i, i + 3));
    const recs = Object.assign({}, ...(await Promise.all(groups.map(g => fetchExcelFiles(g)))));
    const idxText = decodeExcelRecText(recs[idxSlot]);
    out.manifest = idxText ? JSON.parse(idxText) : null;
    const raw = {};
    const owner = {};
    let minVersion = SAP_NF_MAP_PARSER_VERSION;
    for (const slot of chunkSlots) {
      const text = decodeExcelRecText(recs[slot]);
      if (!text) throw new Error('mapa SAP: linha sem dados ' + slot);
      const chunk = slot.slice(SAP_MAP_CHUNK_PREFIX.length);
      const parsed = JSON.parse(text);
      const map = parsed?.map || {};
      out.hashes[chunk] = fteHash32(text);
      out.keys[chunk] = new Set(Object.keys(map));
      minVersion = Math.min(minVersion, Number(parsed?.version) || 1);
      Object.keys(map).forEach(k => {
        // An NF that moved month may sit in two rows after an interrupted write — keep the row matching its date.
        if (raw[k] && sapMapChunkKey(raw[k].dtEmissao) === owner[k]) return;
        raw[k] = map[k];
        owner[k] = chunk;
      });
      await fteYield();
    }
    out.raw = raw;
    out.version = minVersion;
    out.files = Array.isArray(out.manifest?.files) ? out.manifest.files : [];
    out.label = `${chunkSlots.length} mês(es)`;
    if (!out.manifest) out.needsPersist = true;
    const marker = out.manifest?.legacy?.uploadedAt || null;
    const legacyNewer = legacyMeta && (!out.manifest
      || !marker || new Date(legacyMeta.uploaded_at).getTime() > new Date(marker).getTime());
    if (legacyNewer) {
      // An old (≤ v1.8.110) tab wrote the legacy row after migration — fold its NFs in.
      const lrec = (await fetchExcelFiles([legacySlot]))[legacySlot];
      const parsed = parseSapNfMapFromRec(lrec);
      if (!parsed?.raw) throw new Error('mapa SAP: linha legada ilegível');
      out.legacyRaw = parsed.raw;
      const byName = new Map(out.files.map(f => [f.fileName, f]));
      (parsed.files || []).forEach(f => { if (f?.fileName && !byName.has(f.fileName)) byName.set(f.fileName, f); });
      out.files = [...byName.values()];
      out.legacyUploadedAt = legacyMeta.uploaded_at;
      out.needsPersist = true;
    } else {
      out.legacyUploadedAt = marker || legacyMeta?.uploaded_at || null;
    }
    return out;
  }

  if (legacyMeta) {
    const lrec = (await fetchExcelFiles([legacySlot]))[legacySlot];
    out.label = lrec?.file_name || legacySlot;
    out.format = 'unreadable';
    const parsed = parseSapNfMapFromRec(lrec);
    if (!parsed?.raw) return out;
    out.format = 'legacy';
    out.raw = parsed.raw;
    out.files = parsed.files || [];
    out.version = parsed.version || 1;
    out.legacyUploadedAt = legacyMeta.uploaded_at;
    out.needsPersist = true;
  }
  return out;
}

async function persistSapNfMap(map, opts = {}) {
  if (typeof upsertExcelBinary !== 'function') {
    if (!opts.silent) fteToastError('Persistência Excel indisponível — recarrega a página.');
    return false;
  }
  // The cloud map is the only ZFACT history: never write RAM over it before merging it in.
  const useRam = !map || map === sapNfMap;
  if (useRam) {
    const merged = await ensureCloudSapMapMerged();
    if (!merged) {
      console.error('[fretes] persist sap map ABORT — cloud map not merged into RAM', fteCompany());
      if (!opts.silent) fteToastError('Mapa SAP não gravado: não foi possível ler o mapa acumulado da cloud (evita perder meses).');
      return false;
    }
  }
  const co = fteCompany();
  const abort = (msg, ...log) => {
    console.error('[fretes] persist sap map ABORT —', ...log, co);
    if (!opts.silent) fteToastError('Mapa SAP não gravado: ' + msg);
    return false;
  };
  let cloudManifest;
  try {
    cloudManifest = await fetchCloudSapManifest();
    if (useRam && cloudManifest && cloudManifest.updatedAt !== _sapChunkState?.manifestUpdatedAt) {
      // Another tab/device saved after our load — fold its NFs in before writing.
      console.warn('[fretes] sap map changed in cloud since load — re-merging', co, cloudManifest.updatedAt);
      _sapMapCloudMergedCo = null;
      if (!(await ensureCloudSapMapMerged())) return abort('não foi possível reler o mapa da cloud.', 'cloud re-merge failed');
      cloudManifest = await fetchCloudSapManifest();
    }
  } catch (err) {
    return abort('não foi possível ler o índice do mapa na cloud.', 'manifest fetch', err);
  }
  if (fteCompany() !== co) return false;
  const m = useRam ? sapNfMap : map;
  const n = Object.keys(m || {}).length;
  if (!n) {
    console.warn('[fretes] persist sap map skip — empty');
    return false;
  }
  const cloudN = cloudManifest ? (Number(cloudManifest.total) || 0) : await fetchCloudSapMapNfCount();
  if (cloudN > n) {
    return abort(`a cloud tem ${cloudN} NFs e o novo só ${n} (nunca se removem NFs).`, 'would shrink total', cloudN, '→', n);
  }

  const slim = slimSapNfMapForPersist(m);
  const groups = {};
  Object.keys(slim).sort().forEach(k => {
    const c = sapMapChunkKey(slim[k].dtEmissao);
    (groups[c] || (groups[c] = {}))[k] = slim[k];
  });
  const state = _sapChunkState?.co === co ? _sapChunkState : { hashes: {}, keys: {} };
  // Months now empty (all their NFs changed date) are rewritten empty so restore never resurrects stale copies.
  Object.keys(state.keys || {}).forEach(c => { if (!groups[c]) groups[c] = {}; });
  Object.keys(cloudManifest?.chunks || {}).forEach(c => { if (!groups[c]) groups[c] = {}; });

  // Never shrink, per month: every NF stored in a cloud month must still exist (here or in another month).
  for (const c of Object.keys(groups)) {
    const loaded = state.keys?.[c];
    if (loaded) {
      for (const k of loaded) {
        if (!slim[k]) return abort(`a NF ${k} (${c}) desapareceria.`, 'would drop NF', k, c);
      }
    } else {
      const chunkCloudN = Number(cloudManifest?.chunks?.[c]?.n) || 0;
      const newN = Object.keys(groups[c]).length;
      if (chunkCloudN > newN) return abort(`o mês ${c} tem ${chunkCloudN} NFs na cloud e o novo só ${newN}.`, 'would shrink chunk', c, chunkCloudN, '→', newN);
    }
  }

  const version = SAP_NF_MAP_PARSER_VERSION;
  const chunkInfo = {};
  const writes = [];
  for (const c of Object.keys(groups).sort()) {
    const json = JSON.stringify({ format: SAP_MAP_FORMAT, version, chunk: c, map: groups[c] });
    const hash = fteHash32(json);
    const buf = new TextEncoder().encode(json).buffer;
    const nc = Object.keys(groups[c]).length;
    if (buf.byteLength > QZ_PERSIST_MAX_JSON_BYTES) {
      return abort(`o mês ${c} é demasiado grande (${fmtByteSize(buf.byteLength)}).`, 'chunk too large', c, buf.byteLength);
    }
    chunkInfo[c] = { n: nc, bytes: buf.byteLength, hash };
    const inCloud = !!(cloudManifest?.chunks?.[c] || state.hashes?.[c]);
    if (!(inCloud && state.hashes?.[c] === hash)) writes.push({ c, buf, n: nc, hash });
    await fteYield();
  }
  const files = sapMapSourceFiles || [];
  const legacyUploadedAt = (useRam ? state.legacyUploadedAt : null) || cloudManifest?.legacy?.uploadedAt || null;
  const manifestStale = !cloudManifest
    || (cloudManifest.legacy?.uploadedAt || null) !== legacyUploadedAt
    || JSON.stringify(cloudManifest.files || []) !== JSON.stringify(files)
    || Number(cloudManifest.version) !== version;
  if (!writes.length && !manifestStale) {
    console.log('[fretes] persist sap map — no month changed', co, n, 'NFs');
    return true;
  }
  const largest = Object.entries(chunkInfo).sort((a, b) => b[1].bytes - a[1].bytes)[0];
  console.log('[fretes] persist sap map', co, n, 'NFs ·', Object.keys(chunkInfo).length, 'month(s) ·',
    'writing', writes.map(w => w.c).join(',') || '(index only)',
    '· largest', largest?.[0], largest?.[1]?.bytes);
  try {
    for (const w of writes) {
      await upsertExcelBinary(fteSapMapChunkSlot(w.c), `sap_nf_map_${w.c}_${w.n}.json`, w.buf);
      state.hashes = state.hashes || {};
      state.hashes[w.c] = w.hash;
    }
    const manifest = {
      format: SAP_MAP_FORMAT,
      version,
      updatedAt: new Date().toISOString(),
      total: n,
      files,
      chunks: chunkInfo,
      legacy: {
        slot: fteSapMapSlot(),
        uploadedAt: legacyUploadedAt,
        migratedAt: cloudManifest?.legacy?.migratedAt || new Date().toISOString()
      }
    };
    await upsertExcelBinary(fteSapMapIdxSlot(), `sap_nf_map_idx_${n}.json`,
      new TextEncoder().encode(JSON.stringify(manifest)).buffer);
    if (useRam) {
      const keys = {};
      Object.keys(groups).forEach(c => { keys[c] = new Set(Object.keys(groups[c])); });
      _sapChunkState = {
        co,
        hashes: Object.fromEntries(Object.entries(chunkInfo).map(([c, i]) => [c, i.hash])),
        keys,
        manifestUpdatedAt: manifest.updatedAt,
        legacyUploadedAt
      };
    }
    console.log('[fretes] persist sap map ok', co, n, 'NFs', writes.length, 'month row(s) written');
    if (!opts.silent) fteToast(`Mapa SAP acumulado guardado (${n} NFs).`);
    return true;
  } catch (err) {
    console.error('[fretes] persist sap map', co, err);
    if (!opts.silent) {
      if (typeof isExcelFilesTableMissing === 'function' && isExcelFilesTableMissing(err)) {
        fteToastError('Tabela logistica_excel_files em falta no Supabase.');
      } else {
        fteToastError('Erro ao guardar mapa SAP: ' + (err.message || err));
      }
    }
    return false;
  }
}

function parseSapNfMapFromRec(rec) {
  if (!rec?.file_data || typeof base64ToArrayBuffer !== 'function') return null;
  try {
    const b64 = rec.file_data;
    rec.file_data = null;
    const buf = base64ToArrayBuffer(b64);
    const text = new TextDecoder().decode(buf);
    const parsed = JSON.parse(text);
    if (!parsed) return null;
    if (parsed.map && typeof parsed.map === 'object') {
      return {
        raw: parsed.map,
        files: Array.isArray(parsed.files) ? parsed.files : [],
        version: Number(parsed.version) || 1
      };
    }
    // Legacy: raw map object
    return { raw: parsed, files: [], version: 1 };
  } catch (err) {
    console.error('[fretes] parse sap map', err);
    return null;
  }
}

/**
 * Cloud JSON maps may still store SUM(repeating face)×lines from older parsers.
 * Deflate to once-per-NF when valor looks like unit×N (N=3..80). No Excel re-parse (OOM-safe).
 * Returns count of entries corrected.
 */
function sanitizeInflatedSapMapValors(map) {
  if (!map || typeof map !== 'object') return 0;
  let fixed = 0;
  const n99977 = parseSapNum(map['99977']?.valorNF);
  const fingerprint99977 = n99977 > 5_000_000 && Math.abs(n99977 - 11_244_900) < 1;
  Object.keys(map).forEach(k => {
    const e = map[k];
    if (!e) return;
    const v = parseSapNum(e.valorNF);
    const doc = parseSapNum(e.docVal);
    // Prefer stored AP / Val.total incl.imp. over a wrong inflated/deflated face.
    if (e.docFromInclImp && doc > 0 && Math.abs(v - doc) > SAP_VALOR_NEAR_EPS) {
      e.valorNF = doc;
      fixed++;
      return;
    }
    if (!(v > 500_000)) return;
    let unitOnce = 0;
    for (let n = 3; n <= 80; n++) {
      const unit = v / n;
      if (unit < 1000) break;
      if (unit > 2_000_000) continue;
      if (Math.abs(unit * n - v) < 0.05) {
        // Prefer whole-reais or cent-stable units (typical SAP exports).
        if (Math.abs(unit - Math.round(unit)) < 0.01 || Math.abs(unit * 100 - Math.round(unit * 100)) < 0.01) {
          unitOnce = unit;
          break;
        }
      }
    }
    if (unitOnce > 0) {
      // If we also have AP doc, prefer doc (449796 = 11244900/25 is a false face for NF 99977).
      if (doc > 0 && Math.abs(unitOnce - doc) > 1) {
        e.valorNF = doc;
        if (e.docFromInclImp == null) e.docFromInclImp = true;
      } else {
        e.valorNF = unitOnce;
      }
      fixed++;
    } else if (fingerprint99977 && k === '99977') {
      e.valorNF = doc > 0 ? doc : 0;
      fixed++;
    }
  });
  if (fixed) {
    console.warn('[fretes] sanitized', fixed, 'inflated SAP map valor(s) (SUM×lines → once)');
  }
  return fixed;
}

/**
 * FORCE re-finalize from stored map fields (no Excel): valorNF = docVal when AP/doc is reliable.
 * Covers stale packs where lineSum/bruto won before v8 FORCE, but docVal was persisted.
 */
function refinalizeSapMapFromStoredFields(map) {
  if (!map || typeof map !== 'object') return 0;
  let fixed = 0;
  Object.keys(map).forEach(k => {
    const e = map[k];
    if (!e) return;
    const doc = parseSapNum(e.docVal);
    const v = parseSapNum(e.valorNF);
    const ls = parseSapNum(e.lineSum);
    if (!(doc > 0)) return;
    const forceAp = !!e.docFromInclImp
      || (ls > 0 && ls > doc * 1.5)
      || (v > 0 && ls > 0 && sapValoresClose(v, ls) && Math.abs(v - doc) > SAP_VALOR_NEAR_EPS);
    if (!forceAp) return;
    if (Math.abs(v - doc) <= SAP_VALOR_NEAR_EPS) {
      if (!e.docFromInclImp) e.docFromInclImp = true;
      return;
    }
    e.valorNF = doc;
    e.docFromInclImp = true;
    fixed++;
  });
  if (fixed) console.warn('[fretes] refinalized', fixed, 'SAP map valor(s) from stored docVal/AP');
  return fixed;
}

/**
 * ZFACT rows without Val.total often leave the same bogus "face" (repeating bruto) on many NFs
 * (e.g. 449796 on 99977/100070/…, 194644.25 on 97767/97830/…). Those are not real NF totals —
 * clear valor so we do not invent SAP≠Unilog Δ. Keep cliente/dates (NF still "found").
 */
function scrubSharedGhostSapFaces(map, minShare = 3) {
  if (!map || typeof map !== 'object') return 0;
  const byFace = new Map();
  Object.keys(map).forEach(k => {
    const e = map[k];
    if (!e) return;
    const doc = parseSapNum(e.docVal);
    if (doc > 0 && e.docFromInclImp) return; // trusted AP
    const v = parseSapNum(e.valorNF);
    if (!(v > 1000)) return;
    const faceKey = String(Math.round(v * 100) / 100);
    if (!byFace.has(faceKey)) byFace.set(faceKey, []);
    byFace.get(faceKey).push(k);
  });
  let fixed = 0;
  byFace.forEach((keys, faceKey) => {
    if (keys.length < minShare) return;
    keys.forEach(k => {
      const e = map[k];
      if (!e) return;
      const doc = parseSapNum(e.docVal);
      if (doc > 0 && e.docFromInclImp) return;
      e.valorNF = 0;
      e.lineSum = 0; // prevent pickSapValorNearUnilog / ×N deflate from resurrecting the ghost
      e._ghostFaceScrubbed = parseSapNum(faceKey);
      fixed++;
    });
  });
  if (fixed) {
    console.warn('[fretes] scrubbed', fixed, 'shared ghost SAP face(s) (same valor on ≥' + minShare + ' NFs, no AP)');
  }
  return fixed;
}

/**
 * Even a unique NF can have unreliable face when there is no AP and lineSum = valorNF×N (N≥3):
 * classic repeating bruto-once without Val.total (e.g. NF 98019: 447886 × 18).
 */
function scrubRepeatingNoApFaces(map) {
  if (!map || typeof map !== 'object') return 0;
  let fixed = 0;
  Object.keys(map).forEach(k => {
    const e = map[k];
    if (!e) return;
    const doc = parseSapNum(e.docVal);
    if (doc > 0 && e.docFromInclImp) return;
    const v = parseSapNum(e.valorNF);
    const ls = parseSapNum(e.lineSum);
    // Older scrub left valorNF=0 but kept lineSum — clear so pick cannot resurrect.
    if (!(v > 0) && ls > 0) {
      e.lineSum = 0;
      fixed++;
      return;
    }
    if (!(v > 1000) || !(ls > v * 2.5)) return;
    const n = Math.round(ls / v);
    if (n < 3 || n > 200) return;
    if (Math.abs(ls - v * n) / ls > 0.02) return;
    e._ghostFaceScrubbed = v;
    e.valorNF = 0;
    e.lineSum = 0;
    fixed++;
  });
  if (fixed) {
    console.warn('[fretes] scrubbed', fixed, 'repeating no-AP SAP face(s) (lineSum≈valor×N)');
  }
  return fixed;
}

/** Run all OOM-safe map repairs. Returns total entries changed. */
function repairSapNfMapInPlace(map) {
  if (!map || typeof map !== 'object') return 0;
  const n1 = sanitizeInflatedSapMapValors(map);
  const n2 = refinalizeSapMapFromStoredFields(map);
  const n3 = scrubSharedGhostSapFaces(map);
  const n4 = scrubRepeatingNoApFaces(map);
  return n1 + n2 + n3 + n4;
}

/** Restore accumulated SAP map from cloud JSON (does not clear keys absent from Excel). */
async function loadSavedSapNfMap(meta, opts = {}) {
  if (typeof fetchExcelFiles !== 'function' || typeof fetchExcelFileMeta !== 'function') return false;
  try {
    const co = fteCompany();
    if (meta?.[fteSapMapSlot()]) meta[fteSapMapSlot()].file_data = null;
    await fteYield('A carregar mapa SAP…');
    const cloud = await fetchCloudSapMapRaw();
    if (fteCompany() !== co) return false;
    const rec = { file_name: cloud.label };
    if (!cloud.format || (cloud.format === 'chunks' && !Object.keys(cloud.raw || {}).length
      && !(Number(cloud.manifest?.total) > 0))) {
      _sapMapCloudMergedCo = co;
      _sapChunkState = {
        co, hashes: cloud.hashes, keys: cloud.keys,
        manifestUpdatedAt: cloud.manifest?.updatedAt || null, legacyUploadedAt: cloud.legacyUploadedAt
      };
      return false;
    }
    const parsed = { raw: cloud.raw, files: cloud.files, version: cloud.version };
    if (!parsed.raw || !Object.keys(parsed.raw).length) {
      console.warn('[fretes] sap map parse empty', co, cloud.format, rec.file_name);
      return false;
    }
    // Stale parser: still LOAD the map (dates/cliente). Do NOT auto-reparse multi-MB ZFACT
    // Excel on open (Chrome OOM). Repair from stored fields + scrub ghosts; persist silently.
    const stale = (parsed.version || 1) < SAP_NF_MAP_PARSER_VERSION;
    if (stale) {
      console.warn('[fretes] sap map stale parser v' + (parsed.version || 1)
        + ' < ' + SAP_NF_MAP_PARSER_VERSION
        + ' — repair from stored docVal/ghost scrub; persist mapa v' + SAP_NF_MAP_PARSER_VERSION);
    }
    let revived = await reviveSapNfMapAsync(parsed.raw);
    if (!Object.keys(revived).length) {
      console.warn('[fretes] sap map parse empty', fteCompany(), rec.file_name);
      return false;
    }
    if (cloud.legacyRaw) {
      // Month rows win on shared NFs; the legacy row only adds NFs an old tab saved.
      const nBefore = Object.keys(revived).length;
      revived = mergeSapNfMaps(await reviveSapNfMapAsync(cloud.legacyRaw), revived);
      console.warn('[fretes] sap map: folded legacy row written by an old tab', co,
        '+' + (Object.keys(revived).length - nBefore), 'NF(s)');
    }
    const nFixed = repairSapNfMapInPlace(revived);
    fteSapMapNeedsReprocess = !!(stale && nFixed === 0);
    if (fteCompany() !== co) return false;
    // preferRam: RAM holds a just-processed ZFACT newer than the cloud copy.
    sapNfMap = opts.preferRam ? mergeSapNfMaps(revived, sapNfMap) : mergeSapNfMaps(sapNfMap, revived);
    _sapMapCloudMergedCo = co;
    _sapChunkState = {
      co, hashes: cloud.hashes, keys: cloud.keys,
      manifestUpdatedAt: cloud.manifest?.updatedAt || null, legacyUploadedAt: cloud.legacyUploadedAt
    };
    // Re-run repair on merged map (incoming may revive ghosts wiped in revived-only pass).
    const nMergedFix = repairSapNfMapInPlace(sapNfMap);
    const totalFixed = nFixed + nMergedFix;
    invalidateZfactMonthsCache();
    if (parsed.files?.length) {
      const byName = new Map((sapMapSourceFiles || []).map(f => [f.fileName, f]));
      parsed.files.forEach(f => {
        if (f?.fileName) byName.set(f.fileName, f);
      });
      sapMapSourceFiles = [...byName.values()];
    }
    if (cloud.format === 'legacy') {
      console.warn('[fretes] sap map: migrating legacy single row → month rows', co, Object.keys(sapNfMap).length, 'NFs');
    }
    if (totalFixed > 0 || stale || cloud.needsPersist) {
      // Auto-persist corrected / migrated map — user must not remember to Processar ZFACT.
      try {
        await persistSapNfMap(sapNfMap, { silent: true });
        fteSapMapNeedsReprocess = false;
        if (!opts.silent) {
          fteToast(totalFixed > 0
            ? `Mapa SAP corrigido na cloud (${totalFixed} valor(es)).`
            : 'Mapa SAP actualizado na cloud (parser v' + SAP_NF_MAP_PARSER_VERSION + ').');
        }
      } catch (persistErr) {
        console.warn('[fretes] persist repaired sap map', persistErr);
        fteSapMapNeedsReprocess = true;
        if (!opts.silent) {
          fteToast('Mapa SAP corrigido em memória — Processar ZFACT se o restore falhar a gravar.');
        }
      }
    } else if (fteSapMapNeedsReprocess && !opts.silent) {
      fteToast('Mapa SAP desatualizado — em Carregamento, clica Processar e Guardar (ZFACT) uma vez.');
    }
    console.log('[fretes] load sap map', fteCompany(), rec.file_name, 'mapSize', Object.keys(sapNfMap).length,
      'stale', stale, 'repaired', totalFixed);
    return true;
  } catch (err) {
    console.error('[fretes] load sap map', err);
    if (!opts.silent) fteToastError('Erro ao carregar mapa SAP acumulado.');
    return false;
  }
}

function applySapProcessResult(incoming, fileName, rowsLen, opts = {}) {
  repairSapNfMapInPlace(incoming);
  const nIncoming = Object.keys(incoming).length;
  const nBefore = Object.keys(sapNfMap).length;
  sapNfMap = mergeSapNfMaps(sapNfMap, incoming);
  repairSapNfMapInPlace(sapNfMap);
  invalidateZfactMonthsCache();
  fteSapMapNeedsReprocess = false;
  trackSapMapSourceFile(fileName, nIncoming);
  const nMapped = Object.keys(sapNfMap).length;
  const nWithValor = Object.values(sapNfMap).filter(e => parseSapNum(e.valorNF) > 0).length;
  if (!opts.silent) {
    console.log('[SAP] Map merge:', nBefore, '+', nIncoming, '→', nMapped, 'NFs (', rowsLen, 'linhas ZFACT), with valor:', nWithValor);
  }

  if (!opts.skipEnrich) {
    reEnrichAfterSapLoad();
    if (typeof window.refreshArmazemSapValidation === 'function') {
      try {
        window.refreshArmazemSapValidation();
      } catch (armErr) {
        console.warn('[SAP] refreshArmazemSapValidation', armErr);
      }
    }
  }

  const nMatched = currentSummary?.nSapMatched ?? countSapMatches(currentNFs);
  if (!opts.silent) {
    logSapKeyDebug(currentNFs);
    setSapLoadStatus(
      nMapped + ' NFs SAP acumuladas (' + nIncoming + ' neste ficheiro) · ' + nMatched + ' matched com Unilog',
      nMatched > 0 || !currentNFs.length
    );
    if (nMatched > 0) {
      fteToast('Dados SAP carregados — ' + nMatched + ' NF(s) cruzadas com Unilog.');
      const nMismatch = currentSummary?.nValorMismatch || 0;
      if (nMismatch) fteToast(nMismatch + ' NF(s) com diferença relevante de valor SAP vs Unilog.');
      const nMissing = currentSummary?.nSapMissing || 0;
      if (nMissing) fteToast(nMissing + ' NF(s) no Unilog sem correspondência no SAP — ver Anomalias.');
    } else if (currentNFs.length) {
      setSapLoadStatus(nMapped + ' NFs SAP acumuladas · 0 matched com Unilog', false);
      fteToastError('SAP carregado mas nenhuma NF cruzou com Unilog — verifica formato/chaves.');
    } else {
      fteToast('Dados SAP mesclados (' + nMapped + ' NFs acumuladas, ' + nIncoming + ' neste ficheiro).');
    }
  }
  renderLoadCoverageSummary();
  return true;
}

function processArrayBufferSap(arrayBuffer, fileName, opts = {}) {
  try {
    const wb = readSapWorkbookFromArrayBuffer(arrayBuffer);
    const { rows, sheetName } = loadSapRowsFromWorkbook(wb);
    if (!rows.length) {
      const msg = 'Nenhuma linha SAP encontrada na folha "' + sheetName + '".';
      if (!opts.silent) setSapLoadStatus(msg, false);
      return false;
    }
    return applySapProcessResult(buildSapNfMap(rows), fileName, rows.length, opts);
  } catch (err) {
    console.error(err);
    const msg = formatXlsxReadError(err, 'sap');
    if (!opts.silent) {
      setSapLoadStatus(msg, false);
      fteToastError(msg);
    }
    return false;
  }
}

/** Async ZFACT — yield before/after XLSX.read so the spinner paints; avoid sync restore on boot. */
async function processArrayBufferSapAsync(arrayBuffer, fileName, opts = {}) {
  try {
    await fteYield(opts.yieldLabel || 'A ler Excel ZFACT…');
    // Double yield so Chrome paints "A processar ZFACT…" before the heavy sync read.
    await fteYield(opts.yieldLabel || 'A parsear Excel ZFACT…');
    const wb = readSapWorkbookFromArrayBuffer(arrayBuffer);
    await fteYield('A mapear NFs SAP…');
    const { rows, sheetName } = loadSapRowsFromWorkbook(wb);
    if (!rows.length) {
      const msg = 'Nenhuma linha SAP encontrada na folha "' + sheetName + '".';
      if (!opts.silent) setSapLoadStatus(msg, false);
      return false;
    }
    await fteYield(`A agregar ${rows.length} linhas ZFACT…`);
    const incoming = buildSapNfMap(rows);
    await fteYield('A cruzar SAP…');
    return applySapProcessResult(incoming, fileName, rows.length, opts);
  } catch (err) {
    console.error(err);
    const msg = formatXlsxReadError(err, 'sap');
    if (!opts.silent) {
      setSapLoadStatus(msg, false);
      fteToastError(msg);
    }
    return false;
  }
}

function selectCteFile(file) {
  if (!file) return;
  fteCteFileName = file.name;
  const fn = $('cteFn');
  if (fn) fn.textContent = '⏳ A ler ' + file.name + '…';
  const reader = new FileReader();
  reader.onload = (e) => {
    fteCteBuffer = e.target.result;
    setCteZoneLoaded(file.name);
    fteToast('CT-e seleccionado — clica Processar e Guardar');
  };
  reader.onerror = () => {
    if (fn) fn.textContent = '';
    fteToastError('Erro ao ler ficheiro CT-e.');
  };
  reader.readAsArrayBuffer(file);
}

function selectSapFile(file) {
  if (!file) return;
  fteSapFileName = file.name;
  const fn = $('sapFn');
  if (fn) fn.textContent = '⏳ A ler ' + file.name + '…';
  const reader = new FileReader();
  reader.onload = (e) => {
    fteSapBuffer = e.target.result;
    setSapZoneLoaded(file.name);
    fteToast('SAP NF seleccionado');
  };
  reader.onerror = () => {
    if (fn) fn.textContent = '';
    fteToastError('Erro ao ler ficheiro SAP.');
  };
  reader.readAsArrayBuffer(file);
}

/** Period warnings of the last quinzenal upload (name/footer vs dates, full-month split, outliers) for the result toast. */
let _qzLastUploadWarnings = [];

async function processQuinzenalPending() {
  if (!fteQzPendingFiles.length) return true;
  // ALWAYS merge into existing pack — load cloud first if RAM empty so partial
  // upload cannot wipe Fev–Ago (or the other Jan quinzena) already saved.
  if (!quinzenalPack?.files?.length) {
    try {
      await fteYield('A carregar quinzenais guardados…');
      await loadSavedQuinzenalPack(true, null, { deferCompare: true, skipRender: true });
    } catch (e) {
      console.warn('[fretes] pre-merge load quinzenal', e);
    }
  }
  const pendingNames = fteQzPendingFiles.map(f => f.name);
  console.log('[fretes] qz process pending', pendingNames.length, pendingNames);
  const results = (await Promise.all(fteQzPendingFiles.map(f => processQuinzenalFile(f))))
    .flatMap(r => (r.ok && r.parts) ? r.parts : [r]);
  const ok = results.filter(r => r.ok);
  const fail = results.filter(r => !r.ok);
  _qzLastUploadWarnings = [...new Set(ok.flatMap(r => (r.meta?.periodWarnings || [])
    .filter(w => !/fora da quinzena/.test(w))
    .map(w => `${qzSourceFileName(r.meta)}: ${w}`)))];
  const foraN = ok.reduce((s, r) => s + num(r.meta?.foraQz?.n), 0);
  if (foraN) _qzLastUploadWarnings.push(`${foraN} CT-e/linha(s) fora da quinzena — ficam no total do ficheiro (ver lista de ficheiros e filtro «Só CT-e fora da quinzena»)`);
  if (fail.length) {
    const details = fail.map(f => {
      const short = String(f.fileName || '').replace(/^Gest[aã]o de [Ff]rete DELTA[_ ]?/i, '');
      return `${short || f.fileName}: ${f.error || 'erro'}`;
    }).join('\n');
    console.error('[fretes] qz process FAIL', fail.length, fail.map(f => f.fileName + ' → ' + f.error));
    fteToastError(`${fail.length} quinzenal(is) NÃO entraram no pack — ${details.replace(/\n/g, ' · ')}`);
  }
  if (!ok.length) {
    fteToastError('Nenhum ficheiro quinzenal processado — nenhum foi adicionado ao pack.');
    // Keep failedFiles visible on pack for UI note
    if (fail.length) {
      const prev = quinzenalPack || { files: [], b2bRows: [], b2cRows: [], failedFiles: [] };
      quinzenalPack = {
        ...prev,
        failedFiles: [
          ...(prev.failedFiles || []).filter(f => !fail.some(x => x.fileName === f.fileName)),
          ...fail.map(f => ({ fileName: f.fileName, error: f.error || 'Erro' }))
        ]
      };
      syncQzUploadZone();
      updateQzFileNote();
    }
    return false;
  }
  const co = fteCompany();
  const ownOp = qzCompanyOperator(co);
  const foreignByOp = new Map();
  ok.filter(r => qzOperatorOf(r.meta) !== ownOp).forEach(r => {
    const op = qzOperatorOf(r.meta);
    if (!foreignByOp.has(op)) foreignByOp.set(op, []);
    foreignByOp.get(op).push(r);
  });
  let foreignSaved = 0;
  for (const [op, list] of foreignByOp) {
    const target = qzOperatorCompany(op);
    const label = QZ_OPERATOR_LABEL[op] || op;
    try {
      await mergeQzPartIntoCompanyPack(target, buildQuinzenalPack(list, {}));
      foreignSaved += list.length;
      fteToast(`${list.length} quinzenal(is) ${label} guardado(s) na empresa ${target} — não entram em ${co}.`);
    } catch (err) {
      console.error('[fretes] qz route to', target, err);
      fteToastError(`${list.length} quinzenal(is) ${label} não guardado(s) em ${target}: ${err.message || err}`);
    }
  }
  const ownOk = ok.filter(r => qzOperatorOf(r.meta) === ownOp);
  if (!ownOk.length) {
    fteQzPendingFiles = [];
    const qzInputEl = $('qzFileInput');
    if (qzInputEl) qzInputEl.value = '';
    syncQzUploadZone();
    updateQzFileNote();
    return foreignSaved > 0;
  }
  const fileBinaries = { ...(quinzenalPack?.fileBinaries || {}) };
  ownOk.forEach(r => {
    if (r.arrayBuffer && typeof arrayBufferToBase64 === 'function') {
      fileBinaries[r.meta.fileName] = arrayBufferToBase64(r.arrayBuffer);
    }
  });
  const prevPack = quinzenalPack?.files?.length ? quinzenalPack : null;
  const built = buildQuinzenalPack([...ownOk, ...fail], fileBinaries);
  quinzenalPack = (prevPack && built?.files?.length) ? mergeQuinzenalPacks(prevPack, built) : built;
  const janB2b = (quinzenalPack.files || []).filter(f => f.canal === 'B2B' && f.mesKey === '2026-01');
  const janPago = janB2b.reduce((s, f) => s + num(f.totalPago), 0);
  console.log('[fretes] qz merge',
    'prev', prevPack?.files?.length || 0,
    'new', built?.files?.length || 0,
    'merged', quinzenalPack?.files?.length || 0,
    'b2bRows', quinzenalPack?.b2bRows?.length || 0,
    'jan2026 B2B files', janB2b.length,
    'jan2026 B2B pago', janPago,
    'keys', (quinzenalPack.files || []).map(f => f.quinzenaKey || f.fileName).join(' | '));
  refreshQuinzenalCompare();
  fteQzPendingFiles = [];
  const qzInput = $('qzFileInput');
  if (qzInput) qzInput.value = '';
  syncQzUploadZone();
  updateQzFileNote();
  if (ok.length && !fail.length) {
    fteToast(`${ok.length} quinzenal(is) OK · pack ${quinzenalPack.files.length} ficheiro(s)`);
  } else if (ok.length && fail.length) {
    fteToast(`${ok.length} OK no pack (${quinzenalPack.files.length} ficheiros) — corrige os ${fail.length} com erro e Processa de novo`);
  }
  return true;
}

async function processAndSaveFretes() {
  const hasCte = !!(fteCteBuffer && fteCteFileName);
  const hasSap = !!(fteSapBuffer && fteSapFileName);
  const hasQzPending = fteQzPendingFiles.length > 0;
  const hasQzInMem = !!(quinzenalPack?.files?.length);
  if (!hasCte && !hasSap && !hasQzPending && !hasQzInMem) {
    fteToastError('Selecciona pelo menos um ficheiro (quinzenais ou SAP NF/ZFACT).');
    return;
  }
  fteSetProcessing(true, 'A processar…');

  const errors = [];
  let cteProcessed = false;
  let sapProcessed = false;
  let qzProcessed = false;

  try {
    // Process quinzenais in memory first (not blocked by CT-e cloud save)
    if (hasQzPending) {
      fteSetProcessing(true, 'A processar quinzenais…');
      const ok = await processQuinzenalPending();
      if (!ok) return;
      qzProcessed = true;
    }

    // ZFACT accumulates: the new file merges on top of the cloud map, never replaces it.
    if (hasSap) {
      fteSetProcessing(true, 'A carregar mapa SAP acumulado…');
      if (!(await ensureCloudSapMapMerged())) {
        fteToastError('Não foi possível ler o mapa SAP acumulado da cloud — ZFACT não processado (evita perder meses). Tenta de novo.');
        return;
      }
    }

    if (hasCte) {
      fteSetProcessing(true, 'A processar CT-e / SAP…');
      // Do NOT clear sapNfMap — CT-e reload must not wipe accumulated ZFACT history
      const ok = await processArrayBufferCteAsync(fteCteBuffer, fteCteFileName, { autosave: false });
      if (!ok) return;
      if (hasSap) {
        await fteYield('A processar SAP NF…');
        sapProcessed = !!(await processArrayBufferSapAsync(fteSapBuffer, fteSapFileName));
      }
      cteProcessed = true;
    } else if (hasSap) {
      // ZFACT / SAP NF alone — required for Fretes anomalies + Armazém NF 5,5% validation
      fteSetProcessing(true, 'A processar SAP NF (ZFACT)…');
      sapProcessed = !!(await processArrayBufferSapAsync(fteSapBuffer, fteSapFileName, {
        yieldLabel: 'A processar SAP NF (ZFACT)…'
      }));
      if (!sapProcessed) return;
    }

    // Sem Conciliacao CT-e×NF: montar Análise CT-e a partir dos quinzenais B2B
    let qzCteBuilt = false;
    if (!cteProcessed && !hasConciliacaoCte() && quinzenalPack?.b2bRows?.length) {
      fteSetProcessing(true, 'A montar Análise CT-e a partir dos quinzenais…');
      qzCteBuilt = await processCteAnalysisFromQuinzenalAsync({ switchTab: false });
      if (qzCteBuilt && isSapLoaded()) reEnrichAfterSapLoad();
    }

    fteSetProcessing(true, 'A guardar na cloud…');

    // Persist independently — quinzenais / SAP must not be skipped when CT-e save fails
    let qzSaved = true;
    let cteSaved = true;
    let sapSaved = true;

    if (quinzenalPack?.files?.length) {
      qzSaved = await persistQuinzenalPack(quinzenalPack, { silent: true });
      if (!qzSaved) errors.push('quinzenais');
    }

    if (cteProcessed) {
      cteSaved = await persistFretesFile(fteCteSlot(), fteCteFileName, fteCteBuffer);
      if (!cteSaved) errors.push('CT-e');
      if (cteSaved) _fteLoadedCompany = fteCompany();
    }

    if (hasSap && (sapProcessed || cteProcessed || qzCteBuilt)) {
      sapSaved = await persistFretesFile(fteSapSlot(), fteSapFileName, fteSapBuffer);
      if (!sapSaved) errors.push('SAP');
    }

    // Always persist accumulated SAP map when we have NFs (merge history ≠ last Excel alone)
    if (sapProcessed && isSapLoaded()) {
      const mapSaved = await persistSapNfMap(sapNfMap, { silent: true });
      if (!mapSaved) errors.push('mapa SAP');
    }

    syncQzUploadZone();
    updateQzFileNote();
    updateFretesFileStatus();
    renderLoadCoverageSummary();

    if (errors.length) {
      fteToastError('Processado em memória, mas falhou guardar na cloud: ' + errors.join(', ') + ' — verifica a consola.');
      return;
    }

    const parts = [];
    if (cteProcessed) parts.push('CT-e' + (sapProcessed ? ' + SAP' : ''));
    else if (sapProcessed) parts.push('SAP NF (ZFACT)');
    if (qzProcessed || quinzenalPack?.files?.length) {
      const c = qzFileCounts();
      parts.push(`quinzenais (${c.b2c} B2C · ${c.b2b} B2B)`);
    }
    if (qzCteBuilt) parts.push('Análise CT-e via QZ');
    if (qzProcessed && _qzLastUploadWarnings.length) {
      fteToastError('Processado e guardado: ' + parts.join(', ') + '. ⚠ Quinzenais (período pelas datas dos documentos) — ' + _qzLastUploadWarnings.join(' · '));
    } else fteToast('Processado e guardado na cloud: ' + parts.join(', ') + '.');
    const hasQz = !!(quinzenalPack?.files?.length);
    if (cteProcessed || qzCteBuilt) switchFteTab('analise-cte');
    else if (hasQz && !cteProcessed) switchFteTab(quinzenalPack?.b2cRows?.length ? 'analise-b2c' : 'cte-vs-qz');
  } catch (err) {
    console.error('[fretes] processAndSave', err);
    fteToastError('Erro: ' + (err.message || err));
  } finally {
    fteSetProcessing(false);
  }
}

function reEnrichAfterSapLoad() {
  if (lastCtePack) {
    processRows(lastCtePack.rows, lastCtePack.fileName, lastCtePack.sheetName, lastCtePack.headers, {
      source: lastCtePack.source || 'conciliacao',
      switchTab: false,
      autosave: false
    });
    return;
  }
  if (!currentNFs.length) return;
  currentNFs = applySapToList(currentNFs.map(nf => {
    delete nf.mesRef;
    delete nf.dtRef;
    return nf;
  }));
  currentNFs.forEach(settleAceite);
  currentSummary = computeSummary(currentNFs, currentSummary?.fileName || 'SAP enrich');
  renderAll();
}

/** Coerce Excel/SheetJS values incl. "R$ 54.018,62" / "R$ 54,018.62" / "47 941,53". */
function num(v) {
  if (v === null || v === undefined || v === '') return 0;
  if (typeof v === 'number') return Number.isFinite(v) ? v : 0;
  let s = String(v).trim();
  if (!s || s === '-' || /^[−–—]$/.test(s)) return 0;
  s = s.replace(/R\$\s*/gi, '').replace(/\u00a0/g, ' ').trim();
  if (!s || s === '-' || /^-\s*$/.test(s)) return 0;
  s = s.replace(/\s+/g, '');
  const lastComma = s.lastIndexOf(',');
  const lastDot = s.lastIndexOf('.');
  if (lastComma >= 0 && lastComma > lastDot) {
    // BR: 54.018,62 or 54018,62
    s = s.replace(/\./g, '').replace(',', '.');
  } else {
    // US / plain: 54,018.62 or 54018.62
    s = s.replace(/,/g, '');
  }
  s = s.replace(/[^0-9.\-]/g, '');
  const n = Number(s);
  return Number.isFinite(n) ? n : 0;
}

/** Sim/Não (and common variants) → boolean — used by Conciliacao + quinzenal B2B. */
function isDevolucaoFlag(v) {
  if (v === true || v === 1) return true;
  if (v === false || v === 0 || v == null || v === '') return false;
  const s = String(v).trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  if (!s) return false;
  if (s === 'nao' || s === 'n' || s === 'no' || s === 'false' || s === '0') return false;
  return s === 'sim' || s === 's' || s === 'yes' || s === 'true' || s === '1' || s === 'x';
}

const CTE_PCT_TARGET = 0.06;
const CTE_PCT_LOW = 0.059;
const CTE_PCT_HIGH = 0.061;
/** Unilog: 2% ISS + 9,25% PIS/COFINS gross-up on the 6% (×1/0,8875), same as every Resumo. */
const CTE_TAX_RATE = 0.1125;
const CTE_TAX_GROSSUP = 1 / (1 - CTE_TAX_RATE);
/** TDE — flat delivery fee on top of 6% + tax. Not a divergence. Até out/2026. */
const CTE_FIX_SURCHARGE = 165;
const CTE_TDE_TOL = 1;
/**
 * Revisão Unilog de 06/11/2026: TDE R$ 300 e frete mínimo novo, origem SP.
 * Vale nas quinzenas a partir de nov/2026. Outubro e antes ficam na tabela anterior.
 */
const FTE_TARIFA_NOVA_DESDE = '2026-11';
const CTE_TDE_NOVO = 300;
/** Frete mínimo por UF de destino (valor sem impostos, mesma base do Total Fatura). Abaixo disto cobram o mínimo. */
const CTE_FRETE_MIN_UF = {
  AC: 162.50, AL: 60, AM: 123.50, BA: 60, CE: 60, DF: 60, ES: 42, GO: 42,
  MA: 79.80, MG: 42, MS: 79.80, MT: 79.80, PA: 79.80, PB: 60, PE: 60, PI: 117,
  PR: 42, RJ: 42, RN: 79.90, RR: 123.50, RO: 79.90, RS: 55, SC: 46, SE: 60, SP: 29, TO: 79.80
};
const CTE_FRETE_MIN_UF_NOVO = {
  AC: 450, AL: 400, AM: 450, AP: 450, BA: 400, CE: 400, DF: 300, ES: 250, GO: 300,
  MA: 400, MG: 320, MS: 350, MT: 350, PA: 450, PB: 400, PE: 400, PI: 400,
  PR: 300, RJ: 230, RN: 400, RO: 450, RR: 450, RS: 300, SC: 300, SE: 400, SP: 186, TO: 450
};

function fteMesKeyOf(when) {
  if (when == null || when === '') return '';
  if (typeof when === 'object' && !(when instanceof Date)) {
    return fteMesKeyOf(when.mesKey || when.qzMesKey || when.dtNF || when.dtNFQz || '');
  }
  if (when instanceof Date && !isNaN(when.getTime())) {
    return when.getFullYear() + '-' + String(when.getMonth() + 1).padStart(2, '0');
  }
  const s = String(when).trim();
  if (/^\d{4}-\d{2}/.test(s)) return s.slice(0, 7);
  const d = parseSapBrDate(s);
  if (d) return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0');
  return '';
}

function fteTarifaNova(when) {
  const mes = fteMesKeyOf(when);
  return !!mes && mes >= FTE_TARIFA_NOVA_DESDE;
}

function fteTdeDe(when) {
  return fteTarifaNova(when) ? CTE_TDE_NOVO : CTE_FIX_SURCHARGE;
}

/** Novembro aceita a TDE nova e, se a cobrança ainda for a antiga, também os R$ 165. */
function fteTdeValores(when) {
  return fteTarifaNova(when) ? [CTE_TDE_NOVO, CTE_FIX_SURCHARGE] : [CTE_FIX_SURCHARGE];
}

function fteTdeMatch(diff, when) {
  const d = num(diff);
  for (const tde of fteTdeValores(when)) {
    if (Math.abs(d - tde) <= CTE_TDE_TOL) return tde;
    if (Math.abs(d - tde * CTE_TAX_GROSSUP) <= CTE_TDE_TOL) return tde;
  }
  return 0;
}

function fteMinTabela(when) {
  return fteTarifaNova(when) ? CTE_FRETE_MIN_UF_NOVO : CTE_FRETE_MIN_UF;
}

/** Novembro: piso novo e, se o pago fechar no piso anterior, esse também. */
function fteMinTabelas(when) {
  return fteTarifaNova(when) ? [CTE_FRETE_MIN_UF_NOVO, CTE_FRETE_MIN_UF] : [CTE_FRETE_MIN_UF];
}

/**
 * Ajustes de cobrança reconhecidos (v1.8.142).
 * — CT-e inválidos Unilog: o abatimento real. Valores oficiais = «Total Fatura revisada»
 *   (pago sem imposto) × 1/0,8875. Σ R$ 144.461,09 s/ imp. / R$ 162.773,06 c/ imp.
 *   Saem do pago de cobrança (Resumo, % custo, Não esperado, a mais, Total Custo Unilog)
 *   E somam em «Ajustes de cobrança». 1 linha / 1 conta por Nº CT-e (não por NF).
 * — Transferências NF 4555/4557/4558/4559/4560: NUNCA foram pagas. Ficam no bloco
 *   informativo da aba «CT-e não validados…». NÃO entram nos ajustes / abatimento / % custo
 *   como se tivessem sido pagas e depois revertidas.
 * — Devoluções Delta (Num. CTE): retorno com responsabilidade Delta = OK / custo válido.
 * — Anomalias SAP: desconto R$ 217,46 (NF 112022, 505053, 1164590) zera o saldo
 *   e entra no total de «Ajustes de cobrança».
 * — Devoluções Unilog: crédito R$ 4.804,84 (boleto 2ªQ Nov). Entra no total de
 *   «Ajustes de cobrança» (eles devolvem o dinheiro) e sai do «Não esperado».
 */
const FTE_COBRANCA_EXCL_TRANSF = new Set(['4555', '4557', '4558', '4559', '4560']); // outubro; a regra abaixo apanha as seguintes
const FTE_COBRANCA_DESC_SAP = new Set(['112022', '505053', '1164590']); // Σ pago = R$ 217,46
const FTE_COBRANCA_DESC_SAP_TOTAL = 217.46;
const FTE_COBRANCA_CREDITO_UNILOG_DEV = 4804.84;
/**
 * CT-e não validados/aprovados pela Unilog — fora da cobrança.
 * Valor = Total Fatura revisada (sem imposto). Match só por Num. CTE. 1 linha por Nº CT-e.
 * Duplicados na Unilog (2 NF) entram somados.
 * 87156: sem Total Fatura Unilog — pack DFB 1Q Fev/2026, pago×0,8875 (NF 97723 7.796,94 + NF 97735 160,39).
 * v1.8.200: +28 CT-e de reentrega/devolução que a Unilog validou como valor a devolver
 * (pago×0,8875). 94464 soma NF 99212 + 99274. Números da lista Unilog 1782801/80040/87390
 * correspondem no pack a 1702801/85040/87398.
 */
const FTE_UNILOG_INVALID_NET = {
  '100849': 161.10, '1689055': 38.30, '1689506': 38.30, '1740401': 51.73, '84284': 799.36,
  '85578': 2387.49, '85582': 722.58, '86019': 2387.49, '86879': 3783.60, '87156': 7957.33, '88014': 277.65,
  '88019': 448.54, '88020': 2927.33, '88263': 325.39, '88266': 325.39, '88267': 325.39,
  '88362': 325.36, '88367': 7961.94, '88399': 2927.33, '88400': 2927.33, '88519': 472.26,
  '88521': 472.26, '88567': 90.00, '88633': 90.00, '88638': 8006.33, '88773': 415.31,
  '88774': 415.31, '89052': 1168.43, '89054': 39.83, '89058': 353.38, '89195': 2838.32,
  '89326': 2838.32, '89794': 3221.61, '90273': 269.74, '90278': 2216.67, '90283': 2984.69,
  '90329': 56.50, '90713': 2216.67, '90985': 3702.59, '91128': 646.89, '91131': 1617.69,
  '91338': 334.09, '91708': 944.99, '91711': 397.20, '92209': 448.54, '92224': 29.00,
  '92231': 415.31, '92240': 2927.33, '92668': 501.45, '92842': 3043.94, '92846': 2984.69,
  '92967': 289.49, '93633': 34.93, '93639': 132.83, '93695': 2507.92, '93698': 194.00,
  '93880': 148.37, '93902': 74.63, '93903': 29.00, '93904': 38.80, '93905': 87.28,
  '93907': 41.50, '97886': 121.79, '87772': 198.25, '88658': 3076.36, '89473': 3076.36,
  '93701': 334.09, '92847': 529.01, '93355': 29.00, '95830': 881.94, '93900': 132.83,
  '93908': 148.37, '95167': 13018.28, '96424': 579.77, '95616': 2182.27, '96003': 194.00,
  '96951': 4770.04, '97135': 301.94, '98091': 892.65, '94550': 370.04, '97436': 83.21,
  '98506': 26703.87,
  '1702801': 533.60, '88018': 141.77, '1695601': 89.55, '95281': 87.85, '1689527': 81.07,
  '98880': 74.63, '1691345': 58.32, '1698215': 54.66, '1694088': 53.73, '1744170': 48.22,
  '101518': 39.75, '1699437': 37.31, '85040': 31.27, '101169': 31.03, '87740': 28.25,
  '1692636': 25.86, '1704525': 25.86, '101772': 25.86, '87398': 24.98, '104043': 22.39,
  '1741947': 19.91, '103281': 19.40, '1704929': 15.86, '94464': 81.24, '102231': 1460.16,
  '22438': 32.88, '106219': 311.44, '107221': 110.30
};
const FTE_COBRANCA_EXCL_CTE = new Set(Object.keys(FTE_UNILOG_INVALID_NET));
const FTE_UNILOG_INVALID_NET_TOTAL = Object.values(FTE_UNILOG_INVALID_NET).reduce((s, v) => s + v, 0);
/** Pago c/ impostos oficial (× 1/0,8875) — KPI Unilog, sem transferências. */
const FTE_UNILOG_INVALID_GROSS_TOTAL = FTE_UNILOG_INVALID_NET_TOTAL * CTE_TAX_GROSSUP;

/** Ajuste de cobrança = CT-e não validados + devoluções Unilog + desconto SAP + duplicados − TDE por cobrar. */
function ajusteCobrancaBreakdown(cteGross, extra, dup, tde) {
  const dfb = fteAjustesDfb();
  const cte = dfb ? (Number(cteGross != null ? cteGross : FTE_UNILOG_INVALID_GROSS_TOTAL) || 0) : 0;
  const dev = dfb ? FTE_COBRANCA_CREDITO_UNILOG_DEV : 0;
  const sap = dfb ? FTE_COBRANCA_DESC_SAP_TOTAL : 0;
  const mais = dfb ? (Number(extra) || 0) : 0;
  const duplicados = Math.max(0, Number(dup) || 0);
  const tdeFavor = Math.max(0, Number(tde) || 0);
  return {
    n: dfb ? FTE_COBRANCA_EXCL_CTE.size : 0,
    net: dfb ? FTE_UNILOG_INVALID_NET_TOTAL : 0,
    cte,
    dev,
    sap,
    mais,
    dup: duplicados,
    tde: tdeFavor,
    total: cte + dev + sap + mais + duplicados - tdeFavor
  };
}

function ajusteCobrancaSubHtml(cteGross, extra, dup, tde) {
  const a = ajusteCobrancaBreakdown(cteGross, extra, dup, tde);
  if (!fteAjustesDfb() && !(a.dup > 0.005) && !(a.tde > 0.005)) return 'Nenhum ajuste fechado nesta empresa.';
  const mais = a.mais > 0.005 ? ` + devoluções Unilog acima do crédito ${fmtMoney(a.mais)}` : '';
  const base = fteAjustesDfb()
    ? `${a.n} CT-e · ${fmtMoney(a.net)} s/ imp. · ${fmtMoney(a.cte)} c/ imp. + devoluções Unilog ${fmtMoney(a.dev)} + anomalias SAP ${fmtMoney(a.sap)}${mais}`
    : 'Sem a lista fechada da DFB';
  const dupTxt = a.dup > 0.005 ? ` + duplicados ${fmtMoney(a.dup)}` : '';
  const tdeTxt = a.tde > 0.005 ? ` − TDE por cobrar ${fmtMoney(a.tde)}` : '';
  return `${base}${dupTxt}${tdeTxt}`;
}

function tdePorCobrarTotal(list = currentNFs) {
  return valoresPorCobrarUnilog(list).reduce((s, r) => s + num(r.valor), 0);
}

/** Devoluções responsabilidade Delta = OK (custo válido). Match por Num. CTE. NÃO entram em FTE_COBRANCA_EXCL_CTE. */
const FTE_COBRANCA_DEV_DELTA_CTE = new Set([
  '1696229', '321057', '321667', '321668', '322566', '322567'
]);
const FTE_DEV_DELTA_NOTA = 'Devolução responsabilidade Delta — custo válido (ajuste reconhecido).';

function normCteExclKey(numCte) {
  if (numCte == null || numCte === '') return '';
  if (typeof numCte === 'number' && Number.isFinite(numCte)) return String(Math.round(numCte));
  const raw = String(numCte).trim();
  if (!raw) return '';
  const compact = raw.replace(/\s/g, '');
  const asNum = Number(compact.replace(',', '.'));
  if (Number.isFinite(asNum) && asNum > 0 && Math.abs(asNum - Math.round(asNum)) < 1e-6) {
    return String(Math.round(asNum));
  }
  const digits = raw.replace(/\D/g, '');
  return digits.replace(/^0+(?=\d)/, '') || digits || raw;
}

function isCteInvalidUnilog(numCte) {
  if (!fteAjustesDfb()) return false;
  const k = normCteExclKey(numCte);
  if (!k) return false;
  return FTE_COBRANCA_EXCL_CTE.has(k) || FTE_COBRANCA_EXCL_CTE.has(String(numCte ?? '').trim());
}

/** Pago sem imposto oficial Unilog (Total Fatura revisada) para um CT-e inválido. */
function cteUnilogInvalidNet(numCte) {
  if (!fteAjustesDfb()) return 0;
  const k = normCteExclKey(numCte);
  if (!k) return 0;
  const v = num(FTE_UNILOG_INVALID_NET[k]);
  return v > 0 ? v : 0;
}

/** Pago c/ impostos oficial Unilog (net × 1/0,8875). */
function ctePagoRetiradoOficial(numCte) {
  const net = cteUnilogInvalidNet(numCte);
  return net > 0 ? net * CTE_TAX_GROSSUP : 0;
}

function isDeltaFoodsDest(name) {
  return /DELTA\s+FOODS/i.test(String(name || ''));
}

/** Camião de transferência interna: a Delta é o destinatário, é saída, e a carga é de camião. */
function nfLooksLikeTruckTransfer(r) {
  if (!r || !isDeltaFoodsDest(r.destinatario || r.cliente)) return false;
  const k = normNFKey(r.nf);
  if (k && FTE_COBRANCA_DESC_SAP.has(k)) return false;
  const ctes = Array.isArray(r.ctes) ? r.ctes : [];
  const saida = !ctes.length || ctes.some(c => /sa[ií]da/i.test(String(c.tipoOp || 'SAIDA')));
  if (!saida) return false;
  const peso = ctes.reduce((s, c) => s + num(c.peso), 0) || num(r.peso);
  return peso >= 200 && num(r.valorNF) >= 10000 && num(r.pago) >= 500;
}

/**
 * Notas da mesma viagem (mesmo CT-e) que o camião, mesmo quando o peso ficou numa NF pequena.
 * A lista fixa de outubro entra sempre. Vale para qualquer quinzena nova com o mesmo padrão.
 */
function buildTransfInternaKeys(rows) {
  const list = rows || [];
  const truckCtes = new Set();
  list.forEach(r => {
    const k = normNFKey(r?.nf) || String(r?.nfKey || '').replace(/^0+(?=\d)/, '');
    const known = k && fteAjustesDfb() && FTE_COBRANCA_EXCL_TRANSF.has(k);
    if (!known && !nfLooksLikeTruckTransfer(r)) return;
    (r.ctes || []).forEach(c => {
      const ck = normCteExclKey(c.numCte);
      if (ck) truckCtes.add(ck);
    });
  });
  const keys = new Set(fteAjustesDfb() ? FTE_COBRANCA_EXCL_TRANSF : []);
  list.forEach(r => {
    const k = normNFKey(r?.nf) || String(r?.nfKey || '').replace(/^0+(?=\d)/, '');
    if (!k) return;
    if ((fteAjustesDfb() && FTE_COBRANCA_EXCL_TRANSF.has(k)) || nfLooksLikeTruckTransfer(r)) keys.add(k);
    else if (isDeltaFoodsDest(r.destinatario || r.cliente) && (r.ctes || []).some(c => truckCtes.has(normCteExclKey(c.numCte)))) keys.add(k);
  });
  return keys;
}

let _transfCacheKey = '';
let _transfCacheSet = null;
function quinzenalTransfKeys() {
  const rows = quinzenalPack?.b2bRows;
  if (!rows?.length) return null;
  const key = fteCompany() + '|' + String(quinzenalPack.updatedAt || '') + '|' + rows.length;
  if (_transfCacheSet && _transfCacheKey === key) return _transfCacheSet;
  _transfCacheKey = key;
  _transfCacheSet = buildTransfInternaKeys(rows);
  return _transfCacheSet;
}

function isNfTransferencia(x) {
  if (!x) return false;
  if (x.transfInterna || nfLooksLikeTruckTransfer(x)) return true;
  const k = normNFKey(x.nf) || String(x.nfKey || '').replace(/^0+(?=\d)/, '');
  if (k && fteAjustesDfb() && FTE_COBRANCA_EXCL_TRANSF.has(k)) return true;
  const keys = quinzenalTransfKeys();
  return !!(k && keys && keys.has(k));
}

function qzRowIsTransf(r) {
  if (r?.transfInterna) return true;
  const k = normNFKey(r?.nf) || String(r?.nfKey || '').replace(/^0+(?=\d)/, '');
  if (k && fteAjustesDfb() && FTE_COBRANCA_EXCL_TRANSF.has(k)) return true;
  const keys = quinzenalTransfKeys();
  if (k && keys && keys.has(k)) return true;
  return nfLooksLikeTruckTransfer(r);
}

/** Pago de uma linha QZ B2B ainda na cobrança (CT-e inválidos Unilog e transf. 4555… nunca pagas saem). */
function qzRowPagoCobranca(r) {
  if (qzRowIsTransf(r)) return 0;
  const ctes = Array.isArray(r?.ctes) ? r.ctes : [];
  if (ctes.length) {
    return ctes.reduce((s, c) => isCteInvalidUnilog(c.numCte) ? s : s + num(c.pago), 0);
  }
  return num(r?.pago);
}

function qzRowNCteCobranca(r) {
  if (qzRowIsTransf(r)) return 0;
  const ctes = Array.isArray(r?.ctes) ? r.ctes : [];
  if (ctes.length) return ctes.filter(c => !isCteInvalidUnilog(c.numCte)).length;
  return Math.round(num(r?.nCte)) || 0;
}

function isCteDevDeltaOk(numCte) {
  if (!fteAjustesDfb()) return false;
  const k = normCteExclKey(numCte);
  if (!k) return false;
  return FTE_COBRANCA_DEV_DELTA_CTE.has(k) || FTE_COBRANCA_DEV_DELTA_CTE.has(String(numCte ?? '').trim());
}

function stampCteDevDelta(c) {
  if (!c || !isCteDevDeltaOk(c.numCte)) return c;
  c.devDeltaOk = true;
  c.devolucao = true;
  return c;
}

function isCteForaCobranca(c) {
  if (!c) return false;
  if (c.cobrancaExcluir) return true;
  return isCteInvalidUnilog(c.numCte);
}

function billedCtesOf(x) {
  return (x?.ctes || []).filter(c => !isCteForaCobranca(c));
}

function nfDevDeltaHits(x) {
  return billedCtesOf(x).filter(c => isCteDevDeltaOk(c.numCte));
}

/** CT-e ainda na cobrança, sem os retornos Delta reconhecidos — base da suspeita «a mais». */
function ctesForOverchargeCheck(x) {
  return billedCtesOf(x).filter(c => num(c.pago) > 0 && !isCteDevDeltaOk(c.numCte));
}

function findNfRec(nf) {
  if (nf && typeof nf === 'object' && Array.isArray(nf.ctes)) return nf;
  return (typeof currentNFs !== 'undefined' ? currentNFs : []).find(n =>
    String(n.nf) === String(nf) || normNFKey(n.nf) === normNFKey(nf)
  ) || null;
}

/** CT-e faturados (pago>0) ainda na cobrança, sem retornos Delta reconhecidos — base da decisão OK/KO. */
function billedCtesJudged(x) {
  return ctesForOverchargeCheck(x);
}

function cteValidacaoOf(c) {
  const v = c?.validacao || 'pendente';
  return v === 'validado' || v === 'rejeitado' ? v : 'pendente';
}

function cteValidacaoSummary(rec) {
  const billed = billedCtesJudged(rec);
  let nVal = 0, nRej = 0, nPend = 0, validadoPago = 0, rejeitadoPago = 0;
  billed.forEach(c => {
    const v = cteValidacaoOf(c);
    const p = num(c.pago);
    if (v === 'validado') { nVal++; validadoPago += p; }
    else if (v === 'rejeitado') { nRej++; rejeitadoPago += p; }
    else nPend++;
  });
  return {
    billed, nVal, nRej, nPend, validadoPago, rejeitadoPago,
    complete: billed.length > 0 && nPend === 0
  };
}

function verdictFromCteValidacao(rec) {
  const s = cteValidacaoSummary(rec);
  if (!s.complete) return '';
  if (s.nVal === s.billed.length) return 'ok';
  if (s.nRej === s.billed.length) return 'ko';
  return 'parcial';
}

/** Responsabilidade da devolução já escolhida (Delta ou Unilog) — não «Por definir». */
function nfDevolucaoRespDecided(x) {
  if (!nfHasDevolucao(x)) return false;
  const resp = effectiveRespForNf(x.nf, x);
  return resp === 'Delta' || resp === 'Unilog';
}

/** Qualquer NF com devolução (flag, estado «dev», ou CT-e de retorno ainda na cobrança). */
function nfHasDevolucao(x) {
  if (!x) return false;
  if (x.temDevolucao || x.status === 'dev') return true;
  return billedCtesOf(x).some(c => c.devolucao);
}

function lookupCteVal(nf, cte, idx) {
  const map = getNfOk(nf)?.ctes;
  if (!map || typeof map !== 'object') return null;
  const key = cte?.cteKey || normCteKey(cte, idx);
  if (key && map[key]) return map[key];
  const numCte = String(cte?.numCte ?? '').trim();
  if (numCte && map[numCte]) return map[numCte];
  if (numCte) {
    const found = Object.values(map).find(e => e && String(e.numCte || '').trim() === numCte);
    if (found) return found;
  }
  return null;
}

function hydrateCteValFromPersist(nf, cte, idx) {
  if (!cte) return cte;
  const saved = lookupCteVal(nf, cte, idx);
  if (saved) {
    if (saved.validacao === 'validado' || saved.validacao === 'rejeitado') cte.validacao = saved.validacao;
    if (saved.motivo != null) cte.motivoUnilog = String(saved.motivo);
  }
  if (cte.motivoUnilog == null) cte.motivoUnilog = '';
  return cte;
}

/** Já validada: OK/KO da NF, Conforme por custoOk, ou todos os CT-e faturados Validado/Rejeitado. */
function nfOverchargeAlreadyDecided(x) {
  if (!x) return false;
  if (x.custoOk || x.custoKo || x.verdictParcial) return true;
  const saved = nfVerdictOf(getNfOk(x.nf));
  if (saved === 'ok' || saved === 'ko') return true;
  const cteV = verdictFromCteValidacao(x);
  return cteV === 'ok' || cteV === 'ko' || cteV === 'parcial';
}

/**
 * Possível cobrança a mais: NF ainda na cobrança com 2+ CT-e faturados
 * (depois de tirar inválidos Unilog). Sem devolução e sem reentrega (segundo CT-e a 3%).
 * Sai da lista no mesmo instante em que OK / KO / Validar / Rejeitar (ou CT-e todos decididos).
 * NFs com 1 CT-e restante saem. Valores iguais já não são exigidos.
 */
function nfIsOverchargeSuspect(x) {
  if (!x || x.cobrancaExcluir) return false;
  if (nfOverchargeAlreadyDecided(x)) return false;
  if (nfHasDevolucao(x)) return false;
  if (nfIsReentrega(x)) return false;
  if (cteValidacaoSummary(x).complete) return false;
  return ctesForOverchargeCheck(x).length >= 2;
}

/** Devolução por explicar: retornos restantes (os 6 CT-e Delta já estão explicados). */
function nfIsDevExplainSuspect(x) {
  if (!x || x.cobrancaExcluir) return false;
  const billed = ctesForOverchargeCheck(x);
  if (billed.length < 2) return false;
  if (!billed.some(c => c.devolucao)) return false;
  return !!aggregateNfPago(billed, x.valorNF ?? x.valorUnilog).identicalDistinct;
}

function refreshCobrancaFlags(rec) {
  if (!rec) return rec;
  rec.overchargeFlag = nfIsOverchargeSuspect(rec);
  rec.devExplainFlag = nfIsDevExplainSuspect(rec);
  if (rec.overchargeFlag) {
    const billed = ctesForOverchargeCheck(rec);
    rec.overchargeEach = num(billed.find(c => num(c.pago) > 0)?.pago) || rec.overchargeEach || 0;
    rec.overchargeNCte = billed.length;
  } else {
    rec.overchargeNCte = 0;
  }
  if (rec.temDevolucao && rec.nCte > 1 && rec.status === 'flag' && !rec.overchargeFlag) {
    rec.status = 'dev';
  }
  return rec;
}

/** Valor retirado da cobrança = pago com impostos Unilog (já gross-up 11,25% no pipeline; senão aplica). */
function ctePagoRetiradoComImpostos(c) {
  const p = num(c?.pago);
  if (!(p > 0)) return 0;
  if (c?.taxGrossed === false || c?.semImpostos === true) return p * CTE_TAX_GROSSUP;
  return p;
}

function cteFreteImpostosSplit(pagoComImp) {
  const total = num(pagoComImp);
  const frete = total / CTE_TAX_GROSSUP;
  return { frete, impostos: total - frete, total };
}

function cteEsperado(valorNF) {
  return num(valorNF) * CTE_PCT_TARGET * CTE_TAX_GROSSUP;
}

/** Reentrega: segundo CT-e (ou mais) a 3% + impostos — metade dos 6% iniciais. */
const CTE_REENT_PCT = 0.03;
const CTE_REENT_TOL = 0.001;

function ctePagoIsReentrega(pago, valorNF) {
  const v = num(valorNF);
  const p = num(pago);
  if (!(v > 0) || !(p > 0)) return false;
  const net = (p / v) / CTE_TAX_GROSSUP;
  return Math.abs(net - CTE_REENT_PCT) <= CTE_REENT_TOL;
}

/** TDE no valor de um CT-e: inteira no frete, só a taxa, ou metade na reentrega. */
function cteTdeParte(pago, esperado, when) {
  const p = num(pago);
  const base = num(esperado);
  if (!(p > 0)) return null;
  for (const t of fteTdeValores(when)) {
    const g = t * CTE_TAX_GROSSUP;
    if (base > 1 && Math.abs(p - (base + g)) <= Math.max(1, (base + g) * 0.015)) return { gross: Math.max(0, p - base), half: false, alone: false };
    if (Math.abs(p - g) <= 1) return { gross: g, half: false, alone: true };
    const half = base / 2 + g / 2;
    if (base > 1 && Math.abs(p - half) <= 1 && Math.abs(p - half) + 0.5 < Math.abs(p - base) && Math.abs(p - half) + 0.5 < Math.abs(p - base / 2)) {
      return { gross: g / 2, half: true, alone: false };
    }
  }
  return null;
}

/**
 * CT-e base = 6% + impostos, com a TDE no máximo uma vez na NF.
 * A TDE pode estar no primeiro CT-e ou noutro. Reentrega = 3%, metade, ou metade + metade da TDE.
 */
function splitCtesReentrega(ctes, valorNF, when) {
  const billed = (ctes || []).filter(c => c && num(c.pago) > 0 && !c.cobrancaExcluir);
  if (billed.length < 2) return null;
  const v = num(valorNF);
  const esperado = cteEsperado(v);
  if (!(esperado > 1)) return null;
  const tdeGrosses = fteTdeValores(when).map(v => v * CTE_TAX_GROSSUP);
  const near = (a, b) => Math.abs(num(a) - num(b)) <= Math.max(1, Math.abs(num(b)) * 0.015);
  const tipoRe = c => /re\s*-?\s*entrega/i.test(String(c?.tipoOp || ''));
  const extrasOf = (base) => billed.filter(c => c !== base && (
    tipoRe(c)
    || ctePagoIsReentrega(c.pago, v)
    || near(c.pago, num(base.pago) / 2)
    || near(c.pago, esperado / 2)
    || !!(cteTdeParte(c.pago, esperado, when) || {}).half
  ));
  let best = null;
  billed.forEach(c => {
    const p = num(c.pago);
    const asPlain = near(p, esperado);
    const asTde = tdeGrosses.some(g => near(p, esperado + g));
    if (!asPlain && !asTde) return;
    const reent = extrasOf(c);
    if (!reent.length) return;
    const score = reent.length * 10 + (asTde ? 1 : 0);
    if (!best || score > best.score) {
      best = {
        base: c,
        reent,
        tdeUmaVez: asTde && !asPlain,
        tdeNoBase: asTde ? Math.max(0, p - esperado) : 0,
        score
      };
    }
  });
  if (best) return best;
  const reent = billed.filter(c => ctePagoIsReentrega(c.pago, v) || tipoRe(c) || !!(cteTdeParte(c.pago, esperado, when) || {}).half);
  if (!reent.length) return null;
  return { base: null, reent, tdeUmaVez: false, tdeNoBase: 0 };
}

/** TDE cobrada uma vez na NF, em qualquer CT-e faturado. */
function nfTdeCobrada(ctes, esperado, when) {
  const billed = (ctes || []).filter(c => c && num(c.pago) > 0 && !c.cobrancaExcluir && !c.devolucao);
  let full = 0;
  let half = 0;
  const base = num(esperado);
  const ehFrete = c => {
    const p = num(c.pago);
    return base > 1 && (Math.abs(p - base) <= Math.max(1, base * 0.015) || Math.abs(p - base / 2) <= Math.max(1, (base / 2) * 0.015));
  };
  billed.forEach(c => {
    const hit = cteTdeParte(c.pago, esperado, when);
    if (!hit) return;
    if (hit.alone && (ehFrete(c) || !billed.some(o => o !== c && ehFrete(o)))) return;
    if (hit.half) half += hit.gross;
    else if (!(full > 0)) full = hit.gross;
  });
  if (full > 0) return { gross: full, full: true };
  if (half > 0) return { gross: half, full: false };
  return { gross: 0, full: false };
}

function fmtPp(v) { return (v * 100).toFixed(2) + ' p.p.'; }

function isTdeDiff(diff, when) {
  return fteTdeMatch(diff, when) > 0;
}

function normUf(v) {
  const s = String(v || '').trim().toUpperCase().replace(/[^A-Z]/g, '');
  if (s.length !== 2) return '';
  return (CTE_FRETE_MIN_UF[s] != null || CTE_FRETE_MIN_UF_NOVO[s] != null) ? s : '';
}

/** 6%+tax below the UF minimum and pago is that minimum (optionally + TDE). Extra is not a divergence. */
function freteMinMatch(pago, esperado, uf, when) {
  const pagoNet = num(pago) / CTE_TAX_GROSSUP;
  const esperadoNet = num(esperado) / CTE_TAX_GROSSUP;
  const tabelas = fteMinTabelas(when);
  const tryOne = (minBase) => {
    if (!(minBase > 0) || esperadoNet >= minBase - 0.05) return null;
    const minGross = minBase * CTE_TAX_GROSSUP;
    const tol = Math.max(1, minBase * 0.015);
    const tdeValor = fteTdeMatch(num(pago) - minGross, when);
    const tde = tdeValor > 0;
    if (Math.abs(pagoNet - minBase) > tol && !tde) return null;
    return { minBase, extra: minGross - num(esperado), tde, tdeValor };
  };
  const code = normUf(uf);
  if (code) {
    for (const tabela of tabelas) {
      if (tabela[code] == null) continue;
      const hit = tryOne(tabela[code]);
      if (hit) return { uf: code, ...hit };
    }
    return null;
  }
  let best = null;
  tabelas.forEach(tabela => {
    Object.values(tabela).forEach(minBase => {
      const hit = tryOne(minBase);
      if (!hit) return;
      const dist = Math.abs(pagoNet - minBase);
      if (!best || dist < best.dist) best = { dist, uf: '', ...hit };
    });
  });
  return best;
}

function normCteKey(cte, idx) {
  const n = cte?.numCte;
  if (n !== null && n !== undefined && String(n).trim() !== '') return String(n).trim();
  return `_row_${idx}_${cte?.dtCte || ''}_${num(cte?.pago)}`;
}

function looksLikeCteDocNumber(n) {
  const s = String(n).trim();
  if (!s) return false;
  const digits = s.replace(/\D/g, '');
  if (digits.length >= 9) return true;
  if (/[./-]/.test(s) && digits.length >= 6) return true;
  return false;
}

/** Distinct CT-e document numbers per NF — ignores short integers (often col. E qtd mis-mapped as numCte). */
function countDistinctCtes(ctes) {
  if (!ctes?.length) return 0;
  const withNum = ctes.map(c => c?.numCte).filter(n => n !== null && n !== undefined && String(n).trim() !== '');
  const docNums = withNum.filter(looksLikeCteDocNumber);
  if (docNums.length > 0) {
    return new Set(docNums.map(n => String(n).trim())).size;
  }
  if (withNum.length === ctes.length) {
    const distinct = new Set(withNum.map(n => String(n).trim())).size;
    if (distinct === 1 && ctes.length > 1) return ctes.length;
    return distinct;
  }
  return ctes.length;
}

/** Best count: Excel col. E (qtd), distinct doc numbers, or row count. */
function resolveNfCteCount(ctes, qtdFromSource) {
  const fromRows = countDistinctCtes(ctes);
  const explicit = num(qtdFromSource);
  const rowCount = ctes?.length || 0;
  return Math.max(fromRows, explicit, rowCount);
}

function analyzeSingleCteMotivo(pago, esperado, pct, uf, when) {
  const diff = pago - esperado;
  const pctNet = pct / CTE_TAX_GROSSUP;
  const diffPct = pctNet - CTE_PCT_TARGET;
  const tdeValor = fteTdeMatch(diff, when) || fteTdeDe(when);
  const minHit = freteMinMatch(pago, esperado, uf, when);
  if (minHit) {
    const onde = minHit.uf ? ` ${minHit.uf}` : '';
    const tdeTxt = minHit.tde ? ` + TDE ${fmtMoney(minHit.tdeValor || tdeValor)}` : '';
    return {
      status: 'ok',
      tde: !!minHit.tde,
      freteMin: true,
      freteMinUf: minHit.uf,
      freteMinBase: minHit.minBase,
      freteMinExtra: minHit.extra,
      motivo: `Conforme: frete mínimo${onde} ${fmtMoney(minHit.minBase)} (6% + impostos ${fmtMoney(esperado)} ficava abaixo). A mais ${fmtMoney(minHit.extra)} por frete mínimo${tdeTxt} — não é divergência.`
    };
  }
  if (isTdeDiff(diff, when)) {
    return {
      status: 'ok',
      tde: true,
      freteMin: false,
      motivo: `Conforme: ${fmtMoney(pago)} = 6% + impostos 11,25% (${fmtMoney(esperado)}) + TDE ${fmtMoney(tdeValor)} com impostos (${fmtMoney(tdeValor * CTE_TAX_GROSSUP)}).`
    };
  }
  if (pctNet >= CTE_PCT_LOW && pctNet <= CTE_PCT_HIGH) {
    return { status: 'ok', tde: false, freteMin: false, motivo: `Conforme: ${fmtMoney(pago)} (${fmtPct(pct)} da NF) vs esperado ${fmtMoney(esperado)} (6% + impostos 11,25%).` };
  }
  if (pctNet < CTE_PCT_LOW) {
    return {
      status: 'low',
      tde: false,
      freteMin: false,
      motivo: `Abaixo de 6% + impostos: pagou ${fmtMoney(pago)} (${fmtPct(pct)}) vs esperado ${fmtMoney(esperado)} — desvio ${fmtMoney(diff)} (${fmtPp(diffPct)}).`
    };
  }
  return {
    status: 'min',
    tde: false,
    freteMin: false,
    motivo: `Acima do esperado (6% + impostos 11,25%): pagou ${fmtMoney(pago)} (${fmtPct(pct)}) vs esperado ${fmtMoney(esperado)} — excedente +${fmtMoney(diff)} (+${fmtPp(diffPct)}). Não é o frete mínimo da UF.`
  };
}

function analyzeCteEntry(cte, idx, valorNF, nCteTotal, when) {
  const pago = num(cte.pago);
  const esperadoBase = cteEsperado(valorNF);
  const pct = valorNF > 0 ? pago / valorNF : 0;
  let esperado = esperadoBase;
  let diff = pago - esperadoBase;
  const pctNet = pct / CTE_TAX_GROSSUP;
  const diffPct = pctNet - CTE_PCT_TARGET;
  let explicacao;

  const judgedLine = nCteTotal === 1 ? analyzeSingleCteMotivo(pago, esperadoBase, pct, cte.uf, when) : null;
  if (judgedLine && (judgedLine.freteMin || judgedLine.tde)) {
    esperado = pago;
    diff = 0;
    explicacao = judgedLine.motivo;
  } else if (nCteTotal === 1) {
    explicacao = judgedLine.motivo;
  } else if (nCteTotal >= 2 && ctePagoIsReentrega(pago, valorNF)) {
    explicacao = `Reentrega — CT-e ${cte.numCte || ('#' + (idx + 1))}: ${fmtMoney(pago)} = 3% + impostos (metade dos 6% iniciais).`;
  } else if (isCteDevDeltaOk(cte.numCte)) {
    explicacao = `Devolução responsabilidade Delta — CT-e ${cte.numCte}: ${fmtMoney(pago)} aceite como custo válido (fora da diferença).`;
  } else if (cte.devolucao) {
    explicacao = `Devolução — CT-e ${cte.numCte || ('#' + (idx + 1))}: ${fmtMoney(pago)} (${fmtPct(pct)} da NF). Validar se frete de retorno está correcto.`;
  } else {
    const pctNote = pctNet > CTE_PCT_HIGH ? ' — possível cobrança sobre valor total da NF' : '';
    explicacao = `CT-e ${cte.numCte || ('#' + (idx + 1))}: ${fmtMoney(pago)} = ${fmtPct(pct)} da NF${pctNote}. Desvio vs 6% + impostos: ${fmtMoney(diff)} (${fmtPp(diffPct)}). Validar individualmente.`;
  }

  return {
    ...cte,
    pago,
    pct,
    esperado,
    diff,
    diffPct,
    explicacao,
    cteKey: cte.cteKey || normCteKey(cte, idx),
    validacao: cte.validacao || 'pendente',
    motivoUnilog: cte.motivoUnilog || ''
  };
}

/**
 * Pago per NF. Distinct Num. CTE are separate charges and are always summed — identical pagos on
 * distinct CT-e are reported as identicalDistinct (possível cobrança a mais), never taken once.
 * Legacy lines without distinct Num. CTE may repeat the NF-level "Total fatura" on every row
 * (e.g. 91×R$26.703): take once when all pagos match, or when every row is ~6% of the full NF (≥3).
 */
function aggregateNfPago(ctes, valorNF) {
  const withPago = (ctes || []).filter(c => num(c.pago) > 0);
  const positive = withPago.map(c => num(c.pago));
  if (!positive.length) return { pago: 0, coalescedOnce: false, identicalDistinct: false };
  if (positive.length === 1) return { pago: positive[0], coalescedOnce: false, identicalDistinct: false };

  const first = positive[0];
  const eps = Math.max(0.05, Math.abs(first) * 0.002);
  const allClose = positive.every(p => Math.abs(p - first) <= eps);
  const sum = positive.reduce((s, p) => s + p, 0);
  const nums = withPago.map(qzCteNumKey);
  const distinctDocs = nums.every(Boolean) && new Set(nums).size === nums.length;
  if (distinctDocs) return { pago: sum, coalescedOnce: false, identicalDistinct: allClose };
  if (allClose) return { pago: first, coalescedOnce: true, identicalDistinct: false };

  const v = num(valorNF);
  if (v > 0 && positive.length >= 3) {
    const allNearFullPct = positive.every(p => {
      const pct = p / v;
      return pct >= (CTE_PCT_LOW - 0.005) && pct <= (CTE_PCT_HIGH + 0.02);
    });
    if (allNearFullPct) return { pago: Math.max(...positive), coalescedOnce: true, identicalDistinct: false };
  }

  return { pago: sum, coalescedOnce: false, identicalDistinct: false };
}

(function _debugAggregateNfPago() {
  const pagoOnce = aggregateNfPago(
    Array.from({ length: 91 }, () => ({ pago: 26703.87 })),
    442314.49
  );
  const okPagoOnce = pagoOnce.coalescedOnce && Math.abs(pagoOnce.pago - 26703.87) < 0.01;
  const pagoSum = aggregateNfPago(
    [{ pago: 100 }, { pago: 200 }, { pago: 50 }],
    10000
  );
  const okSum = !pagoSum.coalescedOnce && Math.abs(pagoSum.pago - 350) < 0.01;
  const pagoDistinct = aggregateNfPago([{ numCte: '88225', pago: 100 }, { numCte: '88567', pago: 100 }], 1000);
  const okDistinct = pagoDistinct.identicalDistinct && Math.abs(pagoDistinct.pago - 200) < 0.01;
  if (!okPagoOnce || !okSum || !okDistinct) console.warn('[SAP NF] aggregateNfPago failed', { pagoOnce, pagoSum, pagoDistinct });
  else console.debug('[SAP NF] aggregateNfPago OK');
})();

function buildNfRecord(g) {
  const ctesRaw = (g.ctes || []).map(c => ({
    ...c,
    cobrancaExcluir: isCteInvalidUnilog(c.numCte),
    devDeltaOk: isCteDevDeltaOk(c.numCte),
    devolucao: !!(c.devolucao || isCteDevDeltaOk(c.numCte))
  }));
  const when = g.mesKey || g.qzMesKey || g.dtNF || g.dtNFQz || '';
  const exclRaw = ctesRaw.filter(c => c.cobrancaExcluir);
  const billedRaw = ctesRaw.filter(c => !c.cobrancaExcluir);
  // CT-e já aceite pela Unilog sai da cobrança: a NF deixa de contar como devolução
  // se o único retorno era esse CT-e. O frete original que ficou continua na cobrança.
  const billedTemDev = billedRaw.some(c => c.devolucao);
  const temDevolucao = billedTemDev || (!exclRaw.length && !!(g.temDevolucao || ctesRaw.some(c => c.devolucao)));
  const allCteExcl = exclRaw.length > 0 && billedRaw.length === 0;
  // Classificação / pago / cobrança a mais: só CT-e ainda válidos. Qtd do ficheiro não pode
  // inflar nCte com os inválidos (senão 1 CT-e restante parece multi e fica na lista a mais).
  const nCteAll = resolveNfCteCount(ctesRaw, g.qtdCteFromSource);
  const qtdBilled = exclRaw.length
    ? Math.max(0, num(g.qtdCteFromSource) - exclRaw.length)
    : g.qtdCteFromSource;
  const nCte = billedRaw.length ? resolveNfCteCount(billedRaw, qtdBilled) : 0;
  const ctes = ctesRaw.map((c, i) => {
    const a = analyzeCteEntry(c, i, g.valorNF, nCteAll, when);
    a.cobrancaExcluir = !!c.cobrancaExcluir;
    hydrateCteValFromPersist(g.nf, a, i);
    return a;
  });
  const billedCtes = ctes.filter(c => !c.cobrancaExcluir);
  const { pago, coalescedOnce, identicalDistinct } = aggregateNfPago(billedCtes, g.valorNF);
  const exclPagoCte = exclRaw.reduce((s, c) => {
    const official = ctePagoRetiradoOficial(c.numCte);
    return s + (official > 0 ? official : ctePagoRetiradoComImpostos(c));
  }, 0);
  const esperadoBase = cteEsperado(g.valorNF);
  let esperado = esperadoBase;
  let diff = pago - esperadoBase;
  const pct = g.valorNF > 0 ? pago / g.valorNF : 0;
  let tde = false;
  let freteMin = false;
  let freteMinExtra = 0;
  let freteMinUf = '';
  let freteMinBase = 0;
  const uf = normUf(g.uf) || normUf((ctes.find(c => c.uf) || {}).uf);
  const billedForOc = billedCtes.filter(c => num(c.pago) > 0 && !isCteDevDeltaOk(c.numCte));
  const splitRe = splitCtesReentrega(billedCtes, g.valorNF, when);
  const reentNow = !!(splitRe && splitRe.reent.length);
  const overchargeFlag = !!(!allCteExcl && !temDevolucao && !reentNow && billedForOc.length >= 2);
  const overchargeEach = overchargeFlag ? num(billedForOc.find(c => num(c.pago) > 0)?.pago) : 0;
  // Same pattern with a devolução: each return needs a responsible party (Delta or Unilog).
  const devExplainFlag = !!(identicalDistinct && nCte >= 2 && temDevolucao);

  let status, motivo;
  // Legacy lines (no distinct Num. CTE) repeating the NF-level frete → classify like a single charge.
  if (nCte === 1 || (coalescedOnce && !temDevolucao)) {
    const judged = analyzeSingleCteMotivo(pago, esperadoBase, pct, uf, when);
    status = judged.status;
    motivo = judged.motivo;
    tde = !!judged.tde;
    freteMin = !!judged.freteMin;
    freteMinExtra = num(judged.freteMinExtra);
    freteMinUf = judged.freteMinUf || '';
    freteMinBase = num(judged.freteMinBase);
    if (coalescedOnce && nCte > 1) {
      motivo = `${nCte} CT-e com total fatura repetido nas linhas quinzenais — pago ${fmtMoney(pago)} (1×, não ×${nCte}). `
        + motivo;
    }
  } else {
    const nDev = ctes.filter(c => c.devolucao).length;
    const pendente = ctes.filter(c => c.validacao === 'pendente').length;
    if (isTdeDiff(diff, when)) tde = true;
    const tdeNote = tde ? ` Excedente ${fmtMoney(fteTdeMatch(diff, when) || fteTdeDe(when))} = TDE (não é divergência de valor).` : '';
    if (temDevolucao) {
      status = 'dev';
      motivo = `${nCte} CT-e (${nDev} devolução). Total ${fmtMoney(pago)} (${fmtPct(pct)} da NF) vs esperado ${fmtMoney(esperadoBase)} — desvio ${fmtMoney(pago - esperadoBase)}. Validar cada CT-e abaixo${pendente ? ` (${pendente} pendentes)` : ''}.${tdeNote}`;
    } else {
      status = 'flag';
      motivo = `${nCte} CT-e sem devolução. Total ${fmtMoney(pago)} (${fmtPct(pct)} da NF) — desvio ${fmtMoney(pago - esperadoBase)}. Cada CT-e precisa de validação individual${pendente ? ` (${pendente} pendentes)` : ''}.${tdeNote}`;
    }
    if (splitRe && splitRe.tdeUmaVez) tde = true;
    const tdeCte = nfTdeCobrada(billedCtes, esperadoBase, when);
    if (tdeCte.gross > 0) tde = true;
  }

  const qzDupCtes = ctes.filter(c => c.qzAlsoIn?.length && !c.cobrancaExcluir);
  const qzDupPago = qzDupCtes.reduce((s, c) => s + c.qzAlsoIn.reduce((a, w) => a + num(w.pago), 0), 0);
  if (qzDupCtes.length) {
    motivo += ` ⚠️ ${qzDupCtes.length} CT-e faturado(s) em 2 quinzenas (${fmtMoney(qzDupPago)} repetido) — contado 1× aqui; reclamar à Unilog.`;
  }
  const qzForaCtes = ctes.filter(c => c.qzForaQz && !c.cobrancaExcluir);
  const qzForaPago = qzForaCtes.reduce((s, c) => s + num(c.pago), 0);
  if (qzForaCtes.length) {
    const where = [...new Set(qzForaCtes.map(c => `Dt CTE em ${c.qzForaQz.label}, faturado em ${c.qzFirst?.quinzenaLabel || '?'}`))].join('; ');
    motivo += ` 📅 ${qzForaCtes.length} CT-e fora da quinzena (${where}) — fica no total do ficheiro que o faturou.`;
  }
  if (overchargeFlag && !temDevolucao) {
    const ocN = billedForOc.length;
    if (identicalDistinct) {
      const eachPct = g.valorNF > 0 ? overchargeEach / g.valorNF : 0;
      motivo += ` 💰 Possível cobrança a mais: ${ocN} CT-e distintos com o mesmo valor (${fmtMoney(overchargeEach)} cada ≈ ${fmtPct(eachPct)} da NF inteira) — total ${fmtMoney(pago)} vs esperado ${fmtMoney(esperado)}. Validar se são válidos.`;
    } else {
      motivo += ` 💰 Possível cobrança a mais: ${ocN} CT-e na cobrança — total ${fmtMoney(pago)} vs esperado ${fmtMoney(esperado)}. Fica na lista até validar (OK) ou recusar (KO).`;
    }
  }
  if (devExplainFlag) {
    motivo += ` ↩ Devolução por explicar: ${nCte} CT-e distintos com o mesmo valor — indicar responsabilidade (Delta ou Unilog).`;
  }
  const reentLines = splitRe ? splitRe.reent : [];
  if (reentLines.length && billedCtes.filter(c => num(c.pago) > 0).length >= 2) {
    const reentPago = reentLines.reduce((s, c) => s + num(c.pago), 0);
    const tdeNota = splitRe && splitRe.tdeUmaVez ? ` TDE ${fmtMoney(splitRe.tdeNoBase)} uma vez na NF.` : '';
    motivo += ` 🔁 Reentrega: ${reentLines.length} CT-e (${fmtMoney(reentPago)}).${tdeNota}`;
  }

  if (exclPagoCte > 0.005) {
    motivo += ` 🚫 ${exclRaw.length} CT-e não validado(s) pela Unilog (−${fmtMoney(exclPagoCte)} c/ impostos) — fora da cobrança.`;
  }

  return settleAceite({
    nf: g.nf, cliente: g.cliente || g.destinatario || '', destinatario: g.destinatario || '',
    transfInterna: !!g.transfInterna,
    transportador: g.transportador, modalidade: g.modalidade,
    valorNF: g.valorNF, valorUnilog: g.valorNF, valorSAP: null, valorDiff: null,
    sapFound: false, sapMissing: false, sapAnomalyType: '', sapAnomalyReason: '',
    sapValorMismatch: false,
    nCte, pago, esperado, diff, pct, status, motivo, ctes, tde, uf,
    tdeUmaVez: !!(splitRe && splitRe.tdeUmaVez) || nfTdeCobrada(billedCtes, esperadoBase, when).gross > 0,
    tdeNoBase: (() => {
      const hit = nfTdeCobrada(billedCtes, esperadoBase, when);
      if (hit.gross > 0) return hit.gross;
      return splitRe ? num(splitRe.tdeNoBase) : 0;
    })(),
    freteMin, freteMinExtra, freteMinUf, freteMinBase,
    temDevolucao, dtNF: g.dtNF,
    dtNFQz: g.dtNFQz || g.dtNF || null,
    qtdCteFromSource: g.qtdCteFromSource || 0,
    pagoCoalescedOnce: !!coalescedOnce,
    overchargeFlag,
    overchargeEach,
    devExplainFlag,
    qzDupCount: qzDupCtes.length,
    qzDupPago,
    qzForaCount: qzForaCtes.length,
    qzForaPago,
    exclPagoCte,
    nExclCte: exclRaw.length,
    cobrancaExcluirCte: allCteExcl,
    mesKey: g.mesKey || g.qzMesKey || null,
    qzMesKey: g.qzMesKey || g.mesKey || null
  });
}

function settleAceite(rec) {
  if (!rec) return rec;
  if (rec.esperadoBase == null) rec.esperadoBase = num(rec.esperado);
  const base = rec.esperadoBase;
  rec.esperado = base;
  const raw = num(rec.pago) - base;
  let min = 0, tde = 0, devDelta = 0;
  if (rec.freteMin) min = Math.max(0, num(rec.freteMinExtra));
  if (rec.tde) {
    const aberto = Math.max(0, raw - min);
    if (rec.tdeUmaVez) {
      const cap = num(rec.tdeNoBase) > 0 ? num(rec.tdeNoBase) : fteTdeDe(rec) * CTE_TAX_GROSSUP;
      tde = Math.min(aberto, cap);
    } else tde = aberto;
  }

  const hits = nfDevDeltaHits(rec);
  hits.forEach(stampCteDevDelta);
  rec.nDevDeltaCte = hits.length;
  if (hits.length) rec.temDevolucao = true;

  const resp = effectiveRespForNf(rec.nf, rec);
  // Culpa Unilog: a TDE cobrada fica na diferença, para a Unilog a devolver se a reclamação se confirmar.
  // Na reentrega, se o CT-e de embarque já trouxe a TDE, essa taxa fica no esperado e não se discute no segundo CT-e.
  const tdeJaNoEmbarque = nfReentregaTdeNoEmbarque(rec);
  const tdeEsperado = (resp === 'Unilog' && !tdeJaNoEmbarque) ? 0 : tde;
  if (resp === 'Delta') {
    // NF só com o original + retornos Delta (ou só Delta) — todo o excedente é válido.
    devDelta = Math.max(0, raw - min - tdeEsperado);
    rec.devDelta = true;
  } else if (hits.length) {
    // NF mista: só o pago dos CT-e reconhecidos sai da diferença; o resto fica por validar.
    const hitPago = hits.reduce((s, c) => s + num(c.pago), 0);
    devDelta = Math.max(0, Math.min(raw - min - tdeEsperado, hitPago));
    rec.devDelta = devDelta > 0.005;
  } else {
    rec.devDelta = false;
  }

  const mark = getNfOk(rec.nf);
  const cteSum = cteValidacaoSummary(rec);
  rec.cteValN = cteSum.nVal;
  rec.cteRejN = cteSum.nRej;
  rec.ctePendN = cteSum.nPend;
  const verdict = effectiveVerdictForNf(rec.nf, rec.temDevolucao, rec);
  rec.custoOk = verdict === 'ok' ? 1 : 0;
  rec.custoKo = (verdict === 'ko' || verdict === 'parcial') ? 1 : 0;
  rec.verdictParcial = verdict === 'parcial' ? 1 : 0;
  const remain = Math.max(0, raw - min - tdeEsperado - devDelta);
  let manual = 0;
  if (rec.custoOk) manual = remain;
  else if (cteSum.complete) manual = Math.min(remain, Math.max(0, cteSum.validadoPago - base));
  rec.aceiteMin = min;
  rec.aceiteTde = tdeEsperado;
  rec.tdeCobrada = tde;
  rec.aceiteDevDelta = devDelta;
  rec.aceiteManual = manual;
  rec.aceiteDesconto = 0;
  // Mínimo e TDE fazem parte do esperado, excepto quando a culpa é Unilog: aí a TDE cobrada fica a devolver.
  rec.esperado = base + min + tdeEsperado;
  rec.aceite = devDelta + manual;
  // OK / Delta fica em adicionais válidos (assumido). Culpa Unilog e o que
  // ainda ninguém assumiu ficam no não esperado até a Unilog validar a NF ou
  // o CT-e — aí saem da lista e entram nos ajustes. O crédito do boleto já
  // validado sai no total, não NF a NF.
  rec.ajusteDevolvido = 0;
  rec.ajusteDevOficial = false;
  const refund = Math.max(0, remain - manual);
  rec.diff = raw - min - tdeEsperado - rec.aceite;
  const deltaNote = ' Responsabilidade Delta — o excedente conta como custo válido, fora da diferença.';
  const okMark = ' Validado manualmente — ';
  const koMark = ' KO — a reclamar Unilog';
  rec.motivo = String(rec.motivo || '')
    .replace(/ Responsabilidade Delta — o excedente conta como custo válido, fora da diferença\.$/, '')
    .replace(/ CT-e [0-9, ]+ reconhecido\(s\) como devolução responsabilidade Delta — custo válido\./g, '')
    .replace(/ Validado manualmente — [^.]*\./, '')
    .replace(/ KO — a reclamar Unilog( — [^.]+)?\./, '')
    .replace(/ Validado parcial — [^.]*\./g, '')
    .replace(/ Todos os CT-e validados\./g, '')
    .replace(/ Todos os CT-e rejeitados — a reclamar Unilog( — [^.]+)?\./g, '')
    .replace(/ Fora da cobrança — transferência\./g, '')
    .replace(/ Transferência nunca paga — fora dos ajustes\./g, '')
    .replace(/ Fora da cobrança — CT-e não validado Unilog( \(ajuste\))?\./g, '')
    .replace(/ Desconto anomalia SAP \(Unilog\) — saldo zerado\./g, '')
    .replace(/ Unilog devolve — .+ em ajustes de cobrança\./g, '')
    .replace(/ Culpa Unilog — .+ fica no não esperado até a Unilog aceitar o desconto\./g, '');
  if (hits.length) {
    const nums = hits.map(c => c.numCte).filter(Boolean).join(', ');
    rec.motivo += ` CT-e ${nums} reconhecido(s) como devolução responsabilidade Delta — custo válido.`;
  }
  if (rec.devDelta && devDelta > 0.005) rec.motivo += deltaNote;
  const notaEsc = String(mark?.nota || '').replace(/\s+/g, ' ').trim()
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  if (resp === 'Unilog' && refund > 0.005) {
    rec.motivo += ` Culpa Unilog — ${fmtMoney(refund)} fica no não esperado até a Unilog aceitar o desconto.`;
  }
  if (manual > 0.005 && rec.custoOk) rec.motivo += okMark + (notaEsc || 'custo adicional aceite') + '.';
  else if (rec.custoKo && verdict !== 'parcial' && !cteSum.complete) rec.motivo += koMark + (notaEsc ? ' — ' + notaEsc : '') + '.';
  if (cteSum.complete) {
    const rejTxt = cteSum.billed.filter(c => cteValidacaoOf(c) === 'rejeitado').map(c => {
      const m = String(c.motivoUnilog || '').replace(/\s+/g, ' ').trim()
        .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
      return m ? `CT-e ${c.numCte}: ${m}` : `CT-e ${c.numCte}`;
    }).join('; ');
    if (cteSum.nVal === cteSum.billed.length) rec.motivo += ' Todos os CT-e validados.';
    else if (cteSum.nRej === cteSum.billed.length) rec.motivo += ' Todos os CT-e rejeitados — a reclamar Unilog' + (rejTxt ? ' — ' + rejTxt : '') + '.';
    else rec.motivo += ` Validado parcial — ${cteSum.nVal} aceite, ${cteSum.nRej} rejeitado (a reclamar Unilog)` + (rejTxt ? ': ' + rejTxt : '') + '.';
  }
  applyCobrancaAjustes(rec);
  refreshCobrancaFlags(rec);
  applyCteValidacaoStatus(rec);
  return rec;
}

/** NF deixa «Investigar» quando todos os CT-e faturados estão Validado ou Rejeitado, ou OK/KO da NF. */
function applyCteValidacaoStatus(rec) {
  if (!rec || rec.cobrancaExcluir || rec.cobrancaDescontoSap) return rec;
  const sum = cteValidacaoSummary(rec);
  if (sum.complete) {
    if (sum.nVal === sum.billed.length) rec.status = 'ok';
    else if (sum.nRej === sum.billed.length) rec.status = 'ko';
    else rec.status = 'parcial';
    return rec;
  }
  if (rec.temDevolucao || rec.status === 'dev') return rec;
  if (rec.custoOk) rec.status = 'ok';
  else if (rec.verdictParcial) rec.status = 'parcial';
  else if (rec.custoKo) rec.status = 'ko';
  return rec;
}

/** Transferências / CT-e inválidos fora da fatura + desconto anomalias SAP (Unilog). */
function applyCobrancaAjustes(rec) {
  if (!rec) return rec;
  const k = normNFKey(rec.nf);
  const isTransf = isNfTransferencia(rec);
  rec.cobrancaExcluir = isTransf || !!rec.cobrancaExcluirCte;
  rec.cobrancaDescontoSap = fteAjustesDfb() && FTE_COBRANCA_DESC_SAP.has(k);
  if (rec.cobrancaExcluir) {
    rec.cobrancaMotivo = isTransf
      ? 'Transferência — nunca paga pela Delta; informativo, não entra nos ajustes de cobrança.'
      : 'CT-e não validado/aprovado pela Unilog — abatimento nos ajustes de cobrança.';
    // NF só com CT-e inválidos: pago na cobrança fica 0; o valor oficial sai em exclPagoCte / ajustes.
    if (!isTransf) rec.pago = 0;
    rec.diff = 0;
    rec.aceite = 0;
    rec.aceiteMin = 0;
    rec.aceiteTde = 0;
    rec.aceiteDevDelta = 0;
    rec.aceiteManual = 0;
    rec.aceiteDesconto = 0;
    if (rec.esperadoBase != null) rec.esperado = rec.esperadoBase;
    rec.ajusteDevolvido = 0;
    rec.ajusteDevOficial = false;
    rec.custoOk = 0;
    rec.custoKo = 0;
    if (isTransf && !/Transferência nunca paga — fora dos ajustes\./.test(rec.motivo || '')) {
      rec.motivo = (rec.motivo || '') + ' Transferência nunca paga — fora dos ajustes.';
    } else if (!isTransf && !/Fora da cobrança — CT-e não validado Unilog \(ajuste\)\./.test(rec.motivo || '')) {
      rec.motivo = (rec.motivo || '') + ' Fora da cobrança — CT-e não validado Unilog (ajuste).';
    }
    return rec;
  }
  if (rec.cobrancaDescontoSap) {
    // Saldo da anomalia = pago destas NFs (Σ R$ 217,46). Sai da cobrança; Δ frete também zera.
    rec.aceiteDesconto = num(rec.pago);
    rec.diff = 0;
    rec.aceite = 0;
    if (rec.esperadoBase != null) rec.esperado = rec.esperadoBase;
    rec.aceiteMin = 0;
    rec.aceiteTde = 0;
    rec.aceiteDevDelta = 0;
    rec.aceiteManual = 0;
    rec.ajusteDevolvido = 0;
    rec.ajusteDevOficial = false;
    rec.custoOk = 0;
    rec.custoKo = 0;
    rec.cobrancaMotivo = 'Desconto anomalia SAP reconhecido pela Unilog — saldo zerado.';
    if (!/Desconto anomalia SAP \(Unilog\) — saldo zerado\./.test(rec.motivo || '')) {
      rec.motivo = (rec.motivo || '') + ' Desconto anomalia SAP (Unilog) — saldo zerado.';
    }
  }
  return rec;
}

function rebuildNfAfterCteEdit(nf) {
  if (!nf) return nf;
  const rebuilt = buildNfRecord({
    nf: nf.nf, cliente: nf.cliente, destinatario: nf.destinatario, transfInterna: nf.transfInterna,
    transportador: nf.transportador, modalidade: nf.modalidade,
    valorNF: nf.valorNF, ctes: nf.ctes, temDevolucao: nf.temDevolucao, dtNF: nf.dtNF,
    dtNFQz: nf.dtNFQz, qtdCteFromSource: nf.qtdCteFromSource,
    mesKey: nf.mesKey, qzMesKey: nf.qzMesKey, uf: nf.uf
  });
  Object.assign(nf, rebuilt);
  delete nf.mesRef;
  delete nf.dtRef;
  enrichNF(nf);
  return nf;
}

function setCteValidacao(nfStr, cteKey, value) {
  const nf = currentNFs.find(x => String(x.nf) === String(nfStr));
  if (!nf) return;
  const idx = nf.ctes.findIndex(c => c.cteKey === cteKey);
  if (idx < 0) return;
  const next = value === 'validado' || value === 'rejeitado' ? value : 'pendente';
  nf.ctes[idx].validacao = next;
  patchCteValPersist(nfStr, cteKey, {
    validacao: next,
    numCte: nf.ctes[idx].numCte,
    motivo: nf.ctes[idx].motivoUnilog || ''
  }, { flushNow: true });
  rebuildNfAfterCteEdit(nf);
  refreshOverchargeSurfaces();
  refreshCostView(nfStr);
}

function setCteMotivo(nfStr, cteKey, motivo, numCte) {
  const nf = currentNFs.find(x => String(x.nf) === String(nfStr));
  const cte = nf?.ctes?.find(c => c.cteKey === cteKey);
  if (cte) cte.motivoUnilog = motivo;
  patchCteValPersist(nfStr, cteKey, {
    motivo: motivo || '',
    numCte: numCte || cte?.numCte || '',
    validacao: cte ? cteValidacaoOf(cte) : ''
  });
}

function reopenNfDetail(nfStr) {
  const nfRec = currentNFs.find(n => String(n.nf) === String(nfStr));
  if (!nfRec) return;
  document.querySelectorAll('.detail-row').forEach(d => d.remove());
  const rows = $('nfTableBody')?.querySelectorAll('tr.row-clickable') || [];
  for (const row of rows) {
    if (String(row.dataset.nf || '') === String(nfStr)
      || String(row.cells[0]?.textContent || '').replace(/\s+/g, ' ').trim().startsWith(String(nfStr))) {
      toggleDetail(row, nfRec);
      break;
    }
  }
}

function cteMotivoInputHtml(nf, c) {
  const key = c.cteKey || normCteKey(c);
  return `<input type="text" class="cte-val-motivo" data-nf="${fteEscAttr(nf)}" data-key="${fteEscAttr(key)}" data-num="${fteEscAttr(c.numCte || '')}" value="${fteEscAttr(c.motivoUnilog || '')}" placeholder="Motivo para a Unilog…">`;
}

function cteMotivoStackHtml(x, opts = {}) {
  const billed = billedCtesOf(x).filter(c => num(c.pago) > 0.005);
  let list = billed;
  if (opts.onlyRejeitado) {
    const rej = billed.filter(c => cteValidacaoOf(c) === 'rejeitado');
    if (rej.length) list = rej;
  }
  if (!list.length) return '<span class="muted">—</span>';
  return `<div class="cte-motivo-stack">${list.map(c =>
    `<label class="cte-motivo-line"><span class="muted">${fteEscAttr(c.numCte || 'CT-e')}</span>${cteMotivoInputHtml(x.nf, c)}</label>`
  ).join('')}</div>`;
}

function cteMotivoSortKey(x) {
  return billedCtesOf(x).map(c => String(c.motivoUnilog || '').trim()).filter(Boolean).join(' ');
}

function bindCteValInputs(root) {
  if (!root) return;
  root.querySelectorAll('.cte-val-btn').forEach(btn => {
    btn.addEventListener('click', e => {
      e.stopPropagation();
      setCteValidacao(btn.dataset.nf, btn.dataset.key, btn.dataset.val);
    });
  });
  root.querySelectorAll('.cte-val-motivo').forEach(inp => {
    inp.addEventListener('click', e => e.stopPropagation());
    inp.addEventListener('input', () => {
      setCteMotivo(inp.dataset.nf, inp.dataset.key, inp.value, inp.dataset.num);
    });
  });
}

function processRows(rows, fileName, sheetName, headers, opts = {}) {
  lastCtePack = { rows, fileName, sheetName, headers, source: opts.source || 'conciliacao' };
  cteAnalysisSource = opts.source || 'conciliacao';

  setLoadbar('A processar ' + rows.length + ' linhas (folha "' + sheetName + '")...');

  const byNF = {};
  rows.forEach(r => {
    const nf = r.nf;
    if (nf === null || nf === undefined || String(nf).trim() === '') return;
    const nfKey = normNFKey(nf);
    if (!byNF[nfKey]) byNF[nfKey] = {
      nf: String(nf).trim(), valorNF: num(r.valorNF), transportador: r.transportador || '-',
      modalidade: r.modalidade || '-', destinatario: r.destinatario || '', transfInterna: !!r.transfInterna,
      ctes: [], temDevolucao: false,
      dtNF: r.dtNF || r.dtNFQz || null,
      dtNFQz: r.dtNFQz || r.dtNF || null,
      cliente: '', qtdCteFromSource: 0,
      mesKey: r.mesKey || r.qzMesKey || null,
      qzMesKey: r.qzMesKey || r.mesKey || null,
      uf: normUf(r.uf)
    };
    const g = byNF[nfKey];
    const qtdRow = num(r.qtdCte);
    if (qtdRow > g.qtdCteFromSource) g.qtdCteFromSource = qtdRow;
    if (num(r.valorNF) > g.valorNF) g.valorNF = num(r.valorNF);
    if (r.transportador && g.transportador === '-') g.transportador = r.transportador;
    if (r.destinatario && !g.destinatario) g.destinatario = r.destinatario;
    if (r.transfInterna) g.transfInterna = true;
    if (r.modalidade && g.modalidade === '-') g.modalidade = r.modalidade;
    const rowDtNF = r.dtNFQz || r.dtNF;
    if (rowDtNF) {
      g.dtNFQz = pickEarliestDateValue(g.dtNFQz, rowDtNF);
      g.dtNF = pickEarliestDateValue(g.dtNF, rowDtNF);
    }
    if (!g.mesKey && (r.mesKey || r.qzMesKey)) {
      g.mesKey = r.mesKey || r.qzMesKey;
      g.qzMesKey = r.qzMesKey || r.mesKey;
    }
    const isDev = isDevolucaoFlag(r.devolucao);
    g.ctes.push({
      numCte: r.numCte, dtCte: r.dtCte, pago: num(r.pago),
      devolucao: isDev,
      tipoOp: r.tipoOp, peso: num(r.peso),
      qzFirst: r.qzFirst || null, qzAlsoIn: r.qzAlsoIn || null, qzForaQz: r.qzForaQz || null,
      uf: normUf(r.uf) || g.uf || ''
    });
    if (!g.uf && r.uf) g.uf = normUf(r.uf);
    if (isDev) g.temDevolucao = true;
  });

  let nfList = Object.values(byNF).map(buildNfRecord);

  nfList = applySapToList(nfList);
  nfList.sort((a, b) => b.diff - a.diff);
  currentNFs = nfList;
  currentSummary = computeSummary(nfList, fileName);
  tableSort = { col: 'diff', dir: -1 };
  selectedMonth = '';

  if (!nfList.length) {
    const cols = (headers && headers.length) ? headers.join(', ') : '(não detetadas)';
    setLoadbar('0 notas fiscais encontradas na folha "' + sheetName + '". Colunas: ' + cols, true);
    switchFteTab('carregamento');
    fteToast('Não foi possível ler notas fiscais — verifica se o ficheiro tem a coluna "Nota Fiscal".');
    return;
  }

  renderAll();
  showResultsView(opts);
  if (!_fteSkipAutosave && opts.autosave !== false) autosaveToCloud();
}

/** Chunked processRows — yields every ~800 lines so the main thread stays responsive. */
async function processRowsAsync(rows, fileName, sheetName, headers, opts = {}) {
  lastCtePack = { rows, fileName, sheetName, headers, source: opts.source || 'conciliacao' };
  cteAnalysisSource = opts.source || 'conciliacao';

  setLoadbar('A processar ' + rows.length + ' linhas (folha "' + sheetName + '")...');
  fteSetProcessing(true, 'A processar ' + rows.length + ' linhas…');

  const byNF = {};
  const CHUNK = 800;
  for (let i = 0; i < rows.length; i += CHUNK) {
    const end = Math.min(i + CHUNK, rows.length);
    for (let j = i; j < end; j++) {
      const r = rows[j];
      const nf = r.nf;
      if (nf === null || nf === undefined || String(nf).trim() === '') continue;
      const nfKey = normNFKey(nf);
      if (!byNF[nfKey]) byNF[nfKey] = {
        nf: String(nf).trim(), valorNF: num(r.valorNF), transportador: r.transportador || '-',
        modalidade: r.modalidade || '-', destinatario: r.destinatario || '', transfInterna: !!r.transfInterna,
        ctes: [], temDevolucao: false,
        dtNF: r.dtNF || r.dtNFQz || null,
        dtNFQz: r.dtNFQz || r.dtNF || null,
        cliente: '', qtdCteFromSource: 0,
        mesKey: r.mesKey || r.qzMesKey || null,
        qzMesKey: r.qzMesKey || r.mesKey || null,
        uf: normUf(r.uf)
      };
      const g = byNF[nfKey];
      const qtdRow = num(r.qtdCte);
      if (qtdRow > g.qtdCteFromSource) g.qtdCteFromSource = qtdRow;
      if (num(r.valorNF) > g.valorNF) g.valorNF = num(r.valorNF);
      if (r.transportador && g.transportador === '-') g.transportador = r.transportador;
      if (r.destinatario && !g.destinatario) g.destinatario = r.destinatario;
      if (r.transfInterna) g.transfInterna = true;
      if (r.modalidade && g.modalidade === '-') g.modalidade = r.modalidade;
      const rowDtNF = r.dtNFQz || r.dtNF;
      if (rowDtNF) {
        g.dtNFQz = pickEarliestDateValue(g.dtNFQz, rowDtNF);
        g.dtNF = pickEarliestDateValue(g.dtNF, rowDtNF);
      }
      if (!g.mesKey && (r.mesKey || r.qzMesKey)) {
        g.mesKey = r.mesKey || r.qzMesKey;
        g.qzMesKey = r.qzMesKey || r.mesKey;
      }
      const isDev = isDevolucaoFlag(r.devolucao);
      g.ctes.push({
        numCte: r.numCte, dtCte: r.dtCte, pago: num(r.pago),
        devolucao: isDev,
        tipoOp: r.tipoOp, peso: num(r.peso),
        qzFirst: r.qzFirst || null, qzAlsoIn: r.qzAlsoIn || null, qzForaQz: r.qzForaQz || null,
        uf: normUf(r.uf) || g.uf || ''
      });
      if (!g.uf && r.uf) g.uf = normUf(r.uf);
      if (isDev) g.temDevolucao = true;
    }
    if (end < rows.length) {
      await fteYield(`A processar ${end}/${rows.length} linhas…`);
    }
  }

  await fteYield('A classificar NFs…');
  let nfList = Object.values(byNF).map(buildNfRecord);
  nfList = applySapToList(nfList);
  nfList.sort((a, b) => b.diff - a.diff);
  currentNFs = nfList;
  currentSummary = computeSummary(nfList, fileName);
  tableSort = { col: 'diff', dir: -1 };
  selectedMonth = '';

  if (!nfList.length) {
    const cols = (headers && headers.length) ? headers.join(', ') : '(não detetadas)';
    setLoadbar('0 notas fiscais encontradas na folha "' + sheetName + '". Colunas: ' + cols, true);
    switchFteTab('carregamento');
    fteToast('Não foi possível ler notas fiscais — verifica se o ficheiro tem a coluna "Nota Fiscal".');
    return;
  }

  await fteYield('A desenhar Análise CT-e…');
  renderAll();
  showResultsView(opts);
  if (!_fteSkipAutosave && opts.autosave !== false) autosaveToCloud();
}

function isForaCobranca(x) {
  return !!(x && (x.cobrancaExcluir || x.cobrancaDescontoSap));
}

/**
 * Parte o que ainda não está nos ajustes:
 * não esperado = culpa Unilog por validar + CT-e repetido noutra quinzena;
 * responsabilidade por apurar = cobrado e ainda sem decisão (nem Delta, nem Unilog, nem OK).
 * O crédito de devoluções já no boleto sai da fila Unilog (já está nos ajustes).
 */
function naoEsperadoParts(excessoUnilog, excessoAberto, qzDup, credito) {
  const creditoUnilogDev = Number(credito != null ? credito : (fteAjustesDfb() ? FTE_COBRANCA_CREDITO_UNILOG_DEV : 0)) || 0;
  const unilog = Math.max(0, num(excessoUnilog));
  const aberto = num(excessoAberto);
  const dup = Math.max(0, num(qzDup));
  const creditoNaFila = Math.min(creditoUnilogDev, unilog);
  const unilogPorValidar = unilog - creditoNaFila;
  const naoAssumido = aberto - (creditoUnilogDev - creditoNaFila);
  return {
    unilogPorValidar,
    naoAssumido,
    qzDup: dup,
    creditoNaFila,
    total: unilogPorValidar + naoAssumido + dup
  };
}

function computeSummary(list, fileName) {
  // Transferências + anomalias SAP com desconto saem dos totais de cobrança.
  const billed = list.filter(x => !isForaCobranca(x));
  const excluded = list.filter(x => x.cobrancaExcluir);
  const descSapList = list.filter(x => x.cobrancaDescontoSap);
  const totalPago = billed.reduce((s, x) => s + x.pago, 0);
  const totalValorNF = billed.reduce((s, x) => s + x.valorNF, 0);
  const totalEsperado = billed.reduce((s, x) => s + x.esperado, 0);
  const totalAceite = billed.reduce((s, x) => s + aceiteAdicionalOf(x), 0);
  const aceiteDevLista = billed.reduce((s, x) => s + (nfIsDevolucaoLista(x) ? aceiteAdicionalOf(x) : 0), 0);
  const aceiteReentrega = billed.reduce((s, x) => s + (nfIsReentrega(x) ? aceiteAdicionalOf(x) : 0), 0);
  const aceiteOutros = billed.reduce((s, x) => s + Math.max(0, num(x.aceite) - aceiteAdicionalOf(x)), 0);
  const excessoBruto = billed.reduce((s, x) => s + num(x.diff), 0);
  let ajusteDevOficial = 0, ajusteDevExtra = 0;
  let excessoUnilog = 0, excessoAberto = 0, qzDupNaoEsperado = 0, nPorApurar = 0, difNormal = 0, difOutraLista = 0;
  billed.forEach(x => {
    const moved = num(x.ajusteDevolvido);
    if (moved > 0) {
      if (x.ajusteDevOficial) ajusteDevOficial += moved;
      else ajusteDevExtra += moved;
    }
    // Delta e OK já saíram do diff (assumidos). Abaixo de R$ 3 é normal.
    // Devolução e reentrega por justificar ficam só nessas listas.
    if (culpaRespOf(x) === 'Unilog') excessoUnilog += num(x.diff);
    else if (nfDifNormal(x)) difNormal += num(x.diff);
    else if (nfEmListaDevOuReent(x)) difOutraLista += num(x.diff);
    else excessoAberto += num(x.diff);
    if (nfSemDecisao(x)) nPorApurar++;
    qzDupNaoEsperado += num(x.qzDupPago);
  });
  const creditoUnilogDev = fteAjustesDfb() ? FTE_COBRANCA_CREDITO_UNILOG_DEV : 0;
  // O boleto já está nos ajustes. Não há lista de CT-e desse crédito, por isso
  // sai em bloco da fila Unilog. Duplicados de quinzena foram cobrados e não entram no débito 1×.
  const partesNaoEsperado = naoEsperadoParts(excessoUnilog, excessoAberto, qzDupNaoEsperado, creditoUnilogDev);
  const porAprovarUnilog = partesNaoEsperado.unilogPorValidar;
  const naoAssumido = partesNaoEsperado.naoAssumido;
  const creditoGap = creditoUnilogDev;
  const ajusteDevAcima = 0;
  const excesso = partesNaoEsperado.total;
  const dates = list.flatMap(x => x.ctes.map(c => parseCteDateValue(c.dtCte))).filter(Boolean);
  const periodoInicio = dates.length ? new Date(Math.min(...dates)) : null;
  const periodoFim = dates.length ? new Date(Math.max(...dates)) : null;

  const byStatus = { ok: 0, fix165: 0, min: 0, dev: 0, flag: 0, parcial: 0, ko: 0, low: 0 };
  const excessoByStatus = { ok: 0, fix165: 0, min: 0, dev: 0, flag: 0, parcial: 0, ko: 0, low: 0 };
  const pagoByStatus = { ok: 0, fix165: 0, min: 0, dev: 0, flag: 0, parcial: 0, ko: 0, low: 0 };
  let nUnicoCte = 0, nMultiplosCte = 0;
  let excessoPositivo = 0, deficit = 0;

  let nValorMismatch = 0, nSapMatched = 0, nSapMissing = 0;
  let nFreteMin = 0, freteMinExtra = 0;
  let aceiteMin = 0, aceiteTde = 0, aceiteDevDelta = 0, aceiteManual = 0, aceiteDesconto = 0;
  let nDevDelta = 0, nDevDeltaCte = 0, nTde = 0, nValidado = 0;
  let nOneAbove = 0, excessoOne = 0, nMultiAbove = 0, excessoMulti = 0;
  billed.forEach(x => {
    const st = byStatus[x.status] == null ? 'flag' : x.status;
    if (byStatus[st] == null) byStatus[st] = 0;
    if (excessoByStatus[st] == null) excessoByStatus[st] = 0;
    if (pagoByStatus[st] == null) pagoByStatus[st] = 0;
    byStatus[st]++;
    excessoByStatus[st] += x.diff;
    pagoByStatus[st] += x.pago;
    if (x.nCte === 1) nUnicoCte++; else nMultiplosCte++;
    if (x.diff > 0) excessoPositivo += x.diff;
    else if (x.diff < 0) deficit += x.diff;
    if (num(x.diff) > 0.5) {
      if (x.nCte === 1) { nOneAbove++; excessoOne += num(x.diff); }
      else { nMultiAbove++; excessoMulti += num(x.diff); }
    }
    if (x.sapFound) nSapMatched++;
    if (x.sapMissing) nSapMissing++;
    if (x.sapValorMismatch) nValorMismatch++;
    if (x.freteMin) { nFreteMin++; freteMinExtra += num(x.freteMinExtra); }
    if (x.tde) nTde++;
    if (x.devDelta) nDevDelta++;
    nDevDeltaCte += Math.round(num(x.nDevDeltaCte)) || nfDevDeltaHits(x).length;
    if (x.custoOk) nValidado++;
    aceiteMin += num(x.aceiteMin);
    aceiteTde += num(x.aceiteTde);
    aceiteDevDelta += num(x.aceiteDevDelta);
    aceiteManual += num(x.aceiteManual);
  });

  const nDescSap = descSapList.length;
  const descSapPago = descSapList.reduce((s, x) => s + num(x.pago), 0);
  aceiteDesconto = descSapList.reduce((s, x) => s + num(x.aceiteDesconto || x.pago), 0);
  // Anomalias SAP ainda abertas (sem desconto / sem exclusão de transferência)
  const nSapMissingOpen = list.filter(x => x.sapMissing && !isForaCobranca(x)).length;
  // Transferências (NF 4555…) — informativo, nunca pagas. Ajuste = só CT-e Unilog oficiais.
  let exclPagoTransf = 0;
  excluded.forEach(x => {
    if (isNfTransferencia(x)) exclPagoTransf += num(x.pago);
  });
  const nExclCte = fteAjustesDfb() ? FTE_COBRANCA_EXCL_CTE.size : 0;
  const exclPagoCteNet = fteAjustesDfb() ? FTE_UNILOG_INVALID_NET_TOTAL : 0;
  const exclPagoCte = fteAjustesDfb() ? FTE_UNILOG_INVALID_GROSS_TOTAL : 0;
  const exclPago = exclPagoCte;
  const ajusteTde = tdePorCobrarTotal(list);
  const ajusteParts = ajusteCobrancaBreakdown(exclPagoCte, 0, qzDupNaoEsperado, ajusteTde);
  const ajusteCobranca = ajusteParts.total;
  const ajusteCobrancaNet = exclPagoCteNet;
  // Débito = o que a Unilog cobrou, 1× por CT-e. Transferências nunca pagas ficam de fora.
  // Na DFB, os CT-e inválidos e o desconto SAP entram aqui e saem nos ajustes. Na QB não há essa lista.
  const debitoUnilog = totalPago + exclPagoCte + (fteAjustesDfb() ? FTE_COBRANCA_DESC_SAP_TOTAL : 0);

  return {
    fileName, totalNF: billed.length, totalPago, debitoUnilog, totalValorNF, totalEsperado, excesso,
    excessoBruto, excessoUnilog, excessoAberto, porAprovarUnilog, naoAssumido, nPorApurar, qzDupNaoEsperado,
    naoEsperado: porAprovarUnilog,
    ajusteDup: qzDupNaoEsperado,
    ajusteTde,
    difOutraLista,
    creditoUnilogDev, creditoGap, ajusteDevOficial, ajusteDevExtra, ajusteDevAcima,
    pctPagoSobreNF: totalValorNF ? totalPago / totalValorNF : 0,
    excessoPositivo, deficit, excessoPct: totalEsperado ? excesso / totalEsperado : 0,
    periodoInicio, periodoFim, byStatus, excessoByStatus, pagoByStatus,
    nUnicoCte, nMultiplosCte, nValorMismatch, nSapMatched, nSapMissing,
    nFreteMin, freteMinExtra, totalAceite, difNormal, aceiteDevLista, aceiteReentrega, aceiteOutros,
    aceiteMin, aceiteTde, aceiteDevDelta, aceiteManual, aceiteDesconto, nDevDelta, nDevDeltaCte, nTde, nValidado,
    nOneAbove, excessoOne, nMultiAbove, excessoMulti,
    nExclCobranca: excluded.length, exclPago, nExclCte,
    exclPagoCte, exclPagoCteNet, exclPagoTransf,
    ajusteCobranca, ajusteCobrancaNet,
    nDescSap, descSapPago, nSapMissingOpen,
    sapLoaded: isSapLoaded()
  };
}

function getSapAnomalies(list) {
  if (!isSapLoaded()) return [];
  // Transferências e descontos já aprovados pela Unilog não entram nesta lista.
  return list.filter(x => x.sapMissing && !x.cobrancaExcluir && !x.cobrancaDescontoSap);
}

function cteIsReentrega(c, valorNF) {
  if (!c || c.cobrancaExcluir) return false;
  if (/re\s*-?\s*entrega/i.test(String(c.tipoOp || ''))) return true;
  return ctePagoIsReentrega(c.pago, valorNF);
}

function reentregaCtesOf(x) {
  if (!x || isForaCobranca(x)) return [];
  const billed = billedCtesOf(x).filter(c => num(c.pago) > 0);
  if (billed.length < 2) return [];
  const split = splitCtesReentrega(billed, x.valorNF ?? x.valorUnilog, x);
  return split ? split.reent : [];
}

function nfIsReentrega(x) {
  return reentregaCtesOf(x).length > 0;
}

/** Reentrega em que o CT-e de embarque já cobrou a TDE inteira. */
function nfReentregaTdeNoEmbarque(x) {
  if (!x || !nfIsReentrega(x)) return false;
  const billed = billedCtesOf(x).filter(c => num(c.pago) > 0);
  const split = splitCtesReentrega(billed, x.valorNF ?? x.valorUnilog, x);
  const embarque = split && split.base ? split.base : billed[0];
  if (!embarque) return false;
  const base = num(x.esperadoBase != null ? x.esperadoBase : x.esperado);
  const hit = cteTdeParte(embarque.pago, base, x);
  return !!(hit && !hit.half);
}

/** Adicional válido: só devolução ou reentrega com custo aceite. Mínimo e TDE ficam no esperado. */
function aceiteAdicionalOf(x) {
  if (!x || isForaCobranca(x)) return 0;
  if (!nfIsReentrega(x) && !nfIsDevolucaoLista(x)) return 0;
  return num(x.aceiteDevDelta) + num(x.aceiteManual);
}

function reentregaPagoOf(x) {
  return reentregaCtesOf(x).reduce((s, c) => s + num(c.pago), 0);
}

function nfIsDevolucaoLista(x) {
  if (!x || isForaCobranca(x) || nfIsReentrega(x)) return false;
  if (x.temDevolucao || x.status === 'dev') return true;
  return (x.ctes || []).some(c => c.devolucao && !c.cobrancaExcluir);
}

function culpaRespOf(x) {
  const r = effectiveRespForNf(x.nf, x);
  return r === 'Delta' || r === 'Unilog' ? r : '';
}

/** Abaixo de R$ 3, para mais ou para menos, conta como normal. */
const FTE_DIF_NORMAL_REAIS = 3;

/** Cobrado, sem decisão, e a diferença cabe na tolerância de R$ 3. */
function nfDifNormal(x) {
  if (!x || isForaCobranca(x)) return false;
  if (culpaRespOf(x)) return false;
  if (x.custoOk) return false;
  return Math.abs(num(x.diff)) < FTE_DIF_NORMAL_REAIS;
}

/** Já está na lista de devoluções ou de reentregas por justificar. */
function nfEmListaDevOuReent(x) {
  if (!x || isForaCobranca(x)) return false;
  if (culpaRespOf(x) || x.custoOk) return false;
  return nfIsReentrega(x) || nfIsDevolucaoLista(x);
}

/** Cobrado e ainda sem responsabilidade: nem Delta, nem Unilog, nem OK manual, e fora do normal. */
function nfSemDecisao(x) {
  if (!x || isForaCobranca(x)) return false;
  if (culpaRespOf(x)) return false;
  if (x.custoOk) return false;
  if (nfEmListaDevOuReent(x)) return false;
  return Math.abs(num(x.diff)) >= FTE_DIF_NORMAL_REAIS;
}

function responsabilidadePorApurarNFs(list = currentNFs) {
  return (list || []).filter(nfSemDecisao).sort((a, b) => num(b.diff) - num(a.diff));
}

function porApurarVisible(list) {
  const q = typeof cteNfSearchQuery === 'function' ? cteNfSearchQuery() : '';
  let rows = responsabilidadePorApurarNFs(list || currentNFs);
  if (q) rows = rows.filter(x => nfMatchesCteSearch(x, q));
  return rows;
}

function nfClienteKey(x) {
  return String(x?.cliente || '').trim().toUpperCase().replace(/\s+/g, ' ');
}

/** Mesmo cliente de TDE quando a Unilog gravou o nome de outra forma. */
function nfClienteTdeKey(x) {
  const raw = String(x?.cliente || '').trim().toUpperCase()
    .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/\s+/g, ' ');
  if (!raw) return '';
  if (raw.includes('AMAZON')) return 'AMAZON';
  if (raw.includes('AVELINO')) return 'AVELINO';
  if (raw.includes('FARTURA')) return 'FARTURA';
  if (raw.includes('ITAPOA')) return 'ITAPOA';
  if (raw.includes('PERIM')) return 'PERIM';
  if (raw.includes('NUTRI MAIS')) return 'NUTRI MAIS';
  return raw;
}

/** Clientes de TDE em que os CT-e carregados ainda não mostram a taxa. */
const FTE_TDE_CLIENTES = new Set(['PERIM', 'ITAPOA', 'NUTRI MAIS']);

function nfTdeEmbarqueJaCobrada(x) {
  if (!x) return false;
  const base = num(x.esperadoBase != null ? x.esperadoBase : x.esperado);
  const hit = nfTdeCobrada(x.ctes, base, x);
  if (hit.full) return true;
  return !!(x.tde && !(hit.gross > 0 && !hit.full));
}

function nfEmbarqueSemTde(x) {
  if (!x || nfTdeEmbarqueJaCobrada(x)) return false;
  if (typeof nfIsDevolucaoLista === 'function' && nfIsDevolucaoLista(x)) return false;
  const billed = (x.ctes || []).filter(c => num(c.pago) > 0 && !c.cobrancaExcluir && !c.devolucao);
  if (!billed.length) return false;
  const base = num(x.esperadoBase != null ? x.esperadoBase : x.esperado);
  const tol = Math.max(1, Math.abs(base) * 0.015);
  if (billed.some(c => Math.abs(num(c.pago) - base) <= tol)) return true;
  if (x.freteMin && billed.length === 1) return true;
  return billed.length === 1 && Math.abs(num(x.diff)) <= 0.5;
}

function nfQuando(x) {
  const d = x?.dtNF || x?.dtNFQz;
  const p = typeof parseCteDateValue === 'function' ? parseCteDateValue(d) : null;
  if (p) return p;
  const t = d ? new Date(d).getTime() : 0;
  return Number.isFinite(t) ? t : 0;
}

/** Cliente de TDE: NF de embarque anterior à primeira TDE, cobrada sem a taxa, fica por cobrar. */
function valoresPorCobrarUnilog(list = currentNFs) {
  const byName = {};
  const byFam = {};
  (list || []).forEach(x => {
    if (isForaCobranca(x)) return;
    const name = nfClienteKey(x);
    const fam = nfClienteTdeKey(x);
    if (!name || !fam) return;
    (byName[name] = byName[name] || []).push(x);
    (byFam[fam] = byFam[fam] || []).push(x);
  });
  const rows = [];
  Object.entries(byName).forEach(([name, nfs]) => {
    const fam = nfClienteTdeKey(nfs[0]);
    const famNfs = byFam[fam] || nfs;
    const famTde = famNfs.filter(x => nfTdeEmbarqueJaCobrada(x));
    if (famTde.length < 2 && !FTE_TDE_CLIENTES.has(fam)) return;
    const ownTde = nfs.filter(x => nfTdeEmbarqueJaCobrada(x) && nfQuando(x) > 0);
    const famDated = famTde.filter(x => nfQuando(x) > 0);
    const cutSrc = ownTde.length ? ownTde : famDated;
    const cut = cutSrc.length ? Math.min(...cutSrc.map(nfQuando)) : Infinity;
    const ref = (cutSrc.slice().sort((a, b) => nfQuando(a) - nfQuando(b))[0]) || nfs[0];
    const tdeBase = fteTdeDe(ref);
    const gross = tdeBase * CTE_TAX_GROSSUP;
    let nearGross = 0, nearNet = 0;
    famTde.forEach(x => {
      const base = fteTdeDe(x);
      const g = base * CTE_TAX_GROSSUP;
      const extra = Math.abs(num(x.aceiteTde) || Math.max(0, num(x.pago) - num(x.esperadoBase != null ? x.esperadoBase : x.esperado)));
      if (Math.abs(extra - g) <= Math.abs(extra - base)) nearGross++;
      else nearNet++;
    });
    const valor = famTde.length && nearNet > nearGross ? tdeBase : gross;
    nfs.forEach(x => {
      const when = nfQuando(x);
      if (!(when > 0) || when >= cut) return;
      if (nfTdeEmbarqueJaCobrada(x)) return;
      if (typeof nfIsDevolucaoLista === 'function' && nfIsDevolucaoLista(x)) return;
      const conforme = (x.freteMin && !x.tde)
        || ((x.status === 'ok' || x.status === 'ko') && Math.abs(num(x.diff)) <= 0.5);
      if (!conforme && !nfEmbarqueSemTde(x)) return;
      rows.push({
        nf: x.nf, cliente: x.cliente || '', dt: x.dtNF, pago: num(x.pago),
        esperado: num(x.esperado), valor, x
      });
    });
  });
  rows.sort((a, b) => String(a.cliente).localeCompare(String(b.cliente), 'pt') || nfQuando({ dtNF: a.dt }) - nfQuando({ dtNF: b.dt }));
  return rows;
}

let resumoCulpaFilter = null;

function resumoCulpaSource(kind) {
  if (kind === 'tde') return valoresPorCobrarUnilog(currentNFs);
  const pred = kind === 'reent' ? nfIsReentrega : nfIsDevolucaoLista;
  return (currentNFs || []).filter(pred);
}

function resumoCulpaVisible(kind) {
  const q = typeof cteNfSearchQuery === 'function' ? cteNfSearchQuery() : '';
  let rows = resumoCulpaSource(kind);
  if (q) rows = rows.filter(r => nfMatchesCteSearch(r.x || r, q));
  if (kind !== 'tde') {
    const resp = (resumoCulpaFilter && resumoCulpaFilter.kind === kind) ? (resumoCulpaFilter.resp || '') : '';
    rows = rows.filter(x => culpaRespOf(x) === resp);
  }
  return rows;
}

function anomalyExportRow(x) {
  enrichNF(x);
  const meta = statusMeta[x.status] || {};
  return {
    'Nota Fiscal': x.nf,
    'Cliente (Unilog)': x.cliente || '',
    'Data NF (Unilog)': x.dtNF ? new Date(x.dtNF) : '',
    'Mês': fmtMesLabel(x.mesRef),
    'Valor NF (Unilog)': x.valorUnilog ?? x.valorNF,
    'Transportador': x.transportador,
    'Qtd CT-e': x.nCte,
    'Valor pago': x.pago,
    'Estado frete': meta.label || x.status,
    'Tipo anomalia': x.sapAnomalyType || SAP_ANOMALY_TYPE,
    'Explicação': x.sapAnomalyReason || buildSapMissingReason(x)
  };
}

function fmtDate(d) {
  if (!d) return '-';
  const dt = d instanceof Date ? d : (parseSapBrDate(d) || new Date(d));
  if (isNaN(dt) || !isPlausibleSapDate(dt)) return '-';
  return dt.toLocaleDateString('pt-BR');
}

function fmtValorDiff(v, mismatch) {
  if (v === null || v === undefined) return '-';
  if (Math.abs(num(v)) <= SAP_VALOR_NEAR_EPS) return fmtMoney(0);
  const color = mismatch ? '#b3261e' : 'inherit';
  const sign = v > 0 ? '+' : '';
  return `<span style="color:${color}">${sign}${fmtMoney(v)}</span>`;
}

function nfColCount() { return NF_COLUMNS.length; }

function monthKey(d) {
  const dt = d instanceof Date ? d : new Date(d);
  if (isNaN(dt)) return 'sem-data';
  return `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, '0')}`;
}

function fmtMesLabel(key) {
  if (key === 'sem-data') return 'Sem data';
  const [y, m] = key.split('-');
  return `${MESES_PT[Number(m) - 1]}/${y}`;
}

function mesRefSortKey(mesRef) {
  if (mesRef === 'sem-data' || mesRef === 'sem-mes') return '9999-99';
  return mesRef || '9999-99';
}

function compareMesRef(a, b) {
  return mesRefSortKey(a).localeCompare(mesRefSortKey(b));
}

function sortMonthlyRows(rows, sortState) {
  const colDef = MONTH_COLUMNS.find(c => c.key === sortState.col) || MONTH_COLUMNS[0];
  if (colDef.key === 'mesRef') {
    const dir = sortState.dir;
    return [...rows].sort((a, b) => compareMesRef(a.mesRef, b.mesRef) * dir);
  }
  return sortRows(rows, MONTH_COLUMNS, sortState);
}

function aggregateMonthTotals(rows) {
  const t = {
    totalNF: 0, totalValorNF: 0, totalPago: 0, totalEsperado: 0, excesso: 0,
    qtd_ok: 0, qtd_fix165: 0, qtd_min: 0, qtd_dev: 0, qtd_flag: 0, qtd_parcial: 0, qtd_ko: 0, qtd_low: 0
  };
  rows.forEach(m => {
    t.totalNF += m.totalNF;
    t.totalValorNF += m.totalValorNF;
    t.totalPago += m.totalPago;
    t.totalEsperado += m.totalEsperado;
    t.excesso += m.excesso;
    t.qtd_ok += m.qtd_ok;
    t.qtd_fix165 += m.qtd_fix165;
    t.qtd_min += m.qtd_min;
    t.qtd_dev += m.qtd_dev;
    t.qtd_flag += m.qtd_flag;
    t.qtd_parcial += m.qtd_parcial || 0;
    t.qtd_ko += m.qtd_ko || 0;
    t.qtd_low += m.qtd_low;
  });
  t.pctPagoSobreNF = t.totalValorNF ? t.totalPago / t.totalValorNF : 0;
  t.excessoPct = t.totalEsperado ? t.excesso / t.totalEsperado : 0;
  return t;
}

function buildMonthlyDisplayRows(sorted) {
  const out = [];
  const dated = sorted.filter(m => m.mesRef !== 'sem-data');
  const noData = sorted.filter(m => m.mesRef === 'sem-data');
  let lastYear = null;
  let yearGroup = [];

  dated.forEach(m => {
    const year = m.mesRef.slice(0, 4);
    if (lastYear && year !== lastYear && yearGroup.length) {
      out.push({ type: 'subtotal', label: `Total ${lastYear}`, year: lastYear, ...aggregateMonthTotals(yearGroup) });
      yearGroup = [];
    }
    if (year !== lastYear) {
      out.push({ type: 'year', label: year, year });
      lastYear = year;
    }
    out.push({ type: 'month', ...m });
    yearGroup.push(m);
  });
  if (yearGroup.length && lastYear) {
    out.push({ type: 'subtotal', label: `Total ${lastYear}`, year: lastYear, ...aggregateMonthTotals(yearGroup) });
  }
  noData.forEach(m => out.push({ type: 'month', ...m }));
  if (sorted.length && fteCollectYears(dated.map(m => m.mesRef)).length > 1) {
    out.push({ type: 'total', label: 'Total geral', ...aggregateMonthTotals(sorted) });
  }
  return out;
}


function monthExportRowFull(m, label) {
  return {
    'Mês': label || m.mesLabel,
    'NFs': m.totalNF,
    'Faturação': m.totalValorNF,
    'Pago': m.totalPago,
    'Esperado': m.totalEsperado,
    'Excesso': m.excesso,
    '% pago/NF': m.pctPagoSobreNF,
    'Excesso % vs esperado': m.excessoPct,
    'Conformes': m.qtd_ok,
    'Sobretaxa TDE': m.qtd_fix165,
    'Acima do esperado': m.qtd_min,
    'Com devolução': m.qtd_dev,
    'A investigar': m.qtd_flag,
    'Validado parcial': m.qtd_parcial || 0,
    'KO': m.qtd_ko || 0,
    'Abaixo': m.qtd_low
  };
}

function buildMonthlyExportRowsFull(rows) {
  const sorted = [...rows].sort((a, b) => compareMesRef(a.mesRef, b.mesRef));
  const out = [];
  const dated = sorted.filter(m => m.mesRef !== 'sem-data');
  const noData = sorted.filter(m => m.mesRef === 'sem-data');
  let lastYear = null;
  let yearGroup = [];

  dated.forEach(m => {
    const year = m.mesRef.slice(0, 4);
    if (lastYear && year !== lastYear && yearGroup.length) {
      out.push(monthExportRowFull(aggregateMonthTotals(yearGroup), `Total ${lastYear}`));
      yearGroup = [];
    }
    out.push(monthExportRowFull(m));
    yearGroup.push(m);
    lastYear = year;
  });
  if (yearGroup.length && lastYear) {
    out.push(monthExportRowFull(aggregateMonthTotals(yearGroup), `Total ${lastYear}`));
  }
  noData.forEach(m => out.push(monthExportRowFull(m)));
  if (sorted.length) out.push(monthExportRowFull(aggregateMonthTotals(sorted), 'Total geral'));
  return out;
}

function buildMonthlyExportRows(rows) {
  return buildMonthlyExportRowsFull(rows).map(r => ({
    'Mês': r['Mês'],
    'NFs': r['NFs'],
    'Faturação': r['Faturação'],
    'Pago': r['Pago'],
    'Esperado': r['Esperado'],
    'Excesso': r['Excesso'],
    '% pago/NF': r['% pago/NF'],
    'Sobretaxa TDE': r['Sobretaxa TDE'],
    'Acima do esperado': r['Acima do esperado'] ?? r['Tarifa mínima'],
    'A investigar': r['A investigar'],
    'Conformes': r['Conformes']
  }));
}

function parseCteDateValue(v) {
  if (v == null || v === '') return null;
  const d = parseSapBrDate(v);
  if (d && !isNaN(d) && isPlausibleSapDate(d)) return d;
  if (v instanceof Date && !isNaN(v) && isPlausibleSapDate(v)) {
    const local = new Date(v.getFullYear(), v.getMonth(), v.getDate());
    local.setHours(0, 0, 0, 0);
    return local;
  }
  return null;
}

/** Earliest plausible date among candidates (Data NF / Dt CTE aggregation). */
function pickEarliestDateValue(...vals) {
  let bestRaw = null;
  let bestT = Infinity;
  for (const v of vals) {
    if (v == null || v === '') continue;
    const d = parseCteDateValue(v);
    if (!d) {
      if (bestRaw == null) bestRaw = persistDateValue(v) || v;
      continue;
    }
    const t = d.getTime();
    if (t < bestT) {
      bestT = t;
      bestRaw = persistDateValue(v) || v;
    }
  }
  return bestRaw;
}

/**
 * Month bucket for Por mês:
 * 1) Quinzenal file/quinzena month (mesKey/qzMesKey) when present — matches Unilog Resumo period
 *    (Data NF spills Fev→Jan and leaves Dec-dated NFs out of the Jan quinzena).
 * 2) else SAP emissão (dtSAP / ZFACT)
 * 3) else Data NF / Dt CTE
 * Never stick on stale 'sem-data'.
 */
function enrichNF(nf) {
  if (nf.mesRef && nf.mesRef !== 'sem-data' && nf.dtRef) return nf;

  let d = parseCteDateValue(nf.dtSAP);
  if (!d) d = parseCteDateValue(nf.dtNFQz);
  if (!d) d = parseCteDateValue(nf.dtNF);
  if (!d && nf.ctes?.length) {
    const dates = nf.ctes.map(c => parseCteDateValue(c.dtCte)).filter(Boolean);
    if (dates.length) d = new Date(Math.min(...dates.map(x => x.getTime())));
  }
  const dateOk = d && !isNaN(d) && isPlausibleSapDate(d);

  // Quinzenal period wins — Excel "Janeiro 1ªQ/2ªQ" totals are by report period, not invoice date.
  const qzMes = nf.mesKey || nf.qzMesKey || null;
  if (qzMes && qzMes !== 'sem-mes' && qzMes !== 'sem-data' && /^\d{4}-\d{2}$/.test(String(qzMes))) {
    nf.dtRef = dateOk ? d : null;
    nf.mesRef = qzMes;
    return nf;
  }

  if (dateOk) {
    nf.dtRef = d;
    nf.mesRef = monthKey(d);
    return nf;
  }
  nf.dtRef = null;
  nf.mesRef = 'sem-data';
  return nf;
}

function computeMonthly(list) {
  const byMes = {};
  list.forEach(x => {
    if (isForaCobranca(x)) return;
    enrichNF(x);
    const m = x.mesRef || 'sem-data';
    if (!byMes[m]) byMes[m] = {
      mesRef: m, mesLabel: fmtMesLabel(m), items: [],
      totalNF: 0, totalValorNF: 0, totalPago: 0, totalEsperado: 0, excesso: 0,
      qtd_ok: 0, qtd_fix165: 0, qtd_min: 0, qtd_dev: 0, qtd_flag: 0, qtd_parcial: 0, qtd_ko: 0, qtd_low: 0
    };
    const b = byMes[m];
    b.items.push(x);
    b.totalNF++;
    b.totalValorNF += x.valorNF;
    b.totalPago += x.pago;
    b.totalEsperado += x.esperado;
    b.excesso += x.diff;
    b['qtd_' + (x.status || 'flag')] = (b['qtd_' + (x.status || 'flag')] || 0) + 1;
  });
  return Object.values(byMes).map(b => ({
    ...b,
    pctPagoSobreNF: b.totalValorNF ? b.totalPago / b.totalValorNF : 0,
    excessoPct: b.totalEsperado ? b.excesso / b.totalEsperado : 0
  })).sort((a, b) => compareMesRef(a.mesRef, b.mesRef));
}

function sortValue(row, col, type) {
  if (type === 'status') return (statusMeta[row.status] || {}).label || row.status || '';
  if (type === 'mesRef') return mesRefSortKey(row.mesRef);
  if (type === 'number') return num(row[col]);
  if (type === 'date') {
    const d = row[col];
    if (!d) return 0;
    const dt = d instanceof Date ? d : new Date(d);
    return isNaN(dt) ? 0 : dt.getTime();
  }
  return String(row[col] ?? '').toLowerCase();
}

function sortRows(list, columns, sortState) {
  const colDef = columns.find(c => c.key === sortState.col) || columns[0];
  const dir = sortState.dir;
  return [...list].sort((a, b) => {
    const va = sortValue(a, colDef.key, colDef.type);
    const vb = sortValue(b, colDef.key, colDef.type);
    if (va < vb) return -1 * dir;
    if (va > vb) return 1 * dir;
    return 0;
  });
}

function fteScheduleTableSort() {
  if (typeof scheduleTableSort === 'function') scheduleTableSort();
  else if (typeof enableTableSort === 'function') {
    document.querySelectorAll('#page-fretes .tbl-wrap table').forEach(t => {
      if (!t.dataset.managedSort) enableTableSort(t);
    });
  }
}

function fteEnableDomSort(bodyEl) {
  const table = bodyEl?.closest?.('table');
  if (table && typeof enableTableSort === 'function') enableTableSort(table);
}

function renderSortableHead(containerId, columns, sortState, onSort) {
  const tr = $(containerId);
  if (window.TableSort) {
    window.TableSort.renderDataHead(tr, columns, sortState, onSort);
    return;
  }
  if (!tr) return;
  tr.innerHTML = columns.map(c => {
    const sorted = sortState.col === c.key;
    const cls = ['sortable', c.right ? 'right' : '', sorted ? (sortState.dir === 1 ? 'sorted-asc' : 'sorted-desc') : ''].filter(Boolean).join(' ');
    const ind = sorted ? (sortState.dir === 1 ? '▲' : '▼') : '↕';
    const titleAttr = c.title ? ` title="${c.title.replace(/"/g, '&quot;')}"` : '';
    return `<th class="${cls}" data-col="${c.key}"${titleAttr}>${c.label}<span class="sort-ind">${ind}</span></th>`;
  }).join('');
  tr.querySelectorAll('th.sortable').forEach(th => {
    th.addEventListener('click', e => {
      e.stopPropagation();
      const col = th.dataset.col;
      if (sortState.col === col) sortState.dir *= -1;
      else { sortState.col = col; sortState.dir = 1; }
      onSort();
    });
  });
}

function updateSortHeadIndicators(containerId, sortState) {
  if (window.TableSort) {
    window.TableSort.updateDataHeadIndicators($(containerId), sortState);
    return;
  }
  const tr = $(containerId);
  if (!tr) return;
  tr.querySelectorAll('th.sortable').forEach(th => {
    const sorted = sortState.col === th.dataset.col;
    th.classList.remove('sorted-asc', 'sorted-desc');
    if (sorted) th.classList.add(sortState.dir === 1 ? 'sorted-asc' : 'sorted-desc');
    const ind = th.querySelector('.sort-ind');
    if (ind) ind.textContent = sorted ? (sortState.dir === 1 ? '▲' : '▼') : '↕';
  });
}

function initMainTableHead() {
  renderSortableHead('nfTableHead', NF_COLUMNS, tableSort, renderTable);
}

function nfExportRow(x) {
  enrichNF(x);
  return {
    'Nota Fiscal': x.nf,
    'Data NF': x.dtNF ? new Date(x.dtNF) : '',
    'Cliente': x.cliente || '',
    'Mês': fmtMesLabel(x.mesRef),
    'Transportador': x.transportador,
    'Modalidade': x.modalidade,
    'Valor NF (Unilog)': x.valorUnilog ?? x.valorNF,
    'Valor SAP': x.valorSAP ?? '',
    'Δ SAP (SAP − Unilog)': x.valorDiff ?? '',
    'Δ valor relevante': x.sapValorMismatch ? 'Sim' : 'Não',
    'Qtd CT-e': x.nCte,
    'Pago': x.pago,
    'CT-e em 2 quinzenas': x.qzDupCount || 0,
    'Valor repetido (2ª quinzena)': x.qzDupPago || 0,
    'CT-e fora da quinzena': x.qzForaCount || 0,
    'Possível cobrança a mais': nfIsOverchargeSuspect(x) ? 'Sim' : 'Não',
    'Devolução por explicar': x.devExplainFlag ? 'Sim' : 'Não',
    'Responsabilidade devolução': x.temDevolucao ? nfRespLabel(effectiveRespForNf(x.nf, x)) : '',
    'Nota devolução': x.temDevolucao ? (getNfResp(x.nf)?.nota || (nfDevDeltaHits(x).length ? FTE_DEV_DELTA_NOTA : '')) : '',
    'UF destino': x.freteMinUf || x.uf || '',
    'Frete mínimo': x.freteMin ? 'Sim' : 'Não',
    'A mais frete mínimo': x.freteMinExtra || 0,
    'Esperado': x.esperado,
    'Adicional válido': x.aceite || 0,
    'Validação': nfVerdictLabel(effectiveVerdictForNf(x.nf, x.temDevolucao, x)),
    'Observação validação': getNfOk(x.nf)?.nota || '',
    'Motivo CT-e (Unilog)': (x.ctes || []).filter(c => String(c.motivoUnilog || '').trim())
      .map(c => `${c.numCte || ''}: ${String(c.motivoUnilog).trim()}`).join(' | '),
    'Adicional validado': x.aceiteManual || 0,
    'Não esperado': x.diff,
    '% Pago': x.pct,
    'Estado': (statusMeta[x.status] || {}).label || x.status,
    'Motivo': x.motivo,
    'NF no SAP': x.sapMissing ? 'Não' : (x.sapFound ? 'Sim' : ''),
    'Tipo anomalia SAP': x.sapAnomalyType || '',
    'Explicação anomalia SAP': x.sapAnomalyReason || ''
  };
}

function cteExportRows() {
  const rows = [];
  currentNFs.forEach(x => {
    (x.ctes || []).forEach(c => {
      rows.push({
        'Nota Fiscal': x.nf,
        'Cliente': x.cliente || '',
        'Transportador': x.transportador,
        'Nº CT-e': c.numCte,
        'Data CT-e': c.dtCte ? new Date(c.dtCte) : '',
        'Tipo Operação': c.tipoOp || '',
        'Devolução': c.devolucao ? 'Sim' : 'Não',
        'Peso (kg)': c.peso,
        'Pago': c.pago,
        '% da NF': c.pct,
        'Desvio vs 6%': c.diff,
        'Explicação': c.explicacao || '',
        'Validação': c.validacao || 'pendente',
        'Motivo': c.motivoUnilog || '',
        'Estado NF': (statusMeta[x.status] || {}).label || x.status,
        'Também faturado em': (c.qzAlsoIn || []).map(w => `${w.quinzenaLabel || w.quinzenaKey} (${w.fileName})`).join('; '),
        'Fora da quinzena (Dt CTE)': c.qzForaQz ? `${c.qzForaQz.label} (faturado em ${c.qzFirst?.quinzenaLabel || '?'})` : ''
      });
    });
  });
  return rows;
}

const FTE_XL_BORDER = { style: 'thin', color: { rgb: 'D0D5DD' } };
const FTE_XL_BORDERS = { top: FTE_XL_BORDER, bottom: FTE_XL_BORDER, left: FTE_XL_BORDER, right: FTE_XL_BORDER };

function fteXlIsHeaderRow(ws, range, r) {
  let strings = 0;
  let numbers = 0;
  for (let c = range.s.c; c <= range.e.c; c++) {
    const cell = ws[XLSX.utils.encode_cell({ r, c })];
    if (!cell || cell.v == null || cell.v === '') continue;
    if (typeof cell.v === 'number') numbers++;
    else strings++;
  }
  if (strings < 2 || numbers > 0) return false;
  const texts = [];
  for (let c = range.s.c; c <= range.e.c; c++) {
    const cell = ws[XLSX.utils.encode_cell({ r, c })];
    if (cell && cell.v != null && cell.v !== '' && typeof cell.v !== 'number') texts.push(String(cell.v));
  }
  if (texts.length === 2 && (/\.(xlsx|xls|csv|pdf)\b/i.test(texts[1]) || /\d/.test(texts[1]))) return false;
  const look = Math.min(range.e.r, r + 2);
  for (let nr = r + 1; nr <= look; nr++) {
    for (let c = range.s.c; c <= range.e.c; c++) {
      const cell = ws[XLSX.utils.encode_cell({ r: nr, c })];
      if (cell && typeof cell.v === 'number') return true;
    }
  }
  return false;
}

function fteXlNumFmt(header, value) {
  const h = String(header || '');
  if (/%/.test(h)) return '0.00%';
  if (/nota fiscal|n[ºo°]\s*ct-e|n[ºo°]\s*nf\b/i.test(h)) return '0';
  if (/quantidade|^qtd\b|^ct-e$|^n[ºo°]\s*nfs?$/i.test(h.trim()) || (/total nfs|qtd/i.test(h) && Number.isInteger(value))) return '#,##0';
  return '#,##0.00';
}

function styleExportSheet(ws) {
  if (!ws || !ws['!ref'] || typeof XLSX === 'undefined' || !XLSX.utils) return;
  const range = XLSX.utils.decode_range(ws['!ref']);
  const headerRows = [];
  for (let r = range.s.r; r <= range.e.r; r++) {
    if (fteXlIsHeaderRow(ws, range, r)) headerRows.push(r);
  }
  const headerRow = headerRows.length ? headerRows[0] : range.s.r;
  const headersByRow = {};
  headerRows.forEach(hr => {
    headersByRow[hr] = [];
    for (let c = range.s.c; c <= range.e.c; c++) {
      const cell = ws[XLSX.utils.encode_cell({ r: hr, c })];
      headersByRow[hr][c] = cell && cell.v != null ? String(cell.v) : '';
    }
  });
  const headers = headersByRow[headerRow] || [];
  let lastData = headerRow;
  let tables = 1;
  for (let r = headerRow + 1; r <= range.e.r; r++) {
    if (headerRows.indexOf(r) >= 0) { tables++; continue; }
    let any = false;
    for (let c = range.s.c; c <= range.e.c; c++) {
      const cell = ws[XLSX.utils.encode_cell({ r, c })];
      if (cell && cell.v != null && cell.v !== '') any = true;
    }
    if (!any) {
      if (headerRows.some(hr => hr > r)) tables++;
      break;
    }
    lastData = r;
  }
  for (let r = range.s.r; r <= range.e.r; r++) {
    const labelCell = ws[XLSX.utils.encode_cell({ r, c: range.s.c })];
    const label = labelCell && labelCell.v != null ? String(labelCell.v) : '';
    const isHeader = headerRows.indexOf(r) >= 0;
    let colHeaders = headers;
    for (let i = headerRows.length - 1; i >= 0; i--) {
      if (headerRows[i] <= r) { colHeaders = headersByRow[headerRows[i]]; break; }
    }
    const isSaldo = /^saldo/i.test(label);
    const isTotal = /^total\b/i.test(label);
    const isNote = label.length > 70;
    for (let c = range.s.c; c <= range.e.c; c++) {
      const addr = XLSX.utils.encode_cell({ r, c });
      let cell = ws[addr];
      const inTable = r >= headerRow && r <= lastData;
      if ((!cell || cell.v == null || cell.v === '') && inTable && !isNote) {
        cell = { t: 's', v: '' };
        ws[addr] = cell;
      }
      if (!cell || (cell.v == null || cell.v === '') && !inTable) continue;
      if (typeof cell.v === 'number' && !isHeader) {
        let hint = r > headerRow ? (colHeaders[c] || '') : label;
        if (/%/.test(hint) || (/%/.test(label) && /^valor$/i.test(hint))) hint = '%';
        cell.t = 'n';
        cell.z = fteXlNumFmt(hint, cell.v);
      }
      let fontColor = '1A1A1A';
      let fill = (r > headerRow && (r - headerRow) % 2 === 0) ? 'F7F9FB' : 'FFFFFF';
      let bold = false;
      if (isHeader) {
        fontColor = 'FFFFFF';
        fill = '1F4E79';
        bold = true;
      } else if (isSaldo) {
        fill = 'FFF4D6';
        bold = true;
        fontColor = '7A4E00';
      } else if (isTotal) {
        fill = 'E8EEF7';
        bold = true;
      } else if (isNote) {
        fontColor = '667085';
        fill = 'F8FAFC';
      }
      if (!isHeader && typeof cell.v === 'number') {
        const h = r > headerRow ? (colHeaders[c] || '') : '';
        if (cell.v < 0 || /^negativ/i.test(h)) fontColor = 'B42318';
        else if (/^positiv/i.test(h) && cell.v > 0) fontColor = '0B6A3A';
        else if (isSaldo && c > range.s.c) fontColor = cell.v < 0 ? 'B42318' : '0B6A3A';
      }
      cell.s = {
        font: { name: 'Calibri', sz: isHeader || isSaldo ? 11 : 10, bold, italic: isNote, color: { rgb: fontColor } },
        fill: { patternType: 'solid', fgColor: { rgb: fill } },
        border: FTE_XL_BORDERS,
        alignment: { vertical: 'center', horizontal: typeof cell.v === 'number' ? 'right' : 'left', wrapText: isHeader || isNote },
        numFmt: typeof cell.v === 'number' && !isHeader ? cell.z : undefined
      };
    }
  }
  if (!ws['!cols']) {
    ws['!cols'] = [];
    for (let c = range.s.c; c <= range.e.c; c++) {
      ws['!cols'][c] = { wch: Math.min(46, Math.max(12, String(headers[c] || '').length + 3)) };
    }
  }
  if (tables === 1 && headers.filter(Boolean).length >= 2 && lastData > headerRow) {
    ws['!autofilter'] = {
      ref: XLSX.utils.encode_range({ s: { r: headerRow, c: range.s.c }, e: { r: lastData, c: range.e.c } })
    };
    ws['!freeze'] = { xSplit: 0, ySplit: headerRow + 1 };
  }
}

function downloadWorkbook(wb, filename) {
  try {
    Object.keys(wb.Sheets || {}).forEach(name => styleExportSheet(wb.Sheets[name]));
  } catch (err) {
    console.warn('[fretes] style export', err);
  }
  const writer = (window.XLSXStyle && typeof window.XLSXStyle.writeFile === 'function') ? window.XLSXStyle : XLSX;
  writer.writeFile(wb, filename);
}

function exportFullWorkbook() {
  if (!currentNFs.length || !currentSummary) {
    fteToast('Não há dados para exportar.');
    return;
  }
  const s = currentSummary;
  const wb = XLSX.utils.book_new();

  const resumo = [
    ['Conciliação CT-e × Nota Fiscal — Delta Foods Brasil'],
    ['Ficheiro', s.fileName],
    ['Período CT-e', `${fmtDate(s.periodoInicio)} a ${fmtDate(s.periodoFim)}`],
    ['Total NFs', s.totalNF],
    ['CT-e único / múltiplos', `${s.nUnicoCte} / ${s.nMultiplosCte}`],
    [],
    ['Indicador', 'Valor'],
    ['Faturação (valor total NFs)', s.totalValorNF],
    ['Total pago (frete)', s.totalPago],
    ['% pago sobre NFs', s.pctPagoSobreNF],
    ['Esperado (6% + impostos, mínimo e TDE)', s.totalEsperado],
    ['Adicionais válidos (devoluções e reentregas)', s.totalAceite || 0],
    ['Outros aceites', s.aceiteOutros || 0],
    ['Diferença normal (abaixo de R$ 3)', s.difNormal || 0],
    ['Diferença ainda em aberto (bruto)', s.excessoBruto != null ? s.excessoBruto : s.excesso],
    ['Unilog por validar (ainda não entrou nos ajustes)', s.porAprovarUnilog || 0],
    ['Cobrança duplicada nas quinzenas', s.qzDupNaoEsperado || 0],
    ['Não esperado (Unilog por validar)', s.naoEsperado || 0],
    ['Responsabilidade por apurar', responsabilidadePorApurarNFs().reduce((a, x) => a + num(x.diff), 0)],
    ['Devoluções e reentregas por justificar (fora de por apurar)', s.difOutraLista || 0],
    ['Responsabilidade por apurar — residual da reconciliação', s.naoAssumido || 0],
    ['Crédito devoluções Unilog (2Q Nov) — já nos ajustes', s.creditoUnilogDev || 0],
    ['Ajustes de cobrança — CT-e não validados Unilog (s/ imp. oficial)', s.ajusteCobrancaNet || s.exclPagoCteNet || 0],
    ['Ajustes de cobrança — CT-e não validados Unilog (c/ imp. oficial)', s.exclPagoCte || 0],
    ['Ajustes de cobrança — desconto anomalias SAP', fteAjustesDfb() ? FTE_COBRANCA_DESC_SAP_TOTAL : 0],
    ['Ajustes de cobrança — duplicados nas quinzenas', s.ajusteDup || s.qzDupNaoEsperado || 0],
    ['Ajustes de cobrança — TDE por cobrar a favor da Unilog', s.ajusteTde || 0],
    ['Ajustes de cobrança — total (CT-e c/ imp. + devoluções Unilog + anomalias SAP + duplicados − TDE por cobrar)', s.ajusteCobranca || 0],
    ['CT-e não validados Unilog (ajuste)', s.nExclCte || 0],
    ['Transferências nunca pagas (informativo, fora do ajuste)', s.exclPagoTransf || 0],
    ['NFs fora cobrança (transf. + só inválidos)', s.nExclCobranca || 0],
    ['Desconto anomalias SAP', s.aceiteDesconto || 0],
    ['Excesso positivo', s.excessoPositivo],
    ['Déficit', s.deficit],
    [],
    ['Categoria', 'Nº NFs', 'Diferença', 'Pago'],
    ['Conforme (6%+imp.)', s.byStatus.ok, s.excessoByStatus.ok, s.pagoByStatus.ok],
    ['Sobretaxa fixa (TDE)', s.byStatus.fix165, s.excessoByStatus.fix165, s.pagoByStatus.fix165],
    ['Acima do esperado', s.byStatus.min, s.excessoByStatus.min, s.pagoByStatus.min],
    ['Com devolução', s.byStatus.dev, s.excessoByStatus.dev, s.pagoByStatus.dev],
    ['Sem devolução — investigar', s.byStatus.flag, s.excessoByStatus.flag, s.pagoByStatus.flag],
    ['Validado parcial', s.byStatus.parcial, s.excessoByStatus.parcial, s.pagoByStatus.parcial],
    ['KO — a reclamar Unilog', s.byStatus.ko, s.excessoByStatus.ko, s.pagoByStatus.ko],
    ['Abaixo do esperado', s.byStatus.low, s.excessoByStatus.low, s.pagoByStatus.low],
  ];
  if (s.sapLoaded) {
    resumo.push([]);
    resumo.push(['SAP', 'Valor']);
    resumo.push(['NFs cruzadas com SAP', s.nSapMatched]);
    resumo.push(['Δ valor SAP ≠ Unilog', s.nValorMismatch]);
    resumo.push(['NF sem correspondência SAP (anomalias abertas)', s.nSapMissingOpen != null ? s.nSapMissingOpen : s.nSapMissing]);
  }
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(resumo), 'Resumo');

  const byCat = [];
  Object.keys(CATEGORY_META).forEach(key => {
    currentNFs.filter(x => x.status === key && !isForaCobranca(x)).forEach(x => byCat.push({ ...nfExportRow(x), '_Categoria': CATEGORY_META[key].title }));
  });
  if (byCat.length) {
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(byCat), 'Por categoria');
  }

  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(currentNFs.filter(x => !isForaCobranca(x)).map(nfExportRow)), 'Notas Fiscais');

  const errosRet = errosRetiradosRows(currentNFs);
  if (errosRet.length) {
    const cteEx = errosRet.filter(r => r.tipo === 'cte');
    const nfEx = errosRet.filter(r => r.tipo === 'nf');
    if (cteEx.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(cteEx.map(errosRetExportRow)), 'CT-e Unilog');
    if (nfEx.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(nfEx.map(errosRetExportRow)), 'Transferencias');
  }

  const anomalies = getSapAnomalies(currentNFs);
  if (anomalies.length) {
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(anomalies.map(anomalyExportRow)), 'Anomalias SAP');
  }

  const ctes = cteExportRows();
  if (ctes.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(ctes), 'CT-e');

  const dupRows = qzDupRows();
  if (dupRows.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(qzDupExportRows(dupRows)), 'CT-e 2 quinzenas');
  const foraRows = qzForaRows();
  if (foraRows.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(qzForaExportRows(foraRows)), 'CT-e fora da quinzena');

  const overList = overchargeNFs();
  if (overList.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(overchargeExportRows(overList)), 'Possível cobrança a mais');

  const devList = devExplainNFs();
  if (devList.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(devExpExportRows(devList)), 'Devolução por explicar');

  const mensal = buildMonthlyExportRows(monthlyRows);
  if (mensal.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(mensal), 'Por mês');

  const stamp = new Date().toISOString().slice(0, 10);
  downloadWorkbook(wb, `Conciliacao_CTE_NF_${stamp}.xlsx`);
  fteToast('Excel exportado com todas as folhas.');
}

function exportFilteredView() {
  const list = getFilteredNFs();
  if (!list.length) { fteToast('Nenhuma linha na vista actual.'); return; }
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(list.map(nfExportRow)), 'Vista filtrada');
  const ctes = [];
  list.forEach(x => (x.ctes || []).forEach(c => {
    ctes.push({
      'Nota Fiscal': x.nf, 'Cliente': x.cliente || '', 'Nº CT-e': c.numCte,
      'Data CT-e': c.dtCte ? new Date(c.dtCte) : '',
      'Devolução': c.devolucao ? 'Sim' : 'Não', 'Pago': c.pago
    });
  }));
  if (ctes.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(ctes), 'CT-e filtrados');
  downloadWorkbook(wb, `Conciliacao_filtrada_${new Date().toISOString().slice(0, 10)}.xlsx`);
  fteToast('Vista filtrada exportada.');
}

function exportMonthlyWorkbook() {
  const src = fteYearFilter ? monthlyRows.filter(m => fteInYear(m.mesRef, fteYearFilter)) : monthlyRows;
  if (!src.length) { fteToast('Sem dados mensais.'); return; }
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(buildMonthlyExportRowsFull(src)), 'Resumo mensal');
  const det = [];
  src.forEach(m => {
    m.items.forEach(x => det.push({ ...nfExportRow(x), 'Mês': m.mesLabel }));
  });
  if (det.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(det), 'Detalhe por mês');
  downloadWorkbook(wb, `Conciliacao_mensal_${new Date().toISOString().slice(0, 10)}.xlsx`);
  fteToast('Exportação mensal concluída.');
}

function cteNfSearchQuery() {
  return ($('searchNF')?.value || '').trim().toLowerCase();
}

function nfMatchesCteSearch(x, q) {
  q = q == null ? cteNfSearchQuery() : String(q).trim().toLowerCase();
  if (!q) return true;
  const nf = String(x?.nf ?? '');
  const cliente = String(x?.cliente || '').toLowerCase();
  if (nf.toLowerCase().includes(q) || cliente.includes(q)) return true;
  const qDigits = q.replace(/\D/g, '');
  if (qDigits) {
    const nfKey = normNFKey(nf);
    if (nfKey.includes(qDigits) || nf.replace(/\D/g, '').includes(qDigits)) return true;
  }
  return false;
}

function syncCteNfSearchInputs(fromEl) {
  const val = fromEl ? fromEl.value : ($('searchNF')?.value || '');
  document.querySelectorAll('#page-fretes .fte-cte-nf-search').forEach(inp => {
    if (inp !== fromEl) inp.value = val;
  });
}

function refreshCteNfSearchViews() {
  const sub = activeCteSub;
  if (sub === 'detalhe') renderTable();
  if (sub === 'resumo') {
    renderSubPanels();
    renderDevDeltaCteBox();
    renderResumoLists();
  }
  if (sub === 'anomalias') renderAnomaliesPanel();
  if (sub === 'errosret') renderErrosRetiradosPanel();
  if (sub === 'mensal') renderMonthlyTable();
  if (sub === 'qzdup') renderQzDupPanel();
  if (sub === 'overcharge') renderOverchargePanel();
  if (sub === 'devexp') renderDevExplainPanel();
  if (sub === 'unilog') renderUnilogClaimPanel();
}

function onCteNfSearchInput(el) {
  syncCteNfSearchInputs(el);
  refreshCteNfSearchViews();
}

function bindCteNfSearchInputs() {
  document.querySelectorAll('#page-fretes .fte-cte-nf-search').forEach(el => {
    if (el._cteNfSearchBound) return;
    el._cteNfSearchBound = true;
    el.addEventListener('input', () => onCteNfSearchInput(el));
  });
}

function getFilteredNFs() {
  const statusF = $('filterStatus').value;
  const transpF = $('filterTransp').value;
  const mesF = $('filterMes').value;
  const searchF = cteNfSearchQuery();
  const valorDiffF = $('filterValorDiff')?.checked;
  const sapMissingF = $('filterSapMissing')?.checked;
  const qzDupF = $('filterQzDup')?.checked;
  const qzForaF = $('filterQzFora')?.checked;
  const overchargeF = $('filterOvercharge')?.checked;
  const devExpF = $('filterDevExplain')?.checked;
  const oneAboveF = $('filterOneAbove')?.checked;
  const multiAboveF = $('filterMultiAbove')?.checked;
  let list = currentNFs;
  if (statusF) list = list.filter(x => x.status === statusF);
  if (transpF) list = list.filter(x => x.transportador === transpF);
  if (mesF) list = list.filter(x => x.mesRef === mesF);
  else if (fteYearFilter) list = list.filter(x => fteInYear(x.mesRef, fteYearFilter));
  if (valorDiffF) list = list.filter(x => x.sapValorMismatch);
  if (sapMissingF) list = list.filter(x => x.sapMissing && !x.cobrancaDescontoSap);
  if (qzDupF) list = list.filter(x => x.qzDupCount > 0);
  if (qzForaF) list = list.filter(x => x.qzForaCount > 0);
  if (overchargeF) list = list.filter(nfIsOverchargeSuspect);
  if (devExpF) list = list.filter(x => x.devExplainFlag);
  if (oneAboveF) list = list.filter(x => x.nCte === 1 && num(x.diff) > 0.5);
  if (multiAboveF) list = list.filter(x => x.nCte > 1 && num(x.diff) > 0.5);
  if (searchF) list = list.filter(x => nfMatchesCteSearch(x, searchF));
  return sortRows(list, NF_COLUMNS, tableSort);
}

function fteYearFromMesKey(key) {
  const y = String(key || '').slice(0, 4);
  return /^\d{4}$/.test(y) ? y : '';
}

function fteCollectYears(keys) {
  return [...new Set((keys || []).map(fteYearFromMesKey).filter(Boolean))].sort();
}

function fteAllTransportYears() {
  const keys = [];
  (monthlyRows || []).forEach(m => keys.push(m.mesRef));
  (quinzenalPack?.b2bMonthTotals || []).forEach(m => keys.push(m.mesKey));
  (quinzenalPack?.b2cMonthTotals || []).forEach(m => keys.push(m.mesKey));
  (quinzenalPack?.b2bRows || []).forEach(r => keys.push(r.mesKey || mesKeyFromQuinzenaKey(r.quinzenaKey)));
  (quinzenalPack?.b2cRows || []).forEach(r => keys.push(resolveB2cRowMesKey(r)));
  return fteCollectYears(keys);
}

function ftePickYear(years) {
  const list = years || [];
  const year = (fteYearFilter && list.includes(fteYearFilter)) ? fteYearFilter : (list[list.length - 1] || '');
  if (year) fteYearFilter = year;
  return year;
}

function fteSyncYearSelect(id, years) {
  const list = (years && years.length) ? years : fteAllTransportYears();
  const year = ftePickYear(list);
  const sel = $(id);
  if (sel) {
    const html = list.map(y => `<option value="${y}">${y}</option>`).join('');
    if (sel.innerHTML !== html) sel.innerHTML = html;
    if (year && sel.value !== year) sel.value = year;
  }
  document.querySelectorAll('.fte-year-filter').forEach(sel => {
    if (!list.length) return;
    const html = list.map(y => `<option value="${y}">${y}</option>`).join('');
    if (sel.innerHTML !== html) sel.innerHTML = html;
    if (year && sel.value !== year) sel.value = year;
  });
  return year;
}

function fteInYear(key, year) {
  if (!year) return true;
  return fteYearFromMesKey(key) === year;
}

function fteB2bCompareYear(r) {
  return fteYearFromMesKey(r?.mesKeyQz || r?.mesKey || r?.mesKeyCte || mesKeyFromQuinzenaKey(r?.quinzenaKey));
}

function fteOnYearChange(value) {
  fteYearFilter = value || '';
  if (selectedMonth && !fteInYear(selectedMonth, fteYearFilter)) {
    selectedMonth = '';
    const mSel = $('filterMes');
    if (mSel) mSel.value = '';
  }
  fteFillMesFilter();
  populateQzMonthFilters();
  renderMonthlyTable();
  if (quinzenalPack) {
    renderQzB2b();
    renderQzB2c();
  }
  renderResumoTotal();
  renderCtrlNfTab();
  renderTable();
}

function fteFillMesFilter() {
  const mSel = $('filterMes');
  if (!mSel || !monthlyRows.length) return;
  const year = fteYearFilter;
  if (selectedMonth && year && !fteInYear(selectedMonth, year)) selectedMonth = '';
  const opts = year ? monthlyRows.filter(m => fteInYear(m.mesRef, year)) : monthlyRows;
  mSel.innerHTML = '<option value="">Todos os meses</option>' + opts.map(m =>
    `<option value="${m.mesRef}"${selectedMonth === m.mesRef ? ' selected' : ''}>${m.mesLabel} (${m.totalNF} NF)</option>`
  ).join('');
}

function renderMonthlyTable() {
  if (!currentNFs.length) {
    $('monthTableBody').innerHTML = '<tr><td colspan="10" class="empty">Carrega uma análise primeiro.</td></tr>';
    return;
  }
  monthlyRows = computeMonthly(currentNFs);
  const year = fteSyncYearSelect('yearMensal', fteAllTransportYears());
  renderSortableHead('monthTableHead', MONTH_COLUMNS, monthSort, renderMonthlyTable);
  const q = cteNfSearchQuery();
  let monthSrc = year ? monthlyRows.filter(m => fteInYear(m.mesRef, year)) : monthlyRows;
  if (q) monthSrc = monthSrc.filter(m => (m.items || []).some(x => nfMatchesCteSearch(x, q)));
  const sorted = sortMonthlyRows(monthSrc, monthSort);
  const groupByYear = monthSort.col === 'mesRef';
  const displayRows = groupByYear
    ? buildMonthlyDisplayRows(sorted)
    : [
      ...sorted.map(m => ({ type: 'month', ...m })),
      ...(sorted.length ? [{ type: 'total', label: 'Total geral', ...aggregateMonthTotals(sorted) }] : [])
    ];
  const maxExcesso = Math.max(...sorted.map(m => m.excesso), 0);

  const body = $('monthTableBody');
  body.innerHTML = displayRows.map(row => {
    if (row.type === 'year') {
      return `<tr class="month-year-row"><td colspan="10"><strong>${row.label}</strong></td></tr>`;
    }
    const isTotal = row.type === 'subtotal' || row.type === 'total';
    const m = row;
    const high = !isTotal && m.excesso > 0 && m.excesso >= maxExcesso * 0.85;
    const active = !isTotal && selectedMonth === m.mesRef;
    const label = row.type === 'month' ? m.mesLabel : row.label;
    const trCls = isTotal
      ? (row.type === 'total' ? 'month-total-row' : 'month-subtotal-row')
      : `month-row-clickable${high ? ' month-row-high' : ''}${active ? ' active-month' : ''}`;
    const dataMes = row.type === 'month' ? ` data-mes="${m.mesRef}"` : '';
    return `<tr class="${trCls}"${dataMes}>
      <td><strong>${label}</strong></td>
      <td class="right">${m.totalNF}</td>
      <td class="right">${fmtMoney(m.totalValorNF)}</td>
      <td class="right">${fmtMoney(m.totalPago)}</td>
      <td class="right">${fmtMoney(m.totalEsperado)}</td>
      <td class="right" style="color:${m.excesso > 0 ? '#b3261e' : 'inherit'}">${fmtMoney(m.excesso)}</td>
      <td class="right">${fmtPct(m.pctPagoSobreNF)}</td>
      <td class="right" style="color:${m.qtd_fix165 ? '#c2410c' : 'inherit'}">${m.qtd_fix165}</td>
      <td class="right">${m.qtd_min}</td>
      <td class="right" style="color:${m.qtd_flag ? '#b3261e' : 'inherit'}">${m.qtd_flag}</td>
    </tr>`;
  }).join('');

  body.querySelectorAll('tr.month-row-clickable').forEach(tr => {
    tr.addEventListener('click', () => {
      selectedMonth = tr.dataset.mes;
      $('filterMes').value = selectedMonth;
      switchFteTab('analise-cte');
      switchCteSub('detalhe');
      renderTable();
      $('nfTable')?.scrollIntoView({ behavior: 'smooth' });
      fteToast('Filtrado por ' + fmtMesLabel(selectedMonth));
    });
  });
  fteScheduleTableSort();
}

function culpaCountHtml(kind) {
  const all = resumoCulpaSource(kind);
  const n = (resp) => all.filter(x => culpaRespOf(x) === resp).length;
  const bit = (resp, text) => `<button type="button" class="resumo-culpa-btn" data-resumo-list="${kind}" data-resumo-resp="${resp}">${text}</button>`;
  return `${bit('', 'por definir ' + n(''))} · ${bit('Delta', 'Delta ' + n('Delta'))} · ${bit('Unilog', 'Unilog ' + n('Unilog'))}`;
}

function resumoListTable(kind, rows) {
  if (!rows.length) {
    const vazio = kind === 'reent'
      ? 'Nenhuma reentrega por justificar.'
      : (kind === 'tde' ? 'Nenhuma NF antiga sem TDE em cliente que passou a ter TDE.' : 'Nenhuma devolução por justificar.');
    return `<p class="empty">${vazio}</p>`;
  }
  if (kind === 'tde') {
    return `<div class="tbl-wrap"><table id="fte-tdeGapTable"><thead><tr>
      <th>Nota Fiscal</th><th>Cliente</th><th>Data</th><th class="right">Pago</th><th class="right">Esperado</th><th class="right">Por cobrar</th>
    </tr></thead><tbody>${rows.map(r => `<tr>
      <td>${fteEscAttr(r.nf)}</td><td>${fteEscAttr(r.cliente)}</td><td>${fmtDate(r.dt)}</td>
      <td class="right">${fmtMoney(r.pago)}</td><td class="right">${fmtMoney(r.esperado)}</td><td class="right">${fmtMoney(r.valor)}</td>
    </tr>`).join('')}</tbody></table></div>`;
  }
  const reent = kind === 'reent';
  return `<div class="tbl-wrap"><table id="fte-${kind}CulpaTable"><thead><tr>
    <th>Nota Fiscal</th><th>Cliente</th><th>Data</th><th class="right">Pago</th>${reent ? '<th class="right">CT-e a 3%</th>' : ''}<th class="right">Não esperado</th><th class="right">Válido Delta</th><th class="no-sort">Culpa</th><th>Nota</th>
  </tr></thead><tbody>${rows.map(x => {
    const mark = (typeof getNfResp === 'function' ? getNfResp(x.nf) : null) || {};
    return `<tr>
      <td>${fteEscAttr(x.nf)}</td><td>${fteEscAttr(x.cliente || '')}</td><td>${fmtDate(x.dtNF)}</td>
      <td class="right">${fmtMoney(x.pago)}</td>${reent ? `<td class="right">${fmtMoney(reentregaPagoOf(x))}</td>` : ''}<td class="right">${fmtMoney(x.diff)}</td><td class="right">${fmtMoney(x.aceiteDevDelta)}</td>
      <td class="no-sort">${nfRespSelectHtml(x.nf, culpaRespOf(x))}</td>
      <td>${nfRespNotaHtml(x.nf, mark.nota || '')}</td>
    </tr>`;
  }).join('')}</tbody></table></div>`;
}

function porApurarTable(rows) {
  if (!rows.length) {
    return '<p class="anomaly-help">Não há NF cobrada sem decisão.</p>';
  }
  return `<div class="tbl-wrap"><table id="fte-porApurarTable"><thead><tr>
    <th>Nota Fiscal</th><th>Cliente</th><th>Data</th><th class="right">CT-e</th><th class="right">Valor NF</th><th class="right">Valor cobrado</th><th class="right">%</th><th class="right">Dif. a maior</th><th class="no-sort">Culpa</th><th>Nota</th>
  </tr></thead><tbody>${rows.map(x => {
    const mark = (typeof getNfResp === 'function' ? getNfResp(x.nf) : null) || {};
    const valorNF = num(x.valorNF);
    const pct = valorNF > 0 ? num(x.pago) / valorNF : 0;
    return `<tr>
      <td>${fteEscAttr(x.nf)}</td><td>${fteEscAttr(x.cliente || '')}</td><td>${fmtDate(x.dtNF)}</td>
      <td class="right">${Math.round(num(x.nCte))}</td>
      <td class="right">${fmtMoney(valorNF)}</td><td class="right">${fmtMoney(x.pago)}</td><td class="right">${fmtPct(pct)}</td><td class="right">${fmtMoney(x.diff)}</td>
      <td class="no-sort">${nfRespSelectHtml(x.nf, culpaRespOf(x))}</td>
      <td>${nfRespNotaHtml(x.nf, mark.nota || '')}</td>
    </tr>`;
  }).join('')}</tbody></table></div>`;
}

function renderResumoLists() {
  const host = $('resumoLists');
  if (!host || !currentSummary) return;
  const tde = resumoCulpaVisible('tde');
  const dev = resumoCulpaVisible('dev');
  const reent = resumoCulpaVisible('reent');
  const apurar = porApurarVisible();
  const apurarSum = apurar.reduce((s, x) => s + num(x.diff), 0);
  const listTitle = (kind, base) => {
    const on = resumoCulpaFilter && resumoCulpaFilter.kind === kind;
    if (on && resumoCulpaFilter.resp) return `${base} · ${resumoCulpaFilter.resp}`;
    return `${base} por justificar`;
  };
  const chip = resumoCulpaFilter
    ? `<div class="banner" style="margin:8px 0">Filtro: ${resumoCulpaFilter.kind === 'reent' ? 'Reentregas' : 'Devoluções'} · ${resumoCulpaFilter.resp || 'Por definir'} <button type="button" class="btn bg bs" id="fte-resumoCulpaClear">Limpar filtro</button></div>`
    : '';
  host.innerHTML = `
    ${chip}
    <div class="section-title" id="fte-porApurarTitle">Responsabilidade por apurar <span class="muted" style="font-weight:400">${apurar.length} NF · ${fmtMoney(apurarSum)}</span>
      <button type="button" class="btn bg bs" id="fte-exportPorApurar" style="margin-left:auto">Exportar</button></div>
    <p class="anomaly-help">NF cobrada e ainda sem decisão: nem Delta, nem Unilog, nem OK. Abaixo de R$ 3 fica como normal. Devolução e reentrega ficam só nessas listas. A % é o valor cobrado sobre o valor da NF. A dif. a maior é o que passou do esperado (6% + impostos), já sem o que é válido. A culpa grava sozinha e a nota sai desta lista.</p>
    ${porApurarTable(apurar)}
    <div class="section-title" id="fte-tdeGapTitle">Valores por cobrar Unilog <span class="muted" style="font-weight:400">${tde.length} NF · ${fmtMoney(tde.reduce((s, r) => s + num(r.valor), 0))}</span>
      <button type="button" class="btn bg bs" id="fte-exportTdeGap" style="margin-left:auto">Exportar</button></div>
    <p class="anomaly-help">Cliente de TDE com NF de embarque anterior à primeira TDE e sem a taxa em nenhum CT-e (R$ 165 até outubro/2026, R$ 300 desde novembro). A TDE pode vir no primeiro CT-e ou noutro, uma vez por NF. A metade da TDE na reentrega não substitui a TDE de embarque. Esse valor não está no débito.</p>
    ${resumoListTable('tde', tde)}
    <div class="section-title">${listTitle('dev', 'Devoluções')} <span class="muted" style="font-weight:400">${dev.length} NF</span>
      <button type="button" class="btn bg bs" id="fte-exportDevCulpa" style="margin-left:auto">Exportar</button></div>
    <p class="anomaly-help">Só fica aqui o que ainda está por justificar. Delta sai para adicionais válidos. Unilog sai para A enviar Unilog e continua no não esperado, até dizeres que o desconto foi aceite.</p>
    ${resumoListTable('dev', dev)}
    <div class="section-title">${listTitle('reent', 'Reentregas')} <span class="muted" style="font-weight:400">${reent.length} NF · ${reent.reduce((s, x) => s + reentregaCtesOf(x).length, 0)} CT-e a 3%</span>
      <button type="button" class="btn bg bs" id="fte-exportReentCulpa" style="margin-left:auto">Exportar</button></div>
    <p class="anomaly-help">A TDE pode vir no primeiro CT-e ou noutro, uma vez por NF. A reentrega é o outro CT-e, a 3% da NF, metade do primeiro, ou metade mais metade da TDE. A diferença desta lista é essa reentrega, já sem a TDE. A nota grava sozinha. Depois de marcares Delta ou Unilog, a NF sai daqui: Delta vai para adicionais válidos, Unilog para A enviar Unilog.</p>
    ${resumoListTable('reent', reent)}`;
  host.querySelectorAll('.resumo-culpa-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      resumoCulpaFilter = { kind: btn.dataset.resumoList, resp: btn.dataset.resumoResp || '' };
      renderResumoLists();
      $('resumoLists')?.scrollIntoView({ behavior: 'smooth', block: 'start' });
    });
  });
  host.querySelector('#fte-resumoCulpaClear')?.addEventListener('click', () => {
    resumoCulpaFilter = null;
    renderResumoLists();
  });
  const exportKind = (id, kind) => {
    host.querySelector(id)?.addEventListener('click', () => exportResumoCulpa(kind));
  };
  exportKind('#fte-exportTdeGap', 'tde');
  exportKind('#fte-exportDevCulpa', 'dev');
  exportKind('#fte-exportReentCulpa', 'reent');
  host.querySelector('#fte-exportPorApurar')?.addEventListener('click', () => exportPorApurar());
  bindNfRespInputs(host);
  host.querySelectorAll('table').forEach(t => { if (typeof enableTableSort === 'function') enableTableSort(t); });
}

function exportResumoCulpa(kind) {
  const rows = resumoCulpaVisible(kind);
  if (!rows.length) { fteToast('Sem linhas para exportar.'); return; }
  const sheet = kind === 'tde'
    ? rows.map(r => ({
      'Nota Fiscal': r.nf, Cliente: r.cliente, Data: r.dt ? fmtDate(r.dt) : '',
      Pago: r.pago, Esperado: r.esperado, 'Por cobrar': r.valor
    }))
    : rows.map(x => {
      const row = {
        'Nota Fiscal': x.nf, Cliente: x.cliente || '', Data: fmtDate(x.dtNF),
        Pago: x.pago
      };
      if (kind === 'reent') row['CT-e a 3%'] = reentregaPagoOf(x);
      row['Não esperado'] = x.diff;
      row['Válido Delta'] = num(x.aceiteDevDelta);
      row.Culpa = culpaRespOf(x) || 'Por definir';
      row.Nota = (getNfResp(x.nf) || {}).nota || '';
      return row;
    });
  const name = kind === 'tde' ? 'Valores_por_cobrar_Unilog' : (kind === 'reent' ? 'Reentregas' : 'Devolucoes');
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(sheet), name.slice(0, 31));
  downloadWorkbook(wb, `${name}_${new Date().toISOString().slice(0, 10)}.xlsx`);
  fteToast(`Exportado: ${rows.length}${cteNfSearchQuery() || resumoCulpaFilter ? ' (filtrado)' : ''}`);
}

function exportPorApurar() {
  const rows = porApurarVisible();
  if (!rows.length) { fteToast('Sem linhas para exportar.'); return; }
  const sheet = rows.map(x => ({
    'Nota Fiscal': x.nf,
    Cliente: x.cliente || '',
    Data: fmtDate(x.dtNF),
    'CT-e': Math.round(num(x.nCte)),
    'Valor NF': num(x.valorNF),
    'Valor cobrado': x.pago,
    '%': num(x.valorNF) > 0 ? num(x.pago) / num(x.valorNF) : null,
    'Dif. a maior': x.diff,
    Culpa: culpaRespOf(x) || 'Por definir',
    Nota: (getNfResp(x.nf) || {}).nota || ''
  }));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(sheet), 'Por apurar');
  downloadWorkbook(wb, `Responsabilidade_por_apurar_${new Date().toISOString().slice(0, 10)}.xlsx`);
  fteToast(`Exportado: ${rows.length}${cteNfSearchQuery() ? ' (filtrado)' : ''}`);
}

function renderAll() {
  const s = currentSummary;
  if (!s) return;
  const sapNote = s.sapLoaded ? ` · SAP: ${s.nSapMatched}/${s.totalNF} NFs cruzadas` : '';
  const mismatchNote = s.nValorMismatch ? ` · <span style="color:#b3261e;font-weight:600">${s.nValorMismatch} Δ valor SAP≠Unilog</span>` : '';
  const sapMissOpen = s.nSapMissingOpen != null ? s.nSapMissingOpen : s.nSapMissing;
  const sapMissingNote = sapMissOpen ? ` · <span style="color:#b3261e;font-weight:600">${sapMissOpen} NF sem SAP</span>` : '';
  const srcNote = cteAnalysisSource === 'quinzenal'
    ? ' · <span style="color:var(--muted)">fonte: quinzenais B2B</span>'
    : (cteAnalysisSource === 'conciliacao' ? ' · <span style="color:var(--muted)">fonte: CT-e×NF</span>' : '');
  const periodoLabel = $('periodoLabel');
  if (periodoLabel) {
    periodoLabel.innerHTML =
      `Ficheiro: ${s.fileName} · Período CT-e: ${fmtDate(s.periodoInicio)} a ${fmtDate(s.periodoFim)} · ${s.totalNF} notas fiscais · ${s.nUnicoCte} com CT-e único · ${s.nMultiplosCte} com múltiplos CT-e${sapNote}${mismatchNote}${sapMissingNote}${srcNote}`;
  }

  const warnEl = $('dataWarning');
  if (warnEl) {
    if (s.loadWarning) {
      warnEl.style.display = 'block';
      warnEl.className = 'data-warn';
      warnEl.innerHTML = s.loadWarning;
    } else if (cteAnalysisSource === 'quinzenal') {
      warnEl.style.display = 'block';
      warnEl.className = 'data-warn';
      warnEl.innerHTML = '<strong>Análise a partir dos quinzenais B2B:</strong> esperado = 6% da NF com impostos 11,25% (gross-up Unilog), mais frete mínimo e TDE (R$ 165 até outubro/2026, R$ 300 desde novembro, já com impostos). Os adicionais válidos são só devoluções e reentregas aceites. '
        + 'ZFACT continua a alimentar anomalias SAP.';
    } else {
      warnEl.style.display = 'none';
      warnEl.innerHTML = '';
    }
  }

  const kpisEl = $('kpis');
  const debito = num(s.debitoUnilog);
  const tdeRows = resumoCulpaSource('tde');
  const tdeSum = tdeRows.reduce((acc, r) => acc + num(r.valor), 0);
  if (kpisEl) kpisEl.innerHTML = `
    <div class="kpi" title="O que a Unilog debitou, cada CT-e uma vez. Transferências nunca pagas ficam de fora.">
      <div class="label">Débito Unilog</div><div class="value">${fmtMoney(debito)}</div>
      <div class="sub">${s.totalNF} NF · cada CT-e uma vez · faturação ${fmtMoney(s.totalValorNF)}</div></div>
    <div class="kpi" title="6% da NF com impostos, mais frete mínimo e TDE."><div class="label">Esperado</div><div class="value">${fmtMoney(s.totalEsperado)}</div><div class="sub">6% + impostos · mínimo ${fmtMoney(s.aceiteMin || 0)} · TDE ${fmtMoney(s.aceiteTde || 0)}</div></div>
    <div class="kpi" title="Só devoluções e reentregas com custo aceite."><div class="label">Adicionais válidos</div><div class="value">${fmtMoney(s.totalAceite || 0)}</div><div class="sub">devolução ${fmtMoney(s.aceiteDevLista || 0)} · reentrega ${fmtMoney(s.aceiteReentrega || 0)}</div></div>
    <div class="kpi flag" title="O que a Unilog ainda não validou. Os duplicados passaram para os ajustes. NF sem decisão ficam no cartão ao lado.">
      <div class="label">Não esperado</div><div class="value">${fmtMoney(s.naoEsperado)}</div>
      <div class="sub">Unilog por validar ${fmtMoney(s.porAprovarUnilog || 0)}</div></div>
    ${(() => {
      const apRows = responsabilidadePorApurarNFs();
      const apSum = apRows.reduce((a, x) => a + num(x.diff), 0);
      const click = apRows.length > 0;
      return `<div class="kpi flag${click ? ' qz-kpi-filter' : ''}"${click ? ' data-resumo-scroll="porApurarTitle" role="button" tabindex="0"' : ''} title="NF cobrada e ainda sem Delta, Unilog ou OK.">
      <div class="label">Responsabilidade por apurar</div><div class="value">${fmtMoney(apSum)}</div>
      <div class="sub">${apRows.length} NF sem decisão</div></div>`;
    })()}
    <div class="kpi qz-kpi-filter" data-cte-goto="errosret" role="button" tabindex="0" title="${fteAjustesDfb() ? `CT-e já aceites pela Unilog, devoluções do boleto, anomalias SAP e duplicados, menos a TDE por cobrar.` : 'Duplicados e TDE por cobrar desta empresa.'}">
      <div class="label">Ajustes de cobrança</div>
      <div class="value">${fmtMoney(-(s.ajusteCobranca || 0))}</div>
      <div class="sub">${ajusteCobrancaSubHtml(s.exclPagoCte, 0, s.ajusteDup || 0, s.ajusteTde || 0)}</div>
    </div>
    <div class="kpi qz-kpi-filter" data-resumo-scroll="tdeGapTitle" role="button" tabindex="0" title="TDE que a Unilog não cobrou. Entra nos ajustes a favor da Unilog e abate o valor do ajuste.">
      <div class="label">Valores por cobrar Unilog</div><div class="value">${fmtMoney(tdeSum)}</div>
      <div class="sub">${tdeRows.length} NF · abate os ajustes</div></div>
    <div class="kpi"><div class="label">Devoluções</div><div class="value">${resumoCulpaSource('dev').length}</div>
      <div class="sub">${culpaCountHtml('dev')}</div></div>
    <div class="kpi"><div class="label">Reentregas</div><div class="value">${resumoCulpaSource('reent').length}</div>
      <div class="sub">${culpaCountHtml('reent')}</div></div>
  `;
  kpisEl?.querySelectorAll('[data-cte-goto]').forEach(k => {
    k.addEventListener('click', () => switchCteSub(k.dataset.cteGoto));
  });
  kpisEl?.querySelectorAll('[data-cte-scroll]').forEach(k => {
    k.addEventListener('click', () => {
      switchCteSub('resumo');
      $(k.dataset.cteScroll)?.scrollIntoView({ behavior: 'smooth', block: 'start' });
    });
  });
  kpisEl?.querySelectorAll('[data-resumo-scroll]').forEach(k => {
    k.addEventListener('click', () => {
      document.getElementById('fte-' + k.dataset.resumoScroll)?.scrollIntoView({ behavior: 'smooth', block: 'start' });
    });
  });
  kpisEl?.querySelectorAll('.resumo-culpa-btn').forEach(btn => {
    btn.addEventListener('click', e => {
      e.stopPropagation();
      resumoCulpaFilter = { kind: btn.dataset.resumoList, resp: btn.dataset.resumoResp || '' };
      renderResumoLists();
      $('resumoLists')?.scrollIntoView({ behavior: 'smooth', block: 'start' });
    });
  });
  kpisEl?.querySelectorAll('[data-cte-filter]').forEach(k => {
    k.addEventListener('click', () => {
      const id = k.dataset.cteFilter;
      const chk = $(id);
      if (id === 'filterOneAbove') { const o = $('filterMultiAbove'); if (o) o.checked = false; }
      if (id === 'filterMultiAbove') { const o = $('filterOneAbove'); if (o) o.checked = false; }
      if (chk) chk.checked = true;
      switchCteSub('detalhe');
      renderTable();
      $('nfTable')?.scrollIntoView({ behavior: 'smooth' });
    });
  });

  const reconcileBox = $('reconcileBox');
  const dup = num(s.qzDupNaoEsperado);
  const naoEsp = num(s.naoEsperado);
  const apRows = responsabilidadePorApurarNFs();
  const apLista = apRows.reduce((a, x) => a + num(x.diff), 0);
  const apEq = num(s.naoAssumido);
  const outra = num(s.difOutraLista);
  const tdeAjuste = num(s.ajusteTde);
  const esquerda = debito + dup - num(s.ajusteCobranca);
  const outrosAceites = num(s.aceiteOutros) + num(s.difNormal);
  const direita = num(s.totalEsperado) + num(s.totalAceite) + outrosAceites + naoEsp + apEq + outra + tdeAjuste;
  const bate = Math.abs(esquerda - direita) < 0.05;
  const gapCredito = Math.abs(apLista - apEq) > 1;
  const notaCredito = gapCredito
    ? ` O cartão soma as NF sem decisão (${fmtMoney(apLista)}). A equação usa ${fmtMoney(apEq)} para fechar, porque o crédito de ${fmtMoney(s.creditoUnilogDev)} já está nos ajustes e essas notas não estão identificadas uma a uma.`
    : '';
  const notaOutra = Math.abs(outra) > 0.5
    ? ` Devoluções e reentregas por justificar (${fmtMoney(outra)}) ficam só nessas listas.`
    : '';
  if (reconcileBox) reconcileBox.innerHTML = `
    <div class="reconcile">
      <strong>Reconciliação:</strong> Débito Unilog ${fmtMoney(debito)} + Duplicados ${fmtMoney(dup)} − Ajustes ${fmtMoney(s.ajusteCobranca)} = Esperado ${fmtMoney(s.totalEsperado)} + Adicionais válidos ${fmtMoney(s.totalAceite || 0)}${Math.abs(outrosAceites) > 0.5 ? ` + Outros aceites ${fmtMoney(outrosAceites)}` : ''} + Não esperado ${fmtMoney(naoEsp)} + Responsabilidade por apurar ${fmtMoney(apEq)}${Math.abs(outra) > 0.5 ? ` + Devoluções/reentregas ${fmtMoney(outra)}` : ''}${tdeAjuste > 0.5 ? ` + TDE por cobrar ${fmtMoney(tdeAjuste)}` : ''}
      <div class="eq">
        <span class="chip ok"><strong>${fmtMoney(debito)}</strong> débito</span>
        <span>+</span>
        <span class="chip">${fmtMoney(dup)} duplicados</span>
        <span>−</span>
        <span class="chip">${fmtMoney(s.ajusteCobranca)} ajustes</span>
        <span>=</span>
        <span class="chip">${fmtMoney(s.totalEsperado)} esperado</span>
        <span>+</span>
        <span class="chip">${fmtMoney(s.totalAceite || 0)} válidos</span>
        <span>+</span>
        ${Math.abs(outrosAceites) > 0.5 ? `<span class="chip">${fmtMoney(outrosAceites)} outros aceites</span><span>+</span>` : ''}
        <span class="chip pos">${fmtMoney(naoEsp)} não esperado</span>
        <span>+</span>
        <span class="chip">${fmtMoney(apEq)} por apurar</span>
        ${Math.abs(outra) > 0.5 ? `<span>+</span><span class="chip">${fmtMoney(outra)} dev./reentrega</span>` : ''}
        ${tdeAjuste > 0.5 ? `<span>+</span><span class="chip">${fmtMoney(tdeAjuste)} TDE por cobrar</span>` : ''}
        <span style="color:var(--gray);font-size:12px;">(${bate ? '✓ bate certo' : 'verificar arredondamentos'})</span>
      </div>
      <div style="margin-top:8px;font-size:11px;color:var(--muted);">Não esperado é o que a Unilog ainda não validou (${fmtMoney(s.porAprovarUnilog || 0)}). Os duplicados (${fmtMoney(dup)}) entram nos ajustes. A TDE por cobrar (${fmtMoney(tdeAjuste)}) entra nos ajustes a favor da Unilog e abate o valor. Responsabilidade por apurar é o que ainda não tem decisão e não está nas outras listas.${notaOutra}${notaCredito}</div>
    </div>`;
  renderResumoLists();

  const bd = [
    { key: 'ok', cls: 'bd-ok', title: 'Conforme (6%+imp.)', desc: '1 CT-e dentro de 5,9%–6,1% da NF depois de tirar os impostos 11,25%, ou com TDE (R$ 165 até outubro/2026, R$ 300 desde novembro). Não é divergência.' },
    { key: 'fix165', cls: 'bd-fix165', title: 'Sobretaxa fixa (TDE)', desc: 'Legado — a TDE passa a contar como conforme.' },
    { key: 'min', cls: 'bd-min', title: 'Acima do esperado', desc: '1 CT-e acima de 6% + impostos, e o pago não é o frete mínimo da UF nem a TDE do mês. Ex.: aéreo, cobrança fora do contrato — podes marcar OK se for válido.' },
    { key: 'dev', cls: 'bd-dev', title: 'Com devolução', desc: 'Retorno assinalado. Com responsabilidade Delta o excedente sai da diferença e fica em adicionais válidos.' },
    { key: 'flag', cls: 'bd-flag', title: '⚠️ Sem devolução — investigar', desc: 'Múltiplos CT-e sem devolução — cada um pode cobrar % sobre a NF inteira.' },
    { key: 'parcial', cls: 'bd-parcial', title: 'Validado parcial (OK+KO)', desc: 'Alguns CT-e aceites e outros rejeitados. Os rejeitados ficam a enviar à Unilog e no não esperado, até o desconto ser aprovado.' },
    { key: 'ko', cls: 'bd-ko', title: 'KO — a reclamar Unilog', desc: 'Todos os CT-e faturados foram rejeitados. O excesso fica a enviar à Unilog.' },
    { key: 'low', cls: 'bd-low', title: 'Abaixo do esperado', desc: '1 CT-e abaixo de 5,9% da NF depois de tirar os impostos — pagou menos que os 6% + 11,25%.' },
  ];
  const breakdownEl = $('breakdown');
  if (breakdownEl) {
    breakdownEl.innerHTML = bd.filter(b => (b.key !== 'low' && b.key !== 'fix165' && b.key !== 'parcial' && b.key !== 'ko') || s.byStatus[b.key]).map(b => `
    <div class="bd-card ${b.cls}${activeSubPanel === b.key ? ' active' : ''}" data-status="${b.key}" role="button" tabindex="0">
      <div class="n">${s.byStatus[b.key]} NF · dif. ${fmtMoney(s.excessoByStatus[b.key])}</div>
      <div class="t"><strong>${b.title}</strong><br>${b.desc}</div>
      <div class="t muted" style="margin-top:6px;">Pago: ${fmtMoney(s.pagoByStatus[b.key])}</div>
    </div>
  `).join('');

    document.querySelectorAll('.bd-card').forEach(card => {
      card.addEventListener('click', () => toggleSubPanel(card.dataset.status));
      card.addEventListener('keydown', e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); toggleSubPanel(card.dataset.status); } });
    });
  }

  renderSubPanels();
  renderDevDeltaCteBox();

  const transpSet = [...new Set(currentNFs.map(x => x.transportador))].sort();
  const tSel = $('filterTransp');
  if (tSel) {
    tSel.innerHTML = '<option value="">Todos os transportadores</option>' + transpSet.map(t => `<option value="${t}">${t}</option>`).join('');
  }

  monthlyRows = computeMonthly(currentNFs);
  ftePickYear(fteAllTransportYears());
  fteFillMesFilter();

  initMainTableHead();
  renderAnomaliesPanel();
  renderErrosRetiradosPanel();
  renderTable();
  renderMonthlyTable();
  renderCteSubPanels();
  if (quinzenalPack?.files?.length) {
    refreshQuinzenalCompare();
    if ($('tab-analise-b2c')?.style.display === 'block') renderB2cAnalysisTab();
    if ($('tab-cte-vs-qz')?.style.display === 'block') renderB2bCompareTab();
    if ($('tab-resumo-total')?.style.display === 'block') renderResumoTotal();
    if ($('tab-ctrl-nf')?.style.display === 'block') renderCtrlNfTab();
  }
  refreshCustoUnilogIfVisible();
}

/** One row per repeat of a CT-e (same NF + Num. CTE) in a later quinzenal file. */
function qzDupRows(list = currentNFs) {
  const out = [];
  (list || []).forEach(x => (x.ctes || []).forEach(c => {
    if (isCteForaCobranca(c)) return;
    (c.qzAlsoIn || []).forEach(w => out.push({
    nf: x.nf, cliente: x.cliente || '', numCte: c.numCte, dtCte: c.dtCte || null,
    qzFirst: c.qzFirst?.quinzenaLabel || c.qzFirst?.quinzenaKey || '',
    fileFirst: c.qzFirst?.fileName || '',
    pagoFirst: num(c.pago),
    qzRepeat: w.quinzenaLabel || w.quinzenaKey || '',
    fileRepeat: w.fileName || '',
    pagoRepeat: num(w.pago),
    status: x.status
  }));
  }));
  return out;
}

function qzDupBadge(x) {
  if (!x?.qzDupCount) return '';
  return ` <span class="badge b-qzdup" title="${x.qzDupCount} CT-e faturado(s) em 2 quinzenas — ${fmtMoney(x.qzDupPago)} repetido (contado 1×)">2 QZ</span>`;
}

function qzDupKpiHtml() {
  const rows = qzDupRows();
  if (!rows.length) return '';
  const total = rows.reduce((s, r) => s + r.pagoRepeat, 0);
  const nfs = new Set(rows.map(r => r.nf)).size;
  return `<div class="kpi flag qz-kpi-filter" data-cte-goto="qzdup" role="button" tabindex="0" title="Ver lista de CT-e faturados em 2 quinzenas">
    <div class="label">CT-e faturado em 2 quinzenas</div><div class="value">${rows.length}</div>
    <div class="sub">${nfs} NF · ${fmtMoney(total)} a reclamar (contado 1×)</div></div>`;
}

/** One row per CT-e whose Dt CTE is outside the quinzena of the file that billed it. */
function qzForaRows(list = currentNFs) {
  const out = [];
  (list || []).forEach(x => (x.ctes || []).forEach(c => {
    if (isCteForaCobranca(c)) return;
    if (!c.qzForaQz) return;
    out.push({
      nf: x.nf, cliente: x.cliente || '', numCte: c.numCte, dtCte: c.dtCte || null,
      qzDate: c.qzForaQz.label, qzFile: c.qzFirst?.quinzenaLabel || c.qzFirst?.quinzenaKey || '',
      file: c.qzFirst?.fileName || '', pago: num(c.pago),
      alsoIn: (c.qzAlsoIn || []).map(w => w.quinzenaLabel || w.quinzenaKey).join('; '),
      status: x.status
    });
  }));
  return out;
}

function qzForaBadge(x) {
  if (!x?.qzForaCount) return '';
  return ` <span class="badge b-qzdup" style="background:#e0f2fe;color:#075985" title="${x.qzForaCount} CT-e com Dt CTE fora da quinzena do ficheiro que os faturou (${fmtMoney(x.qzForaPago)}) — ficam no total desse ficheiro">fora QZ</span>`;
}

function qzForaKpiHtml() {
  const rows = qzForaRows();
  if (!rows.length) return '';
  const total = rows.reduce((s, r) => s + r.pago, 0);
  const nfs = new Set(rows.map(r => r.nf)).size;
  const twice = rows.filter(r => r.alsoIn).length;
  return `<div class="kpi flag qz-kpi-filter" data-cte-filter="filterQzFora" role="button" tabindex="0" title="Filtrar NFs com CT-e cuja Dt CTE está fora da quinzena do ficheiro">
    <div class="label">CT-e fora da quinzena 📅</div><div class="value">${rows.length}</div>
    <div class="sub">${nfs} NF · ${fmtMoney(total)}${twice ? ` · ${twice} também noutra quinzena` : ''}</div></div>`;
}

function qzForaExportRows(rows) {
  return rows.map(r => ({
    'Nota Fiscal': r.nf,
    'Cliente': r.cliente,
    'Nº CT-e': r.numCte,
    'Data CT-e': parseCteDateValue(r.dtCte) || '',
    'Quinzena pela Dt CTE': r.qzDate,
    'Faturado na quinzena': r.qzFile,
    'Ficheiro': r.file,
    'Valor': r.pago,
    'Também faturado em': r.alsoIn,
    'Estado NF': (statusMeta[r.status] || {}).label || r.status
  }));
}

function updateQzDupTabCount() {
  const el = $('qzDupTabCount');
  if (!el) return;
  const n = qzDupRows().length;
  el.textContent = n ? `(${n})` : '';
}

function renderQzDupPanel() {
  const body = $('qzDupTableBody');
  if (!body) return;
  const q = cteNfSearchQuery();
  const rows = qzDupRows().filter(r => nfMatchesCteSearch(r, q));
  const total = rows.reduce((s, r) => s + r.pagoRepeat, 0);
  const countEl = $('qzDupCount');
  if (countEl) {
    countEl.textContent = rows.length
      ? `${rows.length} CT-e · ${new Set(rows.map(r => r.nf)).size} NF · ${fmtMoney(total)} repetido`
      : 'Nenhum';
  }
  if (!rows.length) {
    body.innerHTML = '<tr><td colspan="11" class="empty">Nenhum CT-e repetido entre quinzenais.</td></tr>';
    return;
  }
  body.innerHTML = rows.map(r => {
    const meta = statusMeta[r.status] || {};
    return `<tr class="row-clickable" data-nf="${r.nf}">
      <td>${r.nf}</td><td>${r.cliente || '-'}</td><td>${r.numCte || '-'}</td>
      <td>${r.dtCte ? fmtDate(r.dtCte) : '-'}</td>
      <td>${r.qzFirst || '-'}</td><td class="qz-qz-file">${r.fileFirst || '-'}</td>
      <td class="right">${fmtMoney(r.pagoFirst)}</td>
      <td>${r.qzRepeat || '-'}</td><td class="qz-qz-file">${r.fileRepeat || '-'}</td>
      <td class="right" style="color:#b3261e">${fmtMoney(r.pagoRepeat)}</td>
      <td><span class="badge ${meta.cls || ''}">${meta.label || r.status || ''}</span></td>
    </tr>`;
  }).join('');
  body.querySelectorAll('tr.row-clickable').forEach(tr => {
    tr.addEventListener('click', () => {
      $('searchNF').value = tr.dataset.nf;
      switchCteSub('detalhe');
      renderTable();
      $('nfTable')?.scrollIntoView({ behavior: 'smooth' });
    });
  });
  fteEnableDomSort(body);
}

function qzDupExportRows(rows) {
  return rows.map(r => ({
    'Nota Fiscal': r.nf,
    'Cliente': r.cliente,
    'Nº CT-e': r.numCte,
    'Data CT-e': parseCteDateValue(r.dtCte) || '',
    '1ª quinzena': r.qzFirst,
    'Ficheiro 1ª': r.fileFirst,
    'Valor 1ª': r.pagoFirst,
    'Repetido em': r.qzRepeat,
    'Ficheiro repetido': r.fileRepeat,
    'Valor repetido (a reclamar)': r.pagoRepeat,
    'Estado NF': (statusMeta[r.status] || {}).label || r.status
  }));
}

function exportQzDupWorkbook() {
  const rows = qzDupRows();
  if (!rows.length) { fteToast('Sem CT-e faturados em 2 quinzenas.'); return; }
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(qzDupExportRows(rows)), 'CT-e 2 quinzenas');
  downloadWorkbook(wb, `CTe_faturado_2_quinzenas_${new Date().toISOString().slice(0, 10)}.xlsx`);
  fteToast(`${rows.length} CT-e exportados (faturados em 2 quinzenas).`);
}

function sheetOrHeaders(rows, headers) {
  return rows.length ? XLSX.utils.json_to_sheet(rows) : XLSX.utils.aoa_to_sheet([headers]);
}

/** Um ficheiro para a Unilog: resumo, 2 quinzenas, devoluções e reentregas por aprovar, e TDE que não foi cobrado. */
function unilogPackRows() {
  const nota = (nf) => String((getNfResp(nf) || {}).nota || '').replace(/\s+/g, ' ').trim();
  const dev = (currentNFs || [])
    .filter(x => nfIsDevolucaoLista(x) && culpaRespOf(x) === 'Unilog')
    .sort((a, b) => num(b.diff) - num(a.diff));
  const reent = (currentNFs || [])
    .filter(x => nfIsReentrega(x) && culpaRespOf(x) === 'Unilog')
    .sort((a, b) => reentregaPagoOf(b) - reentregaPagoOf(a));
  const devHeaders = ['Nota Fiscal', 'Cliente', 'Data NF', 'Transportador', 'Nº CT-e', 'Tipo operação', 'Valor do CT-e', 'Valor a reembolsar', 'Nota'];
  const reHeaders = ['Nota Fiscal', 'Cliente', 'Data NF', 'Transportador', 'Nº CT-e a 3%', 'Valor a aprovar', 'Nota'];
  const dupHeaders = ['Nota Fiscal', 'Cliente', 'Nº CT-e', 'Data CT-e', '1ª quinzena', 'Ficheiro 1ª', 'Valor 1ª', 'Repetido em', 'Ficheiro repetido', 'Valor repetido (a reclamar)', 'Estado NF'];
  const tdeHeaders = ['Nota Fiscal', 'Cliente', 'Data NF', 'Pago', 'Esperado', 'Por cobrar'];
  const tdeRows = valoresPorCobrarUnilog().map(r => ({
    'Nota Fiscal': r.nf,
    'Cliente': r.cliente || '',
    'Data NF': fmtDate(r.dt),
    'Pago': num(r.pago),
    'Esperado': num(r.esperado),
    'Por cobrar': num(r.valor)
  }));
  const devRows = dev.map(x => {
    const marked = billedCtesOf(x).filter(c => c.devolucao);
    const lines = marked.length ? marked : billedCtesOf(x);
    const devPago = lines.reduce((s, c) => s + num(c.pago), 0);
    // O excesso acima de 6% é o que se reclama quando há o CT-e normal mais o retorno.
    // Se a devolução é o único CT-e e fecha nos 6%, o reembolso é o frete desse CT-e.
    const excesso = num(x.diff);
    return {
      'Nota Fiscal': x.nf,
      'Cliente': x.cliente || '',
      'Data NF': fmtDate(x.dtNF),
      'Transportador': x.transportador || '',
      'Nº CT-e': lines.map(c => c.numCte).filter(Boolean).join(', '),
      'Tipo operação': lines.map(c => c.tipoOp).filter(Boolean).join(', '),
      'Valor do CT-e': devPago,
      'Valor a reembolsar': excesso > 0.05 ? excesso : devPago,
      'Nota': nota(x.nf)
    };
  });
  const reRows = reent.map(x => {
    const lines = reentregaCtesOf(x);
    return {
      'Nota Fiscal': x.nf,
      'Cliente': x.cliente || '',
      'Data NF': fmtDate(x.dtNF),
      'Transportador': x.transportador || '',
      'Nº CT-e a 3%': lines.map(c => c.numCte).filter(Boolean).join(', '),
      'Valor a aprovar': reentregaPagoOf(x),
      'Nota': nota(x.nf)
    };
  });
  return {
    devRows, reRows, tdeRows, dupRows: qzDupExportRows(qzDupRows()),
    devHeaders, reHeaders, tdeHeaders, dupHeaders
  };
}

function sumPackCol(rows, key) {
  const raw = (rows || []).reduce((s, r) => s + num(r[key]), 0);
  return Math.round(raw * 100) / 100;
}

/** Positivo = Unilog cobrou a mais. Negativo = Unilog ainda não cobrou (TDE). */
function unilogPackSummaryAoA(pack) {
  const dup = sumPackCol(pack.dupRows, 'Valor repetido (a reclamar)');
  const dev = sumPackCol(pack.devRows, 'Valor a reembolsar');
  const re = sumPackCol(pack.reRows, 'Valor a aprovar');
  const tde = sumPackCol(pack.tdeRows, 'Por cobrar');
  const pos = Math.round((dup + dev + re) * 100) / 100;
  const neg = tde;
  return {
    pos, neg, saldo: pos - neg,
    aoa: [
      ['Rubrica', 'Quantidade', 'Positivo', 'Negativo'],
      ['CT-e cobrado em 2 quinzenas', pack.dupRows.length, dup, ''],
      ['Devoluções por aprovar', pack.devRows.length, dev, ''],
      ['Reentregas por aprovar', pack.reRows.length, re, ''],
      ['TDE que a Unilog não cobrou', pack.tdeRows.length, '', neg],
      ['Total', '', pos, neg],
      ['Saldo a validar (positivo − negativo)', '', pos - neg, ''],
      [],
      ['Positivo = a Unilog cobrou a mais e ainda está por validar. Negativo = a Unilog ainda não cobrou (TDE).']
    ]
  };
}

function exportUnilogPackWorkbook() {
  const pack = unilogPackRows();
  if (!pack.devRows.length && !pack.reRows.length && !pack.dupRows.length && !pack.tdeRows.length) {
    fteToast('Nada para enviar à Unilog.');
    return;
  }
  const summary = unilogPackSummaryAoA(pack);
  const resumo = XLSX.utils.aoa_to_sheet(summary.aoa);
  resumo['!cols'] = [{ wch: 46 }, { wch: 14 }, { wch: 16 }, { wch: 16 }];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, resumo, 'Resumo');
  XLSX.utils.book_append_sheet(wb, sheetOrHeaders(pack.dupRows, pack.dupHeaders), 'CT-e 2 quinzenas');
  XLSX.utils.book_append_sheet(wb, sheetOrHeaders(pack.devRows, pack.devHeaders), 'Devoluções por aprovar');
  XLSX.utils.book_append_sheet(wb, sheetOrHeaders(pack.reRows, pack.reHeaders), 'Reentregas por aprovar');
  XLSX.utils.book_append_sheet(wb, sheetOrHeaders(pack.tdeRows, pack.tdeHeaders), 'Por cobrar Unilog');
  downloadWorkbook(wb, `Para_Unilog_${new Date().toISOString().slice(0, 10)}.xlsx`);
  fteToast(`Excel para a Unilog: positivo ${fmtMoney(summary.pos)} − negativo ${fmtMoney(summary.neg)} = saldo ${fmtMoney(summary.saldo)}.`);
}

function overchargeNFs(list = currentNFs) {
  return (list || []).filter(nfIsOverchargeSuspect);
}

function freteMinBadge(x) {
  if (!x?.freteMin) return '';
  const uf = x.freteMinUf ? ' ' + x.freteMinUf : '';
  return ` <span class="badge b-ok" title="Frete mínimo${uf} ${fmtMoney(x.freteMinBase)} — a mais ${fmtMoney(x.freteMinExtra)}, não entra no Δ">mín${uf}</span>`;
}

function cobrancaBadge(x) {
  if (x?.cobrancaExcluir) {
    return ` <span class="badge b-low" title="${fteEscAttr(x.cobrancaMotivo || 'Fora da cobrança')}">fora cobrança</span>`;
  }
  if (num(x?.exclPagoCte) > 0.005 || num(x?.nExclCte) > 0) {
    return ` <span class="badge b-low" title="CT-e não validado(s) pela Unilog (−${fmtMoney(x.exclPagoCte)})">CT-e inválido</span>`;
  }
  if (x?.cobrancaDescontoSap) {
    return ` <span class="badge b-ok" title="${fteEscAttr(x.cobrancaMotivo || 'Desconto anomalia SAP')}">desc. SAP</span>`;
  }
  return '';
}

function overchargeBadge(x) {
  if (!nfIsOverchargeSuspect(x)) return '';
  const billedN = x.overchargeNCte || ctesForOverchargeCheck(x).length;
  return ` <span class="badge b-overcharge" title="${billedN || x.nCte} CT-e na cobrança — possível cobrança a mais até validar; excesso ${fmtMoney(x.diff)}">💰 a mais?</span>`;
}

function overchargeKpiHtml() {
  const list = overchargeNFs();
  if (!list.length) return '';
  const pago = list.reduce((s, x) => s + x.pago, 0);
  const excesso = list.reduce((s, x) => s + x.diff, 0);
  return `<div class="kpi flag qz-kpi-filter" data-cte-goto="overcharge" role="button" tabindex="0" title="NFs ainda na cobrança com 2 ou mais CT-e, sem devolução — até OK/KO ou validar cada CT-e">
    <div class="label">Possível cobrança a mais 💰</div><div class="value">${list.length}</div>
    <div class="sub">pago ${fmtMoney(pago)} · excesso ${fmtMoney(excesso)} vs 6% · por validar</div></div>`;
}

function devDeltaCteKpiHtml() {
  const rows = devDeltaCteRows();
  if (!rows.length) return '';
  const nfs = new Set(rows.map(r => String(r.nf)));
  const aceite = [...nfs].reduce((s, nf) => s + num(findNfRec(nf)?.aceiteDevDelta), 0);
  return `<div class="kpi qz-kpi-filter" id="fte-devDeltaKpi" data-cte-scroll="devDeltaBox" role="button" tabindex="0" title="Devoluções com responsabilidade Delta — custo válido, fora da diferença">
    <div class="label">Devolução Delta</div><div class="value">${rows.length}</div>
    <div class="sub">${nfs.size} NF · ${fmtMoney(aceite)} válido · fora do Δ</div></div>`;
}

function updateOverchargeTabCount() {
  const el = $('overchargeTabCount');
  if (!el) return;
  const n = overchargeNFs().length;
  el.textContent = n ? `(${n})` : '';
}

function overchargeRowData(x) {
  const ctes = ctesForOverchargeCheck(x);
  return {
    nf: x.nf, cliente: x.cliente || '', transportador: x.transportador || '',
    numCtes: ctes.map(c => c.numCte).join(', '),
    pagoEach: ctes.map(c => fmtMoney(num(c.pago))).join(' · '),
    nCte: ctes.length || x.nCte, valorNF: x.valorUnilog ?? x.valorNF,
    pago: x.pago, esperado: x.esperado, excesso: x.diff, pct: x.pct,
    qzDup: x.qzDupCount || 0, status: x.status
  };
}

function renderOverchargePanel() {
  const body = $('overchargeTableBody');
  if (!body) return;
  const q = cteNfSearchQuery();
  const all = overchargeNFs().slice().sort((a, b) => b.diff - a.diff);
  const list = q ? all.filter(x => nfMatchesCteSearch(x, q)) : all;
  const countEl = $('overchargeCount');
  if (countEl) {
    const nTxt = list.length
      ? `${list.length} NF · pago ${fmtMoney(list.reduce((s, x) => s + x.pago, 0))} · excesso ${fmtMoney(list.reduce((s, x) => s + x.diff, 0))}`
      : 'Nenhuma';
    countEl.textContent = q && all.length ? `${nTxt} (filtro)` : nTxt;
  }
  if (!list.length) {
    body.innerHTML = q
      ? '<tr><td colspan="15" class="empty">Nenhuma NF neste filtro.</td></tr>'
      : '<tr><td colspan="15" class="empty">Nenhuma NF com 2 ou mais CT-e ainda na cobrança por validar (devoluções ficam em «Devolução por explicar»).</td></tr>';
    return;
  }
  body.innerHTML = list.map(x => {
    const r = overchargeRowData(x);
    const meta = statusMeta[r.status] || {};
    return `<tr class="row-clickable" data-nf="${r.nf}">
      <td>${r.nf}${qzDupBadge(x)}</td><td>${r.cliente || '-'}</td><td>${r.transportador || '-'}</td>
      <td>${r.numCtes || '-'}</td><td>${r.pagoEach || '-'}</td>
      <td class="right">${r.nCte}</td>
      <td class="right">${fmtMoney(r.valorNF)}</td>
      <td class="right">${fmtMoney(r.pago)}</td>
      <td class="right">${fmtMoney(r.esperado)}</td>
      <td class="right" style="color:${r.excesso > 0.5 ? '#b3261e' : 'inherit'}">${fmtMoney(r.excesso)}</td>
      <td class="right">${fmtPct(r.pct)}</td>
      <td><span class="badge ${meta.cls || ''}">${meta.label || r.status || ''}</span></td>
      <td>${cteMotivoStackHtml(x)}</td>
      ${nfVerdictCellsHtml(r.nf)}
    </tr>`;
  }).join('');
  bindNfOkInputs(body);
  bindCteValInputs(body);
  body.querySelectorAll('tr.row-clickable').forEach(tr => {
    tr.addEventListener('click', e => {
      if (e.target.closest('input,label,button,select,textarea')) return;
      $('searchNF').value = tr.dataset.nf;
      switchCteSub('detalhe');
      renderTable();
      $('nfTable')?.scrollIntoView({ behavior: 'smooth' });
    });
  });
  fteEnableDomSort(body);
}

function overchargeExportRows(list) {
  return list.map(x => {
    const r = overchargeRowData(x);
    return {
      'Nota Fiscal': r.nf,
      'Cliente': r.cliente,
      'Transportador': r.transportador,
      'Nº CT-e': r.numCtes,
      'Pago por CT-e': ctesForOverchargeCheck(x).map(c => num(c.pago).toFixed(2)).join('; '),
      'Qtd CT-e': r.nCte,
      'Valor NF': r.valorNF,
      'Total pago': r.pago,
      'Esperado': r.esperado,
      'Excesso': r.excesso,
      '% pago': r.pct,
      'CT-e em 2 quinzenas': r.qzDup,
      'Estado NF': (statusMeta[r.status] || {}).label || r.status,
      'Validação': nfVerdictLabel(effectiveVerdictForNf(x.nf, x.temDevolucao, x)),
      'Motivo Unilog': billedCtesOf(x).map(c => {
        const m = String(c.motivoUnilog || '').trim();
        return m ? `${c.numCte || ''}: ${m}` : (c.numCte || '');
      }).filter(Boolean).join(' | ')
    };
  });
}

function exportOverchargeWorkbook() {
  const list = overchargeNFs().slice().sort((a, b) => b.diff - a.diff);
  if (!list.length) { fteToast('Sem NFs com possível cobrança a mais.'); return; }
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(overchargeExportRows(list)), 'Possível cobrança a mais');
  downloadWorkbook(wb, `Possivel_cobranca_a_mais_${new Date().toISOString().slice(0, 10)}.xlsx`);
  fteToast(`${list.length} NF exportadas (possível cobrança a mais).`);
}

// ── Responsabilidade das devoluções — per company + NF, debounced autosave to the cloud ──
const NF_RESP_SLOT = 'fretes_nf_responsabilidade';
const NF_RESP_SAVE_DELAY_MS = 1000;
const NF_RESP_OPTIONS = [
  { value: '', label: 'Por definir' },
  { value: 'Delta', label: 'Delta' },
  { value: 'Unilog', label: 'Unilog' }
];
/** co → { nfKey: { nf, resp, nota, updatedAt } } */
const nfRespByCo = {};
const nfRespLoaded = new Set();
/** co → Set(nfKey) edited locally and not yet saved */
const nfRespDirty = {};
let nfRespTimer = null;
let nfRespSaving = null;
let nfRespStatusTimer = null;
let devExpSort = { col: 'diff', dir: -1 };

function fteEscAttr(s) {
  return String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

function decodeNfRespRec(rec) {
  if (!rec?.file_data) return {};
  try {
    return JSON.parse(new TextDecoder().decode(base64ToArrayBuffer(rec.file_data)))?.entries || {};
  } catch (err) {
    console.warn('[fretes] responsabilidade parse', err);
    return {};
  }
}

async function loadNfResp(co = fteCompany()) {
  try {
    const remote = decodeNfRespRec(await fetchExcelRecForCompany(co, NF_RESP_SLOT, true));
    const local = nfRespByCo[co] || {};
    (nfRespDirty[co] || new Set()).forEach(k => { if (local[k]) remote[k] = local[k]; });
    nfRespByCo[co] = remote;
    nfRespLoaded.add(co);
  } catch (err) {
    console.warn('[fretes] load responsabilidade', co, err);
    if (!nfRespByCo[co]) nfRespByCo[co] = {};
  }
  return nfRespByCo[co];
}

function getNfResp(nf, co = fteCompany()) {
  return nfRespByCo[co]?.[normNFKey(nf)] || null;
}

/**
 * Responsabilidade efectiva: cloud (se preenchida) ganha; senão, CT-e Delta reconhecidos
 * só marcam a NF como Delta quando resta no máximo 1 CT-e que não está na lista
 * (o original + retornos). CT-e extra da mesma NF não são forçados a OK.
 */
function effectiveRespForNf(nf, rec) {
  const cloud = getNfResp(nf)?.resp || '';
  if (cloud) return cloud;
  const x = rec && rec.ctes ? rec : findNfRec(nf);
  if (!x) return '';
  const billed = billedCtesOf(x).filter(c => num(c.pago) > 0);
  if (!billed.some(c => isCteDevDeltaOk(c.numCte))) return '';
  const others = billed.filter(c => !isCteDevDeltaOk(c.numCte));
  if (others.length <= 1) return 'Delta';
  return '';
}

function nfRespLabel(resp) {
  return (NF_RESP_OPTIONS.find(o => o.value === (resp || '')) || NF_RESP_OPTIONS[0]).label;
}

function setNfRespStatus(msg, ok) {
  document.querySelectorAll('.fte-resp-status').forEach(el => {
    el.textContent = msg;
    el.style.color = ok === false ? '#b3261e' : 'var(--muted)';
  });
  clearTimeout(nfRespStatusTimer);
  if (ok) nfRespStatusTimer = setTimeout(() => setNfRespStatus('', null), 2500);
}

function setNfResp(nf, patch, opts) {
  const co = fteCompany();
  const k = normNFKey(nf);
  if (!k) return;
  const map = nfRespByCo[co] || (nfRespByCo[co] = {});
  const cur = map[k] || { nf: String(nf), resp: '', nota: '' };
  map[k] = { ...cur, ...patch, nf: String(nf), updatedAt: new Date().toISOString() };
  (nfRespDirty[co] || (nfRespDirty[co] = new Set())).add(k);
  setNfRespStatus('A guardar…', null);
  clearTimeout(nfRespTimer);
  nfRespTimer = null;
  if (opts?.flushNow) flushNfResp();
  else nfRespTimer = setTimeout(() => { flushNfResp(); }, NF_RESP_SAVE_DELAY_MS);
}

/** Read-merge-write: only locally edited NFs change; empty entries (Por definir + sem nota) are removed. */
async function flushNfResp() {
  clearTimeout(nfRespTimer);
  nfRespTimer = null;
  if (nfRespSaving) await nfRespSaving;
  const cos = Object.keys(nfRespDirty).filter(co => nfRespDirty[co]?.size);
  if (!cos.length) return true;
  nfRespSaving = (async () => {
    let ok = true;
    for (const co of cos) {
      const keys = [...nfRespDirty[co]];
      nfRespDirty[co] = new Set();
      try {
        const entries = decodeNfRespRec(await fetchExcelRecForCompany(co, NF_RESP_SLOT, true));
        const local = nfRespByCo[co] || {};
        keys.forEach(k => {
          const e = local[k];
          if (!e || (!e.resp && !String(e.nota || '').trim())) delete entries[k];
          else entries[k] = e;
        });
        const json = JSON.stringify({ version: 1, company: co, updatedAt: new Date().toISOString(), entries });
        const n = Object.keys(entries).length;
        await upsertExcelB64ForCompany(co, NF_RESP_SLOT, `responsabilidade_${n}_nf.json`,
          arrayBufferToBase64(new TextEncoder().encode(json).buffer));
        const next = { ...entries };
        nfRespDirty[co].forEach(k => { if (local[k]) next[k] = local[k]; });
        nfRespByCo[co] = next;
        nfRespLoaded.add(co);
        console.log('[fretes] responsabilidade guardada', co, NF_RESP_SLOT, 'entries', n, 'changed', keys.length);
      } catch (err) {
        ok = false;
        keys.forEach(k => nfRespDirty[co].add(k));
        console.error('[fretes] guardar responsabilidade', co, err);
      }
    }
    const pending = Object.keys(nfRespDirty).some(c => nfRespDirty[c]?.size);
    setNfRespStatus(ok ? (pending ? 'A guardar…' : 'Guardado ✓') : 'Erro ao guardar — nova tentativa em 5 s', ok);
    if (!ok) nfRespTimer = setTimeout(() => { flushNfResp(); }, 5000);
    return ok;
  })();
  try { return await nfRespSaving; }
  finally {
    nfRespSaving = null;
    if (!nfRespTimer && Object.keys(nfRespDirty).some(c => nfRespDirty[c]?.size)) {
      nfRespTimer = setTimeout(() => { flushNfResp(); }, 0);
    }
  }
}

function devExplainNFs(list = currentNFs) {
  return (list || []).filter(x => x.devExplainFlag);
}

function devExpBadge(x) {
  if (!x?.devExplainFlag) return '';
  const resp = effectiveRespForNf(x.nf, x) || '';
  const txt = resp ? `↩ Dev.: ${resp}` : '↩ Dev. por explicar';
  return ` <span class="badge b-devexp${resp ? ' done' : ''}" data-devexp-nf="${fteEscAttr(x.nf)}" title="Devolução com ${x.nCte} CT-e distintos de valor igual — responsabilidade: ${nfRespLabel(resp)}">${txt}</span>`;
}

function devDeltaBadge(x) {
  if (!(num(x?.nDevDeltaCte) > 0 || x?.devDelta)) return '';
  return ` <span class="badge b-ok" title="${fteEscAttr(FTE_DEV_DELTA_NOTA)}">↩ Delta</span>`;
}

function refreshDevExpBadges(nf) {
  const x = currentNFs.find(n => String(n.nf) === String(nf));
  if (!x) return;
  document.querySelectorAll(`.b-devexp[data-devexp-nf="${CSS.escape(String(nf))}"]`).forEach(el => {
    el.outerHTML = devExpBadge(x).trim();
  });
}

function devExpTotals(list = devExplainNFs()) {
  const out = {};
  NF_RESP_OPTIONS.forEach(o => { out[o.value] = { label: o.label, n: 0, pago: 0, excesso: 0, ajuste: 0, valido: 0 }; });
  list.forEach(x => {
    const t = out[effectiveRespForNf(x.nf, x) || ''] || out[''];
    t.n++;
    t.pago += x.pago;
    t.excesso += x.diff;
    t.ajuste += num(x.ajusteDevolvido);
    t.valido += num(x.aceiteDevDelta);
  });
  return out;
}

function devExplainKpiHtml() {
  const list = devExplainNFs();
  if (!list.length) return '';
  const t = devExpTotals(list);
  return `<div class="kpi flag qz-kpi-filter" id="fte-devExpKpi" data-cte-goto="devexp" role="button" tabindex="0" title="Ver devoluções por explicar e indicar responsabilidade">
    <div class="label">Devolução — por explicar ↩</div><div class="value">${t[''].n} / ${list.length}</div>
    <div class="sub">Unilog ${t.Unilog.n} · ${fmtMoney(t.Unilog.excesso)} por aprovar · Delta ${t.Delta.n} · ${fmtMoney(t.Delta.valido)} válido</div></div>`;
}

function updateDevExpKpi() {
  const el = document.getElementById('fte-devExpKpi');
  if (!el) return;
  const html = devExplainKpiHtml();
  if (!html) return;
  el.outerHTML = html;
  document.getElementById('fte-devExpKpi')?.addEventListener('click', () => switchCteSub('devexp'));
}

function updateDevExpTabCount() {
  const el = $('devExpTabCount');
  if (!el) return;
  const list = devExplainNFs();
  const open = list.filter(x => !effectiveRespForNf(x.nf, x)).length;
  el.textContent = list.length ? `(${open}/${list.length})` : '';
}

function renderDevExpSummary() {
  const el = $('devExpSummary');
  if (!el) return;
  const t = devExpTotals();
  el.innerHTML = `<table class="cte-detail-table" style="max-width:520px"><thead><tr>
      <th>Responsabilidade</th><th class="right">NF</th><th class="right">Total pago</th><th class="right">Não esperado</th><th class="right">Válido</th>
    </tr></thead><tbody>${['Unilog', 'Delta', ''].map(k => `<tr>
      <td>${t[k].label}${k === 'Unilog' ? ' <span class="muted">(a reclamar)</span>' : ''}${k === 'Delta' ? ' <span class="muted">(fora do Δ)</span>' : ''}</td>
      <td class="right">${t[k].n}</td><td class="right">${fmtMoney(t[k].pago)}</td><td class="right">${fmtMoney(t[k].excesso)}</td><td class="right">${fmtMoney(t[k].valido)}</td>
    </tr>`).join('')}</tbody></table>`;
}

function updateDevExpCount() {
  const el = $('devExpCount');
  if (!el) return;
  const list = devExplainNFs();
  const open = list.filter(x => !effectiveRespForNf(x.nf, x)).length;
  el.textContent = list.length ? `${list.length} NF · ${open} por definir` : 'Nenhuma';
}

// ── Validação manual do custo adicional (OK / KO) — debounced autosave ──
const NF_OK_SLOT = 'fretes_nf_validacao';
const NF_OK_SAVE_DELAY_MS = 1000; // notas: debounce 800–1500ms; Validar/OK/KO grava já (flushNow)
/** co → { nfKey: { nf, verdict: ''|'ok'|'ko', ok, nota, updatedAt } } */
const nfOkByCo = {};
const nfOkLoaded = new Set();
const nfOkDirty = {};
let nfOkTimer = null;
let nfOkSaving = null;
let nfOkStatusTimer = null;
let unilogClaimSort = { col: 'diff', dir: -1 };
let unilogClaimFilter = 'all'; // all | ko | pend

function decodeNfOkRec(rec) {
  if (!rec?.file_data) return {};
  try {
    return JSON.parse(new TextDecoder().decode(base64ToArrayBuffer(rec.file_data)))?.entries || {};
  } catch (err) {
    console.warn('[fretes] validação custo parse', err);
    return {};
  }
}

function nfVerdictOf(entry) {
  if (!entry) return '';
  if (entry.verdict === 'ok' || entry.verdict === 'ko') return entry.verdict;
  if (entry.ok) return 'ok';
  return '';
}

function nfVerdictLabel(v) {
  if (v === 'ok') return 'OK';
  if (v === 'ko') return 'KO';
  if (v === 'parcial') return 'Validado parcial';
  return 'Por validar';
}

function verdictFromResp(resp) {
  if (resp === 'Delta') return 'ok';
  if (resp === 'Unilog') return 'ko';
  return '';
}

function respFromVerdict(verdict) {
  if (verdict === 'ok') return 'Delta';
  if (verdict === 'ko') return 'Unilog';
  return '';
}

/** Devolução ou reentrega: a culpa Delta/Unilog decide o OK/KO, como na lista de devoluções. */
function nfCulpaDrivesVerdict(x) {
  return !!(x && (x.temDevolucao || nfIsReentrega(x)));
}

/** Explicit OK/KO, or CT-e Validado/Rejeitado, or — for devolução e reentrega — Delta→OK e Unilog→KO. */
function effectiveVerdictForNf(nf, temDevolucao, rec) {
  const v = nfVerdictOf(getNfOk(nf));
  if (v) return v;
  const x = rec && rec.ctes ? rec : findNfRec(nf);
  const cteV = verdictFromCteValidacao(x);
  if (cteV) return cteV;
  const resp = effectiveRespForNf(nf, x);
  if (temDevolucao || nfCulpaDrivesVerdict(x) || resp === 'Delta') return verdictFromResp(resp);
  return '';
}

let _syncingVerdictResp = false;

/** Espelha responsabilidade da devolução ou reentrega nas caixas OK/KO (e grava). */
function syncVerdictFromResp(nf) {
  const x = (typeof currentNFs !== 'undefined' ? currentNFs : []).find(n => String(n.nf) === String(nf));
  if (!nfCulpaDrivesVerdict(x)) return false;
  const want = verdictFromResp(getNfResp(nf)?.resp);
  if (nfVerdictOf(getNfOk(nf)) === want) return false;
  _syncingVerdictResp = true;
  try { setNfOk(nf, { verdict: want }, { flushNow: true }); }
  finally { _syncingVerdictResp = false; }
  return true;
}

function syncAllDevRespVerdicts() {
  if (typeof currentNFs === 'undefined' || !currentNFs.length) return;
  let changed = false;
  currentNFs.forEach(x => {
    if (!nfCulpaDrivesVerdict(x)) return;
    if (syncVerdictFromResp(x.nf)) changed = true;
    const nota = String(getNfResp(x.nf)?.nota || '');
    if (nota && String(getNfOk(x.nf)?.nota || '') !== nota) {
      setNfOk(x.nf, { nota });
      changed = true;
    }
  });
  if (changed) currentNFs.forEach(settleAceite);
}

function normalizeCteValMap(ctes) {
  const out = {};
  if (!ctes || typeof ctes !== 'object') return out;
  Object.keys(ctes).forEach(k => {
    const c = ctes[k];
    if (!c || typeof c !== 'object') return;
    const validacao = c.validacao === 'validado' || c.validacao === 'rejeitado' ? c.validacao : '';
    const motivo = String(c.motivo || '');
    if (!validacao && !motivo.trim()) return;
    out[k] = {
      validacao,
      motivo,
      numCte: c.numCte != null ? String(c.numCte) : '',
      updatedAt: c.updatedAt || new Date().toISOString()
    };
  });
  return out;
}

function hasCteValData(entry) {
  return Object.keys(normalizeCteValMap(entry?.ctes)).length > 0;
}

function patchCteValPersist(nf, cteKey, patch, opts) {
  if (!nf || !cteKey) return;
  const cur = getNfOk(nf)?.ctes || {};
  const prev = cur[cteKey] || {};
  setNfOk(nf, { ctes: { [cteKey]: { ...prev, ...patch } } }, opts);
}

function normalizeNfOkEntry(e, nf) {
  const verdict = nfVerdictOf(e);
  return {
    nf: String(nf || e?.nf || ''),
    verdict,
    ok: verdict === 'ok',
    nota: e?.nota || '',
    ctes: normalizeCteValMap(e?.ctes),
    updatedAt: e?.updatedAt || new Date().toISOString()
  };
}

async function loadNfOk(co = fteCompany()) {
  try {
    const remote = decodeNfOkRec(await fetchExcelRecForCompany(co, NF_OK_SLOT, true));
    Object.keys(remote).forEach(k => { remote[k] = normalizeNfOkEntry(remote[k], remote[k]?.nf || k); });
    const local = nfOkByCo[co] || {};
    (nfOkDirty[co] || new Set()).forEach(k => { if (local[k]) remote[k] = local[k]; });
    nfOkByCo[co] = remote;
    nfOkLoaded.add(co);
  } catch (err) {
    console.warn('[fretes] load validação custo', co, err);
    if (!nfOkByCo[co]) nfOkByCo[co] = {};
  }
  return nfOkByCo[co];
}

function getNfOk(nf, co = fteCompany()) {
  return nfOkByCo[co]?.[normNFKey(nf)] || null;
}

function setNfOkStatus(msg, ok) {
  document.querySelectorAll('.fte-ok-status').forEach(el => {
    el.textContent = msg;
    el.style.color = ok === false ? '#b3261e' : 'var(--muted)';
  });
  clearTimeout(nfOkStatusTimer);
  if (ok) nfOkStatusTimer = setTimeout(() => setNfOkStatus('', null), 2500);
}

function setNfOk(nf, patch, opts) {
  const co = fteCompany();
  const k = normNFKey(nf);
  if (!k) return;
  const map = nfOkByCo[co] || (nfOkByCo[co] = {});
  const cur = normalizeNfOkEntry(map[k] || { nf: String(nf), verdict: '', nota: '', ctes: {} }, nf);
  const next = { ...cur, ...patch, nf: String(nf), updatedAt: new Date().toISOString() };
  if ('verdict' in patch) {
    next.verdict = patch.verdict === 'ok' || patch.verdict === 'ko' ? patch.verdict : '';
    next.ok = next.verdict === 'ok';
  } else if ('ok' in patch && !('verdict' in patch)) {
    next.verdict = patch.ok ? 'ok' : (cur.verdict === 'ko' ? 'ko' : '');
    next.ok = next.verdict === 'ok';
  }
  if ('ctes' in patch) next.ctes = normalizeCteValMap({ ...(cur.ctes || {}), ...patch.ctes });
  else next.ctes = cur.ctes || {};
  map[k] = next;
  (nfOkDirty[co] || (nfOkDirty[co] = new Set())).add(k);
  setNfOkStatus('A guardar…', null);
  clearTimeout(nfOkTimer);
  nfOkTimer = null;
  if (opts?.flushNow) flushNfOk();
  else nfOkTimer = setTimeout(() => { flushNfOk(); }, NF_OK_SAVE_DELAY_MS);
}

async function flushNfOk() {
  clearTimeout(nfOkTimer);
  nfOkTimer = null;
  if (nfOkSaving) await nfOkSaving;
  const cos = Object.keys(nfOkDirty).filter(co => nfOkDirty[co]?.size);
  if (!cos.length) return true;
  nfOkSaving = (async () => {
    let ok = true;
    for (const co of cos) {
      const keys = [...nfOkDirty[co]];
      nfOkDirty[co] = new Set();
      try {
        const entries = decodeNfOkRec(await fetchExcelRecForCompany(co, NF_OK_SLOT, true));
        Object.keys(entries).forEach(k => { entries[k] = normalizeNfOkEntry(entries[k], entries[k]?.nf || k); });
        const local = nfOkByCo[co] || {};
        keys.forEach(k => {
          const e = local[k] ? normalizeNfOkEntry(local[k], local[k].nf) : null;
          if (!e || (!nfVerdictOf(e) && !String(e.nota || '').trim() && !hasCteValData(e))) delete entries[k];
          else entries[k] = e;
        });
        const json = JSON.stringify({ version: 3, company: co, updatedAt: new Date().toISOString(), entries });
        const n = Object.keys(entries).length;
        await upsertExcelB64ForCompany(co, NF_OK_SLOT, `validacao_custo_${n}_nf.json`,
          arrayBufferToBase64(new TextEncoder().encode(json).buffer));
        const next = { ...entries };
        nfOkDirty[co].forEach(k => { if (local[k]) next[k] = local[k]; });
        nfOkByCo[co] = next;
        nfOkLoaded.add(co);
        console.log('[fretes] validação custo guardada', co, NF_OK_SLOT, 'entries', n, 'changed', keys.length);
      } catch (err) {
        ok = false;
        keys.forEach(k => nfOkDirty[co].add(k));
        console.error('[fretes] guardar validação custo', co, err);
      }
    }
    const pending = Object.keys(nfOkDirty).some(c => nfOkDirty[c]?.size);
    setNfOkStatus(ok ? (pending ? 'A guardar…' : 'Guardado ✓') : 'Erro ao guardar — nova tentativa em 5 s', ok);
    if (!ok) nfOkTimer = setTimeout(() => { flushNfOk(); }, 5000);
    return ok;
  })();
  try { return await nfOkSaving; }
  finally {
    nfOkSaving = null;
    if (!nfOkTimer && Object.keys(nfOkDirty).some(c => nfOkDirty[c]?.size)) {
      nfOkTimer = setTimeout(() => { flushNfOk(); }, 0);
    }
  }
}

function custoOkBadge(x) {
  if (x?.custoOk) {
    const nota = getNfOk(x.nf)?.nota || '';
    return ` <span class="badge b-ok" title="${fteEscAttr(nota ? 'OK: ' + nota : 'Custo válido — fora do não esperado')}">OK</span>`;
  }
  if (x?.verdictParcial) {
    return ` <span class="badge b-parcial" title="Validado parcial — CT-e rejeitados a enviar à Unilog">OK+KO</span>`;
  }
  if (x?.custoKo) {
    const nota = getNfOk(x.nf)?.nota || '';
    return ` <span class="badge b-flag" title="${fteEscAttr(nota ? 'KO: ' + nota : 'KO — a enviar à Unilog')}">KO</span>`;
  }
  return '';
}

function nfVerdictCellsHtml(nf, verdict) {
  const x = (typeof currentNFs !== 'undefined' ? currentNFs : []).find(n => String(n.nf) === String(nf));
  const v = verdict || effectiveVerdictForNf(nf, x?.temDevolucao, x);
  return `<td class="nf-verdict-cell"><input type="checkbox" class="nf-ok-chk" data-nf="${fteEscAttr(nf)}" data-verdict="ok"${v === 'ok' ? ' checked' : ''} title="OK — custo válido (devolução Delta)"></td>
    <td class="nf-verdict-cell"><input type="checkbox" class="nf-ok-chk" data-nf="${fteEscAttr(nf)}" data-verdict="ko"${v === 'ko' ? ' checked' : ''} title="KO — a reclamar Unilog"></td>`;
}

function onNfOkEdited(nf, refresh) {
  const x = currentNFs.find(n => String(n.nf) === String(nf));
  if (x) settleAceite(x);
  refreshOverchargeSurfaces();
  updateUnilogClaimTabCount();
  updateUnilogClaimKpi();
  if (refresh) {
    refreshCostView(nf);
    if (activeCteSub === 'unilog') renderUnilogClaimPanel();
    return;
  }
  const p = document.querySelector('.detail-row .nf-ok-motivo');
  if (p && x) p.innerHTML = `<strong>Análise:</strong> ${x.motivo}`;
}

function bindNfOkInputs(root) {
  if (!root) return;
  root.querySelectorAll('.nf-ok-chk').forEach(chk => {
    chk.addEventListener('click', e => e.stopPropagation());
    chk.addEventListener('change', () => {
      const wanted = chk.dataset.verdict || 'ok';
      const next = chk.checked ? wanted : '';
      setNfOk(chk.dataset.nf, { verdict: next }, { flushNow: true });
      const x = currentNFs.find(n => String(n.nf) === String(chk.dataset.nf));
      if (nfCulpaDrivesVerdict(x) && !_syncingVerdictResp) {
        const wantResp = respFromVerdict(next);
        if ((getNfResp(chk.dataset.nf)?.resp || '') !== wantResp) {
          _syncingVerdictResp = true;
          try { setNfResp(chk.dataset.nf, { resp: wantResp }); }
          finally { _syncingVerdictResp = false; }
        }
      }
      onNfOkEdited(chk.dataset.nf, true);
      if (x?.temDevolucao) {
        updateDevExpCount();
        renderDevExpSummary();
        updateDevExpKpi();
        updateDevExpTabCount();
        refreshDevExpBadges(chk.dataset.nf);
      }
    });
  });
  root.querySelectorAll('.nf-ok-nota').forEach(inp => {
    inp.addEventListener('click', e => e.stopPropagation());
    inp.addEventListener('input', () => {
      setNfOk(inp.dataset.nf, { nota: inp.value });
      onNfOkEdited(inp.dataset.nf, false);
    });
  });
}

function unilogClaimAmt(x) {
  return num(x?.diff) + num(x?.ajusteDevolvido);
}

/** NFs com custo ainda por aceitar (não OK) — a enviar à Unilog. KO fica no não esperado até o desconto ser aprovado; a devolução Unilog já aprovada conta em ajustes e continua nesta lista. */
function unilogClaimNFs(list = currentNFs) {
  return (list || []).filter(x => !isForaCobranca(x) && !x.custoOk && unilogClaimAmt(x) > 0.5);
}

function unilogClaimTotals(list = unilogClaimNFs()) {
  let ko = 0, pend = 0, koAmt = 0, pendAmt = 0;
  list.forEach(x => {
    const amt = unilogClaimAmt(x);
    if (x.custoKo) { ko++; koAmt += amt; }
    else { pend++; pendAmt += amt; }
  });
  return { n: list.length, ko, pend, koAmt, pendAmt, amt: koAmt + pendAmt };
}

function unilogClaimKpiHtml() {
  const t = unilogClaimTotals();
  if (!t.n) return '';
  return `<div class="kpi flag qz-kpi-filter" id="fte-unilogClaimKpi" data-cte-goto="unilog" role="button" tabindex="0" title="Lista de custos não validados pela Delta — a enviar / reclamar à Unilog">
    <div class="label">A enviar Unilog ✉</div><div class="value">${t.ko} KO</div>
    <div class="sub">${fmtMoney(t.koAmt)} · por validar ${t.pend} · ${fmtMoney(t.pendAmt)}</div></div>`;
}

function updateUnilogClaimKpi() {
  const el = document.getElementById('fte-unilogClaimKpi');
  const html = unilogClaimKpiHtml();
  if (!el && !html) return;
  if (!html) { el?.remove(); return; }
  if (el) {
    el.outerHTML = html;
  } else if ($('kpis')) {
    $('kpis').insertAdjacentHTML('beforeend', html);
  }
  document.getElementById('fte-unilogClaimKpi')?.addEventListener('click', () => switchCteSub('unilog'));
}

function updateUnilogClaimTabCount() {
  const el = $('unilogClaimTabCount');
  if (!el) return;
  const t = unilogClaimTotals();
  el.textContent = t.n ? `(${t.ko}/${t.n})` : '';
}

const UNILOG_CLAIM_COLUMNS = [
  { key: 'nf', label: 'Nota Fiscal', type: 'string' },
  { key: 'dtNF', label: 'Data NF', type: 'date' },
  { key: 'cliente', label: 'Cliente', type: 'string' },
  { key: 'transportador', label: 'Transportador', type: 'string' },
  { key: 'modalidade', label: 'Modal.', type: 'string' },
  { key: 'pago', label: 'Pago', type: 'number', right: true },
  { key: 'esperado', label: 'Esperado', type: 'number', right: true },
  { key: 'diff', label: 'Não esperado', type: 'number', right: true },
  { key: 'verdictLabel', label: 'Validação', type: 'string' },
  { key: 'nota', label: 'Observação', type: 'string' },
  { key: 'motivoCte', label: 'Motivo Unilog', type: 'string' },
  { key: 'custoOk', label: 'OK', type: 'number', right: true },
  { key: 'custoKo', label: 'KO', type: 'number', right: true }
];

function unilogClaimRowData(x) {
  const e = getNfOk(x.nf);
  const v = effectiveVerdictForNf(x.nf, x.temDevolucao, x);
  return {
    x, nf: x.nf, dtNF: x.dtNF, cliente: x.cliente || '', transportador: x.transportador || '',
    modalidade: x.modalidade || '', pago: x.pago, esperado: x.esperado, diff: unilogClaimAmt(x),
    verdict: v, verdictLabel: nfVerdictLabel(v), nota: e?.nota || '',
    motivoCte: cteMotivoSortKey(x),
    custoOk: x.custoOk || 0, custoKo: x.custoKo || 0
  };
}

function renderUnilogClaimPanel() {
  const body = $('unilogClaimTableBody');
  if (!body) return;
  const co = fteCompany();
  if (!nfOkLoaded.has(co)) {
    loadNfOk(co).then(() => {
      if (fteCompany() !== co) return;
      syncAllDevRespVerdicts();
      (currentNFs || []).forEach(settleAceite);
      currentSummary = computeSummary(currentNFs, currentSummary?.fileName || '');
      renderUnilogClaimPanel();
      updateUnilogClaimKpi();
      updateUnilogClaimTabCount();
      if ($('kpis')) renderAll();
    });
  }
  renderSortableHead('unilogClaimTableHead', UNILOG_CLAIM_COLUMNS, unilogClaimSort, renderUnilogClaimPanel);
  let list = unilogClaimNFs();
  if (unilogClaimFilter === 'ko') list = list.filter(x => x.custoKo);
  else if (unilogClaimFilter === 'pend') list = list.filter(x => !x.custoKo);
  const qUni = cteNfSearchQuery();
  if (qUni) list = list.filter(x => nfMatchesCteSearch(x, qUni));
  const rows = sortRows(list.map(unilogClaimRowData), UNILOG_CLAIM_COLUMNS, unilogClaimSort);
  const t = unilogClaimTotals();
  const countEl = $('unilogClaimCount');
  if (countEl) countEl.textContent = `${t.ko} KO · ${t.pend} por validar · ${fmtMoney(t.amt)}`;
  document.querySelectorAll('[data-unilog-filter]').forEach(btn => {
    btn.classList.toggle('active', btn.dataset.unilogFilter === unilogClaimFilter);
  });
  if (!rows.length) {
    body.innerHTML = `<tr><td colspan="${UNILOG_CLAIM_COLUMNS.length}" class="empty">Nada a enviar — sem custos não esperados por validar/KO.</td></tr>`;
    return;
  }
  body.innerHTML = rows.map(r => `<tr class="row-clickable" data-nf="${fteEscAttr(r.nf)}">
    <td>${r.nf}${custoOkBadge(r.x)}</td>
    <td>${fmtDate(r.dtNF)}</td>
    <td>${r.cliente || '-'}</td>
    <td>${r.transportador || '-'}</td>
    <td>${r.modalidade || '-'}</td>
    <td class="right">${fmtMoney(r.pago)}</td>
    <td class="right">${fmtMoney(r.esperado)}</td>
    <td class="right" style="color:#b3261e">${fmtMoney(r.diff)}</td>
    <td>${r.verdictLabel}</td>
    <td><input type="text" class="nf-ok-nota" data-nf="${fteEscAttr(r.nf)}" value="${fteEscAttr(r.nota)}" placeholder="Observação NF…"></td>
    <td>${cteMotivoStackHtml(r.x, { onlyRejeitado: true })}</td>
    ${nfVerdictCellsHtml(r.nf, r.verdict)}
  </tr>`).join('');
  bindNfOkInputs(body);
  bindCteValInputs(body);
  body.querySelectorAll('tr.row-clickable').forEach(tr => {
    tr.addEventListener('click', e => {
      if (e.target.closest('input,label,button,select,textarea')) return;
      $('searchNF').value = tr.dataset.nf;
      switchCteSub('detalhe');
      renderTable();
      $('nfTable')?.scrollIntoView({ behavior: 'smooth' });
    });
  });
}

function exportUnilogClaimWorkbook() {
  let list = unilogClaimNFs().slice();
  if (unilogClaimFilter === 'ko') list = list.filter(x => x.custoKo);
  else if (unilogClaimFilter === 'pend') list = list.filter(x => !x.custoKo);
  list.sort((a, b) => b.diff - a.diff);
  if (!list.length) { fteToast('Sem NFs para exportar nesta vista.'); return; }
  const rows = list.map(x => {
    const e = getNfOk(x.nf);
    return {
      'Nota Fiscal': x.nf,
      'Data NF': x.dtNF ? new Date(x.dtNF) : '',
      'Cliente': x.cliente || '',
      'Transportador': x.transportador || '',
      'Modalidade': x.modalidade || '',
      'Pago': x.pago,
      'Esperado': x.esperado,
      'Não esperado': x.diff,
      'Validação': nfVerdictLabel(nfVerdictOf(e) || effectiveVerdictForNf(x.nf, x.temDevolucao, x)),
      'Observação': e?.nota || '',
      'Motivo Unilog': billedCtesOf(x).filter(c => String(c.motivoUnilog || '').trim() || cteValidacaoOf(c) === 'rejeitado')
        .map(c => `${c.numCte || ''}: ${String(c.motivoUnilog || '').trim() || (cteValidacaoOf(c) === 'rejeitado' ? 'Rejeitado' : '')}`).join(' | '),
      'Estado NF': (statusMeta[x.status] || {}).label || x.status,
      'Motivo': x.motivo || ''
    };
  });
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), 'A enviar Unilog');
  downloadWorkbook(wb, `Delta_a_enviar_Unilog_${new Date().toISOString().slice(0, 10)}.xlsx`);
  fteToast(`${list.length} NF exportadas (a enviar Unilog).`);
}

function refreshOverchargeSurfaces() {
  try {
    updateOverchargeTabCount();
    if (activeCteSub === 'overcharge') renderOverchargePanel();
  } catch (err) {
    console.warn('[fretes] refreshOverchargeSurfaces', err);
  }
}

function refreshCostView(reopenNf) {
  if (typeof currentNFs === 'undefined' || !currentNFs.length) return;
  currentSummary = computeSummary(currentNFs, currentSummary?.fileName || '');
  refreshOverchargeSurfaces();
  renderAll();
  if (reopenNf && typeof reopenNfDetail === 'function') reopenNfDetail(reopenNf);
}

function onNfRespEdited(nf) {
  if (!_syncingVerdictResp) syncVerdictFromResp(nf);
  const x = currentNFs.find(n => String(n.nf) === String(nf));
  if (x) settleAceite(x);
  updateDevExpCount();
  renderDevExpSummary();
  updateDevExpKpi();
  updateDevExpTabCount();
  refreshDevExpBadges(nf);
  updateUnilogClaimTabCount();
  updateUnilogClaimKpi();
  refreshCostView(nf);
}

function nfRespSelectHtml(nf, resp) {
  return `<select class="nf-resp-sel" data-nf="${fteEscAttr(nf)}">${NF_RESP_OPTIONS.map(o =>
    `<option value="${o.value}"${o.value === (resp || '') ? ' selected' : ''}>${o.label}</option>`).join('')}</select>`;
}

function nfRespNotaHtml(nf, nota) {
  return `<input type="text" class="nf-resp-nota" data-nf="${fteEscAttr(nf)}" value="${fteEscAttr(nota)}" placeholder="Explicação…">`;
}

function bindNfRespInputs(root) {
  root.querySelectorAll('.nf-resp-sel').forEach(sel => {
    sel.addEventListener('click', e => e.stopPropagation());
    sel.addEventListener('change', () => {
      setNfResp(sel.dataset.nf, { resp: sel.value }, { flushNow: true });
      const nota = String(getNfResp(sel.dataset.nf)?.nota || '');
      if (nota && String(getNfOk(sel.dataset.nf)?.nota || '') !== nota) {
        setNfOk(sel.dataset.nf, { nota }, { flushNow: true });
      }
      onNfRespEdited(sel.dataset.nf);
    });
  });
  root.querySelectorAll('.nf-resp-nota').forEach(inp => {
    inp.addEventListener('click', e => e.stopPropagation());
    inp.addEventListener('input', () => {
      setNfResp(inp.dataset.nf, { nota: inp.value });
      setNfOk(inp.dataset.nf, { nota: inp.value });
    });
    inp.addEventListener('blur', () => {
      flushNfResp();
      flushNfOk();
    });
  });
}

const DEV_EXP_COLUMNS = [
  { key: 'nf', label: 'Nota Fiscal', type: 'string' },
  { key: 'dtNF', label: 'Data NF', type: 'date' },
  { key: 'cliente', label: 'Cliente', type: 'string' },
  { key: 'transportador', label: 'Transportador', type: 'string' },
  { key: 'ctesTxt', label: 'CT-e (pago)', type: 'string' },
  { key: 'nCte', label: 'Qtd CT-e', type: 'number', right: true },
  { key: 'pago', label: 'Total pago', type: 'number', right: true },
  { key: 'esperado', label: 'Esperado', type: 'number', right: true, title: '6% com impostos, mais frete mínimo e TDE.' },
  { key: 'aceiteDevDelta', label: 'Válido', type: 'number', right: true, title: 'Excedente com responsabilidade Delta — fora da diferença' },
  { key: 'diff', label: 'Não esperado', type: 'number', right: true, title: 'Pago − esperado − adicionais válidos' },
  { key: 'respLabel', label: 'Responsabilidade', type: 'string' },
  { key: 'nota', label: 'Nota', type: 'string' }
];

function devExpRowData(x) {
  const e = getNfResp(x.nf);
  const resp = effectiveRespForNf(x.nf, x);
  return {
    x, nf: x.nf, dtNF: x.dtNF, cliente: x.cliente || '', transportador: x.transportador || '',
    ctesTxt: (x.ctes || []).map(c => `${c.numCte || '-'}: ${fmtMoney(num(c.pago))}${c.devolucao ? ' (dev.)' : ''}${isCteDevDeltaOk(c.numCte) ? ' Δ' : ''}`).join(' · '),
    nCte: x.nCte, pago: x.pago, esperado: x.esperado, diff: x.diff, aceiteDevDelta: num(x.aceiteDevDelta),
    resp, respLabel: nfRespLabel(resp), nota: e?.nota || (nfDevDeltaHits(x).length ? FTE_DEV_DELTA_NOTA : '')
  };
}

function renderDevExplainPanel() {
  const body = $('devExpTableBody');
  if (!body) return;
  const co = fteCompany();
  if (!nfRespLoaded.has(co) || !nfOkLoaded.has(co)) {
    Promise.all([loadNfResp(co), loadNfOk(co)]).then(() => {
      if (fteCompany() !== co) return;
      if (typeof currentNFs !== 'undefined' && currentNFs.length) {
        syncAllDevRespVerdicts();
        currentNFs.forEach(settleAceite);
        currentSummary = computeSummary(currentNFs, currentSummary?.fileName || '');
      }
      renderDevExplainPanel();
      updateDevExpKpi();
      updateDevExpTabCount();
      if ($('kpis')) renderAll();
    });
  }
  renderSortableHead('devExpTableHead', DEV_EXP_COLUMNS, devExpSort, renderDevExplainPanel);
  const qDev = cteNfSearchQuery();
  const rows = sortRows(
    devExplainNFs().filter(x => nfMatchesCteSearch(x, qDev)).map(devExpRowData),
    DEV_EXP_COLUMNS, devExpSort
  );
  updateDevExpCount();
  renderDevExpSummary();
  if (!rows.length) {
    body.innerHTML = `<tr><td colspan="${DEV_EXP_COLUMNS.length}" class="empty">Nenhuma devolução com CT-e distintos de valor igual.</td></tr>`;
    return;
  }
  body.innerHTML = rows.map(r => `<tr class="row-clickable" data-nf="${fteEscAttr(r.nf)}">
      <td>${r.nf}${qzDupBadge(r.x)}${overchargeBadge(r.x)}</td><td>${fmtDate(r.dtNF)}</td>
      <td>${r.cliente || '-'}</td><td>${r.transportador || '-'}</td>
      <td style="font-size:11px">${r.ctesTxt || '-'}</td>
      <td class="right">${r.nCte}</td>
      <td class="right">${fmtMoney(r.pago)}</td>
      <td class="right">${fmtMoney(r.esperado)}</td>
      <td class="right" style="color:${r.diff > 0.5 ? '#b3261e' : 'inherit'}">${fmtMoney(r.diff)}</td>
      <td>${nfRespSelectHtml(r.nf, r.resp)}</td>
      <td>${nfRespNotaHtml(r.nf, r.nota)}</td>
    </tr>`).join('');
  bindNfRespInputs(body);
  body.querySelectorAll('tr.row-clickable').forEach(tr => {
    tr.addEventListener('click', e => {
      if (e.target.closest('select,input')) return;
      $('searchNF').value = tr.dataset.nf;
      switchCteSub('detalhe');
      renderTable();
      $('nfTable')?.scrollIntoView({ behavior: 'smooth' });
    });
  });
}

function devExpExportRows(list) {
  return list.map(x => {
    const r = devExpRowData(x);
    return {
      'Nota Fiscal': r.nf,
      'Data NF': parseCteDateValue(r.dtNF) || (r.dtNF ? new Date(r.dtNF) : ''),
      'Cliente': r.cliente,
      'Transportador': r.transportador,
      'CT-e (pago)': (x.ctes || []).map(c => `${c.numCte || '-'}: ${num(c.pago).toFixed(2)}${c.devolucao ? ' (dev.)' : ''}`).join('; '),
      'Qtd CT-e': r.nCte,
      'Total pago': r.pago,
      'Esperado': r.esperado,
      'Excesso': r.diff,
      'Responsabilidade': r.respLabel,
      'Nota': r.nota,
      'CT-e em 2 quinzenas': x.qzDupCount || 0
    };
  });
}

function exportDevExplainWorkbook() {
  const list = sortRows(devExplainNFs().map(devExpRowData), DEV_EXP_COLUMNS, devExpSort).map(r => r.x);
  if (!list.length) { fteToast('Sem devoluções por explicar.'); return; }
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(devExpExportRows(list)), 'Devolução por explicar');
  downloadWorkbook(wb, `Devolucao_por_explicar_${fteCompany()}_${new Date().toISOString().slice(0, 10)}.xlsx`);
  fteToast(`${list.length} NF exportadas (devolução por explicar).`);
}

let devDeltaCteSort = { col: 'pago', dir: -1 };
const DEV_DELTA_CTE_COLUMNS = [
  { key: 'nf', label: 'Nota Fiscal', type: 'string' },
  { key: 'numCte', label: 'Nº CT-e', type: 'string' },
  { key: 'dtCte', label: 'Data CT-e', type: 'date' },
  { key: 'pago', label: 'Pago', type: 'number', right: true },
  { key: 'aceite', label: 'Válido (Delta)', type: 'number', right: true, title: 'Excedente aceite nesta NF como devolução responsabilidade Delta' },
  { key: 'respLabel', label: 'Responsabilidade', type: 'string' },
  { key: 'estado', label: 'Estado NF', type: 'string' }
];

function devDeltaCteRows(list = currentNFs) {
  const rows = [];
  (list || []).forEach(x => {
    if (isForaCobranca(x)) return;
    nfDevDeltaHits(x).forEach(c => {
      rows.push({
        x,
        nf: x.nf,
        numCte: String(c.numCte || ''),
        dtCte: c.dtCte || x.dtNF,
        pago: num(c.pago),
        aceite: num(x.aceiteDevDelta),
        respLabel: nfRespLabel(effectiveRespForNf(x.nf, x) || 'Delta'),
        estado: (statusMeta[x.status] || {}).label || x.status
      });
    });
  });
  return rows;
}

function renderDevDeltaCteBox() {
  const el = $('devDeltaBox');
  if (!el) return;
  const qDelta = cteNfSearchQuery();
  const raw = devDeltaCteRows().filter(r => nfMatchesCteSearch(r, qDelta));
  const rows = sortRows(raw, DEV_DELTA_CTE_COLUMNS, devDeltaCteSort);
  const nfs = new Set(rows.map(r => String(r.nf)));
  const aceiteTot = [...nfs].reduce((s, nf) => s + num(findNfRec(nf)?.aceiteDevDelta), 0);
  const pagoTot = rows.reduce((s, r) => s + num(r.pago), 0);
  el.innerHTML = `<div class="section-title" style="margin-top:12px;">Devoluções Delta reconhecidas <span class="muted" style="font-weight:400;">${rows.length} CT-e · ${nfs.size} NF · pago ${fmtMoney(pagoTot)} · válido ${fmtMoney(aceiteTot)}</span></div>
    <p class="anomaly-help">CT-e de retorno com <strong>responsabilidade Delta</strong> (ajuste permanente, match por Nº CT-e). Custo válido: entram em adicionais / aceite e saem de «Não esperado», «A enviar Unilog» e «Possível cobrança a mais». Não são CT-e inválidos Unilog. CT-e extra da mesma NF não ficam automaticamente OK.</p>
    <div class="tbl-wrap" style="max-height:280px;">
      <table id="fte-devDeltaCteTable" data-managed-sort="fretes">
        <thead><tr id="fte-devDeltaCteTableHead"></tr></thead>
        <tbody id="fte-devDeltaCteTableBody"></tbody>
      </table>
    </div>`;
  renderSortableHead('devDeltaCteTableHead', DEV_DELTA_CTE_COLUMNS, devDeltaCteSort, renderDevDeltaCteBox);
  const body = $('devDeltaCteTableBody');
  if (!body) return;
  if (!rows.length) {
    body.innerHTML = `<tr><td colspan="${DEV_DELTA_CTE_COLUMNS.length}" class="empty">Nenhum dos 6 CT-e Delta reconhecidos neste pack.</td></tr>`;
    return;
  }
  body.innerHTML = rows.map(r => `<tr class="row-clickable" data-nf="${fteEscAttr(r.nf)}">
      <td>${r.nf}${devDeltaBadge(r.x)}${custoOkBadge(r.x)}</td>
      <td>${r.numCte || '-'}</td>
      <td>${fmtDate(r.dtCte)}</td>
      <td class="right">${fmtMoney(r.pago)}</td>
      <td class="right">${fmtMoney(r.aceite)}</td>
      <td>${r.respLabel}</td>
      <td>${r.estado}</td>
    </tr>`).join('');
  body.querySelectorAll('tr.row-clickable').forEach(tr => {
    tr.addEventListener('click', () => {
      $('searchNF').value = tr.dataset.nf;
      switchCteSub('detalhe');
      renderTable();
      $('nfTable')?.scrollIntoView({ behavior: 'smooth' });
    });
  });
}

function renderAnomaliesPanel() {
  const section = $('anomaliesSection');
  const hint = $('anomaliesHint');
  if (!section || !hint) return;

  const s = currentSummary;
  if (!s?.sapLoaded) {
    hint.style.display = currentNFs.length ? 'block' : 'none';
    const body = $('anomaliesTableBody');
    if (body && currentNFs.length) {
      body.innerHTML = '<tr><td colspan="10" class="empty">Carrega o Excel SAP para detectar anomalias.</td></tr>';
    }
    const countEl = $('anomaliesCount');
    if (countEl) countEl.textContent = '';
    return;
  }

  hint.style.display = 'none';

  const qAnom = cteNfSearchQuery();
  const anomalies = getSapAnomalies(currentNFs).filter(x => nfMatchesCteSearch(x, qAnom));
  const countEl = $('anomaliesCount');
  if (countEl) {
    countEl.textContent = anomalies.length
      ? `${anomalies.length} anomalia(s) em aberto`
      : 'Nenhuma em aberto';
  }

  const body = $('anomaliesTableBody');
  if (!body) return;

  if (!anomalies.length) {
    body.innerHTML = '<tr><td colspan="10" class="empty">Nenhuma anomalia SAP em aberto. As NF já descontadas pela Unilog estão nos ajustes de cobrança.</td></tr>';
    return;
  }

  body.innerHTML = anomalies.map(x => {
    const meta = statusMeta[x.status] || {};
    enrichNF(x);
    return `<tr class="row-clickable nf-sap-missing" data-nf="${x.nf}">
      <td>${x.nf}${cobrancaBadge(x)}</td>
      <td>${x.cliente || '-'}</td>
      <td>${fmtDate(x.dtNF)}</td>
      <td class="right">${fmtMoney(x.valorUnilog ?? x.valorNF)}</td>
      <td>${x.transportador}</td>
      <td class="right">${x.nCte > 1 ? `<strong>${x.nCte}</strong>` : x.nCte}</td>
      <td class="right">${fmtMoney(x.pago)}</td>
      <td><span class="badge ${meta.cls}">${meta.label}</span></td>
      <td>${x.sapAnomalyType || SAP_ANOMALY_TYPE}</td>
      <td class="anomaly-reason">${x.sapAnomalyReason || buildSapMissingReason(x)}</td>
    </tr>`;
  }).join('');

  body.querySelectorAll('tr.row-clickable').forEach(tr => {
    tr.addEventListener('click', () => {
      $('searchNF').value = tr.dataset.nf;
      if ($('filterSapMissing')) $('filterSapMissing').checked = true;
      switchCteSub('detalhe');
      renderTable();
      $('nfTable')?.scrollIntoView({ behavior: 'smooth' });
    });
  });

  const exportBtn = $('exportAnomaliesBtn');
  if (exportBtn && !exportBtn._bound) {
    exportBtn._bound = true;
    exportBtn.addEventListener('click', () => {
      const list = getSapAnomalies(currentNFs);
      if (!list.length) { fteToast('Sem anomalias SAP para exportar.'); return; }
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(list.map(anomalyExportRow)), 'Anomalias SAP');
      downloadWorkbook(wb, `Anomalias_SAP_${new Date().toISOString().slice(0, 10)}.xlsx`);
      fteToast('Anomalias SAP exportadas.');
    });
  }
  fteEnableDomSort(body);
}

/** NFs eliminadas da cobrança (transferências / CT-e inválidos totais). */
function errosRetiradosNFs(list = currentNFs) {
  return (list || []).filter(x => x.cobrancaExcluir);
}

/**
 * Linhas da aba «CT-e não validados…»: 1 linha por Nº CT-e da lista oficial Unilog
 * (valor Total Fatura revisada s/ imp.) + transferências (NF) em bloco separado.
 * NF é coluna extra — não colapsa nem conta por NF (o mesmo CT-e pode estar em 2 NF).
 */
function errosRetiradosRows(list = currentNFs) {
  const rows = [];
  const cteMeta = {};
  (list || []).forEach(x => {
    enrichNF(x);
    const isTransf = isNfTransferencia(x);
    (x.ctes || []).forEach(c => {
      if (isTransf) return;
      if (!(c.cobrancaExcluir || isCteInvalidUnilog(c.numCte))) return;
      const cteKey = normCteExclKey(c.numCte) || qzCteNumKey(c);
      if (!cteKey) return;
      if (!cteMeta[cteKey]) {
        cteMeta[cteKey] = {
          nf: x.nf,
          nfs: x.nf ? [String(x.nf)] : [],
          cliente: x.cliente || '',
          dtNF: x.dtNF,
          dtCte: c.dtCte || null,
          valorNF: x.valorUnilog ?? x.valorNF,
          transportador: x.transportador || '',
          status: x.status,
          mesRef: x.mesRef
        };
      } else {
        const m = cteMeta[cteKey];
        if (x.nf && !m.nfs.includes(String(x.nf))) m.nfs.push(String(x.nf));
        if (!m.dtCte && c.dtCte) m.dtCte = c.dtCte;
      }
    });
    if (isTransf && x.cobrancaExcluir) {
      rows.push({
        tipo: 'nf',
        nf: x.nf,
        numCte: '',
        cliente: x.cliente || '',
        dtNF: x.dtNF,
        dtCte: null,
        valorNF: x.valorUnilog ?? x.valorNF,
        transportador: x.transportador || '',
        freteSemImp: num(x.pago) / CTE_TAX_GROSSUP,
        impostos: num(x.pago) - num(x.pago) / CTE_TAX_GROSSUP,
        pagoRetirado: num(x.pago),
        motivo: x.cobrancaMotivo || 'Transferência — nunca paga (fora dos ajustes de cobrança)',
        status: x.status,
        mesRef: x.mesRef,
        foraPack: false
      });
    }
  });
  const seenCte = new Set();
  if (!fteAjustesDfb()) return rows;
  Object.keys(FTE_UNILOG_INVALID_NET).forEach(rawKey => {
    const cteKey = normCteExclKey(rawKey) || rawKey;
    if (!cteKey || seenCte.has(cteKey)) return;
    seenCte.add(cteKey);
    const net = cteUnilogInvalidNet(cteKey);
    const split = cteFreteImpostosSplit(net * CTE_TAX_GROSSUP);
    const m = cteMeta[cteKey] || {};
    const nfs = (m.nfs && m.nfs.length) ? m.nfs : (m.nf ? [String(m.nf)] : []);
    rows.push({
      tipo: 'cte',
      nf: nfs.join(', ') || '',
      numCte: cteKey,
      cliente: m.cliente || '',
      dtNF: m.dtNF,
      dtCte: m.dtCte || null,
      valorNF: m.valorNF,
      transportador: m.transportador || '',
      freteSemImp: split.frete,
      impostos: split.impostos,
      pagoRetirado: split.total,
      motivo: nfs.length ? 'CT-e não validado/aprovado pela Unilog' : 'CT-e Unilog (sem linha no pack quinzenal)',
      status: m.status,
      mesRef: m.mesRef,
      foraPack: !nfs.length
    });
  });
  return rows;
}

function errosRetiradosTotals(rows = errosRetiradosRows()) {
  const cte = rows.filter(r => r.tipo === 'cte');
  const nf = rows.filter(r => r.tipo === 'nf');
  const sum = (arr, k) => arr.reduce((s, r) => s + num(r[k]), 0);
  return {
    n: rows.length,
    nCte: cte.length,
    nNf: nf.length,
    pago: sum(rows, 'pagoRetirado'),
    pagoCte: sum(cte, 'pagoRetirado'),
    freteCte: sum(cte, 'freteSemImp'),
    impCte: sum(cte, 'impostos'),
    pagoNf: sum(nf, 'pagoRetirado'),
    freteNf: sum(nf, 'freteSemImp')
  };
}

function updateErrosRetiradosTabCount() {
  const el = $('errosRetTabCount');
  if (!el) return;
  const n = fteAjustesDfb()
    ? FTE_COBRANCA_EXCL_CTE.size
    : errosRetiradosRows().filter(r => r.tipo === 'cte').length;
  el.textContent = n ? `(${n})` : '';
}

function errosRetExportRow(r) {
  const meta = statusMeta[r.status] || {};
  return {
    'Tipo': r.tipo === 'cte' ? 'Ajuste — CT-e Unilog' : 'Transferência (nunca paga)',
    'Nº CT-e': r.numCte || '',
    'Nota Fiscal': r.nf,
    'Motivo': r.motivo || '',
    'Cliente (Unilog)': r.cliente || '',
    'Data NF': r.dtNF ? new Date(r.dtNF) : '',
    'Data CT-e': r.dtCte ? new Date(r.dtCte) : '',
    'Valor NF (Unilog)': r.valorNF,
    'Transportador': r.transportador || '',
    'Frete (sem imp.)': r.freteSemImp,
    'Impostos 11,25%': r.impostos,
    'Total retirado (c/ imp.)': r.pagoRetirado,
    'Estado frete': meta.label || r.status || ''
  };
}

function errosRetRowHtml(r) {
  const meta = statusMeta[r.status] || {};
  const cteCell = r.numCte || (r.tipo === 'nf' ? '—' : '-');
  const nfClick = String(r.nf || '').split(',')[0].trim();
  const nfCell = r.nf || '—';
  const first = r.tipo === 'cte'
    ? `<td>${cteCell}</td><td>${nfCell}</td>`
    : `<td>${nfCell}</td><td>${cteCell}</td>`;
  return `<tr class="row-clickable" data-nf="${fteEscAttr(nfClick)}" data-cte="${fteEscAttr(r.numCte || '')}">
    ${first}
    <td>${fteEscAttr(r.motivo || '')}</td>
    <td>${r.cliente || '-'}</td>
    <td>${fmtDate(r.dtCte || r.dtNF)}</td>
    <td class="right">${r.valorNF != null && r.valorNF !== '' ? fmtMoney(r.valorNF) : '—'}</td>
    <td>${r.transportador || '-'}</td>
    <td class="right">${fmtMoney(r.freteSemImp)}</td>
    <td class="right">${fmtMoney(r.impostos)}</td>
    <td class="right"><strong>${fmtMoney(r.pagoRetirado)}</strong></td>
    <td><span class="badge ${meta.cls || 'b-low'}">${meta.label || (r.tipo === 'cte' ? 'CT-e' : 'NF')}</span></td>
  </tr>`;
}

function bindErrosRetRowClicks(body) {
  body?.querySelectorAll('tr.row-clickable').forEach(tr => {
    tr.addEventListener('click', () => {
      const nf = tr.dataset.nf;
      if (!nf) return;
      const search = $('searchNF');
      if (search) search.value = nf;
      switchCteSub('detalhe');
      renderTable();
      $('nfTable')?.scrollIntoView({ behavior: 'smooth' });
    });
  });
}

function renderErrosRetiradosPanel() {
  updateErrosRetiradosTabCount();
  const cteBody = $('errosRetCteBody') || $('errosRetTableBody');
  const transfBody = $('errosRetTransfBody');
  const countEl = $('errosRetCount');
  if (!cteBody) return;

  const help = document.querySelector('#fte-cte-sub-errosret .anomaly-help');
  if (help) {
    help.innerHTML = fteAjustesDfb()
      ? `Os <strong>${FTE_COBRANCA_EXCL_CTE.size} CT-e já aceites pela Unilog</strong> foram faturados e vão ser <strong>abatidos</strong> — <strong>1 linha por Nº CT-e</strong> (as NF podem repetir). Este subtotal é o <strong>ajuste de cobrança</strong> (${fmtMoney(FTE_UNILOG_INVALID_NET_TOTAL)} s/ imp. / ${fmtMoney(FTE_UNILOG_INVALID_GROSS_TOTAL)} c/ imp.). Os <strong>duplicados</strong> das quinzenas também entram a abater. A <strong>TDE por cobrar</strong> entra a favor da Unilog e abate o valor do ajuste. As <strong>transferências</strong> (NF 4555/4557/4558/4559/4560) <strong>nunca foram pagas</strong>: ficam no bloco de baixo só para auditoria e <strong>não entram nos ajustes</strong>.`
      : 'A Q-BRASIL não usa a lista de ajustes da DFB. Aqui só entram descontos fechados desta empresa. Ainda não há nenhum.';
  }

  const all = errosRetiradosRows();
  const qErr = cteNfSearchQuery();
  const shown = qErr ? all.filter(r => nfMatchesCteSearch(r, qErr)) : all;
  const ctes = shown.filter(r => r.tipo === 'cte').slice().sort((a, b) => num(b.pagoRetirado) - num(a.pagoRetirado));
  const transfs = shown.filter(r => r.tipo === 'nf').slice().sort((a, b) => num(b.pagoRetirado) - num(a.pagoRetirado));
  const t = errosRetiradosTotals(shown);
  if (countEl) {
    countEl.textContent = t.nCte
      ? `${t.nCte} CT-e ajuste · ${fmtMoney(t.freteCte)} s/ imp. · ${fmtMoney(t.pagoCte)} c/ imp.${t.nNf ? ` · ${t.nNf} transf. nunca pagas (fora do ajuste)` : ''}`
      : 'Nenhuma';
  }

  const cteCount = $('errosRetCteCount');
  if (cteCount) {
    cteCount.textContent = t.nCte
      ? `${t.nCte} CT-e a abater · ${fmtMoney(t.freteCte)} sem imposto · ${fmtMoney(t.pagoCte)} c/ impostos`
      : 'Nenhum';
  }
  const transfCount = $('errosRetTransfCount');
  if (transfCount) {
    transfCount.textContent = t.nNf ? `${t.nNf} NF nunca pagas · ${fmtMoney(t.pagoNf)} (fora do ajuste)` : 'Nenhuma';
  }

  cteBody.innerHTML = ctes.length
    ? ctes.map(errosRetRowHtml).join('')
    : '<tr><td colspan="11" class="empty">Nenhum CT-e inválido Unilog.</td></tr>';
  if (transfBody) {
    transfBody.innerHTML = transfs.length
      ? transfs.map(errosRetRowHtml).join('')
      : '<tr><td colspan="11" class="empty">Nenhuma transferência fora da cobrança.</td></tr>';
  }

  const cteFoot = $('errosRetCteFoot');
  if (cteFoot) {
    cteFoot.innerHTML = t.nCte ? `<tr class="month-total-row">
      <td colspan="7">Subtotal ajuste/abatimento (${fteAjustesDfb() ? FTE_COBRANCA_EXCL_CTE.size : t.nCte} CT-e Unilog — ${fmtMoney(fteAjustesDfb() ? FTE_UNILOG_INVALID_NET_TOTAL : t.freteCte)} s/ imp.)</td>
      <td class="right">${fmtMoney(t.freteCte)}</td>
      <td class="right">${fmtMoney(t.impCte)}</td>
      <td class="right"><strong>${fmtMoney(t.pagoCte)}</strong></td>
      <td></td>
    </tr>` : '';
  }
  const transfFoot = $('errosRetTransfFoot');
  if (transfFoot) {
    transfFoot.innerHTML = t.nNf ? `<tr class="month-total-row">
      <td colspan="7">Subtotal transferências (nunca pagas — não entram nos ajustes)</td>
      <td class="right">${fmtMoney(t.freteNf)}</td>
      <td class="right">${fmtMoney(t.pagoNf - t.freteNf)}</td>
      <td class="right"><strong>${fmtMoney(t.pagoNf)}</strong></td>
      <td></td>
    </tr>` : '';
  }

  const dupBody = $('errosRetDupBody');
  const tdeBody = $('errosRetTdeBody');
  const dupAll = qzDupRows();
  const tdeAll = valoresPorCobrarUnilog();
  const dupRows = (qErr ? dupAll.filter(r => nfMatchesCteSearch(r, qErr)) : dupAll).slice().sort((a, b) => num(b.pagoRepeat) - num(a.pagoRepeat));
  const tdeRowsAj = (qErr ? tdeAll.filter(r => nfMatchesCteSearch(r.x || r, qErr)) : tdeAll).slice().sort((a, b) => num(b.valor) - num(a.valor));
  const dupSum = dupRows.reduce((s, r) => s + num(r.pagoRepeat), 0);
  const tdeSumAj = tdeRowsAj.reduce((s, r) => s + num(r.valor), 0);
  const dupCount = $('errosRetDupCount');
  if (dupCount) dupCount.textContent = dupRows.length ? `${dupRows.length} CT-e · ${fmtMoney(dupSum)} a abater` : 'Nenhum';
  const tdeCount = $('errosRetTdeCount');
  if (tdeCount) tdeCount.textContent = tdeRowsAj.length ? `${tdeRowsAj.length} NF · ${fmtMoney(tdeSumAj)} a favor da Unilog` : 'Nenhuma';
  if (dupBody) {
    dupBody.innerHTML = dupRows.length
      ? dupRows.map(r => `<tr class="row-clickable" data-nf="${fteEscAttr(r.nf)}"><td>${fteEscAttr(r.nf)}</td><td>${fteEscAttr(r.cliente || '')}</td><td>${fteEscAttr(r.numCte || '')}</td><td>${fteEscAttr(r.qzRepeat || '')}</td><td class="right">${fmtMoney(r.pagoRepeat)}</td></tr>`).join('')
      : '<tr><td colspan="5" class="empty">Nenhum duplicado.</td></tr>';
  }
  if (tdeBody) {
    tdeBody.innerHTML = tdeRowsAj.length
      ? tdeRowsAj.map(r => `<tr class="row-clickable" data-nf="${fteEscAttr(r.nf)}"><td>${fteEscAttr(r.nf)}</td><td>${fteEscAttr(r.cliente || '')}</td><td>${fmtDate(r.dt)}</td><td class="right">${fmtMoney(-num(r.valor))}</td></tr>`).join('')
      : '<tr><td colspan="4" class="empty">Nenhuma TDE por cobrar.</td></tr>';
  }
  const dupFoot = $('errosRetDupFoot');
  if (dupFoot) dupFoot.innerHTML = dupRows.length ? `<tr class="month-total-row"><td colspan="4">Subtotal duplicados a abater</td><td class="right"><strong>${fmtMoney(dupSum)}</strong></td></tr>` : '';
  const tdeFoot = $('errosRetTdeFoot');
  if (tdeFoot) tdeFoot.innerHTML = tdeRowsAj.length ? `<tr class="month-total-row"><td colspan="3">Subtotal TDE a favor da Unilog</td><td class="right"><strong>${fmtMoney(-tdeSumAj)}</strong></td></tr>` : '';

  bindErrosRetRowClicks(cteBody);
  bindErrosRetRowClicks(transfBody);
  bindErrosRetRowClicks(dupBody);
  bindErrosRetRowClicks(tdeBody);

  const exportBtn = $('exportErrosRetBtn');
  if (exportBtn && !exportBtn._bound) {
    exportBtn._bound = true;
    exportBtn.addEventListener('click', () => {
      const qExp = cteNfSearchQuery();
      const rows = errosRetiradosRows().filter(r => !qExp || nfMatchesCteSearch(r, qExp));
      const dupExp = qzDupRows().filter(r => !qExp || nfMatchesCteSearch(r, qExp));
      const tdeExp = valoresPorCobrarUnilog().filter(r => !qExp || nfMatchesCteSearch(r.x || r, qExp));
      if (!rows.length && !dupExp.length && !tdeExp.length) { fteToast('Sem linhas de ajuste para exportar.'); return; }
      const wb = XLSX.utils.book_new();
      const cteRows = rows.filter(r => r.tipo === 'cte');
      const nfRows = rows.filter(r => r.tipo === 'nf');
      if (cteRows.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(cteRows.map(errosRetExportRow)), 'CT-e Unilog');
      if (dupExp.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(qzDupExportRows(dupExp)), 'Duplicados');
      if (tdeExp.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(tdeExp.map(r => ({
        'Nota Fiscal': r.nf, Cliente: r.cliente || '', Data: r.dt ? fmtDate(r.dt) : '', 'A favor da Unilog': -num(r.valor)
      }))), 'TDE a favor Unilog');
      if (nfRows.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(nfRows.map(errosRetExportRow)), 'Transferencias');
      downloadWorkbook(wb, `Ajustes_cobranca_${fteCompany()}_${new Date().toISOString().slice(0, 10)}.xlsx`);
      fteToast(`Exportado: ${cteRows.length + dupExp.length + tdeExp.length}${qExp ? ' (filtrado)' : ''}.`);
    });
  }
  fteEnableDomSort(cteBody);
  if (transfBody) fteEnableDomSort(transfBody);
  if (dupBody) fteEnableDomSort(dupBody);
  if (tdeBody) fteEnableDomSort(tdeBody);
}

const CATEGORY_META = {
  ok: { title: 'Conforme (6%+imp.)', cls: 'b-ok' },
  fix165: { title: 'Sobretaxa fixa (TDE)', cls: 'b-fix165' },
  min: { title: 'Acima do esperado', cls: 'b-min' },
  dev: { title: 'Com devolução', cls: 'b-dev' },
  flag: { title: '⚠️ Sem devolução — investigar', cls: 'b-flag' },
  parcial: { title: 'Validado parcial (OK+KO)', cls: 'b-parcial' },
  ko: { title: 'KO — a reclamar Unilog', cls: 'b-ko' },
  low: { title: 'Abaixo do esperado', cls: 'b-low' }
};

function toggleSubPanel(status) {
  activeSubPanel = activeSubPanel === status ? null : status;
  if (activeSubPanel) subTableSort = { col: 'diff', dir: -1 };
  $('filterStatus').value = activeSubPanel || '';
  document.querySelectorAll('.bd-card').forEach(c => {
    c.classList.toggle('active', c.dataset.status === activeSubPanel);
  });
  renderSubPanels();
  renderTable();
  if (activeSubPanel) {
    const el = $('sub-' + activeSubPanel);
    if (el) el.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
  }
}

function renderSubPanels() {
  const host = $('subPanels');
  if (!activeSubPanel) { host.innerHTML = ''; return; }

  const meta = CATEGORY_META[activeSubPanel];
  const qSub = cteNfSearchQuery();
  let list = currentNFs.filter(x => x.status === activeSubPanel && nfMatchesCteSearch(x, qSub));
  list = sortRows(list, SUB_COLUMNS, subTableSort);
  const s = currentSummary;
  const totalDif = s.excessoByStatus[activeSubPanel];
  const totalPago = s.pagoByStatus[activeSubPanel];

  const rows = list.map(x => {
    const cteInfo = x.nCte > 1
      ? `${x.nCte} CT-e${x.temDevolucao ? ' (com devolução)' : ''}`
      : '1 CT-e';
    const mismatchCls = x.sapValorMismatch ? ' nf-val-mismatch' : '';
    return `<tr class="row-clickable${mismatchCls}" data-nf="${x.nf}">
      <td>${x.nf}</td><td>${fmtDate(x.dtNF)}</td><td>${x.cliente || '-'}</td><td>${x.transportador}</td><td>${cteInfo}</td>
      <td class="right">${fmtMoney(x.valorUnilog ?? x.valorNF)}</td>
      <td class="right">${x.valorSAP != null ? fmtMoney(x.valorSAP) : '-'}</td>
      <td class="right">${fmtValorDiff(x.valorDiff, x.sapValorMismatch)}</td>
      <td class="right">${fmtMoney(x.pago)}</td>
      <td class="right">${fmtMoney(x.esperado)}</td>
      <td class="right">${fmtMoney(x.aceite || 0)}</td>
      <td class="right" style="color:${x.diff > 0.5 ? '#b3261e' : (x.diff < -0.5 ? '#555' : 'inherit')}">${fmtMoney(x.diff)}</td>
      <td class="right">${fmtPct(x.pct)}</td>
      ${nfVerdictCellsHtml(x.nf)}
    </tr>`;
  }).join('');

  host.innerHTML = `
    <div class="sub-panel open" id="sub-${activeSubPanel}">
      <div class="card">
        <div class="sub-head">
          <h4>${meta.title} — ${list.length} NF · dif. ${fmtMoney(totalDif)} · pago ${fmtMoney(totalPago)}</h4>
          <div style="display:flex;gap:8px;">
            <button class="btn secondary sub-export" style="padding:6px 12px;font-size:12px;" type="button">Exportar categoria</button>
            <button class="btn secondary sub-close" style="padding:6px 12px;font-size:12px;" type="button">Fechar</button>
          </div>
        </div>
        <div class="tbl-wrap" style="max-height:360px;border:none;border-radius:0;">
          <table>
            <thead><tr id="fte-subTableHead"></tr></thead>
            <tbody>${rows || `<tr><td colspan="${SUB_COLUMNS.length}" class="empty">Sem NFs nesta categoria.</td></tr>`}</tbody>
          </table>
        </div>
      </div>
    </div>`;

  renderSortableHead('subTableHead', SUB_COLUMNS, subTableSort, () => renderSubPanels());

  bindNfOkInputs(host);
  host.querySelectorAll('tr.row-clickable').forEach(tr => {
    tr.addEventListener('click', () => {
      $('searchNF').value = tr.dataset.nf;
      renderTable();
      $('nfTable').scrollIntoView({ behavior: 'smooth' });
    });
  });
  const closeBtn = host.querySelector('.sub-close');
  if (closeBtn) closeBtn.addEventListener('click', () => toggleSubPanel(activeSubPanel));
  const exportBtn = host.querySelector('.sub-export');
  if (exportBtn) exportBtn.addEventListener('click', () => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(list.map(nfExportRow)), meta.title.slice(0, 31));
    downloadWorkbook(wb, `Conciliacao_${activeSubPanel}_${new Date().toISOString().slice(0, 10)}.xlsx`);
    fteToast('Categoria exportada.');
  });
}

const statusMeta = {
  ok: { cls: 'b-ok', label: 'Conforme' },
  fix165: { cls: 'b-fix165', label: 'Sobretaxa TDE' },
  min: { cls: 'b-min', label: 'Acima do esperado' },
  dev: { cls: 'b-dev', label: 'Com devolução' },
  flag: { cls: 'b-flag', label: '⚠️ Investigar' },
  parcial: { cls: 'b-parcial', label: 'Validado parcial' },
  ko: { cls: 'b-ko', label: 'KO' },
  low: { cls: 'b-low', label: 'Abaixo' }
};

const FTE_NF_ROW_PAGE = 400;
let fteNfRowLimit = FTE_NF_ROW_PAGE;
let _fteNfKeepLimit = false;
function showMoreNfRows() {
  fteNfRowLimit += FTE_NF_ROW_PAGE;
  _fteNfKeepLimit = true;
  renderTable();
}

function renderTable() {
  const list = getFilteredNFs();
  updateSortHeadIndicators('nfTableHead', tableSort);
  if (!_fteNfKeepLimit) fteNfRowLimit = FTE_NF_ROW_PAGE;
  _fteNfKeepLimit = false;

  const body = $('nfTableBody');
  const display = list.slice(0, fteNfRowLimit);
  const parts = [];
  for (let i = 0; i < display.length; i++) {
    const x = display[i];
    enrichNF(x);
    const meta = statusMeta[x.status] || statusMeta.flag;
    const cls = 'row-clickable'
      + (x.sapValorMismatch ? ' nf-val-mismatch' : '')
      + (x.sapMissing ? ' nf-sap-missing' : '');
    parts.push(`<tr class="${cls}" data-nf-i="${i}" data-nf="${fteEscAttr(x.nf)}">
      <td>${x.nf}${qzDupBadge(x)}${qzForaBadge(x)}${freteMinBadge(x)}${overchargeBadge(x)}${devExpBadge(x)}${devDeltaBadge(x)}${custoOkBadge(x)}${cobrancaBadge(x)}</td>
      <td>${fmtDate(x.dtNF)}</td>
      <td>${x.cliente || '-'}</td>
      <td>${x.transportador}</td>
      <td>${x.modalidade}</td>
      <td class="right">${fmtMoney(x.valorUnilog ?? x.valorNF)}</td>
      <td class="right">${x.valorSAP != null ? fmtMoney(x.valorSAP) : '-'}</td>
      <td class="right">${fmtValorDiff(x.valorDiff, x.sapValorMismatch)}</td>
      <td class="right">${x.nCte > 1 ? `<strong>${x.nCte}</strong>` : x.nCte}</td>
      <td class="right">${fmtMoney(x.pago)}</td>
      <td class="right">${fmtMoney(x.esperado)}</td>
      <td class="right">${fmtMoney(x.aceite || 0)}</td>
      <td class="right" style="color:${x.diff > 0.5 ? '#b3261e' : (x.diff < -0.5 ? '#555' : 'inherit')}">${fmtMoney(x.diff)}</td>
      <td class="right">${fmtPct(x.pct)}</td>
      <td><span class="badge ${meta.cls}">${meta.label}</span></td>
      ${nfVerdictCellsHtml(x.nf)}
    </tr>`);
  }
  body.innerHTML = parts.length
    ? parts.join('')
    : `<tr><td colspan="${nfColCount()}" class="empty">Sem resultados para este filtro.</td></tr>`;
  bindNfOkInputs(body);
  body.querySelectorAll('tr.row-clickable').forEach(tr => {
    const i = parseInt(tr.getAttribute('data-nf-i'), 10);
    const x = display[i];
    if (x) tr.addEventListener('click', () => toggleDetail(tr, x));
  });
  const moreWrap = $('nfMoreWrap');
  const moreHint = $('nfMoreHint');
  if (moreWrap) {
    const hasMore = list.length > display.length;
    moreWrap.style.display = hasMore ? 'block' : 'none';
    if (moreHint) moreHint.textContent = hasMore ? `A mostrar ${display.length} de ${list.length}` : '';
  }
}

function toggleDetail(tr, x) {
  const next = tr.nextSibling;
  if (next && next.classList && next.classList.contains('detail-row')) { next.remove(); return; }
  document.querySelectorAll('.detail-row').forEach(d => d.remove());
  const dr = document.createElement('tr');
  dr.className = 'detail-row';
  const multi = x.nCte > 1;
  const ctesRows = x.ctes.map(c => {
    const valCell = multi ? `<td class="cte-val-cell">
      <div class="cte-val-btns">
        <button type="button" class="cte-val-btn ok${c.validacao === 'validado' ? ' active' : ''}" data-nf="${fteEscAttr(x.nf)}" data-key="${fteEscAttr(c.cteKey)}" data-val="validado">✓ Validar</button>
        <button type="button" class="cte-val-btn no${c.validacao === 'rejeitado' ? ' active' : ''}" data-nf="${fteEscAttr(x.nf)}" data-key="${fteEscAttr(c.cteKey)}" data-val="rejeitado">✗ Rejeitar</button>
      </div>
      <span class="cte-val-lbl ${c.validacao}">${c.validacao === 'validado' ? 'Validado' : (c.validacao === 'rejeitado' ? 'Rejeitado' : 'Pendente')}</span>
    </td>` : '';
    const motivoCell = `<td class="cte-motivo-cell">${cteMotivoInputHtml(x.nf, c)}</td>`;
    const diffColor = c.diff > 0.5 ? '#b3261e' : (c.diff < -0.5 ? '#555' : 'inherit');
    const alsoIn = c.qzAlsoIn?.length
      ? ` <span class="badge b-qzdup" title="Também faturado em: ${c.qzAlsoIn.map(w => `${w.quinzenaLabel || w.quinzenaKey} (${fmtMoney(w.pago)})`).join(', ').replace(/"/g, '&quot;')}">2 quinzenas</span>`
      : '';
    const fora = c.qzForaQz
      ? ` <span class="badge b-qzdup" style="background:#e0f2fe;color:#075985" title="Dt CTE em ${c.qzForaQz.label}, faturado em ${(c.qzFirst?.quinzenaLabel || '?').replace(/"/g, '&quot;')}">fora da quinzena</span>`
      : '';
    const inval = isCteForaCobranca(c)
      ? ` <span class="badge b-low" title="CT-e não validado/aprovado pela Unilog — fora da cobrança e de «Possível cobrança a mais»">não validado Unilog</span>`
      : '';
    const deltaOk = isCteDevDeltaOk(c.numCte)
      ? ` <span class="badge b-ok" title="${fteEscAttr(FTE_DEV_DELTA_NOTA)}">↩ Delta OK</span>`
      : '';
    return `<tr class="cte-row${c.validacao !== 'pendente' ? ' cte-row-' + c.validacao : ''}">
      <td>${c.numCte || '-'}${alsoIn}${fora}${inval}${deltaOk}</td>
      <td>${c.dtCte ? new Date(c.dtCte).toLocaleDateString('pt-BR') : '-'}</td>
      <td>${c.tipoOp || '-'}</td>
      <td>${c.devolucao ? 'Sim' : 'Não'}</td>
      <td class="right">${fmtMoney(c.peso)} kg</td>
      <td class="right">${fmtMoney(c.pago)}</td>
      <td class="right">${fmtPct(c.pct)}</td>
      <td class="right" style="color:${diffColor}">${fmtMoney(c.diff)}</td>
      <td class="cte-explicacao">${c.explicacao || '-'}</td>
      ${valCell}${motivoCell}
    </tr>`;
  }).join('');
  const valHead = multi ? '<th>Validação</th>' : '';
  const motivoHead = '<th>Motivo</th>';
  const costLine = `<p style="margin:0 0 8px;font-size:11px;color:var(--muted);">Esperado ${fmtMoney(x.esperado)}${(num(x.aceiteMin) > 0.005 || num(x.aceiteTde) > 0.005) ? ` (6% ${fmtMoney(x.esperadoBase)} · mín ${fmtMoney(x.aceiteMin || 0)} · TDE ${fmtMoney(x.aceiteTde || 0)})` : ''} · Válido ${fmtMoney(x.aceite || 0)}${x.aceite > 0.005 ? ` (dev./reentrega ${fmtMoney(x.aceiteDevDelta || 0)} · validado ${fmtMoney(x.aceiteManual || 0)})` : ''} · Não esperado <span style="color:${x.diff > 0.5 ? '#b3261e' : (x.diff < -0.5 ? '#555' : 'inherit')}">${fmtMoney(x.diff)}</span></p>`;
  const summaryExtra = x.nCte === 1
    ? costLine
    : `<p style="margin:0 0 8px;font-size:11px;color:var(--muted);">${x.nCte} CT-e · Total pago ${fmtMoney(x.pago)} (${fmtPct(x.pct)} da NF).</p>${costLine}`;
  const sapBlock = x.sapMissing
    ? `<p style="margin:0 0 8px;font-size:11px;color:#b3261e;">
      <strong>Anomalia SAP:</strong> ${x.sapAnomalyType || SAP_ANOMALY_TYPE} — ${x.sapAnomalyReason || buildSapMissingReason(x)}
    </p>`
    : (x.sapFound ? `<p style="margin:0 0 8px;font-size:11px;color:var(--muted);">
    <strong>SAP:</strong> ${fmtDate(x.dtNF)} · ${x.cliente || '-'} · Unilog ${fmtMoney(x.valorUnilog ?? x.valorNF)} vs SAP ${fmtMoney(x.valorSAP)}${x.sapValorMismatch ? ` — <span style="color:#b3261e;font-weight:600">Δ relevante ${fmtMoney(x.valorDiff)}</span>` : (x.valorDiff != null && Math.abs(num(x.valorDiff)) > SAP_VALOR_NEAR_EPS ? ` (Δ ${fmtMoney(x.valorDiff)})` : ' — valores alinhados')}
  </p>` : '');
  const okEntry = getNfOk(x.nf);
  const verdict = effectiveVerdictForNf(x.nf, x.temDevolucao, x);
  const okBlock = `<p class="nf-ok-edit" style="margin:0 0 8px;font-size:11px;display:flex;gap:10px;align-items:center;flex-wrap:wrap;">
      <label style="display:flex;gap:5px;align-items:center;font-weight:600;"><input type="checkbox" class="nf-ok-chk" data-nf="${fteEscAttr(x.nf)}" data-verdict="ok"${verdict === 'ok' ? ' checked' : ''}> OK${x.temDevolucao ? ' <span class="muted" style="font-weight:400">(Delta)</span>' : ''}</label>
      <label style="display:flex;gap:5px;align-items:center;font-weight:600;"><input type="checkbox" class="nf-ok-chk" data-nf="${fteEscAttr(x.nf)}" data-verdict="ko"${verdict === 'ko' || verdict === 'parcial' ? ' checked' : ''}> KO${x.temDevolucao ? ' <span class="muted" style="font-weight:400">(Unilog)</span>' : ''}${verdict === 'parcial' ? ' <span class="muted" style="font-weight:400">(parcial)</span>' : ''}</label>
      <input type="text" class="nf-ok-nota" data-nf="${fteEscAttr(x.nf)}" value="${fteEscAttr(okEntry?.nota || '')}" placeholder="${x.temDevolucao ? 'Nota da devolução…' : 'Ex.: carga aérea / a reclamar'}">
      <span class="fte-ok-status muted"></span></p>`;
  const respEntry = x.temDevolucao ? getNfResp(x.nf) : null;
  const respEff = x.temDevolucao ? effectiveRespForNf(x.nf, x) : '';
  const respNota = respEntry?.nota || (nfDevDeltaHits(x).length && !respEntry?.nota ? FTE_DEV_DELTA_NOTA : '');
  const respBlock = x.temDevolucao
    ? `<p class="nf-resp-edit" style="margin:0 0 8px;font-size:11px;display:flex;gap:8px;align-items:center;flex-wrap:wrap;">
      <strong>Responsabilidade da devolução:</strong> ${nfRespSelectHtml(x.nf, respEff)}
      ${nfRespNotaHtml(x.nf, respNota)} <span class="fte-resp-status muted"></span></p>`
    : '';
  dr.innerHTML = `<td colspan="${nfColCount()}"><div class="detail-inner">
    <p class="nf-ok-motivo" style="margin:0 0 6px;"><strong>Análise:</strong> ${x.motivo}</p>
    ${okBlock}
    ${respBlock}
    ${sapBlock}
    ${summaryExtra}
    <table class="cte-detail-table"><thead><tr>
      <th>Nº CT-e</th><th>Data CT-e</th><th>Tipo Op.</th><th>Devolução</th><th>Peso</th><th>Pago</th><th>% NF</th><th>Δ vs esperado</th><th>Explicação</th>${valHead}${motivoHead}
    </tr></thead><tbody>${ctesRows}</tbody></table>
  </div></td>`;
  tr.parentNode.insertBefore(dr, tr.nextSibling);
  bindNfRespInputs(dr);
  bindNfOkInputs(dr);
  bindCteValInputs(dr);
}

function nfsFromDetalhe(rows) {
  return rows.map(d => {
    let ctes = [];
    let cliente = '';
    let dtNF = null;
    if (d.ctes_json) {
      try {
        const parsed = JSON.parse(d.ctes_json);
        if (Array.isArray(parsed)) {
          ctes = parsed;
        } else if (parsed && typeof parsed === 'object') {
          ctes = parsed.ctes || [];
          cliente = parsed.cliente || '';
          dtNF = parsed.dtSAP || null;
        }
      } catch (e) { ctes = []; }
    }
    return enrichNF(buildNfRecord({
      nf: d.nota_fiscal,
      cliente,
      transportador: d.transportador,
      modalidade: d.modalidade,
      valorNF: d.valor_nf,
      ctes,
      temDevolucao: ctes.some(c => c.devolucao) || d.status === 'dev',
      dtNF
    }));
  }).sort((a, b) => b.diff - a.diff);
}

async function insertUploadAndDetails() {
  const s = currentSummary;
  const { data: upload, error: e1 } = await sb.from('cte_nf_uploads').insert({
    ficheiro_nome: s.fileName,
    periodo_inicio: s.periodoInicio ? s.periodoInicio.toISOString().slice(0, 10) : null,
    periodo_fim: s.periodoFim ? s.periodoFim.toISOString().slice(0, 10) : null,
    total_nf: s.totalNF,
    total_pago: s.totalPago,
    total_esperado: s.totalEsperado,
    excesso: s.excesso,
    excesso_pct: s.excessoPct,
    qtd_ok: s.byStatus.ok, qtd_min: s.byStatus.min, qtd_dev: s.byStatus.dev,
    qtd_flag: s.byStatus.flag, qtd_low: s.byStatus.low,
    uploader_nome: null
  }).select().single();
  if (e1) throw e1;

  const detalhes = currentNFs.map(x => ({
    upload_id: upload.id, nota_fiscal: String(x.nf), transportador: x.transportador,
    modalidade: x.modalidade, valor_nf: x.valorNF, n_cte: x.nCte, pago: x.pago,
    esperado: x.esperado, diferenca: x.diff, pct_pago: x.pct, status: x.status, motivo: x.motivo,
    ctes_json: JSON.stringify({ ctes: x.ctes || [], cliente: x.cliente || '', dtSAP: x.dtNF || null })
  }));

  const chunkSize = 500;
  for (let i = 0; i < detalhes.length; i += chunkSize) {
    const chunk = detalhes.slice(i, i + chunkSize);
    let { error: e2 } = await sb.from('cte_nf_detalhe').insert(chunk);
    if (e2 && /ctes_json|column/i.test(e2.message || '')) {
      const slim = chunk.map(({ ctes_json, ...rest }) => rest);
      ({ error: e2 } = await sb.from('cte_nf_detalhe').insert(slim));
    }
    if (e2) throw e2;
  }
  return upload;
}

async function autosaveToCloud() {
  if (!currentNFs.length || !currentSummary || isSaving) return;
  isSaving = true;
  updateSaveStatus('A guardar na cloud...');
  try {
    const upload = await insertUploadAndDetails();
    currentUploadId = upload.id;
    const when = new Date(upload.criado_em || Date.now()).toLocaleString('pt-BR');
    updateSaveStatus('Guardado · visível para todos · ' + when, true);
    fteToast('Análise guardada automaticamente — visível para toda a equipa.');
  } catch (err) {
    console.error(err);
    updateSaveStatus('Erro ao guardar na cloud', false);
    fteToast('Erro ao guardar: ' + (err.message || err));
  } finally {
    isSaving = false;
  }
}

async function fetchAllDetalhes(uploadId) {
  const all = [];
  const pageSize = 1000;
  let from = 0;
  while (true) {
    const { data, error } = await sb.from('cte_nf_detalhe')
      .select('*')
      .eq('upload_id', uploadId)
      .order('diferenca', { ascending: false })
      .range(from, from + pageSize - 1);
    if (error) throw error;
    if (!data?.length) break;
    all.push(...data);
    if (data.length < pageSize) break;
    from += pageSize;
  }
  return all;
}

async function loadUploadById(id, uploadMeta) {
  let upload = uploadMeta;
  if (!upload) {
    const { data, error } = await sb.from('cte_nf_uploads').select('*').eq('id', id).single();
    if (error || !data) return false;
    upload = data;
  }

  updateSaveStatus('A carregar todas as NFs...');
  let detalhes;
  try {
    detalhes = await fetchAllDetalhes(id);
  } catch (e2) {
    updateSaveStatus('Erro ao carregar detalhe', false);
    return false;
  }
  if (!detalhes.length) return false;

  currentNFs = nfsFromDetalhe(detalhes);
  if (Object.keys(sapNfMap).length) {
    currentNFs = applySapToList(currentNFs.map(nf => {
      delete nf.mesRef;
      delete nf.dtRef;
      return nf;
    }));
  }
  currentSummary = computeSummary(currentNFs, upload.ficheiro_nome);

  const savedNf = upload.total_nf || 0;
  const savedPago = num(upload.total_pago);
  const loadedNf = currentNFs.length;
  const loadedPago = currentSummary.totalPago;
  let loadWarning = '';

  if (savedNf > loadedNf) {
    loadWarning = `<strong>Dados incompletos na cloud:</strong> guardadas ${savedNf} NFs, carregadas ${loadedNf}. ` +
      `Total pago guardado: ${fmtMoney(savedPago)} · calculado agora: ${fmtMoney(loadedPago)}. ` +
      `Carrega o Excel de novo para actualizar.`;
  } else if (Math.abs(savedPago - loadedPago) > 1) {
    loadWarning = `<strong>Totais diferentes:</strong> total pago guardado ${fmtMoney(savedPago)} vs recalculado ${fmtMoney(loadedPago)}. ` +
      `Pode haver linhas em falta — volta a carregar o ficheiro Excel.`;
  }
  currentSummary.loadWarning = loadWarning;

  currentUploadId = upload.id;
  cteAnalysisSource = 'conciliacao';
  activeSubPanel = null;
  selectedMonth = '';
  renderAll();
  showResultsView();
  const when = new Date(upload.criado_em).toLocaleString('pt-BR');
  updateSaveStatus(`Análise partilhada · ${loadedNf} NFs · ${when}`, true);
  if (loadWarning) fteToast('Atenção: dados possivelmente incompletos — ver aviso amarelo.');
  return true;
}

async function loadLatestFromCloud() {
  updateSaveStatus('A carregar análise partilhada...');
  const { data, error } = await sb.from('cte_nf_uploads')
    .select('*').order('criado_em', { ascending: false }).limit(1);
  if (error) {
    updateSaveStatus('Erro ao carregar', false);
    return false;
  }
  if (!data?.length) {
    updateSaveStatus('');
    return false;
  }
  const ok = await loadUploadById(data[0].id, data[0]);
  if (ok) fteToast('Análise partilhada carregada.');
  return ok;
}

async function restoreSapFromRec(sapRec, silent = false) {
  if (!sapRec?.file_data || typeof base64ToArrayBuffer !== 'function') return false;
  try {
    await fteYield('A descodificar ZFACT…');
    const b64 = sapRec.file_data;
    sapRec.file_data = null;
    const buf = base64ToArrayBuffer(b64);
    const ok = await processArrayBufferSapAsync(buf, sapRec.file_name || 'sap.xlsx', {
      silent: true,
      yieldLabel: 'A processar ZFACT…'
    });
    if (!ok) return false;
    fteSapFileName = sapRec.file_name || '';
    // Do not retain ArrayBuffer after map is built — re-upload from disk if needed.
    fteSapBuffer = null;
    setSapZoneLoaded(sapRec.file_name);
    return true;
  } catch (err) {
    console.error('[fretes] restore sap', err);
    if (!silent) fteToastError('Erro ao carregar SAP NF guardado.');
    return false;
  }
}

async function restoreCteFromRec(cteRec, sapRec, silent = false) {
  if (!cteRec?.file_data) return false;
  const co = fteCompany();
  if (_fteLoadedCompany === co && currentNFs.length && lastCtePack?.fileName === cteRec.file_name) {
    if (sapRec?.file_data && !isSapLoaded()) {
      await restoreSapFromRec(sapRec, silent);
    }
    return true;
  }
  _fteSkipAutosave = true;
  try {
    // Keep accumulated sapNfMap — Excel merge updates keys; does not wipe history
    await fteYield('A descodificar CT-e…');
    const b64 = cteRec.file_data;
    cteRec.file_data = null;
    const cteBuf = base64ToArrayBuffer(b64);
    const ok = await processArrayBufferCteAsync(cteBuf, cteRec.file_name || 'cte.xlsx', { silent: true, autosave: false });
    if (!ok) return false;
    if (sapRec?.file_data && !isSapLoaded()) {
      await restoreSapFromRec(sapRec, silent);
    }
    _fteLoadedCompany = co;
    fteCteFileName = cteRec.file_name || '';
    fteCteBuffer = null; // parsed currentNFs are enough
    setCteZoneLoaded(cteRec.file_name);
    if (sapRec?.file_name && !fteSapFileName) {
      fteSapFileName = sapRec.file_name || '';
      setSapZoneLoaded(sapRec.file_name);
    }
    return true;
  } catch (err) {
    console.error('[fretes] restore cte', err);
    if (!silent) fteToastError('Erro ao carregar ficheiros guardados.');
    return false;
  } finally {
    _fteSkipAutosave = false;
  }
}

async function ensureCteLoadedForQz(silent = true) {
  if (currentNFs.length) return true;
  if (typeof fetchExcelFiles !== 'function' || typeof base64ToArrayBuffer !== 'function') return false;
  try {
    const meta = await fetchExcelFiles([fteCteSlot(), fteSapSlot()]);
    await loadSavedSapNfMap(null, { silent: true });
    const ok = await restoreCteFromRec(meta[fteCteSlot()], meta[fteSapSlot()], silent);
    if (ok) refreshQuinzenalCompare();
    return ok;
  } catch (err) {
    console.error('[fretes] ensure cte for qz', err);
    return false;
  }
}

async function loadSavedFretesFiles(silent = false) {
  if (_fteLoadSavedPromise) return _fteLoadSavedPromise;
  // Cap concurrent restores with stock — wait if stock is mid-load.
  if (typeof window._stockLoadPromise !== 'undefined' && window._stockLoadPromise) {
    try { await window._stockLoadPromise; } catch (_) {}
  }
  // Always show spinner — silent only suppresses success toasts (menus must not look "dead").
  fteSetProcessing(true, 'A carregar Fretes da cloud…');
  _fteLoadSavedPromise = _loadSavedFretesFilesImpl(silent).finally(() => {
    fteSetProcessing(false);
    _fteLoadSavedPromise = null;
    try { window._fteLoadSavedPromise = null; } catch (_) {}
  });
  try { window._fteLoadSavedPromise = _fteLoadSavedPromise; } catch (_) {}
  return _fteLoadSavedPromise;
}

async function _loadSavedFretesFilesImpl(silent = false) {
  if (typeof fetchExcelFiles !== 'function' || typeof base64ToArrayBuffer !== 'function') {
    if (!silent) fteToastError('Persistência Excel indisponível — recarrega a página.');
    return false;
  }
  if (typeof syncCompanyDepotMap === 'function') syncCompanyDepotMap();
  const co = fteCompany();
  console.log('[fretes] load saved', co);

  // Instant path: already have QZ/CTE for this company — paint from RAM.
  // SAP map alone (Armazém / partial) must NOT skip quinzenal restore.
  if (_fteLoadedCompany === co && fteHasAnalysisData()) {
    syncQzUploadZone();
    updateQzFileNote();
    updateFretesFileStatus();
    renderLoadCoverageSummary();
    fteRenderActiveTab(document.querySelector('.fte-tab.active')?.dataset?.tab);
    refreshCustoUnilogIfVisible();
    return true;
  }

  await fteYield('A aguardar ligação…');
  const dbOk = await fteWaitForDb(8000);
  if (!dbOk) {
    console.warn('[fretes] load saved aborted — Supabase not ready', co);
    if (!silent) fteToastError('Cloud offline / a ligar — espera o ponto verde (OK) e tenta de novo.');
    return false;
  }

  let meta = {};
  try {
    await fteYield('A descarregar Fretes (quinzenais)…');
    // Slim first: quinzenal pack JSON only — NOT ZFACT/CTE Excel binaries. SAP map rows load in step 4.
    meta = await fetchExcelFiles([fteQuinzenalSlot()]);
  } catch (err) {
    console.error('[fretes] load saved', co, err);
    if (!silent) {
      if (typeof isExcelFilesTableMissing === 'function' && isExcelFilesTableMissing(err)) {
        fteToastError('Tabela logistica_excel_files em falta no Supabase.');
      } else {
        fteToastError('Erro ao carregar ficheiros: ' + (err.message || err));
      }
    }
    return false;
  }

  let cteRec = null;
  let sapRec = null;
  const hadCteInMem = _fteLoadedCompany === co && currentNFs.length;
  const hadQzInMem = !!quinzenalPack?.files?.length;

  // 1) Restore quinzenais (structured JSON) — preferred source of truth
  await fteYield('A restaurar quinzenais…');
  const qzLoaded = await loadSavedQuinzenalPack(silent, meta, { deferCompare: true, skipRender: true });
  await loadNfResp(co);
  await loadNfOk(co);
  if (qzLoaded) console.log('[fretes] restore quinzenal', co, quinzenalPack?.files?.length || 0, 'files');
  // Free QZ base64 slot from meta after parse
  if (meta[fteQuinzenalSlot()]) meta[fteQuinzenalSlot()].file_data = null;

  // 2) Build Análise CT-e from QZ B2B (Conciliacao removed) — yield before heavy sync
  let qzCteBuilt = false;
  if (!hadCteInMem && !hasConciliacaoCte() && quinzenalPack?.b2bRows?.length) {
    await fteYield('A montar Análise CT-e…');
    qzCteBuilt = await processCteAnalysisFromQuinzenalAsync({ switchTab: false });
    console.log('[fretes] restore cte-from-qz', co, 'ok', qzCteBuilt, 'nfs', currentNFs.length);
  }

  // 3) Legacy CTE Excel only if QZ path did not produce analysis
  let cteOk = !!(qzCteBuilt || currentNFs.length);
  if (!cteOk) {
    try {
      await fteYield('A descarregar CT-e legado…');
      const legacy = await fetchExcelFiles([fteCteSlot()]);
      cteRec = legacy[fteCteSlot()];
      meta[fteCteSlot()] = cteRec;
    } catch (e) { console.warn('[fretes] cte fetch', e); }
  }
  if (!cteOk && cteRec?.file_data) {
    await fteYield('A processar CT-e Excel…');
    const cteDataLen = cteRec.file_data.length;
    cteOk = await restoreCteFromRec(cteRec, null, silent);
    cteRec.file_data = null;
    console.log('[fretes] restore cte', co, cteRec.file_name, 'dataLen', cteDataLen, 'ok', cteOk);
  } else if (!cteOk && hadCteInMem) {
    cteOk = true;
    console.log('[fretes] restore cte from memory', co, currentNFs.length, 'NFs');
  } else if (!cteOk && cteRec?.file_name && !cteRec?.file_data) {
    console.warn('[fretes] cte metadata only', co, cteRec.file_name);
    if (!silent) {
      fteToastError('CT-e guardado só com nome — clica Processar e Guardar para persistir o ficheiro.');
    }
  }

  // 4) ZFACT / SAP NF map — prefer accumulated JSON (fast). Re-parse Excel when map
  //    missing/stale OR filename range (ex. "jan a Agosto") claims months absent from map dates.
  await fteYield('A restaurar mapa SAP…');
  let mapHad = await loadSavedSapNfMap(meta, { silent: true });
  if (meta[fteSapMapSlot()]) meta[fteSapMapSlot()].file_data = null;

  // Resolve ZFACT Excel filename early (for coverage hints + gap detection)
  try {
    const fetchMeta = typeof fetchExcelFileMeta === 'function' ? fetchExcelFileMeta : null;
    if (fetchMeta) {
      const labels = await fetchMeta([fteSapSlot()]);
      sapRec = labels[fteSapSlot()];
      if (sapRec?.file_name) {
        fteSapFileName = sapRec.file_name || fteSapFileName;
        setSapZoneLoaded(sapRec.file_name);
      }
    }
  } catch (_) {}

  const mapMonths = new Set();
  Object.keys(sapNfMap || {}).forEach(k => {
    const mk = mesKeyFromDtEmissao(sapNfMap[k]?.dtEmissao);
    if (mk) mapMonths.add(mk);
  });
  const fileMonths = collectZfactFilenameMonthHints();
  const mapMissesFileMonths = [...fileMonths].some(m => !mapMonths.has(m));
  // Never auto-force multi-MB ZFACT Excel re-parse on restore (Chrome OOM → white tab).
  // Coverage gaps: keep map + warn; user re-processes ZFACT from Carregamento when needed.
  if (mapHad && mapMissesFileMonths) {
    console.warn('[fretes] sap map months incomplete vs filename (keeping map, no auto re-parse)', {
      mapMonths: [...mapMonths].sort(),
      fileMonths: [...fileMonths].sort(),
      file: fteSapFileName
    });
    if (!silent) {
      fteToast('Cobertura ZFACT incompleta vs nome do ficheiro — em Carregamento, processa de novo o ZFACT.');
    }
  }

  if (mapHad && Object.keys(sapNfMap).length) {
    // Ensure RAM map is repaired even if loadSavedSapNfMap ran earlier in session.
    const nFix = repairSapNfMapInPlace(sapNfMap);
    if (nFix > 0) {
      try { await persistSapNfMap(sapNfMap, { silent: true }); fteSapMapNeedsReprocess = false; }
      catch (e) { console.warn('[fretes] persist repaired map on restore', e); }
    }
    if (qzCteBuilt || cteAnalysisSource === 'quinzenal' || currentNFs.length) {
      await fteYield('A cruzar SAP…');
      reEnrichAfterSapLoad();
      if (typeof window.refreshArmazemSapValidation === 'function') {
        try { window.refreshArmazemSapValidation(); } catch (armErr) {
          console.warn('[SAP] refreshArmazemSapValidation', armErr);
        }
      }
    }
    if (fteSapMapNeedsReprocess && !silent) {
      fteToast('Mapa SAP ainda incompleto em algumas NFs (sem Val.total) — Processar ZFACT completo se quiseres regravar AP.');
    }
    console.log('[fretes] restore sap from map JSON', co, 'mapSize', Object.keys(sapNfMap).length,
      'skippedZfactExcel', true, 'mapMissesFileMonths', mapMissesFileMonths,
      'needsReprocess', fteSapMapNeedsReprocess, 'repaired', nFix);
  } else {
    // Map missing only — fetch ZFACT Excel (guarded; failures must not blank the app)
    try {
      await fteYield('A descarregar ZFACT…');
      const sapMeta = await fetchExcelFiles([fteSapSlot()]);
      sapRec = sapMeta[fteSapSlot()];
    } catch (e) { console.warn('[fretes] sap excel fetch', e); }
    if (sapRec?.file_data) {
      try {
        await fteYield('A processar ZFACT…');
        const sapOnlyOk = await restoreSapFromRec(sapRec, silent);
        sapRec.file_data = null;
        console.log('[fretes] restore sap', co, sapRec.file_name, 'ok', sapOnlyOk,
          'mapHad', mapHad, 'mapSize', Object.keys(sapNfMap).length);
        const nAfter = Object.keys(sapNfMap).length;
        if (nAfter > 0) {
          await persistSapNfMap(sapNfMap, { silent: true });
        }
      } catch (e) {
        console.error('[fretes] restore sap excel failed (kept UI alive)', e);
        try { sapRec.file_data = null; } catch (_) {}
        if (!silent) fteToastError('Falha ao processar ZFACT guardado — tenta Processar de novo em Carregamento.');
      }
    } else if (Object.keys(sapNfMap).length && (qzCteBuilt || cteAnalysisSource === 'quinzenal' || currentNFs.length)) {
      await fteYield('A cruzar SAP…');
      reEnrichAfterSapLoad();
      if (typeof window.refreshArmazemSapValidation === 'function') {
        try { window.refreshArmazemSapValidation(); } catch (armErr) {
          console.warn('[SAP] refreshArmazemSapValidation', armErr);
        }
      }
    }
  }
  // Free any leftover Fretes Excel buffers after restore
  fteCteBuffer = null;
  fteSapBuffer = null;
  if (quinzenalPack?.fileBinaries) delete quinzenalPack.fileBinaries;

  await fteYield('A calcular confrontos…');
  refreshQuinzenalCompare();
  if (currentNFs.length) {
    syncAllDevRespVerdicts();
    currentNFs.forEach(settleAceite);
    currentSummary = computeSummary(currentNFs, currentSummary?.fileName || '');
  }
  syncQzUploadZone();
  updateQzFileNote();
  updateFretesFileStatus(meta);
  renderLoadCoverageSummary();

  const freshCte = !!(cteOk && !hadCteInMem && !qzCteBuilt && cteRec);
  const freshQz = !!(qzLoaded && !hadQzInMem);

  if (!cteOk && !qzCteBuilt && !silent && !qzLoaded && !cteRec) {
    fteToastError('Sem ficheiros CT-e guardados para ' + co + '.');
  } else if ((freshCte || freshQz || qzCteBuilt) && !silent) {
    const parts = [];
    if (freshCte) parts.push('CT-e');
    if (freshQz) parts.push('quinzenais');
    if (qzCteBuilt && !freshCte) parts.push('Análise CT-e via QZ');
    fteToast('Ficheiros fretes restaurados: ' + parts.join(', ') + ' (' + co + ').');
  }

  // Only mark company loaded when analysis data exists — SAP map alone must not block retry.
  if (qzLoaded || cteOk || qzCteBuilt || fteHasAnalysisData()) {
    fteMarkCompanyLoaded();
  }

  await fteYield('A desenhar tabelas…');
  fteRenderActiveTab(document.querySelector('.fte-tab.active')?.dataset?.tab);
  refreshCustoUnilogIfVisible();
  return cteOk || qzLoaded || qzCteBuilt || fteHasAnalysisData() || isSapLoaded();
}

// ── QUINZENAL UNILOG (B2B diff vs CT-e · B2C vendas/fretes) ──

const QZ_MESES = {
  janeiro: 1, fevereiro: 2, marco: 3, março: 3, abril: 4, maio: 5, junho: 6,
  julho: 7, agosto: 8, setembro: 9, outubro: 10, novembro: 11, dezembro: 12
};
const QZ_MESES_ABREV = {
  jan: 1, fev: 2, mar: 3, abr: 4, mai: 5, jun: 6, jul: 7, ago: 8, set: 9, out: 10, nov: 11, dez: 12
};
/** Unilog Resumo impostos: 2% ISS + 9,25% PIS/COFINS gross-up on the frete (every Resumo so far = ×1,126761). */
const QZ_UNILOG_TAX_GROSSUP = CTE_TAX_GROSSUP;

const QZ_B2B_ALIASES = {
  nf: ['nota fiscal', 'nf', 'n nota fiscal'],
  valorNF: ['valor nf', 'valor da nf', 'vl nf'],
  numCte: ['num. cte', 'num cte', 'numero cte', 'numeros cte', 'n cte', 'numero do cte', 'nº cte'],
  pago: ['total fatura revisada', 'total fatura rev.', 'total fatura rev', 'total fatura', 'valor fatura'],
  transportador: ['transportador', 'transportadora'],
  dtNF: [
    'dt nf', 'data nf', 'datanf', 'data da nf', 'data nota fiscal', 'dt nota fiscal',
    'data emissao', 'data de emissao', 'data emissão', 'data de emissão',
    'dt emissao', 'dt emissão', 'emissao nf', 'emissão nf',
    'data emissao nf', 'data emissão nf'
  ],
  dtCte: ['dt cte', 'dt ct-e', 'dt. cte', 'dt. ct-e', 'data cte', 'data ct-e', 'data cte-e', 'dt cte-e', 'data do cte', 'data do ct-e', 'data cte e'],
  devolucao: ['devolucao', 'devolução', 'e devolucao', 'retorno'],
  modalidade: ['modalidade', 'modal', 'mod'],
  tipoOp: ['tipo operacao', 'tipo operação', 'tipo op', 'operacao'],
  peso: ['peso', 'peso kg', 'peso (kg)'],
  destinatario: ['destinatario', 'destinatário'],
  ufEntrega: ['uf entrega nf', 'uf entrega cte', 'uf destino', 'uf destinatario', 'uf dest']
};

const QZ_B2C_ALIASES = {
  pedido: ['numero pedido', 'número pedido', 'n pedido', 'pedido'],
  nf: ['numeros nf', 'números nf', 'nota fiscal', 'n nota fiscal'],
  chaveNF: ['chaves acesso nf', 'chave acesso nf', 'chave nf', 'chave da nota fiscal', 'numeros nf', 'números nf'],
  dtColeta: ['data da coleta', 'data coleta'],
  dtNF: ['datas de emissao nf', 'datas de emissão nf', 'data emissao nf', 'data ct-e', 'data cte'],
  dtCte: ['datas de emissao ct-e', 'datas de emissao cte', 'data de emissao ct-e', 'data emissao ct-e', 'data ct-e', 'data cte'],
  numCte: ['numeros ct-e', 'numeros cte', 'números ct-e', 'numero ct-e', 'numero cte'],
  transportador: ['nome transportadora', 'transportadora', 'transportador'],
  destinatario: ['nome destinatario', 'nome destinatário', 'destinatario', 'destinatário'],
  valorProdutos: ['valor produtos', 'valor produto', 'vl produtos'],
  valorNF: ['total nf', 'valor total nf'],
  // "Fatura Total" (Out/2026+ layout) = Frete Peso + AD Valorem + GRIS; must win over the "frete" fuzzy match on "Frete Peso".
  pago: ['valor fatura', 'total fatura', 'fatura total', 'frete'],
  zona: ['zona entrega', 'zona de entrega', 'regiao entrega', 'região entrega', 'regiao de cobranca', 'regiao cobranca']
};

function findQzField(row, field, aliasesMap) {
  const aliases = aliasesMap[field];
  const entries = Object.entries(row);
  for (const alias of aliases) {
    const hit = entries.find(([k]) => normCol(k) === alias);
    if (hit && hit[1] !== null && hit[1] !== undefined && hit[1] !== '') return hit[1];
  }
  for (const alias of aliases) {
    const hit = entries.find(([k]) => {
      const nk = normCol(k);
      return nk.includes(alias) || alias.includes(nk);
    });
    if (hit && hit[1] !== null && hit[1] !== undefined && hit[1] !== '') return hit[1];
  }
  return null;
}

function nfFromNfeKey(key) {
  const s = String(key || '').replace(/\D/g, '');
  if (s.length >= 44) return s.slice(25, 34).replace(/^0+/, '') || '0';
  if (s.length >= 9) return s.slice(-9).replace(/^0+/, '') || '0';
  return s.replace(/^0+/, '') || '';
}

/** Drop copy/revision suffixes: " (002)", " - Cópia", " rev01", " v2", " final", " copy". */
function stripQzNameSuffixes(base) {
  let s = String(base || '').trim();
  let prev;
  do {
    prev = s;
    s = s.replace(/\s*\(\d{1,3}\)\s*$/, '')
      .replace(/\s*[-_]?\s*(?:c[oó]pia|copy|final)\s*$/i, '')
      .replace(/\s*[-_]?\s*(?:rev\.?\s*\d+|v\d+)\s*$/i, '')
      .trim();
  } while (s !== prev);
  return s;
}

const QZ_MES_ABREV_RE = 'jan|fev|mar|abr|mai|jun|jul|ago|set|out|nov|dez';

/** 1ªQ / 1Q / 1aQ / 1a Q / 1º Q / 1 Quinzena / 1ª quinzena / 2ªQZ / 2ªQZSET2026 (and 2…). */
function qzQuinzenaFromName(s) {
  const m = String(s || '').match(new RegExp(
    `(?:^|\\D)([12])\\s*(?:[ªº°]|[ao](?=\\s*\\.?\\s*q))?\\s*\\.?\\s*q(?:uinzena|z)?(?=[^a-z]|$|(?:${QZ_MES_ABREV_RE}))`, 'i'));
  if (m) return parseInt(m[1], 10);
  return /1\s*ª?\s*Q|1aQ/i.test(s) ? 1 : (/2\s*ª?\s*Q|2aQ/i.test(s) ? 2 : null);
}

function parseQuinzenalFileName(name) {
  const canal = /B2B/i.test(name) ? 'B2B' : (/B2C/i.test(name) ? 'B2C' : null);
  const baseName = stripQzNameSuffixes(String(name || '').replace(/\.xlsx?$/i, ''));
  const quinzena = qzQuinzenaFromName(baseName);
  let mes = null;
  let ano = null;
  const years = [...baseName.matchAll(/(?:^|\D)(20\d{2})(?!\d)/g)];
  const ym = years.length ? years[years.length - 1] : String(name || '').match(/(\d{4})/);
  if (ym) ano = parseInt(ym[1], 10);
  const norm = baseName.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  for (const [k, v] of Object.entries(QZ_MESES)) {
    const kk = k.normalize('NFD').replace(/[\u0300-\u036f]/g, '');
    if (norm.includes(kk)) { mes = v; break; }
  }
  if (!mes) {
    // Export names: "LOGISTICA EXTERNA DELTA Set_26 rev01" (abbreviated month + 2-digit year)
    // Glued "Detalhamento Fatura Q-BRASIL_2ªQZSET2026": abbreviation stuck to QZ, followed by the year
    const ab = norm.match(new RegExp(`(?:^|[^a-z])(${QZ_MES_ABREV_RE})(?=[^a-z]|$)[\\s_.\\/-]*(\\d{2}(?!\\d))?`))
      || norm.match(new RegExp(`(${QZ_MES_ABREV_RE})[\\s_.\\/-]*(20\\d{2}|\\d{2})(?!\\d)`));
    if (ab) {
      mes = QZ_MESES_ABREV[ab[1]];
      if (!ano && ab[2]) ano = ab[2].length === 4 ? parseInt(ab[2], 10) : 2000 + parseInt(ab[2], 10);
    }
  }
  const mesKey = ano && mes ? `${ano}-${String(mes).padStart(2, '0')}` : null;
  const mesLabel = mesKey ? fmtMesLabel(mesKey) : null;
  const quinzenaKey = ano && mes && quinzena ? `${mesKey}-Q${quinzena}` : null;
  const qLabel = quinzena && mes && ano ? `${quinzena}ªQ ${MESES_PT[mes - 1]}/${ano}` : name;
  const operator = qzOperatorFromText(name);
  const reportType = /detalhamento\s*(?:da\s*)?fatura/.test(norm) ? 'detalhamento'
    : (/logistica\s*externa/.test(norm) ? 'logistica-externa' : (/gestao\s*de\s*frete/.test(norm) ? 'gestao' : ''));
  return { canal, quinzena, mes, ano, mesKey, mesLabel, quinzenaKey, quinzenaLabel: qLabel, fileName: name, operator, reportType };
}

function mesKeyFromQuinzenaKey(qk) {
  if (!qk || qk === 'sem-quinzena') return 'sem-mes';
  const parts = qk.split('-');
  if (parts.length >= 2 && /^\d{4}$/.test(parts[0]) && /^\d{2}$/.test(parts[1])) return `${parts[0]}-${parts[1]}`;
  return 'sem-mes';
}

function resolveB2cRowMesKey(r, fileMeta) {
  const meta = fileMeta || r;
  // Prefer quinzena file month — same rule as B2B / enrichNF (match Unilog Resumo period).
  if (meta?.mesKey && meta.mesKey !== 'sem-mes') return meta.mesKey;
  if (r?.mesKey && r.mesKey !== 'sem-mes') return r.mesKey;
  const fromQz = mesKeyFromQuinzenaKey(r?.quinzenaKey || meta?.quinzenaKey);
  if (fromQz && fromQz !== 'sem-mes') return fromQz;
  if (meta?.mes && meta?.ano) return `${meta.ano}-${String(meta.mes).padStart(2, '0')}`;
  const d = parseSapBrDate(r?.dtColeta) || parseSapBrDate(r?.dtNF);
  if (d) {
    const k = monthKey(d);
    if (k && k !== 'sem-data') return k;
  }
  return 'sem-mes';
}

function resolveB2cRowMesLabel(r, mesKey, fileMeta) {
  if (mesKey && mesKey !== 'sem-mes') return fmtMesLabel(mesKey);
  const meta = fileMeta || r;
  if (meta?.mesLabel) return meta.mesLabel;
  return 'Sem mês';
}

function enrichB2cRowMesFields(r, fileMeta) {
  const mesKey = resolveB2cRowMesKey(r, fileMeta);
  r.mesKey = mesKey;
  r.mesLabel = resolveB2cRowMesLabel(r, mesKey, fileMeta);
  return r;
}

function quinzenaDateRange(meta) {
  if (!meta?.ano || !meta?.mes || !meta?.quinzena) return null;
  const start = new Date(meta.ano, meta.mes - 1, meta.quinzena === 1 ? 1 : 16);
  start.setHours(0, 0, 0, 0);
  const end = meta.quinzena === 1
    ? new Date(meta.ano, meta.mes - 1, 15, 23, 59, 59, 999)
    : new Date(meta.ano, meta.mes, 0, 23, 59, 59, 999);
  return { start, end };
}

function monthDateRange(ano, mes) {
  if (!ano || !mes) return null;
  const start = new Date(ano, mes - 1, 1);
  start.setHours(0, 0, 0, 0);
  const end = new Date(ano, mes, 0, 23, 59, 59, 999);
  return { start, end };
}

/** Quinzena of a day: 1–15 → Q1, 16–end → Q2 ("YYYY-MM-Qn"). */
function qzKeyOfDate(d) {
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-Q${d.getDate() <= 15 ? 1 : 2}`;
}

function qzKeyLabel(qk) {
  const p = parseQuinzenaKeyParts(qk);
  return p ? `${p.quinzena}ªQ ${MESES_PT[p.mes - 1]}/${p.ano}` : String(qk || '');
}

function qzPeriodFields(qk) {
  const p = parseQuinzenaKeyParts(qk);
  const mesKey = `${p.ano}-${String(p.mes).padStart(2, '0')}`;
  return { ano: p.ano, mes: p.mes, quinzena: p.quinzena, mesKey, mesLabel: fmtMesLabel(mesKey), quinzenaKey: qk, quinzenaLabel: qzKeyLabel(qk) };
}

/** Billing date of a line, first column present: B2B Dt CTE → Dt NF; B2C Datas de Emissão CT-e → Data da coleta → Dt NF. */
const QZ_LINE_DATE_FIELDS = {
  B2B: [['dtCte', 'Dt CTE'], ['dtNF', 'Dt NF']],
  B2C: [['dtCte', 'Data CT-e'], ['dtColeta', 'Data da coleta'], ['dtNF', 'Dt NF']]
};

function qzLineBillingDate(line, canal) {
  for (const [k, field] of QZ_LINE_DATE_FIELDS[canal] || QZ_LINE_DATE_FIELDS.B2B) {
    const d = parseSapBrDate(line?.[k]);
    if (d) return { d, field };
  }
  return null;
}

/**
 * Period of a quinzenal / export file from the dates of its own lines (file name and footer text change every send).
 * - Each line goes to the quinzena of its billing date; the file's period is the quinzena with most lines (tie: value).
 * - Full-month file → split [Q1, Q2]: both halves of that month have lines and the smaller half holds
 *   ≥ QZ_PERIOD_SPLIT_SHARE of the dated lines, or the name/footer only named a month (opts.monthOnly).
 * - Lines in any other quinzena are outliers (CT-e fora da quinzena): they stay in the file and its billed total.
 */
function qzPeriodFromLines(lines, canal, opts = {}) {
  const by = {};
  const fieldN = {};
  let dated = 0;
  (lines || []).forEach(r => {
    const bd = qzLineBillingDate(r, canal);
    if (!bd) return;
    const k = qzKeyOfDate(bd.d);
    const b = by[k] || (by[k] = { n: 0, v: 0 });
    b.n++;
    b.v += num(r.pago);
    fieldN[bd.field] = (fieldN[bd.field] || 0) + 1;
    dated++;
  });
  if (!dated) return null;
  const quinzenaKey = Object.entries(by).sort((a, b) => b[1].n - a[1].n || b[1].v - a[1].v)[0][0];
  const mesKey = quinzenaKey.slice(0, 7);
  const n1 = by[`${mesKey}-Q1`]?.n || 0;
  const n2 = by[`${mesKey}-Q2`]?.n || 0;
  const split = !!(n1 && n2 && (opts.monthOnly || Math.min(n1, n2) / dated >= QZ_PERIOD_SPLIT_SHARE));
  const keys = split ? [`${mesKey}-Q1`, `${mesKey}-Q2`] : [quinzenaKey];
  const outliers = { n: 0, v: 0, byKey: {} };
  Object.entries(by).forEach(([k, b]) => {
    if (keys.includes(k)) return;
    outliers.n += b.n;
    outliers.v += b.v;
    outliers.byKey[k] = b.n;
  });
  const field = Object.entries(fieldN).sort((a, b) => b[1] - a[1])[0][0];
  return { quinzenaKey, mesKey, split, keys, dated, undated: (lines || []).length - dated, by, outliers, field };
}

/**
 * Quinzenas of a file that really covers several months (each month with at least 3 documentos).
 * A quinzena nomeada com 1–2 CT-e fora do período não entra — esses continuam «fora da quinzena».
 */
function qzSpanQuinzenaKeys(per) {
  if (!per?.dated || !per.by) return [];
  const months = {};
  Object.entries(per.by).forEach(([k, b]) => {
    const m = String(k).slice(0, 7);
    if (!/^\d{4}-\d{2}$/.test(m)) return;
    months[m] = (months[m] || 0) + (b.n || 0);
  });
  const substantial = Object.keys(months).filter(m => months[m] >= 3);
  if (substantial.length < 2) return [];
  return Object.keys(per.by).filter(k => substantial.includes(String(k).slice(0, 7))).sort();
}

/** Half of mesKey a line of a split full-month file goes to (other months → nearest half; undated → null). */
function qzSplitKeyOfLine(line, canal, mesKey) {
  const bd = qzLineBillingDate(line, canal);
  if (!bd) return null;
  const k = qzKeyOfDate(bd.d);
  const m = k.slice(0, 7);
  return m === mesKey ? k : `${mesKey}-Q${m < mesKey ? 1 : 2}`;
}

function qzOutlierNote(out, canal, field, factor = 1) {
  if (!out?.n) return '';
  const where = Object.entries(out.byKey || {}).sort((a, b) => b[1] - a[1]).map(([k, n]) => `${n} em ${qzKeyLabel(k)}`).join(', ');
  return `${out.n} ${canal === 'B2C' ? 'linha(s)' : 'CT-e'} fora da quinzena (${field}: ${where}; ${fmtMoney(out.v * factor)}) — ficam no total do ficheiro`;
}

/**
 * Period of an uploaded file: the dates of its lines win; the file name and the export footer are fallback and
 * cross-check only (a disagreement becomes a warning on the file). Returns [{ rows, meta }]: one part, or two
 * when a full-month file is split by date into 1ªQ and 2ªQ (each with its share of the billed total).
 * opts.footer: parseQzExportFiltros result; opts.taxFactor: gross-up for exports (no Resumo).
 */
function qzPartsByDatePeriod(loaded, meta, opts = {}) {
  const canal = loaded.canal || meta.canal;
  const footer = opts.footer || {};
  const pad = m => String(m).padStart(2, '0');
  const footerMes = footer.ano && footer.mes ? `${footer.ano}-${pad(footer.mes)}` : null;
  const footerQk = footerMes && footer.quinzena ? `${footerMes}-Q${footer.quinzena}` : null;
  const nameQk = meta.quinzenaKey || null;
  const nameMes = meta.mesKey || null;
  const monthOnly = !(footer.quinzena || meta.quinzena) && !!(footerMes || nameMes);
  const per = qzPeriodFromLines(loaded.rows, canal, { monthOnly });
  const isExport = opts.taxFactor != null;
  const factor = isExport ? opts.taxFactor : qzTaxFactor(meta);
  const warnings = [];
  let keys;
  let source = 'datas';
  const namedPeriod = !!(footerQk || nameQk || footerMes || nameMes);
  const spanKeys = per && !namedPeriod ? qzSpanQuinzenaKeys(per) : [];
  const span = spanKeys.length >= 2;
  if (per) {
    if (span) {
      keys = spanKeys;
      const used = [...new Set(keys.map(k => fmtMesLabel(k.slice(0, 7))))].join(', ');
      warnings.push(`Vários meses no mesmo ficheiro (${per.field}) — cada cobrança fica no seu mês (${used})`);
    } else {
      keys = per.keys;
      const used = keys.map(qzKeyLabel).join(' + ');
      const check = (label, qk, mes) => {
        if (qk && !keys.includes(qk)) warnings.push(`${label} diz ${qzKeyLabel(qk)}, datas (${per.field}) indicam ${used} — usado ${used}`);
        else if (!qk && mes && mes !== per.mesKey) warnings.push(`${label} diz ${fmtMesLabel(mes)}, datas (${per.field}) indicam ${used} — usado ${used}`);
      };
      check('Nome', nameQk, nameMes);
      check('Rodapé', footerQk, footerMes);
      if (per.split && !monthOnly) {
        warnings.push(`Ficheiro com o mês inteiro (${per.field}) — dividido por data em ${used}`);
      }
    }
  } else if (footerQk || nameQk) {
    keys = [footerQk || nameQk];
    source = footerQk ? 'rodape' : 'nome';
    warnings.push(`Linhas sem ${canal === 'B2C' ? 'Data CT-e / coleta' : 'Dt CTE'} — período lido do ${footerQk ? 'rodapé' : 'nome'} (${qzKeyLabel(keys[0])})`);
  } else {
    if (isExport) return null;
    return [{ rows: loaded.rows, meta: { ...meta, periodSource: 'nome', periodWarnings: ['Sem datas nas linhas nem quinzena no nome'] } }];
  }
  const base = {
    periodSource: source,
    periodField: per?.field || null,
    nameQuinzenaKey: nameQk || undefined,
    footerQuinzenaKey: footerQk || undefined
  };
  const split = keys.length > 1;
  const byKey = new Map(keys.map(k => [k, []]));
  const spanSet = span ? new Set(keys) : null;
  loaded.rows.forEach(r => {
    let k;
    if (span) {
      const bd = qzLineBillingDate(r, canal);
      const dk = bd ? qzKeyOfDate(bd.d) : '';
      k = spanSet.has(dk) ? dk : (per.quinzenaKey || keys[0]);
    } else {
      k = split ? qzSplitKeyOfLine(r, canal, per.mesKey) : keys[0];
    }
    (byKey.get(k) || byKey.get(per?.quinzenaKey) || byKey.get(keys[0])).push(r);
  });
  const ext = (String(meta.fileName).match(/\.xlsx?$/i) || ['.xlsx'])[0];
  const stem = String(meta.fileName).replace(/\.xlsx?$/i, '');
  const parts = [];
  keys.forEach(k => {
    const rows = byKey.get(k);
    if (!rows.length) return;
    const p = qzPeriodFields(k);
    const partPer = per ? qzPeriodFromLines(rows, canal) : null;
    const out = { n: 0, v: 0, byKey: {} };
    if (partPer) {
      Object.entries(partPer.by).forEach(([bk, b]) => {
        if (bk === k) return;
        out.n += b.n;
        out.v += b.v;
        out.byKey[bk] = b.n;
      });
    }
    const partMeta = {
      ...meta, ...base, ...p,
      periodWarnings: [...warnings, ...(out.n ? [qzOutlierNote(out, canal, per.field, factor)] : [])],
      foraQz: out.n ? { n: out.n, pago: out.v * factor } : undefined
    };
    if (split) {
      const tag = span ? (p.quinzenaLabel || p.quinzenaKey) : `${p.quinzena}ªQ`;
      partMeta.fileName = `${stem} (${tag})${ext}`;
      partMeta.sourceFileName = meta.fileName;
      partMeta.periodSplit = true;
    }
    if (isExport || split) {
      const frete = rows.reduce((s, r) => s + num(r.pago), 0);
      partMeta.resumoTotalFrete = frete;
      partMeta.resumoImpostos = frete * (factor - 1);
      partMeta.resumoTotalComImpostos = frete * factor;
      if (split) partMeta.resumoTotalValorNF = null;
    }
    parts.push({ rows, meta: partMeta });
  });
  return parts;
}

/** Period / cross-check fields kept on a pack file entry. */
function qzPeriodFileFields(meta) {
  const o = {};
  ['periodSource', 'periodField', 'periodWarnings', 'foraQz', 'nameQuinzenaKey', 'footerQuinzenaKey', 'sourceFileName', 'periodSplit'].forEach(k => {
    const v = meta?.[k];
    if (v != null && !(Array.isArray(v) && !v.length)) o[k] = v;
  });
  return o;
}

function detectCanalFromWorkbook(wb) {
  let b2bScore = 0;
  let b2cScore = 0;
  for (const name of wb.SheetNames) {
    const raw = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: null });
    for (const row of raw.slice(0, 30)) {
      if (!Array.isArray(row)) continue;
      if (isQzB2BHeader(row)) b2bScore += 3;
      if (isQzB2CHeader(row)) b2cScore += 3;
    }
  }
  if (b2bScore > b2cScore) return 'B2B';
  if (b2cScore > b2bScore) return 'B2C';
  return null;
}

function isQzB2BHeader(cells) {
  const n = cells.map(c => normCol(c));
  return n.some(c => c === 'nota fiscal' || c === 'nf') && n.some(c => c.includes('total fatura'));
}

function isQzB2CHeader(cells) {
  const n = cells.map(c => normCol(c));
  const hasFrete = n.some(c => c.includes('valor fatura') || c === 'fatura total' || c.includes('valor produto') || c.includes('valor produtos'));
  const hasId = n.some(c => c.includes('total nf') || c.includes('pedido') || c.includes('chave') || c.includes('nota fiscal'));
  return hasFrete && hasId;
}

function normalizeQzB2BRow(row) {
  const dtCteRaw = findQzField(row, 'dtCte', QZ_B2B_ALIASES);
  const dtNFRaw = findQzField(row, 'dtNF', QZ_B2B_ALIASES);
  // Coerce Excel Date / serial / BR string at ingest so restore + month bucketing stay stable
  const dtCte = persistDateValue(dtCteRaw) || dtCteRaw;
  const dtNF = persistDateValue(dtNFRaw) || dtNFRaw;
  return {
    nf: findQzField(row, 'nf', QZ_B2B_ALIASES),
    valorNF: findQzField(row, 'valorNF', QZ_B2B_ALIASES),
    numCte: findQzField(row, 'numCte', QZ_B2B_ALIASES),
    pago: findQzField(row, 'pago', QZ_B2B_ALIASES),
    transportador: findQzField(row, 'transportador', QZ_B2B_ALIASES),
    dtNF,
    dtCte,
    devolucao: findQzField(row, 'devolucao', QZ_B2B_ALIASES),
    modalidade: findQzField(row, 'modalidade', QZ_B2B_ALIASES),
    tipoOp: findQzField(row, 'tipoOp', QZ_B2B_ALIASES),
    peso: findQzField(row, 'peso', QZ_B2B_ALIASES),
    destinatario: findQzField(row, 'destinatario', QZ_B2B_ALIASES),
    uf: normUf(findQzField(row, 'ufEntrega', QZ_B2B_ALIASES))
  };
}

function normalizeQzB2CRow(row) {
  const chave = findQzField(row, 'chaveNF', QZ_B2C_ALIASES);
  // "CNPJ Expedidor" contains "pedido" — keep it out of the fuzzy pedido match.
  const pedido = findQzField(
    Object.fromEntries(Object.entries(row).filter(([k]) => !normCol(k).includes('expedidor'))),
    'pedido', QZ_B2C_ALIASES);
  const nfDirect = findQzField(row, 'nf', QZ_B2C_ALIASES);
  const nfRaw = chave && /^\d{1,12}$/.test(String(chave).trim()) ? String(chave).trim() : null;
  let nf = nfRaw || (nfDirect ? String(nfDirect).trim() : null) || nfFromNfeKey(chave);
  if (!nf && pedido) nf = String(pedido).trim();
  return {
    pedido, nf, chaveNF: chave,
    dtColeta: findQzField(row, 'dtColeta', QZ_B2C_ALIASES),
    dtNF: findQzField(row, 'dtNF', QZ_B2C_ALIASES),
    dtCte: persistDateValue(findQzField(row, 'dtCte', QZ_B2C_ALIASES)),
    numCte: findQzField(row, 'numCte', QZ_B2C_ALIASES),
    transportador: findQzField(row, 'transportador', QZ_B2C_ALIASES),
    destinatario: findQzField(row, 'destinatario', QZ_B2C_ALIASES),
    valorProdutos: findQzField(row, 'valorProdutos', QZ_B2C_ALIASES),
    valorNF: findQzField(row, 'valorNF', QZ_B2C_ALIASES),
    pago: findQzField(row, 'pago', QZ_B2C_ALIASES),
    zona: findQzField(row, 'zona', QZ_B2C_ALIASES)
  };
}

function parseQzSheetRows(sheet, canal) {
  const raw = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: null });
  if (!raw.length) return { rows: [], headers: [] };
  const headerFn = canal === 'B2B' ? isQzB2BHeader : isQzB2CHeader;
  const normFn = canal === 'B2B' ? normalizeQzB2BRow : normalizeQzB2CRow;
  let headerIdx = raw.findIndex(row => Array.isArray(row) && headerFn(row));
  if (headerIdx < 0) return { rows: [], headers: [] };
  const headerRow = raw[headerIdx] || [];
  const headers = headerRow.map(h => String(h || '').trim()).filter(Boolean);
  const rows = [];
  let totalRowPago = null;
  for (let i = headerIdx + 1; i < raw.length; i++) {
    const line = raw[i];
    if (!Array.isArray(line) || line.every(c => c === null || c === undefined || c === '')) continue;
    const obj = {};
    headerRow.forEach((h, j) => { if (h) obj[h] = line[j] ?? null; });
    const row = normFn(obj);
    if (canal === 'B2B') {
      if (!row.nf || String(row.nf).trim() === '') continue;
      const nfStr = String(row.nf).trim().toLowerCase();
      if (nfStr === 'total' || nfStr === 'total geral') totalRowPago = num(row.pago);
      if (nfStr.includes('total') || nfStr === 'na') continue;
      // Export footer "Filtros aplicados: … 2026 (Ano) …" sits in the NF column — not a CT-e
      if (/filtros|[\r\n]/.test(nfStr) || (row.numCte == null && row.pago == null && row.valorNF == null)) continue;
    } else {
      if (!row.pago && !row.valorNF && !row.pedido) continue;
      if (String(row.pedido || '').toLowerCase().includes('pedido')) continue;
    }
    rows.push(row);
  }
  return { rows, headers, totalRowPago };
}

function qzResumoIsFreteCol(c) {
  const h = String(c || '');
  return h === 'total frete' || h === 'total do frete'
    || (/total/.test(h) && /frete/.test(h) && !/nf/.test(h));
}
function qzResumoIsImpCol(c) {
  const h = String(c || '');
  if (/iss|deduc/.test(h)) return false;
  return h === 'impostos' || h === 'imposto' || /^impostos?\b/.test(h);
}

/**
 * Folha Resumo: Total Frete + Impostos → "Total NF" final (pago com impostos).
 * Jan/2026 B2B: 101 405,72 frete + 12 854,24 imp = 114 259,96.
 * Q-BRASIL Nov/2026: coluna extra «Dedução ISS (2%)» e título RESUMO DAS FATURAS — o Resumo
 * pode não se chamar «Resumo»; percorre todas as folhas.
 */
function parseQzResumoTotals(wb) {
  if (!wb?.SheetNames?.length) return null;
  for (const name of wb.SheetNames) {
    const raw = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: null });
    if (!raw.length) continue;
    const looksResumo = /resumo/i.test(String(name))
      || raw.slice(0, 12).some(row => Array.isArray(row)
        && row.some(c => /resumo das faturas/i.test(String(c || ''))));
    let headerIdx = -1;
    let colFrete = -1;
    let colImp = -1;
    let colComImp = -1;
    let colValorNF = -1;
    for (let i = 0; i < Math.min(raw.length, 40); i++) {
      const row = raw[i];
      if (!Array.isArray(row)) continue;
      const norms = row.map(c => normCol(c));
      const iFrete = norms.findIndex(qzResumoIsFreteCol);
      const iImp = norms.findIndex(qzResumoIsImpCol);
      const totalNfIdxs = norms
        .map((c, j) => (c === 'total nf' || c === 'total n.f' || c === 'total n.f.' ? j : -1))
        .filter(j => j >= 0);
      if (iFrete < 0) continue;
      if (iImp < 0 && totalNfIdxs.length < 2 && !looksResumo) continue;
      headerIdx = i;
      colFrete = iFrete;
      colImp = iImp;
      colValorNF = totalNfIdxs.length ? totalNfIdxs[0] : -1;
      // Last "Total NF" (after Impostos / ISS) = frete + impostos (pago Unilog).
      colComImp = totalNfIdxs.length >= 2 ? totalNfIdxs[totalNfIdxs.length - 1] : -1;
      if (colComImp < 0) {
        const after = iImp >= 0 ? iImp : iFrete;
        for (let j = norms.length - 1; j > after; j--) {
          const h = norms[j];
          if (h === 'total nf' || (h.includes('total') && !h.includes('frete') && !h.includes('iss'))) {
            colComImp = j;
            break;
          }
        }
      }
      break;
    }
    if (headerIdx < 0) continue;

    const pickRow = (row) => {
      const totalFrete = num(row[colFrete]);
      const impostos = colImp >= 0 ? num(row[colImp]) : 0;
      let totalComImpostos = colComImp >= 0 ? num(row[colComImp]) : 0;
      if (!(totalComImpostos > 0) && totalFrete > 0) {
        totalComImpostos = impostos > 0 ? totalFrete + impostos : totalFrete * QZ_UNILOG_TAX_GROSSUP;
      }
      return {
        totalFrete,
        impostos: impostos || Math.max(0, totalComImpostos - totalFrete),
        totalComImpostos,
        totalValorNF: colValorNF >= 0 ? num(row[colValorNF]) : 0
      };
    };

    for (let i = headerIdx + 1; i < raw.length; i++) {
      const row = raw[i];
      if (!Array.isArray(row)) continue;
      const label = normCol(row.find(c => c != null && String(c).trim() !== '') || '');
      if (!label.includes('total geral')) continue;
      const out = pickRow(row);
      if (out.totalFrete > 0 || out.totalComImpostos > 0) return out;
    }
    // No "Total Geral" — sum operation rows (skip blanks).
    let totalFrete = 0, impostos = 0, totalComImpostos = 0, totalValorNF = 0;
    for (let i = headerIdx + 1; i < raw.length; i++) {
      const row = raw[i];
      if (!Array.isArray(row)) continue;
      const label = normCol(row.find(c => c != null && String(c).trim() !== '') || '');
      if (!label || label.includes('total')) continue;
      const p = pickRow(row);
      totalFrete += p.totalFrete;
      impostos += p.impostos;
      totalComImpostos += p.totalComImpostos;
      totalValorNF += p.totalValorNF;
    }
    if (totalFrete > 0 || totalComImpostos > 0) {
      return { totalFrete, impostos, totalComImpostos, totalValorNF };
    }
  }
  return null;
}

/** Scale Dados "Total Fatura" (sem impostos) → Resumo pago com impostos. */
function qzTaxFactor(fileMeta) {
  const frete = num(fileMeta?.resumoTotalFrete);
  const comImp = num(fileMeta?.resumoTotalComImpostos);
  if (frete > 0.01 && comImp > 0.01) return comImp / frete;
  // Dados "Total Fatura" is always without tax. If Resumo was not read (layout novo, ISS, etc.),
  // apply the Unilog 11,25% gross-up instead of leaving the net freight.
  return QZ_UNILOG_TAX_GROSSUP;
}

function attachQzResumoToMeta(wb, fileMeta) {
  const resumo = parseQzResumoTotals(wb);
  if (!resumo) return fileMeta;
  fileMeta.resumoTotalFrete = resumo.totalFrete;
  fileMeta.resumoImpostos = resumo.impostos;
  fileMeta.resumoTotalComImpostos = resumo.totalComImpostos;
  fileMeta.resumoTotalValorNF = resumo.totalValorNF;
  return fileMeta;
}

function loadQuinzenalFromWorkbook(wb, fileMeta) {
  const canal = fileMeta.canal || (/B2B/i.test(fileMeta.fileName) ? 'B2B' : 'B2C');
  attachQzResumoToMeta(wb, fileMeta);
  let best = { rows: [], headers: [], valid: 0, sheetName: wb.SheetNames[0] };
  for (const name of wb.SheetNames) {
    if (/resumo/i.test(String(name))) continue; // never treat Resumo as detail rows
    const parsed = parseQzSheetRows(wb.Sheets[name], canal);
    if (parsed.rows.length > best.valid) best = { ...parsed, sheetName: name, valid: parsed.rows.length };
  }
  return { ...best, meta: fileMeta, canal };
}

/**
 * Unilog "LOGISTICA EXTERNA <operador> <Mês>_<aa>" export (format B): one "Export" sheet with the same
 * CT-e columns as the quinzenal Dados plus Situação CTE / Validação CC / Total Fatura Revisada,
 * a "Total" row, a "Filtros aplicados" footer (Ano / Mês / Quinzena CTE) and no Resumo sheet.
 */
function isQzExportHeader(cells) {
  if (!isQzB2BHeader(cells)) return false;
  const n = cells.map(c => normCol(c));
  return n.some(c => c === 'situacao cte' || c === 'validacao cc' || c === 'eventointernoid' || c === 'total fatura revisada');
}

function detectQzExportWorkbook(wb) {
  const names = wb?.SheetNames || [];
  if (names.some(n => /resumo/i.test(String(n)))) return null;
  for (const name of names) {
    const raw = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: null });
    const headerIdx = raw.slice(0, 30).findIndex(row => Array.isArray(row) && isQzExportHeader(row));
    if (headerIdx < 0) continue;
    let filtros = '';
    for (let i = raw.length - 1; i > headerIdx && i >= raw.length - 20 && !filtros; i--) {
      const cell = (raw[i] || []).find(c => c != null && /filtros aplicados/i.test(String(c)));
      if (cell) filtros = String(cell);
    }
    return { sheetName: name, filtros };
  }
  return null;
}

/**
 * Footer "Filtros aplicados": Incluídos clauses give the period; an Excluídos clause with one quinzena
 * means the other one (Q-BRASIL "Incluídos 2026 + setembro · Excluídos … + 1ª Quinzena" = 2ªQ).
 */
function parseQzExportFiltros(text) {
  const t = normCol(String(text || '').replace(/[\r\n]+|\s+·\s+/g, ' '));
  if (!t) return {};
  const out = {};
  const parts = t.split(/(?=\b(?:incluidos|excluidos)\b)/);
  const inc = parts.filter(p => !/^excluidos\b/.test(p)).join(' ');
  const exc = parts.filter(p => /^excluidos\b/.test(p)).join(' ');
  const y = inc.match(/(20\d{2})\s*\(ano\)/) || t.match(/(20\d{2})\s*\(ano\)/);
  if (y) out.ano = parseInt(y[1], 10);
  const m = inc.match(/([a-z]+)\s*\(mes\)/) || t.match(/([a-z]+)\s*\(mes\)/);
  if (m) out.mes = QZ_MESES[m[1]] || QZ_MESES_ABREV[m[1].slice(0, 3)] || null;
  const qs = s => [...new Set([...s.matchAll(/([12])\s*[ªaº°]?\s*quinzena/g)].map(x => parseInt(x[1], 10)))];
  const qInc = qs(inc);
  const qExc = qs(exc).filter(q => !qInc.includes(q));
  if (qInc.length === 1) out.quinzena = qInc[0];
  else if (!qInc.length && qExc.length === 1) out.quinzena = 3 - qExc[0];
  const op = qzOperatorFromText(t);
  if (op) out.operator = op;
  return out;
}

/** Tax gross-up for an export without Resumo: same operator's latest quinzenal Resumo, else 11,25%. */
function qzExportTaxFactor(operator) {
  const ref = (quinzenalPack?.files || [])
    .filter(f => f.format !== 'export' && f.canal === 'B2B' && qzOperatorOf(f) === operator
      && num(f.resumoTotalFrete) > 0.01 && num(f.resumoTotalComImpostos) > 0.01)
    .sort((a, b) => String(b.quinzenaKey || '').localeCompare(String(a.quinzenaKey || '')))[0];
  return ref ? num(ref.resumoTotalComImpostos) / num(ref.resumoTotalFrete) : QZ_UNILOG_TAX_GROSSUP;
}

/**
 * Period of an export from its Dt CTE (qzPartsByDatePeriod); the footer (Ano / Mês / Quinzena CTE) and the name
 * are fallback + cross-check. A month-only export is split by Dt CTE (day ≤ 15 → 1ªQ).
 * Returns one loaded part per quinzena (same shape as loadQuinzenalFromWorkbook), with Resumo-like totals.
 */
function splitQzExportByQuinzena(loaded, meta, exp) {
  const f = parseQzExportFiltros(exp?.filtros);
  if (f.operator) meta.operator = f.operator;
  const factor = qzExportTaxFactor(qzOperatorOf(meta));
  const parts = qzPartsByDatePeriod({ ...loaded, canal: 'B2B' }, { ...meta, canal: 'B2B' }, { footer: f, taxFactor: factor });
  if (!parts?.length) return null;
  const exportFiltros = exp?.filtros ? String(exp.filtros).replace(/\s*[\r\n]+\s*/g, ' · ').slice(0, 300) : '';
  const linesFrete = loaded.rows.reduce((s, r) => s + num(r.pago), 0);
  if (loaded.totalRowPago != null && Math.abs(num(loaded.totalRowPago) - linesFrete) > 0.05) {
    const w = `Linha «Total» do ficheiro diz ${fmtMoney(num(loaded.totalRowPago))}, soma das linhas ${fmtMoney(linesFrete)} — usada a soma das linhas`;
    parts.forEach(p => { p.meta.periodWarnings = [w, ...(p.meta.periodWarnings || [])]; });
  }
  return parts.map(p => ({
    ok: true, rows: p.rows, headers: loaded.headers, sheetName: loaded.sheetName, canal: 'B2B',
    meta: {
      ...p.meta,
      format: 'export',
      sourceFileName: meta.fileName,
      exportPeriod: (f.quinzena || meta.quinzena) ? 'quinzena' : 'mes',
      exportFiltros,
      exportTotalRow: parts.length === 1 && loaded.totalRowPago != null ? loaded.totalRowPago : null,
      taxDerived: true,
      taxFactor: factor
    }
  }));
}

function aggregateQzB2BRows(rows, fileMeta) {
  const byNf = {};
  const taxFactor = qzTaxFactor(fileMeta);
  rows.forEach(r => {
    const key = normNFKey(r.nf);
    if (!key) return;
    if (!byNf[key]) {
      byNf[key] = {
        nf: String(r.nf).trim(), nfKey: key, valorNF: 0, pago: 0, nCteSet: new Set(),
        transportador: r.transportador || '', destinatario: r.destinatario || '',
        modalidade: r.modalidade || '', uf: normUf(r.uf),
        temDevolucao: false, ctes: [], dtNF: null, dtNFQz: null,
        mesKey: fileMeta.mesKey || mesKeyFromQuinzenaKey(fileMeta.quinzenaKey),
        mesLabel: fileMeta.mesLabel || (fileMeta.mesKey ? fmtMesLabel(fileMeta.mesKey) : ''),
        quinzenaKey: fileMeta.quinzenaKey, quinzenaLabel: fileMeta.quinzenaLabel, fileName: fileMeta.fileName,
        operator: qzOperatorOf(fileMeta)
      };
    }
    const g = byNf[key];
    if (num(r.valorNF) > g.valorNF) g.valorNF = num(r.valorNF);
    const cteKey = r.numCte != null && String(r.numCte).trim() !== '' ? String(r.numCte).trim() : null;
    // Duplicate QZ rows for the same CT-e — do not double-count pago / CT-e list.
    if (cteKey && g.nCteSet.has(cteKey)) return;
    if (cteKey) g.nCteSet.add(cteKey);
    // Dados "Total Fatura" is frete sem impostos; scale to Resumo com impostos.
    const pagoLine = num(r.pago) * taxFactor;
    g.pago += pagoLine;
    if (r.transportador && g.transportador === '') g.transportador = r.transportador;
    if (r.modalidade && !g.modalidade) g.modalidade = r.modalidade;
    if (r.dtNF) {
      const kept = pickEarliestDateValue(g.dtNF, r.dtNF);
      g.dtNF = kept;
      g.dtNFQz = kept;
    }
    const isDev = isDevolucaoFlag(r.devolucao);
    g.ctes.push({
      numCte: cteKey,
      dtCte: persistDateValue(r.dtCte) || r.dtCte || null,
      pago: pagoLine,
      devolucao: isDev,
      tipoOp: r.tipoOp || '',
      peso: num(r.peso),
      uf: normUf(r.uf) || g.uf || ''
    });
    if (!g.uf && r.uf) g.uf = normUf(r.uf);
    if (isDev) g.temDevolucao = true;
  });
  return Object.values(byNf).map(g => {
    const nCte = g.nCteSet.size || g.ctes.length || 1;
    return { ...g, nCte, nCteSet: undefined, taxFactor };
  });
}

/** Dt CTE outside the quinzena of the file that billed the CT-e → { dateKey, label } (Dt NF never flags). */
function qzCteForaQz(dtCte, quinzenaKey) {
  const d = parseSapBrDate(dtCte);
  if (!d || !parseQuinzenaKeyParts(quinzenaKey)) return null;
  const k = qzKeyOfDate(d);
  return k === quinzenaKey ? null : { dateKey: k, label: qzKeyLabel(k) };
}

/**
 * One line per distinct CT-e (NF + Num. CTE) across all quinzenal files, earliest quinzena first.
 * A CT-e repeated in a later file is not a new charge here; it is listed in qzAlsoIn on the kept line.
 */
function expandQzB2bToCteLines(b2bRows) {
  const lines = [];
  const seen = new Map();
  const transfKeys = buildTransfInternaKeys(b2bRows);
  const ordered = (b2bRows || []).slice().sort((a, b) =>
    String(a.quinzenaKey || a.mesKey || '').localeCompare(String(b.quinzenaKey || b.mesKey || '')));
  ordered.forEach(nf => {
    const qzMesKey = nf.mesKey || mesKeyFromQuinzenaKey(nf.quinzenaKey) || null;
    const qzMesLabel = nf.mesLabel || (qzMesKey && qzMesKey !== 'sem-mes' ? fmtMesLabel(qzMesKey) : '');
    const ctes = Array.isArray(nf.ctes) ? nf.ctes : [];
    const nfKey = nf.nfKey || normNFKey(nf.nf);
    if (ctes.length) {
      ctes.forEach(c => {
        const where = {
          quinzenaKey: nf.quinzenaKey || '', quinzenaLabel: nf.quinzenaLabel || '',
          fileName: nf.fileName || '', pago: num(c.pago)
        };
        const k = qzCteNumKey(c);
        const dupKey = k ? `${nfKey}|${k}` : '';
        if (dupKey && seen.has(dupKey)) {
          const first = seen.get(dupKey);
          (first.qzAlsoIn || (first.qzAlsoIn = [])).push(where);
          return;
        }
        const line = {
          nf: nf.nf,
          valorNF: nf.valorNF,
          transportador: nf.transportador || '-',
          modalidade: nf.modalidade || '-',
          destinatario: nf.destinatario || '',
          transfInterna: transfKeys.has(nfKey),
          dtNF: persistDateValue(nf.dtNF) || nf.dtNF || null,
          dtNFQz: persistDateValue(nf.dtNFQz || nf.dtNF) || nf.dtNFQz || nf.dtNF || null,
          numCte: c.numCte,
          qtdCte: 0,
          dtCte: persistDateValue(c.dtCte) || c.dtCte || null,
          pago: num(c.pago),
          devolucao: c.devolucao ? 'sim' : 'nao',
          tipoOp: c.tipoOp || '',
          peso: num(c.peso),
          uf: normUf(c.uf) || normUf(nf.uf),
          mesKey: qzMesKey,
          mesLabel: qzMesLabel,
          qzMesKey,
          qzFirst: where,
          qzAlsoIn: null,
          qzForaQz: qzCteForaQz(c.dtCte, where.quinzenaKey)
        };
        if (dupKey) seen.set(dupKey, line);
        lines.push(line);
      });
      return;
    }
    // Legacy pack without per-CT-e lines — one synthetic row per NF
    lines.push({
      nf: nf.nf,
      valorNF: nf.valorNF,
      transportador: nf.transportador || '-',
      modalidade: nf.modalidade || '-',
      destinatario: nf.destinatario || '',
      transfInterna: transfKeys.has(normNFKey(nf.nf)),
      dtNF: persistDateValue(nf.dtNF) || nf.dtNF || null,
      dtNFQz: persistDateValue(nf.dtNFQz || nf.dtNF) || nf.dtNFQz || nf.dtNF || null,
      numCte: null,
      qtdCte: nf.nCte || 1,
      dtCte: null,
      pago: num(nf.pago),
      devolucao: nf.temDevolucao ? 'sim' : 'nao',
      tipoOp: '',
      peso: 0,
      uf: normUf(nf.uf),
      mesKey: qzMesKey,
      mesLabel: qzMesLabel,
      qzMesKey
    });
  });
  const perNf = {};
  lines.forEach(l => {
    const k = normNFKey(l.nf);
    perNf[k] = (perNf[k] || 0) + (l.numCte != null && String(l.numCte).trim() !== '' ? 1 : (l.qtdCte || 1));
  });
  lines.forEach(l => { l.qtdCte = perNf[normNFKey(l.nf)]; });
  return lines;
}

/**
 * Build Análise CT-e boards from quinzenal B2B when Conciliacao CT-e×NF is absent.
 * One QZ line ≈ one CT-e (pago / devolução / Num. CTE / Dt CTE).
 */
function processCteAnalysisFromQuinzenal(opts = {}) {
  const b2b = quinzenalPack?.b2bRows || [];
  if (!b2b.length) return false;
  const lines = expandQzB2bToCteLines(b2b);
  if (!lines.length) return false;
  const nFiles = quinzenalPack?.files?.filter(f => f.canal === 'B2B').length || 0;
  const label = nFiles
    ? `Quinzenais B2B (${nFiles} ficheiro${nFiles !== 1 ? 's' : ''})`
    : 'Quinzenais B2B';
  const headers = ['Nota Fiscal', 'Valor NF', 'Num. CTE', 'Dt CTE', 'Total Fatura Rev.', 'Devolução', 'Transportador'];
  _fteSkipAutosave = true;
  try {
    processRows(lines, label, 'B2B QZ', headers, {
      source: 'quinzenal',
      switchTab: opts.switchTab !== false,
      autosave: false
    });
  } finally {
    _fteSkipAutosave = false;
  }
  if (currentNFs.length) fteMarkCompanyLoaded();
  return currentNFs.length > 0;
}

/** Async variant — yields so the UI can paint a spinner during large QZ→CT-e rebuilds. */
async function processCteAnalysisFromQuinzenalAsync(opts = {}) {
  const b2b = quinzenalPack?.b2bRows || [];
  if (!b2b.length) return false;
  await fteYield('A expandir linhas QZ…');
  const lines = expandQzB2bToCteLines(b2b);
  if (!lines.length) return false;
  const nFiles = quinzenalPack?.files?.filter(f => f.canal === 'B2B').length || 0;
  const label = nFiles
    ? `Quinzenais B2B (${nFiles} ficheiro${nFiles !== 1 ? 's' : ''})`
    : 'Quinzenais B2B';
  const headers = ['Nota Fiscal', 'Valor NF', 'Num. CTE', 'Dt CTE', 'Total Fatura Rev.', 'Devolução', 'Transportador'];
  _fteSkipAutosave = true;
  try {
    await processRowsAsync(lines, label, 'B2B QZ', headers, {
      source: 'quinzenal',
      switchTab: opts.switchTab !== false,
      autosave: false
    });
  } finally {
    _fteSkipAutosave = false;
  }
  if (currentNFs.length) fteMarkCompanyLoaded();
  return currentNFs.length > 0;
}

function cteNfsInQuinzena(range) {
  if (!range || !hasConciliacaoCte()) return [];
  return currentNFs.filter(nf => {
    if (isForaCobranca(nf)) return false;
    enrichNF(nf);
    const d = nf.dtRef || (nf.dtNF ? (parseSapBrDate(nf.dtNF) || (nf.dtNF instanceof Date ? nf.dtNF : null)) : null);
    if (!d || isNaN(d)) return false;
    return d >= range.start && d <= range.end;
  });
}

function cteNfsInMonth(ano, mes) {
  return cteNfsInQuinzena(monthDateRange(ano, mes));
}

function cteMesKeyFromNf(nf) {
  enrichNF(nf);
  return nf.mesRef === 'sem-data' ? 'sem-mes' : nf.mesRef;
}

function buildCteMonthTotalsMap() {
  const byMes = {};
  if (!hasConciliacaoCte()) return byMes;
  currentNFs.forEach(nf => {
    if (isForaCobranca(nf)) return;
    const k = cteMesKeyFromNf(nf);
    if (!byMes[k]) byMes[k] = { nfCount: 0, totalValorNF: 0, totalPago: 0, totalCte: 0 };
    const b = byMes[k];
    b.nfCount++;
    b.totalValorNF += nf.valorNF;
    b.totalPago += nf.pago;
    b.totalCte += nf.nCte || 0;
  });
  return byMes;
}

/**
 * Soma pago de CT-e inválidos Unilog nos quinzenais (já c/ impostos no pipeline).
 * Dedup por Num. CTE (+ chave de período para não misturar meses).
 */
function exclInvalidCtePagoFromB2b(b2bRows, keyFn) {
  const seen = new Set();
  let total = 0;
  const byKey = keyFn ? {} : null;
  (b2bRows || []).forEach((r, ri) => {
    const periodKey = keyFn ? (keyFn(r) || 'sem') : '';
    const fileKey = r.quinzenaKey || r.fileName || String(ri);
    const nfKey = r.nfKey || normNFKey(r.nf) || '';
    (r.ctes || []).forEach(c => {
      if (!isCteInvalidUnilog(c.numCte)) return;
      const cteK = normCteExclKey(c.numCte) || qzCteNumKey(c);
      if (!cteK) return;
      // Uma ocorrência por ficheiro/quinzena (CT-e em 2 QZ = 2 cobranças a retirar).
      const dedup = `${fileKey}|${nfKey}|${cteK}`;
      if (seen.has(dedup)) return;
      seen.add(dedup);
      const v = ctePagoRetiradoComImpostos(c);
      total += v;
      if (byKey) byKey[periodKey] = (byKey[periodKey] || 0) + v;
    });
  });
  return keyFn ? byKey : total;
}

function cteGrandTotalsFromNFs() {
  if (!hasConciliacaoCte()) {
    return { nfCount: 0, totalValorNF: 0, totalPago: 0, totalCte: 0 };
  }
  const billedNfs = currentNFs.filter(x => !isForaCobranca(x));
  if (currentSummary) {
    return {
      nfCount: currentSummary.totalNF,
      totalValorNF: currentSummary.totalValorNF,
      totalPago: currentSummary.totalPago,
      totalCte: billedNfs.reduce((s, x) => s + (x.nCte || 0), 0)
    };
  }
  return {
    nfCount: billedNfs.length,
    totalValorNF: billedNfs.reduce((s, x) => s + x.valorNF, 0),
    totalPago: billedNfs.reduce((s, x) => s + x.pago, 0),
    totalCte: billedNfs.reduce((s, x) => s + (x.nCte || 0), 0)
  };
}

/**
 * Accumulate one pack row into an NF aggregate. `into` must be a private object — never a pack row.
 * dedupCtes: same NF + Num. CTE in another file counts once (cross-quinzena repeat).
 */
function mergeQzB2BNf(into, r, opts) {
  into.valorNF = Math.max(into.valorNF, r.valorNF);
  if (r.dtNF || r.dtNFQz) {
    const picked = pickEarliestDateValue(into.dtNFQz || into.dtNF, r.dtNFQz || r.dtNF);
    into.dtNF = picked;
    into.dtNFQz = picked;
  }
  if (r.temDevolucao) into.temDevolucao = true;
  const rCtes = Array.isArray(r.ctes) ? r.ctes : [];
  const skipInvalid = !opts?.includeInvalidCte;
  if (opts?.dedupCtes && rCtes.length) {
    if (!Array.isArray(into.ctes)) into.ctes = [];
    if (!into._cteSeen) into._cteSeen = new Set(into.ctes.map(qzCteNumKey).filter(Boolean));
    rCtes.forEach(c => {
      const k = qzCteNumKey(c);
      if (k && into._cteSeen.has(k)) return;
      if (k) into._cteSeen.add(k);
      into.ctes.push({ ...c });
      if (skipInvalid && isCteInvalidUnilog(c.numCte)) return;
      into.pago += num(c.pago);
      into.nCte += 1;
    });
    return;
  }
  into.pago += skipInvalid ? qzRowPagoCobranca(r) : num(r.pago);
  into.nCte += skipInvalid ? qzRowNCteCobranca(r) : (Math.round(num(r.nCte)) || 0);
}

function quinzenaFromKey(qk) {
  const m = String(qk || '').match(/-Q([12])$/);
  return m ? parseInt(m[1], 10) : null;
}

function parseQuinzenaKeyParts(qk) {
  const m = String(qk || '').match(/^(\d{4})-(\d{2})-Q([12])$/);
  if (!m) return null;
  return { ano: parseInt(m[1], 10), mes: parseInt(m[2], 10), quinzena: parseInt(m[3], 10) };
}

function qzExpandKey(panel, mesKey) {
  return `${panel}:${mesKey}`;
}

function qzByMesKey(qzTotals) {
  const map = {};
  (qzTotals || []).forEach(q => {
    const k = q.mesKey || 'sem-mes';
    if (!map[k]) map[k] = [];
    map[k].push(q);
  });
  Object.values(map).forEach(arr => arr.sort((a, b) => (a.quinzena || 0) - (b.quinzena || 0)));
  return map;
}

function qzQuinzenaCellLabel(q) {
  const base = q.quinzena === 1 ? '1ª quinzena' : (q.quinzena === 2 ? '2ª quinzena' : (q.quinzenaLabel || 'Quinzena'));
  if (q.fileName && q.fileName !== base) {
    const safe = String(q.fileName).replace(/"/g, '&quot;');
    return `${base}<div class="qz-qz-file" title="${safe}">${safe}</div>`;
  }
  return base;
}

function buildB2BQuinzenaTotals(b2bRows) {
  const byQz = {};
  b2bRows.forEach(r => {
    const qk = r.quinzenaKey || 'sem-quinzena';
    if (!byQz[qk]) {
      byQz[qk] = {
        mesKey: r.mesKey || mesKeyFromQuinzenaKey(qk),
        mesLabel: r.mesLabel || (r.mesKey ? fmtMesLabel(r.mesKey) : ''),
        quinzenaKey: qk,
        quinzena: quinzenaFromKey(qk),
        quinzenaLabel: r.quinzenaLabel || (quinzenaFromKey(qk) ? `${quinzenaFromKey(qk)}ªQ` : qk),
        fileName: r.fileName || '',
        byNf: {}
      };
    }
    const nfKey = r.nfKey || normNFKey(r.nf);
    if (!nfKey) return;
    if (!byQz[qk].byNf[nfKey]) byQz[qk].byNf[nfKey] = { valorNF: 0, pago: 0, nCte: 0 };
    mergeQzB2BNf(byQz[qk].byNf[nfKey], r);
    if (r.fileName) byQz[qk].fileName = r.fileName;
  });
  return Object.values(byQz).map(b => {
    const nfs = Object.values(b.byNf);
    const out = {
      mesKey: b.mesKey, mesLabel: b.mesLabel,
      quinzenaKey: b.quinzenaKey, quinzena: b.quinzena,
      quinzenaLabel: b.quinzenaLabel, fileName: b.fileName,
      nfCountQz: nfs.length,
      totalValorNFQz: nfs.reduce((s, x) => s + x.valorNF, 0),
      totalPagoQz: nfs.reduce((s, x) => s + x.pago, 0),
      totalCteQz: nfs.reduce((s, x) => s + x.nCte, 0),
      nfCountCte: 0, totalValorNFCte: 0, totalPagoCte: 0, totalCteCte: 0
    };
    const pk = parseQuinzenaKeyParts(b.quinzenaKey);
    if (pk) {
      const cteList = cteNfsInQuinzena(quinzenaDateRange(pk));
      out.nfCountCte = cteList.length;
      out.totalValorNFCte = cteList.reduce((s, x) => s + x.valorNF, 0);
      out.totalPagoCte = cteList.reduce((s, x) => s + x.pago, 0);
      out.totalCteCte = cteList.reduce((s, x) => s + x.nCte, 0);
    }
    return out;
  }).sort((a, b) => compareMesRef(a.mesKey, b.mesKey) || (a.quinzena || 0) - (b.quinzena || 0));
}

function buildB2CQuinzenaTotals(b2cRows) {
  const byQz = {};
  b2cRows.forEach(r => {
    const mesKey = resolveB2cRowMesKey(r);
    const qk = r.quinzenaKey || 'sem-quinzena';
    const groupKey = `${mesKey}|${qk}`;
    if (!byQz[groupKey]) {
      byQz[groupKey] = {
        mesKey,
        mesLabel: resolveB2cRowMesLabel(r, mesKey),
        quinzenaKey: qk,
        quinzena: quinzenaFromKey(qk),
        quinzenaLabel: r.quinzenaLabel || (quinzenaFromKey(qk) ? `${quinzenaFromKey(qk)}ªQ` : qk),
        fileName: r.fileName || '',
        count: 0, totalVendas: 0, totalFrete: 0
      };
    }
    byQz[groupKey].count++;
    byQz[groupKey].totalVendas += r.valorNF;
    byQz[groupKey].totalFrete += r.pago;
    if (r.fileName) byQz[groupKey].fileName = r.fileName;
  });
  return Object.values(byQz).map(b => ({
    ...b,
    pctFrete: b.totalVendas ? b.totalFrete / b.totalVendas : 0
  })).sort((a, b) => compareMesRef(a.mesKey, b.mesKey) || (a.quinzena || 0) - (b.quinzena || 0));
}

function buildB2BMonthTotals(b2bRows) {
  const qzByMes = {};
  b2bRows.forEach(r => {
    const k = r.mesKey || mesKeyFromQuinzenaKey(r.quinzenaKey);
    if (!qzByMes[k]) {
      qzByMes[k] = {
        mesKey: k, mesLabel: r.mesLabel || (k !== 'sem-mes' ? fmtMesLabel(k) : 'Sem mês'),
        byNf: {}
      };
    }
    const nfKey = r.nfKey || normNFKey(r.nf);
    if (!nfKey) return;
    if (!qzByMes[k].byNf[nfKey]) qzByMes[k].byNf[nfKey] = { valorNF: 0, pago: 0, nCte: 0 };
    mergeQzB2BNf(qzByMes[k].byNf[nfKey], r);
  });
  const cteByMes = buildCteMonthTotalsMap();
  const allKeys = new Set([...Object.keys(qzByMes), ...Object.keys(cteByMes)]);
  return [...allKeys].map(k => {
    const qz = qzByMes[k];
    const cte = cteByMes[k];
    const nfs = qz ? Object.values(qz.byNf) : [];
    return {
      mesKey: k,
      mesLabel: qz?.mesLabel || (k !== 'sem-mes' ? fmtMesLabel(k) : 'Sem mês'),
      nfCountQz: nfs.length,
      totalValorNFQz: nfs.reduce((s, x) => s + x.valorNF, 0),
      totalPagoQz: nfs.reduce((s, x) => s + x.pago, 0),
      totalCteQz: nfs.reduce((s, x) => s + x.nCte, 0),
      nfCountCte: cte?.nfCount || 0,
      totalValorNFCte: cte?.totalValorNF || 0,
      totalPagoCte: cte?.totalPago || 0,
      totalCteCte: cte?.totalCte || 0
    };
  }).sort((a, b) => compareMesRef(a.mesKey, b.mesKey));
}

function buildB2CMonthTotals(b2cRows) {
  const byMes = {};
  b2cRows.forEach(r => {
    const k = resolveB2cRowMesKey(r);
    if (!byMes[k]) byMes[k] = { mesKey: k, mesLabel: resolveB2cRowMesLabel(r, k), count: 0, totalVendas: 0, totalFrete: 0 };
    byMes[k].count++; byMes[k].totalVendas += r.valorNF; byMes[k].totalFrete += r.pago;
  });
  return Object.values(byMes).map(b => ({
    ...b,
    pctFrete: b.totalVendas ? b.totalFrete / b.totalVendas : 0,
    freteMedio: b.count ? b.totalFrete / b.count : 0
  })).sort((a, b) => compareMesRef(a.mesKey, b.mesKey));
}

function aggregateB2cMonthGroup(group) {
  const t = { count: 0, totalVendas: 0, totalFrete: 0 };
  group.forEach(m => { t.count += m.count; t.totalVendas += m.totalVendas; t.totalFrete += m.totalFrete; });
  t.pctFrete = t.totalVendas ? t.totalFrete / t.totalVendas : 0;
  t.freteMedio = t.count ? t.totalFrete / t.count : 0;
  return t;
}

function aggregateB2bMonthGroup(group) {
  const t = {
    nfCountQz: 0, nfCountCte: 0,
    totalValorNFQz: 0, totalValorNFCte: 0,
    totalPagoQz: 0, totalPagoCte: 0,
    totalCteQz: 0, totalCteCte: 0
  };
  group.forEach(m => {
    t.nfCountQz += m.nfCountQz;
    t.nfCountCte += m.nfCountCte;
    t.totalValorNFQz += m.totalValorNFQz;
    t.totalValorNFCte += m.totalValorNFCte;
    t.totalPagoQz += m.totalPagoQz;
    t.totalPagoCte += m.totalPagoCte;
    t.totalCteQz += m.totalCteQz;
    t.totalCteCte += m.totalCteCte;
  });
  return t;
}

function buildB2bMonthDisplayRows(totals, cteGrand) {
  const out = [];
  const dated = totals.filter(m => m.mesKey !== 'sem-mes');
  const noData = totals.filter(m => m.mesKey === 'sem-mes');
  let lastYear = null;
  let yearGroup = [];

  dated.forEach(m => {
    const year = m.mesKey.slice(0, 4);
    if (lastYear && year !== lastYear && yearGroup.length) {
      out.push({ type: 'subtotal', label: `Total ${lastYear}`, year: lastYear, ...aggregateB2bMonthGroup(yearGroup) });
      yearGroup = [];
    }
    if (year !== lastYear) {
      out.push({ type: 'year', label: year, year });
      lastYear = year;
    }
    out.push({ type: 'month', ...m });
    yearGroup.push(m);
  });
  if (yearGroup.length && lastYear) {
    out.push({ type: 'subtotal', label: `Total ${lastYear}`, year: lastYear, ...aggregateB2bMonthGroup(yearGroup) });
  }
  noData.forEach(m => out.push({ type: 'month', ...m }));
  if (totals.length && fteCollectYears(dated.map(m => m.mesKey)).length > 1) {
    const t = aggregateB2bMonthGroup(totals);
    if (cteGrand) {
      t.nfCountCte = cteGrand.nfCount;
      t.totalValorNFCte = cteGrand.totalValorNF;
      t.totalPagoCte = cteGrand.totalPago;
      t.totalCteCte = cteGrand.totalCte;
    }
    out.push({ type: 'total', label: 'Total geral', ...t });
  }
  return out;
}

function buildB2cMonthDisplayRows(totals) {
  const out = [];
  const dated = totals.filter(m => m.mesKey !== 'sem-mes');
  const noData = totals.filter(m => m.mesKey === 'sem-mes');
  let lastYear = null;
  let yearGroup = [];

  dated.forEach(m => {
    const year = m.mesKey.slice(0, 4);
    if (lastYear && year !== lastYear && yearGroup.length) {
      out.push({ type: 'subtotal', label: `Total ${lastYear}`, year: lastYear, ...aggregateB2cMonthGroup(yearGroup) });
      yearGroup = [];
    }
    if (year !== lastYear) {
      out.push({ type: 'year', label: year, year });
      lastYear = year;
    }
    out.push({ type: 'month', ...m });
    yearGroup.push(m);
  });
  if (yearGroup.length && lastYear) {
    out.push({ type: 'subtotal', label: `Total ${lastYear}`, year: lastYear, ...aggregateB2cMonthGroup(yearGroup) });
  }
  noData.forEach(m => out.push({ type: 'month', ...m }));
  if (totals.length && fteCollectYears(dated.map(m => m.mesKey)).length > 1) {
    out.push({ type: 'total', label: 'Total geral', ...aggregateB2cMonthGroup(totals) });
  }
  return out;
}

function buildB2CRegionTotals(b2cRows) {
  const byReg = {};
  b2cRows.forEach(r => {
    const reg = String(r.zona || '').trim() || 'Sem região';
    if (!byReg[reg]) byReg[reg] = { regiao: reg, count: 0, totalVendas: 0, totalFrete: 0 };
    byReg[reg].count++;
    byReg[reg].totalVendas += r.valorNF;
    byReg[reg].totalFrete += r.pago;
  });
  return Object.values(byReg).map(b => ({
    ...b,
    pctFrete: b.totalVendas ? b.totalFrete / b.totalVendas : 0,
    freteMedio: b.count ? b.totalFrete / b.count : 0
  })).sort((a, b) => b.totalVendas - a.totalVendas);
}

function buildB2CYearTotals(monthTotals) {
  const byYear = {};
  monthTotals.forEach(m => {
    const year = m.mesKey === 'sem-mes' ? 'sem-ano' : m.mesKey.slice(0, 4);
    if (!byYear[year]) byYear[year] = { year, label: year === 'sem-ano' ? 'Sem ano' : year, count: 0, totalVendas: 0, totalFrete: 0 };
    byYear[year].count += m.count;
    byYear[year].totalVendas += m.totalVendas;
    byYear[year].totalFrete += m.totalFrete;
  });
  return Object.values(byYear).map(b => ({
    ...b,
    pctFrete: b.totalVendas ? b.totalFrete / b.totalVendas : 0,
    freteMedio: b.count ? b.totalFrete / b.count : 0
  })).sort((a, b) => String(a.year).localeCompare(String(b.year)));
}

function renderB2cKpiBlock(label, stats) {
  return `<div class="qz-year-kpi-block">
    <div class="qz-year-kpi-label">${label}</div>
    <div class="kpis">
      <div class="kpi"><div class="label">Entregas B2C</div><div class="value">${stats.count}</div></div>
      <div class="kpi"><div class="label">Vendas (Total NF)</div><div class="value">${fmtMoney(stats.totalVendas)}</div></div>
      <div class="kpi"><div class="label">Frete pago</div><div class="value">${fmtMoney(stats.totalFrete)}</div></div>
      <div class="kpi"><div class="label">% frete/vendas</div><div class="value">${fmtPct(stats.pctFrete)}</div></div>
    </div>
  </div>`;
}

function renderB2bCompareKpis(monthTotals, cteGrand, compareRows) {
  const t = aggregateB2bMonthGroup(monthTotals || []);
  const hasCteSide = hasConciliacaoCte();
  if (!hasCteSide) {
    return `<div class="qz-year-kpi-block">
      <div class="qz-year-kpi-label">Quinzenal B2B (vista só QZ)</div>
      <div class="kpis">
        <div class="kpi"><div class="label">NFs</div><div class="value">${t.nfCountQz}</div></div>
        <div class="kpi"><div class="label">Faturação QZ</div><div class="value">${fmtMoney(t.totalValorNFQz)}</div></div>
        <div class="kpi"><div class="label">Frete QZ</div><div class="value">${fmtMoney(t.totalPagoQz)}</div></div>
        <div class="kpi"><div class="label">CT-e (distintos)</div><div class="value">${t.totalCteQz}</div></div>
      </div>
    </div>`;
  }
  const fatCte = cteGrand?.totalValorNF ?? t.totalValorNFCte;
  const freteCte = cteGrand?.totalPago ?? t.totalPagoCte;
  const s = qzCompareSummary(compareRows || []);
  return `<div class="qz-year-kpi-block">
    <div class="qz-year-kpi-label">Faturação (valor NF)</div>
    <div class="kpis">
      <div class="kpi"><div class="label">Faturação QZ</div><div class="value">${fmtMoney(t.totalValorNFQz)}</div></div>
      <div class="kpi"><div class="label">Faturação CT-e</div><div class="value">${fmtMoney(fatCte)}</div></div>
      <div class="kpi flag"><div class="label">Δ total</div><div class="value">${fmtQzDiff(fatCte - t.totalValorNFQz, 1)}</div></div>
    </div>
  </div>
  <div class="qz-year-kpi-block">
    <div class="qz-year-kpi-label">Fretes cobrados</div>
    <div class="kpis">
      <div class="kpi"><div class="label">Frete QZ</div><div class="value">${fmtMoney(t.totalPagoQz)}</div></div>
      <div class="kpi"><div class="label">Frete CT-e</div><div class="value">${fmtMoney(freteCte)}</div></div>
      <div class="kpi flag"><div class="label">Δ total</div><div class="value">${fmtQzDiff(freteCte - t.totalPagoQz, 0.5)}</div></div>
    </div>
  </div>
  <div class="qz-year-kpi-block">
    <div class="qz-year-kpi-label">Confronto NF (quinzenal vs CT-e) <span style="font-weight:400;font-size:10px;color:var(--muted)">— clica para filtrar</span></div>
    <div class="kpis">
      <div class="kpi qz-kpi-filter" data-qz-filter="onlyQz" role="button" tabindex="0" title="NFs só no quinzenal B2B">
        <div class="label">Só quinzenal</div><div class="value">${s.onlyQz}</div>
      </div>
      <div class="kpi qz-kpi-filter" data-qz-filter="onlyCte" role="button" tabindex="0" title="NFs só no export CT-e">
        <div class="label">Só CT-e</div><div class="value">${s.onlyCte}</div>
      </div>
      <div class="kpi qz-kpi-filter" data-qz-filter="diff" role="button" tabindex="0" title="NFs em ambos com diferença de valor/frete/CT-e">
        <div class="label">Com diferença</div><div class="value">${s.diff}</div>
      </div>
      <div class="kpi"><div class="label">OK (match)</div><div class="value">${s.match}</div></div>
    </div>
  </div>`;
}

function renderB2bMonthTableRow(label, m, rowClass) {
  return `<tr class="${rowClass || 'qz-month-row'}"><td><strong>${label}</strong></td>
    <td class="right">${m.nfCountQz}</td><td class="right">${m.nfCountCte}</td><td class="right">${m.nfCountCte - m.nfCountQz}</td>
    <td class="right">${fmtMoney(m.totalValorNFQz)}</td><td class="right">${fmtMoney(m.totalValorNFCte)}</td>
    <td class="right">${fmtQzDiff(m.totalValorNFCte - m.totalValorNFQz, 1)}</td>
    <td class="right">${fmtMoney(m.totalPagoQz)}</td><td class="right">${fmtMoney(m.totalPagoCte)}</td>
    <td class="right">${fmtQzDiff(m.totalPagoCte - m.totalPagoQz, 0.5)}</td>
    <td class="right">${m.totalCteQz}</td><td class="right">${m.totalCteCte}</td><td class="right">${m.totalCteCte - m.totalCteQz}</td></tr>`;
}

function renderB2cMonthTableRow(label, m, rowClass) {
  const freteMedio = m.freteMedio ?? (m.count ? m.totalFrete / m.count : 0);
  return `<tr class="${rowClass || 'qz-month-row'}"><td><strong>${label}</strong></td>
    <td class="right">${m.count}</td><td class="right">${fmtMoney(m.totalVendas)}</td>
    <td class="right">${fmtMoney(m.totalFrete)}</td><td class="right">${fmtPct(m.pctFrete)}</td>
    <td class="right">${fmtMoney(freteMedio)}</td></tr>`;
}

function parseB2bQzDtNF(v) {
  if (!v) return null;
  const d = parseSapBrDate(v);
  if (d && !isNaN(d) && isPlausibleSapDate(d)) return d;
  if (v instanceof Date && !isNaN(v) && isPlausibleSapDate(v)) return v;
  return null;
}

function parseB2bCteDtNF(cte) {
  if (!cte) return null;
  enrichNF(cte);
  return cte.dtRef || parseB2bQzDtNF(cte.dtNF);
}

function fmtB2bCompareMesCell(r) {
  const qz = r.mesLabelQz || r.mesLabel || '';
  const cte = r.mesLabelCte || '';
  if (qz && cte && qz !== cte) return `${qz} · ${cte}`;
  return qz || cte || '-';
}

function fmtB2bCompareDateCell(r) {
  const qz = fmtDate(r.dtNFQz);
  const cte = fmtDate(r.dtNFCte);
  if (r.status === 'onlyQz') return qz;
  if (r.status === 'onlyCte') return cte;
  if (qz !== '-' && cte !== '-' && qz !== cte) {
    return `<span style="color:#b3261e" title="Data QZ vs CT-e/SAP">${qz} · ${cte}</span>`;
  }
  if (qz !== '-' && cte !== '-') return qz;
  return qz !== '-' ? qz : cte;
}

function buildB2BCompare(b2bRows) {
  const qzMap = {};
  b2bRows.forEach(r => {
    const k = r.nfKey;
    if (!qzMap[k]) {
      const ctes = (r.ctes || []).map(c => ({ ...c }));
      qzMap[k] = { ...r, ctes, _cteSeen: new Set(ctes.map(qzCteNumKey).filter(Boolean)) };
    } else mergeQzB2BNf(qzMap[k], r, { dedupCtes: true, includeInvalidCte: true });
  });
  const cteMap = {};
  // Only Conciliacao CT-e×NF counts as the CT-e side — QZ-derived currentNFs must not self-compare
  if (hasConciliacaoCte()) {
    currentNFs.forEach(nf => { const k = normNFKey(nf.nf); if (k) cteMap[k] = nf; });
  }
  const keys = new Set([...Object.keys(qzMap), ...Object.keys(cteMap)]);
  const rows = [];
  keys.forEach(k => {
    const qz = qzMap[k];
    const cte = cteMap[k];
    const valorNFQz = qz?.valorNF || 0;
    const valorNFCte = cte?.valorNF || 0;
    const pagoQz = qz?.pago || 0;
    const pagoCte = cte?.pago || 0;
    const nCteQz = qz?.nCte || 0;
    const nCteCte = cte?.nCte || 0;
    const dtNFQz = parseB2bQzDtNF(qz?.dtNF);
    const dtNFCte = parseB2bCteDtNF(cte);
    const mesKeyQz = qz?.mesKey || mesKeyFromQuinzenaKey(qz?.quinzenaKey) || '';
    const mesLabelQz = qz?.mesLabel || (mesKeyQz ? fmtMesLabel(mesKeyQz) : '');
    let mesKeyCte = '';
    let mesLabelCte = '';
    if (cte) {
      enrichNF(cte);
      mesKeyCte = cte.mesRef && cte.mesRef !== 'sem-data' ? cte.mesRef : '';
      mesLabelCte = mesKeyCte ? fmtMesLabel(mesKeyCte) : '';
    }
    let status = 'match';
    if (!cte && Object.keys(cteMap).length === 0) {
      // No Conciliacao loaded — QZ inventory view, not a mismatch
      status = 'qzView';
    } else if (qz && !cte) status = 'onlyQz';
    else if (!qz && cte) status = 'onlyCte';
    else if (Math.abs(valorNFQz - valorNFCte) > 1 || Math.abs(pagoQz - pagoCte) > 0.5 || nCteQz !== nCteCte) status = 'diff';
    rows.push({
      nfKey: k, nf: qz?.nf || cte?.nf || k,
      mesKey: mesKeyQz || mesKeyCte,
      mesKeyQz, mesKeyCte,
      mesLabel: mesLabelQz || mesLabelCte,
      mesLabelQz, mesLabelCte,
      dtNFQz, dtNFCte,
      quinzenaKey: qz?.quinzenaKey || '', quinzenaLabel: qz?.quinzenaLabel || '', fileName: qz?.fileName || '',
      valorNFQz, valorNFCte, diffValorNF: valorNFCte - valorNFQz,
      pagoQz, pagoCte, diffPago: pagoCte - pagoQz,
      nCteQz, nCteCte, diffCte: nCteCte - nCteQz, status,
      transportador: qz?.transportador || cte?.transportador || ''
    });
  });
  const ord = { onlyQz: 0, onlyCte: 1, diff: 2, match: 3 };
  return rows.sort((a, b) => (ord[a.status] ?? 9) - (ord[b.status] ?? 9) || String(a.nf).localeCompare(String(b.nf)));
}

function buildQuinzenalPack(fileResults, fileBinaries) {
  const b2bRows = [];
  const b2cRows = [];
  const files = [];
  const failedFiles = [];
  const binaries = { ...(fileBinaries || {}) };
  fileResults.forEach(fr => {
    if (!fr.ok) {
      failedFiles.push({ fileName: fr.fileName, error: fr.error || 'Erro desconhecido' });
      return;
    }
    const { meta, canal, rows, sheetName } = fr;
    if (canal === 'B2B') {
      const agg = aggregateQzB2BRows(rows, meta);
      b2bRows.push(...agg);
      const sumPago = agg.reduce((s, x) => s + x.pago, 0);
      // Prefer Resumo "com impostos" when present (authoritative Unilog total).
      const totalPago = num(meta.resumoTotalComImpostos) > 0 ? num(meta.resumoTotalComImpostos) : sumPago;
      files.push({
        fileName: meta.fileName, canal, operator: qzOperatorOf(meta), mesKey: meta.mesKey, mesLabel: meta.mesLabel,
        quinzenaKey: meta.quinzenaKey, quinzenaLabel: meta.quinzenaLabel,
        sheetName, rowCount: rows.length, nfCount: agg.length,
        totalValorNF: num(meta.resumoTotalValorNF) > 0
          ? num(meta.resumoTotalValorNF)
          : agg.reduce((s, x) => s + x.valorNF, 0),
        totalPago,
        totalPagoDados: sumPago,
        resumoTotalFrete: meta.resumoTotalFrete || null,
        resumoImpostos: meta.resumoImpostos || null,
        resumoTotalComImpostos: meta.resumoTotalComImpostos || null,
        totalCte: agg.reduce((s, x) => s + x.nCte, 0),
        ...(meta.reportType ? { reportType: meta.reportType } : {}),
        ...qzPeriodFileFields(meta),
        ...(meta.format === 'export' ? {
          format: 'export', sourceFileName: meta.sourceFileName, exportPeriod: meta.exportPeriod,
          exportFiltros: meta.exportFiltros, exportTotalRow: meta.exportTotalRow,
          taxDerived: true, taxFactor: meta.taxFactor
        } : {})
      });
    } else {
      const taxFactor = qzTaxFactor(meta);
      rows.forEach(r => {
        const row = enrichB2cRowMesFields({
          ...r, valorNF: num(r.valorNF) || num(r.valorProdutos), pago: num(r.pago) * taxFactor,
          quinzenaKey: meta.quinzenaKey, quinzenaLabel: meta.quinzenaLabel, fileName: meta.fileName,
          operator: qzOperatorOf(meta),
          mesKey: meta.mesKey, mesLabel: meta.mesLabel
        }, meta);
        b2cRows.push(row);
      });
      const sumPago = b2cRows.filter(r => r.fileName === meta.fileName).reduce((s, x) => s + num(x.pago), 0);
      const totalPago = num(meta.resumoTotalComImpostos) > 0 ? num(meta.resumoTotalComImpostos) : sumPago;
      files.push({
        fileName: meta.fileName, canal, operator: qzOperatorOf(meta), mesKey: meta.mesKey, mesLabel: meta.mesLabel,
        quinzenaKey: meta.quinzenaKey, quinzenaLabel: meta.quinzenaLabel,
        sheetName, rowCount: rows.length, nfCount: rows.length,
        totalValorNF: num(meta.resumoTotalValorNF) > 0
          ? num(meta.resumoTotalValorNF)
          : rows.reduce((s, x) => s + (num(x.valorNF) || num(x.valorProdutos)), 0),
        totalPago,
        resumoTotalFrete: meta.resumoTotalFrete || null,
        resumoImpostos: meta.resumoImpostos || null,
        resumoTotalComImpostos: meta.resumoTotalComImpostos || null,
        totalCte: rows.filter(x => x.numCte).length,
        ...(meta.reportType ? { reportType: meta.reportType } : {}),
        ...qzPeriodFileFields(meta)
      });
    }
  });
  const pack = {
    version: 2, updatedAt: new Date().toISOString(),
    cleanup: { version: QZ_PACK_CLEANUP_VERSION, at: new Date().toISOString() },
    files, failedFiles, b2bRows, b2cRows, fileBinaries: binaries
  };
  pruneQzExportOverlaps(pack);
  pack.b2bCompare = buildB2BCompare(pack.b2bRows);
  pack.b2bMonthTotals = buildB2BMonthTotals(pack.b2bRows);
  pack.b2bQuinzenaTotals = buildB2BQuinzenaTotals(pack.b2bRows);
  pack.b2cMonthTotals = buildB2CMonthTotals(b2cRows);
  pack.b2cQuinzenaTotals = buildB2CQuinzenaTotals(b2cRows);
  pack.b2cRegionTotals = buildB2CRegionTotals(b2cRows);
  return pack;
}

function qzFileCounts() {
  const files = quinzenalPack?.files || [];
  const failed = quinzenalPack?.failedFiles || [];
  return {
    b2c: files.filter(f => f.canal === 'B2C').length,
    b2b: files.filter(f => f.canal === 'B2B').length,
    total: files.length,
    failed: failed.length
  };
}

function qzFileCountNoteHtml() {
  const c = qzFileCounts();
  if (!c.total && !c.failed) return '';
  let s = `${c.b2c} ficheiro${c.b2c !== 1 ? 's' : ''} B2C · ${c.b2b} ficheiro${c.b2b !== 1 ? 's' : ''} B2B carregados`;
  const janB2b = (quinzenalPack?.files || []).filter(f => f.canal === 'B2B' && f.mesKey === '2026-01');
  if (janB2b.length) {
    const pago = janB2b.reduce((sum, f) => sum + num(f.totalPago), 0);
    s += ` · Jan/26 B2B: ${janB2b.length}Q · ${fmtMoney(pago)}`;
  }
  const noMes = (quinzenalPack?.files || []).filter(f => !f.mesKey);
  if (noMes.length) {
    s += ` · ${noMes.length} sem mês/quinzena (volta a carregar: ${noMes.map(f => f.fileName).join(', ')})`;
  }
  if (c.failed) {
    const details = (quinzenalPack.failedFiles || []).map(f => {
      const shortName = String(f.fileName || '').replace(/\.xlsx?$/i, '').replace(/^Gest[aã]o de frete DELTA[_ ]?B2[BC]\s*-\s*/i, '');
      const err = String(f.error || 'Erro desconhecido');
      const shortErr = /encript|MIP|rótulo|password/i.test(err)
        ? 'ENCRIPTADO — remove rótulo no Excel e Guardar Como sem proteção'
        : err;
      return `${shortName || f.fileName}: ${shortErr}`;
    }).join(' · ');
    s += ` · ${c.failed} com erro (${details})`;
  }
  return s;
}

function updateQzFileNote() {
  const el = $('qzFileNote');
  if (!el) return;
  const note = qzFileCountNoteHtml();
  if (note) { el.style.display = 'block'; el.textContent = note; }
  else { el.style.display = 'none'; el.textContent = ''; }
}

function qzCompareSummary(rows) {
  const s = { total: rows.length, onlyQz: 0, onlyCte: 0, diff: 0, match: 0, diffValor: 0 };
  rows.forEach(r => {
    s[r.status] = (s[r.status] || 0) + 1;
    if (Math.abs(r.diffValorNF) > 1) s.diffValor++;
  });
  return s;
}

function refreshQuinzenalCompare() {
  if (!quinzenalPack?.b2bRows) return;
  quinzenalPack.b2bCompare = buildB2BCompare(quinzenalPack.b2bRows);
  quinzenalPack.b2bMonthTotals = buildB2BMonthTotals(quinzenalPack.b2bRows);
  quinzenalPack.b2bQuinzenaTotals = buildB2BQuinzenaTotals(quinzenalPack.b2bRows);
  if (quinzenalPack.b2cRows) {
    quinzenalPack.b2cRows.forEach(r => enrichB2cRowMesFields(r));
    quinzenalPack.b2cMonthTotals = buildB2CMonthTotals(quinzenalPack.b2cRows);
    quinzenalPack.b2cQuinzenaTotals = buildB2CQuinzenaTotals(quinzenalPack.b2cRows);
    quinzenalPack.b2cRegionTotals = buildB2CRegionTotals(quinzenalPack.b2cRows);
  }
}

function updateQzProcessStatus() {
  /* qz status shown in fileStatus */
}

function syncQzUploadZone() {
  const fn = $('qzFn');
  const zone = $('qzZone');
  const list = $('qzFileList');
  const pending = fteQzPendingFiles.length;
  const saved = quinzenalPack?.files?.length || 0;
  if (pending) {
    if (fn) fn.textContent = `✓ ${pending} ficheiro(s) seleccionado(s)`;
    zone?.classList.add('loaded');
    if (list) {
      list.style.display = 'block';
      list.innerHTML = fteQzPendingFiles.map(f => `<div>${f.name}</div>`).join('');
    }
  } else if (saved) {
    const c = qzFileCounts();
    if (fn) fn.textContent = `✓ ${c.b2c} B2C · ${c.b2b} B2B carregados`;
    zone?.classList.add('loaded');
    if (list) {
      list.style.display = 'block';
      list.innerHTML = quinzenalPack.files.map(f => {
        const period = f.quinzenaLabel || f.mesLabel || 'sem quinzena';
        const by = f.periodSource === 'datas' && f.periodField ? ` pela ${f.periodField}` : '';
        const warn = (f.periodWarnings || []).map(w => `<div style="color:#b45309;padding-left:12px">⚠ ${fteEscAttr(w)}</div>`).join('');
        return `<div>${fteEscAttr(f.fileName)} <span style="color:var(--muted)">— ${f.format === 'export' ? 'export Unilog · ' : ''}${fteEscAttr(period)}${by}</span>${warn}</div>`;
      }).join('');
    }
  } else {
    if (fn) fn.textContent = '';
    zone?.classList.remove('loaded');
    if (list) { list.style.display = 'none'; list.innerHTML = ''; }
  }
  checkFteBtn();
  renderLoadCoverageSummary();
}

function setQzZoneLoaded(count) {
  syncQzUploadZone();
}

async function persistQuinzenalPack(pack, opts = {}) {
  if (typeof upsertExcelBinary !== 'function') {
    fteToastError('Persistência Excel indisponível — recarrega a página.');
    return false;
  }
  if (!pack?.files?.length) {
    console.warn('[fretes] persist quinzenal skip — empty pack');
    if (!opts.silent) fteToastError('Sem ficheiros quinzenais para guardar.');
    return false;
  }
  const slim = slimQuinzenalPackForPersist(pack);
  const json = JSON.stringify(slim);
  const buf = new TextEncoder().encode(json).buffer;
  const jsonBytes = buf.byteLength;
  if (jsonBytes > QZ_PERSIST_MAX_JSON_BYTES) {
    const msg = `Quinzenais demasiado grandes para guardar (${fmtByteSize(jsonBytes)} > ${fmtByteSize(QZ_PERSIST_MAX_JSON_BYTES)}). Reduz ficheiros ou contacta suporte.`;
    console.error('[fretes] persist quinzenal too large', fteCompany(), jsonBytes);
    fteToastError(msg);
    return false;
  }
  const slot = fteQuinzenalSlot();
  const counts = quinzenalPackCounts(slim) || qzFileCounts();
  const fileName = `quinzenal_${counts.total}_${counts.b2c}B2C_${counts.b2b}B2B.json`;
  console.log('[fretes] persist quinzenal', fteCompany(), slot, counts.total, 'files',
    counts.b2c, 'B2C', counts.b2b, 'B2B', 'jsonBytes', jsonBytes);
  try {
    await upsertExcelBinary(slot, fileName, buf);
    if (typeof fetchExcelFileMeta === 'function') {
      const verify = await fetchExcelFileMeta([slot]);
      const rec = verify[slot];
      if (!rec?.file_name) {
        const msg = `Quinzenais: guardado não confirmado na cloud (${fteCompany()}) — o servidor não devolveu metadados.`;
        console.error('[fretes] persist quinzenal verify failed', fteCompany(), slot, rec);
        fteToastError(msg);
        return false;
      }
    }
    // Never keep raw xlsx binaries after persist — slim JSON is enough for restore.
    if (pack?.fileBinaries) delete pack.fileBinaries;
    if (quinzenalPack?.fileBinaries) delete quinzenalPack.fileBinaries;
    syncQzUploadZone();
    updateQzFileNote();
    updateQzProcessStatus();
    updateFretesFileStatus();
    console.log('[fretes] persist quinzenal ok', fteCompany(), slot, fileName, 'jsonBytes', jsonBytes);
    if (!opts.silent) fteToast(`Quinzenais guardados: ${counts.b2c} B2C · ${counts.b2b} B2B`);
    return true;
  } catch (err) {
    console.error('[fretes] persist quinzenal', fteCompany(), slot, 'jsonBytes', jsonBytes, err);
    if (typeof isExcelFilesTableMissing === 'function' && isExcelFilesTableMissing(err)) {
      fteToastError('Tabela logistica_excel_files em falta no Supabase.');
    } else {
      fteToastError(`Erro ao guardar quinzenais (${counts.b2c} B2C · ${counts.b2b} B2B, ${fmtByteSize(jsonBytes)}): ${err.message || err}`);
    }
    return false;
  }
}

async function loadSavedQuinzenalPack(silent, meta, opts = {}) {
  if (typeof fetchExcelFiles !== 'function') return false;
  try {
    if (typeof syncCompanyDepotMap === 'function') syncCompanyDepotMap();
    const m = meta || await fetchExcelFiles([fteQuinzenalSlot()]);
    const rec = m[fteQuinzenalSlot()];
    if (!rec?.file_data) {
      if (rec?.file_name) {
        console.warn('[fretes] quinzenal metadata only', fteCompany(), rec.file_name);
        if (!silent) fteToastError('Quinzenais guardados só com nome — volta a carregar os Excels e clica Processar e Guardar.');
      }
      return false;
    }
    // Already have this pack in RAM — skip multi-MB base64→JSON parse
    if (quinzenalPack?.files?.length && _fteLoadedCompany === fteCompany()) {
      console.log('[fretes] quinzenal cache hit', fteCompany(), quinzenalPack.files.length, 'files');
      if (!opts?.deferCompare) refreshQuinzenalCompare();
      syncQzUploadZone();
      updateQzFileNote();
      updateQzProcessStatus();
      return true;
    }
    // Capture length BEFORE parse — parseQuinzenalPackFromRec nulls rec.file_data to free RAM.
    const dataLen = rec.file_data?.length || 0;
    let rawB64 = rec.file_data;
    await fteYield('A descodificar quinzenais…');
    const parsed = parseQuinzenalPackFromRec(rec);
    if (!parsed?.files?.length) {
      console.warn('[fretes] quinzenal parse empty', fteCompany(), rec.file_name, 'dataLen', dataLen);
      if (!silent) fteToastError('Quinzenais guardados corrompidos — volta a carregar os ficheiros e clica Processar e Guardar.');
      return false;
    }
    quinzenalPack = parsed;
    await fteYield('A verificar quinzenais…');
    try {
      await migrateQuinzenalPackOnLoad(parsed, rawB64, rec.file_name);
    } catch (err) {
      console.error('[fretes] quinzenal repair', fteCompany(), err);
    }
    rawB64 = null;
    const c = quinzenalPackCounts(quinzenalPack);
    console.log('[fretes] load quinzenal', fteCompany(), rec.file_name, 'dataLen', dataLen,
      'files', c?.total || 0, c?.b2c || 0, 'B2C', c?.b2b || 0, 'B2B');
    if (!opts?.deferCompare) {
      await fteYield('A calcular confrontos QZ…');
      refreshQuinzenalCompare();
    }
    syncQzUploadZone();
    updateQzFileNote();
    updateQzProcessStatus();
    if (!silent) fteToast(`Quinzenais restaurados: ${c?.b2c || 0} B2C · ${c?.b2b || 0} B2B`);
    if (!opts?.skipRender) {
      fteRenderActiveTab(document.querySelector('.fte-tab.active')?.dataset?.tab);
    }
    return true;
  } catch (err) {
    console.error('[fretes] load quinzenal', fteCompany(), err);
    if (!silent) fteToastError('Erro ao carregar quinzenais: ' + (err.message || err));
    return false;
  }
}

function diagnoseQzParseFailure(wb, canal) {
  const sheetNames = wb.SheetNames || [];
  if (!sheetNames.length) return 'Workbook sem folhas';
  const headerFn = canal === 'B2B' ? isQzB2BHeader : isQzB2CHeader;
  const headerHint = canal === 'B2B'
    ? 'Nota fiscal + Total fatura'
    : 'Pedido/chave NF + Valor fatura, Fatura Total ou Valor produto';
  for (const name of sheetNames) {
    const raw = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: null });
    if (!raw.length) continue;
    const headerIdx = raw.findIndex(row => Array.isArray(row) && headerFn(row));
    if (headerIdx < 0) continue;
    const parsed = parseQzSheetRows(wb.Sheets[name], canal);
    if (parsed.rows.length) return null;
    const cols = (parsed.headers || []).slice(0, 8).join(', ') || 'sem colunas';
    return `Folha "${name}": cabeçalho ${canal} reconhecido mas 0 linhas (${cols})`;
  }
  return `Cabeçalho ${canal} não encontrado (${headerHint}) — folhas: ${sheetNames.join(', ')}`;
}

function processQuinzenalFile(file) {
  return new Promise((resolve) => {
    const meta = parseQuinzenalFileName(file.name);
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const buf = e.target.result;
        if (isEncryptedOfficeArrayBuffer(buf)) {
          console.error('[fretes] qz encrypted OLE/MIP', file.name);
          resolve({ ok: false, fileName: file.name, error: encryptedOfficeUserMessage('qz') });
          return;
        }
        const wb = readWorkbookFromArrayBuffer(buf);
        if (!meta.canal) {
          const detected = detectCanalFromWorkbook(wb);
          if (detected) meta.canal = detected;
        }
        if (!meta.operator) meta.operator = detectQzOperatorFromWorkbook(wb) || 'DELTA';
        if (!meta.canal) { resolve({ ok: false, fileName: file.name, error: 'Canal B2B/B2C não detectado no nome nem nas folhas' }); return; }
        const loaded = loadQuinzenalFromWorkbook(wb, meta);
        if (!loaded.rows.length) {
          const err = diagnoseQzParseFailure(wb, meta.canal) || 'Sem linhas de detalhe';
          resolve({ ok: false, fileName: file.name, error: err });
          return;
        }
        const exp = meta.canal === 'B2B' ? detectQzExportWorkbook(wb) : null;
        if (exp) {
          const parts = splitQzExportByQuinzena(loaded, meta, exp);
          if (!parts?.length) {
            resolve({ ok: false, fileName: file.name, error: 'Export Unilog sem mês (filtros, nome ou Dt CTE)' });
            return;
          }
          parts[0].arrayBuffer = buf;
          console.log('[fretes] qz export ok', file.name, 'filtros', parts[0].meta.exportFiltros,
            'parts', parts.map(p => `${p.meta.quinzenaKey}: ${p.rows.length} linhas, frete ${p.meta.resumoTotalFrete.toFixed(2)}`
              + ` → c/ imp ${p.meta.resumoTotalComImpostos.toFixed(2)}`).join(' | '),
            'linha Total', loaded.totalRowPago);
          resolve({ ok: true, fileName: file.name, parts });
          return;
        }
        const parts = qzPartsByDatePeriod(loaded, meta);
        console.log('[fretes] qz file ok', file.name,
          'canal', meta.canal, 'nome', meta.quinzenaKey,
          'datas', parts.map(p => `${p.meta.quinzenaKey} (${p.rows.length} linhas, ${p.meta.periodField || p.meta.periodSource})`).join(' + '),
          'resumoComImp', meta.resumoTotalComImpostos || 0,
          'avisos', parts.flatMap(p => p.meta.periodWarnings || []));
        if (parts.length > 1) {
          resolve({
            ok: true, fileName: file.name,
            parts: parts.map((p, i) => ({ ok: true, ...loaded, rows: p.rows, meta: p.meta, canal: meta.canal, ...(i ? {} : { arrayBuffer: buf }) }))
          });
          return;
        }
        resolve({ ok: true, ...loaded, meta: parts[0].meta, canal: meta.canal, arrayBuffer: buf });
      } catch (err) {
        resolve({ ok: false, fileName: file.name, error: formatXlsxReadError(err, 'qz') });
      }
    };
    reader.onerror = () => resolve({ ok: false, fileName: file.name, error: 'Erro de leitura do ficheiro' });
    reader.readAsArrayBuffer(file);
  });
}

function fmtQzDiff(v, threshold) {
  if (Math.abs(v) <= (threshold ?? 0.01)) return '<span style="color:var(--green)">0</span>';
  const sign = v > 0 ? '+' : '';
  return `<span style="color:${v > 0 ? '#b3261e' : '#555'}">${sign}${fmtMoney(v)}</span>`;
}

function renderB2bQuinzenaRow(q) {
  return `<tr class="qz-qz-row"><td style="padding-left:26px">${qzQuinzenaCellLabel(q)}</td>
    <td class="right">${q.nfCountQz}</td><td class="right">${q.nfCountCte}</td><td class="right">${q.nfCountCte - q.nfCountQz}</td>
    <td class="right">${fmtMoney(q.totalValorNFQz)}</td><td class="right">${fmtMoney(q.totalValorNFCte)}</td>
    <td class="right">${fmtQzDiff(q.totalValorNFCte - q.totalValorNFQz, 1)}</td>
    <td class="right">${fmtMoney(q.totalPagoQz)}</td><td class="right">${fmtMoney(q.totalPagoCte)}</td>
    <td class="right">${fmtQzDiff(q.totalPagoCte - q.totalPagoQz, 0.5)}</td>
    <td class="right">${q.totalCteQz}</td><td class="right">${q.totalCteCte}</td><td class="right">${q.totalCteCte - q.totalCteQz}</td></tr>`;
}

function renderB2cQuinzenaRow(q) {
  return `<tr class="qz-qz-row"><td style="padding-left:26px">${qzQuinzenaCellLabel(q)}</td>
    <td class="right">${q.count}</td><td class="right">${fmtMoney(q.totalVendas)}</td>
    <td class="right">${fmtMoney(q.totalFrete)}</td><td class="right">${fmtPct(q.pctFrete)}</td></tr>`;
}

function bindQzExpandClicks(bodyEl, panel) {
  if (!bodyEl || bodyEl._qzExpandBound) return;
  bodyEl._qzExpandBound = true;
  bodyEl.addEventListener('click', e => {
    const tr = e.target.closest('tr.qz-expandable');
    if (!tr || tr.dataset.panel !== panel) return;
    const key = qzExpandKey(panel, tr.dataset.mes);
    if (qzExpandedMonths.has(key)) qzExpandedMonths.delete(key);
    else qzExpandedMonths.add(key);
    if (panel === 'b2b') renderQzB2b();
    else renderQzB2c();
  });
}

function fmtQzStatus(s) {
  return { match: '<span style="color:var(--green)">OK</span>', diff: '<span style="color:#b3261e">Diferença</span>',
    onlyQz: '<span style="color:#b3261e">Só quinzenal</span>', onlyCte: '<span style="color:#b3261e">Só CT-e</span>',
    qzView: '<span style="color:var(--muted)">Quinzenal</span>' }[s] || s;
}

function populateQzMonthFilters() {
  if (!quinzenalPack) return;
  ftePickYear(fteAllTransportYears());
  const year = fteYearFilter;
  const keys = [...new Set((quinzenalPack.b2bRows || []).map(r => r.mesKey || mesKeyFromQuinzenaKey(r.quinzenaKey)).filter(k => k && k !== 'sem-mes' && fteInYear(k, year)))].sort(compareMesRef);
  const sel = $('qzFilterQuinzena');
  if (sel) {
    const cur = sel.value;
    sel.innerHTML = '<option value="">Todos os meses</option>' + keys.map(k => {
      const lbl = quinzenalPack.b2bRows.find(r => (r.mesKey || mesKeyFromQuinzenaKey(r.quinzenaKey)) === k)?.mesLabel || fmtMesLabel(k);
      return `<option value="${k}">${lbl}</option>`;
    }).join('');
    sel.value = keys.includes(cur) ? cur : '';
  }
  const keysB2c = [...new Set((quinzenalPack.b2cRows || []).map(r => resolveB2cRowMesKey(r)).filter(k => k && k !== 'sem-mes' && fteInYear(k, year)))].sort(compareMesRef);
  const selB2c = $('qzB2cFilterQuinzena');
  if (selB2c) {
    const cur = selB2c.value;
    selB2c.innerHTML = '<option value="">Todos os meses</option>' + keysB2c.map(k => {
      const lbl = quinzenalPack.b2cRows.find(r => resolveB2cRowMesKey(r) === k)?.mesLabel || fmtMesLabel(k);
      return `<option value="${k}">${lbl}</option>`;
    }).join('');
    selB2c.value = keysB2c.includes(cur) ? cur : '';
  }
}

async function renderB2bCompareTab() {
  const empty = $('b2bEmpty');
  const content = $('b2bContent');
  const warn = $('qzWarn');
  if (quinzenalPack?.b2bRows?.length && !hasConciliacaoCte()) {
    await ensureCteLoadedForQz(true);
  }
  if (warn) {
    if (quinzenalPack?.b2bRows?.length && !hasConciliacaoCte()) {
      warn.style.display = 'block';
      warn.innerHTML = '<strong>Vista quinzenal:</strong> a <strong>Análise CT-e</strong> e este confronto usam os quinzenais B2B (pago, devolução, Num. CTE). '
        + 'Carrega também o <strong>ZFACT</strong> para anomalias SAP.';
    } else warn.style.display = 'none';
  }
  const hasB2b = !!(quinzenalPack?.b2bRows?.length);
  if (empty) empty.style.display = hasB2b ? 'none' : 'block';
  if (content) content.style.display = hasB2b ? 'block' : 'none';
  if (!hasB2b) return;
  updateQzFileNote();
  populateQzMonthFilters();
  refreshQuinzenalCompare();
  renderQzB2b();
  // Soften mismatch panels when QZ-only (no Conciliacao side)
  const missingPanels = document.querySelector('.qz-missing-panels');
  if (missingPanels) missingPanels.style.display = hasConciliacaoCte() ? '' : 'none';
  const mismatchTitle = missingPanels?.previousElementSibling;
  // section-title for mismatch is before the panels; hide its following description too via parent query
  const mismatchSection = $('exportB2bMismatchBtn')?.closest('.section-title');
  if (mismatchSection) mismatchSection.style.display = hasConciliacaoCte() ? '' : 'none';
  const mismatchHint = mismatchSection?.nextElementSibling;
  if (mismatchHint && mismatchHint.tagName === 'P') mismatchHint.style.display = hasConciliacaoCte() ? '' : 'none';
}

async function renderB2cAnalysisTab() {
  const empty = $('b2cEmpty');
  const content = $('b2cContent');
  const hasB2c = !!(quinzenalPack?.b2cRows?.length);
  if (empty) empty.style.display = hasB2c ? 'none' : 'block';
  if (content) content.style.display = hasB2c ? 'block' : 'none';
  if (!hasB2c) return;
  const note = $('b2cFileNote');
  if (note) {
    const fc = qzFileCounts();
    if (fc.b2c) {
      note.style.display = 'block';
      note.textContent = `${fc.b2c} ficheiro(s) B2C carregado(s)` + (fc.failed ? ` · ${fc.failed} com erro` : '');
    } else note.style.display = 'none';
  }
  populateQzMonthFilters();
  renderQzB2c();
}

function computeResumoTotal() {
  const cte = currentSummary;
  const b2cRows = quinzenalPack?.b2cRows || [];
  const b2bRows = quinzenalPack?.b2bRows || [];
  const fatCte = cte?.totalValorNF || 0;
  const b2cVendas = b2cRows.reduce((s, r) => s + num(r.valorNF), 0);
  const freteCte = cte?.totalPago || 0;
  const freteB2c = b2cRows.reduce((s, r) => s + num(r.pago), 0);
  const exclCte = fteAjustesDfb() ? FTE_UNILOG_INVALID_GROSS_TOTAL : 0;
  const freteQzB2b = b2bRows.reduce((s, r) => s + qzRowPagoCobranca(r), 0);
  const freteTotal = freteCte + freteB2c;
  const debitoUnilog = freteTotal;
  const deltaQzB2b = freteCte - freteQzB2b;
  return {
    fatCte, b2cVendas, fatTotal: fatCte + b2cVendas,
    freteCte, freteB2c, freteQzB2b, freteTotal, debitoUnilog, deltaQzB2b,
    exclCteInvalidos: exclCte,
    hasCte: !!cte, hasB2c: b2cRows.length > 0, hasB2bQz: b2bRows.length > 0
  };
}

function resumoMesKey(raw) {
  return raw === 'sem-data' ? 'sem-mes' : raw;
}

function resumoMesLabel(k, cteLabel) {
  if (k === 'sem-mes') return cteLabel || 'Sem data';
  return cteLabel || fmtMesLabel(k);
}

function enrichResumoMonthPct(t) {
  t.pctFreteB2b = t.fatCte > 0 ? t.freteCte / t.fatCte : null;
  t.pctFreteB2c = t.vendasB2c > 0 ? t.freteB2c / t.vendasB2c : null;
  t.pctFreteTotal = t.fatTotal > 0 ? t.freteTotal / t.fatTotal : null;
  return t;
}

function fmtResumoPct(v) {
  return v != null ? fmtPct(v) : '-';
}

function aggregateResumoMonthGroup(group) {
  const t = { fatCte: 0, vendasB2c: 0, freteCte: 0, freteB2c: 0, freteQzB2b: 0 };
  group.forEach(m => {
    t.fatCte += m.fatCte;
    t.vendasB2c += m.vendasB2c;
    t.freteCte += m.freteCte;
    t.freteB2c += m.freteB2c;
    t.freteQzB2b += m.freteQzB2b;
  });
  t.fatTotal = t.fatCte + t.vendasB2c;
  t.freteTotal = t.freteCte + t.freteB2c;
  t.deltaQzB2b = t.freteCte - t.freteQzB2b;
  return enrichResumoMonthPct(t);
}

function buildResumoMonthDisplayRows(totals) {
  const out = [];
  const dated = totals.filter(m => m.mesKey !== 'sem-mes');
  const noData = totals.filter(m => m.mesKey === 'sem-mes');
  let lastYear = null;
  let yearGroup = [];

  dated.forEach(m => {
    const year = m.mesKey.slice(0, 4);
    if (lastYear && year !== lastYear && yearGroup.length) {
      out.push({ type: 'subtotal', label: `Total ${lastYear}`, year: lastYear, ...aggregateResumoMonthGroup(yearGroup) });
      yearGroup = [];
    }
    if (year !== lastYear) {
      out.push({ type: 'year', label: year, year });
      lastYear = year;
    }
    out.push({ type: 'month', ...m });
    yearGroup.push(m);
  });
  if (yearGroup.length && lastYear) {
    out.push({ type: 'subtotal', label: `Total ${lastYear}`, year: lastYear, ...aggregateResumoMonthGroup(yearGroup) });
  }
  noData.forEach(m => out.push({ type: 'month', ...m }));
  if (totals.length && fteCollectYears(dated.map(m => m.mesKey)).length > 1) {
    out.push({ type: 'total', label: 'Total geral', ...aggregateResumoMonthGroup(totals) });
  }
  return out;
}

function renderResumoMonthTableRow(label, m, rowClass) {
  if (fteIsQbrasil()) {
    return `<tr class="${rowClass || 'qz-month-row'}"><td><strong>${label}</strong></td>
      <td class="right">${fmtMoney(m.fatCte)}</td>
      <td class="right">${fmtMoney(m.freteCte)}</td>
      <td class="right">${fmtMoney(m.freteQzB2b)}</td>
      <td class="right">${fmtQzDiff(m.deltaQzB2b, 0.5)}</td>
      <td class="right">${fmtResumoPct(m.pctFreteB2b)}</td></tr>`;
  }
  return `<tr class="${rowClass || 'qz-month-row'}"><td><strong>${label}</strong></td>
    <td class="right">${fmtMoney(m.fatCte)}</td><td class="right">${fmtMoney(m.vendasB2c)}</td><td class="right">${fmtMoney(m.fatTotal)}</td>
    <td class="right">${fmtMoney(m.freteCte)}</td><td class="right">${fmtMoney(m.freteB2c)}</td><td class="right">${fmtMoney(m.freteTotal)}</td>
    <td class="right">${fmtMoney(m.freteQzB2b)}</td>
    <td class="right">${fmtQzDiff(m.deltaQzB2b, 0.5)}</td>
    <td class="right">${fmtResumoPct(m.pctFreteB2b)}</td><td class="right">${fmtResumoPct(m.pctFreteB2c)}</td><td class="right">${fmtResumoPct(m.pctFreteTotal)}</td></tr>`;
}

function buildResumoMonthlyRows() {
  const cteByMes = {};
  (monthlyRows.length ? monthlyRows : computeMonthly(currentNFs)).forEach(m => {
    const k = resumoMesKey(m.mesRef);
    cteByMes[k] = { mesLabel: m.mesLabel, fatCte: m.totalValorNF, freteCte: m.totalPago };
  });
  const b2cByMes = {};
  (quinzenalPack?.b2cMonthTotals || []).forEach(m => {
    b2cByMes[m.mesKey] = { vendas: m.totalVendas, frete: m.totalFrete };
  });
  const b2bQzByMes = {};
  // Recompute from rows so CT-e inválidos Unilog saem do Total Custo / Resumo mesmo com pack antigo em memória.
  const b2bMonthSrc = (quinzenalPack?.b2bRows?.length)
    ? buildB2BMonthTotals(quinzenalPack.b2bRows)
    : (quinzenalPack?.b2bMonthTotals || []);
  b2bMonthSrc.forEach(m => {
    b2bQzByMes[m.mesKey] = { freteQz: m.totalPagoQz };
  });
  const keys = [...new Set([...Object.keys(cteByMes), ...Object.keys(b2cByMes), ...Object.keys(b2bQzByMes)])]
    .filter(k => k).sort(compareMesRef);
  return keys.map(k => {
    const c = cteByMes[k] || {};
    const b2c = b2cByMes[k] || {};
    const b2b = b2bQzByMes[k] || {};
    const fatCte = c.fatCte || 0;
    const vendasB2c = b2c.vendas || 0;
    const freteCte = c.freteCte || 0;
    const freteB2c = b2c.frete || 0;
    const freteQzB2b = b2b.freteQz || 0;
    return enrichResumoMonthPct({
      mesKey: k,
      mesLabel: resumoMesLabel(k, c.mesLabel),
      fatCte, vendasB2c, fatTotal: fatCte + vendasB2c,
      freteCte, freteB2c, freteTotal: freteCte + freteB2c,
      freteQzB2b, deltaQzB2b: freteCte - freteQzB2b
    });
  });
}

// ── NF da Unilog (fretes) — várias por mês e canal, por empresa, autosave na cloud ──
const NF_UNI_SLOT = 'fretes_nf_unilog';
const NF_UNI_SAVE_DELAY_MS = 1000;
/** Diferença até R$ 1 entre a NF e o apurado conta como igual. */
const NF_UNI_TOL = 1;
/** co → { id: { id, mesKey, canal, nf, valor, updatedAt } } */
const nfUniByCo = {};
const nfUniLoaded = new Set();
const nfUniLoading = new Set();
const nfUniDirty = {};
let nfUniTimer = null;
let nfUniSaving = null;
let nfUniSort = { col: 'mes', dir: 1 };
const NF_UNI_COLUMNS = [
  { key: 'mes', label: 'Mês' },
  { key: 'canal', label: 'Canal' },
  { key: 'nfs', label: 'NF da Unilog (número e valor)' },
  { key: 'total', label: 'Total NF', right: true, title: 'Soma das NF deste mês e canal, já com imposto' },
  { key: 'bruto', label: 'Apurado s/ ajustes', right: true, title: 'Frete das quinzenais com imposto, ainda com os CT-e depois abatidos. Transferências internas nunca pagas ficam de fora.' },
  { key: 'difBruto', label: 'Dif. s/ ajustes', right: true, title: 'Total NF − apurado sem ajustes. Positivo: a Unilog faturou mais do que o relatório quinzenal.' },
  { key: 'liq', label: 'Apurado c/ ajustes', right: true, title: 'O mesmo apurado depois dos ajustes validados (CT-e já aceites pela Unilog). Igual ao Total Custo Unilog.' },
  { key: 'difLiq', label: 'Dif. c/ ajustes', right: true, title: 'Total NF − apurado com ajustes. Positivo: a Unilog faturou mais do que o que fica a pagar.' }
];

/** Q-BRASIL: a Unilog faturou em Abr/2026 o apurado de Jan–Abr (excepção única). */
const NF_UNI_QB_BUNDLE_MONTHS = ['2026-01', '2026-02', '2026-03', '2026-04'];
const NF_UNI_QB_BUNDLE_INVOICE_MES = '2026-04';
const NF_UNI_QB_BUNDLE_CANAL = 'B2B';

function nfUniQbBundleRole(mes, canal) {
  if (!fteIsQbrasil() || canal !== NF_UNI_QB_BUNDLE_CANAL) return '';
  if (!NF_UNI_QB_BUNDLE_MONTHS.includes(mes)) return '';
  return mes === NF_UNI_QB_BUNDLE_INVOICE_MES ? 'invoice' : 'covered';
}

function nfUniCanais() { return fteIsQbrasil() ? ['B2B'] : ['B2B', 'B2C']; }
function nfUniMap(co = fteCompany()) { return nfUniByCo[co] || (nfUniByCo[co] = {}); }
function nfUniIsBlank(e) { return !e || (!String(e.nf || '').trim() && !num(e.valor)); }

/** «1.500» é mil e quinhentos; «1.500,20» e «1500.20» também são aceites. */
function parseNfUniValor(v) {
  const s = String(v ?? '').replace(/R\$|\s/gi, '');
  return num(/^-?\d{1,3}(\.\d{3})+$/.test(s) ? s.replace(/\./g, '') : s);
}
function fmtNfUniValor(v) {
  return num(v) ? num(v).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '';
}

/** Lança erro se o registo estiver ilegível — assim nunca se grava por cima de dados que não se leram. */
function decodeNfUniRec(rec) {
  if (!rec?.file_data) return {};
  return JSON.parse(new TextDecoder().decode(base64ToArrayBuffer(rec.file_data)))?.entries || {};
}

/** Cloud + edições locais por gravar + linhas ainda em branco. */
function mergeNfUniLocal(co, entries) {
  const local = nfUniByCo[co] || {};
  const out = { ...entries };
  (nfUniDirty[co] || new Set()).forEach(id => {
    if (local[id]) out[id] = local[id];
    else delete out[id];
  });
  Object.keys(local).forEach(id => { if (nfUniIsBlank(local[id])) out[id] = local[id]; });
  return out;
}

async function loadNfUni(co = fteCompany()) {
  if (nfUniLoading.has(co)) return;
  nfUniLoading.add(co);
  try {
    while (nfUniSaving) await nfUniSaving;
    if (nfUniDirty[co]?.size) await flushNfUni();
    while (nfUniSaving) await nfUniSaving;
    const remote = decodeNfUniRec(await fetchExcelRecForCompany(co, NF_UNI_SLOT, true));
    nfUniByCo[co] = mergeNfUniLocal(co, remote);
    nfUniLoaded.add(co);
    if (co === fteCompany()) renderNfUni();
  } catch (err) {
    console.warn('[fretes] load NF Unilog', co, err);
    if (co === fteCompany()) setNfUniStatus('Não consegui ler as NF guardadas. Volta a abrir esta aba.', false);
  } finally {
    nfUniLoading.delete(co);
  }
}

function setNfUniStatus(msg, ok) {
  const el = $('nfUniStatus');
  if (!el) return;
  el.textContent = msg;
  el.style.color = ok === false ? '#b3261e' : 'var(--muted)';
}

function touchNfUni(co, id) {
  (nfUniDirty[co] || (nfUniDirty[co] = new Set())).add(id);
  setNfUniStatus('A guardar…');
  clearTimeout(nfUniTimer);
  nfUniTimer = setTimeout(() => { flushNfUni(); }, NF_UNI_SAVE_DELAY_MS);
}

/** Read-merge-write: só mexe nas NF editadas aqui. */
async function flushNfUni() {
  clearTimeout(nfUniTimer);
  nfUniTimer = null;
  while (nfUniSaving) await nfUniSaving;
  const cos = Object.keys(nfUniDirty).filter(co => nfUniDirty[co].size);
  if (!cos.length) return true;
  nfUniSaving = (async () => {
    let ok = true;
    for (const co of cos) {
      const ids = [...nfUniDirty[co]];
      nfUniDirty[co] = new Set();
      try {
        const entries = decodeNfUniRec(await fetchExcelRecForCompany(co, NF_UNI_SLOT, true));
        const local = nfUniMap(co);
        ids.forEach(id => {
          if (nfUniIsBlank(local[id])) delete entries[id];
          else entries[id] = { ...local[id] };
        });
        const json = JSON.stringify({ version: 1, company: co, updatedAt: new Date().toISOString(), entries });
        await upsertExcelB64ForCompany(co, NF_UNI_SLOT, `nf_unilog_${Object.keys(entries).length}.json`,
          arrayBufferToBase64(new TextEncoder().encode(json).buffer));
        nfUniByCo[co] = mergeNfUniLocal(co, entries);
      } catch (err) {
        ok = false;
        ids.forEach(id => nfUniDirty[co].add(id));
        console.error('[fretes] guardar NF Unilog', co, err);
      }
    }
    const pending = Object.keys(nfUniDirty).some(c => nfUniDirty[c]?.size);
    setNfUniStatus(ok ? (pending ? 'A guardar…' : 'Guardado ✓') : 'Erro ao guardar. Nova tentativa em 5 s', ok);
    if (!ok) nfUniTimer = setTimeout(() => { flushNfUni(); }, 5000);
    return ok;
  })();
  try { return await nfUniSaving; }
  finally {
    nfUniSaving = null;
    if (!nfUniTimer && Object.keys(nfUniDirty).some(c => nfUniDirty[c]?.size)) {
      nfUniTimer = setTimeout(() => { flushNfUni(); }, 0);
    }
  }
}

/** Apurado B2B por mês: bruto = quinzenal como cobrado; líquido = já sem os CT-e de ajuste. */
function nfUniApuradoMaps() {
  const brutoB2b = {};
  const liqB2b = {};
  (quinzenalPack?.b2bRows || []).forEach(r => {
    const k = r.mesKey || mesKeyFromQuinzenaKey(r.quinzenaKey);
    if (!k || qzRowIsTransf(r)) return;
    brutoB2b[k] = (brutoB2b[k] || 0) + num(r.pago);
    liqB2b[k] = (liqB2b[k] || 0) + qzRowPagoCobranca(r);
  });
  const b2c = {};
  getFretesMonthlyCustoRows().forEach(m => {
    b2c[m.mesKey] = num(m.freteB2c);
    if (!(liqB2b[m.mesKey] > 0) && num(m.freteB2b) > 0) {
      liqB2b[m.mesKey] = num(m.freteB2b);
      if (!(brutoB2b[m.mesKey] > 0)) brutoB2b[m.mesKey] = num(m.freteB2b);
    }
  });
  return {
    B2B: { bruto: brutoB2b, liq: liqB2b },
    B2C: { bruto: b2c, liq: b2c }
  };
}

/** Uma linha por mês e canal, no ano escolhido. */
function buildNfUniRows() {
  const year = fteYearFilter;
  const maps = nfUniApuradoMaps();
  const all = Object.values(nfUniMap());
  const now = new Date();
  const today = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}`;
  const meses = [...new Set([
    ...enumerateMesKeysInclusive(FRETES_OPS_START_MES, today),
    ...Object.keys(maps.B2B.bruto), ...Object.keys(maps.B2B.liq), ...Object.keys(maps.B2C.liq),
    ...all.map(e => e.mesKey)
  ])].filter(k => /^\d{4}-\d{2}$/.test(k) && fteInYear(k, year)).sort();
  const rows = [];
  meses.forEach(mes => nfUniCanais().forEach(canal => {
    const list = all.filter(e => e.mesKey === mes && e.canal === canal);
    const total = list.reduce((s, e) => s + num(e.valor), 0);
    const brutoMonth = maps[canal]?.bruto[mes] || 0;
    const liqMonth = maps[canal]?.liq[mes] || 0;
    const role = nfUniQbBundleRole(mes, canal);
    let bruto = brutoMonth;
    let liq = liqMonth;
    let compareTotal = total;
    let note = '';
    if (role === 'invoice') {
      bruto = NF_UNI_QB_BUNDLE_MONTHS.reduce((s, k) => s + (maps[canal]?.bruto[k] || 0), 0);
      liq = NF_UNI_QB_BUNDLE_MONTHS.reduce((s, k) => s + (maps[canal]?.liq[k] || 0), 0);
      compareTotal = all.filter(e => e.canal === canal && NF_UNI_QB_BUNDLE_MONTHS.includes(e.mesKey))
        .reduce((s, e) => s + num(e.valor), 0);
      note = 'Apurado Jan–Abr (excepção Q-BRASIL)';
    } else if (role === 'covered') {
      note = 'Faturado na NF de Abr/2026';
    }
    const hasNf = role === 'invoice' ? compareTotal > 0 : (role === 'covered' ? false : total > 0);
    rows.push({
      mes, canal, list, total, compareTotal, bruto, liq, brutoMonth, liqMonth, role, note,
      nfs: list.map(e => e.nf).filter(Boolean).join(', '),
      difBruto: hasNf ? compareTotal - bruto : null,
      difLiq: hasNf ? compareTotal - liq : null
    });
  }));
  const { col, dir } = nfUniSort;
  return rows.sort((a, b) => {
    const va = a[col], vb = b[col];
    if (va == null || vb == null) return va === vb ? 0 : (va == null ? 1 : -1);
    const c = typeof va === 'number' ? va - vb : String(va).localeCompare(String(vb), 'pt');
    return c * dir || a.mes.localeCompare(b.mes) || a.canal.localeCompare(b.canal);
  });
}

function nfUniDifHtml(dif) {
  if (dif == null) return '-';
  if (Math.abs(dif) <= NF_UNI_TOL) return '<span style="color:var(--green)">✓ bate</span>';
  return fmtQzDiff(dif, NF_UNI_TOL);
}

function nfUniTotals(rows) {
  const comNf = rows.filter(r => r.difBruto != null);
  return {
    total: rows.reduce((s, r) => s + r.total, 0),
    bruto: rows.reduce((s, r) => s + (r.brutoMonth != null ? r.brutoMonth : r.bruto), 0),
    liq: rows.reduce((s, r) => s + (r.liqMonth != null ? r.liqMonth : r.liq), 0),
    difBruto: comNf.length ? comNf.reduce((s, r) => s + r.difBruto, 0) : null,
    difLiq: comNf.length ? comNf.reduce((s, r) => s + r.difLiq, 0) : null
  };
}

function nfUniFootHtml(rows) {
  const line = (label, rs) => {
    const t = nfUniTotals(rs);
    return `<tr class="month-total-row"><td colspan="3"><strong>${label}</strong></td>
      <td class="right">${t.total ? fmtMoney(t.total) : '-'}</td>
      <td class="right">${fmtMoney(t.bruto)}</td>
      <td class="right" title="Só conta os meses que já têm NF">${nfUniDifHtml(t.difBruto)}</td>
      <td class="right">${fmtMoney(t.liq)}</td>
      <td class="right" title="Só conta os meses que já têm NF">${nfUniDifHtml(t.difLiq)}</td></tr>`;
  };
  const canais = nfUniCanais();
  return (canais.length > 1 ? canais.map(c => line('Total ' + c, rows.filter(r => r.canal === c))).join('') : '')
    + line('Total', rows);
}

/** Actualiza só os números, para não tirar o cursor de quem está a escrever. */
function refreshNfUniTotals() {
  const rows = buildNfUniRows();
  const body = $('nfUniBody');
  rows.forEach(r => {
    const tr = body?.querySelector(`tr[data-row="${r.mes}|${r.canal}"]`);
    if (!tr) return;
    const totEl = tr.querySelector('.nfu-total');
    if (totEl) totEl.textContent = r.total ? fmtMoney(r.total) : '-';
    const brutoEl = tr.querySelector('.nfu-bruto');
    if (brutoEl) brutoEl.textContent = r.bruto ? fmtMoney(r.bruto) : '-';
    const liqEl = tr.querySelector('.nfu-liq');
    if (liqEl) liqEl.textContent = r.liq ? fmtMoney(r.liq) : '-';
    const dBruto = tr.querySelector('.nfu-difBruto');
    if (dBruto) dBruto.innerHTML = nfUniDifHtml(r.difBruto);
    const dLiq = tr.querySelector('.nfu-difLiq');
    if (dLiq) dLiq.innerHTML = nfUniDifHtml(r.difLiq);
  });
  if ($('nfUniFoot')) $('nfUniFoot').innerHTML = nfUniFootHtml(rows);
  paintNfUniDup();
}

/** O mesmo número de NF em duas linhas é quase sempre engano. */
function paintNfUniDup() {
  const count = {};
  const key = e => String(e.nf || '').trim().replace(/^0+/, '');
  const list = Object.values(nfUniMap());
  list.forEach(e => { const k = key(e); if (k) count[k] = (count[k] || 0) + 1; });
  const dup = Object.keys(count).filter(k => count[k] > 1);
  const el = $('nfUniDup');
  if (!el) return;
  el.style.display = dup.length ? '' : 'none';
  el.textContent = dup.length ? `Atenção: NF repetida em mais de uma linha: ${dup.join(', ')}` : '';
}

function bindNfUni(body) {
  if (body.dataset.bound) return;
  body.dataset.bound = '1';
  body.addEventListener('input', ev => {
    const inp = ev.target.closest('input[data-id]');
    const co = fteCompany();
    const e = inp && nfUniMap(co)[inp.dataset.id];
    if (!e) return;
    if (inp.dataset.f === 'valor') e.valor = parseNfUniValor(inp.value);
    else e.nf = inp.value.trim();
    e.updatedAt = new Date().toISOString();
    touchNfUni(co, e.id);
    refreshNfUniTotals();
  });
  body.addEventListener('change', ev => {
    const inp = ev.target.closest('input[data-f="valor"]');
    if (inp) inp.value = fmtNfUniValor(parseNfUniValor(inp.value));
  });
  body.addEventListener('click', ev => {
    const btn = ev.target.closest('button[data-act]');
    if (!btn) return;
    const co = fteCompany();
    const map = nfUniMap(co);
    if (btn.dataset.act === 'add') {
      const [mesKey, canal] = btn.closest('tr').dataset.row.split('|');
      const id = Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
      map[id] = { id, mesKey, canal, nf: '', valor: 0 };
      renderNfUni(true);
      body.querySelector(`input[data-id="${id}"][data-f="nf"]`)?.focus();
      return;
    }
    const e = map[btn.dataset.id];
    if (!e) return;
    if (!nfUniIsBlank(e) && !confirm(`Apagar a NF ${e.nf || '(sem número)'} de ${fmtMesLabel(e.mesKey)} ${e.canal}?`)) return;
    delete map[e.id];
    touchNfUni(co, e.id);
    renderNfUni(true);
  });
}

function renderNfUni(force) {
  const body = $('nfUniBody');
  if (!body) return;
  const co = fteCompany();
  bindNfUni(body);
  if (!nfUniLoaded.has(co)) {
    body.dataset.co = '';
    body.innerHTML = '<tr><td colspan="8" class="empty">A ler as NF guardadas…</td></tr>';
    if ($('nfUniFoot')) $('nfUniFoot').innerHTML = '';
    loadNfUni(co);
    return;
  }
  const viewKey = `${co}|${fteYearFilter}`;
  if (!force && body.dataset.co === viewKey && body.contains(document.activeElement)
    && document.activeElement.tagName === 'INPUT') { refreshNfUniTotals(); return; }
  body.dataset.co = viewKey;
  renderSortableHead('nfUniHead', NF_UNI_COLUMNS, nfUniSort, () => renderNfUni(true));
  const rows = buildNfUniRows();
  body.innerHTML = rows.map(r => `<tr data-row="${r.mes}|${r.canal}"${r.role ? ` data-bundle="${r.role}"` : ''}>
    <td><strong>${fmtMesLabel(r.mes)}</strong>${r.note ? `<div style="font-size:10px;color:var(--muted);margin-top:2px;">${fteEscAttr(r.note)}</div>` : ''}</td><td>${r.canal}</td>
    <td>${r.list.map(e => `<div style="display:flex;gap:6px;margin-bottom:4px;">
      <input class="cad-inp" style="width:120px" data-id="${fteEscAttr(e.id)}" data-f="nf" value="${fteEscAttr(e.nf)}" placeholder="Nº da NF" aria-label="Número da NF">
      <input class="cad-inp" style="width:130px;text-align:right" inputmode="decimal" data-id="${fteEscAttr(e.id)}" data-f="valor" value="${fmtNfUniValor(e.valor)}" placeholder="Valor R$" aria-label="Valor da NF">
      <button type="button" class="btn bg bs" data-act="del" data-id="${fteEscAttr(e.id)}" title="Apagar esta NF" aria-label="Apagar esta NF">✕</button></div>`).join('')}
      <button type="button" class="btn bg bs" data-act="add">+ NF</button></td>
    <td class="right nfu-total">${r.total ? fmtMoney(r.total) : '-'}</td>
    <td class="right nfu-bruto" title="${r.role === 'invoice' ? 'Soma do apurado Jan–Abr/2026' : ''}">${r.bruto ? fmtMoney(r.bruto) : '-'}</td>
    <td class="right nfu-difBruto">${nfUniDifHtml(r.difBruto)}</td>
    <td class="right nfu-liq" title="${r.role === 'invoice' ? 'Soma do apurado Jan–Abr/2026' : ''}">${r.liq ? fmtMoney(r.liq) : '-'}</td>
    <td class="right nfu-difLiq">${nfUniDifHtml(r.difLiq)}</td></tr>`).join('');
  if ($('nfUniFoot')) $('nfUniFoot').innerHTML = nfUniFootHtml(rows);
  paintNfUniDup();
}

function exportNfUniWorkbook() {
  if (!nfUniLoaded.has(fteCompany())) { fteToast('As NF ainda estão a carregar.'); return; }
  const rows = buildNfUniRows();
  if (!rows.length) { fteToast('Sem meses para exportar.'); return; }
  const nfs = rows.flatMap(r => r.list.filter(e => !nfUniIsBlank(e)).map(e => ({
    'Mês': fmtMesLabel(r.mes), 'Canal': r.canal, 'Nº NF': e.nf || '', 'Valor': num(e.valor)
  })));
  const t = nfUniTotals(rows);
  const cmp = rows.map(r => ({
    'Mês': fmtMesLabel(r.mes), 'Canal': r.canal, 'NF da Unilog': r.nfs,
    'Total NF': r.total,
    'Apurado s/ ajustes': r.bruto, 'Dif. s/ ajustes': r.difBruto == null ? '' : r.difBruto,
    'Apurado c/ ajustes': r.liq, 'Dif. c/ ajustes': r.difLiq == null ? '' : r.difLiq,
    'Nota': r.note || ''
  }));
  cmp.push({
    'Mês': 'Total', 'Canal': '', 'NF da Unilog': '', 'Total NF': t.total,
    'Apurado s/ ajustes': t.bruto, 'Dif. s/ ajustes': t.difBruto == null ? '' : t.difBruto,
    'Apurado c/ ajustes': t.liq, 'Dif. c/ ajustes': t.difLiq == null ? '' : t.difLiq
  });
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(cmp), 'NF x apurado');
  if (nfs.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(nfs), 'NF');
  downloadWorkbook(wb, `NF_Unilog_fretes_${fteCompany()}_${fteYearFilter || 'todos'}.xlsx`);
  fteToast(`Exportado: ${rows.length}${fteYearFilter ? ` (filtrado · ${fteYearFilter})` : ''}`);
}

function nfUniYears() {
  const years = fteAllTransportYears();
  const now = new Date();
  const today = `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}`;
  const start = (typeof FRETES_OPS_START_MES === 'string' && FRETES_OPS_START_MES) || '2025-11';
  enumerateMesKeysInclusive(start, today).forEach(k => {
    const y = String(k).slice(0, 4);
    if (/^\d{4}$/.test(y) && !years.includes(y)) years.push(y);
  });
  Object.values(nfUniMap()).forEach(e => {
    const y = String(e.mesKey || '').slice(0, 4);
    if (/^\d{4}$/.test(y) && !years.includes(y)) years.push(y);
  });
  return years.sort();
}

function renderCtrlNfTab() {
  const empty = $('nfUniEmpty');
  const content = $('nfUniContent');
  if (empty) empty.style.display = 'none';
  if (content) content.style.display = 'block';
  const qbNote = $('nfUniQbNote');
  if (qbNote) qbNote.style.display = fteIsQbrasil() ? 'block' : 'none';
  fteSyncYearSelect('yearCtrlNf', nfUniYears());
  renderNfUni(true);
}

function renderResumoTotal() {
  renderResumoTotalMain();
}

function renderResumoTotalMain() {
  const r = computeResumoTotal();
  const hasData = r.hasCte || r.hasB2c || r.hasB2bQz;
  const empty = $('resumoEmpty');
  const content = $('resumoContent');
  if (empty) {
    empty.style.display = hasData ? 'none' : 'block';
    if (!hasData) {
      empty.innerHTML = '<div class="empty-i">📈</div><div>Sem dados em memória. Abre esta aba para restaurar da cloud, ou clica <strong>Carregar último guardado</strong> em <strong>Carregamento de dados</strong>.</div>';
    }
  }
  if (content) content.style.display = hasData ? 'block' : 'none';
  if (!hasData) return;

  const allMonths = buildResumoMonthlyRows();
  const year = fteSyncYearSelect('yearResumo', fteAllTransportYears().length ? fteAllTransportYears() : fteCollectYears(allMonths.map(m => m.mesKey)));
  const yearMonths = year ? allMonths.filter(m => fteInYear(m.mesKey, year)) : allMonths;
  const yAgg = yearMonths.length ? aggregateResumoMonthGroup(yearMonths) : null;
  if (yAgg) {
    r.fatCte = yAgg.fatCte;
    r.b2cVendas = yAgg.vendasB2c;
    r.fatTotal = yAgg.fatTotal;
    r.freteCte = yAgg.freteCte;
    r.freteB2c = yAgg.freteB2c;
    r.freteTotal = yAgg.freteTotal;
    r.debitoUnilog = yAgg.freteTotal;
    r.freteQzB2b = yAgg.freteQzB2b;
    r.deltaQzB2b = yAgg.deltaQzB2b;
  }

  const kpis = $('resumoKpis');
  if (kpis) {
    kpis.innerHTML = `
      <div class="kpi"><div class="label">Faturação total${year ? ' ' + year : ''}</div><div class="value">${fmtMoney(r.fatTotal)}</div>
        <div class="sub">CT-e ${fmtMoney(r.fatCte)}${r.hasB2c ? ' + B2C ' + fmtMoney(r.b2cVendas) : ''}</div></div>
      <div class="kpi"><div class="label">Custo frete total${year ? ' ' + year : ''}</div><div class="value">${fmtMoney(r.freteTotal)}</div>
        <div class="sub">CT-e ${fmtMoney(r.freteCte)}${r.hasB2c ? ' + B2C ' + fmtMoney(r.freteB2c) : ''}</div></div>
      <div class="kpi"><div class="label">Débito Unilog${year ? ' ' + year : ''}</div><div class="value">${fmtMoney(r.debitoUnilog)}</div>
        <div class="sub">${fteIsQbrasil() ? 'Frete B2B — a Q-BRASIL não tem B2C' : 'Soma fretes cobrados (CT-e + B2C)'}</div></div>
      <div class="kpi flag" title="${fteAjustesDfb() ? `Abatimento DFB: ${FTE_COBRANCA_EXCL_CTE.size} CT-e já aceites pela Unilog + devoluções Unilog R$ 4.804,84 + anomalias SAP R$ 217,46 + duplicados das quinzenas − TDE por cobrar a favor da Unilog. Transferências 4555… nunca pagas, fora deste número.` : 'Os ajustes fechados da DFB não entram na Q-BRASIL.'}">
        <div class="label">Ajustes de cobrança</div>
        <div class="value">${fmtMoney(-(currentSummary?.ajusteCobranca || ajusteCobrancaBreakdown(r.exclCteInvalidos).total))}</div>
        <div class="sub">${ajusteCobrancaSubHtml(r.exclCteInvalidos, num(currentSummary?.ajusteDevAcima), num(currentSummary?.ajusteDup), num(currentSummary?.ajusteTde))}</div></div>
      <div class="kpi${Math.abs(r.deltaQzB2b) > 1 ? ' flag' : ''}"><div class="label">Δ CT-e vs QZ B2B</div>
        <div class="value">${fmtMoney(r.deltaQzB2b)}</div><div class="sub">Frete CT-e − frete quinzenal B2B</div></div>`;
  }

  const rec = $('resumoReconcile');
  if (rec) {
    rec.innerHTML = `<strong>Consolidação${year ? ' ' + year : ''}:</strong> Faturação ${fmtMoney(r.fatTotal)} · Frete total ${fmtMoney(r.freteTotal)} = Débito Unilog ${fmtMoney(r.debitoUnilog)}
      ${r.hasB2bQz ? ` · Frete quinzenal B2B ${fmtMoney(r.freteQzB2b)} (Δ ${fmtMoney(r.deltaQzB2b)} vs CT-e)` : ''}
      · Ajustes de cobrança −${fmtMoney(currentSummary?.ajusteCobranca || ajusteCobrancaBreakdown(r.exclCteInvalidos, 0, currentSummary?.ajusteDup, currentSummary?.ajusteTde).total)}${fteAjustesDfb() ? ` (${FTE_COBRANCA_EXCL_CTE.size} CT-e não validados −${fmtMoney(r.exclCteInvalidos || FTE_UNILOG_INVALID_GROSS_TOTAL)} + devoluções Unilog −${fmtMoney(FTE_COBRANCA_CREDITO_UNILOG_DEV)} + anomalias SAP −${fmtMoney(FTE_COBRANCA_DESC_SAP_TOTAL)}${num(currentSummary?.ajusteDup) > 0.5 ? ` + duplicados −${fmtMoney(currentSummary.ajusteDup)}` : ''}${num(currentSummary?.ajusteTde) > 0.5 ? ` − TDE por cobrar ${fmtMoney(currentSummary.ajusteTde)}` : ''}; transferências nunca pagas não entram)` : ' (nenhum nesta empresa)'}`;
  }

  const body = $('resumoMonthBody');
  if (body) {
    const qb = fteIsQbrasil();
    const cols = qb ? 6 : 12;
    const head = body.closest('table')?.querySelector('thead tr');
    if (head) {
      head.innerHTML = qb
        ? '<th>Mês</th><th class="right">Faturação</th><th class="right">Frete</th><th class="right">Frete QZ B2B</th><th class="right">Δ CT-e vs QZ B2B</th><th class="right" title="Frete ÷ Faturação">% frete</th>'
        : '<th>Mês</th><th class="right">Faturação CT-e</th><th class="right">Vendas B2C</th><th class="right">Faturação total</th><th class="right">Frete CT-e</th><th class="right">Frete B2C</th><th class="right">Frete total</th><th class="right">Frete QZ B2B</th><th class="right">Δ CT-e vs QZ B2B</th><th class="right" title="Frete CT-e ÷ Faturação CT-e">% frete B2B</th><th class="right" title="Frete B2C ÷ Vendas B2C">% frete B2C</th><th class="right" title="Frete total ÷ Faturação total">% frete total</th>';
    }
    const blurb = document.querySelector('#fte-tab-resumo-total > p');
    if (blurb) {
      blurb.textContent = qb
        ? 'Visão da Q-BRASIL ao mês — faturação e frete B2B. Não há B2C.'
        : 'Visão consolidada B2B (CT-e) + B2C (quinzenal) — faturação, custo de frete e comparação com o débito Unilog.';
    }
    const monthTotals = yearMonths;
    if (!monthTotals.length) {
      body.innerHTML = `<tr><td colspan="${cols}" class="empty">Sem dados mensais — carrega CT-e e quinzenais</td></tr>`;
    } else {
      const displayRows = buildResumoMonthDisplayRows(monthTotals);
      body.innerHTML = displayRows.map(row => {
        if (row.type === 'year') {
          return `<tr class="month-year-row"><td colspan="${cols}"><strong>${row.label}</strong></td></tr>`;
        }
        if (row.type === 'subtotal' || row.type === 'total') {
          const cls = row.type === 'total' ? 'month-total-row' : 'month-subtotal-row';
          return renderResumoMonthTableRow(row.label, row, cls);
        }
        return renderResumoMonthTableRow(row.mesLabel, row, 'qz-month-row');
      }).join('');
    }
    fteEnableDomSort(body);
  }
}

function fmtB2bMissingQzQuinzena(r) {
  const qz = r.quinzenaLabel || r.quinzenaKey || '';
  const fn = r.fileName || '';
  if (fn && fn !== qz) {
    const safe = String(fn).replace(/"/g, '&quot;');
    return `${qz || '-'}<div class="qz-qz-file" title="${safe}">${safe}</div>`;
  }
  return qz || '-';
}

function b2bCompareMissingQz() {
  return (quinzenalPack?.b2bCompare || []).filter(r => r.status === 'onlyQz');
}

function b2bCompareMissingCte() {
  return (quinzenalPack?.b2bCompare || []).filter(r => r.status === 'onlyCte');
}

function b2bMissingQzExportRows(rows) {
  return rows.map(r => ({
    NF: r.nf,
    'Data NF': r.dtNFQz ? new Date(r.dtNFQz) : '',
    Mês: r.mesLabelQz || r.mesLabel || '',
    'Valor NF': r.valorNFQz,
    Frete: r.pagoQz,
    Quinzena: r.quinzenaLabel || '',
    Ficheiro: r.fileName || '',
    Transportador: r.transportador || ''
  }));
}

function b2bMissingCteExportRows(rows) {
  return rows.map(r => ({
    NF: r.nf,
    'Data NF': r.dtNFCte ? new Date(r.dtNFCte) : '',
    Mês: r.mesLabelCte || r.mesLabel || '',
    'Valor NF': r.valorNFCte,
    Frete: r.pagoCte,
    Transportador: r.transportador || ''
  }));
}

function b2bDiffExportRows(rows) {
  return rows.map(r => ({
    NF: r.nf,
    'Data QZ': r.dtNFQz ? new Date(r.dtNFQz) : '',
    'Data CT-e': r.dtNFCte ? new Date(r.dtNFCte) : '',
    Mês: fmtB2bCompareMesCell(r),
    'Valor NF QZ': r.valorNFQz, 'Valor NF CT-e': r.valorNFCte, 'Δ valor NF': r.diffValorNF,
    'Frete QZ': r.pagoQz, 'Frete CT-e': r.pagoCte, 'Δ frete': r.diffPago,
    'Qtd CT-e QZ': r.nCteQz, 'Qtd CT-e CT-e': r.nCteCte, 'Δ CT-e': r.diffCte
  }));
}

function exportB2bMissingQz() {
  if (!quinzenalPack?.b2bRows?.length) { fteToast('Sem dados quinzenais B2B.'); return; }
  refreshQuinzenalCompare();
  const rows = b2bCompareMissingQz();
  if (!rows.length) { fteToast('Sem NFs só no quinzenal.'); return; }
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(b2bMissingQzExportRows(rows)), 'Só quinzenal');
  downloadWorkbook(wb, `B2B_so_quinzenal_${new Date().toISOString().slice(0, 10)}.xlsx`);
  fteToast(`${rows.length} NF(s) exportadas (só quinzenal).`);
}

function exportB2bMissingCte() {
  if (!currentNFs.length) { fteToast('Sem dados CT-e.'); return; }
  refreshQuinzenalCompare();
  const rows = b2bCompareMissingCte();
  if (!rows.length) { fteToast('Sem NFs só no CT-e.'); return; }
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(b2bMissingCteExportRows(rows)), 'Só CT-e');
  downloadWorkbook(wb, `B2B_so_CTe_${new Date().toISOString().slice(0, 10)}.xlsx`);
  fteToast(`${rows.length} NF(s) exportadas (só CT-e).`);
}

function exportB2bMismatchWorkbook() {
  if (!quinzenalPack?.b2bRows?.length && !currentNFs.length) { fteToast('Sem dados para confronto B2B.'); return; }
  refreshQuinzenalCompare();
  const cmp = quinzenalPack?.b2bCompare || [];
  const qz = cmp.filter(r => r.status === 'onlyQz');
  const cte = cmp.filter(r => r.status === 'onlyCte');
  const diff = cmp.filter(r => r.status === 'diff');
  if (!qz.length && !cte.length && !diff.length) { fteToast('Sem dados de confronto B2B.'); return; }
  const wb = XLSX.utils.book_new();
  if (qz.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(b2bMissingQzExportRows(qz)), 'Só quinzenal');
  if (cte.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(b2bMissingCteExportRows(cte)), 'Só CT-e');
  if (diff.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(b2bDiffExportRows(diff)), 'Com diferença');
  downloadWorkbook(wb, `B2B_confronto_Unilog_${new Date().toISOString().slice(0, 10)}.xlsx`);
  fteToast('Workbook confronto Unilog exportado.');
}

function renderQzB2b() {
  const year = fteSyncYearSelect('yearB2b', fteAllTransportYears());
  const rows = (quinzenalPack.b2bCompare || []).filter(r => !year || fteB2bCompareYear(r) === year);
  const monthTotals = (quinzenalPack.b2bMonthTotals || []).filter(m => !year || fteInYear(m.mesKey, year));
  const cteGrand = cteGrandTotalsFromNFs();
  const yearCte = monthTotals.reduce((a, m) => {
    a.nfCount += num(m.nfCountCte);
    a.totalValorNF += num(m.totalValorNFCte);
    a.totalPago += num(m.totalPagoCte);
    a.totalCte += num(m.totalCteCte);
    return a;
  }, { nfCount: 0, totalValorNF: 0, totalPago: 0, totalCte: 0 });
  const cteForYear = year ? yearCte : cteGrand;
  const kpis = $('qzB2bKpis');
  if (kpis) kpis.innerHTML = renderB2bCompareKpis(monthTotals, cteForYear, rows);

  const qzBody = $('qzB2bQuinzenaBody');
  if (qzBody) {
    const displayRows = buildB2bMonthDisplayRows(monthTotals, year ? null : cteGrand);
    qzBody.innerHTML = displayRows.map(row => {
      if (row.type === 'year') {
        return `<tr class="month-year-row"><td colspan="13"><strong>${row.label}</strong></td></tr>`;
      }
      if (row.type === 'subtotal' || row.type === 'total') {
        const cls = row.type === 'total' ? 'month-total-row' : 'month-subtotal-row';
        return renderB2bMonthTableRow(row.label, row, cls);
      }
      return renderB2bMonthTableRow(row.mesLabel, row, 'qz-month-row');
    }).join('');
  }

  const onlyQz = rows.filter(r => r.status === 'onlyQz');
  const onlyCte = rows.filter(r => r.status === 'onlyCte');
  const qzMissingCount = $('qzMissingQzCount');
  if (qzMissingCount) qzMissingCount.textContent = onlyQz.length ? `(${onlyQz.length} NF${onlyQz.length !== 1 ? 's' : ''})` : '';
  const cteMissingCount = $('qzMissingCteCount');
  if (cteMissingCount) cteMissingCount.textContent = onlyCte.length ? `(${onlyCte.length} NF${onlyCte.length !== 1 ? 's' : ''})` : '';

  const qzMissBody = $('qzMissingQzBody');
  if (qzMissBody) {
    qzMissBody.innerHTML = onlyQz.length ? onlyQz.map(r => `<tr class="qz-only-row">
      <td>${r.nf}</td><td>${fmtDate(r.dtNFQz)}</td><td>${r.mesLabelQz || r.mesLabel || '-'}</td>
      <td class="right">${fmtMoney(r.valorNFQz)}</td><td class="right">${fmtMoney(r.pagoQz)}</td>
      <td>${fmtB2bMissingQzQuinzena(r)}</td></tr>`).join('')
      : '<tr><td colspan="6" class="empty">Nenhuma NF só no quinzenal</td></tr>';
  }

  const cteMissBody = $('qzMissingCteBody');
  if (cteMissBody) {
    cteMissBody.innerHTML = onlyCte.length ? onlyCte.map(r => `<tr class="qz-only-row">
      <td>${r.nf}</td><td>${fmtDate(r.dtNFCte)}</td><td>${r.mesLabelCte || r.mesLabel || '-'}</td>
      <td class="right">${fmtMoney(r.valorNFCte)}</td><td class="right">${fmtMoney(r.pagoCte)}</td>
      <td>${r.transportador || '-'}</td></tr>`).join('')
      : '<tr><td colspan="6" class="empty">Nenhuma NF só no CT-e</td></tr>';
  }

  const qFilter = $('qzFilterQuinzena')?.value || '';
  const dFilter = $('qzFilterDiff')?.value || '';
  const search = ($('qzSearchNF')?.value || '').trim();
  let list = rows;
  if (qFilter) {
    list = list.filter(r =>
      (r.mesKeyQz || r.mesKey || mesKeyFromQuinzenaKey(r.quinzenaKey)) === qFilter ||
      r.mesKeyCte === qFilter
    );
  }
  if (dFilter === 'onlyQz') list = list.filter(r => r.status === 'onlyQz');
  else if (dFilter === 'onlyCte') list = list.filter(r => r.status === 'onlyCte');
  else if (dFilter === 'diff') list = list.filter(r => r.status === 'diff');
  else if (dFilter === 'valor') list = list.filter(r => Math.abs(r.diffValorNF) > 1);
  else if (dFilter === 'frete') list = list.filter(r => Math.abs(r.diffPago) > 0.5);
  else if (dFilter === 'cte') list = list.filter(r => r.diffCte !== 0);
  if (search) list = list.filter(r => String(r.nf).includes(search));

  const detBody = $('qzB2bDetailBody');
  if (detBody) {
    detBody.innerHTML = list.slice(0, 2000).map(r => {
      const cls = r.status === 'onlyQz' || r.status === 'onlyCte' ? 'qz-only-row' : (r.status === 'diff' ? 'qz-diff-row' : '');
      const pctNote = r.valorNFQz > 0 && r.pagoQz > 0 ? fmtPct(r.pagoQz / r.valorNFQz) : '-';
      return `<tr class="${cls}"><td>${r.nf}</td>
        <td>${fmtB2bCompareMesCell(r)}</td><td>${fmtB2bCompareDateCell(r)}</td>
        <td class="right">${r.valorNFQz ? fmtMoney(r.valorNFQz) : '-'}</td><td class="right">${r.valorNFCte ? fmtMoney(r.valorNFCte) : '-'}</td>
        <td class="right">${fmtQzDiff(r.diffValorNF, 1)}</td>
        <td class="right">${r.pagoQz ? fmtMoney(r.pagoQz) : '-'}</td><td class="right">${r.pagoCte ? fmtMoney(r.pagoCte) : '-'}</td>
        <td class="right">${fmtQzDiff(r.diffPago, 0.5)}</td>
        <td class="right">${r.nCteQz || '-'}</td><td class="right">${r.nCteCte || '-'}</td><td class="right">${r.diffCte || 0}</td>
        <td>${fmtQzStatus(r.status)}</td><td class="right">${pctNote}</td></tr>`;
    }).join('') || '<tr><td colspan="14" class="empty">Sem dados B2B — carrega quinzenais B2B</td></tr>';
  }
  fteEnableDomSort(qzBody);
  fteEnableDomSort(qzMissBody);
  fteEnableDomSort(cteMissBody);
  fteEnableDomSort(detBody);

  // Soften CT-e columns emphasis when QZ-only
  const b2bContent = $('b2bContent');
  if (b2bContent) b2bContent.classList.toggle('qz-only-view', !hasConciliacaoCte());
}

function renderQzB2c() {
  const year = fteSyncYearSelect('yearB2c', fteAllTransportYears());
  const rows = (quinzenalPack.b2cRows || []).filter(r => !year || fteInYear(resolveB2cRowMesKey(r), year));
  const monthTotals = (quinzenalPack.b2cMonthTotals || []).filter(m => !year || fteInYear(m.mesKey, year));
  const yearTotals = buildB2CYearTotals(monthTotals);
  const grandTotal = aggregateB2cMonthGroup(monthTotals);
  const kpis = $('qzB2cKpis');
  if (kpis) {
    let kpiHtml = yearTotals.map(y => renderB2cKpiBlock(y.label, y)).join('');
    if (yearTotals.length > 1) kpiHtml += renderB2cKpiBlock('Total geral', grandTotal);
    kpis.innerHTML = kpiHtml || renderB2cKpiBlock('Total geral', { count: 0, totalVendas: 0, totalFrete: 0, pctFrete: 0 });
  }

  const regBody = $('qzB2cRegionBody');
  if (regBody) {
    const regions = buildB2CRegionTotals(rows);
    regBody.innerHTML = regions.map(r => `<tr>
      <td><strong>${r.regiao}</strong></td>
      <td class="right">${r.count}</td>
      <td class="right">${fmtMoney(r.totalVendas)}</td>
      <td class="right">${fmtMoney(r.totalFrete)}</td>
      <td class="right">${fmtPct(r.pctFrete)}</td>
      <td class="right">${fmtMoney(r.freteMedio)}</td></tr>`).join('')
      || '<tr><td colspan="6" class="empty">Sem dados por região</td></tr>';
  }

  const qBody = $('qzB2cQuinzenaBody');
  if (qBody) {
    const displayRows = buildB2cMonthDisplayRows(monthTotals);
    qBody.innerHTML = displayRows.map(row => {
      if (row.type === 'year') {
        return `<tr class="month-year-row"><td colspan="6"><strong>${row.label}</strong></td></tr>`;
      }
      if (row.type === 'subtotal' || row.type === 'total') {
        const cls = row.type === 'total' ? 'month-total-row' : 'month-subtotal-row';
        return renderB2cMonthTableRow(row.label, row, cls);
      }
      return renderB2cMonthTableRow(row.mesLabel, row, 'qz-month-row');
    }).join('');
  }

  const qFilter = $('qzB2cFilterQuinzena')?.value || '';
  const search = ($('qzB2cSearch')?.value || '').toLowerCase();
  let list = rows;
  if (qFilter) list = list.filter(r => resolveB2cRowMesKey(r) === qFilter);
  if (search) list = list.filter(r => String(r.nf || '').includes(search) ||
    String(r.destinatario || '').toLowerCase().includes(search) ||
    String(r.zona || '').toLowerCase().includes(search));

  const detBody = $('qzB2cDetailBody');
  if (detBody) {
    detBody.innerHTML = list.slice(0, 2000).map(r => `<tr>
      <td>${r.nf || '-'}</td>
      <td>${fmtDate(r.dtColeta || r.dtNF)}</td><td>${r.destinatario || '-'}</td><td>${r.transportador || '-'}</td>
      <td class="right">${fmtMoney(r.valorNF)}</td><td class="right">${fmtMoney(r.pago)}</td>
      <td class="right">${fmtPct(r.valorNF ? r.pago / r.valorNF : 0)}</td><td>${r.zona || '-'}</td></tr>`).join('')
      || '<tr><td colspan="8" class="empty">Sem dados B2C</td></tr>';
  }
  fteEnableDomSort(regBody);
  fteEnableDomSort(qBody);
  fteEnableDomSort(detBody);
}

function exportQuinzenalWorkbook() {
  if (!quinzenalPack?.files?.length) { fteToast('Sem dados quinzenais.'); return; }
  refreshQuinzenalCompare();
  const wb = XLSX.utils.book_new();
  const resumo = (quinzenalPack.b2bMonthTotals || []).map(t => ({
    Mês: t.mesLabel, 'NFs QZ': t.nfCountQz, 'NFs CT-e': t.nfCountCte, 'Δ NFs': t.nfCountCte - t.nfCountQz,
    'Faturação QZ': t.totalValorNFQz, 'Faturação CT-e': t.totalValorNFCte, 'Δ valor NF': t.totalValorNFCte - t.totalValorNFQz,
    'Frete QZ': t.totalPagoQz, 'Frete CT-e': t.totalPagoCte, 'Δ frete': t.totalPagoCte - t.totalPagoQz,
    'CT-e QZ': t.totalCteQz, 'CT-e CT-e': t.totalCteCte, 'Δ CT-e': t.totalCteCte - t.totalCteQz
  }));
  if (resumo.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(resumo), 'Resumo B2B mensal');
  const b2b = (quinzenalPack.b2bCompare || []).map(r => ({
    NF: r.nf, Mês: fmtB2bCompareMesCell(r),
    'Data QZ': r.dtNFQz ? new Date(r.dtNFQz) : '',
    'Data CT-e': r.dtNFCte ? new Date(r.dtNFCte) : '',
    'Valor NF QZ': r.valorNFQz, 'Valor NF CT-e': r.valorNFCte, 'Δ valor NF': r.diffValorNF,
    'Frete QZ': r.pagoQz, 'Frete CT-e': r.pagoCte, 'Δ frete': r.diffPago,
    'Qtd CT-e QZ': r.nCteQz, 'Qtd CT-e CT-e': r.nCteCte, 'Δ CT-e': r.diffCte, Estado: r.status,
    '% pago QZ (6%)': r.valorNFQz > 0 ? r.pagoQz / r.valorNFQz : null
  }));
  if (b2b.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(b2b), 'Diff B2B');
  const b2cMes = (quinzenalPack.b2cMonthTotals || []).map(t => ({
    Mês: t.mesLabel, Entregas: t.count, Vendas: t.totalVendas, 'Frete pago': t.totalFrete,
    '% frete/vendas': t.pctFrete, 'Frete médio': t.freteMedio ?? (t.count ? t.totalFrete / t.count : 0)
  }));
  if (b2cMes.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(b2cMes), 'Resumo B2C mensal');
  const b2cReg = (quinzenalPack.b2cRegionTotals || buildB2CRegionTotals(quinzenalPack.b2cRows || [])).map(r => ({
    Região: r.regiao, Entregas: r.count, Vendas: r.totalVendas, 'Frete pago': r.totalFrete,
    '% frete/vendas': r.pctFrete, 'Frete médio': r.freteMedio ?? (r.count ? r.totalFrete / r.count : 0)
  }));
  if (b2cReg.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(b2cReg), 'Resumo B2C região');
  const b2c = (quinzenalPack.b2cRows || []).map(r => ({
    NF: r.nf, 'Data coleta': r.dtColeta || r.dtNF,
    Destinatário: r.destinatario, Transportador: r.transportador, Vendas: r.valorNF, Frete: r.pago,
    '% frete/vendas': r.valorNF ? r.pago / r.valorNF : null, Região: r.zona
  }));
  if (b2c.length) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(b2c), 'B2C');
  downloadWorkbook(wb, `Unilog_quinzenal_${new Date().toISOString().slice(0, 10)}.xlsx`);
  fteToast('Excel quinzenal exportado.');
}

function flushAllFretesEdits() {
  flushNfResp();
  flushNfOk();
  flushNfUni();
}

function reloadFretesForCompany() {
  flushAllFretesEdits();
  _fteLoadedCompany = null;
  currentNFs = [];
  currentSummary = null;
  currentUploadId = null;
  sapNfMap = {};
  sapMapSourceFiles = [];
  _sapMapCloudMergedCo = null;
  _sapChunkState = null;
  invalidateZfactMonthsCache();
  lastCtePack = null;
  cteAnalysisSource = null;
  activeSubPanel = null;
  activeCteSub = 'resumo';
  selectedMonth = '';
  fteYearFilter = '';
  fteCteFileName = '';
  fteCteBuffer = null;
  fteSapFileName = '';
  fteSapBuffer = null;
  fteQzPendingFiles = [];
  quinzenalPack = null;
  qzExpandedMonths = new Set();
  syncQzUploadZone();
  setCteZoneLoaded('');
  setSapZoneLoaded('');
  setLoadbar('');
  updateSaveStatus('');
  updateFretesFileStatus();
  switchFteTab('carregamento');
  // Labels only — never auto-parse multi-MB ZFACT/QZ on company switch.
  if (typeof applyFretesFileLabelsFromMeta === 'function') {
    applyFretesFileLabelsFromMeta().catch(() => {});
  }
}

function initFretes() {
  if (fteInited) return;
  fteInited = true;

  document.querySelectorAll('.fte-tab').forEach(t => {
    t.addEventListener('click', () => switchFteTab(t.dataset.tab));
  });

  document.querySelectorAll('.fte-cte-subtabs .qz-subtab').forEach(st => {
    st.addEventListener('click', () => switchCteSub(st.dataset.cteSub));
  });

  const cteZone = $('cteZone');
  const fileInput = $('fileInput');
  if (cteZone && fileInput) {
    cteZone.addEventListener('click', () => fileInput.click());
    cteZone.addEventListener('dragover', e => { e.preventDefault(); cteZone.classList.add('drag'); });
    cteZone.addEventListener('dragleave', () => cteZone.classList.remove('drag'));
    cteZone.addEventListener('drop', e => {
      e.preventDefault(); cteZone.classList.remove('drag');
      if (e.dataTransfer.files.length) selectCteFile(e.dataTransfer.files[0]);
    });
    fileInput.addEventListener('change', e => { if (e.target.files.length) selectCteFile(e.target.files[0]); });
  }

  const sapZone = $('sapZone');
  const sapFileInput = $('sapFileInput');
  if (sapZone && sapFileInput) {
    sapZone.addEventListener('click', () => sapFileInput.click());
    sapZone.addEventListener('dragover', e => { e.preventDefault(); sapZone.classList.add('drag'); });
    sapZone.addEventListener('dragleave', () => sapZone.classList.remove('drag'));
    sapZone.addEventListener('drop', e => {
      e.preventDefault(); sapZone.classList.remove('drag');
      if (e.dataTransfer.files.length) selectSapFile(e.dataTransfer.files[0]);
    });
    sapFileInput.addEventListener('change', e => { if (e.target.files.length) selectSapFile(e.target.files[0]); });
  }

  $('procBtn')?.addEventListener('click', () => processAndSaveFretes());
  $('nfMoreBtn')?.addEventListener('click', () => showMoreNfRows());
  $('loadLastBtn')?.addEventListener('click', async () => {
    const ok = await loadSavedFretesFiles(false);
    if (ok && currentNFs.length) switchFteTab('analise-cte');
    else if (ok && quinzenalPack?.files?.length) switchFteTab(quinzenalPack.b2cRows?.length ? 'analise-b2c' : 'cte-vs-qz');
  });

  const qzZone = $('qzZone');
  const qzInput = $('qzFileInput');
  if (qzZone && qzInput) {
    qzZone.addEventListener('click', () => qzInput.click());
    qzZone.addEventListener('dragover', e => { e.preventDefault(); qzZone.classList.add('drag'); });
    qzZone.addEventListener('dragleave', () => qzZone.classList.remove('drag'));
    qzZone.addEventListener('drop', e => {
      e.preventDefault(); qzZone.classList.remove('drag');
      if (e.dataTransfer.files.length) addQzPendingFiles(e.dataTransfer.files);
    });
    qzInput.addEventListener('change', e => {
      if (e.target.files.length) {
        addQzPendingFiles(e.target.files);
        // Allow re-picking the same path after append (input value kept would block change).
        qzInput.value = '';
      }
    });
  }

  ['qzFilterQuinzena', 'qzFilterDiff', 'qzSearchNF'].forEach(id => {
    const el = $(id);
    if (!el) return;
    const fn = () => renderB2bCompareTab();
    el.addEventListener('input', fn);
    el.addEventListener('change', fn);
  });
  const qzKpiRoot = $('qzB2bKpis');
  if (qzKpiRoot && !qzKpiRoot._qzFilterBound) {
    qzKpiRoot._qzFilterBound = true;
    const applyKpiFilter = filter => {
      const sel = $('qzFilterDiff');
      if (!sel) return;
      sel.value = sel.value === filter ? '' : filter;
      renderQzB2b();
    };
    qzKpiRoot.addEventListener('click', e => {
      const kpi = e.target.closest('.qz-kpi-filter');
      if (!kpi?.dataset.qzFilter) return;
      applyKpiFilter(kpi.dataset.qzFilter);
    });
    qzKpiRoot.addEventListener('keydown', e => {
      if (e.key !== 'Enter' && e.key !== ' ') return;
      const kpi = e.target.closest('.qz-kpi-filter');
      if (!kpi?.dataset.qzFilter) return;
      e.preventDefault();
      applyKpiFilter(kpi.dataset.qzFilter);
    });
  }
  ['qzB2cFilterQuinzena', 'qzB2cSearch'].forEach(id => {
    const el = $(id);
    if (!el) return;
    const fn = () => renderB2cAnalysisTab();
    el.addEventListener('input', fn);
    el.addEventListener('change', fn);
  });

  $('newFileBtn')?.addEventListener('click', () => switchFteTab('carregamento'));
  $('exportBtn')?.addEventListener('click', () => exportFullWorkbook());
  $('exportFilteredBtn')?.addEventListener('click', () => exportFilteredView());
  $('exportMensalBtn')?.addEventListener('click', () => exportMonthlyWorkbook());
  $('exportQzBtn')?.addEventListener('click', () => exportQuinzenalWorkbook());
  $('exportQzB2cBtn')?.addEventListener('click', () => exportQuinzenalWorkbook());
  $('exportB2bMissingQzBtn')?.addEventListener('click', () => exportB2bMissingQz());
  $('exportB2bMissingCteBtn')?.addEventListener('click', () => exportB2bMissingCte());
  $('exportB2bMismatchBtn')?.addEventListener('click', () => exportB2bMismatchWorkbook());
  $('exportQzDupBtn')?.addEventListener('click', () => exportQzDupWorkbook());
  $('exportUnilogPackBtn')?.addEventListener('click', () => exportUnilogPackWorkbook());
  $('exportOverchargeBtn')?.addEventListener('click', () => exportOverchargeWorkbook());
  $('exportDevExpBtn')?.addEventListener('click', () => exportDevExplainWorkbook());
  $('exportUnilogClaimBtn')?.addEventListener('click', () => exportUnilogClaimWorkbook());
  document.querySelectorAll('[data-unilog-filter]').forEach(btn => {
    btn.addEventListener('click', () => {
      unilogClaimFilter = btn.dataset.unilogFilter || 'all';
      renderUnilogClaimPanel();
    });
  });
  document.addEventListener('visibilitychange', () => {
    if (document.visibilityState === 'hidden') flushAllFretesEdits();
  });
  window.addEventListener('pagehide', flushAllFretesEdits);
  $('exportNfUniBtn')?.addEventListener('click', () => exportNfUniWorkbook());
  bindCteNfSearchInputs();

  ['filterStatus', 'filterTransp', 'filterMes', 'filterValorDiff', 'filterSapMissing', 'filterQzDup', 'filterQzFora', 'filterOvercharge', 'filterDevExplain', 'filterOneAbove', 'filterMultiAbove'].forEach(id => {
    const el = $(id);
    if (!el) return;
    el.addEventListener('input', () => {
      if (id === 'filterStatus' && $('filterStatus').value !== activeSubPanel) {
        activeSubPanel = $('filterStatus').value || null;
        document.querySelectorAll('.bd-card').forEach(c => {
          c.classList.toggle('active', c.dataset.status === activeSubPanel);
        });
        renderSubPanels();
      }
      if (id === 'filterMes') {
        selectedMonth = $('filterMes').value || '';
      }
      renderTable();
    });
    el.addEventListener('change', () => {
      if (id === 'filterStatus' && $('filterStatus').value !== activeSubPanel) {
        activeSubPanel = $('filterStatus').value || null;
        document.querySelectorAll('.bd-card').forEach(c => {
          c.classList.toggle('active', c.dataset.status === activeSubPanel);
        });
        renderSubPanels();
      }
      if (id === 'filterMes') {
        selectedMonth = $('filterMes').value || '';
      }
      renderTable();
    });
  });

  // Labels only on init — never auto-start "A processar ZFACT…" (freezes Chrome).
  // Full restore: "Carregar último guardado" or opening an analysis tab.
  applyFretesFileLabelsFromMeta().catch(() => {});
}

/** True when this company has no Fretes analysis data in memory yet (needs cloud load). */
function fteNeedsCloudReload() {
  const co = fteCompany();
  // SAP map alone is shared with Armazém — never treat it as "Fretes already restored".
  if (_fteLoadedCompany === co && fteHasAnalysisData()) {
    return false;
  }
  // Trust in-memory QZ/CTE even if mark was missed (pre-1.8.67 bug)
  if (fteHasAnalysisData()) {
    if (_fteLoadedCompany === co || _fteLoadedCompany == null) {
      fteMarkCompanyLoaded();
      return false;
    }
  }
  return true;
}

/** Shared SAP NF map for Fretes + Armazém modules. */
/**
 * Monthly frete rows for Total Custo Unilog.
 * Source of truth for costs = quinzenais Unilog:
 *   B2B = b2bMonthTotals.totalPagoQz (Gestão de Frete DELTA B2B)
 *   B2C = b2cMonthTotals.totalFrete  (Gestão de Frete DELTA B2C)
 * CT-e totalPago is kept for reference / Δ only — not used as primary cost.
 * Fallback to CT-e freteCte only when quinzenal B2B is empty for that month.
 */
function getFretesMonthlyCustoRows() {
  try {
    return (typeof buildResumoMonthlyRows === 'function' ? buildResumoMonthlyRows() : []).map(m => {
      const freteCte = m.freteCte || 0;
      const freteQzB2b = m.freteQzB2b || 0;
      const freteB2b = freteQzB2b > 0 ? freteQzB2b : freteCte;
      const freteB2c = m.freteB2c || 0;
      return {
        mesKey: m.mesKey,
        mesLabel: m.mesLabel,
        freteB2b,
        freteCte,
        freteQzB2b,
        freteB2c,
        fretePago: freteB2b,
        label: freteQzB2b > 0
          ? 'Fretes B2B (quinzenal) + B2C (quinzenal)'
          : 'Fretes B2B (CT-e fallback) + B2C (quinzenal)'
      };
    });
  } catch (e) {
    console.warn('[fretes] getFretesMonthlyCustoRows', e);
    return [];
  }
}

function refreshCustoUnilogIfVisible() {
  try {
    if (document.getElementById('page-custoUnilog')?.classList.contains('active')
      && typeof window.renderCustoUnilog === 'function') {
      window.renderCustoUnilog();
    }
  } catch (e) {
    console.warn('[fretes] refreshCustoUnilogIfVisible', e);
  }
}

window.styleExportSheet = styleExportSheet;
window.downloadWorkbook = downloadWorkbook;
window.getFretesMonthlyCustoRows = getFretesMonthlyCustoRows;
window.initFretes = initFretes;
window.flushAllFretesEdits = flushAllFretesEdits;
window.loadSavedFretesFiles = loadSavedFretesFiles;
window.FretesSAP = {
  getMap: () => sapNfMap,
  normNFKey,
  parseSapNum,
  buildSapNfMap,
  mergeSapNfMaps,
  lookupSapEntry,
  isRelevantValorDiff,
  isSapLoaded,
  loadSapRowsFromWorkbook,
  ensureLoaded: (silent = true) => loadSavedFretesFiles(silent).then(() => isSapLoaded()),
  restoreSapFromRec,
  persistSapNfMap,
  loadSavedSapNfMap,
  repairSapNfMapInPlace,
  scrubSharedGhostSapFaces,
  scrubRepeatingNoApFaces,
  refinalizeSapMapFromStoredFields,
  aggregateNfPago
};
window.fteNeedsCloudReload = fteNeedsCloudReload;
window.FretesQz = { restoreQuinzenalBackup, qzDupRows };
window.FretesDebug = {
  version: () => FRETES_JS_VERSION,
  overchargeNFs: (list) => overchargeNFs(list),
  nfIsOverchargeSuspect,
  nfOverchargeAlreadyDecided,
  findNfRec,
  currentNFs: () => currentNFs
};

(function _debugInvalidCteExcl() {
  try {
    const samples = ['100849', 100849, '0100849', '100.849', '88567', '1689055', '88362', '97886', '87156', '88018', '94464', '102231'];
    const okMatch = samples.every(isCteInvalidUnilog) && !isCteInvalidUnilog('88225') && !isCteInvalidUnilog('88226')
      && !isCteInvalidUnilog('1699055') && !isCteInvalidUnilog('88352') && !isCteInvalidUnilog('97885')
      && !isCteInvalidUnilog('1782801') && !isCteInvalidUnilog('80040') && !isCteInvalidUnilog('87390');
    const netSum = Object.values(FTE_UNILOG_INVALID_NET).reduce((s, v) => s + v, 0);
    const erCte = errosRetiradosRows([]).filter(r => r.tipo === 'cte');
    const erKeys = erCte.map(r => String(r.numCte));
    const uniqueRowsOk = erCte.length === 110 && new Set(erKeys).size === 110 && erKeys.includes('87156') && erKeys.includes('94464');
    const recDupNf = errosRetiradosRows([
      buildNfRecord({ nf: '97723', valorNF: 100000, temDevolucao: false, ctes: [{ numCte: '87156', pago: 8785.28 }] }),
      buildNfRecord({ nf: '97735', valorNF: 1000, temDevolucao: false, ctes: [{ numCte: '87156', pago: 180.72 }] })
    ]).filter(r => r.tipo === 'cte' && String(r.numCte) === '87156');
    const twoNfOk = recDupNf.length === 1 && /97723/.test(recDupNf[0].nf) && /97735/.test(recDupNf[0].nf);
    const netOk = Math.abs(netSum - 148028.24) < 0.02
      && FTE_COBRANCA_EXCL_CTE.size === 110
      && uniqueRowsOk && twoNfOk
      && Math.abs(cteUnilogInvalidNet('1689506') - 38.30) < 0.001
      && Math.abs(cteUnilogInvalidNet('87156') - 7957.33) < 0.001
      && Math.abs(cteUnilogInvalidNet('94464') - 81.24) < 0.001
      && Math.abs(cteUnilogInvalidNet('1702801') - 533.60) < 0.001
      && Math.abs(FTE_UNILOG_INVALID_GROSS_TOTAL - 166792.38) < 0.02
      && Math.abs(ctePagoRetiradoOficial('88567') - 90 * CTE_TAX_GROSSUP) < 0.001;
    const recDrop = buildNfRecord({
      nf: 'TEST-OC-DROP', valorNF: 10000, temDevolucao: false,
      ctes: [{ numCte: '88567', pago: 676.06 }, { numCte: '88225', pago: 676.06 }]
    });
    const dropped = !recDrop.overchargeFlag && !nfIsOverchargeSuspect(recDrop) && recDrop.nCte === 1
      && Math.abs(recDrop.pago - 676.06) < 0.01 && !recDrop.cobrancaExcluir;
    const recKeep = buildNfRecord({
      nf: 'TEST-OC-KEEP', valorNF: 10000, temDevolucao: false,
      ctes: [{ numCte: '88225', pago: 676.06 }, { numCte: '88226', pago: 676.06 }]
    });
    const kept = recKeep.overchargeFlag && nfIsOverchargeSuspect(recKeep);
    const recAllInv = buildNfRecord({
      nf: 'TEST-OC-ALL', valorNF: 10000, temDevolucao: false,
      ctes: [{ numCte: '88567', pago: 676.06 }, { numCte: '88521', pago: 676.06 }]
    });
    const allOut = !!recAllInv.cobrancaExcluir && !nfIsOverchargeSuspect(recAllInv)
      && !(num(recAllInv.pago) > 0.005);
    const recStay = buildNfRecord({
      nf: 'TEST-OC-STAY', valorNF: 10000, temDevolucao: false,
      ctes: [
        { numCte: '88567', pago: 676.06 },
        { numCte: '88225', pago: 676.06 },
        { numCte: '88226', pago: 676.06 }
      ]
    });
    const stayNums = billedCtesOf(recStay).map(c => String(c.numCte));
    const stayed = nfIsOverchargeSuspect(recStay) && recStay.nCte === 2
      && stayNums.includes('88225') && stayNums.includes('88226') && !stayNums.includes('88567');
    const tax = ctePagoRetiradoComImpostos({ pago: 100, taxGrossed: false });
    const taxOk = Math.abs(tax - 100 * CTE_TAX_GROSSUP) < 0.001;
    const taxAlreadyOk = Math.abs(ctePagoRetiradoComImpostos({ pago: 112.676 }) - 112.676) < 0.001;
    const qzSkip = Math.abs(qzRowPagoCobranca({
      pago: 1000,
      ctes: [{ numCte: '88567', pago: 400 }, { numCte: '88225', pago: 600 }]
    }) - 600) < 0.001
      && qzRowPagoCobranca({ nf: '4555', nfKey: '4555', pago: 9999, ctes: [{ numCte: '88225', pago: 9999 }] }) === 0;
    const mergeInto = { valorNF: 0, pago: 0, nCte: 0 };
    mergeQzB2BNf(mergeInto, {
      valorNF: 10000, pago: 1000, nCte: 2, dtNF: null,
      ctes: [{ numCte: '88567', pago: 400 }, { numCte: '88225', pago: 600 }]
    });
    const mergeOk = Math.abs(mergeInto.pago - 600) < 0.001 && mergeInto.nCte === 1;
    const recUnequal = buildNfRecord({
      nf: 'TEST-OC-UNEQ', valorNF: 10000, temDevolucao: false,
      ctes: [{ numCte: '88225', pago: 400 }, { numCte: '88226', pago: 800 }]
    });
    const unequalOk = recUnequal.overchargeFlag && nfIsOverchargeSuspect(recUnequal) && recUnequal.nCte === 2;
    const recTransf = buildNfRecord({
      nf: '4555', valorNF: 100000, temDevolucao: false,
      ctes: [{ numCte: '88225', pago: 72618 }]
    });
    const sum = computeSummary([recDrop, recKeep, recAllInv, recStay, recTransf], 'test');
    const kpiSplit = Math.abs(sum.exclPagoCte - FTE_UNILOG_INVALID_GROSS_TOTAL) < 0.02
      && Math.abs((sum.exclPago || 0) - FTE_UNILOG_INVALID_GROSS_TOTAL) < 0.02
      && Math.abs((sum.ajusteCobranca || 0) - (FTE_UNILOG_INVALID_GROSS_TOTAL + FTE_COBRANCA_CREDITO_UNILOG_DEV + FTE_COBRANCA_DESC_SAP_TOTAL + (sum.ajusteDup || 0) - (sum.ajusteTde || 0))) < 0.02
      && Math.abs((sum.exclPagoTransf || 0) - 72618) < 0.05
      && sum.nExclCte === 110
      && !unilogClaimNFs([recAllInv]).length
      && recTransf.cobrancaExcluir && !nfIsOverchargeSuspect(recTransf);
    const truckKeys = buildTransfInternaKeys([
      { nf: '4561', destinatario: 'DELTA FOODS BRASIL', valorNF: 183336, pago: 15914, ctes: [{ numCte: '40443', tipoOp: 'SAIDA', peso: 4589, pago: 15914 }] },
      { nf: '4570', destinatario: 'DELTA FOODS BRASIL', valorNF: 61500, pago: 13737, ctes: [{ numCte: '40582', tipoOp: 'SAIDA', peso: 1728, pago: 13737 }] },
      { nf: '4571', destinatario: 'DELTA FOODS BRASIL', valorNF: 2843, pago: 635, ctes: [{ numCte: '40582', tipoOp: 'SAIDA', peso: 80, pago: 635 }] },
      { nf: '97262', destinatario: 'DELTA FOODS BRASIL', valorNF: 141, pago: 33, ctes: [{ numCte: '1696901', tipoOp: 'SAIDA', peso: 11, pago: 33 }] }
    ]);
    const recNov = buildNfRecord({
      nf: '4561', valorNF: 183336, destinatario: 'DELTA FOODS BRASIL', transfInterna: true, temDevolucao: false,
      ctes: [{ numCte: '40443', tipoOp: 'SAIDA', peso: 4589, pago: 15914 }]
    });
    const truckOk = truckKeys.has('4561') && truckKeys.has('4570') && truckKeys.has('4571') && !truckKeys.has('97262')
      && recNov.cobrancaExcluir && !nfSemDecisao(recNov);
    let qbOk = true;
    if (typeof company !== 'undefined') {
      const prevCo = company;
      company = 'QB';
      try {
        const qbRec = buildNfRecord({
          nf: '4555', valorNF: 100000, temDevolucao: false,
          ctes: [{ numCte: '88567', pago: 676.06 }, { numCte: '88225', pago: 676.06 }]
        });
        const qbSum = computeSummary([qbRec], 'qb');
        const qbRows = errosRetiradosRows([]).filter(r => r.tipo === 'cte');
        qbOk = !isCteInvalidUnilog('88567') && !isCteDevDeltaOk('321057')
          && !qbRec.cobrancaExcluir && !qbRec.cobrancaDescontoSap
          && !isNfTransferencia(qbRec)
          && Math.abs((qbSum.ajusteCobranca || 0) - ((qbSum.ajusteDup || 0) - (qbSum.ajusteTde || 0))) < 0.02
          && Math.abs(qbSum.debitoUnilog - qbSum.totalPago) < 0.02
          && qbSum.totalPago > 1000
          && qbRows.length === 0;
      } finally {
        company = prevCo;
      }
    }
    if (!okMatch || !netOk || !dropped || !kept || !allOut || !stayed || !taxOk || !taxAlreadyOk || !qzSkip || !mergeOk || !kpiSplit || !unequalOk || !truckOk || !qbOk) {
      console.warn('[Fretes] invalid CT-e excl checks failed', { okMatch, netOk, uniqueRowsOk, twoNfOk, netSum, dropped, kept, allOut, stayed, taxOk, taxAlreadyOk, qzSkip, mergeOk, kpiSplit, unequalOk, qbOk, recDrop, recKeep, recAllInv, recStay, recUnequal, recTransf, mergeInto, sum });
    } else console.debug('[Fretes] invalid CT-e excl OK');
  } catch (err) {
    console.warn('[Fretes] invalid CT-e excl checks threw', err);
  }
})();

(function _debugTarifaNov2026() {
  try {
    const esp = cteEsperado(1000);
    const minNov = 186 * CTE_TAX_GROSSUP;
    const tdeNov = 300 * CTE_TAX_GROSSUP;
    const tdeOut = 165 * CTE_TAX_GROSSUP;
    const recNov = buildNfRecord({
      nf: 'TEST-MIN-NOV', valorNF: 1000, uf: 'SP', mesKey: '2026-11', temDevolucao: false,
      ctes: [{ numCte: '90001', pago: minNov, uf: 'SP' }]
    });
    const recOut = buildNfRecord({
      nf: 'TEST-MIN-OUT', valorNF: 1000, uf: 'SP', mesKey: '2026-10', temDevolucao: false,
      ctes: [{ numCte: '90002', pago: minNov, uf: 'SP' }]
    });
    const recTdeNov = buildNfRecord({
      nf: 'TEST-TDE-NOV', valorNF: 1000, uf: 'SP', mesKey: '2026-11', temDevolucao: false,
      ctes: [{ numCte: '90003', pago: esp + tdeNov, uf: 'SP' }]
    });
    const recTdeOut = buildNfRecord({
      nf: 'TEST-TDE-OUT', valorNF: 1000, uf: 'SP', mesKey: '2026-10', temDevolucao: false,
      ctes: [{ numCte: '90004', pago: esp + tdeOut, uf: 'SP' }]
    });
    const recBoth = buildNfRecord({
      nf: 'TEST-MIN-TDE-NOV', valorNF: 1000, uf: 'SP', mesKey: '2026-11', temDevolucao: false,
      ctes: [{ numCte: '90005', pago: (186 + 300) * CTE_TAX_GROSSUP, uf: 'SP' }]
    });
    const recAp = buildNfRecord({
      nf: 'TEST-MIN-AP', valorNF: 1000, uf: 'AP', mesKey: '2026-11', temDevolucao: false,
      ctes: [{ numCte: '90006', pago: 450 * CTE_TAX_GROSSUP, uf: 'AP' }]
    });
    const recOldInNov = buildNfRecord({
      nf: 'TEST-MIN-OLD-NOV', valorNF: 417.80, uf: 'SP', mesKey: '2026-11', temDevolucao: false,
      ctes: [{ numCte: '90007', pago: 29 * CTE_TAX_GROSSUP, uf: 'SP' }]
    });
    const recNear = buildNfRecord({
      nf: 'TEST-MIN-3179', valorNF: 417.80, uf: 'SP', mesKey: '2026-11', temDevolucao: false,
      ctes: [{ numCte: '90008', pago: 31.79, uf: 'SP' }]
    });
    const recTdeOldNov = buildNfRecord({
      nf: 'TEST-TDE-OLD-NOV', valorNF: 5000, uf: 'SP', mesKey: '2026-11', temDevolucao: false,
      ctes: [{ numCte: '90009', pago: cteEsperado(5000) + tdeOut, uf: 'SP' }]
    });
    const ok = recNov.freteMin && recNov.freteMinBase === 186 && !nfSemDecisao(recNov)
      && !recOut.freteMin && recOut.status === 'min'
      && recTdeNov.tde && recTdeNov.status === 'ok' && !nfSemDecisao(recTdeNov)
      && recTdeOut.tde && recTdeOut.status === 'ok'
      && recBoth.freteMin && recBoth.tde && recBoth.freteMinBase === 186
      && recAp.freteMin && recAp.freteMinBase === 450 && recAp.freteMinUf === 'AP'
      && recOldInNov.freteMin && recOldInNov.freteMinBase === 29 && !nfSemDecisao(recOldInNov)
      && recNear.freteMin && recNear.freteMinBase === 29 && !nfSemDecisao(recNear)
      && recTdeOldNov.tde && recTdeOldNov.status === 'ok' && !nfSemDecisao(recTdeOldNov)
      && fteTdeDe('2026-10') === 165 && fteTdeDe('2026-11') === 300;
    if (!ok) console.warn('[Fretes] tarifa nov/2026 checks failed', { recNov, recOut, recTdeNov, recTdeOut, recBoth, recAp, recOldInNov, recNear, recTdeOldNov });
    else console.debug('[Fretes] tarifa nov/2026 OK');
  } catch (err) {
    console.warn('[Fretes] tarifa nov/2026 checks threw', err);
  }
})();

(function _debugDevDeltaCte() {
  try {
    const nums = ['1696229', '321057', '321667', '321668', '322566', '322567'];
    const notInExcl = nums.every(n => !FTE_COBRANCA_EXCL_CTE.has(n) && !isCteInvalidUnilog(n));
    const matchOk = nums.every(n => isCteDevDeltaOk(n))
      && isCteDevDeltaOk(321057) && isCteDevDeltaOk('0321057') && isCteDevDeltaOk(321057.0)
      && !isCteDevDeltaOk('88225') && !isCteDevDeltaOk('88567');
    const esperado = cteEsperado(10000);
    const recPair = buildNfRecord({
      nf: 'TEST-DEV-DELTA-PAIR', valorNF: 10000, temDevolucao: false,
      ctes: [{ numCte: '88225', pago: esperado }, { numCte: '321057', pago: esperado }]
    });
    const pairOk = recPair.devDelta && recPair.custoOk === 1 && !nfIsOverchargeSuspect(recPair)
      && !recPair.devExplainFlag && recPair.diff <= 0.5
      && recPair.aceiteDevDelta > 0.5
      && !unilogClaimNFs([recPair]).length
      && recPair.ctes.some(c => String(c.numCte) === '321057' && c.devDeltaOk && c.devolucao)
      && recPair.ctes.some(c => String(c.numCte) === '88225' && !c.devDeltaOk);
    const recMix = buildNfRecord({
      nf: 'TEST-DEV-DELTA-MIX', valorNF: 10000, temDevolucao: false,
      ctes: [
        { numCte: '88225', pago: esperado },
        { numCte: '88226', pago: esperado },
        { numCte: '321057', pago: esperado }
      ]
    });
    const mixHits = recMix.ctes.filter(c => c.devDeltaOk).map(c => String(c.numCte));
    const mixOk = !nfIsOverchargeSuspect(recMix) && recMix.temDevolucao && recMix.custoOk !== 1
      && recMix.aceiteDevDelta > 0.5 && recMix.diff > 0.5
      && mixHits.length === 1 && mixHits[0] === '321057'
      && recMix.ctes.filter(c => !c.devDeltaOk && !c.cobrancaExcluir).length === 2
      && unilogClaimNFs([recMix]).length === 1;
    if (!notInExcl || !matchOk || !pairOk || !mixOk) {
      console.warn('[Fretes] Delta CT-e OK checks failed', { notInExcl, matchOk, pairOk, mixOk, recPair, recMix });
    } else console.debug('[Fretes] Delta CT-e OK checks OK');
  } catch (err) {
    console.warn('[Fretes] Delta CT-e OK checks threw', err);
  }
})();

(function _debugCteValAndDevOvercharge() {
  try {
    const esperado = cteEsperado(60866.25);
    const recMix = buildNfRecord({
      nf: '968851', valorNF: 60866.25, temDevolucao: false,
      ctes: [
        { numCte: '1694209', pago: 4114.90, validacao: 'validado' },
        { numCte: '1694825', pago: 2057.45, validacao: 'rejeitado', motivoUnilog: 'CT-e extra' }
      ]
    });
    const mixOk = recMix.status === 'parcial'
      && recMix.custoOk !== 1 && recMix.custoKo === 1
      && Math.abs(recMix.diff - 2057.45) < 0.05
      && recMix.ajusteDevolvido < 0.05
      && !nfIsOverchargeSuspect(recMix)
      && unilogClaimNFs([recMix]).length === 1;

    const recAllVal = buildNfRecord({
      nf: '968852', valorNF: 60866.25, temDevolucao: false,
      ctes: [
        { numCte: '1694209', pago: 4114.90, validacao: 'validado' },
        { numCte: '1694825', pago: 2057.45, validacao: 'validado' }
      ]
    });
    const allValOk = recAllVal.status === 'ok' && recAllVal.custoOk === 1 && recAllVal.diff <= 0.5
      && !nfIsOverchargeSuspect(recAllVal) && !unilogClaimNFs([recAllVal]).length;

    const recAllRej = buildNfRecord({
      nf: '968853', valorNF: 60866.25, temDevolucao: false,
      ctes: [
        { numCte: '1694209', pago: 4114.90, validacao: 'rejeitado' },
        { numCte: '1694825', pago: 2057.45, validacao: 'rejeitado' }
      ]
    });
    const allRejOk = recAllRej.status === 'ko' && recAllRej.custoKo === 1 && recAllRej.custoOk !== 1
      && Math.abs(recAllRej.diff - 2057.45) < 0.05 && recAllRej.ajusteDevolvido < 0.05 && !nfIsOverchargeSuspect(recAllRej)
      && unilogClaimNFs([recAllRej]).length === 1;

    const recPend = buildNfRecord({
      nf: '968854', valorNF: 60866.25, temDevolucao: false,
      ctes: [
        { numCte: '1694209', pago: 4114.90, validacao: 'validado' },
        { numCte: '1694825', pago: 2057.45 }
      ]
    });
    const pendOk = recPend.status === 'flag' && nfIsReentrega(recPend) && !nfIsOverchargeSuspect(recPend);
    const recOc = buildNfRecord({
      nf: '968855', valorNF: 60866.25, temDevolucao: false,
      ctes: [
        { numCte: '1694209', pago: 4114.90 },
        { numCte: '1694999', pago: 4114.90 }
      ]
    });
    const ocPendOk = recOc.status === 'flag' && nfIsOverchargeSuspect(recOc) && !nfIsReentrega(recOc);

    const expRe = cteEsperado(24942);
    const kReU = normNFKey('9779101');
    const kReD = normNFKey('9779102');
    nfRespByCo[co] = nfRespByCo[co] || {};
    nfRespByCo[co][kReU] = { nf: '9779101', resp: 'Unilog', nota: 'reentrega teste' };
    nfRespByCo[co][kReD] = { nf: '9779102', resp: 'Delta', nota: 'delta teste' };
    const recReU = buildNfRecord({
      nf: '9779101', valorNF: 24942, temDevolucao: false,
      ctes: [
        { numCte: '1705172', pago: expRe },
        { numCte: '1709910', pago: expRe / 2 }
      ]
    });
    const recReD = buildNfRecord({
      nf: '9779102', valorNF: 24942, temDevolucao: false,
      ctes: [
        { numCte: '1705172', pago: expRe },
        { numCte: '1709910', pago: expRe / 2 }
      ]
    });
    const reUOk = nfIsReentrega(recReU) && recReU.custoKo === 1 && recReU.custoOk !== 1
      && recReU.diff > 0.5 && recReU.aceiteDevDelta < 0.05
      && unilogClaimNFs([recReU]).length === 1;
    const reDOk = nfIsReentrega(recReD) && recReD.custoOk === 1 && recReD.diff <= 0.5
      && recReD.aceiteDevDelta > 0.5 && !unilogClaimNFs([recReD]).length;
    const recMeia = buildNfRecord({
      nf: '99740', valorNF: 12127.50, temDevolucao: false,
      ctes: [
        { numCte: '95802', pago: 1005.80 },
        { numCte: '97836', pago: 502.90 }
      ]
    });
    const meiaOk = nfIsReentrega(recMeia) && !nfIsOverchargeSuspect(recMeia) && !nfSemDecisao(recMeia)
      && recMeia.aceiteTde > 180 && recMeia.aceiteTde < 190
      && Math.abs(recMeia.esperado - (recMeia.esperadoBase + recMeia.aceiteMin + recMeia.aceiteTde)) < 0.05
      && recMeia.aceite < 0.05
      && Math.abs(recMeia.diff - 502.90) < 1;
    delete nfRespByCo[co][kReU];
    delete nfRespByCo[co][kReD];

    const co = fteCompany();
    const kUni = normNFKey('107131');
    const kDel = normNFKey('107132');
    const kPor = normNFKey('107133');
    nfRespByCo[co] = nfRespByCo[co] || {};
    nfRespByCo[co][kUni] = { nf: '107131', resp: 'Unilog', nota: 'teste' };
    nfRespByCo[co][kDel] = { nf: '107132', resp: 'Delta', nota: 'teste' };
    nfRespByCo[co][kPor] = { nf: '107133', resp: '', nota: '' };

    const recUni = buildNfRecord({
      nf: '107131', valorNF: 10000, temDevolucao: true,
      ctes: [
        { numCte: '320576', pago: esperado, devolucao: false },
        { numCte: '1745896', pago: esperado, devolucao: true }
      ]
    });
    const uniOk = recUni.status === 'dev' && recUni.custoKo === 1 && recUni.custoOk !== 1
      && !nfIsOverchargeSuspect(recUni)
      && unilogClaimNFs([recUni]).length === 1
      && recUni.diff > 0.5
      && recUni.ajusteDevolvido < 0.05
      && !recUni.ajusteDevOficial;

    const recDel = buildNfRecord({
      nf: '107132', valorNF: 10000, temDevolucao: true,
      ctes: [
        { numCte: '320576', pago: esperado, devolucao: false },
        { numCte: '1745896', pago: esperado, devolucao: true }
      ]
    });
    const delOk = recDel.custoOk === 1 && !nfIsOverchargeSuspect(recDel)
      && !unilogClaimNFs([recDel]).length
      && recDel.diff <= 0.5
      && recDel.aceiteDevDelta > 0.5
      && Math.abs(recDel.esperado - (recDel.esperadoBase + recDel.aceiteMin + recDel.aceiteTde)) < 0.05
      && Math.abs(recDel.aceite - recDel.aceiteDevDelta) < 0.05;

    const recPor = buildNfRecord({
      nf: '107133', valorNF: 10000, temDevolucao: true,
      ctes: [
        { numCte: '320576', pago: esperado, devolucao: false },
        { numCte: '1745896', pago: esperado, devolucao: true }
      ]
    });
    const porOk = recPor.status === 'dev' && recPor.devExplainFlag && !nfIsOverchargeSuspect(recPor)
      && unilogClaimNFs([recPor]).length === 1;

    const ocSample = overchargeNFs([recMix, recAllVal, recAllRej, recPend, recOc, recUni, recDel, recPor]);
    const ocDevFree = ocSample.length === 1 && String(ocSample[0].nf) === '968855'
      && ocSample.every(x => !nfHasDevolucao(x));

    const k815 = normNFKey('100815');
    nfOkByCo[co] = nfOkByCo[co] || {};
    nfOkByCo[co][k815] = { nf: '100815', verdict: 'ok', ok: true, nota: '', ctes: {} };
    const rec815 = buildNfRecord({
      nf: '100815', valorNF: 9745.76, temDevolucao: false,
      ctes: [
        { numCte: '88225', pago: 633.59 },
        { numCte: '88226', pago: 633.59 }
      ]
    });
    const ok815 = rec815.custoOk === 1 && rec815.status === 'ok'
      && !nfIsOverchargeSuspect(rec815)
      && !overchargeNFs([rec815, recPend]).some(x => String(x.nf) === '100815');
    const recStale = {
      nf: '100815', custoOk: 0, custoKo: 0, cobrancaExcluir: false, temDevolucao: false,
      ctes: [
        { numCte: '88225', pago: 633.59, cobrancaExcluir: false },
        { numCte: '88226', pago: 633.59, cobrancaExcluir: false }
      ]
    };
    const staleOk = nfOverchargeAlreadyDecided(recStale) && !nfIsOverchargeSuspect(recStale);
    delete nfOkByCo[co][k815];

    delete nfRespByCo[co][kUni];
    delete nfRespByCo[co][kDel];
    delete nfRespByCo[co][kPor];

    if (!mixOk || !allValOk || !allRejOk || !pendOk || !ocPendOk || !reUOk || !reDOk || !meiaOk || !uniOk || !delOk || !porOk || !ocDevFree || !ok815 || !staleOk) {
      console.warn('[Fretes] CT-e validação / devolução overcharge checks failed', {
        mixOk, allValOk, allRejOk, pendOk, ocPendOk, reUOk, reDOk, meiaOk, uniOk, delOk, porOk, ocDevFree, ok815, staleOk,
        recMix, recAllVal, recAllRej, recPend, recUni, recDel, recPor, rec815, ocSample, recMeia
      });
    } else console.debug('[Fretes] CT-e validação / devolução overcharge OK');
  } catch (err) {
    console.warn('[Fretes] CT-e validação checks threw', err);
  }
})();
