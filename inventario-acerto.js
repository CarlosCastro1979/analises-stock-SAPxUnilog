/* Inventário — dados próprios (SAP início, WMS início, pós-inventário Zion).
 * O físico é a aba «Exportação Zion WMS» sem a classe FI.
 * A validação (SAP depois do lançamento) não recalcula os resumos. */
(function (global) {
  'use strict';

  const INVENTARIO_ACERTO_JS_VERSION = '1.2.18';
  const INVENTARIO_ACERTO_DEPOTS = ['8', '99', '11', '22', '44'];
  const INVENTARIO_ACERTO_SHEETS = { 8: '0008', 99: '0099', 11: '0011', 22: '0022', 44: '0044' };
  const IA_SLOTS = {
    sap: 'inv_sap_inicio',
    wms: 'inv_wms_inicio',
    pos: 'inv_pos_zion',
    depois: 'inv_sap_depois'
  };
  const IA_ZION_SHEET = 'Exportação Zion WMS';

  const IA = {
    sap: [],
    wms: [],
    fis: [],
    sapDepois: [],
    names: { sap: '', wms: '', pos: '', depois: '' },
    wmsFmt: '',
    fiDropped: 0,
    exclDropped: 0,
    loaded: false
  };

  const drills = { ia: null, irsf: null, irwf: null, irsw: null, irv: null };
  const treeOpen = {};
  function iaTree(prefix) {
    if (!treeOpen[prefix]) treeOpen[prefix] = { cat: {}, sub: {}, dep: {}, depCat: {}, depSub: {} };
    return treeOpen[prefix];
  }

  function iaN(n, one, many) { return n + ' ' + (Number(n) === 1 ? one : many); }

  function iaDepotOfClasse(classe) {
    const c = String(classe || '').trim().toUpperCase();
    if (!c || c === 'FI') return '';
    const map = typeof DEPOT_MAP !== 'undefined' ? DEPOT_MAP : {};
    for (const dk of INVENTARIO_ACERTO_DEPOTS) {
      const classes = (map[dk] && map[dk].classes) || [];
      if (classes.some(function (x) { return String(x).toUpperCase() === c; })) return dk;
    }
    return '';
  }

  /** Só o cadastro de materiais (occParams). Sem autoCat nem SUBGRU Unilog. */
  function iaCatOf(ean) {
    const want = typeof nEAN === 'function' ? nEAN(ean) : String(ean || '').trim();
    if (!want) return { cat: 'Sem categoria', subcat: '' };
    const params = typeof occParams !== 'undefined' ? occParams : [];
    const p = params.find(function (x) {
      const pe = typeof nEAN === 'function' ? nEAN(x.ean) : String(x.ean || '').trim();
      return pe === want;
    });
    if (p && (p.cat || p.subcat)) return { cat: p.cat || 'Sem categoria', subcat: p.subcat || '' };
    return { cat: 'Sem categoria', subcat: '' };
  }

  function iaSheetRows(buf) {
    if (typeof XLSX === 'undefined') throw new Error('XLSX não carregado');
    const wb = XLSX.read(buf, { type: 'array' });
    const name = wb.SheetNames[0];
    return XLSX.utils.sheet_to_json(wb.Sheets[name], { defval: '' });
  }

  function iaFindZionSheet(wb) {
    return (wb.SheetNames || []).find(function (n) {
      return String(n || '').trim().toLowerCase() === IA_ZION_SHEET.toLowerCase();
    }) || '';
  }

  function iaZionRows(buf) {
    if (typeof XLSX === 'undefined') throw new Error('XLSX não carregado');
    const wb = XLSX.read(buf, { type: 'array' });
    const name = iaFindZionSheet(wb);
    if (!name) throw new Error('O pós-inventário tem de ter a aba «' + IA_ZION_SHEET + '». As outras abas não são lidas.');
    return XLSX.utils.sheet_to_json(wb.Sheets[name], { defval: '' });
  }

  /** Zion: CLAPRO / CODPRO / QTETOTAL (mesmo layout do pós-inventário). */
  function iaLooksLikeZionRaw(raw) {
    const sample = (raw || []).find(function (r) { return r && typeof r === 'object'; });
    if (!sample) return false;
    const keys = Object.keys(sample).map(function (k) { return String(k).trim().toUpperCase(); });
    const has = function (name) { return keys.indexOf(name) >= 0; };
    return has('CLAPRO') && has('CODPRO') && (has('QTETOTAL') || has('QTEPRO') || has('QTDE'));
  }

  /**
   * WMS início: aceita ocupação Unilog (stocks) OU o mesmo Excel Zion do pós-inventário.
   * Preferência: aba «Exportação Zion WMS» se existir; senão detecta colunas Zion na 1ª aba; senão ocupação.
   */
  function iaParseWmsInicio(buf) {
    if (typeof XLSX === 'undefined') throw new Error('XLSX não carregado');
    const wb = XLSX.read(buf, { type: 'array' });
    const zionName = iaFindZionSheet(wb);
    if (zionName) {
      const z = iaNormZion(XLSX.utils.sheet_to_json(wb.Sheets[zionName], { defval: '' }));
      return { rows: z, fmt: 'zion', label: 'Zion (' + IA_ZION_SHEET + ')' };
    }
    const first = wb.SheetNames[0];
    const raw = XLSX.utils.sheet_to_json(wb.Sheets[first], { defval: '' });
    if (iaLooksLikeZionRaw(raw)) {
      const z = iaNormZion(raw);
      return { rows: z, fmt: 'zion', label: 'Zion (1ª aba)' };
    }
    const occ = iaNormWms(raw);
    return { rows: occ, fmt: 'ocupacao', label: 'ocupação Unilog' };
  }

  function iaNormSap(raw) {
    if (typeof normSap !== 'function') throw new Error('Leitor SAP ainda não está pronto');
    if (typeof syncCompanyDepotMap === 'function') syncCompanyDepotMap();
    return normSap(raw).filter(function (r) {
      return INVENTARIO_ACERTO_DEPOTS.includes(String(r.deposito));
    }).map(function (r) {
      return {
        depot: String(r.deposito),
        EAN_norm: r.EAN_norm,
        lote: r.Lote_norm || '',
        qt: Number(r.qt) || 0,
        desc: r.desc || '',
        material: r.material || '',
        preco: Number(r.preco) || 0,
        umb: 'UN'
      };
    });
  }

  function iaNormWms(raw) {
    if (typeof normUni !== 'function') throw new Error('Leitor Unilog ainda não está pronto');
    let rows = normUni(raw);
    if (typeof filterUniForCompany === 'function') rows = filterUniForCompany(rows);
    return rows.filter(function (r) { return String(r.classe || '').toUpperCase() !== 'FI'; }).map(function (r) {
      const dk = iaDepotOfClasse(r.classe);
      if (!dk || !r.EAN_norm) return null;
      return {
        depot: dk,
        classe: r.classe,
        EAN_norm: r.EAN_norm,
        lote: r.Lote_norm || '',
        qt: Number(r.qt) || 0,
        desc: r.produto || '',
        preco: Number(r.vlr) || 0,
        subgru: '',
        umb: 'UN'
      };
    }).filter(Boolean);
  }

  function iaNormZion(raw) {
    let fi = 0;
    const out = [];
    raw.forEach(function (r) {
      const classe = String(r.CLAPRO || r.Clapro || '').trim().toUpperCase();
      if (!classe) return;
      if (classe === 'FI') { fi++; return; }
      const dk = iaDepotOfClasse(classe);
      const ean = typeof nEAN === 'function' ? nEAN(r.CODPRO) : String(r.CODPRO || '').trim();
      if (!dk || !ean) return;
      const lote = typeof nLote === 'function' ? nLote(r.LOTFAB) : String(r.LOTFAB || '').trim();
      const qty = typeof nQty === 'function' ? nQty(r.QTETOTAL) : Number(r.QTETOTAL) || 0;
      out.push({
        depot: dk,
        classe: classe,
        EAN_norm: ean,
        lote: lote || '',
        qt: qty,
        desc: String(r.DESPRO || '').trim(),
        preco: typeof nQty === 'function' ? nQty(r.VALUNI) : Number(r.VALUNI) || 0,
        subgru: String(r.SUBGRU || '').trim(),
        umb: String(r.TIPUC || 'UN').trim() || 'UN',
        endereco: String(r.ETIQUE || '').trim()
      });
    });
    out._fiDropped = fi;
    return out;
  }

  function iaIndex(list) {
    const m = {};
    (list || []).forEach(function (r) {
      const k = r.depot + '|' + r.EAN_norm + '|' + (r.lote || '');
      if (!m[k]) {
        m[k] = {
          depot: r.depot, EAN_norm: r.EAN_norm, lote: r.lote || '', qt: 0,
          desc: r.desc || '', material: r.material || '', preco: 0, subgru: r.subgru || '', umb: r.umb || 'UN'
        };
      }
      m[k].qt += Number(r.qt) || 0;
      if (r.desc && !m[k].desc) m[k].desc = r.desc;
      if (r.material) m[k].material = r.material;
      if (r.preco > 0 && !(m[k].preco > 0)) m[k].preco = r.preco;
      if (r.subgru && !m[k].subgru) m[k].subgru = r.subgru;
    });
    return m;
  }

  /** Código SAP pelo EAN no extract do inventário (qualquer dep/lote), depois mapa global / override. */
  function iaMaterialOf(ean, sapRow) {
    if (sapRow && sapRow.material) return String(sapRow.material).trim();
    if (!ean) return '';
    const fromInv = (IA.sap || []).find(function (r) { return r.EAN_norm === ean && r.material; });
    if (fromInv) return String(fromInv.material).trim();
    const fromDepois = (IA.sapDepois || []).find(function (r) { return r.EAN_norm === ean && r.material; });
    if (fromDepois) return String(fromDepois.material).trim();
    if (typeof getSapCode === 'function') {
      const c = String(getSapCode(ean) || '').split('/')[0].trim();
      if (c) return c;
    }
    if (typeof getManualSapMaterial === 'function') return getManualSapMaterial(ean) || '';
    return '';
  }

  /** mode: acerto | sapfis | wmsfis | sapwms | validar
   * Equip. profissional / MUIM e CX papelão (insumos) ficam sempre fora — não estão no SAP de stock. */
  function iaJoin(mode) {
    const sapSrc = mode === 'validar' ? IA.sapDepois : IA.sap;
    const sapM = iaIndex(sapSrc);
    const wmsM = iaIndex(IA.wms);
    const fisM = iaIndex(IA.fis);
    const keys = new Set([].concat(Object.keys(sapM), Object.keys(wmsM), Object.keys(fisM)));
    const out = [];
    let excl = 0;
    keys.forEach(function (k) {
      const s = sapM[k];
      const w = wmsM[k];
      const f = fisM[k];
      const base = f || s || w;
      if (!base) return;
      const ean = base.EAN_norm;
      const desc = (s && s.desc) || (f && f.desc) || (w && w.desc) || '';
      const cats = iaCatOf(ean);
      const excluded = typeof isExcluidoDifStock === 'function' && isExcluidoDifStock(ean, base.depot, desc);
      if (excluded) { excl++; return; }
      const preco = mode === 'wmsfis'
        ? ((w && w.preco > 0) ? w.preco : (s && s.preco > 0) ? s.preco : (f && f.preco > 0) ? f.preco : 0)
        : ((s && s.preco > 0) ? s.preco : (f && f.preco > 0) ? f.preco : (w && w.preco > 0) ? w.preco : 0);
      const material = iaMaterialOf(ean, s);
      const qtSap = s ? s.qt : 0;
      const qtWms = w ? w.qt : 0;
      const qtFis = f ? f.qt : 0;
      let diff;
      if (mode === 'wmsfis') diff = qtWms - qtFis;
      else if (mode === 'sapwms') diff = qtWms - qtSap;
      else diff = qtFis - qtSap;
      if (Math.abs(diff) < 0.0005) return;
      const semMat = !material;
      out.push({
        depot: base.depot,
        depotSheet: INVENTARIO_ACERTO_SHEETS[base.depot] || base.depot,
        material: material,
        EAN_norm: ean,
        desc: desc,
        lote: base.lote || '',
        cat: cats.cat,
        subcat: cats.subcat,
        qt_sap: qtSap,
        qt_wms: qtWms,
        qt_fis: qtFis,
        diff: diff,
        preco: preco,
        valor: diff * preco,
        umb: (f && f.umb) || 'UN',
        _semMaterial: semMat,
        _excluded: false,
        _estado: qtFis > 0 && qtSap === 0 ? 'Só físico' : qtSap > 0 && qtFis === 0 ? 'Só SAP' : 'Diverg.'
      });
    });
    IA.exclDropped = excl;
    return out;
  }

  /** Detalhe na UI: um SKU por depósito (soma lotes). O Excel de acerto mantém lote. */
  function iaAggregateBySku(rows) {
    const m = {};
    (rows || []).forEach(function (r) {
      const k = r.depot + '|' + (r.EAN_norm || '') + '|' + (r.material || '');
      if (!m[k]) {
        m[k] = {
          depot: r.depot,
          depotSheet: r.depotSheet,
          material: r.material || '',
          EAN_norm: r.EAN_norm || '',
          desc: r.desc || '',
          lote: '',
          cat: r.cat || '',
          subcat: r.subcat || '',
          qt_sap: 0,
          qt_wms: 0,
          qt_fis: 0,
          diff: 0,
          preco: Number(r.preco) || 0,
          valor: 0,
          umb: r.umb || 'UN',
          _semMaterial: !!r._semMaterial,
          _excluded: !!r._excluded,
          _estado: r._estado || ''
        };
      }
      const g = m[k];
      g.qt_sap += Number(r.qt_sap) || 0;
      g.qt_wms += Number(r.qt_wms) || 0;
      g.qt_fis += Number(r.qt_fis) || 0;
      g.diff += Number(r.diff) || 0;
      g.valor += Number(r.valor) || 0;
      if (r.material) { g.material = r.material; g._semMaterial = false; }
      if (r.desc && !g.desc) g.desc = r.desc;
      if (r.preco > 0 && !(g.preco > 0)) g.preco = r.preco;
      if (r.cat && (!g.cat || g.cat === 'Sem categoria')) {
        g.cat = r.cat;
        g.subcat = r.subcat || '';
      }
    });
    return Object.values(m).filter(function (g) { return Math.abs(g.diff) >= 0.0005; });
  }

  function iaFilter(rows, prefix) {
    const catMs = prefix + 'Cat';
    const subMs = prefix + 'Sub';
    let list = rows.slice();
    const cats = [...new Set(list.map(function (r) { return r.cat; }).filter(Boolean))].sort();
    if (typeof msUpdate === 'function') msUpdate(catMs, cats, 'Categorias', 'renderInv_' + prefix);
    const selCats = typeof msGet === 'function' ? msGet(catMs) : new Set();
    const subSrc = selCats.size ? list.filter(function (r) { return selCats.has(r.cat); }) : list;
    const subs = [...new Set(subSrc.map(function (r) { return r.subcat; }).filter(Boolean))].sort();
    if (typeof msUpdate === 'function') msUpdate(subMs, subs, 'Subcategorias', 'renderInv_' + prefix);
    const selSubs = typeof msGet === 'function' ? msGet(subMs) : new Set();
    if (selCats.size) list = list.filter(function (r) { return selCats.has(r.cat); });
    if (selSubs.size) list = list.filter(function (r) { return selSubs.has(r.subcat); });
    const srchEl = document.getElementById(prefix + 'Srch');
    const srch = (srchEl && srchEl.value || '').trim().toLowerCase();
    if (srch) {
      list = list.filter(function (r) {
        return String(r.material || '').toLowerCase().includes(srch) ||
          String(r.EAN_norm || '').toLowerCase().includes(srch) ||
          String(r.lote || '').toLowerCase().includes(srch) ||
          String(r.desc || '').toLowerCase().includes(srch) ||
          String(r.cat || '').toLowerCase().includes(srch);
      });
    }
    const drill = drills[prefix];
    if (drill && drill.cat) {
      list = list.filter(function (r) { return r.cat === drill.cat && (r.subcat || '') === (drill.sub || ''); });
    }
    return list;
  }

  function iaSides(mode) {
    if (mode === 'wmsfis') return { left: 'WMS', right: 'Físico', short: 'WMS×Fís' };
    if (mode === 'sapwms') return { left: 'WMS', right: 'SAP', short: 'WMS×SAP' };
    return { left: 'Físico', right: 'SAP', short: 'Fís×SAP' };
  }
  function iaAggBlank() {
    return { qty: 0, valor: 0, debito: 0, sobra: 0, n: 0 };
  }
  function iaAggAdd(acc, r) {
    acc.qty += r.diff;
    acc.valor += r.valor || 0;
    acc.n++;
    // Faltas/sobras por linha (só informativo). Débito Unilog = líquido físico−SAP se for negativo.
    if (r.diff < 0) acc.debito += Math.abs(r.valor || 0);
    if (r.diff > 0) acc.sobra += r.valor || 0;
  }
  function iaMoneyPlain(n) {
    if (!(Math.abs(n) > 0.0005)) return '—';
    return typeof fmtBrl === 'function' ? fmtBrl(Math.abs(n)) : String(Math.abs(n));
  }
  function iaFmtSignedQty(n) {
    if (n == null || !Number.isFinite(n)) return '—';
    const abs = typeof fmtPtNum === 'function' ? fmtPtNum(Math.abs(n)) : String(Math.abs(n));
    if (n > 0) return '+' + abs;
    if (n < 0) return '-' + abs;
    return abs;
  }
  function iaMoney(n) {
    if (!(Math.abs(n) > 0.0005)) return '—';
    return typeof fmtBrlLiq === 'function' ? fmtBrlLiq(n) : String(n);
  }
  function iaDiffHintQty(n, mode) {
    if (!(Math.abs(n) > 0.0005)) return 'sem diferença';
    const s = iaSides(mode);
    const abs = typeof fmtPtNum === 'function' ? fmtPtNum(Math.abs(n)) : String(Math.abs(n));
    if (n > 0) return '+' + abs + ' Un a maior no ' + s.left + ' Vs ' + s.right;
    return '-' + abs + ' Un a maior no ' + s.right + ' Vs ' + s.left;
  }
  function iaMoneyAbsTxt(n) {
    let s = typeof fmtBrlLiq === 'function' ? fmtBrlLiq(Math.abs(n)) : String(Math.abs(n));
    s = String(s).replace(/^[+\-−–\s]*/g, '').replace(/^R\$\s*/i, '').trim();
    return s;
  }
  function iaDiffHintVal(n, mode) {
    if (!(Math.abs(n) > 0.0005)) return 'sem diferença';
    const s = iaSides(mode);
    const abs = iaMoneyAbsTxt(n);
    if (n > 0) return '+' + abs + ' reais a maior no ' + s.left + ' Vs ' + s.right;
    return '-' + abs + ' reais a maior no ' + s.right + ' Vs ' + s.left;
  }
  function iaDiffCell(n, mode, kind) {
    if (!(Math.abs(n) > 0.0005)) return '<span class="num">—</span>';
    const cls = n > 0 ? 'pos' : 'neg';
    const num = kind === 'val' ? iaMoney(n) : iaFmtSignedQty(n);
    return '<span class="num ' + cls + '">' + num + '</span>';
  }
  function iaThVar(mode, label) {
    return '<th class="num"><div>' + label + '</div><div class="ia-th-sub">' + iaSides(mode).short + '</div></th>';
  }
  function iaSkuKey(r) {
    return (r.material || '') + '|' + (r.EAN_norm || '') + '|' + (r.desc || '');
  }
  function iaSkuLabel(r) {
    const bits = [];
    if (r.material) bits.push(r.material);
    else bits.push('Sem cód. SAP');
    if (r.EAN_norm) bits.push(r.EAN_norm);
    if (r.desc) bits.push(r.desc);
    return bits.join(' · ');
  }

  function iaNeed(mode) {
    if (mode === 'validar') return IA.sapDepois.length && IA.fis.length;
    if (mode === 'wmsfis') return IA.wms.length && IA.fis.length;
    if (mode === 'sapwms') return IA.sap.length && IA.wms.length;
    return IA.sap.length && IA.fis.length;
  }

  function iaMissingMsg(mode) {
    if (mode === 'validar') return 'Carrega o SAP de depois do lançamento. O físico tem de estar em Dados do inventário.';
    if (mode === 'wmsfis') return 'Carrega o WMS início e o pós-inventário em Dados do inventário.';
    if (mode === 'sapwms') return 'Carrega o SAP início e o WMS início em Dados do inventário.';
    return 'Carrega o SAP início e o pós-inventário (aba Exportação Zion WMS) em Dados do inventário.';
  }

  function iaRenderTable(prefix, rows, cols) {
    const body = document.getElementById(prefix + 'Body');
    const empty = document.getElementById(prefix + 'Empty');
    const emptyMsg = document.getElementById(prefix + 'EmptyMsg');
    const wrap = document.getElementById(prefix + 'TableWrap');
    if (!body) return;
    if (!rows.length) {
      body.innerHTML = '';
      if (empty) empty.style.display = 'block';
      if (wrap) wrap.style.display = 'none';
      if (emptyMsg) emptyMsg.textContent = drills[prefix] ? 'Nenhuma linha neste filtro.' : 'Sem diferenças nestes dados.';
      return;
    }
    if (empty) empty.style.display = 'none';
    if (wrap) wrap.style.display = '';
    const fmtNum = typeof fmtPtNum === 'function' ? fmtPtNum : function (n) { return n; };
    body.innerHTML = rows.map(function (r) {
      const diffCls = r.diff > 0 ? 'pos' : r.diff < 0 ? 'neg' : '';
      const cells = cols.map(function (c) {
        if (c === 'depot') return '<td><span class="badge bgray">' + r.depotSheet + '</span></td>';
        if (c === 'cat') return '<td>' + (r.cat || '—') + '</td>';
        if (c === 'sub') return '<td>' + (r.subcat || '—') + '</td>';
        if (c === 'mat') return '<td style="font-family:var(--mono);font-size:11px">' + (r.material || '<span class="badge bwarn">Sem cód. SAP</span>') + '</td>';
        if (c === 'ean') return '<td style="font-family:var(--mono);font-size:11px">' + (r.EAN_norm || '—') + '</td>';
        if (c === 'desc') return '<td class="col-desc">' + (r.desc || '—') + '</td>';
        if (c === 'lote') return '<td style="font-family:var(--mono);font-size:11px">' + (r.lote || '—') + '</td>';
        if (c === 'sap') return '<td class="num">' + fmtNum(r.qt_sap) + '</td>';
        if (c === 'wms') return '<td class="num">' + fmtNum(r.qt_wms) + '</td>';
        if (c === 'fis') return '<td class="num">' + fmtNum(r.qt_fis) + '</td>';
        if (c === 'diff') return '<td class="num ' + diffCls + '">' + iaFmtSignedQty(r.diff) + '</td>';
        if (c === 'valor') return '<td class="num ' + diffCls + '">' + (!(r.preco > 0) ? '—' : iaMoney(r.valor)) + '</td>';
        return '<td></td>';
      }).join('');
      return '<tr>' + cells + '</tr>';
    }).join('');
    const table = document.getElementById(prefix + 'Table');
    if (table && typeof enableTableSort === 'function') enableTableSort(table);
  }

  function iaBuildCatTree(rows) {
    const cats = {};
    rows.forEach(function (r) {
      const c = r.cat || 'Sem categoria';
      const s = r.subcat || '—';
      const sk = iaSkuKey(r);
      if (!cats[c]) cats[c] = Object.assign(iaAggBlank(), { cat: c, subs: {} });
      iaAggAdd(cats[c], r);
      if (!cats[c].subs[s]) cats[c].subs[s] = Object.assign(iaAggBlank(), { subcat: s, skus: {} });
      iaAggAdd(cats[c].subs[s], r);
      if (!cats[c].subs[s].skus[sk]) {
        cats[c].subs[s].skus[sk] = Object.assign(iaAggBlank(), {
          material: r.material || '', EAN_norm: r.EAN_norm || '', desc: r.desc || '', label: iaSkuLabel(r)
        });
      }
      iaAggAdd(cats[c].subs[s].skus[sk], r);
    });
    return Object.values(cats).sort(function (a, b) { return Math.abs(b.valor) - Math.abs(a.valor); });
  }

  function iaBuildDepTree(rows) {
    const deps = {};
    rows.forEach(function (r) {
      const d = r.depotSheet || r.depot || '—';
      const c = r.cat || 'Sem categoria';
      const s = r.subcat || '—';
      const sk = iaSkuKey(r);
      if (!deps[d]) deps[d] = Object.assign(iaAggBlank(), { depot: d, cats: {} });
      iaAggAdd(deps[d], r);
      if (!deps[d].cats[c]) deps[d].cats[c] = Object.assign(iaAggBlank(), { cat: c, subs: {} });
      iaAggAdd(deps[d].cats[c], r);
      if (!deps[d].cats[c].subs[s]) deps[d].cats[c].subs[s] = Object.assign(iaAggBlank(), { subcat: s, skus: {} });
      iaAggAdd(deps[d].cats[c].subs[s], r);
      if (!deps[d].cats[c].subs[s].skus[sk]) {
        deps[d].cats[c].subs[s].skus[sk] = Object.assign(iaAggBlank(), {
          material: r.material || '', EAN_norm: r.EAN_norm || '', desc: r.desc || '', label: iaSkuLabel(r)
        });
      }
      iaAggAdd(deps[d].cats[c].subs[s].skus[sk], r);
    });
    return Object.values(deps).sort(function (a, b) { return Math.abs(b.valor) - Math.abs(a.valor); });
  }

  function iaToggleBtn(open, onclick) {
    return '<button type="button" class="ia-tree-tog" onclick="' + onclick + '">' + (open ? '▼' : '▶') + '</button>';
  }

  function iaTotalRow(label, qty, valor, mode) {
    return '<tr class="ia-tree-total">' +
      '<td><strong>' + label + '</strong></td>' +
      '<td class="num"><strong>' + iaDiffCell(qty, mode, 'qty') + '</strong></td>' +
      '<td class="num"><strong>' + iaDiffCell(valor, mode, 'val') + '</strong></td>' +
      '</tr>';
  }

  function iaRenderCatTree(prefix, rows, mode) {
    const wrap = document.getElementById(prefix + 'SumWrap');
    const body = document.getElementById(prefix + 'SumBody');
    const head = document.getElementById(prefix + 'SumHead');
    if (!body || !wrap) return;
    const tree = iaBuildCatTree(rows);
    if (!tree.length) {
      body.innerHTML = '';
      wrap.style.display = 'none';
      return;
    }
    wrap.style.display = '';
    const st = iaTree(prefix);
    if (head) {
      head.innerHTML = '<tr><th>Categoria / Subcategoria / SKU</th>' +
        iaThVar(mode, 'Var QTD') +
        iaThVar(mode, 'Var valor') +
        '</tr>';
    }
    const html = [];
    const tot = { qty: 0, valor: 0 };
    tree.forEach(function (c) {
      tot.qty += c.qty;
      tot.valor += c.valor;
    });
    tree.forEach(function (c) {
      const openC = !!st.cat[c.cat];
      html.push('<tr class="ia-tree-cat">' +
        '<td>' + iaToggleBtn(openC, 'iaTreeToggle(\'' + prefix + '\',\'cat\',\'' + encodeURIComponent(c.cat) + '\')') +
        ' <button type="button" class="ia-tree-lbl" onclick="iaTreeToggle(\'' + prefix + '\',\'cat\',\'' + encodeURIComponent(c.cat) + '\')">' + (c.cat || '—') + '</button></td>' +
        '<td class="num">' + iaDiffCell(c.qty, mode, 'qty') + '</td>' +
        '<td class="num">' + iaDiffCell(c.valor, mode, 'val') + '</td>' +
        '</tr>');
      if (!openC) return;
      Object.values(c.subs).sort(function (a, b) { return Math.abs(b.valor) - Math.abs(a.valor); }).forEach(function (s) {
        const subKey = c.cat + '|' + s.subcat;
        const openS = !!st.sub[subKey];
        html.push('<tr class="ia-tree-sub">' +
          '<td style="padding-left:28px">' + iaToggleBtn(openS, 'iaTreeToggle(\'' + prefix + '\',\'sub\',\'' + encodeURIComponent(subKey) + '\')') +
          ' <button type="button" class="ia-tree-lbl" onclick="iaTreeToggle(\'' + prefix + '\',\'sub\',\'' + encodeURIComponent(subKey) + '\')">' + (s.subcat || '—') + '</button></td>' +
          '<td class="num">' + iaDiffCell(s.qty, mode, 'qty') + '</td>' +
          '<td class="num">' + iaDiffCell(s.valor, mode, 'val') + '</td>' +
          '</tr>');
        if (!openS) return;
        Object.values(s.skus).sort(function (a, b) { return Math.abs(b.valor) - Math.abs(a.valor); }).forEach(function (sku) {
          html.push('<tr class="ia-tree-sku">' +
            '<td style="padding-left:52px;font-family:var(--mono);font-size:11px">' + sku.label + '</td>' +
            '<td class="num">' + iaDiffCell(sku.qty, mode, 'qty') + '</td>' +
            '<td class="num">' + iaDiffCell(sku.valor, mode, 'val') + '</td>' +
            '</tr>');
        });
      });
    });
    html.push(iaTotalRow('Total', tot.qty, tot.valor, mode));
    body.innerHTML = html.join('');
  }

  function iaRenderDepTree(prefix, rows, mode) {
    const wrap = document.getElementById(prefix + 'DepWrap');
    const body = document.getElementById(prefix + 'DepBody');
    const head = document.getElementById(prefix + 'DepHead');
    if (!body || !wrap) return;
    const tree = iaBuildDepTree(rows);
    if (!tree.length) {
      body.innerHTML = '';
      wrap.style.display = 'none';
      return;
    }
    wrap.style.display = '';
    const st = iaTree(prefix);
    if (head) {
      head.innerHTML = '<tr><th>Depósito / Categoria / Subcategoria / SKU</th>' +
        iaThVar(mode, 'Var QTD') +
        iaThVar(mode, 'Var valor') +
        '</tr>';
    }
    const html = [];
    const tot = { qty: 0, valor: 0 };
    tree.forEach(function (d) {
      tot.qty += d.qty;
      tot.valor += d.valor;
    });
    tree.forEach(function (d) {
      const openD = !!st.dep[d.depot];
      html.push('<tr class="ia-tree-cat">' +
        '<td>' + iaToggleBtn(openD, 'iaTreeToggle(\'' + prefix + '\',\'dep\',\'' + encodeURIComponent(d.depot) + '\')') +
        ' <button type="button" class="ia-tree-lbl" onclick="iaTreeToggle(\'' + prefix + '\',\'dep\',\'' + encodeURIComponent(d.depot) + '\')">' + d.depot + '</button></td>' +
        '<td class="num">' + iaDiffCell(d.qty, mode, 'qty') + '</td>' +
        '<td class="num">' + iaDiffCell(d.valor, mode, 'val') + '</td>' +
        '</tr>');
      if (!openD) return;
      Object.values(d.cats).sort(function (a, b) { return Math.abs(b.valor) - Math.abs(a.valor); }).forEach(function (c) {
        const ck = d.depot + '|' + c.cat;
        const openC = !!st.depCat[ck];
        html.push('<tr class="ia-tree-sub">' +
          '<td style="padding-left:28px">' + iaToggleBtn(openC, 'iaTreeToggle(\'' + prefix + '\',\'depCat\',\'' + encodeURIComponent(ck) + '\')') +
          ' <button type="button" class="ia-tree-lbl" onclick="iaTreeToggle(\'' + prefix + '\',\'depCat\',\'' + encodeURIComponent(ck) + '\')">' + (c.cat || '—') + '</button></td>' +
          '<td class="num">' + iaDiffCell(c.qty, mode, 'qty') + '</td>' +
          '<td class="num">' + iaDiffCell(c.valor, mode, 'val') + '</td>' +
          '</tr>');
        if (!openC) return;
        Object.values(c.subs).sort(function (a, b) { return Math.abs(b.valor) - Math.abs(a.valor); }).forEach(function (s) {
          const sk = ck + '|' + s.subcat;
          const openS = !!st.depSub[sk];
          html.push('<tr class="ia-tree-sub">' +
            '<td style="padding-left:48px">' + iaToggleBtn(openS, 'iaTreeToggle(\'' + prefix + '\',\'depSub\',\'' + encodeURIComponent(sk) + '\')') +
            ' <button type="button" class="ia-tree-lbl" onclick="iaTreeToggle(\'' + prefix + '\',\'depSub\',\'' + encodeURIComponent(sk) + '\')">' + (s.subcat || '—') + '</button></td>' +
            '<td class="num">' + iaDiffCell(s.qty, mode, 'qty') + '</td>' +
            '<td class="num">' + iaDiffCell(s.valor, mode, 'val') + '</td>' +
            '</tr>');
          if (!openS) return;
          Object.values(s.skus).sort(function (a, b) { return Math.abs(b.valor) - Math.abs(a.valor); }).forEach(function (sku) {
            html.push('<tr class="ia-tree-sku">' +
              '<td style="padding-left:72px;font-family:var(--mono);font-size:11px">' + sku.label + '</td>' +
              '<td class="num">' + iaDiffCell(sku.qty, mode, 'qty') + '</td>' +
              '<td class="num">' + iaDiffCell(sku.valor, mode, 'val') + '</td>' +
              '</tr>');
          });
        });
      });
    });
    html.push(iaTotalRow('Total', tot.qty, tot.valor, mode));
    body.innerHTML = html.join('');
  }

  function iaRenderTop20(prefix, rows, mode) {
    const wrap = document.getElementById(prefix + 'TopWrap');
    const body = document.getElementById(prefix + 'TopBody');
    if (!body || !wrap) return;
    // Aggregate globally by EAN across depots first, then take top 20 of net diffs
    const by = {};
    rows.forEach(function (r) {
      const k = (r.EAN_norm || r.material || '—');
      if (!by[k]) {
        by[k] = {
          material: r.material || '', EAN_norm: r.EAN_norm || '', desc: r.desc || '',
          qt_sap: 0, qt_wms: 0, qt_fis: 0, valor: 0, preco: 0
        };
      }
      by[k].qt_sap += Number(r.qt_sap) || 0;
      by[k].qt_wms += Number(r.qt_wms) || 0;
      by[k].qt_fis += Number(r.qt_fis) || 0;
      if (r.preco > 0 && !(by[k].preco > 0)) by[k].preco = r.preco;
      if (r.material && !by[k].material) by[k].material = r.material;
      if (r.desc && !by[k].desc) by[k].desc = r.desc;
    });
    const list = Object.values(by).map(function (g) {
      let diff;
      if (mode === 'wmsfis') diff = g.qt_wms - g.qt_fis;
      else if (mode === 'sapwms') diff = g.qt_wms - g.qt_sap;
      else diff = g.qt_fis - g.qt_sap;
      g.diff = diff;
      g.valor = diff * (g.preco || 0);
      return g;
    }).filter(function (g) { return Math.abs(g.diff) > 0.0005; })
      .sort(function (a, b) { return Math.abs(b.valor) - Math.abs(a.valor) || Math.abs(b.diff) - Math.abs(a.diff); })
      .slice(0, 20);
    if (!list.length) {
      body.innerHTML = '';
      wrap.style.display = 'none';
      return;
    }
    wrap.style.display = '';
    let tQty = 0, tVal = 0;
    list.forEach(function (g) { tQty += g.diff; tVal += g.valor; });
    body.innerHTML = list.map(function (g, i) {
      return '<tr>' +
        '<td class="num">' + (i + 1) + '</td>' +
        '<td style="font-family:var(--mono);font-size:11px">' + (g.material || '<span class="badge bwarn">Sem cód. SAP</span>') + '</td>' +
        '<td style="font-family:var(--mono);font-size:11px">' + (g.EAN_norm || '—') + '</td>' +
        '<td class="col-desc">' + (g.desc || '—') + '</td>' +
        '<td class="num">' + iaDiffCell(g.diff, mode, 'qty') + '</td>' +
        '<td class="num">' + iaDiffCell(g.valor, mode, 'val') + '</td>' +
        '</tr>';
    }).join('') +
      '<tr class="ia-tree-total"><td></td><td colspan="3"><strong>Total Top 20</strong></td>' +
      '<td class="num"><strong>' + iaDiffCell(tQty, mode, 'qty') + '</strong></td>' +
      '<td class="num"><strong>' + iaDiffCell(tVal, mode, 'val') + '</strong></td></tr>';
  }

  function iaRenderSummary(prefix, rows, mode) {
    iaRenderCatTree(prefix, rows, mode);
    iaRenderDepTree(prefix, rows, mode);
    iaRenderTop20(prefix, rows, mode);
  }

  function iaKpis(prefix, rows, mode) {
    const el = document.getElementById(prefix + 'Kpis');
    if (!el) return;
    const units = rows.reduce(function (s, r) { return s + r.diff; }, 0);
    const valor = rows.reduce(function (s, r) { return s + (r.preco > 0 ? (r.valor || 0) : 0); }, 0);
    const sides = iaSides(mode);
    let third = '';
    if (mode === 'sapfis') {
      const net = rows.reduce(function (s, r) { return s + (r.preco > 0 ? (r.valor || 0) : 0); }, 0);
      const faltas = rows.reduce(function (s, r) {
        return s + (r.diff < 0 && r.preco > 0 ? Math.abs(r.valor || 0) : 0);
      }, 0);
      const debito = net < -0.0005 ? Math.abs(net) : 0;
      let debitHint;
      if (debito > 0) debitHint = 'líquido físico &lt; SAP × preço';
      else if (faltas > 0.0005) debitHint = 'físico ≥ SAP no total — sem débito (faltas pontuais ' + iaMoneyPlain(faltas) + ')';
      else debitHint = 'físico ≥ SAP no total — sem débito';
      third = '<div class="kpi"><div class="kl">A debitar à Unilog</div><div class="kv r">' + (debito > 0.0005 ? iaMoneyPlain(debito) : '—') + '</div><div class="ks">' + debitHint + '</div></div>';
    }
    const notes = [];
    if (IA.fiDropped) notes.push(iaN(IA.fiDropped, 'linha FI ignorada', 'linhas FI ignoradas') + ' no pós-inventário');
    if (IA.exclDropped) notes.push(iaN(IA.exclDropped, 'linha equip./CX papelão fora', 'linhas equip./CX papelão fora'));
    const sideNote = notes.length ? ' · ' + notes.join(' · ') : '';
    el.innerHTML =
      '<div class="kpi"><div class="kl">Var QTD · ' + sides.short + '</div><div class="kv">' + iaFmtSignedQty(units) + '</div><div class="ks">' + iaDiffHintQty(units, mode) + sideNote + '</div></div>' +
      '<div class="kpi"><div class="kl">Var valor · ' + sides.short + '</div><div class="kv">' + iaMoney(valor) + '</div><div class="ks">' + iaDiffHintVal(valor, mode) + '</div></div>' +
      third;
  }

  const VIEW = {
    ia: { mode: 'acerto', cols: ['depot', 'cat', 'sub', 'mat', 'ean', 'desc', 'sap', 'fis', 'diff', 'valor'] },
    irsf: { mode: 'sapfis', cols: ['depot', 'cat', 'sub', 'mat', 'ean', 'desc', 'sap', 'fis', 'diff', 'valor'] },
    irwf: { mode: 'wmsfis', cols: ['depot', 'cat', 'sub', 'mat', 'ean', 'desc', 'wms', 'fis', 'diff', 'valor'] },
    irsw: { mode: 'sapwms', cols: ['depot', 'cat', 'sub', 'mat', 'ean', 'desc', 'sap', 'wms', 'diff', 'valor'] },
    irv: { mode: 'validar', cols: ['depot', 'cat', 'sub', 'mat', 'ean', 'desc', 'sap', 'fis', 'diff', 'valor'] }
  };

  function iaRender(prefix) {
    const cfg = VIEW[prefix];
    if (!cfg) return;
    const qb = document.getElementById(prefix + 'QbNote');
    const main = document.getElementById(prefix + 'Main');
    if (typeof company !== 'undefined' && company !== 'DFB') {
      if (qb) qb.style.display = 'block';
      if (main) main.style.display = 'none';
      return;
    }
    if (qb) qb.style.display = 'none';
    if (main) main.style.display = '';
    if (!iaNeed(cfg.mode)) {
      iaKpis(prefix, [], cfg.mode);
      iaRenderSummary(prefix, [], cfg.mode);
      const body = document.getElementById(prefix + 'Body');
      if (body) body.innerHTML = '';
      const empty = document.getElementById(prefix + 'Empty');
      const wrap = document.getElementById(prefix + 'TableWrap');
      const msg = document.getElementById(prefix + 'EmptyMsg');
      if (empty) empty.style.display = 'block';
      if (wrap) wrap.style.display = 'none';
      if (msg) msg.textContent = iaMissingMsg(cfg.mode);
      return;
    }
    const all = iaAggregateBySku(iaJoin(cfg.mode));
    const rows = iaFilter(all, prefix);
    const banner = document.getElementById(prefix + 'FilterBanner');
    if (banner) banner.style.display = 'none';
    iaPaintDataWarn(prefix);
    iaKpis(prefix, rows, cfg.mode);
    iaRenderSummary(prefix, rows, cfg.mode);
    iaRenderTable(prefix, rows, cfg.cols);
    if (prefix === 'ia') {
      const sub = document.getElementById('iaDepotCounts');
      if (sub) {
        const bits = INVENTARIO_ACERTO_DEPOTS.map(function (dk) {
          return INVENTARIO_ACERTO_SHEETS[dk] + ': ' + rows.filter(function (r) { return r.depot === dk; }).length;
        });
        if (IA.fiDropped) bits.push(iaN(IA.fiDropped, 'linha FI fora', 'linhas FI fora'));
        if (IA.exclDropped) bits.push(iaN(IA.exclDropped, 'linha equip./CX fora', 'linhas equip./CX fora'));
        sub.textContent = bits.join(' · ');
      }
    }
    if (prefix === 'irv') {
      const note = document.getElementById('irvZero');
      if (note) note.style.display = rows.length ? 'none' : 'block';
    }
  }

  function iaExportAcerto(prefix, fileStem, justify) {
    const cfg = VIEW[prefix];
    if (typeof company !== 'undefined' && company !== 'DFB') {
      toast('Doc. de acerto disponível apenas para DFB', 'error');
      return;
    }
    if (typeof maExportPatchedXlsx !== 'function') {
      toast('Módulo do Excel de acerto ainda a carregar', 'error');
      return;
    }
    if (!iaNeed(cfg.mode)) {
      toast(iaMissingMsg(cfg.mode), 'info');
      return;
    }
    const rows = iaFilter(iaJoin(cfg.mode), prefix).filter(function (r) { return r.material && !r._semMaterial; });
    const skipped = iaFilter(iaJoin(cfg.mode), prefix).filter(function (r) { return r._semMaterial; }).length;
    if (!rows.length) {
      toast(skipped ? 'Nada exportável: ' + skipped + ' linhas sem código SAP' : 'Sem diferenças para o Excel', 'info');
      return;
    }
    const exportRows = rows.map(function (r) {
      const adj = Number(r.diff) || 0;
      return {
        depot: r.depot,
        depotSheet: r.depotSheet,
        material: r.material,
        EAN_norm: r.EAN_norm,
        desc: r.desc || '',
        lote: r.lote || '',
        umb: r.umb || 'UN',
        preco: Number(r.preco) || 0,
        qt_uni: Number(r.qt_fis) || 0,
        qt_sap: Number(r.qt_sap) || 0,
        qt_sap_after: (Number(r.qt_sap) || 0) + adj,
        adj: adj,
        subir: adj > 0 ? adj : 0,
        descer: adj < 0 ? -adj : 0,
        justificacao: justify
      };
    });
    const d = new Date();
    const name = fileStem + '_' + d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0') + '.xlsx';
    return maExportPatchedXlsx(exportRows, name, { inventarioHeader: true }).then(function (result) {
      let msg = 'Exportado: ' + result.written + ' linhas';
      const sel = (typeof msGet === 'function' && (msGet(prefix + 'Cat').size || msGet(prefix + 'Sub').size)) || drills[prefix];
      if (sel) msg += ' (filtrado)';
      if (skipped) msg += ' · ' + skipped + ' sem cód. SAP omitidas';
      toast(msg, 'success');
    }).catch(function (e) {
      toast('Erro ao exportar: ' + (e.message || e), 'error');
    });
  }

  function iaExportReport(prefix) {
    const cfg = VIEW[prefix];
    if (!iaNeed(cfg.mode)) { toast(iaMissingMsg(cfg.mode), 'info'); return; }
    const rows = iaFilter(iaAggregateBySku(iaJoin(cfg.mode)), prefix);
    if (!rows.length) { toast('O filtro não deixou linhas.', 'info'); return; }
    const labels = { sap: 'SAP', wms: 'WMS', fis: 'Físico' };
    const data = rows.map(function (r) {
      const o = {
        'Depósito': r.depotSheet,
        'Categoria': r.cat,
        'Subcategoria': r.subcat,
        'Material': r.material,
        'EAN': r.EAN_norm,
        'Descrição': r.desc
      };
      cfg.cols.forEach(function (c) {
        if (c === 'sap') o[labels.sap] = r.qt_sap;
        if (c === 'wms') o[labels.wms] = r.qt_wms;
        if (c === 'fis') o[labels.fis] = r.qt_fis;
        if (c === 'diff') o['Diferença'] = r.diff;
        if (c === 'valor') o['Valor'] = r.preco > 0 ? r.valor : null;
      });
      return o;
    });
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(data), 'Comparação');
    const fname = 'Inventario_' + prefix + '_' + new Date().toISOString().slice(0, 10) + '.xlsx';
    if (typeof downloadWorkbook === 'function') downloadWorkbook(wb, fname);
    else XLSX.writeFile(wb, fname);
    toast('Exportado: ' + rows.length + ' (filtrado)', 'success');
  }

  function iaIngest(kind, buf, name) {
    if (kind === 'sap') {
          IA.sap = iaNormSap(iaSheetRows(buf));
          IA.names.sap = name;
          iaSave(IA_SLOTS.sap, name, buf);
          if (IA.sap.length < 50) {
            toast('SAP início: só ' + IA.sap.length + ' linhas — parece extract parcial. Sem stock SAP o físico fica todo «Sem cód. SAP». Carrega o extract completo.', 'error');
          } else {
            toast('SAP início: ' + IA.sap.length + ' linhas nos 5 depósitos', 'success');
          }
        } else if (kind === 'wms') {
          const parsed = iaParseWmsInicio(buf);
          IA.wms = parsed.rows;
          IA.wmsFmt = parsed.label || parsed.fmt || '';
          IA.names.wms = name;
          iaSave(IA_SLOTS.wms, name, buf);
          toast('WMS início: ' + IA.wms.length + ' linhas · ' + IA.wmsFmt + ' (FI fora)', 'success');
        } else if (kind === 'pos') {
          const z = iaNormZion(iaZionRows(buf));
          IA.fiDropped = z._fiDropped || 0;
          IA.fis = z;
          IA.names.pos = name;
          iaSave(IA_SLOTS.pos, name, buf);
          toast('Pós-inventário: ' + IA.fis.length + ' linhas físicas · ' + IA.fiDropped + ' FI ignoradas', 'success');
        } else if (kind === 'depois') {
          IA.sapDepois = iaNormSap(iaSheetRows(buf));
          IA.names.depois = name;
          iaSave(IA_SLOTS.depois, name, buf);
          toast('SAP depois do lançamento: ' + IA.sapDepois.length + ' linhas. Os resumos do inventário não foram alterados.', 'success');
          iaRender('irv');
        }
        iaPaintNames();
        if (kind !== 'depois') {
          iaRender('ia');
          iaRender('irsf');
          iaRender('irwf');
          iaRender('irsw');
        }
  }

  function iaReadFile(inp, kind) {
    const f = inp && inp.files && inp.files[0];
    if (!f) return;
    const reader = new FileReader();
    reader.onload = function (e) {
      try { iaIngest(kind, e.target.result, f.name); }
      catch (err) { toast(String(err && err.message || err), 'error'); }
    };
    reader.readAsArrayBuffer(f);
  }

  function iaSave(slot, name, buf) {
    if (typeof upsertExcelBinary !== 'function') return;
    upsertExcelBinary(slot, name, buf).catch(function (e) {
      console.warn('[inv] gravar', slot, e);
    });
  }

  function iaDepotBreakdown(list) {
    const counts = {};
    (list || []).forEach(function (r) {
      const ds = INVENTARIO_ACERTO_SHEETS[r.depot] || r.depot;
      counts[ds] = (counts[ds] || 0) + 1;
    });
    return INVENTARIO_ACERTO_DEPOTS.map(function (dk) {
      const ds = INVENTARIO_ACERTO_SHEETS[dk];
      return counts[ds] ? ds + ':' + counts[ds] : null;
    }).filter(Boolean).join(' · ');
  }

  function iaSapLooksThin() {
    return IA.sap.length > 0 && IA.sap.length < 50;
  }

  function iaPaintNames() {
    function setFn(id, name, n, extra) {
      const el = document.getElementById(id);
      if (!el) return;
      if (!name) { el.textContent = ''; return; }
      el.innerHTML = '✓ ' + name + ' <span style="color:var(--muted)">(' + n + ' linhas' + (extra ? ' · ' + extra : '') + ')</span>';
    }
    setFn('ivdSapFn', IA.names.sap, IA.sap.length, iaDepotBreakdown(IA.sap));
    setFn('ivdWmsFn', IA.names.wms, IA.wms.length, [IA.wmsFmt, iaDepotBreakdown(IA.wms)].filter(Boolean).join(' · '));
    setFn('ivdPosFn', IA.names.pos, IA.fis.length, iaDepotBreakdown(IA.fis));
    setFn('irvSapFn', IA.names.depois, IA.sapDepois.length, iaDepotBreakdown(IA.sapDepois));
    const fi = document.getElementById('ivdFiNote');
    if (fi) {
      const bits = [];
      if (IA.names.pos) bits.push(iaN(IA.fiDropped, 'linha classe FI ficou', 'linhas classe FI ficaram') + ' de fora do físico.');
      if (iaSapLooksThin()) {
        bits.push('⚠ SAP início tem só ' + IA.sap.length + ' linhas (' + (iaDepotBreakdown(IA.sap) || 'sem depósitos') + '). Isto não é o stock completo — SAP vs WMS / Acerto vão sair distorcidos. Carrega o extract SAP de todos os depósitos.');
      }
      fi.innerHTML = bits.join('<br>');
      fi.style.color = iaSapLooksThin() ? 'var(--red)' : 'var(--muted)';
    }
  }

  function iaPaintDataWarn(prefix) {
    const el = document.getElementById(prefix + 'DataWarn');
    if (!el) return;
    if (iaSapLooksThin() && (IA.wms.length > 100 || IA.fis.length > 100)) {
      el.style.display = 'block';
      el.innerHTML = '⚠ O <strong>SAP início</strong> carregado tem só <strong>' + IA.sap.length + ' linhas</strong> (' +
        (iaDepotBreakdown(IA.sap) || '—') + '). O WMS/físico têm milhares — esta diferença enorme é artificial. ' +
        'Vai a <strong>Dados inventário</strong> e carrega o extract SAP completo (0011, 0008, 0099, 0022, 0044).';
    } else {
      el.style.display = 'none';
      el.innerHTML = '';
    }
  }

  function iaClearMemory() {
    IA.sap = [];
    IA.wms = [];
    IA.fis = [];
    IA.sapDepois = [];
    IA.names = { sap: '', wms: '', pos: '', depois: '' };
    IA.wmsFmt = '';
    IA.fiDropped = 0;
    IA.exclDropped = 0;
    IA.loaded = false;
    iaPaintNames();
  }

  async function iaLoadSaved() {
    if (IA.loaded || typeof fetchExcelFiles !== 'function' || typeof base64ToArrayBuffer !== 'function') return;
    IA.loaded = true;
    try {
      const map = await fetchExcelFiles([IA_SLOTS.sap, IA_SLOTS.wms, IA_SLOTS.pos, IA_SLOTS.depois]);
      function take(slot, apply) {
        const rec = map[slot];
        if (!rec || !rec.file_data) return;
        const buf = base64ToArrayBuffer(rec.file_data);
        apply(buf, rec.file_name || '');
      }
      take(IA_SLOTS.sap, function (buf, name) { IA.sap = iaNormSap(iaSheetRows(buf)); IA.names.sap = name; });
      take(IA_SLOTS.wms, function (buf, name) {
        const parsed = iaParseWmsInicio(buf);
        IA.wms = parsed.rows;
        IA.wmsFmt = parsed.label || parsed.fmt || '';
        IA.names.wms = name;
      });
      take(IA_SLOTS.pos, function (buf, name) {
        const z = iaNormZion(iaZionRows(buf));
        IA.fiDropped = z._fiDropped || 0;
        IA.fis = z;
        IA.names.pos = name;
      });
      take(IA_SLOTS.depois, function (buf, name) { IA.sapDepois = iaNormSap(iaSheetRows(buf)); IA.names.depois = name; });
      iaPaintNames();
    } catch (e) {
      console.warn('[inv] carregar guardado', e);
      IA.loaded = false;
    }
  }

  function iaShowDfb(ids) {
    const show = typeof company !== 'undefined' && company === 'DFB';
    ids.forEach(function (id) {
      const it = document.getElementById(id);
      if (it) it.style.display = show ? '' : 'none';
    });
  }

  function iaMount() {
    const specs = [
      { id: 'recon-invsapfis', prefix: 'irsf', title: 'SAP vs Físico', blurb: 'O débito à Unilog só existe se o líquido físico − SAP for negativo (faltou stock no total). Se o inventário fecha a mais no físico, não há débito — mesmo com faltas pontuais noutros SKUs. Equip. profissional e CX papelão ficam de fora.', excel: 'exportInventarioReportXlsx(\'irsf\')', extra: '' },
      { id: 'recon-invwmsfis', prefix: 'irwf', title: 'WMS vs Físico', blurb: 'Comparação do que o WMS início tinha vs o físico (pós-inventário). Isto é o que a Unilog reconhece — não é a base do débito. O valor a debitar está em SAP vs Físico. Equip. profissional e CX papelão ficam de fora.', excel: 'exportInventarioReportXlsx(\'irwf\')', extra: '' },
      { id: 'recon-invsapwms', prefix: 'irsw', title: 'SAP vs WMS', blurb: 'Diferença entre o SAP início e o WMS início. Classe FI, equip. profissional e CX papelão ficam de fora (não estão no SAP de stock).', excel: 'exportInventarioReportXlsx(\'irsw\')', extra: '' },
      { id: 'recon-invvalidar', prefix: 'irv', title: 'Validar acertos', blurb: 'Sobe o extract SAP de depois do lançamento. Esta vista não altera os resumos nem os três relatórios. Equip. profissional e CX papelão ficam de fora. Enquanto não ficar igual ao físico, gera um Excel só com o que falta.', excel: 'exportInventarioValidacaoXlsx()', extra: '' }
    ];
    specs.forEach(function (s) {
      const host = document.getElementById(s.id);
      if (!host || host.dataset.mounted) return;
      host.dataset.mounted = '1';
      const upload = s.prefix === 'irv'
        ? '<div class="uz" style="margin-bottom:12px" onclick="document.getElementById(\'irvSapFile\').click()"><div style="font-weight:600">SAP depois do lançamento</div><div id="irvSapFn" style="font-family:var(--mono);font-size:11px;color:var(--green);margin-top:6px"></div><input type="file" id="irvSapFile" accept=".xlsx,.xls" style="display:none" onchange="iaLoadFile(this,\'depois\')"></div><p id="irvZero" style="display:none;color:var(--green);font-weight:600">Ficou igual ao físico.</p>'
        : '';
      host.innerHTML =
        '<div id="' + s.prefix + 'QbNote" class="banner" style="display:none">Disponível apenas para DFB.</div>' +
        '<div id="' + s.prefix + 'Main" class="card">' +
        '<div class="ch"><div class="ct">' + s.title + '</div>' +
        '<button class="btn bp bs" type="button" onclick="' + s.excel + '">⬇ Excel</button></div>' +
        '<p style="font-size:12px;color:var(--text2);margin-bottom:12px;line-height:1.55">' + s.blurb + '</p>' +
        upload +
        '<div id="' + s.prefix + 'DataWarn" class="banner" style="display:none;margin-bottom:12px"></div>' +
        '<div class="tb"><input class="inp is" id="' + s.prefix + 'Srch" placeholder="Material, EAN, descrição ou categoria…" oninput="iaRender(\'' + s.prefix + '\')">' +
        '<div class="ms-wrap" id="ms-' + s.prefix + 'Cat" data-placeholder="Categorias" data-onchange="renderInv_' + s.prefix + '"><div class="ms-btn" onclick="msTogOpen(\'' + s.prefix + 'Cat\')"><span class="ms-btn-lbl">Todas as categorias</span><span class="ms-btn-arr">▼</span></div><div class="ms-drop" style="display:none"><div class="ms-search"><input placeholder="Pesquisar…" oninput="msRenderSearch(\'' + s.prefix + 'Cat\',this.value)"></div><div class="ms-actions"><button type="button" onclick="msSelAll(\'' + s.prefix + 'Cat\')">Todas</button><button type="button" onclick="msClrAll(\'' + s.prefix + 'Cat\')">Limpar</button></div><div class="ms-list"></div></div></div>' +
        '<div class="ms-wrap" id="ms-' + s.prefix + 'Sub" data-placeholder="Subcategorias" data-onchange="renderInv_' + s.prefix + '"><div class="ms-btn" onclick="msTogOpen(\'' + s.prefix + 'Sub\')"><span class="ms-btn-lbl">Todas as subcategorias</span><span class="ms-btn-arr">▼</span></div><div class="ms-drop" style="display:none"><div class="ms-search"><input placeholder="Pesquisar…" oninput="msRenderSearch(\'' + s.prefix + 'Sub\',this.value)"></div><div class="ms-actions"><button type="button" onclick="msSelAll(\'' + s.prefix + 'Sub\')">Todas</button><button type="button" onclick="msClrAll(\'' + s.prefix + 'Sub\')">Limpar</button></div><div class="ms-list"></div></div></div></div>' +
        '<div id="' + s.prefix + 'FilterBanner" class="flt-banner" style="display:none">Filtro activo: <strong id="' + s.prefix + 'FilterLbl"></strong> <button type="button" class="btn bg bs" onclick="iaClearDrill(\'' + s.prefix + '\')">Limpar filtro</button></div>' +
        '<div class="kr" id="' + s.prefix + 'Kpis"></div>' +
        '<div class="ia-sum-block" id="' + s.prefix + 'SumWrap" style="display:none">' +
        '<div class="section-title" style="margin:8px 0 6px">Por categoria</div>' +
        '<div class="tw2"><table id="' + s.prefix + 'Sum" class="ia-tree-tbl"><thead id="' + s.prefix + 'SumHead"></thead><tbody id="' + s.prefix + 'SumBody"></tbody></table></div></div>' +
        '<div class="ia-sum-block" id="' + s.prefix + 'DepWrap" style="display:none">' +
        '<div class="section-title" style="margin:14px 0 6px">Por depósito</div>' +
        '<div class="tw2"><table id="' + s.prefix + 'Dep" class="ia-tree-tbl"><thead id="' + s.prefix + 'DepHead"></thead><tbody id="' + s.prefix + 'DepBody"></tbody></table></div></div>' +
        '<div class="ia-sum-block" id="' + s.prefix + 'TopWrap" style="display:none">' +
        '<div class="section-title" style="margin:14px 0 6px">Top 20 artigos — diferença global (todos os depósitos)</div>' +
        '<div class="tw2"><table id="' + s.prefix + 'Top"><thead><tr><th class="num">#</th><th>Material</th><th>EAN</th><th>Descrição</th><th class="num">Var QTD</th><th class="num">Var valor</th></tr></thead><tbody id="' + s.prefix + 'TopBody"></tbody></table></div></div>' +
        '<div class="section-title" style="margin:16px 0 6px">Detalhe</div>' +
        '<div class="tw2" id="' + s.prefix + 'TableWrap" style="display:none"><table id="' + s.prefix + 'Table"><thead><tr>' + iaHead(s.prefix) + '</tr></thead><tbody id="' + s.prefix + 'Body"></tbody></table></div>' +
        '<div id="' + s.prefix + 'Empty" class="empty"><div class="empty-i">📑</div><div id="' + s.prefix + 'EmptyMsg">Carrega os ficheiros em Dados inventário</div></div>' +
        '</div>';
    });
  }
  function iaHead(prefix) {
    const cols = VIEW[prefix].cols;
    const labels = { depot: 'Depósito', cat: 'Categoria', sub: 'Subcategoria', mat: 'Material', ean: 'EAN', desc: 'Descrição', lote: 'Lote', sap: 'SAP', wms: 'WMS', fis: 'Físico', diff: 'Δ qtd', valor: 'Valor' };
    return cols.map(function (c) {
      const num = ['sap', 'wms', 'fis', 'diff', 'valor'].includes(c) ? ' class="num"' : '';
      return '<th' + num + '>' + labels[c] + '</th>';
    }).join('');
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', iaMount);
  else iaMount();

  global.INVENTARIO_ACERTO_JS_VERSION = INVENTARIO_ACERTO_JS_VERSION;
  global.iaLoadFile = iaReadFile;
  global.iaIngest = iaIngest;
  global.iaLoadSaved = iaLoadSaved;
  global.iaRender = iaRender;
  function iaEnsureCadastro() {
    if (typeof loadOccParams !== 'function') return Promise.resolve();
    // Sempre garante o cadastro antes de classificar (categoria/subcategoria só daí)
    if (typeof occParams !== 'undefined' && occParams && occParams.length) return Promise.resolve();
    return loadOccParams().catch(function (e) { console.warn('[inv] cadastro', e); });
  }
  /** Stock da página inicial — só para resolver código SAP por EAN quando o extract do inventário não tem a linha. */
  function iaEnsureSapCodes() {
    if (typeof sapData !== 'undefined' && sapData && sapData.length) {
      if (typeof invalidateSapMaps === 'function') invalidateSapMaps();
      return Promise.resolve();
    }
    if (typeof ensureStockCloudLoaded !== 'function') return Promise.resolve();
    return ensureStockCloudLoaded({ silent: true }).then(function () {
      if (typeof invalidateSapMaps === 'function') invalidateSapMaps();
    }).catch(function (e) { console.warn('[inv] stock códigos SAP', e); });
  }
  function iaPrepareThen(renderFn) {
    return iaEnsureCadastro()
      .then(function () { return iaEnsureSapCodes(); })
      .then(function () { return iaLoadSaved(); })
      .then(renderFn);
  }
  global.renderInventarioAcertoPage = function () {
    iaPrepareThen(function () { iaRender('ia'); });
  };
  global.exportInventarioAcertoXlsx = function () { return iaExportAcerto('ia', 'Inventario_DFB_acerto_inventario', 'acerto inventário'); };
  global.exportInventarioValidacaoXlsx = function () { return iaExportAcerto('irv', 'Inventario_DFB_acerto_em_falta', 'acerto do que ainda falta face ao físico'); };
  global.exportInventarioReportXlsx = iaExportReport;
  global.renderInventarioReport = function (prefix) {
    iaPrepareThen(function () { iaRender(prefix); });
  };
  global.iaTreeToggle = function (prefix, kind, encKey) {
    const key = decodeURIComponent(encKey || '');
    const st = iaTree(prefix);
    const bag = st[kind];
    if (!bag) return;
    if (bag[key]) delete bag[key];
    else bag[key] = true;
    iaRender(prefix);
  };
  global.iaDrill = function (prefix, key) {
    const parts = String(key || '').split('|');
    const cat = decodeURIComponent(parts[0] || '');
    const sub = decodeURIComponent(parts[1] || '');
    const cur = drills[prefix];
    drills[prefix] = cur && cur.cat === cat && (cur.sub || '') === sub ? null : { cat: cat, sub: sub };
    iaRender(prefix);
  };
  global.iaClearDrill = function (prefix) {
    drills[prefix || 'ia'] = null;
    iaRender(prefix || 'ia');
  };
  ['ia', 'irsf', 'irwf', 'irsw', 'irv'].forEach(function (p) {
    global['renderInv_' + p] = function () { iaRender(p); };
  });
  global.syncInventarioAcertoNav = function () {
    iaShowDfb(['it-inv-dados', 'it-inventario-acerto', 'it-inv-sf', 'it-inv-wf', 'it-inv-sw', 'it-inv-val', 'it-acerto-sem-valor']);
    const limpeza = document.getElementById('it-limpeza-deposito');
    if (limpeza) limpeza.style.display = '';
  };
  global.iaStats = function () {
    return { sap: IA.sap.length, wms: IA.wms.length, fis: IA.fis.length, fi: IA.fiDropped, depois: IA.sapDepois.length };
  };
  global.iaClearMemory = iaClearMemory;
  global.renderInventarioAcertoSemFiPage = function () {};
  global.exportInventarioAcertoSemFiXlsx = function () { toast('A classe FI já fica fora do Acerto Inventário.', 'info'); };
})(typeof window !== 'undefined' ? window : globalThis);
