/* Limpeza de Depósito — doc. de inventário com físico = 0 e contabilístico = stock SAP.
   Um Excel por empresa + depósito. O documento sai ao carregar o ficheiro. */
(function (global) {
  'use strict';

  const LD_VERSION = '1.0.0';
  const LD_MAX_PREVIEW = 400;
  const CENTRO_CO = {
    DFSP: { key: 'DFB', label: 'DELTA FOODS BRASIL' },
    DFB: { key: 'DFB', label: 'DELTA FOODS BRASIL' },
    QBSP: { key: 'QB', label: 'QUALITY BRANDS' },
    QB: { key: 'QB', label: 'QUALITY BRANDS' },
  };
  const QTY_COLS = ['Quantidade', 'Qtd', 'Qtde', 'Qtd.', 'Estoque', 'Stock', 'Utilização livre', 'Utilizacao livre', 'Livre', 'Qty'];
  const DESC_COLS = ['Descrição', 'Descricao', 'Texto breve material', 'Texto breve', 'Material Description', 'Descrição do Produto'];
  const UMB_COLS = ['UMB', 'UM', 'Unidade', 'Unid.', 'Unidade básica', 'Unidade basica'];
  const PRECO_COLS = ['Preço', 'Preco', 'Preço Unit.', 'Preço Unitário', 'Preco Unitario', 'Price', 'Valor unitário', 'Valor unitario'];
  const MAT_COLS = ['Material', 'Código', 'Codigo', 'Cód. SAP', 'Cod. SAP'];
  const EMPRESA_COLS = ['Empresa', 'Empresa.', 'Company', 'Nome empresa', 'Nome da empresa'];
  const DEPOT_COLS = ['Depósito', 'Deposito', 'Depósito.', 'Deposito.', 'Dep.'];
  const CENTRO_COLS = ['Centro', 'Centro.', 'Plant', 'Planta'];
  const LOTE_COLS = ['Lote.', 'Lote', 'Lote '];
  const EAN_COLS = ['EAN11', 'EAN', 'EAN11.', 'Código EAN', 'Codigo EAN'];

  let ldGroups = [];
  let ldRows = [];
  let ldFileName = '';
  let ldGroupFilter = null;
  let ldBusy = false;
  let ldWarn = '';

  function ldEsc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }
  function ldNormKey(k) {
    return String(k || '').normalize('NFC').trim().toLowerCase().replace(/\s+/g, ' ');
  }
  function ldPick(row, names) {
    const want = {};
    names.forEach(function (n) { want[ldNormKey(n)] = true; });
    const keys = Object.keys(row);
    for (var i = 0; i < keys.length; i++) {
      if (!want[ldNormKey(keys[i])]) continue;
      const v = row[keys[i]];
      if (v === null || v === undefined || v === '') continue;
      return v;
    }
    return '';
  }
  function ldQty(v) {
    if (typeof nQty === 'function') return nQty(v);
    if (v === null || v === undefined || v === '') return 0;
    const n = parseFloat(String(v).replace(/\s/g, '').replace(',', '.'));
    return isNaN(n) ? 0 : n;
  }
  function ldLote(v) {
    if (typeof nLote === 'function') return nLote(v);
    if (v === null || v === undefined) return '';
    if (typeof v === 'number' && Number.isFinite(v)) return String(Math.trunc(v));
    const s = String(v).trim();
    if (!s || s === '—' || s.toLowerCase() === 'nan') return '';
    if (/^\d+\.0+$/.test(s)) return s.replace(/\.0+$/, '');
    return s;
  }
  function ldEan(v) {
    if (typeof nEAN === 'function') return nEAN(v);
    if (v === null || v === undefined || v === '') return '';
    if (typeof v === 'number' && Number.isFinite(v)) return String(Math.trunc(v));
    return String(v).trim();
  }
  function ldCode(v) {
    if (v === null || v === undefined || v === '') return '';
    if (typeof v === 'number' && Number.isFinite(v)) return String(Math.trunc(v));
    const s = String(v).trim();
    if (/^\d+\.0+$/.test(s)) return s.replace(/\.0+$/, '');
    return s;
  }
  function ldDepotSheet(raw) {
    if (raw === null || raw === undefined || raw === '') return null;
    const key = typeof sapDepotKey === 'function' ? sapDepotKey(raw) : String(raw).trim();
    if (!key) return null;
    const sheet = /^\d+$/.test(key) ? key.padStart(4, '0') : String(key).replace(/[\\/*?:\[\]]/g, '').slice(0, 31);
    if (!sheet) return null;
    return { key: key, sheet: sheet };
  }
  function ldCompany(centroRaw, empresaRaw) {
    const centro = String(centroRaw || '').trim().toUpperCase();
    if (CENTRO_CO[centro]) return { key: CENTRO_CO[centro].key, label: CENTRO_CO[centro].label, centro: centro };
    const emp = String(empresaRaw || '').trim();
    const up = emp.toUpperCase();
    if (up && (up.indexOf('DELTA') >= 0 || up === 'DFB' || up === 'DFSP')) {
      return { key: 'DFB', label: 'DELTA FOODS BRASIL', centro: centro };
    }
    if (up && (up.indexOf('QUALITY') >= 0 || up.indexOf('Q-BRASIL') >= 0 || up.indexOf('QBRASIL') >= 0 || up === 'QB' || up === 'QBSP')) {
      return { key: 'QB', label: 'QUALITY BRANDS', centro: centro };
    }
    if (emp) return { key: up.slice(0, 40), label: emp, centro: centro };
    if (centro) return { key: centro, label: centro, centro: centro };
    return null;
  }
  function ldCellValue(cell, asCode) {
    if (!cell || cell.v == null || cell.v === '') return '';
    if (asCode && cell.w && /^0\d/.test(String(cell.w).trim())) return String(cell.w).trim();
    if (cell.t === 's' || cell.t === 'inlineStr') return String(cell.v).trim();
    return cell.v;
  }
  function ldHeaderHit(cells) {
    const low = cells.map(function (c) { return ldNormKey(c); });
    function has(list) {
      return list.some(function (n) { return low.indexOf(ldNormKey(n)) >= 0; });
    }
    return has(MAT_COLS) && (has(DEPOT_COLS) || has(CENTRO_COLS) || has(EMPRESA_COLS) || has(QTY_COLS));
  }
  function ldRowsFromSheet(ws, sheetName) {
    if (!ws || typeof XLSX === 'undefined') return [];
    const ref = ws['!ref'];
    if (!ref) return [];
    const range = XLSX.utils.decode_range(ref);
    const scanTo = Math.min(range.e.r, range.s.r + 30);
    var headerRow = -1;
    var headers = [];
    for (var r = range.s.r; r <= scanTo; r++) {
      const cells = [];
      for (var c = range.s.c; c <= range.e.c; c++) {
        const cell = ws[XLSX.utils.encode_cell({ r: r, c: c })];
        cells.push(cell && cell.v != null ? String(cell.w || cell.v).trim() : '');
      }
      if (ldHeaderHit(cells)) { headerRow = r; headers = cells; break; }
    }
    if (headerRow < 0) return [];
    const codeCols = {};
    headers.forEach(function (h, i) {
      const k = ldNormKey(h);
      if (MAT_COLS.some(function (n) { return ldNormKey(n) === k; }) || EAN_COLS.some(function (n) { return ldNormKey(n) === k; })) codeCols[i] = true;
    });
    const out = [];
    for (var rr = headerRow + 1; rr <= range.e.r; rr++) {
      const obj = { __sheet: sheetName || '' };
      var any = false;
      for (var cc = range.s.c; cc <= range.e.c; cc++) {
        const h = headers[cc - range.s.c];
        if (!h) continue;
        const cell = ws[XLSX.utils.encode_cell({ r: rr, c: cc })];
        const v = ldCellValue(cell, !!codeCols[cc - range.s.c]);
        if (v !== '' && v != null) any = true;
        obj[h] = v;
      }
      if (any) out.push(obj);
    }
    return out;
  }
  function ldReadWorkbook(buf) {
    const wb = XLSX.read(buf, { type: 'array', cellDates: true });
    var rows = [];
    wb.SheetNames.forEach(function (name) {
      rows = rows.concat(ldRowsFromSheet(wb.Sheets[name], name));
    });
    return rows;
  }
  function ldBuild(rawRows) {
    var fileHasCompany = false;
    for (var hi = 0; hi < rawRows.length; hi++) {
      if (ldCompany(ldPick(rawRows[hi], CENTRO_COLS), ldPick(rawRows[hi], EMPRESA_COLS))) {
        fileHasCompany = true;
        break;
      }
    }
    const agg = {};
    var skipped0 = 0;
    var skippedNoMat = 0;
    var skippedNoDep = 0;
    var skippedNoCo = 0;
    rawRows.forEach(function (r) {
      const material = ldCode(ldPick(r, MAT_COLS));
      if (!material || ldNormKey(material) === 'material' || ldNormKey(material) === 'total') {
        skippedNoMat++;
        return;
      }
      var depot = ldDepotSheet(ldPick(r, DEPOT_COLS));
      if (!depot) depot = ldDepotSheet(r.__sheet);
      if (!depot) { skippedNoDep++; return; }
      var co = ldCompany(ldPick(r, CENTRO_COLS), ldPick(r, EMPRESA_COLS));
      if (!co && !fileHasCompany && typeof company !== 'undefined' && CENTRO_CO[String(company).toUpperCase()]) {
        const ui = CENTRO_CO[String(company).toUpperCase()];
        co = { key: ui.key, label: ui.label, centro: '' };
      }
      if (!co) { skippedNoCo++; return; }
      const qty = ldQty(ldPick(r, QTY_COLS));
      if (!qty) { skipped0++; return; }
      const lote = ldLote(typeof pickSapLoteField === 'function' ? (pickSapLoteField(r) || ldPick(r, LOTE_COLS)) : ldPick(r, LOTE_COLS));
      const ean = ldEan(typeof pickSapEanField === 'function' ? (pickSapEanField(r) || ldPick(r, EAN_COLS)) : ldPick(r, EAN_COLS));
      const desc = String(ldPick(r, DESC_COLS) || '').trim();
      const umb = String(ldPick(r, UMB_COLS) || 'UN').trim() || 'UN';
      const preco = ldQty(ldPick(r, PRECO_COLS));
      const id = co.key + '|' + depot.sheet + '|' + material + '|' + lote;
      if (!agg[id]) {
        agg[id] = {
          companyKey: co.key,
          companyLabel: co.label,
          depotSheet: depot.sheet,
          depotKey: depot.key,
          material: material,
          ean: ean,
          desc: desc,
          lote: lote,
          umb: umb,
          preco: preco > 0 ? preco : 0,
          qty: 0,
        };
      }
      const g = agg[id];
      if (!g.desc && desc) g.desc = desc;
      if (!g.ean && ean) g.ean = ean;
      if (preco > 0 && !(g.preco > 0)) g.preco = preco;
      g.qty += qty;
    });
    const lines = Object.keys(agg).map(function (k) { return agg[k]; }).filter(function (r) {
      return Math.abs(r.qty) > 1e-9;
    });
    lines.forEach(function (r) {
      r.qty = Math.round(r.qty * 1000) / 1000;
      r.fisica = 0;
      r.descer = r.qty > 0 ? r.qty : 0;
      r.subir = r.qty < 0 ? -r.qty : 0;
      r.valor = (r.preco > 0 ? (0 - r.qty) * r.preco : 0);
      r.groupId = r.companyKey + '|' + r.depotSheet;
    });
    const groupsMap = {};
    lines.forEach(function (r) {
      if (!groupsMap[r.groupId]) {
        groupsMap[r.groupId] = {
          id: r.groupId,
          companyKey: r.companyKey,
          companyLabel: r.companyLabel,
          depotSheet: r.depotSheet,
          lines: 0,
          qty: 0,
          valor: 0,
        };
      }
      const g = groupsMap[r.groupId];
      g.lines++;
      g.qty += r.qty;
      g.valor += r.valor;
    });
    const groups = Object.keys(groupsMap).map(function (k) { return groupsMap[k]; }).sort(function (a, b) {
      const c = String(a.companyKey).localeCompare(String(b.companyKey));
      if (c) return c;
      return String(a.depotSheet).localeCompare(String(b.depotSheet), undefined, { numeric: true });
    });
    return {
      lines: lines,
      groups: groups,
      skipped0: skipped0,
      skippedNoMat: skippedNoMat,
      skippedNoDep: skippedNoDep,
      skippedNoCo: skippedNoCo,
      usedUiCompany: !fileHasCompany && lines.length > 0,
    };
  }
  function ldToExportRow(r) {
    const qty = Number(r.qty) || 0;
    return {
      material: r.material,
      desc: r.desc || '',
      lote: r.lote || '',
      depotSheet: r.depotSheet,
      umb: r.umb || 'UN',
      preco: Number(r.preco) || 0,
      EAN_norm: r.ean || '',
      qt_uni: 0,
      qt_sap: qty,
      adj: -qty,
      subir: qty < 0 ? -qty : 0,
      descer: qty > 0 ? qty : 0,
      justificacao: 'limpeza de depósito',
    };
  }
  function ldToday() {
    const d = new Date();
    return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
  }
  function ldFileSlug(g) {
    const co = String(g.companyKey || 'EMP').replace(/[^\w\-]+/g, '_').slice(0, 24);
    const dep = String(g.depotSheet || 'DEP').replace(/[^\w\-]+/g, '_').slice(0, 12);
    return 'limpeza_deposito_' + co + '_' + dep + '_' + ldToday() + '.xlsx';
  }
  function ldVisibleRows() {
    var rows = ldRows.slice();
    if (ldGroupFilter) rows = rows.filter(function (r) { return r.groupId === ldGroupFilter; });
    if (typeof sorts !== 'undefined' && sorts.ld && typeof applySort === 'function') applySort('ld', rows);
    else rows.sort(function (a, b) {
      const d = String(a.depotSheet).localeCompare(String(b.depotSheet), undefined, { numeric: true });
      if (d) return d;
      const m = String(a.material).localeCompare(String(b.material), undefined, { numeric: true });
      if (m) return m;
      return String(a.lote).localeCompare(String(b.lote));
    });
    return rows;
  }
  function ldRender() {
    const kpis = document.getElementById('ldKpis');
    const groupsEl = document.getElementById('ldGroups');
    const banner = document.getElementById('ldFilterBanner');
    const bannerLbl = document.getElementById('ldFilterLbl');
    const body = document.getElementById('ldBody');
    const empty = document.getElementById('ldEmpty');
    const emptyMsg = document.getElementById('ldEmptyMsg');
    const wrap = document.getElementById('ldTableWrap');
    const note = document.getElementById('ldPreviewNote');
    const warn = document.getElementById('ldWarn');
    if (warn) warn.textContent = ldWarn || '';
    if (!ldRows.length) {
      if (kpis) kpis.innerHTML = '';
      if (groupsEl) groupsEl.innerHTML = '';
      if (banner) banner.style.display = 'none';
      if (body) body.innerHTML = '';
      if (wrap) wrap.style.display = 'none';
      if (empty) empty.style.display = 'block';
      if (emptyMsg) emptyMsg.textContent = ldFileName ? 'Nenhuma linha com stock para limpar' : 'Carrega o extract de stock SAP';
      if (note) note.textContent = '';
      return;
    }
    if (empty) empty.style.display = 'none';
    const fmtN = typeof fmtKvNum === 'function' ? fmtKvNum : function (n) { return String(n); };
    const fmtQ = typeof fmtPtNum === 'function' ? fmtPtNum : function (n) { return String(n); };
    const qtyTot = ldRows.reduce(function (s, r) { return s + (Number(r.qty) || 0); }, 0);
    const valorTot = ldRows.reduce(function (s, r) { return s + (Number(r.valor) || 0); }, 0);
    const fmtV = typeof fmtKvBrlLiq === 'function' ? fmtKvBrlLiq : (typeof fmtBrlLiq === 'function' ? fmtBrlLiq : function (n) { return String(Math.round(n)); });
    if (kpis) {
      kpis.innerHTML =
        '<div class="kpi"><div class="kl">Ficheiros</div><div class="kv">' + fmtN(ldGroups.length) + '</div><div class="ks">1 Excel por empresa e depósito</div></div>' +
        '<div class="kpi"><div class="kl">Linhas</div><div class="kv">' + fmtN(ldRows.length) + '</div><div class="ks">material + lote com stock</div></div>' +
        '<div class="kpi"><div class="kl">Stock SAP</div><div class="kv">' + fmtN(qtyTot) + '</div><div class="ks">contabilístico · físico = 0</div></div>' +
        '<div class="kpi"><div class="kl">Valor do acerto</div><div class="kv r">' + fmtV(valorTot) + '</div><div class="ks">Σ (0 − SAP) × preço</div></div>';
    }
    if (groupsEl) {
      groupsEl.innerHTML = ldGroups.map(function (g, i) {
        const on = ldGroupFilter === g.id;
        return '<div class="kpi" style="cursor:pointer;' + (on ? 'outline:2px solid var(--navy);' : '') + '" onclick="ldSetGroup(' + i + ')">' +
          '<div class="kl">' + ldEsc(g.companyLabel) + '</div>' +
          '<div class="kv" style="text-decoration:underline">' + ldEsc(g.depotSheet) + '</div>' +
          '<div class="ks">' + fmtN(g.lines) + ' linhas · ' + fmtQ(g.qty) + ' un.</div></div>';
      }).join('');
    }
    if (banner) {
      if (ldGroupFilter) {
        const g = ldGroups.filter(function (x) { return x.id === ldGroupFilter; })[0];
        banner.style.display = 'flex';
        if (bannerLbl) bannerLbl.textContent = g ? (g.companyLabel + ' · depósito ' + g.depotSheet) : ldGroupFilter;
      } else banner.style.display = 'none';
    }
    const visible = ldVisibleRows();
    const shown = visible.slice(0, LD_MAX_PREVIEW);
    if (wrap) wrap.style.display = '';
    if (note) {
      note.textContent = visible.length > shown.length
        ? 'A mostrar ' + shown.length + ' de ' + visible.length + ' linhas. O Excel leva todas.'
        : '';
    }
    if (body) {
      body.innerHTML = shown.map(function (r) {
        const valorTxt = !(r.preco > 0) ? '—' : (typeof fmtBrlLiq === 'function' ? fmtBrlLiq(r.valor) : r.valor);
        return '<tr>' +
          '<td>' + ldEsc(r.companyKey) + '</td>' +
          '<td><span class="badge bgray">' + ldEsc(r.depotSheet) + '</span></td>' +
          '<td style="font-family:var(--mono);font-size:11px">' + ldEsc(r.material) + '</td>' +
          '<td style="font-family:var(--mono);font-size:11px">' + ldEsc(r.ean || '—') + '</td>' +
          '<td class="col-desc">' + ldEsc(r.desc || '—') + '</td>' +
          '<td style="font-family:var(--mono);font-size:11px">' + ldEsc(r.lote || '—') + '</td>' +
          '<td class="num">' + fmtQ(r.qty) + '</td>' +
          '<td class="num">0</td>' +
          '<td class="num pos">' + (r.subir ? fmtQ(r.subir) : '—') + '</td>' +
          '<td class="num neg">' + (r.descer ? fmtQ(r.descer) : '—') + '</td>' +
          '<td class="num neg">' + valorTxt + '</td>' +
          '</tr>';
      }).join('');
    }
    if (typeof updateSortHeaders === 'function') updateSortHeaders('ld');
    if (typeof scheduleTableSort === 'function') scheduleTableSort();
    if (typeof scheduleColResize === 'function') scheduleColResize();
  }
  function ldSetGroup(i) {
    const g = ldGroups[i];
    if (!g) return;
    ldGroupFilter = ldGroupFilter === g.id ? null : g.id;
    ldRender();
  }
  function ldClearGroup() {
    ldGroupFilter = null;
    ldRender();
  }
  function ldDelay(ms) {
    return new Promise(function (resolve) { setTimeout(resolve, ms); });
  }
  async function ldExportAll() {
    if (ldBusy) return;
    if (!ldGroups.length) {
      if (typeof toast === 'function') toast('Sem linhas para emitir', 'info');
      return;
    }
    if (typeof maExportLimpezaXlsx !== 'function') {
      if (typeof toast === 'function') toast('Módulo do documento a carregar — recarrega a página', 'error');
      return;
    }
    ldBusy = true;
    const btn = document.getElementById('ldExportBtn');
    if (btn) btn.disabled = true;
    var files = 0;
    var lines = 0;
    var truncated = false;
    try {
      for (var i = 0; i < ldGroups.length; i++) {
        const g = ldGroups[i];
        const rows = ldRows.filter(function (r) { return r.groupId === g.id; }).map(ldToExportRow);
        rows.sort(function (a, b) {
          const m = String(a.material).localeCompare(String(b.material), undefined, { numeric: true });
          if (m) return m;
          return String(a.lote || '').localeCompare(String(b.lote || ''));
        });
        const result = await maExportLimpezaXlsx(rows, {
          sheetName: g.depotSheet,
          companyLabel: g.companyLabel,
          filename: ldFileSlug(g),
        });
        files++;
        lines += result.written || rows.length;
        if (result.truncated) truncated = true;
        if (i < ldGroups.length - 1) await ldDelay(450);
      }
      var msg = 'Documento emitido: ' + files + ' ficheiro' + (files === 1 ? '' : 's') + ' · ' + lines + ' linhas · físico 0';
      if (truncated) msg += ' · aviso: máximo 10.000 linhas por ficheiro';
      if (typeof toast === 'function') toast(msg, truncated ? 'info' : 'success');
    } catch (e) {
      if (typeof toast === 'function') toast('Erro ao emitir: ' + (e.message || e), 'error');
    } finally {
      ldBusy = false;
      if (btn) btn.disabled = false;
    }
  }
  async function ldLoadBuffer(buf, fileName) {
    ldFileName = fileName || '';
    ldGroupFilter = null;
    ldWarn = '';
    const fnEl = document.getElementById('ldFn');
    if (fnEl) fnEl.textContent = '⏳ A ler ' + (fileName || 'ficheiro') + '…';
    if (typeof yieldToUI === 'function') await yieldToUI('A ler stock para limpeza…');
    const raw = ldReadWorkbook(buf);
    if (!raw.length) {
      ldRows = [];
      ldGroups = [];
      ldWarn = 'Não encontrei um extract SAP (cabeçalho com Material e Depósito, Centro ou Quantidade).';
      if (fnEl) fnEl.textContent = '';
      ldRender();
      if (typeof toast === 'function') toast(ldWarn, 'error');
      return;
    }
    const built = ldBuild(raw);
    ldRows = built.lines;
    ldGroups = built.groups;
    const bits = [];
    if (built.skippedNoDep) bits.push(built.skippedNoDep + ' sem depósito');
    if (built.skippedNoCo) bits.push(built.skippedNoCo + ' sem empresa');
    if (built.usedUiCompany) bits.push('empresa não vinha no ficheiro — usado ' + (typeof company !== 'undefined' ? company : ''));
    if (!ldRows.length) ldWarn = 'O ficheiro não tem quantidades para limpar' + (bits.length ? ' (' + bits.join(', ') + ')' : '') + '.';
    else if (bits.length) ldWarn = 'Ignoradas: ' + bits.join(', ') + '.';
    if (fnEl) fnEl.textContent = fileName ? ('✓ ' + fileName) : '';
    const zone = document.getElementById('ldZone');
    if (zone && ldRows.length) zone.classList.add('loaded');
    ldRender();
    if (!ldRows.length) {
      if (typeof toast === 'function') toast(ldWarn || 'Sem stock para limpar', 'info');
      return;
    }
    await ldExportAll();
  }
  function ldOnFile(inp) {
    const f = inp && inp.files && inp.files[0];
    if (inp) inp.value = '';
    if (!f) return;
    ldReadFile(f);
  }
  function ldDrop(ev) {
    ev.preventDefault();
    const f = ev.dataTransfer && ev.dataTransfer.files && ev.dataTransfer.files[0];
    if (f) ldReadFile(f);
  }
  function ldReadFile(f) {
    const name = String(f.name || '').toLowerCase();
    if (!/\.xlsx$|\.xls$/.test(name)) {
      if (typeof toast === 'function') toast('Usa um Excel .xlsx ou .xls', 'error');
      return;
    }
    const reader = new FileReader();
    reader.onload = function (e) {
      ldLoadBuffer(e.target.result, f.name).catch(function (err) {
        if (typeof toast === 'function') toast('Erro ao ler: ' + (err.message || err), 'error');
      });
    };
    reader.onerror = function () {
      if (typeof toast === 'function') toast('Erro ao ler o ficheiro', 'error');
    };
    reader.readAsArrayBuffer(f);
  }
  function renderLimpezaDepositoPage() {
    ldRender();
  }

  global.LD_VERSION = LD_VERSION;
  global.ldOnFile = ldOnFile;
  global.ldDrop = ldDrop;
  global.ldSetGroup = ldSetGroup;
  global.ldClearGroup = ldClearGroup;
  global.ldExportAll = ldExportAll;
  global.renderLimpezaDepositoPage = renderLimpezaDepositoPage;
  global.ldBuild = ldBuild;
})(typeof window !== 'undefined' ? window : globalThis);
