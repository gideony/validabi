    /* ════════════════════════════════════════════════════════════
       VALIDABI v4.0 - ROBUST PARSER EDITION
       ════════════════════════════════════════════════════════════ */
    'use strict';

    const FAIXAS = [
      ['vencido', 'Vencido', '#ef4444', 'rgba(239,68,68,.14)', -Infinity, -1],
      ['ate35', 'Até 35 dias', '#f59e0b', 'rgba(245,158,11,.14)', 0, 35],
      ['35a45', 'De 35 a 45 dias', '#d97706', 'rgba(217,119,6,.14)', 36, 45],
      ['45a60', 'De 45 a 60 dias', '#84cc16', 'rgba(132,204,22,.14)', 46, 60],
      ['60a90', 'De 60 a 90 dias', '#14b8a6', 'rgba(20,184,166,.14)', 61, 90],
      ['90a120', 'De 90 a 120 dias', '#22c55e', 'rgba(34,197,94,.14)', 91, 120],
      ['acima120', 'Acima de 120 dias', '#3b82f6', 'rgba(59,130,246,.14)', 121, 1824],
      ['acima5anos', 'Acima de 5 Anos', '#38bdf8', 'rgba(56,189,248,.14)', 1825, Infinity],
      ['sem', 'Sem Validade', '#64748b', 'rgba(100,116,139,.14)', null, null],
    ].map(([id, label, color, colorDim, min, max]) => ({ id, label, color, colorDim, min, max }));

    const FAIXA_IDX = Object.fromEntries(FAIXAS.map(f => [f.id, f]));

    // O S.filteredNoComp guarda a lista global para a caixa do ranking nunca esvaziar
    const S = {
      raw: [],
      rows: [],
      filtered: [],
      filteredNoComp: [],
      tblData: [],
      charts: {},
      sortCol: -1,
      sortDir: 1,
      page: 0,
      pageSize: 100,
    };

    const TODAY = (() => { const d = new Date(); d.setHours(0, 0, 0, 0); return d; })();

    /* ── LEITURA DOS ARQUIVOS ── */
    function readFile(file) {
      const ext = file.name.split('.').pop().toLowerCase();
      showLoad(true, 'Lendo arquivo…');
      if (ext === 'json') readJSON(file);
      else if (ext === 'csv') readCSV(file);
      else if (['xlsx', 'xls'].includes(ext)) readExcel(file);
      else { showLoad(false); toast('Formato inválido. Use JSON, CSV ou Excel.', 'err'); }
    }

    function readJSON(file) {
      const fr = new FileReader();
      fr.onload = e => {
        try {
          const data = JSON.parse(e.target.result);
          const rows = Array.isArray(data) ? data : (data.data || data.rows || []);
          if (!rows.length) throw new Error('Array vazio');
          onRaw(rows, file.name);
        } catch (err) { showLoad(false); toast('JSON inválido: ' + err.message, 'err'); }
      };
      fr.readAsText(file, 'utf-8');
    }

    function readCSV(file) {
      Papa.parse(file, {
        header: true, skipEmptyLines: true, dynamicTyping: false,
        complete(r) { onRaw(r.data, file.name); },
        error(e) { showLoad(false); toast('Erro CSV: ' + e.message, 'err'); }
      });
    }

    function readExcel(file) {
      const fr = new FileReader();
      fr.onload = e => {
        try {
          const wb = XLSX.read(e.target.result, { type: 'array', cellDates: true });
          const ws = wb.Sheets[wb.SheetNames[0]];
          const rows = XLSX.utils.sheet_to_json(ws, { raw: true, dateNF: 'YYYY-MM-DD' });
          onRaw(rows, file.name);
        } catch (err) { showLoad(false); toast('Erro Excel: ' + err.message, 'err'); }
      };
      fr.readAsArrayBuffer(file);
    }

    function onRaw(rows, fname) {
      if (!rows.length) { showLoad(false); toast('Arquivo vazio.', 'err'); return; }
      S.raw = rows;
      showFileInfo(rows, fname);
      processData();
    }

    function showFileInfo(rows, fname) {
      const el = document.getElementById('finfo');
      const cols = Object.keys(rows[0] || {}).length;
      el.innerHTML = `<strong>${fname}</strong><br/>
    ${rows.length.toLocaleString('pt-BR')} linhas · ${cols} colunas`;
      el.style.display = 'block';
    }

    /* ── PROCESSADOR INTELIGENTE ── */
    function processData() {
      showLoad(true, 'Calculando faixas…');
      S.rows = S.raw.map(r => normalizeRow(r));
      buildFilterOptions();
      applyFilters();
      revealDash();
      showLoad(false);
      toast(`${S.rows.length.toLocaleString('pt-BR')} produtos processados com sucesso.`, 'ok');
    }

    const ALIAS = {
      produto: ['PRODUTO', 'DESCRICAO', 'ITEM', 'NOME'],
      depto: ['DEPARTAMENTO', 'DEPTO', 'CATEGORIA', 'SETOR'],
      fornecedor: ['FORNECEDOR', 'FABRICANTE'],
      compradorNome: ['COMPRADOR2', 'COMPRADORNOME', 'COMPRADOR'],
      tipoEndereco: ['TIPOENDERECO', 'ENDERECO'],
      bloco: ['BLOCO', 'RUA', 'CORREDOR'],
      qtd: ['QUANTIDADES', 'QUANTIDADE', 'SALDO', 'ESTOQUE', 'QTD', 'QTDITENS', 'QUANTITY'],
      valorCusto: ['VALORCUSTO', 'CUSTO', 'VALOR', 'PRECO', 'PRICE', 'VALUE'],
      validade: ['VALIDADE', 'DATAVALIDADE', 'DATA'],
      diasParaVencer: ['DIASPVENC', 'DIASVENC', 'DIASPARAVENCER', 'DIASVENCIMENTO', 'DAYSLEFT'],
      statusOriginal: ['STATUS', 'SITUACAO'],
      faixaOriginal: ['VENCIMENTODESCRICAO', 'VENCIMENTO', 'FAIXA'],
    };

    function pick(row, field) {
      const normRow = {};
      for (let k in row) {
        const cleanKey = String(k).toUpperCase().replace(/[^A-Z0-9]/g, '');
        normRow[cleanKey] = row[k];
      }
      const aliases = ALIAS[field].map(a => a.toUpperCase().replace(/[^A-Z0-9]/g, ''));
      for (const key of aliases) {
        if (normRow[key] !== undefined && normRow[key] !== null && normRow[key] !== '') {
          return normRow[key];
        }
      }
      return null;
    }

    function normalizeRow(r) {
      const produto = str(pick(r, 'produto')) || '—';
      const depto = str(pick(r, 'depto')) || '—';
      const fornecedor = str(pick(r, 'fornecedor')) || '—';
      const compradorNome = str(pick(r, 'compradorNome')) || '—';
      const tipoEndereco = str(pick(r, 'tipoEndereco')) || '—';
      const bloco = str(pick(r, 'bloco')) || '—';
      const validade = parseDate(pick(r, 'validade'));
      const statusOriginal = str(pick(r, 'statusOriginal')) || '—';
      const faixaOriginal = str(pick(r, 'faixaOriginal')) || '—';

      const qtd = num(pick(r, 'qtd')) || 1;
      const valor = num(pick(r, 'valorCusto')) || 0;

      let diasParaVencer = pick(r, 'diasParaVencer');
      if (diasParaVencer !== null && diasParaVencer !== undefined && diasParaVencer !== '') {
        diasParaVencer = num(diasParaVencer);
      } else if (validade) {
        diasParaVencer = diffDays(TODAY, validade);
      } else {
        diasParaVencer = null;
      }

      const faixa = computeFaixa(diasParaVencer, faixaOriginal);

      return {
        produto, depto, fornecedor, compradorNome, tipoEndereco, bloco,
        qtd, valor, validade, diasParaVencer, statusOriginal, faixaOriginal, faixa
      };
    }

    const VENCIMENTO_MAP = {
      '1 - ate 35 dias para vencer': 'ate35',
      '2 - de 35 a 45 dias para vencer': '35a45',
      '3 - de 45 a 60 dias para vencer': '45a60',
      '4 - de 60 a 90 dias para vencer': '60a90',
      '5 - de 90 a 120 dias para vencer': '90a120',
      '6 - sem validade': 'sem',
      '7 - acima 120 dias para vencer': 'acima120',
      '8 - acima 5 anos para vencer': 'acima5anos',
      '9 - vencido': 'vencido',
    };

    function computeFaixa(days, faixaOrig) {
      if (faixaOrig && faixaOrig !== '—') {
        const key = faixaOrig.trim().toLowerCase();
        if (VENCIMENTO_MAP[key]) return VENCIMENTO_MAP[key];
      }
      if (days === null) return 'sem';
      if (days > 1800000) return 'sem';
      for (const f of FAIXAS) {
        if (f.id === 'sem') continue;
        if (days >= f.min && days <= f.max) return f.id;
      }
      return 'acima120';
    }

    /* ── FILTROS ── */
    function buildFilterOptions() {
      const fFaixa = document.getElementById('fFaixa');
      fFaixa.innerHTML = '<option value="">Todas as faixas</option>' +
        FAIXAS.map(f => `<option value="${f.id}">${f.label}</option>`).join('');

      fillSel('fComprador', uniq('compradorNome'));
      fillSel('fDepto', uniq('depto'));
      fillSel('fFornecedor', uniq('fornecedor'));
      fillSel('fEndereco', uniq('tipoEndereco'));
      fillSel('fBloco', uniq('bloco'));

      document.getElementById('filterBlock').classList.remove('hidden');
      document.getElementById('exportBlock').classList.remove('hidden');
    }

    function uniq(field) {
      return [...new Set(S.rows.map(r => r[field]).filter(v => v && v !== '—'))].sort();
    }

    function fillSel(id, vals) {
      const sel = document.getElementById(id);
      const cur = sel.value;
      sel.innerHTML = `<option value="">Todos</option>` +
        vals.map(v => `<option value="${esc(v)}">${esc(strip(v))}</option>`).join('');
      if (cur) sel.value = cur;
    }

    function applyFilters() {
      const fFaixa = gv('fFaixa');
      const fComp = gv('fComprador');
      const fDepto = gv('fDepto');
      const fForn = gv('fFornecedor');
      const fEnd = gv('fEndereco');
      const fBloco = gv('fBloco');
      const fFrom = document.getElementById('fDtFrom').value ? new Date(document.getElementById('fDtFrom').value) : null;
      const fTo = document.getElementById('fDtTo').value ? new Date(document.getElementById('fDtTo').value) : null;

      // Guarda uma versão filtrada por tudo, MENOS pelo comprador (para a lista de ranking não sumir)
      S.filteredNoComp = S.rows.filter(r => {
        if (fFaixa && r.faixa !== fFaixa) return false;
        if (fDepto && r.depto !== fDepto) return false;
        if (fForn && r.fornecedor !== fForn) return false;
        if (fEnd && r.tipoEndereco !== fEnd) return false;
        if (fBloco && r.bloco !== fBloco) return false;
        if (fFrom && r.validade && r.validade < fFrom) return false;
        if (fTo && r.validade && r.validade > fTo) return false;
        return true;
      });

      // A versão final filtra TAMBÉM pelo comprador
      S.filtered = S.filteredNoComp.filter(r => {
        if (fComp && r.compradorNome !== fComp) return false;
        return true;
      });

      S.page = 0;
      render();
    }

    function resetFilters() {
      ['fFaixa', 'fComprador', 'fDepto', 'fFornecedor', 'fEndereco', 'fBloco'].forEach(id => {
        document.getElementById(id).value = '';
      });
      document.getElementById('fDtFrom').value = '';
      document.getElementById('fDtTo').value = '';
      applyFilters();
    }

    /* ── RENDERIZAÇÃO DA TELA ── */
    function render() {
      renderKPIs();
      renderFaixaGrid();
      renderCharts();
      renderRanking();
      renderAlerts();
      renderTable();
      updateHeaderBadges();
    }

    function renderKPIs() {
      const d = S.filtered;
      const byF = id => d.filter(r => r.faixa === id);

      const venc = byF('vencido');
      const a35 = byF('ate35');
      const a45 = byF('35a45');
      const a60 = byF('45a60');
      const a90 = byF('60a90');
      const a120 = byF('90a120');
      const acima120 = byF('acima120');
      const a5anos = byF('acima5anos');
      const sem = byF('sem');
      const risco = [...venc, ...a35, ...a45].reduce((s, r) => s + (r.valor || 0), 0);
      const estoque = d.reduce((s, r) => s + (r.valor || 0), 0);

      set('kTotal', d.length.toLocaleString('pt-BR'));
      set('kTotalSub', d.length !== S.rows.length
        ? `filtrado de ${S.rows.length.toLocaleString('pt-BR')}`
        : 'total carregado');

      set('kVenc', venc.length.toLocaleString('pt-BR'));
      set('kVencSub', venc.reduce((s, r) => s + (r.qtd || 0), 0).toLocaleString('pt-BR') + ' itens de qtd');

      set('kA35', a35.length.toLocaleString('pt-BR'));
      set('kA45', a45.length.toLocaleString('pt-BR'));
      set('kA60', a60.length.toLocaleString('pt-BR'));
      set('kA90', a90.length.toLocaleString('pt-BR'));
      set('kA120', a120.length.toLocaleString('pt-BR'));
      set('kAcima120', acima120.length.toLocaleString('pt-BR'));
      set('k5Anos', a5anos.length.toLocaleString('pt-BR'));
      set('kSem', sem.length.toLocaleString('pt-BR'));
      set('kRisco', 'R$ ' + brl(risco));
      set('kEstoque', 'R$ ' + brl(estoque));
    }

    function renderFaixaGrid() {
      const d = S.filtered;
      const total = d.length || 1;

      document.getElementById('faixaGrid').innerHTML = FAIXAS.map(f => {
        const rows = d.filter(r => r.faixa === f.id);
        const val = rows.reduce((s, r) => s + (r.valor || 0), 0);
        const pct = Math.round(rows.length / total * 100);
        return `
      <div class="faixa-cell">
        <div class="faixa-name">
          <span class="fdot" style="background:${f.color}"></span>
          ${f.label}
        </div>
        <div class="faixa-n" style="color:${f.color}">R$ ${brl(val)}</div>
        <div class="faixa-v">${rows.length.toLocaleString('pt-BR')} registros</div>
        <div class="faixa-pct">${pct}% do total (em registros)</div>
      </div>`;
      }).join('');
    }

    function renderCharts() {
      renderPie();
      renderBarDepto();
      renderLine();
      renderValDepto();
      renderValFaixa();
    }

    function renderPie() {
      const d = S.filtered;
      const totalRegistros = d.length || 1; // Previne divisão por zero
      kd('pie');
      const ctx = document.getElementById('cPie').getContext('2d');
      S.charts.pie = new Chart(ctx, {
        type: 'doughnut',
        data: {
          labels: FAIXAS.map(f => f.label),
          datasets: [{
            data: FAIXAS.map(f => d.filter(r => r.faixa === f.id).length),
            backgroundColor: FAIXAS.map(f => f.color + 'cc'),
            borderColor: FAIXAS.map(f => f.color),
            borderWidth: 1, hoverOffset: 5
          }]
        },
        options: {
          responsive: true, maintainAspectRatio: false, cutout: '58%',
          plugins: {
            legend: { position: 'bottom', labels: { color: '#68789a', font: { size: 9 }, padding: 7, boxWidth: 9 } },
            tooltip: {
              callbacks: {
                label: c => {
                  const pct = ((c.parsed / totalRegistros) * 100).toFixed(1).replace('.', ',');
                  return ` ${c.label}: ${pct}% (${c.parsed} registros)`;
                }
              }
            }
          }
        }
      });
    }

    function renderBarDepto() {
      const d = S.filtered;
      const totalRegistros = d.length || 1;
      const cnt = {};
      d.forEach(r => { cnt[r.depto] = (cnt[r.depto] || 0) + 1; });
      const sorted = Object.entries(cnt).sort((a, b) => b[1] - a[1]).slice(0, 14);
      kd('bar');
      const ctx = document.getElementById('cBar').getContext('2d');
      S.charts.bar = new Chart(ctx, {
        type: 'bar',
        data: {
          labels: sorted.map(([k]) => trunc(strip(k), 22)),
          datasets: [{
            label: 'Produtos', data: sorted.map(([, v]) => v),
            backgroundColor: 'rgba(59,130,246,.7)', borderColor: '#3b82f6', borderWidth: 1, borderRadius: 3
          }]
        },
        options: {
          responsive: true, maintainAspectRatio: false, indexAxis: 'y',
          plugins: {
            legend: { display: false },
            tooltip: {
              callbacks: {
                label: c => {
                  const val = c.raw;
                  const pct = ((val / totalRegistros) * 100).toFixed(1).replace('.', ',');
                  return ` ${pct}% (${val} produtos)`;
                }
              }
            }
          },
          scales: {
            x: { grid: { color: 'rgba(28,35,54,.8)' }, ticks: { color: '#68789a' } },
            y: { grid: { display: false }, ticks: { color: '#68789a', font: { size: 10 } } }
          }
        }
      });
    }

    function renderLine() {
      const d = S.filtered;
      const totalRegistros = d.length || 1;
      const past = new Date(TODAY); past.setDate(past.getDate() - 30);
      const lim = new Date(TODAY); lim.setDate(lim.getDate() + 90);

      const map = {};
      d.forEach(r => {
        if (!r.validade) return;
        if (r.validade < past || r.validade > lim) return;
        const k = r.validade.toISOString().slice(0, 10);
        if (!map[k]) map[k] = { total: 0, vencido: 0, ate35: 0 };
        map[k].total++;
        if (r.faixa === 'vencido') map[k].vencido++;
        if (r.faixa === 'ate35') map[k].ate35++;
      });

      const keys = Object.keys(map).sort();
      const lbl = k => new Date(k + 'T00:00:00').toLocaleDateString('pt-BR', { day: '2-digit', month: '2-digit' });

      kd('line');
      const ctx = document.getElementById('cLine').getContext('2d');
      S.charts.line = new Chart(ctx, {
        type: 'line',
        data: {
          labels: keys.map(lbl),
          datasets: [
            {
              label: 'Total', data: keys.map(k => map[k].total),
              borderColor: '#3b82f6', backgroundColor: 'rgba(59,130,246,.08)',
              borderWidth: 2, pointRadius: 2, fill: true, tension: .3
            },
            {
              label: 'Vencido', data: keys.map(k => map[k].vencido),
              borderColor: '#ef4444', backgroundColor: 'rgba(239,68,68,.06)',
              borderWidth: 2, pointRadius: 2, fill: true, tension: .3
            },
            {
              label: 'Até 35d', data: keys.map(k => map[k].ate35),
              borderColor: '#f59e0b', backgroundColor: 'rgba(245,158,11,.06)',
              borderWidth: 2, pointRadius: 2, fill: true, tension: .3
            },
          ]
        },
        options: {
          responsive: true, maintainAspectRatio: false,
          plugins: {
            legend: { labels: { color: '#68789a', font: { size: 10 }, padding: 8, boxWidth: 9 } },
            tooltip: {
              callbacks: {
                label: c => {
                  const val = c.parsed.y;
                  const pct = ((val / totalRegistros) * 100).toFixed(1).replace('.', ',');
                  return ` ${c.dataset.label}: ${pct}% (${val} registros)`;
                }
              }
            }
          },
          scales: {
            x: { grid: { color: 'rgba(28,35,54,.8)' }, ticks: { color: '#68789a', maxTicksLimit: 10, font: { size: 10 } } },
            y: { grid: { color: 'rgba(28,35,54,.8)' }, ticks: { color: '#68789a' }, beginAtZero: true }
          }
        }
      });
    }

    function renderValDepto() {
      const d = S.filtered;
      const totalValor = d.reduce((s, r) => s + (r.valor || 0), 0) || 1;
      const map = {};
      d.forEach(r => { map[r.depto] = (map[r.depto] || 0) + (r.valor || 0); });
      const sorted = Object.entries(map).sort((a, b) => b[1] - a[1]).slice(0, 10);
      kd('valDepto');
      const ctx = document.getElementById('cValDepto').getContext('2d');
      S.charts.valDepto = new Chart(ctx, {
        type: 'bar',
        data: {
          labels: sorted.map(([k]) => trunc(strip(k), 24)),
          datasets: [{
            label: 'Valor Total (R$)', data: sorted.map(([, v]) => Math.round(v)),
            backgroundColor: 'rgba(168,85,247,.7)', borderColor: '#a855f7', borderWidth: 1, borderRadius: 3
          }]
        },
        options: {
          responsive: true, maintainAspectRatio: false, indexAxis: 'y',
          plugins: {
            legend: { display: false },
            tooltip: {
              callbacks: {
                label: c => {
                  const val = c.raw;
                  const pct = ((val / totalValor) * 100).toFixed(1).replace('.', ',');
                  return ` R$ ${val.toLocaleString('pt-BR')} (${pct}%)`;
                }
              }
            }
          },
          scales: {
            x: { grid: { color: 'rgba(28,35,54,.8)' }, ticks: { color: '#68789a', callback: v => 'R$' + (v >= 1000 ? (v / 1000).toFixed(0) + 'k' : v) } },
            y: { grid: { display: false }, ticks: { color: '#68789a', font: { size: 10 } } }
          }
        }
      });
    }

    function renderValFaixa() {
      const d = S.filtered;
      const totalValor = d.reduce((s, r) => s + (r.valor || 0), 0) || 1;
      kd('valFaixa');
      const ctx = document.getElementById('cValFaixa').getContext('2d');
      S.charts.valFaixa = new Chart(ctx, {
        type: 'bar',
        data: {
          labels: FAIXAS.map(f => f.label),
          datasets: [{
            label: 'Valor Total (R$)',
            data: FAIXAS.map(f => Math.round(d.filter(r => r.faixa === f.id).reduce((s, r) => s + (r.valor || 0), 0))),
            backgroundColor: FAIXAS.map(f => f.color + 'bb'),
            borderColor: FAIXAS.map(f => f.color),
            borderWidth: 1, borderRadius: 3
          }]
        },
        options: {
          responsive: true, maintainAspectRatio: false,
          plugins: {
            legend: { display: false },
            tooltip: {
              callbacks: {
                label: c => {
                  const val = c.raw;
                  const pct = ((val / totalValor) * 100).toFixed(1).replace('.', ',');
                  return ` R$ ${val.toLocaleString('pt-BR')} (${pct}%)`;
                }
              }
            }
          },
          scales: {
            x: { grid: { color: 'rgba(28,35,54,.8)' }, ticks: { color: '#68789a', font: { size: 9 }, maxRotation: 40 } },
            y: { grid: { color: 'rgba(28,35,54,.8)' }, ticks: { color: '#68789a', callback: v => 'R$' + (v >= 1000 ? (v / 1000).toFixed(0) + 'k' : v) }, beginAtZero: true }
          }
        }
      });
    }

    function kd(key) {
      if (S.charts[key]) { S.charts[key].destroy(); S.charts[key] = null; }
    }

    function renderRanking() {
      const map = {};
      // Usa a memória global 'S.filteredNoComp' para a lista não sumir quando filtrada
      S.filteredNoComp.forEach(r => {
        const b = r.compradorNome;
        if (!map[b]) map[b] = { vencido: 0, ate35: 0, total: 0 };
        map[b].total++;
        if (r.faixa === 'vencido') map[b].vencido++;
        if (r.faixa === 'ate35') map[b].ate35++;
      });

      const sorted = Object.entries(map)
        .filter(([, v]) => v.vencido + v.ate35 > 0)
        .sort((a, b) => (b[1].vencido + b[1].ate35) - (a[1].vencido + a[1].ate35))
        .slice(0, 15);

      const list = document.getElementById('rankList');
      if (!sorted.length) {
        list.innerHTML = '<div style="color:var(--txt3);text-align:center;padding:18px;font-size:12px">✅ Nenhum comprador com itens críticos</div>';
        return;
      }

      const currentComp = gv('fComprador');

      list.innerHTML = sorted.map(([name, v], i) => {
        const safeName = name.replace(/\\/g, "\\\\").replace(/'/g, "\\'").replace(/"/g, "&quot;");
        const isActive = name === currentComp ? 'active' : '';

        return `
    <div class="rank-row ${isActive}" onclick="filterByComprador('${safeName}')" title="Filtrar por ${esc(name)}">
      <div class="rn">${i + 1}</div>
      <div class="rname">${esc(trunc(strip(name), 26))}</div>
      <div style="display:flex;gap:4px">
        ${v.vencido > 0 ? `<span class="rpill e">${v.vencido} venc.</span>` : ''}
        ${v.ate35 > 0 ? `<span class="rpill c">${v.ate35} até35d</span>` : ''}
      </div>
      <div class="rtotal">${v.total}</div>
    </div>`;
      }).join('');
    }

    // Clica para filtrar o dashboard inteiro e não remove a lista principal
    function filterByComprador(nome) {
      const sel = document.getElementById('fComprador');
      // Se clicar em quem já está ativo, desfaz o filtro (volta os dados gerais)
      if (sel.value === nome) {
        sel.value = '';
        toast(`Mostrando todos os compradores`, 'inf');
      } else {
        sel.value = nome;
        toast(`Filtrado por: ${trunc(strip(nome), 20)}`, 'ok');
      }
      // Aplica o filtro na base
      applyFilters();
    }

    function renderAlerts() {
      const critical = S.filtered
        .filter(r => ['vencido', 'ate35'].includes(r.faixa))
        .sort((a, b) => (a.diasParaVencer ?? 999) - (b.diasParaVencer ?? 999))
        .slice(0, 60);

      set('alertCnt', critical.length);
      const list = document.getElementById('alertList');

      if (!critical.length) {
        list.innerHTML = '<div style="color:var(--txt3);text-align:center;padding:18px;font-size:12px">✅ Nenhum alerta crítico</div>';
        return;
      }

      list.innerHTML = critical.map(r => {
        const d = r.diasParaVencer;
        const dLbl = d === null ? '—' : d < 0 ? `Venceu há ${Math.abs(d)}d` : d === 0 ? 'Vence hoje!' : d + 'd';
        const cls = r.faixa === 'vencido' ? 'venc' : 'alerta';
        const tag = r.faixa === 'vencido' ? 'VENCIDO' : 'ALERTA ≤35d';
        return `<div class="aitem ${cls}">
      <div class="adot"></div>
      <div class="aname" title="${esc(r.produto)}">${esc(trunc(strip(r.produto), 34))}</div>
      <div class="abuyer" title="${esc(r.compradorNome)}">${esc(trunc(strip(r.compradorNome), 14))}</div>
      <div class="atag">${tag}</div>
      <div class="adays">${dLbl}</div>
    </div>`;
      }).join('');
    }

    // Colunas atualizadas da tabela
    const COLS = [
      { key: 'produto', label: 'Produto', fmt: v => trunc(strip(v), 36) },
      { key: 'depto', label: 'Departamento', fmt: v => trunc(strip(v), 20) },
      { key: 'fornecedor', label: 'Fornecedor', fmt: v => trunc(strip(v), 24) },
      { key: 'compradorNome', label: 'Comprador', fmt: v => trunc(strip(v), 20) },
      { key: 'tipoEndereco', label: 'Tipo Endereço', fmt: v => trunc(strip(v), 12) },
      { key: 'bloco', label: 'Bloco', fmt: v => trunc(strip(v), 10) },
      { key: 'qtd', label: 'Qtd', fmt: v => v.toLocaleString('pt-BR') },
      { key: 'valor', label: 'Valor Total', fmt: v => 'R$ ' + brl(v) },
      { key: 'validade', label: 'Validade', fmt: v => v ? v.toLocaleDateString('pt-BR') : '—' },
      { key: 'diasParaVencer', label: 'Dias p/ Vencer', fmt: v => v === null ? '—' : v < 0 ? String(v) : '+' + v },
      { key: 'statusOriginal', label: 'Status Origem', fmt: v => v },
      { key: 'faixa', label: 'Status Sistema', fmt: null },
    ];

    function renderTable() {
      const q = (document.getElementById('srch').value || '').toLowerCase();
      S.tblData = S.filtered.filter(r => {
        if (!q) return true;
        return [r.produto, r.depto, r.fornecedor, r.compradorNome, r.faixaOriginal, r.statusOriginal]
          .some(v => v && v.toLowerCase().includes(q));
      });

      if (S.sortCol >= 0) {
        const key = COLS[S.sortCol].key;
        S.tblData.sort((a, b) => {
          let av = a[key], bv = b[key];
          if (av == null) av = S.sortDir > 0 ? Infinity : -Infinity;
          if (bv == null) bv = S.sortDir > 0 ? Infinity : -Infinity;
          if (av instanceof Date && bv instanceof Date) return (av - bv) * S.sortDir;
          if (typeof av === 'number' && typeof bv === 'number') return (av - bv) * S.sortDir;
          return String(av).localeCompare(String(bv)) * S.sortDir;
        });
      }

      const total = S.tblData.length;
      const start = S.page * S.pageSize;
      const page = S.tblData.slice(start, start + S.pageSize);

      document.getElementById('tHead').innerHTML = '<tr>' + COLS.map((c, i) => {
        const cls = i === S.sortCol ? (S.sortDir > 0 ? 'sa' : 'sd') : '';
        return `<th class="${cls}" onclick="sortTbl(${i})">${c.label}</th>`;
      }).join('') + '</tr>';

      const tbody = document.getElementById('tBody');
      if (!page.length) {
        tbody.innerHTML = `<tr><td colspan="${COLS.length}" style="text-align:center;color:var(--txt3);padding:26px">Nenhum resultado</td></tr>`;
      } else {
        tbody.innerHTML = page.map(r => '<tr>' + COLS.map(c => {
          if (c.key === 'faixa') {
            const f = FAIXA_IDX[r.faixa] || { color: '#64748b', colorDim: 'rgba(100,116,139,.14)', label: r.faixa };
            return `<td><span class="stbadge" style="background:${f.colorDim};color:${f.color}">${f.label}</span></td>`;
          }
          const val = r[c.key];
          const disp = c.fmt ? c.fmt(val) : String(val ?? '—');
          return `<td title="${esc(String(val ?? ''))}">${esc(disp)}</td>`;
        }).join('') + '</tr>').join('');
      }

      set('tblInfo', `${total.toLocaleString('pt-BR')} registros`);
      const pages = Math.ceil(total / S.pageSize) || 1;
      set('pgInfo', `${S.page + 1} / ${pages}`);
      document.getElementById('pgPrev').disabled = S.page === 0;
      document.getElementById('pgNext').disabled = S.page >= pages - 1;
    }

    function sortTbl(i) {
      S.sortDir = i === S.sortCol ? S.sortDir * -1 : 1;
      S.sortCol = i;
      renderTable();
    }
    function changePg(dir) {
      const t = Math.ceil(S.tblData.length / S.pageSize);
      S.page = Math.max(0, Math.min(S.page + dir, t - 1));
      renderTable();
    }
    function onSearch() { S.page = 0; renderTable(); }
    function onPgSz() {
      S.pageSize = parseInt(document.getElementById('pgSz').value) || 100;
      S.page = 0; renderTable();
    }

    function updateHeaderBadges() {
      const venc = S.filtered.filter(r => r.faixa === 'vencido').length;
      const crit = S.filtered.filter(r => r.faixa === 'ate35').length;
      const el = document.getElementById('hdCount');
      el.textContent = `${S.filtered.length.toLocaleString('pt-BR')} registros`;
      el.classList.remove('hidden');

      const wd = document.getElementById('hdWarn');
      const dd = document.getElementById('hdDanger');
      if (crit > 0) { wd.textContent = `⚠ ${crit} até 35d`; wd.classList.remove('hidden'); }
      else wd.classList.add('hidden');
      if (venc > 0) { dd.textContent = `🔴 ${venc} vencido${venc > 1 ? 's' : ''}`; dd.classList.remove('hidden'); }
      else dd.classList.add('hidden');
    }

    /* ── EXPORTAÇÃO ── */
    function exportCSV(mode) {
      const data = mode === 'search' ? S.tblData : S.filtered;
      if (!data.length) { toast('Sem dados para exportar.', 'err'); return; }

      const hdrs = ['Produto', 'Departamento', 'Fornecedor', 'Comprador', 'Tipo Endereço', 'Bloco',
        'Quantidade', 'Valor Total', 'Data Validade', 'Dias p/ Vencer',
        'Faixa Origem', 'Status Origem', 'Status Sistema'];

      const rows = data.map(r => [
        r.produto, r.depto, r.fornecedor, r.compradorNome,
        r.tipoEndereco, r.bloco, r.qtd, r.valor,
        r.validade ? r.validade.toLocaleDateString('pt-BR') : '',
        r.diasParaVencer ?? '',
        r.faixaOriginal, r.statusOriginal,
        FAIXA_IDX[r.faixa]?.label || r.faixa
      ].map(c => `"${String(c ?? '').replace(/"/g, '""')}"`).join(';'));

      const csv = '\uFEFF' + [hdrs.join(';'), ...rows].join('\r\n');
      const url = URL.createObjectURL(new Blob([csv], { type: 'text/csv;charset=utf-8' }));
      const a = Object.assign(document.createElement('a'), { href: url, download: `validabi_${stamp()}.csv` });
      document.body.appendChild(a); a.click(); a.remove();
      URL.revokeObjectURL(url);
      toast(`${data.length.toLocaleString('pt-BR')} linhas exportadas.`, 'ok');
    }

    /* ── EXPORTAÇÃO PDF (SOMENTE RESUMO OTIMIZADO E CENTRALIZADO) ── */
    function exportPDF() {
      const dash = document.getElementById('dash');
      const comprador = gv('fComprador');

      // 1. Identificar as partes que queremos esconder (Gráficos e Tabela)
      const charts = document.querySelectorAll('.chart-row');
      const tableSec = document.querySelector('.tblsec');

      // Identificar as listas para esconder a barra de rolagem na foto
      const rankList = document.getElementById('rankList');
      const alertList = document.getElementById('alertList');

      // Guardar o estado original para restaurar depois
      const origCharts = Array.from(charts).map(el => el.style.display);
      const origTableSec = tableSec ? tableSec.style.display : '';
      const origRankOverflow = rankList ? rankList.style.overflowY : '';
      const origAlertOverflow = alertList ? alertList.style.overflowY : '';

      // 2. Esconder TUDO que não importa (MANTENDO os Alertas e Compradores)
      charts.forEach(el => el.style.display = 'none');
      if (tableSec) tableSec.style.display = 'none';

      // Tira a barra de rolagem feia para o PDF ficar limpo
      if (rankList) rankList.style.overflowY = 'hidden';
      if (alertList) alertList.style.overflowY = 'hidden';

      // 3. Criar o cabeçalho personalizado e CENTRALIZADO
      const header = document.createElement('div');
      header.id = 'pdfHeader';
      header.style.marginBottom = '25px';
      header.style.paddingBottom = '15px';
      header.style.borderBottom = '1px solid var(--brd)';
      header.style.textAlign = 'center'; // Centraliza o texto do cabeçalho no meio do PDF

      if (comprador) {
        header.innerHTML = `
      <div style="font-size:24px; font-weight:900; color:var(--blue); letter-spacing:1px; margin-bottom: 6px;">RELATÓRIO DE VALIDADE (CRÍTICO)</div>
      <div style="font-size:15px; color:var(--txt2);">Comprador Selecionado: <span style="color:#fff; font-weight:700; background:var(--blue); padding:4px 10px; border-radius:4px; margin-left: 5px;">${comprador}</span></div>
    `;
      } else {
        header.innerHTML = `
      <div style="font-size:24px; font-weight:900; color:var(--blue); letter-spacing:1px; margin-bottom: 6px;">RESUMO GERAL DE VALIDADES</div>
      <div style="font-size:15px; color:var(--txt2);">Visão Geral do Estoque (Todos os Compradores)</div>
    `;
      }
      dash.insertBefore(header, dash.firstChild);

      // 4. Preparar o painel: Restaura o layout anterior fluido (sem travas)
      const origBg = dash.style.background;
      const origPad = dash.style.padding;

      dash.style.background = '#07090f';
      dash.style.padding = '30px';

      const fileName = comprador ? `Resumo_${comprador.replace(/[^a-z0-9]/gi, '_')}.pdf` : `Resumo_Geral_${stamp()}.pdf`;
      const opt = {
        margin: [0.4, 0.4], // Margens de respiro iguais para manter o painel centralizado no meio da folha A4
        filename: fileName,
        image: { type: 'jpeg', quality: 1.0 },
        html2canvas: { scale: 2, useCORS: true, backgroundColor: '#07090f' },
        jsPDF: { unit: 'in', format: 'a4', orientation: 'landscape' }
      };

      showLoad(true, 'Gerando Relatório...');

      // Função para restaurar o sistema instantaneamente
      const restoreDash = () => {
        dash.style.background = origBg;
        dash.style.padding = origPad;
        charts.forEach((el, i) => el.style.display = origCharts[i]);
        if (tableSec) tableSec.style.display = origTableSec;
        if (rankList) rankList.style.overflowY = origRankOverflow;
        if (alertList) alertList.style.overflowY = origAlertOverflow;
        if (header) header.remove();
        showLoad(false);
      };

      html2pdf().set(opt).from(dash).save().then(() => {
        restoreDash();
        toast('Relatório baixado com sucesso!', 'ok');
      }).catch(err => {
        restoreDash();
        toast('Erro ao gerar PDF.', 'err');
        console.error(err);
      });
    }

    /* ── UTILIDADES ── */
    function revealDash() {
      document.getElementById('emptyState').style.display = 'none';
      const d = document.getElementById('dash');
      d.classList.remove('hidden');
      d.style.display = 'flex';
    }

    function showLoad(show, txt) {
      document.getElementById('loading').style.display = show ? 'flex' : 'none';
      if (txt) set('loadTxt', txt);
    }

    function toast(msg, type = 'inf', dur = 3400) {
      const c = document.getElementById('toasts');
      const el = document.createElement('div');
      el.className = `toast ${type}`;
      el.textContent = msg;
      c.appendChild(el);
      setTimeout(() => { el.style.transition = 'opacity .28s'; el.style.opacity = '0'; setTimeout(() => el.remove(), 300); }, dur);
    }

    function set(id, v) { const e = document.getElementById(id); if (e) e.textContent = v; }
    function gv(id) { return document.getElementById(id)?.value || ''; }
    function esc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
    function trunc(s, n) { s = String(s); return s.length > n ? s.slice(0, n) + '…' : s; }
    function brl(n) { return (+n || 0).toLocaleString('pt-BR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); }
    function stamp() { return new Date().toISOString().slice(0, 10).replace(/-/g, ''); }
    function str(v) { return v === null || v === undefined ? '' : String(v).trim(); }

    // Parser Inteligente de Números que limpa vírgulas e pontos da planilha (ex: "R$ 1.500,42" vira 1500.42)
    function num(v) {
      if (typeof v === 'number') return v;
      if (!v) return 0;
      let s = String(v).trim();
      if (s.indexOf(',') > -1 && s.indexOf('.') > -1) {
        if (s.lastIndexOf(',') > s.lastIndexOf('.')) {
          s = s.replace(/\./g, '').replace(',', '.');
        } else {
          s = s.replace(/,/g, '');
        }
      } else if (s.indexOf(',') > -1) {
        s = s.replace(',', '.');
      }
      return parseFloat(s.replace(/[^0-9.\-]/g, '')) || 0;
    }

    function strip(s) { return String(s).replace(/^\d+\s*[-–]\s*/, '').trim(); }

    function parseDate(raw) {
      if (!raw) return null;
      if (raw instanceof Date) { const d = new Date(raw); d.setHours(0, 0, 0, 0); return isNaN(d) ? null : d; }
      const s = String(raw).trim();
      if (!s || s === '—') return null;
      let m = s.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
      if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
      m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
      if (m) return new Date(+m[3], +m[2] - 1, +m[1]);
      if (/^\d+(\.\d+)?$/.test(s)) {
        const n = parseFloat(s);
        if (n > 10000 && n < 3000000) return new Date(new Date(1899, 11, 30).getTime() + n * 86400000);
      }
      const d = new Date(s); return isNaN(d) ? null : d;
    }

    function diffDays(a, b) { return Math.round((b - a) / 86400000); }

    /* ── INIT ── */
    document.addEventListener('DOMContentLoaded', () => {
      set('hdDate', new Date().toLocaleDateString('pt-BR', { weekday: 'short', day: '2-digit', month: 'short', year: 'numeric' }));

      document.getElementById('fileInput').addEventListener('change', e => {
        const f = e.target.files[0]; if (f) readFile(f); e.target.value = '';
      });

      const dz = document.getElementById('dropzone');
      dz.addEventListener('dragover', e => { e.preventDefault(); dz.classList.add('over'); });
      dz.addEventListener('dragleave', () => dz.classList.remove('over'));
      dz.addEventListener('drop', e => {
        e.preventDefault(); dz.classList.remove('over');
        const f = e.dataTransfer.files[0]; if (f) readFile(f);
      });
    });
