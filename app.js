/* ==========================================================================
   Sabor da Roça — Gestão de Queijos, Leite, Ração e Finanças
   Armazenamento local (localStorage), gráficos SVG, CSV/Excel e Backup JSON
   ========================================================================== */

(() => {
  'use strict';

  const STORAGE_KEY = 'sabor_da_roca_v2';
  const SHEETS_CONFIG_KEY = 'sabor_da_roca_sheets_config_v1';

  const DEFAULT_CATEGORIES = [
    'Insumos / Ração',
    'Embalagens',
    'Medicamentos / Manejo',
    'Compras Gerais',
    'Contas Fixas',
    'Outros Gastos'
  ];

  const CATEGORY_COLORS = [
    '#e11d48',
    '#d97706',
    '#2563eb',
    '#7c3aed',
    '#0d9488',
    '#ea580c',
    '#4f46e5',
    '#64748b'
  ];

  const TAB_TITLES = {
    dashboard: 'Visão Geral',
    leite: 'Tiradas de Leite',
    vendas: 'Vendas de Queijos',
    gastos: 'Compras e Gastos',
    racao: 'Estoque e Ração',
    atividades: 'Atividades e Lembretes'
  };

  const DESTINO_LABELS = {
    queijo_pequeno: '🧀 Queijo Pequeno',
    queijo_grande: '🧀 Queijo Grande',
    consumo_proprio: '🥛 Consumo Próprio',
    fracionado: '🔀 Fracionado'
  };

  const MONTH_NAMES_SHORT = ['Jan', 'Fev', 'Mar', 'Abr', 'Mai', 'Jun', 'Jul', 'Ago', 'Set', 'Out', 'Nov', 'Dez'];
  const MONTH_NAMES_FULL = [
    'Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho',
    'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro'
  ];

  /* ========================================================================
     Utilitários de Data, Moeda e Segurança
     ======================================================================== */
  function uid() {
    return Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
  }

  function pad2(n) {
    return String(n).padStart(2, '0');
  }

  function todayStr() {
    const d = new Date();
    return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
  }

  function currentMonthStr() {
    const d = new Date();
    return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}`;
  }

  function parseLocalDate(dateStr) {
    if (!dateStr) return new Date();
    const [y, m, d] = dateStr.split('-').map(Number);
    return new Date(y, (m || 1) - 1, d || 1);
  }

  function formatDateISO(dateObj) {
    return `${dateObj.getFullYear()}-${pad2(dateObj.getMonth() + 1)}-${pad2(dateObj.getDate())}`;
  }

  function addDays(dateStr, days) {
    const d = parseLocalDate(dateStr);
    d.setDate(d.getDate() + Number(days || 0));
    return formatDateISO(d);
  }

  function addMonthsToDate(dateStr, months) {
    const d = parseLocalDate(dateStr);
    const day = d.getDate();
    d.setMonth(d.getMonth() + months);
    if (d.getDate() < day) {
      d.setDate(0);
    }
    return formatDateISO(d);
  }

  function nextCardDueDate(purchaseDateStr, dueDay) {
    const d = parseLocalDate(purchaseDateStr || todayStr());
    let year = d.getFullYear();
    let month = d.getMonth();
    if (d.getDate() >= dueDay) {
      month += 1;
    }
    return formatDateISO(new Date(year, month, dueDay));
  }

  function shiftMonthStr(monthStr, delta) {
    const [y, m] = monthStr.split('-').map(Number);
    const d = new Date(y, m - 1 + delta, 1);
    return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}`;
  }

  function diffDaysFromToday(dateStr) {
    const target = parseLocalDate(dateStr);
    const now = parseLocalDate(todayStr());
    return Math.round((target - now) / (1000 * 60 * 60 * 24));
  }

  function formatDateBR(dateStr) {
    if (!dateStr) return '--/--/----';
    const [y, m, d] = dateStr.split('-');
    if (!y || !m || !d) return dateStr;
    return `${d}/${m}/${y}`;
  }

  function formatMonthLabel(monthStr) {
    const [y, m] = monthStr.split('-').map(Number);
    return `${MONTH_NAMES_FULL[(m || 1) - 1]} de ${y}`;
  }

  function formatCurrency(value) {
    const num = Number(value) || 0;
    return num.toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' });
  }

  function formatNumber(value) {
    const num = Number(value) || 0;
    return Number.isInteger(num)
      ? num.toLocaleString('pt-BR')
      : num.toLocaleString('pt-BR', { minimumFractionDigits: 1, maximumFractionDigits: 2 });
  }

  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function getRelativeDayBadge(diff) {
    if (diff < 0) {
      const abs = Math.abs(diff);
      return {
        status: 'red',
        pillClass: 'pill-coral',
        label: abs === 1 ? 'Atrasado 1 dia' : `Atrasado ${abs} dias`
      };
    }
    if (diff === 0) {
      return { status: 'red', pillClass: 'pill-coral', label: 'Hoje' };
    }
    if (diff === 1) {
      return { status: 'yellow', pillClass: 'pill-amber', label: 'Amanhã' };
    }
    if (diff <= 3) {
      return { status: 'yellow', pillClass: 'pill-amber', label: `Em ${diff} dias` };
    }
    return { status: 'green', pillClass: 'pill-green', label: `Em ${diff} dias` };
  }

  /* ========================================================================
     Dados de Exemplo (usados apenas se o usuário clicar em Carregar Exemplo)
     ======================================================================== */
  function createSeedData() {
    const today = todayStr();
    return {
      categorias: [...DEFAULT_CATEGORIES],
      estoqueRacaoKg: 150,
      estoqueProdutos: [
        { id: uid(), nome: 'Fubá', estoqueKg: 100, consumoDiarioKg: 5 },
        { id: uid(), nome: 'Farelo de Soja', estoqueKg: 50, consumoDiarioKg: 3 }
      ],
      leites: [
        {
          id: uid(),
          data: today,
          turno: 'manha',
          litros: 30,
          destino: 'fracionado',
          fracionado: { pequeno: 15, grande: 12, consumo: 3 },
          obs: 'Ordenha da manhã'
        },
        {
          id: uid(),
          data: today,
          turno: 'tarde',
          litros: 22,
          destino: 'queijo_grande',
          fracionado: null,
          obs: 'Ordenha da tarde'
        }
      ],
      vendas: [
        {
          id: uid(),
          data: today,
          quantidade: 18,
          unidade: 'peças',
          valorUnitario: 28.0,
          valorTotal: 504.0,
          cliente: 'Feira da Cidade',
          status: 'pago',
          obs: 'Queijo Minas Frescal'
        }
      ],
      gastos: [
        {
          id: uid(),
          descricao: 'Fubá',
          categoria: 'Insumos / Ração',
          qtdNum: 2,
          unidade: 'sacos',
          quantidade: '2 sacos',
          pesoTotalKg: 100,
          valorUnitario: 95.0,
          valorTotal: 190.0,
          data: today,
          formaPagamento: 'Cartão Mercado Pago',
          status: 'pendente',
          dataVencimento: nextCardDueDate(today, 10)
        },
        {
          id: uid(),
          descricao: 'Embalagens para queijo',
          categoria: 'Embalagens',
          qtdNum: 100,
          unidade: 'un.',
          quantidade: '100 un.',
          valorUnitario: 0.85,
          valorTotal: 85.0,
          data: today,
          formaPagamento: 'Pix',
          status: 'pago',
          dataVencimento: ''
        }
      ],
      racoes: [
        {
          id: uid(),
          data: addDays(today, -8),
          quantidadeKg: 50,
          gastoDiarioKg: 5,
          duracaoDias: 10,
          debitouEstoque: true,
          debitosProdutos: [],
          obs: 'Mistura padrão (5 kg/dia)'
        }
      ],
      lembretes: [
        {
          id: uid(),
          titulo: 'Aplicar Catosal nas vacas',
          data: addDays(today, 1),
          tipo: 'Manejo Animal',
          repetir: 'mensal',
          obs: 'Pela manhã',
          concluido: false,
          concluidoEm: null
        }
      ]
    };
  }

  /* ========================================================================
     Estado da Aplicação e Persistência
     ======================================================================== */
  let state = loadState();
  let activeTab = 'dashboard';
  let selectedMonth = currentMonthStr();

  function normalizeState(raw) {
    const estoqueProdutos = Array.isArray(raw.estoqueProdutos) ? raw.estoqueProdutos : [];
    const oldTotal = typeof raw.estoqueRacaoKg === 'number' && !Number.isNaN(raw.estoqueRacaoKg)
      ? raw.estoqueRacaoKg
      : 0;

    // Migração suave se havia saldo antigo sem produtos individuais
    if (!estoqueProdutos.length && oldTotal > 0) {
      estoqueProdutos.push({
        id: uid(),
        nome: 'Insumos de Ração',
        estoqueKg: oldTotal,
        consumoDiarioKg: 0
      });
    }

    const totalKg = estoqueProdutos.reduce((s, p) => s + (Number(p.estoqueKg) || 0), 0);
    const eq = raw.estoqueQueijos || {};

    return {
      categorias: Array.isArray(raw.categorias) && raw.categorias.length
        ? raw.categorias
        : [...DEFAULT_CATEGORIES],
      estoqueRacaoKg: Number(totalKg.toFixed(2)),
      estoqueProdutos,
      estoqueQueijos: {
        pequeno: typeof eq.pequeno === 'number' && !Number.isNaN(eq.pequeno) ? eq.pequeno : 0,
        grande: typeof eq.grande === 'number' && !Number.isNaN(eq.grande) ? eq.grande : 0
      },
      leites: Array.isArray(raw.leites) ? raw.leites : [],
      vendas: Array.isArray(raw.vendas) ? raw.vendas : [],
      gastos: Array.isArray(raw.gastos) ? raw.gastos : [],
      racoes: Array.isArray(raw.racoes) ? raw.racoes : [],
      consumosRacao: Array.isArray(raw.consumosRacao) ? raw.consumosRacao : [],
      lembretes: Array.isArray(raw.lembretes) ? raw.lembretes : []
    };
  }

  function adjustCheeseStock(pequenoDelta = 0, grandeDelta = 0) {
    if (!state.estoqueQueijos) state.estoqueQueijos = { pequeno: 0, grande: 0 };
    state.estoqueQueijos.pequeno = Math.max(
      0,
      Number(((Number(state.estoqueQueijos.pequeno) || 0) + Number(pequenoDelta || 0)).toFixed(2))
    );
    state.estoqueQueijos.grande = Math.max(
      0,
      Number(((Number(state.estoqueQueijos.grande) || 0) + Number(grandeDelta || 0)).toFixed(2))
    );
  }

  function syncTotalEstoque() {
    const total = state.estoqueProdutos
      .filter((p) => (p.unidade || 'kg') === 'kg')
      .reduce((s, p) => s + (Number(p.estoqueKg) || 0), 0);
    state.estoqueRacaoKg = Number(total.toFixed(2));
  }

  function loadState() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (parsed && typeof parsed === 'object') {
          return normalizeState(parsed);
        }
      }
    } catch (e) {
      console.error('Erro ao carregar dados do localStorage:', e);
    }
    const emptyState = normalizeState({});
    saveState(emptyState, false);
    return emptyState;
  }

  function saveState(nextState = state, triggerCloudSync = true) {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(nextState));
      if (triggerCloudSync) {
        scheduleAutoSheetsSync();
      }
    } catch (e) {
      console.error('Erro ao salvar no localStorage:', e);
      showToast('Não foi possível salvar no navegador.', 'error');
    }
  }

  /* ========================================================================
     Estoque por Produto & Previsão de Término
     ======================================================================== */
  function addProductStock(nome, kgToAdd, consumoDiarioKg = null) {
    const cleanName = (nome || '').trim();
    if (!cleanName || !(kgToAdd > 0)) return;
    const key = cleanName.toLowerCase();
    const existing = state.estoqueProdutos.find((p) => p.nome.trim().toLowerCase() === key);

    if (existing) {
      existing.estoqueKg = Number(((Number(existing.estoqueKg) || 0) + kgToAdd).toFixed(2));
      if (consumoDiarioKg !== null && consumoDiarioKg > 0) {
        existing.consumoDiarioKg = Number(consumoDiarioKg);
      }
    } else {
      state.estoqueProdutos.push({
        id: uid(),
        nome: cleanName,
        estoqueKg: Number(kgToAdd.toFixed(2)),
        consumoDiarioKg: consumoDiarioKg > 0 ? Number(consumoDiarioKg) : 0
      });
    }
    syncTotalEstoque();
  }

  function getProductForecast(p) {
    const kg = Number(p.estoqueKg) || 0;
    const rate = Number(p.consumoDiarioKg) || 0;
    if (kg <= 0) {
      return { diasRestantes: 0, dataFim: todayStr(), status: 'red', acabou: true };
    }
    if (rate > 0) {
      const diasRestantes = Math.floor(kg / rate);
      const dataFim = addDays(todayStr(), diasRestantes);
      const status = diasRestantes <= 3 ? 'red' : diasRestantes <= 7 ? 'yellow' : 'green';
      return { diasRestantes, dataFim, status, acabou: false };
    }
    return null;
  }

  function getLeiteSplits(l) {
    const total = Number(l.litros) || 0;
    if (l.destino === 'fracionado' && l.fracionado) {
      return {
        pequeno: Number(l.fracionado.pequeno) || 0,
        grande: Number(l.fracionado.grande) || 0,
        consumo: Number(l.fracionado.consumo) || 0
      };
    }
    if (l.destino === 'queijo_grande') return { pequeno: 0, grande: total, consumo: 0 };
    if (l.destino === 'consumo_proprio') return { pequeno: 0, grande: 0, consumo: total };
    if (l.destino === 'queijo_pequeno') return { pequeno: total, grande: 0, consumo: 0 };
    return { pequeno: 0, grande: 0, consumo: 0 };
  }

  /* ========================================================================
     Toast Notifications
     ======================================================================== */
  function showToast(message, type = 'default') {
    const container = document.getElementById('toast-container');
    const el = document.createElement('div');
    el.className = `toast ${type}`;
    el.textContent = message;
    container.appendChild(el);
    setTimeout(() => {
      el.style.opacity = '0';
      el.style.transform = 'translateY(-6px)';
      el.style.transition = 'opacity 0.2s ease, transform 0.2s ease';
      setTimeout(() => el.remove(), 220);
    }, 3000);
  }

  /* ========================================================================
     Navegação & Modais
     ======================================================================== */
  function switchTab(tabId) {
    if (!TAB_TITLES[tabId]) return;
    activeTab = tabId;

    document.getElementById('page-title').textContent = TAB_TITLES[tabId];

    document.querySelectorAll('.tab-panel').forEach((p) => {
      p.classList.toggle('active', p.id === `tab-${tabId}`);
    });

    document.querySelectorAll('.nav-item, .bottom-nav-item').forEach((btn) => {
      btn.classList.toggle('active', btn.dataset.tab === tabId);
    });

    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function openModal(modalId) {
    const backdrop = document.getElementById('modal-backdrop');
    backdrop.classList.remove('hidden');
    backdrop.querySelectorAll('.modal').forEach((m) => m.classList.add('hidden'));
    const target = document.getElementById(modalId);
    if (target) {
      target.classList.remove('hidden');
      const firstInput = target.querySelector('input:not([type="hidden"]), select, textarea');
      if (firstInput) setTimeout(() => firstInput.focus(), 50);
    }
  }

  function closeAllModals() {
    const backdrop = document.getElementById('modal-backdrop');
    backdrop.classList.add('hidden');
    backdrop.querySelectorAll('.modal').forEach((m) => m.classList.add('hidden'));
  }

  /* ========================================================================
     Cálculos Auxiliares & Alertas
     ======================================================================== */
  function getLatestFeedBatch() {
    if (!state.racoes.length) return null;
    return [...state.racoes].sort((a, b) => b.data.localeCompare(a.data))[0];
  }

  function getMissingIngredientsForBatch(batch) {
    if (!batch || !Array.isArray(batch.debitosProdutos) || !batch.debitosProdutos.length) return [];
    const missing = [];
    batch.debitosProdutos.forEach((d) => {
      const prod = state.estoqueProdutos.find((p) => p.id === d.produtoId);
      const needed = Number(d.kg) || 0;
      if (prod && needed > 0) {
        const avail = Number(prod.estoqueKg) || 0;
        if (avail < needed) {
          missing.push({
            nome: prod.nome,
            precisaKg: needed,
            temKg: avail,
            faltaKg: Number((needed - avail).toFixed(2))
          });
        }
      }
    });
    return missing;
  }

  function parseCardInfo(gasto) {
    const fp = String(gasto.formaPagamento || '');
    if (!fp.toLowerCase().includes('cartão') && !fp.toLowerCase().includes('cartao')) {
      return null;
    }
    let cardName = 'Cartão';
    if (fp.toLowerCase().includes('bradesco')) cardName = 'Cartão Bradesco (Dia 8)';
    else if (fp.toLowerCase().includes('mercado pago')) cardName = 'Cartão Mercado Pago (Dia 10)';
    else cardName = fp.split('(')[0].trim();

    let parcelas = Number(gasto.parcelas) || 0;
    if (!parcelas) {
      const m = fp.match(/(\d+)\s*x/i);
      parcelas = m ? parseInt(m[1], 10) : 1;
    }
    return { cardName, parcelas: Math.max(1, parcelas) };
  }

  function getUpcomingAlerts() {
    const items = [];

    // 1. Previsão da batida de ração (aviso 2 dias antes + aviso 3 dias antes se faltar insumo)
    const latestFeed = getLatestFeedBatch();
    if (latestFeed) {
      const calc = computeBatchConsumption(latestFeed);
      const nextDate = calc.dataFim;
      const diff = diffDaysFromToday(nextDate);
      const missing = getMissingIngredientsForBatch(latestFeed);

      // Aviso 3 dias antes se faltar algum insumo (dizendo exatamente qual insumo precisa!)
      if (missing.length > 0 && diff <= 3) {
        const listaFalta = missing
          .map((m) => `${m.nome} (faltam ${formatNumber(m.faltaKg)} kg)`)
          .join(', ');
        items.push({
          kind: 'racao-insumo',
          title: `Falta insumo p/ batida de ${formatDateBR(nextDate)}`,
          date: addDays(nextDate, -3),
          diff: diff - 3,
          subtitle: `Comprar antes: ${listaFalta}`,
          badge: {
            status: diff <= 1 ? 'red' : 'yellow',
            pillClass: diff <= 1 ? 'pill-coral' : 'pill-amber',
            label: 'Falta insumo'
          }
        });
      }

      // Aviso 2 dias antes para preparar a batida
      if (diff <= 2) {
        items.push({
          kind: 'racao',
          title: `Preparar batida de ração (prevista ${formatDateBR(nextDate)})`,
          date: nextDate,
          diff,
          subtitle: `Aviso 2 dias antes • Restam ${formatNumber(calc.restanteKg)} kg de ração pronta`,
          badge: getRelativeDayBadge(diff)
        });
      } else if (diff <= 7) {
        items.push({
          kind: 'racao',
          title: 'Próxima batida de ração',
          date: nextDate,
          diff,
          subtitle: `Restam ${formatNumber(calc.restanteKg)} kg (${formatNumber(calc.rate)} kg/dia)`,
          badge: getRelativeDayBadge(diff)
        });
      }
    }

    // 2. Produtos do estoque que vão acabar nos próximos 7 dias (ou já acabaram)
    state.estoqueProdutos.forEach((p) => {
      const f = getProductForecast(p);
      if (f && f.diasRestantes <= 7) {
        const subtitle = f.acabou
          ? 'Estoque zerado — precisa comprar!'
          : `Restam ${formatNumber(p.estoqueKg)} kg (${formatNumber(p.consumoDiarioKg)} kg/dia) — acaba em ${formatDateBR(f.dataFim)}`;
        items.push({
          kind: 'estoque',
          title: `Estoque: ${p.nome}`,
          date: f.dataFim,
          diff: f.diasRestantes,
          subtitle,
          badge: f.acabou
            ? { status: 'red', pillClass: 'pill-coral', label: 'Zerado' }
            : getRelativeDayBadge(f.diasRestantes)
        });
      }
    });

    // 3. Lembretes pendentes nos próximos 7 dias (ou atrasados)
    state.lembretes
      .filter((l) => !l.concluido)
      .forEach((l) => {
        const diff = diffDaysFromToday(l.data);
        if (diff <= 7) {
          items.push({
            kind: 'lembrete',
            id: l.id,
            title: l.titulo,
            date: l.data,
            diff,
            subtitle: `${l.tipo}${l.obs ? ' • ' + l.obs : ''}`,
            badge: getRelativeDayBadge(diff)
          });
        }
      });

    // 4. Gastos/Faturas pendentes usando a Data de Vencimento
    state.gastos
      .filter((g) => g.status === 'pendente')
      .forEach((g) => {
        const dueDate = g.dataVencimento || g.data;
        const diff = diffDaysFromToday(dueDate);
        if (diff <= 7) {
          const pag = g.formaPagamento ? `${g.formaPagamento} • ` : '';
          items.push({
            kind: 'gasto',
            id: g.id,
            title: `Pagar: ${g.descricao}`,
            date: dueDate,
            diff,
            subtitle: `${pag}${formatCurrency(g.valorTotal)}`,
            badge: getRelativeDayBadge(diff)
          });
        }
      });

    items.sort((a, b) => a.diff - b.diff);
    return items;
  }

  function summarizeQuantities(vendas) {
    let pecas = 0;
    let kg = 0;
    vendas.forEach((v) => {
      if (v.unidade === 'kg') kg += Number(v.quantidade) || 0;
      else pecas += Number(v.quantidade) || 0;
    });

    const parts = [];
    if (pecas > 0) parts.push(`${formatNumber(pecas)} ${pecas === 1 ? 'peça' : 'peças'}`);
    if (kg > 0) parts.push(`${formatNumber(kg)} kg`);
    return parts.length ? parts.join(' e ') : '0 peças';
  }

  /* ========================================================================
     Renderização Geral
     ======================================================================== */
  function formatMonthPill(monthStr) {
    const [y, m] = monthStr.split('-').map(Number);
    return `${MONTH_NAMES_FULL[(m || 1) - 1]} ${y}`;
  }

  function ensureAutoDailyFeedLogs() {
    const latest = getLatestFeedBatch();
    if (!latest) return;
    if (!Array.isArray(state.consumosRacao)) state.consumosRacao = [];

    const rate = Number(latest.gastoDiarioKg) || Number((latest.quantidadeKg / Math.max(1, latest.duracaoDias)).toFixed(2)) || 5;
    const half = Number((rate / 2).toFixed(2));
    const today = todayStr();

    let changed = false;
    let cursor = addDays(latest.data, 1);
    let guard = 0;

    while (cursor <= today && guard < 120) {
      const exists = state.consumosRacao.some((c) => c.data === cursor);
      if (!exists) {
        state.consumosRacao.push({
          id: uid(),
          data: cursor,
          manhaKg: half,
          tardeKg: half,
          obs: 'Preenchimento diário automático',
          auto: true
        });
        changed = true;
      }
      cursor = addDays(cursor, 1);
      guard += 1;
    }

    if (changed) {
      saveState(state, true);
    }
  }

  function renderAll() {
    ensureAutoDailyFeedLogs();
    const monthLabelEl = document.getElementById('global-month-label');
    if (monthLabelEl) monthLabelEl.textContent = formatMonthPill(selectedMonth);
    syncCategorySelects();
    renderAlertBadges();
    renderDashboard();
    renderLeite();
    renderVendas();
    renderGastos();
    renderRacaoELembretes();
  }

  function renderAlertBadges() {
    const urgentCount = getUpcomingAlerts().filter((a) => a.diff <= 3).length;
    const sb = document.getElementById('sidebar-alert-badge');
    const bb = document.getElementById('bottom-alert-badge');
    [sb, bb].forEach((el) => {
      if (urgentCount > 0) {
        el.textContent = urgentCount;
        el.classList.remove('hidden');
      } else {
        el.classList.add('hidden');
      }
    });
  }

  function syncCategorySelects() {
    const filterSel = document.getElementById('gastos-filter-category');
    const formSel = document.getElementById('gasto-categoria');
    const prevFilter = filterSel.value || 'all';
    const prevForm = formSel.value || state.categorias[0];

    filterSel.innerHTML = '<option value="all">Todas as categorias</option>' +
      state.categorias.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join('');
    filterSel.value = state.categorias.includes(prevFilter) ? prevFilter : 'all';

    formSel.innerHTML = state.categorias
      .map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`)
      .join('');
    if (state.categorias.includes(prevForm)) {
      formSel.value = prevForm;
    }
  }

  /* ========================================================================
     ABA 1: VISÃO GERAL (DASHBOARD)
     ======================================================================== */
  function renderAlertItemHtml(a) {
    return `
      <div class="alert-item status-${a.badge.status}">
        <div>
          <div class="alert-title">${escapeHtml(a.title)}</div>
          <div class="alert-meta">${formatDateBR(a.date)} • ${escapeHtml(a.subtitle)}</div>
        </div>
        <span class="pill ${a.badge.pillClass}">${escapeHtml(a.badge.label)}</span>
      </div>
    `;
  }

  function renderDashboard() {
    const alerts = getUpcomingAlerts();
    const alertsEl = document.getElementById('dashboard-alerts-list');
    const verMaisBtn = document.getElementById('btn-ver-mais-alertas');

    if (!alerts.length) {
      alertsEl.innerHTML = `
        <div class="alert-empty">
          <span>✓</span>
          <span>Tudo em dia! Nenhum compromisso, estoque ou vencimento pendente nos próximos 7 dias.</span>
        </div>
      `;
      verMaisBtn.textContent = 'Ver agenda →';
    } else {
      // Mostra apenas 1 alerta (o mais urgente/próximo) no Início
      alertsEl.innerHTML = renderAlertItemHtml(alerts[0]);
      const extra = alerts.length - 1;
      verMaisBtn.textContent = extra > 0
        ? `Visualizar mais (+${extra}) →`
        : 'Visualizar mais →';
    }

    const monthVendas = state.vendas.filter((v) => v.data.startsWith(selectedMonth));
    const monthGastos = state.gastos.filter((g) => g.data.startsWith(selectedMonth));
    const monthLeites = state.leites.filter((l) => l.data.startsWith(selectedMonth));

    const totalVendas = monthVendas.reduce((s, v) => s + (Number(v.valorTotal) || 0), 0);
    const totalReceber = monthVendas
      .filter((v) => v.status === 'pendente')
      .reduce((s, v) => s + (Number(v.valorTotal) || 0), 0);
    const totalGastos = monthGastos.reduce((s, g) => s + (Number(g.valorTotal) || 0), 0);
    const saldo = totalVendas - totalGastos;
    const totalLeite = monthLeites.reduce((s, l) => s + (Number(l.litros) || 0), 0);

    document.getElementById('kpi-vendas-valor').textContent = formatCurrency(totalVendas);
    const qtdTxt = summarizeQuantities(monthVendas);
    document.getElementById('kpi-vendas-qtd').textContent =
      totalReceber > 0
        ? `${qtdTxt} vendidas • ${formatCurrency(totalReceber)} a receber`
        : `${qtdTxt} vendidas no mês`;

    document.getElementById('kpi-gastos-valor').textContent = formatCurrency(totalGastos);
    const gastosPendentes = monthGastos.filter((g) => g.status === 'pendente').length;
    document.getElementById('kpi-gastos-meta').textContent =
      gastosPendentes > 0
        ? `${monthGastos.length} lançamento(s) • ${gastosPendentes} pendente(s)`
        : `${monthGastos.length} lançamento(s) no mês`;

    const saldoCard = document.getElementById('kpi-saldo-card');
    const saldoIcon = document.getElementById('kpi-saldo-icon');
    document.getElementById('kpi-saldo-valor').textContent = formatCurrency(saldo);
    saldoCard.classList.toggle('positive', saldo >= 0);
    saldoCard.classList.toggle('negative', saldo < 0);
    saldoIcon.className = `kpi-icon ${saldo >= 0 ? 'green' : 'coral'}`;
    document.getElementById('kpi-saldo-meta').textContent =
      saldo >= 0
        ? `Lucro positivo em ${formatMonthLabel(selectedMonth)}`
        : `Gastos superaram vendas em ${formatMonthLabel(selectedMonth)}`;

    document.getElementById('kpi-leite-valor').textContent = `${formatNumber(totalLeite)} L`;
    const diasLeite = new Set(monthLeites.map((l) => l.data)).size;
    document.getElementById('kpi-leite-meta').textContent =
      diasLeite > 0
        ? `${monthLeites.length} tirada(s) • média ${formatNumber(totalLeite / diasLeite)} L/dia`
        : '0 tiradas no mês';

    renderCardInvoices();
    renderBarChart();
    renderDonutChart(monthGastos);
  }

  function renderCardInvoices() {
    const container = document.getElementById('dashboard-invoices-list');
    const byCard = {};

    state.gastos
      .filter((g) => g.status === 'pendente')
      .forEach((g) => {
        const info = parseCardInfo(g);
        if (!info) return;

        const firstDue = g.dataVencimento || g.data;
        const parcelaVal = (Number(g.valorTotal) || 0) / info.parcelas;

        if (!byCard[info.cardName]) byCard[info.cardName] = {};

        for (let i = 0; i < info.parcelas; i++) {
          const dueDate = addMonthsToDate(firstDue, i);
          const monthKey = dueDate.slice(0, 7); // YYYY-MM
          if (!byCard[info.cardName][monthKey]) {
            byCard[info.cardName][monthKey] = {
              dueDate,
              total: 0,
              count: 0
            };
          }
          byCard[info.cardName][monthKey].total += parcelaVal;
          byCard[info.cardName][monthKey].count += 1;
        }
      });

    const cardNames = Object.keys(byCard).sort();
    if (!cardNames.length) {
      container.innerHTML = `<div class="chart-empty" style="padding:18px;">Nenhuma fatura de cartão pendente no momento.</div>`;
      return;
    }

    container.innerHTML = cardNames.map((cardName) => {
      const monthsObj = byCard[cardName];
      const sortedMonths = Object.keys(monthsObj).sort();
      const cardTotal = sortedMonths.reduce((s, mk) => s + monthsObj[mk].total, 0);

      const monthsHtml = sortedMonths.map((mk) => {
        const m = monthsObj[mk];
        return `
          <div class="invoice-month-box">
            <span class="invoice-month-name">${escapeHtml(formatMonthLabel(mk))}</span>
            <span class="invoice-month-val">${formatCurrency(m.total)}</span>
            <span class="invoice-month-meta">Vence ${formatDateBR(m.dueDate)} • ${m.count} ${m.count === 1 ? 'lançamento' : 'lançamentos'}</span>
          </div>
        `;
      }).join('');

      return `
        <div class="invoice-card-group">
          <div class="invoice-card-title">
            <span>💳 ${escapeHtml(cardName)}</span>
            <span class="pill pill-coral">Total a pagar: ${formatCurrency(cardTotal)}</span>
          </div>
          <div class="invoice-months-row">${monthsHtml}</div>
        </div>
      `;
    }).join('');
  }

  function renderBarChart() {
    const container = document.getElementById('chart-bar-container');
    const months = [];
    for (let i = 5; i >= 0; i--) {
      const mStr = shiftMonthStr(selectedMonth, -i);
      const [y, m] = mStr.split('-').map(Number);
      const vendas = state.vendas
        .filter((v) => v.data.startsWith(mStr))
        .reduce((s, v) => s + (Number(v.valorTotal) || 0), 0);
      const gastos = state.gastos
        .filter((g) => g.data.startsWith(mStr))
        .reduce((s, g) => s + (Number(g.valorTotal) || 0), 0);
      months.push({
        key: mStr,
        label: `${MONTH_NAMES_SHORT[m - 1]}/${String(y).slice(2)}`,
        vendas,
        gastos,
        isSelected: mStr === selectedMonth
      });
    }

    const maxVal = Math.max(100, ...months.flatMap((m) => [m.vendas, m.gastos]));
    const W = 520;
    const H = 225;
    const padL = 56;
    const padR = 14;
    const padT = 22;
    const padB = 34;
    const plotW = W - padL - padR;
    const plotH = H - padT - padB;
    const groupW = plotW / months.length;
    const barW = Math.min(22, groupW * 0.3);

    const gridLines = [0, 0.25, 0.5, 0.75, 1].map((t) => {
      const y = padT + plotH * (1 - t);
      const val = Math.round(maxVal * t);
      return `
        <line x1="${padL}" y1="${y}" x2="${W - padR}" y2="${y}" stroke="#e2e8f0" stroke-dasharray="${t === 0 ? '' : '3 3'}" />
        <text x="${padL - 8}" y="${y + 4}" text-anchor="end" font-size="10.5" fill="#64748b">R$${val >= 1000 ? (val / 1000).toFixed(1) + 'k' : val}</text>
      `;
    }).join('');

    const bars = months.map((m, idx) => {
      const cx = padL + groupW * idx + groupW / 2;
      const vH = (m.vendas / maxVal) * plotH;
      const gH = (m.gastos / maxVal) * plotH;
      const vY = padT + plotH - vH;
      const gY = padT + plotH - gH;

      const highlightBg = m.isSelected
        ? `<rect x="${cx - groupW * 0.44}" y="${padT - 6}" width="${groupW * 0.88}" height="${plotH + 34}" rx="8" fill="#f1f5f9" />`
        : '';

      return `
        ${highlightBg}
        <rect x="${cx - barW - 2}" y="${vY}" width="${barW}" height="${Math.max(2, vH)}" rx="4" fill="#15803d" opacity="${m.isSelected ? '1' : '0.78'}">
          <title>${m.label} — Vendas: ${formatCurrency(m.vendas)}</title>
        </rect>
        <rect x="${cx + 2}" y="${gY}" width="${barW}" height="${Math.max(2, gH)}" rx="4" fill="#e11d48" opacity="${m.isSelected ? '1' : '0.78'}">
          <title>${m.label} — Gastos: ${formatCurrency(m.gastos)}</title>
        </rect>
        <text x="${cx}" y="${H - 12}" text-anchor="middle" font-size="11" font-weight="${m.isSelected ? '700' : '500'}" fill="${m.isSelected ? '#0f172a' : '#64748b'}">${m.label}</text>
      `;
    }).join('');

    container.innerHTML = `
      <svg viewBox="0 0 ${W} ${H}" role="img" aria-label="Gráfico comparativo de Entradas e Saídas">
        ${gridLines}
        ${bars}
      </svg>
    `;
  }

  function renderDonutChart(monthGastos) {
    const container = document.getElementById('chart-donut-container');
    document.getElementById('chart-donut-subtitle').textContent = `Distribuição em ${formatMonthLabel(selectedMonth)}`;

    if (!monthGastos.length) {
      container.innerHTML = `<div class="chart-empty">Nenhum gasto registrado em ${escapeHtml(formatMonthLabel(selectedMonth))}.</div>`;
      return;
    }

    const totalsByCat = {};
    monthGastos.forEach((g) => {
      const cat = g.categoria || 'Outros Gastos';
      totalsByCat[cat] = (totalsByCat[cat] || 0) + (Number(g.valorTotal) || 0);
    });

    const entries = Object.entries(totalsByCat)
      .map(([name, value]) => ({ name, value }))
      .sort((a, b) => b.value - a.value);

    const total = entries.reduce((s, e) => s + e.value, 0);
    const radius = 64;
    const circumference = 2 * Math.PI * radius;
    let offset = 0;

    const slices = entries.map((entry, idx) => {
      const color = CATEGORY_COLORS[idx % CATEGORY_COLORS.length];
      const pct = total > 0 ? entry.value / total : 0;
      const dash = pct * circumference;
      const slice = `
        <circle
          cx="85" cy="85" r="${radius}"
          fill="transparent"
          stroke="${color}"
          stroke-width="26"
          stroke-dasharray="${dash} ${circumference - dash}"
          stroke-dashoffset="${-offset}"
          transform="rotate(-90 85 85)"
        >
          <title>${escapeHtml(entry.name)}: ${formatCurrency(entry.value)} (${Math.round(pct * 100)}%)</title>
        </circle>
      `;
      offset += dash;
      return slice;
    }).join('');

    const legend = entries.map((entry, idx) => {
      const color = CATEGORY_COLORS[idx % CATEGORY_COLORS.length];
      const pct = total > 0 ? Math.round((entry.value / total) * 100) : 0;
      return `
        <div class="donut-legend-item">
          <div class="donut-legend-left">
            <span class="donut-color" style="background:${color}"></span>
            <span class="donut-cat-name" title="${escapeHtml(entry.name)}">${escapeHtml(entry.name)} (${pct}%)</span>
          </div>
          <span class="donut-cat-val">${formatCurrency(entry.value)}</span>
        </div>
      `;
    }).join('');

    container.innerHTML = `
      <div class="donut-svg-wrap">
        <svg viewBox="0 0 170 170" role="img" aria-label="Gráfico de gastos por categoria">
          <circle cx="85" cy="85" r="${radius}" fill="transparent" stroke="#f1f5f9" stroke-width="26" />
          ${slices}
          <text x="85" y="81" text-anchor="middle" font-size="11" fill="#64748b">Total</text>
          <text x="85" y="99" text-anchor="middle" font-size="13.5" font-weight="800" fill="#0f172a">${formatCurrency(total)}</text>
        </svg>
      </div>
      <div class="donut-legend">${legend}</div>
    `;
  }

  /* ========================================================================
     ABA 2: TIRADAS DE LEITE
     ======================================================================== */
  function renderLeite() {
    const period = document.getElementById('leite-filter-period').value;
    const turnoFilter = document.getElementById('leite-filter-turno').value;

    const filtered = state.leites
      .filter((l) => (period === 'month' ? l.data.startsWith(selectedMonth) : true))
      .filter((l) => (turnoFilter === 'all' ? true : l.turno === turnoFilter))
      .sort((a, b) => b.data.localeCompare(a.data) || (a.turno === 'manha' ? -1 : 1));

    const totalLitros = filtered.reduce((s, l) => s + (Number(l.litros) || 0), 0);
    const totalManha = filtered.filter((l) => l.turno === 'manha').reduce((s, l) => s + (Number(l.litros) || 0), 0);
    const totalTarde = filtered.filter((l) => l.turno === 'tarde').reduce((s, l) => s + (Number(l.litros) || 0), 0);
    const uniqueDays = new Set(filtered.map((l) => l.data)).size;
    const mediaDia = uniqueDays > 0 ? totalLitros / uniqueDays : 0;

    let totPequeno = 0;
    let totGrande = 0;
    let totConsumo = 0;
    filtered.forEach((l) => {
      const sp = getLeiteSplits(l);
      totPequeno += sp.pequeno;
      totGrande += sp.grande;
      totConsumo += sp.consumo;
    });

    document.getElementById('leite-stat-total').textContent = `${formatNumber(totalLitros)} L`;
    document.getElementById('leite-stat-media').textContent = `${formatNumber(mediaDia)} L/dia`;
    document.getElementById('leite-stat-manha').textContent = `${formatNumber(totalManha)} L`;
    document.getElementById('leite-stat-tarde').textContent = `${formatNumber(totalTarde)} L`;
    document.getElementById('leite-dest-pequeno').textContent = `${formatNumber(totPequeno)} L`;
    document.getElementById('leite-dest-grande').textContent = `${formatNumber(totGrande)} L`;
    document.getElementById('leite-dest-consumo').textContent = `${formatNumber(totConsumo)} L`;

    const listEl = document.getElementById('leite-list');
    if (!filtered.length) {
      listEl.innerHTML = `
        <div class="empty-state">
          <strong>Nenhuma tirada de leite registrada</strong>
          <p>Clique em "+ Registrar Tirada de Leite" para anotar a produção da manhã e da tarde e o destino do leite.</p>
        </div>
      `;
      return;
    }

    const byDate = {};
    filtered.forEach((l) => {
      if (!byDate[l.data]) byDate[l.data] = [];
      byDate[l.data].push(l);
    });

    const sortedDates = Object.keys(byDate).sort((a, b) => b.localeCompare(a));

    listEl.innerHTML = sortedDates.map((dateStr) => {
      const items = byDate[dateStr].sort((a, b) => (a.turno === 'manha' ? -1 : 1));
      const dayTotal = items.reduce((s, i) => s + (Number(i.litros) || 0), 0);

      const rowsHtml = items.map((item) => {
        const isManha = item.turno === 'manha';
        let destinoHtml = '';
        if (item.destino === 'fracionado' && item.fracionado) {
          const parts = [];
          if (item.fracionado.pequeno > 0) parts.push(`🧀 Queijo Peq: ${formatNumber(item.fracionado.pequeno)} L`);
          if (item.fracionado.grande > 0) parts.push(`🧀 Queijo Grd: ${formatNumber(item.fracionado.grande)} L`);
          if (item.fracionado.consumo > 0) parts.push(`🥛 Consumo: ${formatNumber(item.fracionado.consumo)} L`);
          destinoHtml = `<span class="pill pill-green">${parts.join(' • ') || 'Fracionado'}</span>`;
        } else if (item.destino && DESTINO_LABELS[item.destino]) {
          destinoHtml = `<span class="pill pill-green">${DESTINO_LABELS[item.destino]}</span>`;
        }

        let queijosBadge = '';
        if (item.queijosFeitos) {
          const qp = [];
          if (item.queijosFeitos.pequeno > 0) qp.push(`+${formatNumber(item.queijosFeitos.pequeno)} Peq.`);
          if (item.queijosFeitos.grande > 0) qp.push(`+${formatNumber(item.queijosFeitos.grande)} Grd.`);
          if (qp.length) {
            queijosBadge = `<span class="pill pill-gray">📦 Estoque: ${qp.join(' / ')}</span>`;
          }
        }

        return `
          <div class="milk-turno-row">
            <div class="milk-turno-info">
              <span class="pill ${isManha ? 'pill-amber' : 'pill-blue'}">${isManha ? '☀️ Manhã' : '🌇 Tarde'}</span>
              <span class="milk-turno-litros">${formatNumber(item.litros)} L</span>
              ${destinoHtml}
              ${queijosBadge}
              ${item.obs ? `<span class="record-obs">— ${escapeHtml(item.obs)}</span>` : ''}
            </div>
            <div class="record-actions">
              <button class="btn btn-outline btn-sm" data-action="edit-leite" data-id="${item.id}" type="button">Editar</button>
              <button class="btn btn-danger-outline btn-sm" data-action="delete-leite" data-id="${item.id}" type="button">Excluir</button>
            </div>
          </div>
        `;
      }).join('');

      return `
        <article class="milk-day-card">
          <div class="milk-day-header">
            <span class="milk-day-date">📅 ${formatDateBR(dateStr)}</span>
            <span class="milk-day-total">Total do dia: ${formatNumber(dayTotal)} L</span>
          </div>
          <div class="milk-turnos-list">${rowsHtml}</div>
        </article>
      `;
    }).join('');
  }

  /* ========================================================================
     ABA 3: VENDAS DE QUEIJOS
     ======================================================================== */
  function renderVendas() {
    // Atualiza o card de Estoque de Queijos Prontos
    const eq = state.estoqueQueijos || { pequeno: 0, grande: 0 };
    document.getElementById('estoque-queijo-peq').textContent = `${formatNumber(eq.pequeno)} ${eq.pequeno === 1 ? 'peça' : 'peças'}`;
    document.getElementById('estoque-queijo-grd').textContent = `${formatNumber(eq.grande)} ${eq.grande === 1 ? 'peça' : 'peças'}`;

    const period = document.getElementById('vendas-filter-period').value;
    const statusFilter = document.getElementById('vendas-filter-status').value;
    const query = (document.getElementById('vendas-filter-search').value || '').trim().toLowerCase();

    const filtered = state.vendas
      .filter((v) => (period === 'month' ? v.data.startsWith(selectedMonth) : true))
      .filter((v) => {
        const tipoSaida = v.tipoSaida || 'venda';
        if (statusFilter === 'all') return true;
        if (statusFilter === 'doacao') return tipoSaida === 'doacao';
        if (statusFilter === 'amostra') return tipoSaida === 'amostra';
        return tipoSaida === 'venda' && v.status === statusFilter;
      })
      .filter((v) => {
        if (!query) return true;
        return (
          (v.cliente || '').toLowerCase().includes(query) ||
          (v.obs || '').toLowerCase().includes(query)
        );
      })
      .sort((a, b) => b.data.localeCompare(a.data));

    const apenasVendas = filtered.filter((v) => (v.tipoSaida || 'venda') === 'venda');
    const doacoesAmostras = filtered.filter((v) => (v.tipoSaida || 'venda') !== 'venda');

    const totalValor = apenasVendas.reduce((s, v) => s + (Number(v.valorTotal) || 0), 0);
    const totalPendente = apenasVendas
      .filter((v) => v.status === 'pendente')
      .reduce((s, v) => s + (Number(v.valorTotal) || 0), 0);

    document.getElementById('vendas-stat-total').textContent = formatCurrency(totalValor);
    const qtdVendidaTxt = summarizeQuantities(apenasVendas);
    document.getElementById('vendas-stat-qtd').textContent = doacoesAmostras.length
      ? `${qtdVendidaTxt} (+${summarizeQuantities(doacoesAmostras)} doação/amostra)`
      : qtdVendidaTxt;
    document.getElementById('vendas-stat-pendente').textContent = formatCurrency(totalPendente);

    const listEl = document.getElementById('vendas-list');
    if (!filtered.length) {
      listEl.innerHTML = `
        <div class="empty-state">
          <strong>Nenhum registro encontrado</strong>
          <p>Clique em "+ Nova Venda" para registrar vendas, doações ou amostras de queijos.</p>
        </div>
      `;
      return;
    }

    listEl.innerHTML = filtered.map((v) => {
      const tipoSaida = v.tipoSaida || 'venda';
      const isVenda = tipoSaida === 'venda';
      const isPago = v.status === 'pago';
      const unitTxt = isVenda && v.valorUnitario ? `${formatCurrency(v.valorUnitario)} / ${v.unidade === 'kg' ? 'kg' : 'peça'}` : '';
      const tipoLabel = v.tipoQueijo === 'grande' ? '🧀 Queijo Grande' : v.tipoQueijo === 'pequeno' ? '🧀 Queijo Pequeno' : '';
      const statusBadge = tipoSaida === 'doacao'
        ? '<span class="pill pill-blue">🎁 Doação</span>'
        : tipoSaida === 'amostra'
          ? '<span class="pill pill-amber">🧀 Amostra</span>'
          : `<span class="pill ${isPago ? 'pill-green' : 'pill-amber'}">${isPago ? 'Pago' : 'A Receber'}</span>`;
      const priceHtml = isVenda
        ? `<div class="record-price green">${formatCurrency(v.valorTotal)}</div>${unitTxt ? `<div class="record-unit-price">${unitTxt}</div>` : ''}`
        : `<div class="record-price" style="color:var(--text-muted);">${tipoSaida === 'doacao' ? 'Doação' : 'Amostra'}</div>`;

      return `
        <article class="record-card">
          <div class="record-main">
            <div class="record-top-line">
              <span class="record-title">${formatNumber(v.quantidade)} ${escapeHtml(v.unidade || 'peças')} ${tipoLabel ? '— ' + tipoLabel : 'de queijo'}</span>
              ${statusBadge}
              ${v.abateuEstoque ? '<span class="pill pill-gray">Abatido do estoque</span>' : ''}
            </div>
            <div class="record-meta">
              <span>📅 ${formatDateBR(v.data)}</span>
              ${v.cliente ? `<span>👤 ${escapeHtml(v.cliente)}</span>` : ''}
            </div>
            ${v.obs ? `<div class="record-obs">${escapeHtml(v.obs)}</div>` : ''}
          </div>
          <div class="record-right">
            <div class="record-amount">
              ${priceHtml}
            </div>
            <div class="record-actions">
              ${isVenda && !isPago ? `<button class="btn btn-green btn-sm" data-action="mark-venda-pago" data-id="${v.id}" type="button" title="Marcar como Pago">✓ Pago</button>` : ''}
              <button class="btn btn-outline btn-sm" data-action="edit-venda" data-id="${v.id}" type="button">Editar</button>
              <button class="btn btn-danger-outline btn-sm" data-action="delete-venda" data-id="${v.id}" type="button" aria-label="Excluir venda">Excluir</button>
            </div>
          </div>
        </article>
      `;
    }).join('');
  }

  /* ========================================================================
     ABA 4: COMPRAS E GASTOS
     ======================================================================== */
  function renderGastos() {
    const period = document.getElementById('gastos-filter-period').value;
    const catFilter = document.getElementById('gastos-filter-category').value;
    const statusFilter = document.getElementById('gastos-filter-status').value;

    const filtered = state.gastos
      .filter((g) => (period === 'month' ? g.data.startsWith(selectedMonth) : true))
      .filter((g) => (catFilter === 'all' ? true : g.categoria === catFilter))
      .filter((g) => (statusFilter === 'all' ? true : g.status === statusFilter))
      .sort((a, b) => b.data.localeCompare(a.data));

    const totalValor = filtered.reduce((s, g) => s + (Number(g.valorTotal) || 0), 0);
    const totalPendente = filtered
      .filter((g) => g.status === 'pendente')
      .reduce((s, g) => s + (Number(g.valorTotal) || 0), 0);

    document.getElementById('gastos-stat-total').textContent = formatCurrency(totalValor);
    document.getElementById('gastos-stat-count').textContent = `${filtered.length} ${filtered.length === 1 ? 'item' : 'itens'}`;
    document.getElementById('gastos-stat-pendente').textContent = formatCurrency(totalPendente);

    const listEl = document.getElementById('gastos-list');
    if (!filtered.length) {
      listEl.innerHTML = `
        <div class="empty-state">
          <strong>Nenhum gasto encontrado</strong>
          <p>Clique em "+ Novo Gasto / Compra" ou altere os filtros acima.</p>
        </div>
      `;
      return;
    }

    listEl.innerHTML = filtered.map((g) => {
      const isPago = g.status === 'pago';
      const unitInfo = g.valorUnitario && g.qtdNum
        ? `${formatNumber(g.qtdNum)} ${escapeHtml(g.unidade || 'un.')} × ${formatCurrency(g.valorUnitario)}`
        : (g.quantidade ? escapeHtml(g.quantidade) : '');
      const pesoBadge = g.pesoTotalKg ? `<span class="pill pill-green">+${formatNumber(g.pesoTotalKg)} kg estoque</span>` : '';
      return `
        <article class="record-card">
          <div class="record-main">
            <div class="record-top-line">
              <span class="record-title">${escapeHtml(g.descricao)}</span>
              <span class="pill pill-gray">${escapeHtml(g.categoria)}</span>
              ${g.formaPagamento ? `<span class="pill pill-blue">${escapeHtml(g.formaPagamento)}</span>` : ''}
              <span class="pill ${isPago ? 'pill-green' : 'pill-coral'}">${isPago ? 'Pago' : 'Pendente'}</span>
              ${pesoBadge}
            </div>
            <div class="record-meta">
              <span>📅 Compra: ${formatDateBR(g.data)}</span>
              ${!isPago && g.dataVencimento ? `<span>⏰ Vence: <strong>${formatDateBR(g.dataVencimento)}</strong></span>` : ''}
              ${unitInfo ? `<span>📦 ${unitInfo}</span>` : ''}
            </div>
            ${g.obs ? `<div class="record-obs">${escapeHtml(g.obs)}</div>` : ''}
          </div>
          <div class="record-right">
            <div class="record-amount">
              <div class="record-price coral">${formatCurrency(g.valorTotal)}</div>
            </div>
            <div class="record-actions">
              ${!isPago ? `<button class="btn btn-green btn-sm" data-action="mark-gasto-pago" data-id="${g.id}" type="button">✓ Pago</button>` : ''}
              <button class="btn btn-outline btn-sm" data-action="edit-gasto" data-id="${g.id}" type="button">Editar</button>
              <button class="btn btn-danger-outline btn-sm" data-action="delete-gasto" data-id="${g.id}" type="button">Excluir</button>
            </div>
          </div>
        </article>
      `;
    }).join('');
  }

  /* ========================================================================
     ABA 5: ESTOQUE POR PRODUTO, BATIDAS E LEMBRETES
     ======================================================================== */
  function renderRacaoELembretes() {
    renderStockCard();
    renderFeedSection();
    renderRemindersSection();
  }

  function renderStockCard() {
    syncTotalEstoque();
    const el = document.getElementById('feed-stock-card');
    const kg = Number(state.estoqueRacaoKg) || 0;
    const statusClass = kg <= 0 ? 'empty' : kg <= 50 ? 'low' : '';
    const statusPill = kg <= 0
      ? '<span class="pill pill-coral">Estoque zerado</span>'
      : kg <= 50
        ? '<span class="pill pill-amber">Estoque baixo</span>'
        : '<span class="pill pill-green">Estoque em dia</span>';

    el.className = `card stock-card ${statusClass}`;
    el.innerHTML = `
      <div>
        <div class="record-top-line" style="margin-bottom:6px;">
          <span class="kpi-label">Total em Estoque (${state.estoqueProdutos.length} ${state.estoqueProdutos.length === 1 ? 'produto' : 'produtos'})</span>
          ${statusPill}
        </div>
        <div class="stock-value">${formatNumber(kg)} kg</div>
        <p class="card-subtitle" style="margin-top:4px;">Entra automaticamente ao comprar Insumos/Ração e debita a cada batida.</p>
      </div>
    `;

    // Lista de produtos individuais com previsão de término
    const prodListEl = document.getElementById('stock-products-list');
    if (!state.estoqueProdutos.length) {
      prodListEl.innerHTML = '';
      return;
    }

    prodListEl.innerHTML = state.estoqueProdutos.map((p) => {
      const unit = p.unidade || 'kg';
      const f = getProductForecast(p);
      let statusCls = '';
      let pillHtml = unit === 'ml'
        ? `<span class="pill pill-blue">${Math.floor((Number(p.estoqueKg) || 0) / 20)} doses de 20 ml</span>`
        : '<span class="pill pill-gray">Sem gasto diário</span>';
      let forecastHtml = unit === 'ml'
        ? 'Abatido automaticamente (-20 ml) ao concluir cada lembrete de aplicação.'
        : 'Clique em <strong>Editar</strong> para informar o gasto diário (kg/dia) e ver quando vai acabar.';

      if (f) {
        statusCls = f.status === 'red' ? 'status-red' : f.status === 'yellow' ? 'status-yellow' : '';
        if (f.acabou) {
          pillHtml = '<span class="pill pill-coral">Zerado</span>';
          forecastHtml = '⚠️ Produto acabou! Faça uma nova compra para repor.';
        } else {
          const pillCls = f.status === 'red' ? 'pill-coral' : f.status === 'yellow' ? 'pill-amber' : 'pill-green';
          pillHtml = `<span class="pill ${pillCls}">Dura ${f.diasRestantes} ${f.diasRestantes === 1 ? 'dia' : 'dias'}</span>`;
          forecastHtml = `Gasto: <strong>${formatNumber(p.consumoDiarioKg)} ${unit}/dia</strong> • Vai acabar em <strong>${formatDateBR(f.dataFim)}</strong>`;
        }
      }

      return `
        <article class="stock-product-card ${statusCls}">
          <div class="stock-product-top">
            <span class="stock-product-name">${escapeHtml(p.nome)}</span>
            ${pillHtml}
          </div>
          <div class="stock-product-kg">${formatNumber(p.estoqueKg)} ${unit}</div>
          <div class="stock-product-forecast">${forecastHtml}</div>
          <div class="record-actions" style="margin-top:4px;">
            <button class="btn btn-outline btn-sm" data-action="edit-produto" data-id="${p.id}" type="button">Editar</button>
            <button class="btn btn-danger-outline btn-sm" data-action="delete-produto" data-id="${p.id}" type="button">Excluir</button>
          </div>
        </article>
      `;
    }).join('');
  }

  function computeBatchConsumption(batch) {
    const rate = Number(batch.gastoDiarioKg) || Number((batch.quantidadeKg / Math.max(1, batch.duracaoDias)).toFixed(2));
    const today = todayStr();
    let consumido = 0;
    let diasContados = 0;

    if (batch.data <= today) {
      let cursor = batch.data;
      let guard = 0;
      while (cursor <= today && guard < 365) {
        const custom = (state.consumosRacao || []).find((c) => c.data === cursor);
        if (custom) {
          consumido += (Number(custom.manhaKg) || 0) + (Number(custom.tardeKg) || 0);
          diasContados += 1;
        } else if (cursor > batch.data) {
          consumido += rate;
          diasContados += 1;
        }
        cursor = addDays(cursor, 1);
        guard += 1;
      }
    }

    const consumidoKg = Math.min(batch.quantidadeKg, Number(consumido.toFixed(2)));
    const restanteKg = Math.max(0, Number((batch.quantidadeKg - consumidoKg).toFixed(2)));
    const diasRestantes = rate > 0 ? Math.ceil(restanteKg / rate) : 0;
    const dataFim = addDays(today, diasRestantes);

    return { rate, consumidoKg, restanteKg, diasRestantes, dataFim, diasContados };
  }

  function renderFeedSection() {
    const cardEl = document.getElementById('feed-forecast-card');
    const historyListEl = document.getElementById('racao-history-list');
    const countEl = document.getElementById('feed-history-count');

    const sorted = [...state.racoes].sort((a, b) => b.data.localeCompare(a.data));
    countEl.textContent = sorted.length;

    if (!sorted.length) {
      cardEl.className = 'card feed-forecast-card';
      cardEl.innerHTML = `
        <div class="feed-forecast-headline">Nenhuma batida de ração registrada ainda.</div>
        <p class="card-subtitle">Clique em "+ Nova Formulação / Batida", informe o consumo diário (ex: 5 kg/dia) e o app debita do estoque e cria o lembrete automaticamente.</p>
      `;
      historyListEl.innerHTML = `<div class="empty-state"><p>Sem registros no histórico.</p></div>`;
      return;
    }

    const latest = sorted[0];
    const calc = computeBatchConsumption(latest);
    const diff = diffDaysFromToday(calc.dataFim);
    const badge = getRelativeDayBadge(diff);
    const porVez = Number((calc.rate / 2).toFixed(2));
    const progressPct = Math.min(100, Math.max(5, Math.round((calc.consumidoKg / Math.max(1, latest.quantidadeKg)) * 100)));

    const customLogsHtml = (state.consumosRacao || [])
      .filter((c) => c.data >= latest.data)
      .sort((a, b) => b.data.localeCompare(a.data))
      .slice(0, 7)
      .map((c) => {
        const totDia = Number(((Number(c.manhaKg) || 0) + (Number(c.tardeKg) || 0)).toFixed(2));
        return `
          <div class="milk-turno-row" style="margin-bottom:6px;">
            <div class="milk-turno-info">
              <span class="pill pill-gray">📅 ${formatDateBR(c.data)}</span>
              <span>☀️ <strong>${formatNumber(c.manhaKg)} kg</strong></span>
              <span>🌇 <strong>${formatNumber(c.tardeKg)} kg</strong></span>
              <span class="pill pill-amber">Total: ${formatNumber(totDia)} kg</span>
            </div>
            <button class="btn btn-outline btn-sm" data-action="edit-consumo-racao" data-date="${c.data}" type="button">Alterar</button>
          </div>
        `;
      }).join('');

    cardEl.className = `card feed-forecast-card status-${badge.status}`;
    cardEl.innerHTML = `
      <div class="record-top-line" style="margin-bottom:8px;">
        <span class="pill ${badge.pillClass}">${escapeHtml(badge.label)}</span>
        <span class="pill pill-blue">Feitos ${formatNumber(latest.quantidadeKg)} kg • Automático: ${formatNumber(porVez)} kg manhã + ${formatNumber(porVez)} kg tarde</span>
        <span class="pill pill-amber">Restam ${formatNumber(calc.restanteKg)} kg hoje</span>
      </div>
      <div class="feed-forecast-headline">
        Saldo da ração pronta hoje: <strong>${formatNumber(calc.restanteKg)} kg</strong> (de ${formatNumber(latest.quantidadeKg)} kg)
      </div>
      <div class="feed-forecast-details">
        <span>📅 Feita em <strong>${formatDateBR(latest.data)}</strong></span>
        <span>📉 Já consumido: <strong>${formatNumber(calc.consumidoKg)} kg</strong></span>
        <span>⏭️ Acaba / próxima batida: <strong>${formatDateBR(calc.dataFim)}</strong></span>
        ${latest.obs ? `<span>📝 ${escapeHtml(latest.obs)}</span>` : ''}
      </div>
      <div class="feed-progress-track" aria-label="Consumo estimado da ração" style="margin-bottom:14px;">
        <div class="feed-progress-fill ${badge.status}" style="width:${progressPct}%"></div>
      </div>
      ${customLogsHtml ? `<div style="margin-bottom:12px;"><div class="card-subtitle" style="margin-bottom:6px; font-weight:600;">Consumo diário (preenchido automaticamente — toque em Alterar se mudar):</div>${customLogsHtml}</div>` : ''}
      <div class="record-actions">
        <button class="btn btn-outline btn-sm" id="btn-consumo-diario-racao" type="button">✏️ Registrar / Alterar Outro Dia</button>
      </div>
    `;

    const btnConsumo = document.getElementById('btn-consumo-diario-racao');
    if (btnConsumo) {
      btnConsumo.addEventListener('click', () => openConsumoRacaoForm(latest));
    }

    historyListEl.innerHTML = sorted.map((r) => {
      const prevNext = addDays(r.data, r.duracaoDias);
      const rRate = r.gastoDiarioKg ? ` (${formatNumber(r.gastoDiarioKg)} kg/dia)` : '';
      return `
        <article class="record-card">
          <div class="record-main">
            <div class="record-top-line">
              <span class="record-title">${formatNumber(r.quantidadeKg)} kg de ração</span>
              <span class="pill pill-amber">Dura ${r.duracaoDias} dias${rRate}</span>
              ${r.debitouEstoque ? '<span class="pill pill-gray">Debitado do estoque</span>' : ''}
            </div>
            <div class="record-meta">
              <span>📅 Feita em ${formatDateBR(r.data)}</span>
              <span>⏭️ Próxima: ${formatDateBR(prevNext)}</span>
            </div>
            ${r.obs ? `<div class="record-obs">${escapeHtml(r.obs)}</div>` : ''}
          </div>
          <div class="record-right">
            <div class="record-actions">
              <button class="btn btn-outline btn-sm" data-action="edit-racao" data-id="${r.id}" type="button">Editar</button>
              <button class="btn btn-danger-outline btn-sm" data-action="delete-racao" data-id="${r.id}" type="button">Excluir</button>
            </div>
          </div>
        </article>
      `;
    }).join('');
  }

  function renderRemindersSection() {
    // Renderiza todos os alertas na aba Agenda
    const alerts = getUpcomingAlerts();
    const agendaAlertsEl = document.getElementById('agenda-alerts-list');
    document.getElementById('agenda-alerts-count').textContent = alerts.length;
    if (!alerts.length) {
      agendaAlertsEl.innerHTML = `
        <div class="alert-empty">
          <span>✓</span>
          <span>Tudo em dia! Nenhum alerta pendente nos próximos 7 dias.</span>
        </div>
      `;
    } else {
      agendaAlertsEl.innerHTML = alerts.map(renderAlertItemHtml).join('');
    }

    const pendentes = state.lembretes
      .filter((l) => !l.concluido)
      .sort((a, b) => a.data.localeCompare(b.data));
    const concluidos = state.lembretes
      .filter((l) => l.concluido)
      .sort((a, b) => (b.concluidoEm || b.data).localeCompare(a.concluidoEm || a.data));

    document.getElementById('lembretes-pendentes-count').textContent = pendentes.length;
    document.getElementById('lembretes-concluidos-count').textContent = concluidos.length;

    const pendEl = document.getElementById('lembretes-pendentes-list');
    if (!pendentes.length) {
      pendEl.innerHTML = `<div class="empty-state"><p>Nenhum lembrete pendente. Tudo certo!</p></div>`;
    } else {
      pendEl.innerHTML = pendentes.map((l) => {
        const diff = diffDaysFromToday(l.data);
        const badge = getRelativeDayBadge(diff);
        const repeatLabel = l.repetir === 'semanal' ? '🔁 Semanal' : l.repetir === 'mensal' ? '🔁 Mensal' : '';
        return `
          <article class="record-card">
            <div class="record-main">
              <div class="record-top-line">
                <span class="record-title">${escapeHtml(l.titulo)}</span>
                <span class="pill ${badge.pillClass}">${escapeHtml(badge.label)}</span>
              </div>
              <div class="record-meta">
                <span>📅 ${formatDateBR(l.data)}</span>
                <span class="pill pill-blue">${escapeHtml(l.tipo)}</span>
                ${repeatLabel ? `<span>${repeatLabel}</span>` : ''}
              </div>
              ${l.obs ? `<div class="record-obs">${escapeHtml(l.obs)}</div>` : ''}
            </div>
            <div class="record-right">
              <div class="record-actions">
                <button class="btn btn-green btn-sm" data-action="complete-lembrete" data-id="${l.id}" type="button">✓ Feito</button>
                <button class="btn btn-outline btn-sm" data-action="ics-lembrete" data-id="${l.id}" type="button" title="Adicionar alarme no Calendário do iPhone">📲</button>
                <button class="btn btn-outline btn-sm" data-action="edit-lembrete" data-id="${l.id}" type="button">Editar</button>
                <button class="btn btn-danger-outline btn-sm" data-action="delete-lembrete" data-id="${l.id}" type="button">Excluir</button>
              </div>
            </div>
          </article>
        `;
      }).join('');
    }

    const concEl = document.getElementById('lembretes-concluidos-list');
    if (!concluidos.length) {
      concEl.innerHTML = `<div class="empty-state"><p>Nenhum lembrete concluído ainda.</p></div>`;
    } else {
      concEl.innerHTML = concluidos.map((l) => `
        <article class="record-card done-card">
          <div class="record-main">
            <div class="record-top-line">
              <span class="record-title">${escapeHtml(l.titulo)}</span>
              <span class="pill pill-green">Concluído</span>
            </div>
            <div class="record-meta">
              <span>📅 ${formatDateBR(l.data)}</span>
              <span>${escapeHtml(l.tipo)}</span>
            </div>
          </div>
          <div class="record-right">
            <div class="record-actions">
              <button class="btn btn-outline btn-sm" data-action="reopen-lembrete" data-id="${l.id}" type="button">Reabrir</button>
              <button class="btn btn-danger-outline btn-sm" data-action="delete-lembrete" data-id="${l.id}" type="button">Excluir</button>
            </div>
          </div>
        </article>
      `).join('');
    }
  }

  /* ========================================================================
     Formulários: Abertura e Auto-Cálculos
     ======================================================================== */
  // --- LEITE ---
  function syncLeiteFracionadoUI() {
    const dest = document.getElementById('leite-destino').value;
    const box = document.getElementById('leite-fracionado-box');
    box.classList.toggle('hidden', dest !== 'fracionado');

    const queijosBox = document.getElementById('leite-queijos-box');
    const peqWrap = document.getElementById('leite-qtd-peq-wrap');
    const grdWrap = document.getElementById('leite-qtd-grd-wrap');

    queijosBox.classList.toggle('hidden', dest === 'consumo_proprio');
    peqWrap.classList.toggle('hidden', dest !== 'queijo_pequeno' && dest !== 'fracionado');
    grdWrap.classList.toggle('hidden', dest !== 'queijo_grande' && dest !== 'fracionado');

    updateLeiteFracStatus();
  }

  function updateLeiteFracStatus() {
    const total = parseFloat(document.getElementById('leite-litros').value) || 0;
    const p = parseFloat(document.getElementById('leite-frac-pequeno').value) || 0;
    const g = parseFloat(document.getElementById('leite-frac-grande').value) || 0;
    const c = parseFloat(document.getElementById('leite-frac-consumo').value) || 0;
    const soma = Number((p + g + c).toFixed(2));
    const badge = document.getElementById('leite-frac-status');

    if (total > 0) {
      const match = Math.abs(soma - total) < 0.05;
      badge.className = `pill ${match ? 'pill-green' : 'pill-amber'}`;
      badge.textContent = `Soma: ${formatNumber(soma)} L / Total: ${formatNumber(total)} L`;
    } else {
      badge.className = 'pill pill-blue';
      badge.textContent = `Soma: ${formatNumber(soma)} L`;
    }
  }

  function openLeiteForm(leite = null) {
    const hour = new Date().getHours();
    const defaultTurno = hour < 13 ? 'manha' : 'tarde';
    document.getElementById('modal-leite-title').textContent = leite ? 'Editar Tirada de Leite' : 'Registrar Tirada de Leite';
    document.getElementById('leite-id').value = leite ? leite.id : '';
    document.getElementById('leite-data').value = leite ? leite.data : todayStr();
    document.getElementById('leite-turno').value = leite ? leite.turno : defaultTurno;
    document.getElementById('leite-litros').value = leite ? leite.litros : '';
    document.getElementById('leite-destino').value = leite && leite.destino ? leite.destino : 'queijo_pequeno';
    document.getElementById('leite-frac-pequeno').value = leite && leite.fracionado ? (leite.fracionado.pequeno || '') : '';
    document.getElementById('leite-frac-grande').value = leite && leite.fracionado ? (leite.fracionado.grande || '') : '';
    document.getElementById('leite-frac-consumo').value = leite && leite.fracionado ? (leite.fracionado.consumo || '') : '';
    document.getElementById('leite-qtd-pequeno').value = leite && leite.queijosFeitos ? (leite.queijosFeitos.pequeno || '') : '';
    document.getElementById('leite-qtd-grande').value = leite && leite.queijosFeitos ? (leite.queijosFeitos.grande || '') : '';
    document.getElementById('leite-obs').value = leite ? (leite.obs || '') : '';
    syncLeiteFracionadoUI();
    openModal('modal-leite');
  }

  // --- VENDA ---
  function updateVendaEstoqueLabel() {
    const tipo = document.getElementById('venda-tipo-queijo').value;
    const eq = state.estoqueQueijos || { pequeno: 0, grande: 0 };
    const disp = tipo === 'grande' ? eq.grande : eq.pequeno;
    document.getElementById('venda-estoque-disponivel-label').textContent = `${formatNumber(disp)} ${disp === 1 ? 'peça' : 'peças'}`;
  }

  function syncVendaTipoSaidaUI() {
    const tipoSaida = document.getElementById('venda-tipo-saida').value;
    const isVenda = tipoSaida === 'venda';
    document.getElementById('venda-status-wrap').classList.toggle('hidden', !isVenda);
    document.getElementById('venda-unitario-wrap').classList.toggle('hidden', !isVenda);
    document.getElementById('venda-total-wrap').classList.toggle('hidden', !isVenda);
    document.getElementById('venda-unitario').required = isVenda;
    document.getElementById('venda-total').required = isVenda;
    document.getElementById('venda-status').required = isVenda;
    if (!isVenda) {
      document.getElementById('venda-unitario').value = '';
      document.getElementById('venda-total').value = '0.00';
    }
  }

  function openVendaForm(venda = null) {
    document.getElementById('modal-venda-title').textContent = venda ? 'Editar Saída de Queijos' : 'Nova Venda / Doação / Amostra';
    document.getElementById('venda-id').value = venda ? venda.id : '';
    document.getElementById('venda-tipo-saida').value = venda && venda.tipoSaida ? venda.tipoSaida : 'venda';
    document.getElementById('venda-data').value = venda ? venda.data : todayStr();
    document.getElementById('venda-status').value = venda ? venda.status : 'pago';
    document.getElementById('venda-tipo-queijo').value = venda && venda.tipoQueijo ? venda.tipoQueijo : 'pequeno';
    document.getElementById('venda-qtd').value = venda ? venda.quantidade : '';
    document.getElementById('venda-unidade').value = venda ? (venda.unidade || 'peças') : 'peças';
    document.getElementById('venda-unitario').value = venda && venda.valorUnitario ? venda.valorUnitario : '';
    document.getElementById('venda-total').value = venda ? Number(venda.valorTotal).toFixed(2) : '';
    document.getElementById('venda-abater-estoque').checked = venda ? Boolean(venda.abateuEstoque) : true;
    document.getElementById('venda-cliente').value = venda ? (venda.cliente || '') : '';
    document.getElementById('venda-obs').value = venda ? (venda.obs || '') : '';
    syncVendaTipoSaidaUI();
    updateVendaEstoqueLabel();
    openModal('modal-venda');
  }

  function openEstoqueQueijosForm() {
    const eq = state.estoqueQueijos || { pequeno: 0, grande: 0 };
    document.getElementById('ajuste-queijo-peq').value = eq.pequeno;
    document.getElementById('ajuste-queijo-grd').value = eq.grande;
    openModal('modal-estoque-queijos');
  }

  function setupVendaAutoCalc() {
    const qtdEl = document.getElementById('venda-qtd');
    const unitEl = document.getElementById('venda-unitario');
    const totalEl = document.getElementById('venda-total');

    function calcTotal() {
      const q = parseFloat(qtdEl.value);
      const u = parseFloat(unitEl.value);
      if (q > 0 && u >= 0 && !Number.isNaN(u)) {
        totalEl.value = (q * u).toFixed(2);
      } else {
        totalEl.value = '';
      }
    }

    qtdEl.addEventListener('input', calcTotal);
    unitEl.addEventListener('input', calcTotal);
    document.getElementById('venda-tipo-queijo').addEventListener('change', updateVendaEstoqueLabel);
    document.getElementById('venda-tipo-saida').addEventListener('change', syncVendaTipoSaidaUI);
  }

  // --- GASTO ---
  function syncGastoVencimentoVisibility() {
    const status = document.getElementById('gasto-status').value;
    const pag = document.getElementById('gasto-pagamento').value;
    const wrap = document.getElementById('gasto-vencimento-wrap');
    const input = document.getElementById('gasto-vencimento');
    const parcelasWrap = document.getElementById('gasto-parcelas-wrap');
    const isPendente = status === 'pendente';
    const isCard = pag === 'Cartão Mercado Pago' || pag === 'Cartão Bradesco';

    wrap.classList.toggle('hidden', !isPendente);
    input.required = isPendente;
    parcelasWrap.classList.toggle('hidden', !isCard);
  }

  function syncGastoEstoqueVisibility(isEditing) {
    const cat = document.getElementById('gasto-categoria').value;
    const box = document.getElementById('gasto-estoque-box');
    const show = !isEditing && cat === 'Insumos / Ração';
    box.classList.toggle('hidden', !show);
    if (show) {
      document.getElementById('gasto-somar-estoque').checked = true;
      document.getElementById('gasto-estoque-kg-wrap').classList.remove('hidden');
      calcGastoPesoEstoque();
    } else {
      document.getElementById('gasto-somar-estoque').checked = false;
    }
  }

  function calcGastoPesoEstoque() {
    const q = parseFloat(document.getElementById('gasto-qtd').value) || 0;
    const unidade = document.getElementById('gasto-unidade').value;
    const pesoUnitEl = document.getElementById('gasto-peso-unit');
    const totalKgEl = document.getElementById('gasto-estoque-kg');

    if (unidade === 'kg' && !pesoUnitEl.value) {
      pesoUnitEl.value = 1;
    }
    const pesoUnit = parseFloat(pesoUnitEl.value);
    if (q > 0 && pesoUnit > 0) {
      totalKgEl.value = Number((q * pesoUnit).toFixed(2));
    }
  }

  function applyGastoPagamentoRules(forceDueDate = true) {
    const pag = document.getElementById('gasto-pagamento').value;
    const dataCompra = document.getElementById('gasto-data').value || todayStr();
    const statusEl = document.getElementById('gasto-status');
    const vencEl = document.getElementById('gasto-vencimento');

    if (pag === 'Pix' || pag === 'Dinheiro') {
      statusEl.value = 'pago';
      vencEl.value = '';
    } else if (pag === 'Cartão Mercado Pago') {
      statusEl.value = 'pendente';
      if (forceDueDate || !vencEl.value) {
        vencEl.value = nextCardDueDate(dataCompra, 10);
      }
    } else if (pag === 'Cartão Bradesco') {
      statusEl.value = 'pendente';
      if (forceDueDate || !vencEl.value) {
        vencEl.value = nextCardDueDate(dataCompra, 8);
      }
    } else if (pag === 'Boleto / Outro') {
      statusEl.value = 'pendente';
      if (forceDueDate && !vencEl.value) {
        vencEl.value = dataCompra;
      }
    }
    syncGastoVencimentoVisibility();
  }

  function setupGastoAutoCalc() {
    const qtdEl = document.getElementById('gasto-qtd');
    const unitEl = document.getElementById('gasto-unitario');
    const totalEl = document.getElementById('gasto-valor');
    const unidadeEl = document.getElementById('gasto-unidade');
    const pesoUnitEl = document.getElementById('gasto-peso-unit');

    function calcTotal() {
      const q = parseFloat(qtdEl.value);
      const u = parseFloat(unitEl.value);
      if (q > 0 && u >= 0 && !Number.isNaN(u)) {
        totalEl.value = (q * u).toFixed(2);
      } else {
        totalEl.value = '';
      }
      calcGastoPesoEstoque();
    }

    qtdEl.addEventListener('input', calcTotal);
    unitEl.addEventListener('input', calcTotal);
    unidadeEl.addEventListener('change', () => {
      if (unidadeEl.value === 'kg') pesoUnitEl.value = 1;
      else if (unidadeEl.value === 'sacos' && (!pesoUnitEl.value || pesoUnitEl.value === '1')) pesoUnitEl.value = 50;
      calcGastoPesoEstoque();
    });
    pesoUnitEl.addEventListener('input', calcGastoPesoEstoque);

    document.getElementById('gasto-pagamento').addEventListener('change', () => applyGastoPagamentoRules(true));
    document.getElementById('gasto-data').addEventListener('change', () => {
      const pag = document.getElementById('gasto-pagamento').value;
      if (pag === 'Cartão Mercado Pago' || pag === 'Cartão Bradesco') {
        applyGastoPagamentoRules(true);
      }
    });
    document.getElementById('gasto-status').addEventListener('change', syncGastoVencimentoVisibility);
    document.getElementById('gasto-categoria').addEventListener('change', () => {
      syncGastoEstoqueVisibility(Boolean(document.getElementById('gasto-id').value));
    });
    document.getElementById('gasto-somar-estoque').addEventListener('change', (e) => {
      document.getElementById('gasto-estoque-kg-wrap').classList.toggle('hidden', !e.target.checked);
    });
  }

  function openGastoForm(gasto = null) {
    syncCategorySelects();
    document.getElementById('modal-gasto-title').textContent = gasto ? 'Editar Gasto / Compra' : 'Novo Gasto / Compra';
    document.getElementById('gasto-id').value = gasto ? gasto.id : '';
    document.getElementById('gasto-descricao').value = gasto ? gasto.descricao : '';
    document.getElementById('gasto-categoria').value = gasto ? gasto.categoria : state.categorias[0];
    document.getElementById('gasto-qtd').value = gasto && gasto.qtdNum ? gasto.qtdNum : 1;
    document.getElementById('gasto-unidade').value = gasto && gasto.unidade ? gasto.unidade : 'sacos';
    document.getElementById('gasto-unitario').value = gasto
      ? (gasto.valorUnitario || gasto.valorTotal || '')
      : '';
    document.getElementById('gasto-valor').value = gasto ? gasto.valorTotal : '';
    document.getElementById('gasto-data').value = gasto ? gasto.data : todayStr();
    const cardInfo = gasto ? parseCardInfo(gasto) : null;
    document.getElementById('gasto-pagamento').value = gasto && gasto.formaPagamento
      ? (gasto.formaPagamento.includes('Bradesco') ? 'Cartão Bradesco'
        : gasto.formaPagamento.includes('Mercado Pago') ? 'Cartão Mercado Pago'
        : gasto.formaPagamento)
      : 'Pix';
    document.getElementById('gasto-parcelas').value = cardInfo ? String(cardInfo.parcelas) : '1';
    document.getElementById('gasto-status').value = gasto ? gasto.status : 'pago';
    document.getElementById('gasto-vencimento').value = gasto && gasto.dataVencimento ? gasto.dataVencimento : '';
    document.getElementById('new-cat-box').classList.add('hidden');
    document.getElementById('new-cat-input').value = '';
    document.getElementById('gasto-peso-unit').value = '';
    document.getElementById('gasto-estoque-kg').value = '';

    syncGastoVencimentoVisibility();
    syncGastoEstoqueVisibility(Boolean(gasto));
    openModal('modal-gasto');
  }

  // --- ESTOQUE POR PRODUTO ---
  function openEstoqueForm(produto = null) {
    document.getElementById('modal-estoque-title').textContent = produto
      ? `Editar Estoque: ${produto.nome}`
      : 'Adicionar Insumo ao Estoque';
    document.getElementById('estoque-id').value = produto ? produto.id : '';
    document.getElementById('estoque-nome').value = produto ? produto.nome : '';
    document.getElementById('estoque-tipo').value = produto ? 'ajuste' : 'entrada';
    document.getElementById('estoque-kg').value = produto ? produto.estoqueKg : '';
    document.getElementById('estoque-consumo').value = produto && produto.consumoDiarioKg ? produto.consumoDiarioKg : '';
    openModal('modal-estoque');
  }

  // --- CONSUMO DIÁRIO DE RAÇÃO (MANHÃ E TARDE) ---
  function openConsumoRacaoForm(latestBatch = null, targetDate = null) {
    const dateVal = targetDate || todayStr();
    const existing = (state.consumosRacao || []).find((c) => c.data === dateVal);
    const defaultHalf = latestBatch && latestBatch.gastoDiarioKg
      ? Number((latestBatch.gastoDiarioKg / 2).toFixed(2))
      : 2.5;

    document.getElementById('consumo-racao-data').value = dateVal;
    document.getElementById('consumo-racao-manha').value = existing ? existing.manhaKg : defaultHalf;
    document.getElementById('consumo-racao-tarde').value = existing ? existing.tardeKg : defaultHalf;
    document.getElementById('consumo-racao-obs').value = existing ? (existing.obs || '') : '';
    openModal('modal-consumo-racao');
  }

  // --- BATIDA DE RAÇÃO ---
  function updateRacaoPreview() {
    const data = document.getElementById('racao-data').value;
    const dias = parseInt(document.getElementById('racao-dias').value, 10);
    const previewEl = document.getElementById('racao-preview');
    if (data && dias > 0) {
      const next = addDays(data, dias);
      previewEl.innerHTML = `Previsão da próxima batida: <strong>${formatDateBR(next)}</strong>`;
    } else {
      previewEl.innerHTML = `Previsão da próxima batida: <strong>--/--/----</strong>`;
    }
  }

  function renderRacaoProdutosDebitInputs(existingDebitos = []) {
    const wrap = document.getElementById('racao-produtos-debit-wrap');
    const checked = document.getElementById('racao-debitar-estoque').checked;
    const feedProducts = state.estoqueProdutos.filter((p) => (p.unidade || 'kg') === 'kg');
    if (!checked || !feedProducts.length) {
      wrap.classList.add('hidden');
      wrap.innerHTML = '';
      return;
    }

    const debitMap = {};
    existingDebitos.forEach((d) => { debitMap[d.produtoId] = d.kg; });

    wrap.classList.remove('hidden');
    wrap.innerHTML = `<div class="card-subtitle" style="margin-bottom:4px;">Quanto usar de cada produto (opcional — se deixar vazio, debita automaticamente):</div>` +
      feedProducts.map((p) => {
        const val = debitMap[p.id] !== undefined ? debitMap[p.id] : '';
        return `
          <div class="racao-debit-row">
            <span><strong>${escapeHtml(p.nome)}</strong> (${formatNumber(p.estoqueKg)} kg)</span>
            <input type="number" class="input racao-prod-debit-input" data-prod-id="${p.id}" step="any" min="0" placeholder="0 kg" value="${val}" />
          </div>
        `;
      }).join('');
  }

  function setupRacaoAutoCalc() {
    const qtdEl = document.getElementById('racao-qtd');
    const gastoDiaEl = document.getElementById('racao-gasto-dia');
    const diasEl = document.getElementById('racao-dias');

    function calcDiasFromRate() {
      const q = parseFloat(qtdEl.value);
      const r = parseFloat(gastoDiaEl.value);
      if (q > 0 && r > 0) {
        diasEl.value = Math.max(1, Math.round(q / r));
        updateRacaoPreview();
      }
    }

    qtdEl.addEventListener('input', () => {
      if (parseFloat(gastoDiaEl.value) > 0) calcDiasFromRate();
    });
    gastoDiaEl.addEventListener('input', calcDiasFromRate);
    diasEl.addEventListener('input', () => {
      const q = parseFloat(qtdEl.value);
      const d = parseInt(diasEl.value, 10);
      if (q > 0 && d > 0) {
        gastoDiaEl.value = (q / d).toFixed(1);
      }
      updateRacaoPreview();
    });
    document.getElementById('racao-data').addEventListener('input', updateRacaoPreview);
    document.getElementById('racao-debitar-estoque').addEventListener('change', () => {
      renderRacaoProdutosDebitInputs();
    });

    // Quando o usuário digita kg por produto, soma automaticamente na Quantidade Feita
    document.getElementById('racao-produtos-debit-wrap').addEventListener('input', () => {
      const inputs = document.querySelectorAll('.racao-prod-debit-input');
      let sum = 0;
      inputs.forEach((inp) => { sum += parseFloat(inp.value) || 0; });
      if (sum > 0) {
        qtdEl.value = Number(sum.toFixed(2));
        if (parseFloat(gastoDiaEl.value) > 0) calcDiasFromRate();
      }
    });
  }

  function openRacaoForm(racao = null) {
    document.getElementById('modal-racao-title').textContent = racao ? 'Editar Batida de Ração' : 'Registrar Batida de Ração';
    document.getElementById('racao-id').value = racao ? racao.id : '';
    document.getElementById('racao-data').value = racao ? racao.data : todayStr();
    document.getElementById('racao-qtd').value = racao ? racao.quantidadeKg : 50;
    document.getElementById('racao-gasto-dia').value = racao && racao.gastoDiarioKg ? racao.gastoDiarioKg : 5;
    document.getElementById('racao-dias').value = racao ? racao.duracaoDias : 10;
    document.getElementById('racao-obs').value = racao ? (racao.obs || '') : '';
    document.getElementById('racao-estoque-atual-label').textContent = `${formatNumber(state.estoqueRacaoKg || 0)} kg`;
    document.getElementById('racao-debitar-estoque').checked = racao ? Boolean(racao.debitouEstoque) : true;
    document.getElementById('racao-criar-lembrete').checked = !racao;
    renderRacaoProdutosDebitInputs(racao && racao.debitosProdutos ? racao.debitosProdutos : []);
    updateRacaoPreview();
    openModal('modal-racao');
  }

  function applyRacaoStockDebit(quantidadeKg, duracaoDias = 1) {
    const debitos = [];
    const inputs = document.querySelectorAll('.racao-prod-debit-input');
    let manualSum = 0;
    inputs.forEach((inp) => {
      const val = parseFloat(inp.value) || 0;
      if (val > 0) {
        manualSum += val;
        debitos.push({ produtoId: inp.dataset.prodId, kg: val });
      }
    });

    const dias = Math.max(1, Number(duracaoDias) || 1);

    if (manualSum > 0) {
      debitos.forEach((d) => {
        const prod = state.estoqueProdutos.find((p) => p.id === d.produtoId);
        if (prod) {
          prod.estoqueKg = Math.max(0, Number(((Number(prod.estoqueKg) || 0) - d.kg).toFixed(2)));
          prod.consumoDiarioKg = Number((d.kg / dias).toFixed(2));
        }
      });
    } else {
      let remaining = quantidadeKg;
      for (const prod of state.estoqueProdutos) {
        if (remaining <= 0) break;
        const avail = Number(prod.estoqueKg) || 0;
        if (avail > 0) {
          const take = Math.min(avail, remaining);
          prod.estoqueKg = Number((avail - take).toFixed(2));
          prod.consumoDiarioKg = Number((take / dias).toFixed(2));
          debitos.push({ produtoId: prod.id, kg: take });
          remaining = Number((remaining - take).toFixed(2));
        }
      }
    }
    syncTotalEstoque();
    return debitos;
  }

  function revertRacaoStockDebit(racao) {
    if (!racao || !racao.debitouEstoque) return;
    if (Array.isArray(racao.debitosProdutos) && racao.debitosProdutos.length) {
      racao.debitosProdutos.forEach((d) => {
        const prod = state.estoqueProdutos.find((p) => p.id === d.produtoId);
        if (prod) {
          prod.estoqueKg = Number(((Number(prod.estoqueKg) || 0) + (Number(d.kg) || 0)).toFixed(2));
        }
      });
    } else if (state.estoqueProdutos.length) {
      state.estoqueProdutos[0].estoqueKg = Number(
        ((Number(state.estoqueProdutos[0].estoqueKg) || 0) + (Number(racao.quantidadeKg) || 0)).toFixed(2)
      );
    }
    syncTotalEstoque();
  }

  // --- LEMBRETE ---
  function openLembreteForm(lembrete = null) {
    document.getElementById('modal-lembrete-title').textContent = lembrete ? 'Editar Lembrete' : 'Novo Lembrete';
    document.getElementById('lembrete-id').value = lembrete ? lembrete.id : '';
    document.getElementById('lembrete-titulo').value = lembrete ? lembrete.titulo : '';
    document.getElementById('lembrete-data').value = lembrete ? lembrete.data : todayStr();
    document.getElementById('lembrete-tipo').value = lembrete ? lembrete.tipo : 'Fazer Ração';
    document.getElementById('lembrete-repetir').value = lembrete ? (lembrete.repetir || 'unico') : 'unico';
    document.getElementById('lembrete-obs').value = lembrete ? (lembrete.obs || '') : '';
    openModal('modal-lembrete');
  }

  /* ========================================================================
     Sincronização Automática — Google Planilhas (Google Drive)
     ======================================================================== */
  let sheetsSyncTimer = null;

  function loadSheetsConfig() {
    try {
      const raw = localStorage.getItem(SHEETS_CONFIG_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        return {
          url: String(parsed.url || '').trim(),
          autoSync: parsed.autoSync !== false,
          lastSync: parsed.lastSync || ''
        };
      }
    } catch (e) {}
    return { url: '', autoSync: true, lastSync: '' };
  }

  function saveSheetsConfig(cfg) {
    try {
      localStorage.setItem(SHEETS_CONFIG_KEY, JSON.stringify(cfg));
    } catch (e) {}
    renderSheetsSyncStatus();
  }

  function renderSheetsSyncStatus() {
    const cfg = loadSheetsConfig();
    const urlEl = document.getElementById('sheets-webhook-url');
    const autoEl = document.getElementById('sheets-auto-sync');
    const statusEl = document.getElementById('sheets-sync-status');
    if (urlEl && document.activeElement !== urlEl) urlEl.value = cfg.url;
    if (autoEl) autoEl.checked = cfg.autoSync;
    if (statusEl) {
      if (!cfg.url) {
        statusEl.textContent = 'Status: não configurado (cole a URL do Google Apps Script acima)';
      } else if (cfg.lastSync) {
        statusEl.textContent = `Status: conectado • Última sincronização: ${cfg.lastSync}`;
      } else {
        statusEl.textContent = 'Status: conectado • Pronto para sincronizar';
      }
    }
  }

  function scheduleAutoSheetsSync() {
    const cfg = loadSheetsConfig();
    if (!cfg.url || !cfg.autoSync) return;
    if (sheetsSyncTimer) clearTimeout(sheetsSyncTimer);
    sheetsSyncTimer = setTimeout(() => {
      syncToGoogleSheets(false);
    }, 2000);
  }

  async function syncToGoogleSheets(manual = false) {
    const cfg = loadSheetsConfig();
    if (!cfg.url) {
      if (manual) showToast('Cole primeiro a URL do Google Apps Script e clique em Salvar Conexão.', 'error');
      return;
    }

    const statusEl = document.getElementById('sheets-sync-status');
    if (manual && statusEl) statusEl.textContent = 'Status: sincronizando com o Google Drive...';

    const payload = {
      app: 'sabor-da-roca-gestao',
      syncedAt: new Date().toLocaleString('pt-BR'),
      data: state
    };

    try {
      // Usa text/plain + no-cors para compatibilidade total com Google Apps Script no Safari iOS
      await fetch(cfg.url, {
        method: 'POST',
        mode: 'no-cors',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify(payload)
      });

      const nowStr = new Date().toLocaleString('pt-BR', {
        day: '2-digit',
        month: '2-digit',
        year: 'numeric',
        hour: '2-digit',
        minute: '2-digit'
      });
      cfg.lastSync = nowStr;
      saveSheetsConfig(cfg);
      localStorage.setItem('sabor_da_roca_last_sheets_day', todayStr());
      if (manual) showToast('Planilha do Google Drive atualizada!', 'success');
    } catch (err) {
      console.error('Erro ao sincronizar com Google Planilhas:', err);
      if (manual) showToast('Erro de conexão ao sincronizar. Verifique a internet e a URL.', 'error');
      renderSheetsSyncStatus();
    }
  }

  /* ========================================================================
     Notificações na Tela Bloqueada (Calendário iPhone .ics + Notification API)
     ======================================================================== */
  function escapeICS(str) {
    return String(str ?? '')
      .replace(/\\/g, '\\\\')
      .replace(/\n/g, '\\n')
      .replace(/,/g, '\\,')
      .replace(/;/g, '\\;');
  }

  function exportRemindersICS(list) {
    if (!list || !list.length) {
      showToast('Nenhum lembrete pendente para enviar ao iPhone.', 'error');
      return;
    }

    const lines = [
      'BEGIN:VCALENDAR',
      'VERSION:2.0',
      'PRODID:-//Sabor da Roca//Gestao Rural//PT-BR',
      'CALSCALE:GREGORIAN',
      'X-WR-CALNAME:Sabor da Roça — Atividades'
    ];

    list.forEach((l) => {
      const ymd = (l.data || todayStr()).replace(/-/g, '');
      const summary = escapeICS(`Sabor da Roça: ${l.titulo}`);
      const desc = escapeICS(`${l.tipo}${l.obs ? ' — ' + l.obs : ''}`);
      lines.push(
        'BEGIN:VEVENT',
        `UID:${l.id}@sabordaroca.app`,
        `DTSTAMP:${ymd}T060000`,
        `DTSTART:${ymd}T060000`,
        `DTEND:${ymd}T061500`,
        `SUMMARY:${summary}`,
        `DESCRIPTION:${desc}`,
        'BEGIN:VALARM',
        'ACTION:DISPLAY',
        `DESCRIPTION:${summary}`,
        'TRIGGER:PT0M',
        'END:VALARM',
        'END:VEVENT'
      );
    });

    lines.push('END:VCALENDAR');
    const content = lines.join('\r\n');
    downloadFile(content, `lembretes-sabor-da-roca-06h.ics`, 'text/calendar;charset=utf-8');
    showToast(`${list.length} aviso(s) às 06:00 pronto(s)! Toque em "Adicionar Todos" no iPhone.`, 'success');
  }

  async function notifyTodayReminders(forceShow = false) {
    if (!('Notification' in window) || Notification.permission !== 'granted') return;
    const now = new Date();
    // Só dispara automaticamente a partir das 06:00 da manhã
    if (!forceShow && now.getHours() < 6) return;

    const today = todayStr();
    const lastKey = 'sabor_da_roca_last_notif_date';
    if (!forceShow && localStorage.getItem(lastKey) === today) return;

    const dueToday = state.lembretes.filter((l) => !l.concluido && l.data <= today);
    if (!dueToday.length) {
      if (forceShow) {
        showToast('Aviso silencioso das 06:00 ativado! Nenhuma atividade pendente para hoje.', 'success');
      }
      return;
    }

    const title = `Sabor da Roça — Atividade de Hoje (${dueToday.length})`;
    const body = dueToday.map((l) => `• ${l.titulo}`).join('\n');

    try {
      const reg = await navigator.serviceWorker?.getRegistration();
      if (reg && reg.showNotification) {
        await reg.showNotification(title, {
          body,
          icon: './icon.png',
          badge: './apple-touch-icon.png',
          silent: true
        });
      } else {
        new Notification(title, { body, icon: './icon.png', silent: true });
      }
      localStorage.setItem(lastKey, today);
    } catch (err) {
      console.error('Erro ao exibir notificação:', err);
    }
  }

  function checkScheduledNightlyBackup() {
    const cfg = loadSheetsConfig();
    if (!cfg.url || !cfg.autoSync) return;
    const params = new URLSearchParams(window.location.search);
    const forceByUrl = params.get('backup') === '1';
    const is23h = new Date().getHours() >= 23;
    const lastDayKey = 'sabor_da_roca_last_sheets_23h_day';

    if (forceByUrl || (is23h && localStorage.getItem(lastDayKey) !== todayStr())) {
      localStorage.setItem(lastDayKey, todayStr());
      syncToGoogleSheets(forceByUrl);
    }
  }

  function initServiceWorkerAndNotifs() {
    if ('serviceWorker' in navigator) {
      navigator.serviceWorker.register('./sw.js').catch(() => {});
    }
    notifyTodayReminders(false);
    checkScheduledNightlyBackup();
    setInterval(() => {
      notifyTodayReminders(false);
      checkScheduledNightlyBackup();
    }, 5 * 60 * 1000);
  }

  /* ========================================================================
     Exportação CSV (Excel) e Backup/Restauração JSON
     ======================================================================== */
  function csvCell(val) {
    const str = String(val ?? '').replace(/"/g, '""');
    return `"${str}"`;
  }

  function downloadFile(content, filename, mimeType) {
    const blob = new Blob([content], { type: mimeType });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  function exportCSV(onlySelectedMonth) {
    const vendas = onlySelectedMonth
      ? state.vendas.filter((v) => v.data.startsWith(selectedMonth))
      : state.vendas;
    const gastos = onlySelectedMonth
      ? state.gastos.filter((g) => g.data.startsWith(selectedMonth))
      : state.gastos;
    const leites = onlySelectedMonth
      ? state.leites.filter((l) => l.data.startsWith(selectedMonth))
      : state.leites;

    const totalVendas = vendas.reduce((s, v) => s + (Number(v.valorTotal) || 0), 0);
    const totalGastos = gastos.reduce((s, g) => s + (Number(g.valorTotal) || 0), 0);
    const totalLeite = leites.reduce((s, l) => s + (Number(l.litros) || 0), 0);
    const saldo = totalVendas - totalGastos;

    const rows = [];
    rows.push(['RELATÓRIO SABOR DA ROÇA — QUEIJOS, LEITE E RAÇÃO']);
    rows.push(['Período', onlySelectedMonth ? formatMonthLabel(selectedMonth) : 'Completo']);
    rows.push(['Total de Vendas (R$)', totalVendas.toFixed(2).replace('.', ',')]);
    rows.push(['Total de Gastos (R$)', totalGastos.toFixed(2).replace('.', ',')]);
    rows.push(['Saldo / Lucro Líquido (R$)', saldo.toFixed(2).replace('.', ',')]);
    rows.push(['Total de Leite Produzido (L)', totalLeite.toFixed(1).replace('.', ',')]);
    rows.push(['Estoque Queijo Pequeno (peças)', String(state.estoqueQueijos?.pequeno || 0).replace('.', ',')]);
    rows.push(['Estoque Queijo Grande (peças)', String(state.estoqueQueijos?.grande || 0).replace('.', ',')]);
    rows.push(['Estoque Total de Ração (kg)', (Number(state.estoqueRacaoKg) || 0).toFixed(1).replace('.', ',')]);
    rows.push([]);

    rows.push(['--- TIRADAS DE LEITE ---']);
    rows.push(['Data', 'Período', 'Total (L)', 'Destino', 'Queijo Pequeno (L)', 'Queijo Grande (L)', 'Consumo Próprio (L)', 'Observações']);
    leites
      .slice()
      .sort((a, b) => b.data.localeCompare(a.data))
      .forEach((l) => {
        const sp = getLeiteSplits(l);
        rows.push([
          formatDateBR(l.data),
          l.turno === 'manha' ? 'Manhã' : 'Tarde',
          (Number(l.litros) || 0).toFixed(1).replace('.', ','),
          DESTINO_LABELS[l.destino] || '',
          sp.pequeno.toFixed(1).replace('.', ','),
          sp.grande.toFixed(1).replace('.', ','),
          sp.consumo.toFixed(1).replace('.', ','),
          l.obs || ''
        ]);
      });

    rows.push([]);
    rows.push(['--- VENDAS DE QUEIJOS ---']);
    rows.push(['Data', 'Tipo de Queijo', 'Quantidade', 'Unidade', 'Valor Unitário (R$)', 'Valor Total (R$)', 'Cliente / Local', 'Status', 'Observações']);
    vendas
      .slice()
      .sort((a, b) => b.data.localeCompare(a.data))
      .forEach((v) => {
        rows.push([
          formatDateBR(v.data),
          v.tipoQueijo === 'grande' ? 'Queijo Grande' : v.tipoQueijo === 'pequeno' ? 'Queijo Pequeno' : '',
          String(v.quantidade).replace('.', ','),
          v.unidade || 'peças',
          (Number(v.valorUnitario) || 0).toFixed(2).replace('.', ','),
          (Number(v.valorTotal) || 0).toFixed(2).replace('.', ','),
          v.cliente || '',
          v.status === 'pago' ? 'Pago' : 'A Receber',
          v.obs || ''
        ]);
      });

    rows.push([]);
    rows.push(['--- COMPRAS E GASTOS ---']);
    rows.push(['Data', 'Descrição', 'Categoria', 'Quantidade', 'Peso Estoque (kg)', 'Valor Unitário (R$)', 'Valor Total (R$)', 'Forma de Pagamento', 'Status', 'Vencimento']);
    gastos
      .slice()
      .sort((a, b) => b.data.localeCompare(a.data))
      .forEach((g) => {
        rows.push([
          formatDateBR(g.data),
          g.descricao,
          g.categoria,
          g.quantidade || '',
          g.pesoTotalKg ? String(g.pesoTotalKg).replace('.', ',') : '',
          (Number(g.valorUnitario) || Number(g.valorTotal) || 0).toFixed(2).replace('.', ','),
          (Number(g.valorTotal) || 0).toFixed(2).replace('.', ','),
          g.formaPagamento || '',
          g.status === 'pago' ? 'Pago' : 'Pendente',
          g.dataVencimento ? formatDateBR(g.dataVencimento) : ''
        ]);
      });

    const csvContent = '\uFEFF' + rows.map((r) => r.map(csvCell).join(';')).join('\r\n');
    const suffix = onlySelectedMonth ? selectedMonth : 'completo';
    downloadFile(csvContent, `relatorio-sabor-da-roca-${suffix}.csv`, 'text/csv;charset=utf-8;');
    showToast('Relatório CSV exportado!', 'success');
  }

  function exportBackupJSON() {
    const payload = {
      app: 'sabor-da-roca-gestao',
      version: 3,
      exportedAt: new Date().toISOString(),
      data: state
    };
    downloadFile(
      JSON.stringify(payload, null, 2),
      `backup-sabor-da-roca-${todayStr()}.json`,
      'application/json;charset=utf-8;'
    );
    showToast('Backup JSON baixado com sucesso!', 'success');
  }

  function restoreBackupJSON(file) {
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      try {
        const parsed = JSON.parse(String(reader.result));
        const data = parsed.data || parsed;
        if (!Array.isArray(data.vendas) || !Array.isArray(data.gastos)) {
          throw new Error('Arquivo inválido');
        }
        if (!confirm('Restaurar este backup substituirá os dados atuais. Deseja continuar?')) {
          return;
        }
        state = normalizeState(data);
        saveState();
        renderAll();
        closeAllModals();
        showToast('Backup restaurado com sucesso!', 'success');
      } catch (err) {
        showToast('Arquivo de backup inválido. Verifique o JSON selecionado.', 'error');
      }
    };
    reader.readAsText(file);
  }

  /* ========================================================================
     Eventos e Inicialização
     ======================================================================== */
  function bindEvents() {
    document.querySelectorAll('[data-tab]').forEach((btn) => {
      btn.addEventListener('click', () => switchTab(btn.dataset.tab));
    });
    document.querySelectorAll('[data-goto]').forEach((btn) => {
      btn.addEventListener('click', () => switchTab(btn.dataset.goto));
    });

    // Seletor de Mês/Ano Global
    const monthInput = document.getElementById('global-month-input');
    monthInput.value = selectedMonth;
    monthInput.addEventListener('change', () => {
      if (monthInput.value) {
        selectedMonth = monthInput.value;
        renderAll();
      }
    });
    document.getElementById('btn-prev-month').addEventListener('click', () => {
      selectedMonth = shiftMonthStr(selectedMonth, -1);
      monthInput.value = selectedMonth;
      renderAll();
    });
    document.getElementById('btn-next-month').addEventListener('click', () => {
      selectedMonth = shiftMonthStr(selectedMonth, 1);
      monthInput.value = selectedMonth;
      renderAll();
    });

    // Botões de abrir modais
    document.getElementById('btn-novo-leite').addEventListener('click', () => openLeiteForm());
    document.getElementById('btn-nova-venda').addEventListener('click', () => openVendaForm());
    document.getElementById('btn-ajustar-estoque-queijos').addEventListener('click', openEstoqueQueijosForm);
    document.getElementById('btn-novo-gasto').addEventListener('click', () => openGastoForm());
    document.getElementById('btn-entrada-estoque').addEventListener('click', () => openEstoqueForm());
    document.getElementById('btn-nova-racao').addEventListener('click', () => openRacaoForm());
    document.getElementById('btn-novo-lembrete').addEventListener('click', () => openLembreteForm());
    document.getElementById('btn-export-ics-all').addEventListener('click', () => {
      const pendentes = state.lembretes.filter((l) => !l.concluido);
      exportRemindersICS(pendentes);
    });
    document.getElementById('btn-enable-notifs').addEventListener('click', async () => {
      if (!('Notification' in window)) {
        showToast('Use o botão "Sincronizar no iPhone (.ics)" para alertas na tela bloqueada!', 'default');
        return;
      }
      const perm = await Notification.requestPermission();
      if (perm === 'granted') {
        showToast('Alertas no app ativados com sucesso!', 'success');
        notifyTodayReminders(true);
      } else {
        showToast('Permissão negada. Você ainda pode usar o botão ".ics" p/ o Calendário!', 'error');
      }
    });
    document.getElementById('btn-open-data-desktop').addEventListener('click', () => {
      renderSheetsSyncStatus();
      openModal('modal-data');
    });
    document.getElementById('btn-open-data-mobile').addEventListener('click', () => {
      renderSheetsSyncStatus();
      openModal('modal-data');
    });
    document.getElementById('btn-save-sheets-url').addEventListener('click', () => {
      const url = document.getElementById('sheets-webhook-url').value.trim();
      const autoSync = document.getElementById('sheets-auto-sync').checked;
      if (url && !url.startsWith('https://script.google.com/')) {
        showToast('A URL deve começar com https://script.google.com/...', 'error');
        return;
      }
      const prev = loadSheetsConfig();
      saveSheetsConfig({ url, autoSync, lastSync: prev.lastSync || '' });
      showToast(url ? 'Conexão com Google Planilhas salva!' : 'Conexão removida.', 'success');
      if (url) syncToGoogleSheets(true);
    });
    document.getElementById('btn-sync-sheets-now').addEventListener('click', () => {
      syncToGoogleSheets(true);
    });

    // Fechar modais
    document.querySelectorAll('.modal-close').forEach((btn) => {
      btn.addEventListener('click', closeAllModals);
    });
    document.getElementById('modal-backdrop').addEventListener('click', (e) => {
      if (e.target.id === 'modal-backdrop') closeAllModals();
    });
    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') closeAllModals();
    });

    // Auto-cálculos
    setupVendaAutoCalc();
    setupGastoAutoCalc();
    setupRacaoAutoCalc();

    document.getElementById('leite-destino').addEventListener('change', syncLeiteFracionadoUI);
    ['leite-litros', 'leite-frac-pequeno', 'leite-frac-grande', 'leite-frac-consumo'].forEach((id) => {
      document.getElementById(id).addEventListener('input', updateLeiteFracStatus);
    });

    // Nova categoria de gasto
    document.getElementById('btn-toggle-new-cat').addEventListener('click', () => {
      const box = document.getElementById('new-cat-box');
      box.classList.toggle('hidden');
      if (!box.classList.contains('hidden')) {
        document.getElementById('new-cat-input').focus();
      }
    });
    document.getElementById('btn-save-new-cat').addEventListener('click', () => {
      const input = document.getElementById('new-cat-input');
      const name = input.value.trim();
      if (!name) return;
      if (!state.categorias.includes(name)) {
        state.categorias.push(name);
        saveState();
      }
      syncCategorySelects();
      document.getElementById('gasto-categoria').value = name;
      input.value = '';
      document.getElementById('new-cat-box').classList.add('hidden');
      showToast(`Categoria "${name}" adicionada!`, 'success');
    });

    // Submit: Tirada de Leite (com entrada automática no Estoque de Queijos)
    document.getElementById('form-leite').addEventListener('submit', (e) => {
      e.preventDefault();
      const id = document.getElementById('leite-id').value;
      const destino = document.getElementById('leite-destino').value;
      let litros = parseFloat(document.getElementById('leite-litros').value) || 0;
      let fracionado = null;

      if (destino === 'fracionado') {
        const pequeno = parseFloat(document.getElementById('leite-frac-pequeno').value) || 0;
        const grande = parseFloat(document.getElementById('leite-frac-grande').value) || 0;
        const consumo = parseFloat(document.getElementById('leite-frac-consumo').value) || 0;
        const soma = Number((pequeno + grande + consumo).toFixed(2));
        if (soma <= 0) {
          showToast('Informe os litros divididos no modo fracionado.', 'error');
          return;
        }
        if (litros <= 0) litros = soma;
        fracionado = { pequeno, grande, consumo };
      }

      const qPeq = (destino === 'queijo_pequeno' || destino === 'fracionado')
        ? (parseFloat(document.getElementById('leite-qtd-pequeno').value) || 0)
        : 0;
      const qGrd = (destino === 'queijo_grande' || destino === 'fracionado')
        ? (parseFloat(document.getElementById('leite-qtd-grande').value) || 0)
        : 0;

      const queijosFeitos = (qPeq > 0 || qGrd > 0) ? { pequeno: qPeq, grande: qGrd } : null;

      if (id) {
        const old = state.leites.find((l) => l.id === id);
        if (old && old.queijosFeitos) {
          adjustCheeseStock(-(old.queijosFeitos.pequeno || 0), -(old.queijosFeitos.grande || 0));
        }
      }
      if (queijosFeitos) {
        adjustCheeseStock(qPeq, qGrd);
      }

      const record = {
        id: id || uid(),
        data: document.getElementById('leite-data').value,
        turno: document.getElementById('leite-turno').value,
        litros,
        destino,
        fracionado,
        queijosFeitos,
        obs: document.getElementById('leite-obs').value.trim()
      };

      if (id) {
        state.leites = state.leites.map((l) => (l.id === id ? record : l));
        showToast('Tirada de leite atualizada!', 'success');
      } else {
        state.leites.push(record);
        if (queijosFeitos) {
          showToast('Tirada salva e queijos adicionados ao Estoque de Vendas!', 'success');
        } else {
          showToast('Tirada de leite registrada!', 'success');
        }
      }
      saveState();
      closeAllModals();
      renderAll();
    });

    // Submit: Ajustar Estoque de Queijos
    document.getElementById('form-estoque-queijos').addEventListener('submit', (e) => {
      e.preventDefault();
      const peq = parseFloat(document.getElementById('ajuste-queijo-peq').value) || 0;
      const grd = parseFloat(document.getElementById('ajuste-queijo-grd').value) || 0;
      state.estoqueQueijos = {
        pequeno: Math.max(0, Number(peq.toFixed(2))),
        grande: Math.max(0, Number(grd.toFixed(2)))
      };
      saveState();
      closeAllModals();
      renderAll();
      showToast('Estoque de queijos atualizado!', 'success');
    });

    // Submit: Venda / Doação / Amostra (total automático + abate no estoque de queijos)
    document.getElementById('form-venda').addEventListener('submit', (e) => {
      e.preventDefault();
      const id = document.getElementById('venda-id').value;
      const tipoSaida = document.getElementById('venda-tipo-saida').value || 'venda';
      const isVenda = tipoSaida === 'venda';
      const tipoQueijo = document.getElementById('venda-tipo-queijo').value;
      const quantidade = parseFloat(document.getElementById('venda-qtd').value);
      const valorUnitario = isVenda ? (parseFloat(document.getElementById('venda-unitario').value) || 0) : 0;
      const valorTotal = isVenda ? Number((quantidade * valorUnitario).toFixed(2)) : 0;
      const abaterEstoque = document.getElementById('venda-abater-estoque').checked;

      if (id) {
        const old = state.vendas.find((v) => v.id === id);
        if (old && old.abateuEstoque) {
          if (old.tipoQueijo === 'grande') adjustCheeseStock(0, old.quantidade);
          else adjustCheeseStock(old.quantidade, 0);
        }
      }
      if (abaterEstoque) {
        if (tipoQueijo === 'grande') adjustCheeseStock(0, -quantidade);
        else adjustCheeseStock(-quantidade, 0);
      }

      const record = {
        id: id || uid(),
        data: document.getElementById('venda-data').value,
        tipoSaida,
        tipoQueijo,
        quantidade,
        unidade: document.getElementById('venda-unidade').value,
        valorUnitario,
        valorTotal,
        abateuEstoque: abaterEstoque,
        cliente: document.getElementById('venda-cliente').value.trim(),
        status: isVenda ? document.getElementById('venda-status').value : tipoSaida,
        obs: document.getElementById('venda-obs').value.trim()
      };

      const labelSaida = tipoSaida === 'doacao' ? 'Doação' : tipoSaida === 'amostra' ? 'Amostra' : 'Venda';
      if (id) {
        state.vendas = state.vendas.map((v) => (v.id === id ? record : v));
        showToast(`${labelSaida} atualizada!`, 'success');
      } else {
        state.vendas.push(record);
        showToast(
          abaterEstoque
            ? `${labelSaida} registrada e -${formatNumber(quantidade)} abatido(s) do estoque!`
            : `${labelSaida} registrada com sucesso!`,
          'success'
        );
      }
      saveState();
      closeAllModals();
      renderAll();
    });

    // Submit: Gasto (total sempre automático pelo valor unitário + estoque automático por produto)
    document.getElementById('form-gasto').addEventListener('submit', (e) => {
      e.preventDefault();
      const id = document.getElementById('gasto-id').value;
      const qtdNum = parseFloat(document.getElementById('gasto-qtd').value) || 1;
      const unidade = document.getElementById('gasto-unidade').value;
      const valorUnitario = parseFloat(document.getElementById('gasto-unitario').value);
      const valorTotal = Number((qtdNum * valorUnitario).toFixed(2));
      const status = document.getElementById('gasto-status').value;
      const dataVencimento = status === 'pendente'
        ? document.getElementById('gasto-vencimento').value
        : '';

      const somarEstoque = !id && document.getElementById('gasto-somar-estoque').checked;
      const kgAdd = somarEstoque ? (parseFloat(document.getElementById('gasto-estoque-kg').value) || 0) : 0;

      const rawPag = document.getElementById('gasto-pagamento').value;
      const isCard = rawPag === 'Cartão Mercado Pago' || rawPag === 'Cartão Bradesco';
      const parcelas = isCard ? (parseInt(document.getElementById('gasto-parcelas').value, 10) || 1) : 1;
      const formaPagamento = isCard && parcelas > 1
        ? `${rawPag} (${parcelas}x de ${formatCurrency(valorTotal / parcelas)})`
        : rawPag;

      const record = {
        id: id || uid(),
        descricao: document.getElementById('gasto-descricao').value.trim(),
        categoria: document.getElementById('gasto-categoria').value,
        qtdNum,
        unidade,
        quantidade: `${formatNumber(qtdNum)} ${unidade}`,
        pesoTotalKg: kgAdd > 0 ? kgAdd : null,
        valorUnitario,
        valorTotal,
        data: document.getElementById('gasto-data').value,
        formaPagamento,
        parcelas,
        status,
        dataVencimento
      };

      if (id) {
        state.gastos = state.gastos.map((g) => (g.id === id ? record : g));
        showToast('Gasto atualizado!', 'success');
      } else {
        state.gastos.push(record);
        if (kgAdd > 0) {
          addProductStock(record.descricao, kgAdd, null);
          showToast(`Compra salva e +${formatNumber(kgAdd)} kg de "${record.descricao}" no estoque!`, 'success');
        } else {
          showToast('Gasto registrado com sucesso!', 'success');
        }
      }
      saveState();
      closeAllModals();
      renderAll();
    });

    // Submit: Estoque por Produto
    document.getElementById('form-estoque').addEventListener('submit', (e) => {
      e.preventDefault();
      const id = document.getElementById('estoque-id').value;
      const nome = document.getElementById('estoque-nome').value.trim();
      const tipo = document.getElementById('estoque-tipo').value;
      const kg = parseFloat(document.getElementById('estoque-kg').value);
      const consumo = parseFloat(document.getElementById('estoque-consumo').value) || 0;
      if (!nome || Number.isNaN(kg) || kg < 0) return;

      if (id) {
        const prod = state.estoqueProdutos.find((p) => p.id === id);
        if (prod) {
          prod.nome = nome;
          prod.estoqueKg = tipo === 'ajuste'
            ? Number(kg.toFixed(2))
            : Number(((Number(prod.estoqueKg) || 0) + kg).toFixed(2));
          prod.consumoDiarioKg = consumo;
        }
        syncTotalEstoque();
        showToast(`Estoque de "${nome}" atualizado!`, 'success');
      } else if (tipo === 'ajuste') {
        const key = nome.toLowerCase();
        const existing = state.estoqueProdutos.find((p) => p.nome.trim().toLowerCase() === key);
        if (existing) {
          existing.estoqueKg = Number(kg.toFixed(2));
          if (consumo > 0) existing.consumoDiarioKg = consumo;
        } else {
          state.estoqueProdutos.push({ id: uid(), nome, estoqueKg: Number(kg.toFixed(2)), consumoDiarioKg: consumo });
        }
        syncTotalEstoque();
        showToast(`Saldo de "${nome}" definido para ${formatNumber(kg)} kg.`, 'success');
      } else {
        addProductStock(nome, kg, consumo > 0 ? consumo : null);
        showToast(`+${formatNumber(kg)} kg de "${nome}" no estoque!`, 'success');
      }
      saveState();
      closeAllModals();
      renderAll();
    });

    // Submit: Consumo Diário de Ração (Manhã e Tarde)
    document.getElementById('form-consumo-racao').addEventListener('submit', (e) => {
      e.preventDefault();
      const data = document.getElementById('consumo-racao-data').value;
      const manhaKg = parseFloat(document.getElementById('consumo-racao-manha').value) || 0;
      const tardeKg = parseFloat(document.getElementById('consumo-racao-tarde').value) || 0;
      const obs = document.getElementById('consumo-racao-obs').value.trim();

      if (!state.consumosRacao) state.consumosRacao = [];
      const existing = state.consumosRacao.find((c) => c.data === data);
      if (existing) {
        existing.manhaKg = manhaKg;
        existing.tardeKg = tardeKg;
        existing.obs = obs;
      } else {
        state.consumosRacao.push({ id: uid(), data, manhaKg, tardeKg, obs });
      }
      saveState();
      closeAllModals();
      renderAll();
      showToast(`Consumo de ${formatDateBR(data)} salvo (${formatNumber(manhaKg + tardeKg)} kg)!`, 'success');
    });

    // Submit: Batida de Ração (com gasto diário, débito no estoque e lembrete automático)
    document.getElementById('form-racao').addEventListener('submit', (e) => {
      e.preventDefault();
      const id = document.getElementById('racao-id').value;
      const data = document.getElementById('racao-data').value;
      const quantidadeKg = parseFloat(document.getElementById('racao-qtd').value);
      const gastoDiarioKg = parseFloat(document.getElementById('racao-gasto-dia').value) || 0;
      const duracaoDias = parseInt(document.getElementById('racao-dias').value, 10);
      const debitar = document.getElementById('racao-debitar-estoque').checked;
      const criarLembrete = document.getElementById('racao-criar-lembrete').checked;
      const recId = id || uid();

      if (id) {
        const old = state.racoes.find((r) => r.id === id);
        revertRacaoStockDebit(old);
      }

      const debitosProdutos = debitar ? applyRacaoStockDebit(quantidadeKg, duracaoDias) : [];

      const record = {
        id: recId,
        data,
        quantidadeKg,
        gastoDiarioKg,
        duracaoDias,
        debitouEstoque: debitar,
        debitosProdutos,
        obs: document.getElementById('racao-obs').value.trim()
      };

      if (id) {
        state.racoes = state.racoes.map((r) => (r.id === id ? record : r));
      } else {
        state.racoes.push(record);
      }

      // Lembretes automáticos: 2 dias antes da próxima batida + 3 dias antes se faltar insumo
      const nextDate = addDays(data, duracaoDias);
      if (criarLembrete) {
        state.lembretes = state.lembretes.filter((l) => !(l.autoRacao && !l.concluido));
        const rateTxt = gastoDiarioKg > 0 ? ` (${formatNumber(gastoDiarioKg)} kg/dia)` : '';
        const aviso2Dias = addDays(nextDate, -2);
        state.lembretes.push({
          id: uid(),
          titulo: `Aviso (2 dias antes): Preparar batida de ração p/ ${formatDateBR(nextDate)}`,
          data: aviso2Dias,
          tipo: 'Fazer Ração',
          repetir: 'unico',
          obs: `Última batida: ${formatNumber(quantidadeKg)} kg em ${formatDateBR(data)}${rateTxt}. Próxima prevista: ${formatDateBR(nextDate)}.`,
          concluido: false,
          concluidoEm: null,
          autoRacao: true
        });

        const missing = getMissingIngredientsForBatch(record);
        if (missing.length > 0) {
          const aviso3Dias = addDays(nextDate, -3);
          const listaFalta = missing
            .map((m) => `${m.nome} (faltam ${formatNumber(m.faltaKg)} kg)`)
            .join(', ');
          state.lembretes.push({
            id: uid(),
            titulo: `Comprar insumos p/ ração de ${formatDateBR(nextDate)} (3 dias antes)`,
            data: aviso3Dias,
            tipo: 'Compras',
            repetir: 'unico',
            obs: `Insumos faltando p/ próxima batida: ${listaFalta}.`,
            concluido: false,
            concluidoEm: null,
            autoRacao: true
          });
        }
      }

      saveState();
      closeAllModals();
      renderAll();

      const msgParts = [id ? 'Batida atualizada!' : 'Batida registrada!'];
      if (debitar) msgParts.push(`-${formatNumber(quantidadeKg)} kg do estoque.`);
      if (criarLembrete) msgParts.push(`Lembrete criado para ${formatDateBR(nextDate)}.`);
      showToast(msgParts.join(' '), 'success');
    });

    // Submit: Lembrete
    document.getElementById('form-lembrete').addEventListener('submit', (e) => {
      e.preventDefault();
      const id = document.getElementById('lembrete-id').value;
      const existing = id ? state.lembretes.find((l) => l.id === id) : null;
      const record = {
        id: id || uid(),
        titulo: document.getElementById('lembrete-titulo').value.trim(),
        data: document.getElementById('lembrete-data').value,
        tipo: document.getElementById('lembrete-tipo').value,
        repetir: document.getElementById('lembrete-repetir').value,
        obs: document.getElementById('lembrete-obs').value.trim(),
        concluido: existing ? existing.concluido : false,
        concluidoEm: existing ? existing.concluidoEm : null
      };

      if (id) {
        state.lembretes = state.lembretes.map((l) => (l.id === id ? record : l));
        showToast('Lembrete atualizado!', 'success');
      } else {
        state.lembretes.push(record);
        showToast('Lembrete salvo!', 'success');
      }
      saveState();
      closeAllModals();
      renderAll();
    });

    // Filtros
    ['leite-filter-period', 'leite-filter-turno'].forEach((id) => {
      document.getElementById(id).addEventListener('change', renderLeite);
    });
    ['vendas-filter-period', 'vendas-filter-status', 'vendas-filter-search'].forEach((id) => {
      document.getElementById(id).addEventListener('input', renderVendas);
      document.getElementById(id).addEventListener('change', renderVendas);
    });
    ['gastos-filter-period', 'gastos-filter-category', 'gastos-filter-status'].forEach((id) => {
      document.getElementById(id).addEventListener('change', renderGastos);
    });

    // Delegação de cliques nas listas
    document.querySelector('.content-area').addEventListener('click', (e) => {
      const btn = e.target.closest('[data-action]');
      if (!btn) return;
      const { action, id } = btn.dataset;

      if (action === 'edit-produto') {
        const prod = state.estoqueProdutos.find((p) => p.id === id);
        if (prod) openEstoqueForm(prod);
      } else if (action === 'delete-produto') {
        if (confirm('Deseja remover este produto do estoque?')) {
          state.estoqueProdutos = state.estoqueProdutos.filter((p) => p.id !== id);
          syncTotalEstoque();
          saveState();
          renderAll();
          showToast('Produto removido do estoque.');
        }
      } else if (action === 'edit-leite') {
        const item = state.leites.find((l) => l.id === id);
        if (item) openLeiteForm(item);
      } else if (action === 'delete-leite') {
        if (confirm('Deseja excluir esta tirada de leite?')) {
          const old = state.leites.find((l) => l.id === id);
          if (old && old.queijosFeitos) {
            adjustCheeseStock(-(old.queijosFeitos.pequeno || 0), -(old.queijosFeitos.grande || 0));
          }
          state.leites = state.leites.filter((l) => l.id !== id);
          saveState();
          renderAll();
          showToast('Tirada excluída.');
        }
      } else if (action === 'mark-venda-pago') {
        state.vendas = state.vendas.map((v) => (v.id === id ? { ...v, status: 'pago' } : v));
        saveState();
        renderAll();
        showToast('Venda marcada como Paga!', 'success');
      } else if (action === 'edit-venda') {
        const item = state.vendas.find((v) => v.id === id);
        if (item) openVendaForm(item);
      } else if (action === 'delete-venda') {
        if (confirm('Deseja excluir esta venda?')) {
          const old = state.vendas.find((v) => v.id === id);
          if (old && old.abateuEstoque) {
            if (old.tipoQueijo === 'grande') adjustCheeseStock(0, old.quantidade);
            else adjustCheeseStock(old.quantidade, 0);
          }
          state.vendas = state.vendas.filter((v) => v.id !== id);
          saveState();
          renderAll();
          showToast('Venda excluída.');
        }
      } else if (action === 'mark-gasto-pago') {
        state.gastos = state.gastos.map((g) => (g.id === id ? { ...g, status: 'pago' } : g));
        saveState();
        renderAll();
        showToast('Gasto marcado como Pago!', 'success');
      } else if (action === 'edit-gasto') {
        const item = state.gastos.find((g) => g.id === id);
        if (item) openGastoForm(item);
      } else if (action === 'delete-gasto') {
        if (confirm('Deseja excluir este gasto?')) {
          state.gastos = state.gastos.filter((g) => g.id !== id);
          saveState();
          renderAll();
          showToast('Gasto excluído.');
        }
      } else if (action === 'edit-consumo-racao') {
        openConsumoRacaoForm(getLatestFeedBatch(), btn.dataset.date);
      } else if (action === 'edit-racao') {
        const item = state.racoes.find((r) => r.id === id);
        if (item) openRacaoForm(item);
      } else if (action === 'delete-racao') {
        if (confirm('Deseja excluir este registro de ração?')) {
          const old = state.racoes.find((r) => r.id === id);
          revertRacaoStockDebit(old);
          state.racoes = state.racoes.filter((r) => r.id !== id);
          saveState();
          renderAll();
          showToast('Registro de ração excluído.');
        }
      } else if (action === 'complete-lembrete') {
        const item = state.lembretes.find((l) => l.id === id);
        if (!item) return;
        item.concluido = true;
        item.concluidoEm = todayStr();

        let debitMsg = '';
        if (item.abaterProdutoId && item.abaterQtd > 0 && !item.jaAbateuEstoque) {
          const prod = state.estoqueProdutos.find((p) => p.id === item.abaterProdutoId);
          if (prod) {
            prod.estoqueKg = Math.max(0, Number(((Number(prod.estoqueKg) || 0) - item.abaterQtd).toFixed(2)));
            item.jaAbateuEstoque = true;
            syncTotalEstoque();
            debitMsg = ` (-${formatNumber(item.abaterQtd)} ${item.abaterUnidade || prod.unidade || 'kg'} de ${prod.nome}; restam ${formatNumber(prod.estoqueKg)} ${prod.unidade || 'kg'})`;
          }
        }

        if (item.repetir === 'semanal' || item.repetir === 'mensal') {
          const nextDate = item.repetir === 'semanal'
            ? addDays(item.data, 7)
            : addMonthsToDate(item.data, 1);
          state.lembretes.push({
            id: uid(),
            titulo: item.titulo,
            data: nextDate,
            tipo: item.tipo,
            repetir: item.repetir,
            obs: item.obs,
            concluido: false,
            concluidoEm: null
          });
          showToast(`Concluído!${debitMsg} Próximo agendado para ${formatDateBR(nextDate)}.`, 'success');
        } else {
          showToast(`Lembrete concluído!${debitMsg}`, 'success');
        }
        saveState();
        renderAll();
      } else if (action === 'reopen-lembrete') {
        const item = state.lembretes.find((l) => l.id === id);
        if (item) {
          item.concluido = false;
          item.concluidoEm = null;
          if (item.abaterProdutoId && item.abaterQtd > 0 && item.jaAbateuEstoque) {
            const prod = state.estoqueProdutos.find((p) => p.id === item.abaterProdutoId);
            if (prod) {
              prod.estoqueKg = Number(((Number(prod.estoqueKg) || 0) + item.abaterQtd).toFixed(2));
              syncTotalEstoque();
            }
            item.jaAbateuEstoque = false;
          }
        }
        saveState();
        renderAll();
        showToast('Lembrete reaberto.');
      } else if (action === 'ics-lembrete') {
        const item = state.lembretes.find((l) => l.id === id);
        if (item) exportRemindersICS([item]);
      } else if (action === 'edit-lembrete') {
        const item = state.lembretes.find((l) => l.id === id);
        if (item) openLembreteForm(item);
      } else if (action === 'delete-lembrete') {
        if (confirm('Deseja excluir este lembrete?')) {
          state.lembretes = state.lembretes.filter((l) => l.id !== id);
          saveState();
          renderAll();
          showToast('Lembrete excluído.');
        }
      }
    });

    // Exportação e Backup
    document.getElementById('btn-export-csv-month').addEventListener('click', () => exportCSV(true));
    document.getElementById('btn-export-csv-all').addEventListener('click', () => exportCSV(false));
    document.getElementById('btn-backup-json').addEventListener('click', exportBackupJSON);
    document.getElementById('input-restore-json').addEventListener('change', (e) => {
      restoreBackupJSON(e.target.files[0]);
      e.target.value = '';
    });

    document.getElementById('btn-reset-demo').addEventListener('click', () => {
      if (confirm('Isso substituirá os dados atuais pelos dados de exemplo iniciais. Continuar?')) {
        state = createSeedData();
        saveState();
        renderAll();
        closeAllModals();
        showToast('Dados de exemplo carregados!', 'success');
      }
    });

    document.getElementById('btn-clear-all').addEventListener('click', () => {
      if (confirm('Tem certeza que deseja apagar TODOS os registros? Recomendamos fazer um Backup JSON antes.')) {
        state = normalizeState({});
        saveState();
        renderAll();
        closeAllModals();
        showToast('Todos os dados foram apagados.');
      }
    });
  }

  // Inicialização
  bindEvents();
  renderAll();
  initServiceWorkerAndNotifs();
})();
