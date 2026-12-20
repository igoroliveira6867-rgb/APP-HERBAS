(() => {
'use strict';

/* ============================================================
   Herbas diárias — controle financeiro por obra
   Datas sempre como texto local "AAAA-MM-DD"; competência "AAAA-MM".
   ============================================================ */

const APP = 'Herbas diárias';
const FORMATO = 'herbas-diarias-backup';
const VERSAO = 1;
const SS_KEY = 'herbas-diarias:sessao';
const SHEETJS = [
  ['vendor/xlsx.full.min.js', ''],
  ['https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js', 'sha384-vtjasyidUo0kW94K5MXDXntzOJpQgBKXmE7e2Ga4LG0skTTLeBi97eFAXsqewJjw'],
  ['https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js', 'sha384-vtjasyidUo0kW94K5MXDXntzOJpQgBKXmE7e2Ga4LG0skTTLeBi97eFAXsqewJjw']
];

const MOD = { diaria: 'Diária', salario: 'Salário', producao: 'Produção' };
const MODS = ['diaria', 'salario', 'producao'];
const TIPO_L = { vale: 'Vale/Adiantamento', desconto: 'Desconto', pagamento: 'Pagamento' };
const TURNO = { '1': 'Dia inteiro', '0.5': 'Meio período', '0': 'Falta' };
const STATUS_OBRA = { andamento: 'Em andamento', pausada: 'Pausada', concluida: 'Concluída' };
const STATUS_V = { pendente: 'Pendente', parcial: 'Pago Parcial', quitado: 'Quitado', sem: 'Sem movimento' };
const PIX_TIPOS = ['CPF/CNPJ', 'Celular', 'E-mail', 'Aleatória'];
const FORMAS = ['PIX', 'Dinheiro', 'Transferência', 'Cartão', 'Desconto em folha', 'Outro'];
const UNIDADES = { m2: ['m²', 'm²'], ml: ['metro linear', 'metros lineares'], ponto: ['ponto', 'pontos'], peca: ['peça', 'peças'], un: ['unidade', 'unidades'] };
const MESES = ['janeiro', 'fevereiro', 'março', 'abril', 'maio', 'junho', 'julho', 'agosto', 'setembro', 'outubro', 'novembro', 'dezembro'];
const DOW_C = ['dom', 'seg', 'ter', 'qua', 'qui', 'sex', 'sáb'];
const DOW_L = ['domingo', 'segunda-feira', 'terça-feira', 'quarta-feira', 'quinta-feira', 'sexta-feira', 'sábado'];
const DOW_1 = ['D', 'S', 'T', 'Q', 'Q', 'S', 'S'];

const ICONS = {
  plus: 'M12 5v14M5 12h14', chevL: 'M15 18l-6-6 6-6', chevR: 'M9 18l6-6-6-6', chevD: 'M6 9l6 6 6-6', chevU: 'M18 15l-6-6-6 6',
  x: 'M18 6L6 18M6 6l12 12', dl: 'M12 3v12M7 10l5 5 5-5M5 21h14', up: 'M12 21V9M7 14l5-5 5 5M5 3h14',
  copy: 'M9 9h11v11H9zM5 15H4V4h11v1', chat: 'M21 11.5a8.4 8.4 0 0 1-12.3 7.4L3 21l2.1-5.4A8.4 8.4 0 1 1 21 11.5z',
  cal: 'M4 5h16v16H4zM4 10h16M8 3v4M16 3v4', list: 'M8 6h13M8 12h13M8 18h13M3.5 6h.01M3.5 12h.01M3.5 18h.01',
  edit: 'M12 20h9M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4z', trash: 'M3 6h18M8 6V4h8v2M19 6l-1 14H6L5 6M10 11v6M14 11v6',
  alert: 'M12 3L2 21h20zM12 10v5M12 18h.01', check: 'M20 6L9 17l-5-5', sheet: 'M3 3h18v18H3zM3 9h18M3 15h18M9 3v18',
  user: 'M20 21v-2a4 4 0 0 0-4-4H8a4 4 0 0 0-4 4v2M12 11a4 4 0 1 0 0-8 4 4 0 0 0 0 8z',
  repeat: 'M17 2l4 4-4 4M3 12v-2a4 4 0 0 1 4-4h14M7 22l-4-4 4-4M21 12v2a4 4 0 0 1-4 4H3',
  share: 'M4 12v8h16v-8M12 3v13M7 8l5-5 5 5', clip: 'M9 3h6v3H9zM7 4.5H5V21h14V4.5h-2'
};
const ic = (n, cls = '') => `<svg class="i ${cls}" viewBox="0 0 24 24" aria-hidden="true"><path d="${ICONS[n]}"/></svg>`;

/* ---------------- utilidades ---------------- */
const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => Array.from(r.querySelectorAll(s));
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
const pad = n => String(n).padStart(2, '0');
const novoId = p => p + '-' + Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const clone = o => JSON.parse(JSON.stringify(o));
const espera = ms => new Promise(r => setTimeout(r, ms));
const r2 = n => { n = Number(n) || 0; const s = n < 0 ? -1 : 1; return s * Math.round((Math.abs(n) + 1e-9) * 100) / 100; };
const norm = s => String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
const slug = s => norm(s).replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '') || 'obra';
const cmpTxt = (a, b) => String(a || '').localeCompare(String(b || ''), 'pt-BR', { sensitivity: 'base', numeric: true });
const plural = (n, s, p) => (n === 1 ? s : p);

/* Aceita 180,50 · 180.50 · 1.500 · 1.500,00 · R$ 1.500,00 */
function parseNum(v) {
  if (typeof v === 'number') return v;
  let s = String(v ?? '').trim().replace(/^R\$/i, '').replace(/[\s\u00a0]/g, '');
  if (!s) return NaN;
  let neg = false;
  if (/^[-\u2212]/.test(s)) { neg = true; s = s.slice(1); }
  s = s.replace(/^\+/, '');
  const hasC = s.includes(','), hasD = s.includes('.');
  if (hasC && hasD) {
    s = s.lastIndexOf(',') > s.lastIndexOf('.') ? s.replace(/\./g, '').replace(',', '.') : s.replace(/,/g, '');
  } else if (hasC) {
    const p = s.split(',');
    s = p.length > 2 ? p.join('') : p[0] + '.' + p[1];
  } else if (hasD) {
    const p = s.split('.');
    if (p.length > 2) s = p.join('');
    else if (p[1].length === 3 && p[0] !== '' && p[0] !== '0') s = p.join('');
  }
  if (!/^\d*\.?\d*$/.test(s) || s === '' || s === '.') return NaN;
  const n = parseFloat(s);
  return neg ? -n : n;
}
const num = v => { const n = typeof v === 'number' ? v : parseNum(v); return Number.isFinite(n) ? n : 0; };
const milhar = i => i.replace(/\B(?=(\d{3})+(?!\d))/g, '.');
function brlNum(n) { n = r2(n); const [i, d] = Math.abs(n).toFixed(2).split('.'); return (n < 0 ? '-' : '') + milhar(i) + ',' + d; }
function brl(n) { n = r2(n); return (n < 0 ? '-' : '') + 'R$\u00a0' + brlNum(Math.abs(n)); }
function numBR(n, dec = 2, sep = true) {
  n = Number(n) || 0;
  let s = Math.abs(n).toFixed(dec);
  if (s.includes('.')) s = s.replace(/0+$/, '').replace(/\.$/, '');
  const [i, d] = s.split('.');
  return (n < 0 && s !== '0' ? '-' : '') + (sep ? milhar(i) : i) + (d ? ',' + d : '');
}

/* ---------------- datas (texto local, sem UTC) ---------------- */
function hoje() { const d = new Date(); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; }
const compHoje = () => hoje().slice(0, 7);
const ehData = s => typeof s === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(s);
const ehComp = s => typeof s === 'string' && /^\d{4}-\d{2}$/.test(s);
function fmtData(s) { if (!ehData(s)) return ''; const [y, m, d] = s.split('-'); return `${d}/${m}/${y}`; }
function fmtDM(s) { const [, m, d] = s.split('-'); return `${d}/${m}`; }
function fmtComp(c) { if (!ehComp(c)) return ''; const [y, m] = c.split('-'); return `${m}/${y}`; }
function compLongo(c) { const [y, m] = c.split('-'); return `${MESES[+m - 1]} de ${y}`; }
function diasNoMes(c) { const [y, m] = c.split('-').map(Number); return new Date(y, m, 0, 12).getDate(); }
function dow(s) { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d, 12).getDay(); }
function addMes(c, k) { let [y, m] = c.split('-').map(Number); m += k; while (m > 12) { m -= 12; y++; } while (m < 1) { m += 12; y--; } return `${y}-${pad(m)}`; }
function addDia(s, k) { const [y, m, d] = s.split('-').map(Number); const t = new Date(y, m - 1, d + k, 12); return `${t.getFullYear()}-${pad(t.getMonth() + 1)}-${pad(t.getDate())}`; }
function serialExcel(s) { const [y, m, d] = s.split('-').map(Number); return Date.UTC(y, m - 1, d) / 86400000 + 25569; }
function agoraTxt() { const d = new Date(); return `${hoje()} ${pad(d.getHours())}:${pad(d.getMinutes())}`; }

/* ---------------- estado ---------------- */
const CFG_PADRAO = {
  empresa: 'Herbas diárias', telefone: '', documento: '',
  finalConferencia: 'Confira os dias e valores acima. Qualquer divergência, me avise antes do pagamento.',
  finalQuitacao: 'Pagamento efetuado. Este recibo comprova a quitação dos valores do período acima.',
  reciboFaltas: true, reciboObs: true
};
const S = { config: { ...CFG_PADRAO }, obras: {}, pessoas: {}, vinculos: {} };
let REV = 0;
const mudou = () => { REV++; };
const UI = {
  tab: 'obras', obraId: '', comp: compHoje(), filtroMod: 'todos', cad: 'obras', cadQ: '', ext: 'lanc', presObra: '', presQ: '',
  f: { obra: '', pessoa: '', mod: '', per: 'comp', de: '', ate: '', q: '' },
  sort: {}, plan: { escopo: 'comp', obra: '' }, abertos: {}, chamadaAberta: true, chamada: '', fechados: {}, share: false,
  acesso: 'entrar', acEmail: '', acMsg: '', atualizando: false
};

/* ---------------- cálculos ---------------- */
function presencasOrdenadas(v) {
  return Object.entries(v.presencas || {})
    .filter(([d, e]) => ehData(d) && e && (e.p === 1 || e.p === 0.5 || e.p === 0))
    .map(([data, e]) => ({ data, p: e.p, obs: e.obs || '', ig: !!e.ig }))
    .sort((a, b) => (a.data < b.data ? -1 : a.data > b.data ? 1 : 0));
}
function unidade(k, q) { const u = UNIDADES[k] || UNIDADES.un; return q === 1 ? u[0] : u[1]; }
function datasResumidas(pres) {
  const by = new Map();
  for (const x of pres) {
    if (!(x.p > 0)) continue;
    const k = x.data.slice(0, 7);
    if (!by.has(k)) by.set(k, []);
    by.get(k).push(x.data.slice(8) + (x.p === 0.5 ? ' (½)' : ''));
  }
  return Array.from(by.entries()).map(([k, ds]) => ds.join(', ') + '/' + k.slice(5)).join('; ');
}
let idxRev = -1, idx = new Map();
function indicePresencas() {
  if (idxRev === REV) return idx;
  idx = new Map();
  for (const v of Object.values(S.vinculos)) {
    for (const [d, e] of Object.entries(v.presencas || {})) {
      if (!e || !(e.p > 0)) continue;
      const k = v.pessoaId + '|' + d;
      if (!idx.has(k)) idx.set(k, []);
      idx.get(k).push({ v: v.id, obra: v.obraId, p: e.p });
    }
  }
  idxRev = REV;
  return idx;
}
/* Conflito: a soma dos turnos da mesma pessoa no mesmo dia, em vínculos diferentes, passa de 1 dia. */
function conflitos(v) {
  const out = {};
  const ix = indicePresencas();
  for (const [d, e] of Object.entries(v.presencas || {})) {
    if (!e || !(e.p > 0) || e.ig) continue;
    const outros = (ix.get(v.pessoaId + '|' + d) || []).filter(x => x.v !== v.id);
    if (outros.length && e.p + outros.reduce((s, x) => s + x.p, 0) > 1) out[d] = outros;
  }
  return out;
}
function calcular(v) {
  const pres = presencasOrdenadas(v);
  let inteiros = 0, meios = 0, faltas = 0;
  for (const x of pres) { if (x.p === 1) inteiros++; else if (x.p === 0.5) meios++; else faltas++; }
  const dias = inteiros + meios * 0.5;
  let bruto = 0, memorial = '', diasTrab = dias;
  if (v.modalidade === 'diaria') {
    const val = num(v.valorDiaria);
    bruto = dias * val;
    memorial = `${numBR(dias)} ${plural(dias, 'dia', 'dias')} × ${brl(val)} = ${brl(bruto)}`;
  } else if (v.modalidade === 'salario') {
    const sal = num(v.salario);
    if (v.salModo === 'proporcional') {
      diasTrab = v.salDias === 'manual' ? num(v.salDiasManual) : dias;
      bruto = sal / 30 * diasTrab;
      memorial = `(${brl(sal)} ÷ 30) × ${numBR(diasTrab)} ${plural(diasTrab, 'dia', 'dias')} = ${brl(bruto)}`;
    } else {
      bruto = sal;
      memorial = `Mês cheio: ${brl(sal)}`;
    }
  } else {
    if (v.prodModo === 'empreitada') {
      const tot = num(v.empTotal), pct = num(v.empPct);
      bruto = tot * pct / 100;
      memorial = `Empreitada ${brl(tot)} × ${numBR(pct)}% concluído = ${brl(bruto)}`;
    } else {
      const q = num(v.qtd), vu = num(v.valorUnit);
      bruto = q * vu;
      memorial = `${numBR(q, 3)} ${unidade(v.unidade, q)} × ${brl(vu)} = ${brl(bruto)}`;
    }
    if (v.prodDesc) memorial = `${v.prodDesc}: ${memorial}`;
  }
  bruto = r2(bruto);
  const adics = (v.adicionais || []).filter(a => a && (a.desc || num(a.valor))).map(a => {
    const q = a.qtd === '' || a.qtd == null ? 1 : num(a.qtd);
    return { desc: a.desc || 'Adicional', qtd: q, valor: num(a.valor), total: r2(q * num(a.valor)) };
  });
  const adic = r2(adics.reduce((s, a) => s + a.total, 0));
  const lancs = (v.lancamentos || []).filter(l => l && TIPO_L[l.tipo])
    .slice().sort((a, b) => (a.data < b.data ? -1 : a.data > b.data ? 1 : 0));
  const soma = t => r2(lancs.filter(l => l.tipo === t).reduce((s, l) => s + num(l.valor), 0));
  const vales = soma('vale'), desc = soma('desconto'), pago = soma('pagamento');
  const saldo = r2(bruto + adic - (vales + desc + pago));
  const houve = lancs.some(l => l.tipo === 'vale' || l.tipo === 'pagamento');
  let status;
  if (saldo > 0) status = houve ? 'parcial' : 'pendente';
  else status = (bruto + adic === 0 && !lancs.length) ? 'sem' : 'quitado';
  return { pres, inteiros, meios, faltas, dias, diasTrab, bruto, memorial, adics, adic, lancs, vales, desc, pago, saldo, status, datas: datasResumidas(pres), conf: conflitos(v) };
}
const memo = new Map(); let memoRev = -1;
function calc(v) {
  if (memoRev !== REV) { memo.clear(); memoRev = REV; }
  let c = memo.get(v.id);
  if (!c) { c = calcular(v); memo.set(v.id, c); }
  return c;
}
function somar(vs) {
  const t = { diaria: 0, salario: 0, producao: 0, nd: 0, ns: 0, np: 0, bruto: 0, adic: 0, vales: 0, desc: 0, pago: 0, saldo: 0, credito: 0, dias: 0, n: vs.length, pessoas: new Set(), st: { pendente: 0, parcial: 0, quitado: 0, sem: 0 } };
  for (const v of vs) {
    const c = calc(v);
    t[v.modalidade] += c.bruto; t['n' + v.modalidade[0]]++;
    t.bruto += c.bruto; t.adic += c.adic; t.vales += c.vales; t.desc += c.desc; t.pago += c.pago;
    if (c.saldo > 0) t.saldo += c.saldo; else t.credito -= c.saldo;
    t.dias += c.dias; t.pessoas.add(v.pessoaId); t.st[c.status]++;
  }
  for (const k of ['diaria', 'salario', 'producao', 'bruto', 'adic', 'vales', 'desc', 'pago', 'saldo', 'credito', 'dias']) t[k] = r2(t[k]);
  return t;
}
const vincsDaComp = c => Object.values(S.vinculos).filter(v => v.comp === c);
const nomeObra = id => (S.obras[id] || {}).nome || '(obra removida)';
const nomePessoa = id => (S.pessoas[id] || {}).nome || '(pessoa removida)';
const porNomePessoa = (a, b) => cmpTxt(nomePessoa(a.pessoaId), nomePessoa(b.pessoaId)) || cmpTxt(a.modalidade, b.modalidade);
const ORD_ST = { andamento: 0, pausada: 1, concluida: 2 };
const obrasOrdenadas = () => Object.values(S.obras).sort((a, b) => (ORD_ST[a.status] ?? 0) - (ORD_ST[b.status] ?? 0) || cmpTxt(a.nome, b.nome));
const pessoasOrdenadas = () => Object.values(S.pessoas).sort((a, b) => cmpTxt(a.nome, b.nome));
const temDados = () => Object.keys(S.obras).length + Object.keys(S.pessoas).length + Object.keys(S.vinculos).length > 0;
const temExemplo = () => [S.obras, S.pessoas, S.vinculos].some(m => Object.values(m).some(x => x.exemplo));
function compsOpcoes() {
  const set = new Set();
  const h = compHoje();
  for (let k = -24; k <= 12; k++) set.add(addMes(h, k));
  for (const v of Object.values(S.vinculos)) if (ehComp(v.comp)) set.add(v.comp);
  set.add(UI.comp);
  return Array.from(set).sort().reverse();
}

/* ---------------- armazenamento: Firebase (login + Firestore) ----------------
   Os dados ficam no Firebase do dono do app e são os mesmos para toda a equipe:
     config/empresa · obras/{id} · pessoas/{id} · vinculos/{id} · membros/{email}
   O Firestore também guarda uma cópia no aparelho: dá para lançar sem internet,
   e ele envia sozinho quando a conexão volta. Cada alteração grava só os campos
   que mudaram (um dia do calendário, um lançamento), para duas pessoas mexerem
   no mesmo vínculo ao mesmo tempo sem uma apagar o que a outra fez. */
const FBCFG = (() => {
  try { if (typeof firebaseConfig !== 'undefined' && firebaseConfig) return firebaseConfig; } catch (e) { /* ignora */ }
  return window.firebaseConfig || null;
})();
const COLS = ['obras', 'pessoas', 'vinculos'];
const PAPEIS = { admin: 'Administrador', editor: 'Editor', leitor: 'Só consulta' };
const PAPEIS_DESC = { admin: 'lança, edita e libera pessoas', editor: 'lança e edita', leitor: 'vê só as próprias presenças' };
const Store = {
  fase: 'iniciando', // iniciando · semconfig · erro · entrar · verificar · conectando · pendente · semregras · semdb · ok
  erroMsg: '', auth: null, db: null, user: null, email: '', nome: '', papel: '',
  carregado: false, recebido: {}, nuvem: {}, cache: {}, online: navigator.onLine !== false,
  pend: 0, erroGrav: '', erroAssin: '', somenteLeitura: false, ultimoSalvo: 0,
  unsubs: [], unsubMembro: null, membros: {}, tentouDono: false, instalar: null, atualizacao: null,
  pessoaId: '',  // Só consulta: a pessoa do cadastro ligada a esta conta (membros/{email}.pessoaId)
  pubToken: '', pub: null, pubPronto: false, pubErro: '', unsubPub: null, pubSemRegra: false // link público
};
const T = new Map();      // alterações deste aparelho esperando o envio, por documento
const LOTE = new Set();   // documentos sendo gravados em lote (importação, exemplo)
const BASE = new Map();   // último estado conhecido de cada documento, no formato da nuvem (null = não existe)
const REMOTO = new Map(); // o que chegou da nuvem enquanto havia alteração local esperando (null = excluído)
let RESTAURAR = null;     // modal a reabrir depois de recarregar a página

const souAdmin = () => Store.papel === 'admin';
// "Só consulta" vê só as próprias presenças (aba Presenças) e a Config com a conta.
const soConsulta = () => Store.papel === 'leitor';
const ABAS_CONSULTA = ['presencas', 'config'];
function podeEditar() {
  if (Store.fase !== 'ok' || !Store.carregado) { toast('Aguarde: carregando os dados…'); return false; }
  if (Store.papel === 'leitor') { toast('Seu acesso é só de consulta.'); return false; }
  if (Store.somenteLeitura) { toast('Sem permissão para salvar. Fale com o administrador.'); return false; }
  return true;
}
function exigirAdmin() {
  if (!podeEditar()) return false;
  if (!souAdmin()) { toast('Só um administrador pode fazer isso.'); return false; }
  return true;
}
function gravarItem(col, obj, atraso = 0) { S[col][obj.id] = obj; mudou(); persistir(col, obj.id, atraso); agendarPublicos(); }
function apagarItem(col, id) { delete S[col][id]; mudou(); persistir(col, id, 0); agendarPublicos(); }
function gravarConfig(cfg) { S.config = { ...CFG_PADRAO, ...cfg }; mudou(); persistir('config', 'empresa', 0); agendarPublicos(); }
const chave = (col, id) => (col === 'config' ? 'config/empresa' : col + '/' + id);
const partes = key => { const i = key.indexOf('/'); return [key.slice(0, i), key.slice(i + 1)]; };
const refDoc = (col, id) => (col === 'config' ? FB.doc(Store.db, 'config', 'empresa') : FB.doc(Store.db, col, id));
const estadoLocal = (col, id) => (col === 'config' ? S.config : S[col][id]);

/* Igualdade profunda que ignora a ordem das chaves (a nuvem devolve em outra ordem). */
function igual(a, b) {
  if (a === b) return true;
  if (a === null || b === null || typeof a !== 'object' || typeof b !== 'object') return Number.isNaN(a) && Number.isNaN(b);
  if (Array.isArray(a) !== Array.isArray(b)) return false;
  if (Array.isArray(a)) return a.length === b.length && a.every((x, i) => igual(x, b[i]));
  const ka = Object.keys(a).filter(k => a[k] !== undefined), kb = Object.keys(b).filter(k => b[k] !== undefined);
  return ka.length === kb.length && ka.every(k => Object.prototype.hasOwnProperty.call(b, k) && igual(a[k], b[k]));
}
/* Na nuvem, os lançamentos de um vínculo ficam num mapa por id (lanc.{id}), para cada um
   poder ser gravado sozinho. No app eles continuam sendo uma lista (lancamentos). */
function paraNuvem(col, obj) {
  if (!obj) return null;
  const o = clone(obj);
  if (col === 'vinculos') {
    const lanc = {};
    for (const l of o.lancamentos || []) if (l && l.id) { const { id, ...resto } = l; lanc[id] = resto; }
    delete o.lancamentos;
    o.lanc = lanc;
    if (!o.presencas || typeof o.presencas !== 'object') o.presencas = {};
  }
  return o;
}
function daNuvem(col, dados, id) {
  const o = clone(dados || {});
  o.id = id;
  if (col === 'vinculos') {
    const lanc = o.lanc && typeof o.lanc === 'object' && !Array.isArray(o.lanc) ? o.lanc : null;
    o.lancamentos = lanc ? Object.entries(lanc).map(([lid, l]) => ({ ...l, id: lid })) : (Array.isArray(o.lancamentos) ? o.lancamentos : []);
    delete o.lanc;
    if (!o.presencas || typeof o.presencas !== 'object') o.presencas = {};
  }
  return o;
}
const MAPAS = { vinculos: ['presencas', 'lanc'] };
/* Campos que mudaram entre dois estados, já no formato de updateDoc: [campo, valor, campo, valor…]. */
function diferencas(col, antes, depois) {
  const out = [];
  const mapas = MAPAS[col] || [];
  const chaves = new Set([...Object.keys(antes || {}), ...Object.keys(depois || {})]);
  for (const k of chaves) {
    const a = antes ? antes[k] : undefined, b = depois[k];
    const ehMapa = x => x && typeof x === 'object' && !Array.isArray(x);
    if (mapas.includes(k) && ehMapa(a) && ehMapa(b)) {
      for (const sk of new Set([...Object.keys(a), ...Object.keys(b)])) {
        if (!igual(a[sk], b[sk])) out.push(new FB.FieldPath(k, sk), b[sk] === undefined ? FB.deleteField() : b[sk]);
      }
    } else if (!igual(a, b)) out.push(new FB.FieldPath(k), b === undefined ? FB.deleteField() : b);
  }
  return out;
}

function persistir(col, id, atraso) {
  const key = chave(col, id);
  clearTimeout(T.get(key));
  T.set(key, setTimeout(() => enviar(key), atraso));
  atualizarStatus();
}
function enviar(key) {
  clearTimeout(T.get(key)); T.delete(key);
  if (!Store.db || Store.fase !== 'ok') { atualizarStatus(); return; }
  const [col, id] = partes(key);
  const local = estadoLocal(col, id);
  const novo = local ? paraNuvem(col, local) : null;
  const antes = BASE.get(key);                               // undefined = ainda não visto
  const remoto = REMOTO.has(key) ? REMOTO.get(key) : undefined;
  REMOTO.delete(key);
  const ref = refDoc(col, id);
  let p = null;
  if (!(remoto === null && antes && novo)) apagarLinkAntigo(col, antes, novo);
  if (!novo) {
    if (antes !== null && remoto !== null) p = FB.deleteDoc(ref);
    BASE.set(key, null);
  } else if (remoto === null && antes) {
    // outra pessoa excluiu enquanto você mexia: fica valendo a exclusão
    aplicarRemoto(col, id, null); mudou(); agendarRender();
    toast('Este registro foi excluído por outra pessoa.');
  } else if (!antes) {
    p = FB.setDoc(ref, novo); BASE.set(key, novo);
  } else {
    const dif = diferencas(col, antes, novo);
    if (dif.length) { p = FB.updateDoc(ref, ...dif); BASE.set(key, novo); }
    else if (remoto !== undefined && aplicarRemoto(col, id, remoto)) { mudou(); agendarRender(); }
  }
  if (p) acompanhar(p);
  atualizarStatus();
}
/* Manda já o que está esperando (ao fechar o app, trocar de aba ou sair). */
function descarregarPendentes() { for (const key of Array.from(T.keys())) enviar(key); }
function acompanhar(p) {
  Store.pend++;
  p.then(() => {
    Store.ultimoSalvo = Date.now();
    if (Store.erroGrav && Store.erroGrav !== 'permissao') { Store.erroGrav = ''; renderAvisos(); }
  }, e => tratarErroGrav(e)).finally(() => { Store.pend = Math.max(0, Store.pend - 1); atualizarStatus(); });
  atualizarStatus();
}
function tratarErroGrav(e) {
  const code = String((e && e.code) || '').replace(/^firestore\//, '');
  console.error(e);
  if (code === 'not-found') { toast('Um registro que você alterou tinha sido excluído por outra pessoa.'); return; }
  if (code === 'permission-denied') { Store.somenteLeitura = true; Store.erroGrav = 'permissao'; }
  else if (code === 'resource-exhausted') Store.erroGrav = 'cota';
  else Store.erroGrav = code || 'erro';
  renderAvisos(); atualizarStatus();
}
/* Aplica no app o que veio da nuvem. Devolve true se mudou alguma coisa. */
function aplicarRemoto(col, id, dados) {
  const key = chave(col, id);
  if (!dados) {
    BASE.set(key, null);
    if (col === 'config') { const nd = { ...CFG_PADRAO }; if (igual(nd, S.config)) return false; S.config = nd; return true; }
    if (!S[col][id]) return false;
    delete S[col][id];
    return true;
  }
  const nuvem = clone(dados);
  BASE.set(key, nuvem);
  if (col === 'config') {
    const nd = { ...CFG_PADRAO, ...nuvem };
    if (igual(nd, S.config)) return false;
    S.config = nd;
    return true;
  }
  const nd = daNuvem(col, nuvem, id);
  if (igual(nd, S[col][id])) return false;
  S[col][id] = nd;
  return true;
}
function pararDados() {
  for (const u of Store.unsubs) { try { u(); } catch (e) { /* ignora */ } }
  Store.unsubs = [];
}
function limparDados() {
  pararDados();
  for (const t of T.values()) clearTimeout(t);
  T.clear(); LOTE.clear(); BASE.clear(); REMOTO.clear();
  S.obras = {}; S.pessoas = {}; S.vinculos = {}; S.config = { ...CFG_PADRAO };
  Store.carregado = false; Store.recebido = {}; Store.nuvem = {}; Store.cache = {}; Store.membros = {};
  Store.erroGrav = ''; Store.erroAssin = ''; Store.somenteLeitura = false;
  UI.abertos = {};
  mudou();
}
const semNuvem = () => Object.values(Store.cache).some(Boolean);
const tudoDaNuvem = () => ['config', ...COLS].every(k => Store.nuvem[k]);
function iniciarDados() {
  pararDados();
  Store.carregado = false; Store.recebido = {}; Store.nuvem = {}; Store.cache = {};
  const opts = { includeMetadataChanges: true };
  const fim = (k, snap) => {
    const jaNuvem = tudoDaNuvem();
    Store.recebido[k] = true;
    Store.cache[k] = !!snap.metadata.fromCache;
    if (!snap.metadata.fromCache) Store.nuvem[k] = true;
    if (Store.erroAssin) { Store.erroAssin = ''; renderAvisos(); }
    if (!Store.carregado && ['config', ...COLS].every(x => Store.recebido[x])) {
      Store.carregado = true; mudou(); render(); restaurarModal(); agendarPublicos();
    } else if (!jaNuvem && tudoDaNuvem()) agendarRender(); // a nuvem respondeu: sai do "Carregando" se o aparelho estava vazio
    atualizarStatus();
  };
  try {
    Store.unsubs.push(FB.onSnapshot(refDoc('config'), opts, snap => {
      const key = 'config/empresa';
      const dados = snap.exists() ? snap.data() : null;
      if (T.has(key) || LOTE.has(key)) REMOTO.set(key, dados ? clone(dados) : null);
      else if (aplicarRemoto('config', 'empresa', dados)) { mudou(); agendarRender(); }
      fim('config', snap);
    }, erroAssinatura));
    for (const col of COLS) {
      Store.unsubs.push(FB.onSnapshot(FB.collection(Store.db, col), opts, snap => {
        let alterou = false;
        for (const ch of snap.docChanges(opts)) {
          const id = ch.doc.id, key = chave(col, id);
          const dados = ch.type === 'removed' ? null : ch.doc.data();
          if (T.has(key) || LOTE.has(key)) { REMOTO.set(key, dados ? clone(dados) : null); continue; }
          alterou = aplicarRemoto(col, id, dados) || alterou;
        }
        if (alterou) { mudou(); agendarRender(); }
        fim(col, snap);
      }, erroAssinatura));
    }
    Store.unsubs.push(FB.onSnapshot(FB.collection(Store.db, 'membros'), snap => {
      const m = {};
      for (const d of snap.docs) m[d.id] = { ...d.data(), email: d.id };
      Store.membros = m;
      if (UI.tab === 'config') agendarRender();
    }, e => console.warn('membros', e)));
  } catch (e) { erroAssinatura(e); }
}
function erroAssinatura(e) {
  const code = String((e && e.code) || '');
  console.error(e);
  if (code === 'permission-denied') {
    // o acesso foi retirado ou as regras mudaram
    limparDados(); Store.fase = 'semregras'; Store.erroMsg = code; render(); return;
  }
  Store.erroAssin = code || 'erro';
  renderAvisos(); atualizarStatus();
}
async function gravarLote(ops, aoProgresso) {
  let ok = 0, falhas = 0;
  const proms = [];
  for (const o of ops) LOTE.add(chave(o.col, o.id));
  for (let i = 0; i < ops.length; i++) {
    const { col, id } = ops[i];
    const key = chave(col, id);
    clearTimeout(T.get(key)); T.delete(key); REMOTO.delete(key);
    const local = estadoLocal(col, id);
    const ref = refDoc(col, id);
    let p;
    apagarLinkAntigo(col, BASE.get(key), local);
    if (local) { const n = paraNuvem(col, local); p = FB.setDoc(ref, n); BASE.set(key, n); }
    else { p = FB.deleteDoc(ref); BASE.set(key, null); }
    LOTE.delete(key);
    Store.pend++;
    proms.push(p.then(() => { ok++; }, e => { falhas++; tratarErroGrav(e); }).finally(() => { Store.pend = Math.max(0, Store.pend - 1); atualizarStatus(); }));
    if (i % 25 === 24) { if (aoProgresso) aoProgresso(i + 1, ops.length); await espera(0); }
  }
  if (aoProgresso) aoProgresso(ops.length, ops.length);
  agendarPublicos();
  atualizarStatus();
  // Espera a nuvem confirmar por alguns segundos; sem internet, fica salvo no aparelho e segue depois.
  const confirmou = await Promise.race([Promise.all(proms).then(() => true), espera(6000).then(() => false)]);
  if (confirmou) Store.ultimoSalvo = Date.now();
  return { ok, falhas, pendente: !confirmou };
}

/* ---------------- login e acesso ---------------- */
function configOk() {
  const c = FBCFG;
  return !!(c && typeof c === 'object' && c.apiKey && c.projectId && c.appId && !/COLE_AQUI|SEU-PROJETO/i.test(String(c.apiKey) + ' ' + String(c.projectId)));
}
function iniciarFirebase() {
  if (!window.FB) { Store.fase = 'erro'; Store.erroMsg = 'Não foi possível carregar o Firebase (arquivo vendor/firebase.js).'; render(); return; }
  if (!configOk()) { Store.fase = 'semconfig'; render(); return; }
  try {
    const app = FB.initializeApp(FBCFG);
    Store.auth = FB.initializeAuth(app, { persistence: [FB.indexedDBLocalPersistence, FB.browserLocalPersistence] });
    try { Store.auth.languageCode = 'pt-BR'; } catch (e) { /* ignora */ }
    let cache;
    try { cache = FB.persistentLocalCache({ tabManager: FB.persistentMultipleTabManager() }); } catch (e) { cache = FB.memoryLocalCache(); }
    Store.db = FB.initializeFirestore(app, { localCache: cache, ignoreUndefinedProperties: true });
    if (Store.fase === 'publico') iniciarPublico();
  } catch (e) {
    console.error(e);
    Store.fase = 'erro'; Store.erroMsg = 'A configuração do Firebase (firebase-config.js) não foi aceita: ' + ((e && e.message) || e); render(); return;
  }
  FB.onAuthStateChanged(Store.auth, u => aoMudarUsuario(u), e => console.error(e));
}
function aoMudarUsuario(u) {
  if (Store.saindo) return; // a página vai recarregar
  if (Store.fase === 'publico') { if (!u) lembrarLink(Store.pubToken); return; } // aberto por um link de presenças
  if (Store.unsubMembro) { try { Store.unsubMembro(); } catch (e) { /* ignora */ } Store.unsubMembro = null; }
  limparDados();
  Store.user = u || null; Store.papel = ''; Store.tentouDono = false;
  Store.email = u && u.email ? u.email.toLowerCase() : '';
  Store.nome = (u && u.displayName) || '';
  if (!u) {
    const lembrado = linkLembrado(); // celular de quem recebeu o link: o ícone da tela inicial abre as presenças
    if (lembrado) { Store.pubToken = lembrado; Store.fase = 'publico'; iniciarPublico(); render(); return; }
    Store.fase = 'entrar'; render(); return;
  }
  if (!u.emailVerified) { Store.fase = 'verificar'; render(); return; }
  Store.fase = 'conectando'; render();
  vigiarMembro();
}
/* Acompanha o cadastro desta pessoa em membros/{email}: entra quando for liberada e
   percebe na hora se o papel mudar ou o acesso for retirado. */
function vigiarMembro() {
  if (Store.unsubMembro) { try { Store.unsubMembro(); } catch (e) { /* ignora */ } }
  const ref = FB.doc(Store.db, 'membros', Store.email);
  Store.unsubMembro = FB.onSnapshot(ref, { includeMetadataChanges: true }, snap => {
    const m = snap.exists() ? snap.data() : null;
    if (!m) {
      if (snap.metadata.fromCache) return; // espera a resposta da nuvem
      if (Store.fase === 'ok') { limparDados(); Store.papel = ''; Store.fase = 'pendente'; render(); toast('Seu acesso foi retirado por um administrador.'); setTimeout(apagarCopiaLocal, 1500); return; } // acesso retirado
      if (!Store.tentouDono) { Store.tentouDono = true; tentarComoDono(ref); return; }
      Store.papel = ''; Store.fase = 'pendente'; render();
      return;
    }
    const papel = PAPEIS[m.papel] ? m.papel : 'leitor';
    const antes = Store.papel;
    Store.papel = papel;
    const pid = typeof m.pessoaId === 'string' ? m.pessoaId : '';
    if (pid !== Store.pessoaId) { Store.pessoaId = pid; if (Store.fase === 'ok' && antes === papel) agendarRender(); }
    if (Store.fase !== 'ok') {
      Store.fase = 'ok';
      iniciarDados(); render();
      atualizarMeuCadastro(ref, m);
    } else if (antes !== papel) {
      Store.somenteLeitura = false; Store.erroGrav = '';
      renderManter(); toast(`Seu acesso agora é: ${PAPEIS[papel]}.`);
    }
  }, e => {
    console.error(e);
    const code = String((e && e.code) || '');
    limparDados();
    Store.erroMsg = code;
    Store.fase = /not-found|failed-precondition/.test(code) || /does not exist|not exist/i.test(String(e && e.message)) ? 'semdb' : 'semregras';
    render();
  });
}
/* O dono do app (e-mail escrito nas regras do Firestore) vira administrador no primeiro acesso.
   Para os outros, as regras recusam e a pessoa fica aguardando liberação. */
async function tentarComoDono(ref) {
  try {
    const criado = await FB.runTransaction(Store.db, async tx => {
      const s = await tx.get(ref);
      if (s.exists()) return false;
      tx.set(ref, { email: Store.email, nome: Store.nome || '', papel: 'admin', criadoEm: FB.serverTimestamp(), criadoPor: Store.email });
      return true;
    });
    if (criado) toast('Bem-vindo! Você é o administrador do app.');
  } catch (e) {
    if (Store.fase !== 'ok') { Store.papel = ''; Store.fase = 'pendente'; render(); }
  }
}
function atualizarMeuCadastro(ref, m) {
  const nome = Store.nome || m.nome || '';
  const ult = m.ultimoAcesso && typeof m.ultimoAcesso.toMillis === 'function' ? m.ultimoAcesso.toMillis() : 0;
  if (nome === (m.nome || '') && Date.now() - ult < 12 * 3600e3) return;
  FB.updateDoc(ref, { nome, ultimoAcesso: FB.serverTimestamp() }).catch(e => console.warn('cadastro', e));
}
const ERROS_AUTH = {
  'auth/invalid-email': 'E-mail inválido.',
  'auth/missing-email': 'Informe o e-mail.',
  'auth/missing-password': 'Informe a senha.',
  'auth/invalid-credential': 'E-mail ou senha incorretos.',
  'auth/invalid-login-credentials': 'E-mail ou senha incorretos.',
  'auth/wrong-password': 'E-mail ou senha incorretos.',
  'auth/user-not-found': 'E-mail ou senha incorretos.',
  'auth/email-already-in-use': 'Já existe uma conta com esse e-mail. Use “Entrar” ou “Esqueci a senha”.',
  'auth/weak-password': 'A senha precisa ter pelo menos 6 caracteres.',
  'auth/password-does-not-meet-requirements': 'A senha não atende às exigências definidas no Firebase.',
  'auth/too-many-requests': 'Muitas tentativas seguidas. Espere alguns minutos e tente de novo.',
  'auth/network-request-failed': 'Sem conexão com a internet. Conecte e tente de novo.',
  'auth/user-disabled': 'Esta conta foi desativada no Firebase.',
  'auth/operation-not-allowed': 'O login por e-mail e senha não está ativado no Firebase (Authentication › Sign-in method).',
  'auth/configuration-not-found': 'O login (Authentication) ainda não foi ativado no projeto do Firebase.',
  'auth/invalid-api-key': 'A chave apiKey em firebase-config.js está errada.'
};
function msgAuth(e) {
  const code = String((e && e.code) || '');
  if (code.startsWith('auth/api-key-not-valid')) return ERROS_AUTH['auth/invalid-api-key'];
  return ERROS_AUTH[code] || `Não deu certo (${code || (e && e.message) || 'erro'}).`;
}
const urlApp = () => location.origin + location.pathname.replace(/index\.html$/, '');
async function mandarVerificacao(u) {
  try { await FB.sendEmailVerification(u, { url: urlApp() }); }
  catch (e) {
    // domínio ainda não autorizado no Firebase: manda sem o botão de voltar ao app
    if (/unauthorized-continue-uri|invalid-continue-uri|unauthorized-domain/.test(String(e && e.code))) await FB.sendEmailVerification(u);
    else throw e;
  }
}
async function conferirVerificacao(silencioso) {
  const u = Store.auth && Store.auth.currentUser;
  if (!u) return;
  try {
    await FB.reload(u);
    if (u.emailVerified) { await u.getIdToken(true); aoMudarUsuario(u); return; }
    if (!silencioso) toast('Ainda não consta como confirmado. Toque no link do e-mail e tente de novo.');
  } catch (e) { if (!silencioso) toast(msgAuth(e)); }
}
async function sair() {
  if (Store.db && (Store.pend || T.size)) {
    descarregarPendentes();
    if (!Store.online) {
      const ok = await confirmar({ titulo: 'Sair sem internet?', msg: 'Há alterações que ainda não foram para a nuvem. Se sair agora, elas se perdem. Conecte à internet e espere aparecer “Sincronizado” antes de sair.', ok: 'Sair mesmo assim', perigo: true });
      if (!ok) return;
    } else {
      toast('Enviando as últimas alterações…');
      try { await Promise.race([FB.waitForPendingWrites(Store.db), espera(8000)]); } catch (e) { /* ignora */ }
    }
  }
  try { sessionStorage.removeItem(SS_KEY); history.replaceState(null, '', location.pathname); } catch (e) { /* ignora */ }
  Store.saindo = true; Store.fase = 'saindo'; render();
  try { await FB.signOut(Store.auth); } catch (e) { /* ignora */ }
  // apaga a cópia dos dados guardada neste aparelho
  try { await FB.terminate(Store.db); await FB.clearIndexedDbPersistence(Store.db); } catch (e) { /* outra aba aberta: segue */ }
  location.reload();
}

/* ---------------- backup: formato e validação ---------------- */
function dadosParaBackup() {
  return { app: APP, formato: FORMATO, versao: VERSAO, exportadoEm: agoraTxt(), config: clone(S.config),
    obras: Object.values(S.obras).map(clone), pessoas: Object.values(S.pessoas).map(clone), vinculos: Object.values(S.vinculos).map(clone) };
}
const ID_OK = /^[A-Za-z0-9_\-.~:@+]{1,120}$/;
const idValido = id => typeof id === 'string' && ID_OK.test(id) && id !== '.' && id !== '..';
const txt = (v, max = 300) => (v == null ? '' : String(v)).slice(0, max);
const numOuVazio = v => { if (v === '' || v == null) return ''; const n = typeof v === 'number' ? v : parseNum(v); return Number.isFinite(n) ? n : ''; };
function normalizarBackup(d) {
  if (!d || typeof d !== 'object' || Array.isArray(d)) throw new Error('O conteúdo não é um backup válido do Herbas diárias.');
  const lista = k => (Array.isArray(d[k]) ? d[k] : d[k] && typeof d[k] === 'object' ? Object.values(d[k]) : []);
  const mapa = new Map();
  const fixId = (id, p) => { if (idValido(id)) return id; const k = String(id); if (!mapa.has(k)) mapa.set(k, novoId(p)); return mapa.get(k); };
  const ex = o => (o.exemplo ? { exemplo: true } : {});
  const obras = lista('obras').filter(o => o && typeof o === 'object' && o.nome).map(o => ({
    id: fixId(o.id, 'o'), nome: txt(o.nome, 120), cliente: txt(o.cliente, 120), endereco: txt(o.endereco, 200),
    inicio: ehData(o.inicio) ? o.inicio : '', status: STATUS_OBRA[o.status] ? o.status : 'andamento', ...ex(o) }));
  const pessoas = lista('pessoas').filter(p => p && typeof p === 'object' && p.nome).map(p => ({
    id: fixId(p.id, 'p'), nome: txt(p.nome, 120), funcao: txt(p.funcao, 80), telefone: txt(p.telefone, 40),
    pixTipo: PIX_TIPOS.includes(p.pixTipo) ? p.pixTipo : '', pixChave: txt(p.pixChave, 140), ...(tokenOk(p.link) ? { link: p.link } : {}), ...ex(p) }));
  const vinculos = lista('vinculos').filter(v => v && typeof v === 'object' && MOD[v.modalidade] && ehComp(v.comp)).map(v => limparVinculo(v, fixId));
  const c = d.config && typeof d.config === 'object' ? d.config : null;
  const config = c ? { ...CFG_PADRAO, empresa: txt(c.empresa, 80) || CFG_PADRAO.empresa, telefone: txt(c.telefone, 40), documento: txt(c.documento, 40),
    finalConferencia: txt(c.finalConferencia ?? CFG_PADRAO.finalConferencia, 400), finalQuitacao: txt(c.finalQuitacao ?? CFG_PADRAO.finalQuitacao, 400),
    reciboFaltas: c.reciboFaltas !== false, reciboObs: c.reciboObs !== false } : null;
  if (!obras.length && !pessoas.length && !vinculos.length && !config) throw new Error('Nenhum dado encontrado no backup.');
  return { config, obras, pessoas, vinculos, exportadoEm: txt(d.exportadoEm, 40) };
}
function limparVinculo(v, fixId) {
  const pres = {};
  for (const [dt, e] of Object.entries(v.presencas || {})) {
    if (!ehData(dt) || !e || typeof e !== 'object') continue;
    const p = Number(e.p);
    if (p !== 1 && p !== 0.5 && p !== 0) continue;
    pres[dt] = { p, ...(e.obs ? { obs: txt(e.obs, 140) } : {}), ...(e.ig ? { ig: true } : {}) };
  }
  const lancs = (Array.isArray(v.lancamentos) ? v.lancamentos : []).filter(l => l && TIPO_L[l.tipo] && ehData(l.data)).map(l => ({
    id: idValido(l.id) ? l.id : novoId('l'), data: l.data, tipo: l.tipo, valor: r2(Math.abs(num(l.valor))), forma: txt(l.forma, 40), obs: txt(l.obs, 200), ...(l.por ? { por: txt(l.por, 80) } : {}) }));
  const ad = (Array.isArray(v.adicionais) ? v.adicionais : []).filter(a => a && typeof a === 'object')
    .map(a => ({ desc: txt(a.desc, 80), qtd: numOuVazio(a.qtd), valor: numOuVazio(a.valor) })).slice(0, 20);
  return {
    id: fixId(v.id, 'v'), obraId: fixId(v.obraId, 'o'), pessoaId: fixId(v.pessoaId, 'p'), comp: v.comp, funcao: txt(v.funcao, 80),
    inicio: ehData(v.inicio) ? v.inicio : '', modalidade: v.modalidade,
    valorDiaria: numOuVazio(v.valorDiaria), salario: numOuVazio(v.salario),
    salModo: v.salModo === 'proporcional' ? 'proporcional' : 'cheio', salDias: v.salDias === 'manual' ? 'manual' : 'calendario', salDiasManual: numOuVazio(v.salDiasManual),
    prodModo: v.prodModo === 'empreitada' ? 'empreitada' : 'unitario', prodDesc: txt(v.prodDesc, 80), qtd: numOuVazio(v.qtd),
    unidade: UNIDADES[v.unidade] ? v.unidade : 'm2', valorUnit: numOuVazio(v.valorUnit), empTotal: numOuVazio(v.empTotal), empPct: numOuVazio(v.empPct),
    adicionais: ad, presencas: pres, lancamentos: lancs, obs: txt(v.obs, 300), ...(v.exemplo ? { exemplo: true } : {})
  };
}
function aplicarDados(d, substituir) {
  if (substituir) { S.obras = {}; S.pessoas = {}; S.vinculos = {}; }
  if (d.config) S.config = { ...CFG_PADRAO, ...d.config };
  for (const o of d.obras) S.obras[o.id] = o;
  for (const p of d.pessoas) S.pessoas[p.id] = p;
  for (const v of d.vinculos) S.vinculos[v.id] = v;
  mudou();
}

/* ---------------- dados de exemplo (gerados para o mês atual) ---------------- */
function gerarExemplo() {
  const C = compHoje(), P = addMes(C, -1), PP = addMes(C, -2);
  const uteis = c => { const o = []; for (let d = 1; d <= diasNoMes(c); d++) { const s = c + '-' + pad(d); const w = dow(s); if (w >= 1 && w <= 5) o.push(s); } return o; };
  const sabados = c => { const o = []; for (let d = 1; d <= diasNoMes(c); d++) { const s = c + '-' + pad(d); if (dow(s) === 6) o.push(s); } return o; };
  const uC = uteis(C), uP = uteis(P), sC = sabados(C);
  const pres = (lista, esp = {}) => { const o = {}; lista.forEach((d, i) => { o[d] = esp[i] || { p: 1 }; }); return o; };
  const L = (id, data, tipo, valor, forma, obs) => ({ id, data, tipo, valor, forma, obs });
  const base = { funcao: '', inicio: '', valorDiaria: '', salario: '', salModo: 'cheio', salDias: 'calendario', salDiasManual: '', prodModo: 'unitario', prodDesc: '', qtd: '', unidade: 'm2', valorUnit: '', empTotal: '', empPct: '', adicionais: [], presencas: {}, lancamentos: [], obs: '', exemplo: true };
  const obras = [
    { id: 'o-ex-alpha', nome: 'Residencial Alpha', cliente: 'Construtora Horizonte Ltda.', endereco: 'Rua das Acácias, 120 — Jardim Primavera', inicio: PP + '-05', status: 'andamento', exemplo: true },
    { id: 'o-ex-centro', nome: 'Reforma Comercial Centro', cliente: 'Loja Bom Preço', endereco: 'Av. Getúlio Vargas, 850 — Centro', inicio: P + '-16', status: 'andamento', exemplo: true }
  ];
  const pessoas = [
    { id: 'p-ex-joao', nome: 'João Batista Ferreira', funcao: 'Pedreiro', telefone: '(00) 98765-4321', pixTipo: 'CPF/CNPJ', pixChave: '123.456.789-00', exemplo: true },
    { id: 'p-ex-marcos', nome: 'Marcos Antônio Souza', funcao: 'Servente', telefone: '(00) 91234-5678', pixTipo: 'Celular', pixChave: '(00) 91234-5678', exemplo: true },
    { id: 'p-ex-carlos', nome: 'Carlos Eduardo Lima', funcao: 'Mestre de obras', telefone: '(00) 99876-1234', pixTipo: 'E-mail', pixChave: 'carlos.lima@example.com', exemplo: true },
    { id: 'p-ex-rafael', nome: 'Rafael Gomes', funcao: 'Azulejista', telefone: '(00) 99555-0101', pixTipo: 'Aleatória', pixChave: '7f3c2a10-5b6e-4d8f-9a21-0c4e8b2d6f13', exemplo: true },
    { id: 'p-ex-ana', nome: 'Ana Paula Ribeiro', funcao: 'Eletricista', telefone: '(00) 99444-2020', pixTipo: '', pixChave: '', exemplo: true }
  ];
  const vinculos = [
    { ...base, id: 'v-ex-joao-alpha', obraId: 'o-ex-alpha', pessoaId: 'p-ex-joao', comp: C, funcao: 'Pedreiro', inicio: C + '-01', modalidade: 'diaria', valorDiaria: 180,
      presencas: pres(uC.slice(0, 14), { 6: { p: 0, obs: 'Faltou — avisou no dia anterior' }, 8: { p: 0.5, obs: 'Choveu à tarde, obra parada' } }),
      adicionais: [{ desc: 'Hora extra', qtd: 6, valor: 25 }],
      lancamentos: [L('l-ex-1', uC[3], 'vale', 300, 'PIX', 'Adiantamento da quinzena'), L('l-ex-2', uC[9], 'vale', 200, 'Dinheiro', 'Pedido em mãos')] },
    { ...base, id: 'v-ex-carlos-alpha', obraId: 'o-ex-alpha', pessoaId: 'p-ex-carlos', comp: C, funcao: 'Mestre de obras', inicio: PP + '-05', modalidade: 'salario', salario: 4200, salModo: 'cheio',
      lancamentos: [L('l-ex-3', uC[9], 'vale', 1500, 'PIX', 'Adiantamento quinzenal'), L('l-ex-4', uC[10], 'desconto', 85, '', 'Botina extra (EPI)')] },
    { ...base, id: 'v-ex-rafael-alpha', obraId: 'o-ex-alpha', pessoaId: 'p-ex-rafael', comp: C, funcao: 'Azulejista', inicio: C + '-01', modalidade: 'producao', prodModo: 'unitario', prodDesc: 'Assentamento de porcelanato', qtd: 86.5, unidade: 'm2', valorUnit: 32 },
    { ...base, id: 'v-ex-joao-centro', obraId: 'o-ex-centro', pessoaId: 'p-ex-joao', comp: C, funcao: 'Pedreiro (empreitada)', inicio: sC[0], modalidade: 'producao', prodModo: 'empreitada', prodDesc: 'Reboco da fachada', empTotal: 6000, empPct: 40,
      presencas: pres(sC.slice(0, 2)), lancamentos: [L('l-ex-5', uC[11], 'pagamento', 1000, 'PIX', 'Medição parcial')] },
    { ...base, id: 'v-ex-marcos-centro', obraId: 'o-ex-centro', pessoaId: 'p-ex-marcos', comp: C, funcao: 'Servente', inicio: C + '-01', modalidade: 'diaria', valorDiaria: 120,
      presencas: pres(uC.slice(0, 13), { 7: { p: 0.5, obs: 'Saiu ao meio-dia (combinado)' } }),
      lancamentos: [L('l-ex-6', uC[3], 'vale', 150, 'PIX', ''), L('l-ex-7', uC[8], 'vale', 100, 'Dinheiro', '')] },
    { ...base, id: 'v-ex-ana-centro', obraId: 'o-ex-centro', pessoaId: 'p-ex-ana', comp: C, funcao: 'Eletricista', inicio: uC[5], modalidade: 'salario', salario: 3000, salModo: 'proporcional', salDias: 'calendario',
      presencas: pres(uC.slice(5, 15)) },
    { ...base, id: 'v-ex-marcos-alpha-ant', obraId: 'o-ex-alpha', pessoaId: 'p-ex-marcos', comp: P, funcao: 'Servente', inicio: uP[0], modalidade: 'diaria', valorDiaria: 120,
      presencas: pres(uP.slice(0, 11), { 10: { p: 0.5, obs: 'Sexta-feira até 12h' } }),
      lancamentos: [L('l-ex-8', uP[4], 'vale', 200, 'Dinheiro', ''), L('l-ex-9', uC[2], 'pagamento', 1060, 'PIX', 'Quitação do mês anterior')] }
  ];
  return { config: null, obras, pessoas, vinculos };
}

/* ============================================================
   Interface: utilidades de tela
   ============================================================ */
let toastT = 0;
function toast(msg) {
  const t = $('#toast');
  t.textContent = msg;
  t.classList.add('on');
  clearTimeout(toastT);
  toastT = setTimeout(() => t.classList.remove('on'), 3000);
}
const fig = (l, v) => `<div><dt>${l}</dt><dd class="num">${brl(v)}</dd></div>`;
const kv = (l, v) => `<div><dt>${l}</dt><dd class="num">${brl(v)}</dd></div>`;
const badge = st => `<span class="badge ${st}">${STATUS_V[st]}</span>`;
const horaTxt = ms => { const d = new Date(ms); return `${pad(d.getHours())}:${pad(d.getMinutes())}`; };
function linhaAdic(a) { return a.qtd === 1 ? `${a.desc}: ${brl(a.total)}` : `${a.desc}: ${numBR(a.qtd)} × ${brl(a.valor)} = ${brl(a.total)}`; }
const emApp = () => { try { return matchMedia('(display-mode: standalone)').matches || navigator.standalone === true; } catch (e) { return false; } };
const ehIOS = () => /iphone|ipad|ipod/i.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
const lerFlag = k => { try { return localStorage.getItem('herbas-diarias:' + k) === '1'; } catch (e) { return false; } };
const gravarFlag = k => { try { localStorage.setItem('herbas-diarias:' + k, '1'); } catch (e) { /* ignora */ } };
const quemSou = () => (Store.nome || (Store.email || '').split('@')[0] || '').slice(0, 80);
function dataHoraTS(ts) {
  let d = null;
  if (ts && typeof ts.toDate === 'function') d = ts.toDate();
  else if (ts && typeof ts.seconds === 'number') d = new Date(ts.seconds * 1000);
  if (!d || isNaN(d)) return '';
  return `${pad(d.getDate())}/${pad(d.getMonth() + 1)}/${d.getFullYear()} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
}
const LOGO = '<svg class="logo" viewBox="0 0 32 32" aria-hidden="true"><rect width="32" height="32" rx="9" fill="#dff1f7"/><path d="M7 20.5a9 9 0 0 1 18 0z" fill="#06222e"/><rect x="5" y="20.5" width="22" height="3.6" rx="1.8" fill="#ff2e7e"/><rect x="14.6" y="9" width="2.8" height="7" rx="1.2" fill="#dff1f7"/></svg>';

function textoStatus() {
  if (Store.fase !== 'ok') {
    const t = { semconfig: 'Configuração pendente', erro: 'Erro ao iniciar', entrar: 'Entre para usar', verificar: 'Confirme seu e-mail', pendente: 'Acesso aguardando liberação', semregras: 'Sem acesso aos dados', semdb: 'Falta criar o banco de dados' }[Store.fase];
    return [t || 'Conectando…', /^(erro|semregras|semdb)$/.test(Store.fase) ? 'err' : 'wait'];
  }
  if (Store.somenteLeitura || Store.erroGrav === 'permissao') return ['Sem permissão para salvar', 'err'];
  if (Store.erroGrav) return ['Falha ao salvar · veja o aviso', 'err'];
  if (!Store.carregado) return ['Carregando os dados…', 'wait'];
  const esperando = Store.pend || T.size || LOTE.size;
  if (!Store.online) return [esperando ? 'Sem internet · salvo no aparelho, envia depois' : 'Sem internet · usando os dados do aparelho', 'warn'];
  // Ao abrir, o Firebase mostra primeiro a cópia do aparelho e confirma com a nuvem logo depois.
  // Só chama de "sem conexão" se a nuvem não responder em alguns segundos.
  if (semNuvem()) {
    if (!cacheDesde) cacheDesde = Date.now();
    const t = Date.now() - cacheDesde;
    if (t < 8000) { clearTimeout(cacheTimer); cacheTimer = setTimeout(atualizarStatus, 8050 - t); return [esperando ? 'Sincronizando…' : 'Atualizando…', 'wait']; }
    return [esperando ? 'Sem conexão com a nuvem · salvo no aparelho, envia depois' : 'Sem conexão com a nuvem · usando os dados do aparelho', 'warn'];
  }
  cacheDesde = 0;
  if (esperando) return ['Sincronizando…', 'wait'];
  return ['Sincronizado com a equipe', 'ok'];
}
let cacheDesde = 0, cacheTimer = 0;
function atualizarStatus() {
  const [s, cls] = textoStatus();
  const dot = $('#st-dot'), t = $('#st-txt');
  if (dot) { dot.className = 'st-dot ' + cls; dot.setAttribute('aria-label', 'Situação: ' + s); dot.title = s; }
  if (t) t.textContent = s;
}

function renderAvisos() {
  const a = [];
  // curto: versão para celular; fixo: botão continua visível no celular (única saída)
  const add = (k, msg, curto, rot, act, { info = false, fixo = false } = {}) => { if (!UI.fechados[k]) a.push({ k, msg, curto, rot, act, info, fixo }); };
  if (Store.atualizacao) add('versao', 'Há uma versão nova do app pronta para usar.', 'Versão nova do app.', 'Atualizar', 'atualizar-app', { info: true, fixo: true });
  if (Store.fase === 'ok') {
    if (!Store.online) add('offline', 'Sem internet: pode continuar lançando. Tudo fica salvo neste aparelho e vai para a nuvem quando a conexão voltar.', 'Sem internet: segue salvando no aparelho.', '', '', { info: true });
    if (Store.papel === 'leitor') add('leitor', 'Seu acesso é só de consulta: você vê o calendário das suas presenças, sem alterar nada.', 'Acesso só de consulta.', '', '', { info: true });
    if (Store.somenteLeitura || Store.erroGrav === 'permissao') add('ro', 'O Firebase recusou a última alteração por falta de permissão. Seu acesso pode ter mudado: fale com o administrador.', 'Sem permissão para salvar.', '', '');
    else if (Store.erroGrav === 'cota') add('cota', 'O limite diário do plano gratuito do Firebase foi atingido. Alterações podem não ter sido salvas; tente de novo mais tarde e faça um backup.', 'Limite diário do Firebase atingido.', 'Fazer backup', 'bk-exportar');
    else if (Store.erroGrav) add('grav', 'Não foi possível salvar a última alteração na nuvem. Confira a conexão e tente de novo; se continuar, faça um backup.', 'Falha ao salvar a última alteração.', 'Fazer backup', 'bk-exportar');
    if (Store.erroAssin) add('assin', 'Não foi possível receber os dados da nuvem agora. O app mostra o que está salvo neste aparelho.', 'Falha ao receber os dados da nuvem.', '', '');
    if (!emApp() && (Store.instalar || ehIOS()) && !lerFlag('instalar-fechado')) add('instalar', 'Instale o Herbas diárias na tela inicial para abrir como aplicativo, até sem internet.', 'Instale o app na tela inicial.', 'Instalar', 'instalar', { info: true, fixo: true });
    if (temExemplo()) add('exemplo', 'Você está vendo dados de exemplo (Residencial Alpha e Reforma Comercial Centro). Eles aparecem para toda a equipe.', 'Dados de exemplo carregados.', souAdmin() ? 'Remover exemplos' : '', souAdmin() ? 'exemplo-remover' : '', { info: true });
  }
  const el = $('#avisos');
  if (el) el.innerHTML = a.map(x => `<div class="aviso${x.info ? ' info' : ''}">${ic(x.info ? 'sheet' : 'alert')}<p><span class="av-l">${esc(x.msg)}</span><span class="av-c">${esc(x.curto)}</span></p>${x.act ? `<button type="button" class="btn${x.fixo ? '' : ' opc'}" data-act="${x.act}">${esc(x.rot)}</button>` : ''}<button type="button" class="icon-btn" data-act="aviso-fechar" data-k="${x.k}" aria-label="Fechar aviso">${ic('x')}</button></div>`).join('');
}

/* ---------------- telas de acesso (antes de entrar) ---------------- */
function telaAcesso(titulo, corpo) {
  return `<section class="band acesso-band"><div class="wrap acesso-w"><div class="acesso-marca">${LOGO}<span>Herbas diárias</span></div><p class="band-sub">Diárias, salários e produção por obra, com a equipe toda nos mesmos dados.</p></div></section>
  <div class="wrap acesso-w"><div class="card acesso-card">${titulo ? `<h2>${esc(titulo)}</h2>` : ''}${corpo}</div></div>`;
}
const botoesSair = extra => `<div class="btn-row" style="margin-top:16px">${extra || ''}<button type="button" class="btn ghost" data-act="sair">Sair</button></div>`;
function vAcesso() {
  switch (Store.fase) {
    case 'semconfig': return telaAcesso('Falta configurar o Firebase', `<p>Este app guarda os dados no Firebase (Google), mas ainda não sabe qual é o seu projeto.</p>
      <ol class="passos"><li>Crie o projeto em <strong>console.firebase.google.com</strong> e registre um app da Web.</li><li>Copie o bloco <code>const firebaseConfig = {…}</code> para o arquivo <strong>firebase-config.js</strong>, no lugar do que está lá.</li><li>Publique os arquivos de novo e recarregue esta página.</li></ol>
      <p class="small muted" style="margin-top:12px">O passo a passo completo está em docs/CONFIGURAR.md, no repositório do app.</p>`);
    case 'erro': return telaAcesso('Não foi possível iniciar', `<p>${esc(Store.erroMsg)}</p><div class="btn-row" style="margin-top:16px"><button type="button" class="btn pri" data-act="recarregar">Tentar de novo</button></div>`);
    case 'entrar': return telaAcesso('', formAcesso());
    case 'verificar': return telaAcesso('Confirme seu e-mail', `<p>Mandamos um link de confirmação para <strong>${esc(Store.email)}</strong>. Abra o e-mail (olhe também no Spam ou no Lixo eletrônico), toque no link e depois volte aqui.</p>
      ${botoesSair(`<button type="button" class="btn pri big" data-act="ja-confirmei">${ic('check')} Já confirmei</button><button type="button" class="btn" data-act="reenviar">Reenviar e-mail</button>`)}`);
    case 'pendente': return telaAcesso('Acesso aguardando liberação', `<p>Você entrou como <strong>${esc(Store.email)}</strong>, mas este e-mail ainda não foi liberado no app.</p>
      <p style="margin-top:8px">Peça a um administrador para adicionar esse e-mail em <strong>Config › Equipe</strong>. Assim que ele liberar, o app abre sozinho.</p>
      ${botoesSair(`<button type="button" class="btn" data-act="copiar-email">${ic('copy')} Copiar meu e-mail</button><button type="button" class="btn" data-act="tentar-de-novo">Tentar de novo</button>`)}
      <details class="rc-mais" style="margin-top:10px"><summary>Sou o dono do app</summary><p class="small">O dono entra como administrador sozinho no primeiro acesso, desde que o e-mail dele esteja nas regras do Firestore, no lugar de <code>seu-email@exemplo.com</code> (tudo em minúsculas), e que as regras tenham sido publicadas. Confira no console do Firebase, em Firestore Database › Regras, e toque em Tentar de novo.</p></details>`);
    case 'semregras': return telaAcesso('Sem acesso aos dados', `<p>O Firebase recusou o acesso de <strong>${esc(Store.email)}</strong>.</p>
      <ul class="passos small"><li>Se você é o dono do app: confira se as regras do arquivo <strong>firebase/firestore.rules</strong> foram publicadas em Firestore Database › Regras, com o seu e-mail no lugar indicado.</li><li>Se não é: fale com o administrador do app.</li></ul>
      ${botoesSair(`<button type="button" class="btn pri" data-act="tentar-de-novo">Tentar de novo</button>`)}`);
    case 'semdb': return telaAcesso('Falta criar o banco de dados', `<p>O projeto do Firebase ainda não tem o banco Firestore. No console, abra <strong>Firestore Database › Criar banco de dados</strong>, escolha o modo de produção e a região <strong>southamerica-east1 (São Paulo)</strong>. Depois publique as regras e toque em Tentar de novo.</p>
      ${botoesSair(`<button type="button" class="btn pri" data-act="tentar-de-novo">Tentar de novo</button>`)}`);
    default: return telaAcesso('', `<p class="muted">${{ conectando: 'Conferindo seu acesso…', saindo: 'Saindo…' }[Store.fase] || 'Carregando…'}</p>`);
  }
}
function formAcesso() {
  const m = UI.acesso || 'entrar';
  const email = `<label class="fld"><span>E-mail</span><input type="email" id="ac-email" name="email" value="${esc(UI.acEmail || '')}" autocomplete="${m === 'criar' ? 'email' : 'username'}" inputmode="email" autocapitalize="off" spellcheck="false" maxlength="120" required></label>`;
  const verSenha = '<label class="chk"><input type="checkbox" data-ch="ver-senha"> Mostrar senha</label>';
  const msg = UI.acMsg ? `<p class="note small" role="status" style="margin-bottom:12px">${esc(UI.acMsg)}</p>` : '';
  const err = '<p class="err-msg" id="ac-err" role="alert"></p>';
  if (m === 'criar') return `<h2>Criar conta</h2><form data-form="criar" novalidate>
      <label class="fld"><span>Seu nome</span><input id="ac-nome" name="nome" autocomplete="name" maxlength="80" required></label>
      ${email}
      <label class="fld"><span>Senha (pelo menos 6 caracteres)</span><input type="password" id="ac-senha" name="senha" autocomplete="new-password" minlength="6" required></label>
      <label class="fld"><span>Repita a senha</span><input type="password" id="ac-senha2" name="senha2" autocomplete="new-password" minlength="6" required></label>
      ${verSenha}${err}
      <button class="btn pri big" type="submit">${ic('check')} Criar conta</button>
    </form>
    <p class="small muted" style="margin-top:12px">Use o e-mail que o administrador liberou. Depois de criar, confirme pelo link que chega no e-mail.</p>
    <div class="btn-row acesso-links"><button type="button" class="link" data-act="acesso" data-k="entrar">Já tenho conta</button></div>`;
  if (m === 'senha') return `<h2>Criar uma senha nova</h2><form data-form="senha" novalidate>${email}${err}<button class="btn pri big" type="submit">Mandar link por e-mail</button></form>
    <div class="btn-row acesso-links"><button type="button" class="link" data-act="acesso" data-k="entrar">Voltar para entrar</button></div>`;
  return `<h2>Entrar</h2><form data-form="entrar" novalidate>${msg}${email}
      <label class="fld"><span>Senha</span><input type="password" id="ac-senha" name="senha" autocomplete="current-password" required></label>
      ${verSenha}${err}
      <button class="btn pri big" type="submit">Entrar</button>
    </form>
    <div class="btn-row acesso-links"><button type="button" class="link" data-act="acesso" data-k="criar">Criar conta</button><button type="button" class="link" data-act="acesso" data-k="senha">Esqueci a senha</button></div>`;
}
function erroAcesso(msg, campo) {
  const out = $('#ac-err');
  if (out) out.textContent = msg || '';
  for (const x of $$('#view [aria-invalid]')) x.removeAttribute('aria-invalid');
  if (!campo) return;
  const el = document.getElementById(campo);
  if (el) { el.setAttribute('aria-invalid', 'true'); try { el.focus(); } catch (e) { /* ignora */ } }
}
const emailOk = s => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(s);
async function comBotao(f, fn) {
  const b = f.querySelector('[type=submit]');
  if (b) { b.disabled = true; b.setAttribute('aria-busy', 'true'); }
  try { await fn(); } finally { if (b && document.contains(b)) { b.disabled = false; b.removeAttribute('aria-busy'); } }
}
async function entrar(f) {
  const email = f.elements.email.value.trim(), senha = f.elements.senha.value;
  UI.acEmail = email;
  if (!emailOk(email)) return erroAcesso('Informe um e-mail válido.', 'ac-email');
  if (!senha) return erroAcesso('Informe a senha.', 'ac-senha');
  erroAcesso('');
  await comBotao(f, async () => {
    try { await FB.signInWithEmailAndPassword(Store.auth, email, senha); UI.acMsg = ''; }
    catch (e) { erroAcesso(msgAuth(e)); }
  });
}
async function criarConta(f) {
  const nome = f.elements.nome.value.trim(), email = f.elements.email.value.trim(), senha = f.elements.senha.value, senha2 = f.elements.senha2.value;
  UI.acEmail = email;
  if (!nome) return erroAcesso('Informe o seu nome.', 'ac-nome');
  if (!emailOk(email)) return erroAcesso('Informe um e-mail válido.', 'ac-email');
  if (senha.length < 6) return erroAcesso('A senha precisa ter pelo menos 6 caracteres.', 'ac-senha');
  if (senha !== senha2) return erroAcesso('As duas senhas estão diferentes.', 'ac-senha2');
  erroAcesso('');
  await comBotao(f, async () => {
    try {
      const cred = await FB.createUserWithEmailAndPassword(Store.auth, email, senha);
      try { await FB.updateProfile(cred.user, { displayName: nome.slice(0, 80) }); Store.nome = nome.slice(0, 80); } catch (e) { /* ignora */ }
      try { await mandarVerificacao(cred.user); } catch (e) { toast(msgAuth(e)); }
    } catch (e) { erroAcesso(msgAuth(e)); }
  });
}
async function novaSenha(f) {
  const email = f.elements.email.value.trim();
  UI.acEmail = email;
  if (!emailOk(email)) return erroAcesso('Informe um e-mail válido.', 'ac-email');
  erroAcesso('');
  await comBotao(f, async () => {
    try {
      await FB.sendPasswordResetEmail(Store.auth, email);
      UI.acesso = 'entrar';
      UI.acMsg = `Se existir conta com ${email}, chegou um link para criar uma senha nova (olhe também no Spam).`;
      render();
    } catch (e) { erroAcesso(msgAuth(e)); }
  });
}

/* ---------------- Config: conta, equipe e instalação ---------------- */
function contaHTML() {
  return `<section class="card"><h2>Sua conta</h2>
    <p><strong>${esc(Store.nome || Store.email)}</strong></p><p class="muted small">${esc(Store.email)} · ${esc(PAPEIS[Store.papel] || '')}</p>
    <div class="btn-row" style="margin-top:12px"><button type="button" class="btn" data-act="sair">Sair desta conta</button></div>
    <p class="small muted" style="margin-top:8px">Ao sair, a cópia dos dados guardada neste aparelho é apagada.</p></section>`;
}
const ORD_PAPEL = { admin: 0, editor: 1, leitor: 2 };
function equipeHTML() {
  const admin = souAdmin();
  const lista = Object.values(Store.membros).sort((a, b) => (ORD_PAPEL[a.papel] ?? 3) - (ORD_PAPEL[b.papel] ?? 3) || cmpTxt(a.nome || a.email, b.nome || b.email));
  const linha = m => {
    const eu = m.email === Store.email;
    const papel = admin && !eu
      ? `<select data-ch="membro-papel" data-email="${esc(m.email)}" aria-label="Acesso de ${esc(m.email)}">${Object.entries(PAPEIS).map(([k, l]) => `<option value="${k}"${m.papel === k ? ' selected' : ''}>${l}</option>`).join('')}</select>`
      : `<span class="badge ${m.papel === 'admin' ? 'quitado' : 'sem'}">${esc(PAPEIS[m.papel] || PAPEIS.leitor)}</span>`;
    const ult = dataHoraTS(m.ultimoAcesso);
    // Só consulta: de quem são as presenças que essa conta vê
    const pes = m.papel !== 'leitor' ? '' : admin
      ? `<label class="eq-pes small"><span>Vê as presenças de</span><select data-ch="membro-pessoa" data-email="${esc(m.email)}" aria-label="Presenças que ${esc(m.email)} vê">${opcoesPessoas(m.pessoaId, 'Ninguém ainda: escolher')}</select></label>`
      : `<span class="muted small">Vê as presenças de ${esc(m.pessoaId && S.pessoas[m.pessoaId] ? S.pessoas[m.pessoaId].nome : 'ninguém ainda')}</span>`;
    return `<li><div class="eq-n"><strong>${esc(m.nome || m.email.split('@')[0])}${eu ? ' (você)' : ''}</strong><span class="muted small">${esc(m.email)} · ${ult ? 'último acesso ' + esc(ult) : 'ainda não entrou'}</span>${pes}</div>
      <div class="eq-a">${papel}${admin && !eu ? `<button type="button" class="icon-btn" data-act="membro-remover" data-email="${esc(m.email)}" aria-label="Tirar o acesso de ${esc(m.email)}">${ic('trash')}</button>` : ''}</div></li>`;
  };
  const form = admin ? `<form data-form="membro" class="eq-form" novalidate>
      <h3>Liberar uma pessoa</h3>
      <div class="row2"><label class="fld"><span>E-mail da pessoa</span><input type="email" name="email" id="eq-email" inputmode="email" autocapitalize="off" spellcheck="false" maxlength="120" placeholder="nome@exemplo.com" required></label>
      <label class="fld"><span>Acesso</span><select name="papel" id="eq-papel"><option value="editor">Editor: lança e edita</option><option value="leitor">Só consulta: vê só as próprias presenças</option><option value="admin">Administrador: tudo e libera pessoas</option></select></label></div>
      <label class="fld"><span>Se for Só consulta: de quem são as presenças</span><select name="pessoa" id="eq-pessoa">${opcoesPessoas('', 'Escolher depois')}</select></label>
      <p class="err-msg" id="eq-err" role="alert"></p>
      <button type="submit" class="btn pri">${ic('plus')} Liberar acesso</button>
      <p class="small muted" style="margin-top:10px">Depois de liberar, mande o link do app. A pessoa toca em “Criar conta” com esse mesmo e-mail e confirma pelo link que chega no e-mail.</p>
    </form>` : '';
  return `<section class="card" id="equipe"><h2>Equipe</h2>
    <p class="muted small" style="margin-bottom:10px">Administradores e editores veem todos os dados; quem é Só consulta vê só as próprias presenças. Seu acesso: <strong>${esc(PAPEIS[Store.papel] || '')}</strong> (${esc(PAPEIS_DESC[Store.papel] || '')}).</p>
    ${lista.length ? `<ul class="eq-list">${lista.map(linha).join('')}</ul>` : '<p class="muted small">Carregando a equipe…</p>'}
    ${form}
    <div class="btn-row" style="margin-top:12px"><button type="button" class="btn" data-act="copiar-link">${ic('copy')} Copiar link do app</button><button type="button" class="btn" data-act="convite-whatsapp">${ic('chat')} Convidar pelo WhatsApp</button></div>
  </section>`;
}
function instalarHTML() {
  let corpo;
  if (emApp()) corpo = '<p>O app já está instalado neste aparelho.</p>';
  else if (Store.instalar) corpo = `<p>Instale para abrir pelo ícone, em tela cheia e até sem internet.</p><div class="btn-row" style="margin-top:12px"><button type="button" class="btn pri" data-act="instalar">${ic('dl')} Instalar app</button></div>`;
  else if (ehIOS()) corpo = '<p>No iPhone, abra este endereço no <strong>Safari</strong>, toque em <strong>Compartilhar</strong> (o quadrado com a seta para cima) e depois em <strong>Adicionar à Tela de Início</strong>.</p>';
  else corpo = '<p>No Android, abra no <strong>Chrome</strong>, toque no menu <strong>⋮</strong> e em <strong>Instalar app</strong> (ou <strong>Adicionar à tela inicial</strong>). No computador, use o ícone de instalar na barra de endereço do Chrome ou do Edge.</p>';
  return `<section class="card"><h2>Instalar no celular</h2>${corpo}</section>`;
}
async function adicionarMembro(f) {
  if (!exigirAdmin()) return;
  const campo = f.elements.email;
  const email = campo.value.trim().toLowerCase(), papel = f.elements.papel.value;
  const pessoaId = papel === 'leitor' && S.pessoas[f.elements.pessoa.value] ? f.elements.pessoa.value : '';
  const out = $('#eq-err');
  campo.removeAttribute('aria-invalid');
  if (!emailOk(email)) { out.textContent = 'Informe um e-mail válido.'; campo.setAttribute('aria-invalid', 'true'); campo.focus(); return; }
  if (!PAPEIS[papel]) return;
  out.textContent = '';
  const ref = FB.doc(Store.db, 'membros', email);
  const existe = Store.membros[email];
  const extra = pessoaId ? { pessoaId } : {};
  acompanhar(existe ? FB.updateDoc(ref, { papel, ...extra }) : FB.setDoc(ref, { email, nome: '', papel, ...extra, criadoEm: FB.serverTimestamp(), criadoPor: Store.email }));
  f.reset();
  delete VSUJO['eq-email']; delete VSUJO['eq-papel']; delete VSUJO['eq-pessoa'];
  const falta = papel === 'leitor' && !pessoaId ? ' Falta escolher de quem são as presenças, na lista acima.' : '';
  toast((existe ? `Acesso de ${email} mudou para ${PAPEIS[papel]}.` : `${email} liberado (${PAPEIS[papel]}). Agora mande o link do app.`) + falta);
}
function opcoesPessoas(sel, vazio) {
  return `<option value="">${esc(vazio)}</option>` + pessoasOrdenadas().map(p => `<option value="${esc(p.id)}"${p.id === sel ? ' selected' : ''}>${esc(p.nome)}</option>`).join('');
}
function mudarPessoaMembro(email, pessoaId, el) {
  const m = Store.membros[email];
  if (!m || !exigirAdmin()) { if (el && m) el.value = m.pessoaId || ''; return; }
  const pid = S.pessoas[pessoaId] ? pessoaId : '';
  acompanhar(FB.updateDoc(FB.doc(Store.db, 'membros', email), { pessoaId: pid }));
  toast(pid ? `${m.nome || email} agora vê as presenças de ${S.pessoas[pid].nome}.` : `${m.nome || email} não vê presenças de ninguém.`);
}
function mudarPapel(email, papel, el) {
  const m = Store.membros[email];
  if (!m || !PAPEIS[papel] || email === Store.email || !exigirAdmin()) { if (el && m) el.value = m.papel; return; }
  acompanhar(FB.updateDoc(FB.doc(Store.db, 'membros', email), { papel }));
  toast(`${m.nome || email}: ${PAPEIS[papel]}.`);
}
async function removerMembro(email) {
  const m = Store.membros[email];
  if (!m || email === Store.email || !exigirAdmin()) return;
  const ok = await confirmar({ titulo: 'Tirar o acesso', msg: `Tirar o acesso de <strong>${esc(m.nome || email)}</strong> (${esc(email)})? A pessoa deixa de ver e de lançar dados. A conta dela continua existindo, e dá para liberar de novo depois.`, ok: 'Tirar o acesso', perigo: true });
  if (!ok || !exigirAdmin()) return;
  acompanhar(FB.deleteDoc(FB.doc(Store.db, 'membros', email)));
  toast('Acesso retirado.');
}
async function apagarCopiaLocal() {
  try { await FB.terminate(Store.db); await FB.clearIndexedDbPersistence(Store.db); } catch (e) { /* ignora */ }
  location.reload();
}
async function instalarApp() {
  if (Store.instalar) {
    const ev = Store.instalar;
    Store.instalar = null;
    try { ev.prompt(); await ev.userChoice; } catch (e) { /* ignora */ }
    renderAvisos();
    if (UI.tab === 'config') renderManter();
    return;
  }
  abrirModal({ titulo: 'Instalar no celular', corpo: ehIOS()
    ? '<ol class="passos"><li>Abra este endereço no <strong>Safari</strong>.</li><li>Toque em <strong>Compartilhar</strong> (o quadrado com a seta para cima).</li><li>Escolha <strong>Adicionar à Tela de Início</strong> e toque em <strong>Adicionar</strong>.</li></ol>'
    : '<ol class="passos"><li>Abra este endereço no <strong>Chrome</strong>.</li><li>Toque no menu <strong>⋮</strong>.</li><li>Escolha <strong>Instalar app</strong> ou <strong>Adicionar à tela inicial</strong>.</li></ol>',
    rodape: '<button type="button" class="btn pri" data-fechar>Entendi</button>' });
}
function salvarSessao() { try { sessionStorage.setItem(SS_KEY, JSON.stringify(snapshot())); } catch (e) { /* ignora */ } }
async function atualizarApp() {
  descarregarPendentes();
  salvarSessao();
  UI.atualizando = true;
  await espera(400);
  const w = Store.atualizacao && Store.atualizacao.waiting;
  if (w) w.postMessage('pular'); else location.reload();
  setTimeout(() => location.reload(), 4000);
}
function registrarSW() {
  if (!('serviceWorker' in navigator)) return;
  if (!(location.protocol === 'https:' || /^(localhost|127\.0\.0\.1)$/.test(location.hostname))) return;
  navigator.serviceWorker.register('./sw.js').then(reg => {
    if (!reg) return;
    const avisar = () => { Store.atualizacao = reg; renderAvisos(); };
    if (reg.waiting && navigator.serviceWorker.controller) avisar();
    reg.addEventListener('updatefound', () => {
      const w = reg.installing;
      if (w) w.addEventListener('statechange', () => { if (w.state === 'installed' && navigator.serviceWorker.controller) avisar(); });
    });
    document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') reg.update().catch(() => { /* sem internet */ }); });
  }).catch(e => console.warn('sw', e));
  let recarregou = false;
  navigator.serviceWorker.addEventListener('controllerchange', () => { if (!UI.atualizando || recarregou) return; recarregou = true; location.reload(); });
}

let compsHtml = '';
function renderShell() {
  const consulta = soConsulta();
  for (const b of $$('.tabs [data-tab]')) {
    const ativo = b.dataset.tab === UI.tab || (UI.tab === 'obra' && b.dataset.tab === 'obras');
    b.setAttribute('aria-current', ativo ? 'page' : 'false');
    // Só consulta: abas Presenças e Config. Os outros: as abas de sempre (Presenças fica em #presencas).
    b.hidden = consulta ? !ABAS_CONSULTA.includes(b.dataset.tab) : b.dataset.tab === 'presencas';
  }
  const sel = $('#comp-sel');
  const h = compsOpcoes().map(c => `<option value="${c}">${fmtComp(c)}</option>`).join('');
  if (h !== compsHtml) { sel.innerHTML = h; compsHtml = h; }
  sel.value = UI.comp;
  const conta = $('#conta-txt');
  if (conta) conta.innerHTML = Store.email ? `${esc(Store.nome || Store.email)}<br><span>${esc(PAPEIS[Store.papel] || '')}</span> · <button type="button" class="link" data-act="sair">Sair</button>` : '';
  atualizarStatus();
}

const VSUJO = {};      // campos digitados na tela (formulário da empresa) ainda não salvos
let VSUJO_REST = null; // campos a devolver depois de recarregar
function aplicarSujos() {
  for (const [id, val] of Object.entries(VSUJO)) {
    const el = document.getElementById(id);
    if (!el) continue;
    if (el.type === 'checkbox') el.checked = !!val; else if (el.value !== val) el.value = val;
  }
  if (!VSUJO_REST) return;
  for (const [id, val] of Object.entries(VSUJO_REST)) {
    const el = document.getElementById(id);
    if (!el) continue;
    if (el.type === 'checkbox') el.checked = !!val; else el.value = val;
    VSUJO[id] = val;
    delete VSUJO_REST[id];
  }
  if (Store.carregado || !Object.keys(VSUJO_REST).length) VSUJO_REST = null;
}

let rotaAnterior = '';
function render() {
  if (Store.fase === 'publico') {
    document.body.classList.add('acesso');
    $('#view').innerHTML = vPublico();
    renderAvisos();
    if (rotaAnterior !== 'publico') { rotaAnterior = 'publico'; window.scrollTo(0, 0); }
    return;
  }
  const noApp = Store.fase === 'ok';
  document.body.classList.toggle('acesso', !noApp);
  if (!noApp) {
    // antes de entrar: login, confirmação de e-mail, acesso pendente, configuração
    const foco = document.activeElement && document.activeElement.id;
    $('#view').innerHTML = vAcesso();
    renderAvisos(); atualizarStatus();
    if (rotaAnterior !== 'acesso') { rotaAnterior = 'acesso'; window.scrollTo(0, 0); }
    const el = foco && document.getElementById(foco);
    if (el) try { el.focus({ preventScroll: true }); } catch (e) { /* ignora */ }
    return;
  }
  if (soConsulta() && !ABAS_CONSULTA.includes(UI.tab)) {
    UI.tab = 'presencas';
    try { if (location.hash && location.hash !== '#presencas') history.replaceState(null, '', '#presencas'); } catch (e) { /* ignora */ }
  }
  renderShell();
  let h;
  try {
    switch (UI.tab) {
      case 'presencas': h = vPresencas(); break;
      case 'obra': h = vObra(UI.obraId); break;
      case 'cadastros': h = vCadastros(); break;
      case 'extrato': h = vExtrato(); break;
      case 'config': h = vConfig(); break;
      default: UI.tab = 'obras'; h = vHome();
    }
  } catch (e) {
    console.error(e);
    h = `<div class="wrap pt"><div class="card"><p><strong>Algo deu errado ao montar esta tela.</strong></p><p class="small muted">${esc(e && e.message)}</p><div class="btn-row" style="margin-top:12px"><button type="button" class="btn" data-act="ir" data-tab="obras">Voltar para Obras</button></div></div></div>`;
  }
  $('#view').innerHTML = h;
  renderAvisos();
  aplicarSujos();
  const rota = UI.tab + ':' + (UI.tab === 'obra' ? UI.obraId : '');
  if (rota !== rotaAnterior) { rotaAnterior = rota; window.scrollTo(0, 0); }
}
function renderManter() {
  const a = document.activeElement;
  const fk = a && a.dataset ? a.dataset.fk : '';
  const y = window.scrollY;
  render();
  if (Math.abs(window.scrollY - y) > 2) window.scrollTo(0, y);
  if (fk) {
    const el = document.querySelector(`[data-fk="${CSS.escape(fk)}"]`);
    if (el) try { el.focus({ preventScroll: true }); } catch (e) { /* ignora */ }
  }
}
let renderPend = false, renderRaf = 0;
const campoAtivoNaTela = () => {
  const a = document.activeElement;
  return !!(a && /^(INPUT|TEXTAREA|SELECT)$/.test(a.tagName) && $('#view').contains(a));
};
function agendarRender() {
  if (campoAtivoNaTela()) { renderPend = true; return; }
  if (renderRaf) return;
  renderRaf = requestAnimationFrame(() => { renderRaf = 0; if (!MODAIS.some(m => m.bloqueiaRender)) renderManter(); });
}

/* Tabela ordenável: no computador mostra colunas completas; no celular vira cartões (.stack). */
function tabela(id, cols, rows, opt = {}) {
  const st = UI.sort[id] || opt.sort || { k: cols[0].k, d: 1 };
  const col = cols.find(c => c.k === st.k && !c.ns) || cols[0];
  const val = r => (col.v ? col.v(r) : r[col.k]);
  const ord = rows.slice().sort((a, b) => {
    const x = val(a), y = val(b);
    const c = typeof x === 'number' && typeof y === 'number' ? x - y : cmpTxt(x, y);
    return c * st.d;
  });
  const th = c => {
    if (c.ns) return `<th class="${c.cls || ''}" scope="col">${esc(c.l)}</th>`;
    const ativo = st.k === c.k;
    return `<th class="${c.cls || ''}" scope="col" aria-sort="${ativo ? (st.d > 0 ? 'ascending' : 'descending') : 'none'}"><button type="button" class="th-sort" data-act="sort" data-t="${id}" data-k="${c.k}" data-fk="sort-${id}-${c.k}">${esc(c.l)}<span aria-hidden="true">${ativo ? (st.d > 0 ? ' ▲' : ' ▼') : ''}</span></button></th>`;
  };
  const corpo = ord.length
    ? ord.map(r => `<tr>${cols.map(c => `<td class="${c.cls || ''}" data-l="${esc(c.l)}">${c.h ? c.h(r) : esc(r[c.k])}</td>`).join('')}</tr>`).join('')
    : `<tr><td colspan="${cols.length}" class="muted full" data-l="">${esc(opt.vazio || 'Nada encontrado.')}</td></tr>`;
  const pe = opt.rodape && ord.length ? `<tfoot><tr>${opt.rodape.map((x, i) => `<td class="${(cols[i] && cols[i].cls) || ''}" data-l="${x && i ? esc(cols[i].l) : ''}">${x}</td>`).join('')}</tr></tfoot>` : '';
  return `<div class="tbl-wrap"><table class="stack"><thead><tr>${cols.map(th).join('')}</tr></thead><tbody>${corpo}</tbody>${pe}</table></div>`;
}

/* ============================================================
   Tela 1 — Visão por obra
   ============================================================ */
function vCarregando() {
  return `<div class="wrap pt"><div class="card empty"><p><strong>Carregando os dados…</strong></p><p class="muted small">${Store.online ? 'Buscando as obras da equipe no Firebase.' : 'Sem internet. Na primeira vez em cada aparelho, o app precisa de conexão para baixar os dados.'}</p></div></div>`;
}
function vBoasVindas() {
  return `<section class="band"><div class="wrap"><h1>Herbas diárias</h1><p class="band-sub">Diárias, salários e produção separados por obra, com calendário de presenças, recibo para WhatsApp e planilhas para o Excel.</p></div></section>
  <div class="wrap welcome">
    <div class="card"><h2>Por onde começar</h2>
      <p>Cadastre uma obra e as pessoas da equipe. Dentro da obra, crie o vínculo de cada pessoa no mês — diária, salário ou produção — e marque os dias trabalhados no calendário.</p>
      ${Store.papel === 'leitor' ? '<p class="muted" style="margin-top:12px">Ainda não há obras cadastradas. Quando alguém da equipe cadastrar, elas aparecem aqui.</p>'
        : `<div class="btn-row">${souAdmin() ? `<button type="button" class="btn acc big" data-act="exemplo-carregar">${ic('sheet')} Ver com dados de exemplo</button>` : ''}<button type="button" class="btn pri big" data-act="nova-obra">${ic('plus')} Cadastrar primeira obra</button></div>`}
      ${souAdmin() ? '<p class="small muted" style="margin-top:12px">O exemplo cria as obras fictícias Residencial Alpha e Reforma Comercial Centro, que aparecem para toda a equipe. Dá para removê-las depois, em Config.</p>' : ''}
    </div>
    ${souAdmin() ? `<div class="card"><h2>Tem um backup do Herbas diárias?</h2><p>Importe o arquivo JSON exportado na versão anterior (no Claude) ou em outro aparelho.</p>
      <div class="btn-row" style="margin-top:12px"><button type="button" class="btn" data-act="bk-importar">${ic('up')} Importar backup (.json)</button><button type="button" class="btn" data-act="bk-colar">${ic('clip')} Colar JSON</button></div></div>` : ''}
  </div>`;
}
function vHome() {
  if (!Store.carregado || (!temDados() && !tudoDaNuvem())) return vCarregando();
  if (!temDados()) return vBoasVindas();
  const vs = vincsDaComp(UI.comp);
  const t = somar(vs);
  const maxM = Math.max(t.diaria, t.salario, t.producao, 0.01);
  const split = MODS.map(m => `<div class="split-row"><span>${MOD[m]}</span><span class="split-bar" aria-hidden="true"><i style="width:${(t[m] / maxM * 100).toFixed(1)}%"></i></span><span class="num">${brl(t[m])}</span></div>`).join('');
  const sub = [`${t.pessoas.size} ${plural(t.pessoas.size, 'pessoa', 'pessoas')}`, `${t.n} ${plural(t.n, 'vínculo', 'vínculos')}`, `${numBR(t.dias)} ${plural(t.dias, 'dia registrado', 'dias registrados')}`, t.credito ? `${brl(t.credito)} pago a mais` : ''].filter(Boolean).join(' · ');
  return `<section class="band" aria-labelledby="h-home"><div class="wrap">
    <div class="band-top"><div><h1 id="h-home">Visão por obra</h1><p class="band-lbl">Resumo de todas as obras em ${esc(compLongo(UI.comp))}</p></div>
      <button type="button" class="btn on-band" data-act="ir-planilhas">${ic('sheet')} Baixar planilhas</button></div>
    <div class="hero">
      <div class="hero-main"><span class="lbl">Saldo a pagar</span><strong class="big num">${brl(t.saldo)}</strong><span class="sub">${esc(sub)}</span></div>
      <dl class="figs">${fig('Total bruto', t.bruto)}${fig('Adicionais', t.adic)}${fig('Vales', t.vales)}${fig('Descontos', t.desc)}${fig('Já pago', t.pago)}</dl>
    </div>
    <div class="split" role="group" aria-label="Valor bruto por modalidade">${split}</div>
  </div></section>
  <div class="wrap">
    <div class="sec-h"><h2>Obras</h2><button type="button" class="btn" data-act="nova-obra">${ic('plus')} Nova obra</button></div>
    <div class="grid-obras">${obrasOrdenadas().map(o => cardObra(o, vs)).join('')}<button type="button" class="add-card" data-act="nova-obra">${ic('plus')} Cadastrar obra</button></div>
  </div>`;
}
function cardObra(o, vsComp) {
  const vs = vsComp.filter(v => v.obraId === o.id);
  const t = somar(vs);
  const linha = m => {
    const n = t['n' + m[0]];
    return `<div class="mrow"><span>${MOD[m]}</span><span class="muted small">${n ? n + ' ' + plural(n, 'pessoa', 'pessoas') : '—'}</span><strong class="num">${brl(t[m])}</strong></div>`;
  };
  const st = vs.length
    ? [t.st.pendente && `${t.st.pendente} ${plural(t.st.pendente, 'pendente', 'pendentes')}`, t.st.parcial && `${t.st.parcial} pago parcial`, t.st.quitado && `${t.st.quitado} ${plural(t.st.quitado, 'quitado', 'quitados')}`, t.st.sem && `${t.st.sem} sem movimento`].filter(Boolean).join(' · ')
    : `Sem vínculos em ${fmtComp(UI.comp)}`;
  return `<article class="card obra" data-act="abrir-obra" data-id="${esc(o.id)}" tabindex="0" role="link" aria-label="Abrir obra ${esc(o.nome)}">
    <header><div><h3>${esc(o.nome)}</h3><p class="muted small">${esc(o.cliente || 'Cliente não informado')}</p></div><span class="badge ${o.status === 'andamento' ? '' : 'sem'}">${STATUS_OBRA[o.status] || ''}</span></header>
    <div class="mrows">${MODS.map(linha).join('')}</div>
    <dl class="kv">${kv('Total bruto', t.bruto)}${kv('Adicionais', t.adic)}${kv('Vales', t.vales)}${kv('Descontos', t.desc)}${kv('Já pago', t.pago)}</dl>
    <div class="saldo-row"><span>Saldo a pagar</span><strong class="num">${brl(t.saldo)}</strong></div>
    <p class="muted small">${esc(st)}</p>
  </article>`;
}

/* ============================================================
   Tela 2 — Detalhe da obra
   ============================================================ */
function vObra(id) {
  const o = S.obras[id];
  if (!o) {
    if (!Store.carregado) return vCarregando();
    return `<div class="wrap pt"><div class="card empty"><p>Obra não encontrada.</p><button type="button" class="btn" data-act="ir" data-tab="obras">${ic('chevL')} Voltar para Obras</button></div></div>`;
  }
  const todos = vincsDaComp(UI.comp).filter(v => v.obraId === id);
  const vs = (UI.filtroMod === 'todos' ? todos : todos.filter(v => v.modalidade === UI.filtroMod)).sort(porNomePessoa);
  const t = somar(todos);
  const sub = [o.cliente, o.endereco, o.inicio && 'início em ' + fmtData(o.inicio)].filter(Boolean).join(' · ');
  const seg = ['todos', ...MODS].map(m => {
    const n = m === 'todos' ? todos.length : todos.filter(v => v.modalidade === m).length;
    return `<button type="button" data-act="filtro-mod" data-m="${m}" data-fk="fm-${m}" aria-pressed="${UI.filtroMod === m}">${m === 'todos' ? 'Todos' : MOD[m]} <span class="cnt">${n}</span></button>`;
  }).join('');
  return `<section class="band" aria-labelledby="h-obra"><div class="wrap">
    <button type="button" class="back" data-act="ir" data-tab="obras">${ic('chevL')} Obras</button>
    <div class="obra-h"><div><h1 id="h-obra">${esc(o.nome)}</h1>${sub ? `<p class="band-sub">${esc(sub)}</p>` : ''}</div>
      <div class="btn-row"><span class="badge on-band">${STATUS_OBRA[o.status] || ''}</span><button type="button" class="btn on-band" data-act="editar-obra" data-id="${esc(o.id)}">${ic('edit')} Editar obra</button></div></div>
    <div class="hero">
      <div class="hero-main"><span class="lbl">Saldo a pagar em ${fmtComp(UI.comp)}</span><strong class="big num">${brl(t.saldo)}</strong><span class="sub">${t.n} ${plural(t.n, 'vínculo', 'vínculos')} · ${numBR(t.dias)} ${plural(t.dias, 'dia registrado', 'dias registrados')}</span></div>
      <dl class="figs">${fig('Diária', t.diaria)}${fig('Salário', t.salario)}${fig('Produção', t.producao)}${fig('Total bruto', t.bruto)}${fig('Adicionais', t.adic)}${fig('Vales', t.vales)}${fig('Descontos', t.desc)}${fig('Já pago', t.pago)}</dl>
    </div>
    <div class="btn-row"><button type="button" class="btn acc big" data-act="planilha-obra" data-id="${esc(o.id)}">${ic('dl')} Baixar planilha da obra (.xlsx / .csv)</button></div>
  </div></section>
  <div class="wrap">
    <div class="toolbar"><div class="seg" role="group" aria-label="Filtrar por modalidade">${seg}</div>
      <button type="button" class="btn pri" data-act="novo-vinc" data-obra="${esc(o.id)}">${ic('plus')} Adicionar vínculo</button></div>
    ${chamadaHTML(o)}
    ${vs.length ? `<div class="vlist">${vs.map(vincCardHTML).join('')}</div>` : vazioObra(o, todos)}
  </div>`;
}
function vazioObra(o, todos) {
  if (todos.length) return `<div class="card empty"><p>Nenhum vínculo de ${esc(MOD[UI.filtroMod] || '')} nesta obra em ${fmtComp(UI.comp)}.</p><button type="button" class="btn" data-act="filtro-mod" data-m="todos">Mostrar todos</button></div>`;
  const ant = addMes(UI.comp, -1);
  const nAnt = vincsDaComp(ant).filter(v => v.obraId === o.id).length;
  return `<div class="card empty"><p><strong>Nenhum vínculo em ${fmtComp(UI.comp)}.</strong></p><p class="muted small">Adicione quem trabalha nesta obra no mês, com a modalidade de pagamento.</p>
    <div class="btn-row">${nAnt ? `<button type="button" class="btn" data-act="repetir-vincs" data-obra="${esc(o.id)}">${ic('repeat')} Repetir ${nAnt} ${plural(nAnt, 'vínculo', 'vínculos')} de ${fmtComp(ant)}</button>` : ''}<button type="button" class="btn pri" data-act="novo-vinc" data-obra="${esc(o.id)}">${ic('plus')} Adicionar vínculo</button></div></div>`;
}
function dataChamada() {
  if (ehData(UI.chamada)) return UI.chamada;
  const h = hoje();
  return h.slice(0, 7) === UI.comp ? h : UI.comp + '-01';
}
function chamadaHTML(o) {
  const ab = UI.chamadaAberta;
  const data = dataChamada();
  const vs = vincsDaComp(data.slice(0, 7)).filter(v => v.obraId === o.id).sort(porNomePessoa);
  const corpo = !ab ? '' : `<div class="chamada-b">
    <div class="cham-data"><button type="button" class="icon-btn" data-act="cham-mov" data-k="-1" data-fk="cham-ant" aria-label="Dia anterior">${ic('chevL')}</button>
      <input type="date" id="cham-data" data-ch="cham-data" value="${data}" aria-label="Data da chamada">
      <button type="button" class="icon-btn" data-act="cham-mov" data-k="1" data-fk="cham-prox" aria-label="Próximo dia">${ic('chevR')}</button>
      <span class="muted small">${DOW_L[dow(data)]}${data === hoje() ? ' · hoje' : ''}</span></div>
    ${vs.length ? `<ul class="clist">${vs.map(v => chamadaItem(v, data)).join('')}</ul>
      <div><button type="button" class="btn" data-act="cham-todos" data-obra="${esc(o.id)}" data-d="${data}">${ic('check')} Marcar dia inteiro para quem está sem registro</button></div>`
      : `<p class="muted small">Nenhum vínculo desta obra em ${fmtComp(data.slice(0, 7))}.</p>`}
  </div>`;
  return `<section class="card chamada" id="chamada"><button type="button" class="chamada-h" data-act="tog-chamada" data-fk="tog-chamada" aria-expanded="${ab}">${ic('check')}<span><strong>Chamada do dia</strong><br><span class="muted small">Marque quem foi com um toque</span></span>${ic(ab ? 'chevU' : 'chevD')}</button>${corpo}</section>`;
}
function chamadaItem(v, data) {
  const e = (v.presencas || {})[data];
  const p = e ? e.p : null;
  const pe = S.pessoas[v.pessoaId] || {};
  const cf = calc(v).conf[data];
  const ops = [[1, 'Inteiro', 'Dia inteiro', 't1'], [0.5, '½', 'Meio período', 't05'], [0, 'Falta', 'Falta', 't0'], [null, '—', 'Sem registro', 'tx']];
  return `<li><div class="cn"><strong>${esc(pe.nome || '(pessoa removida)')}</strong><span class="muted small">${esc(v.funcao || pe.funcao || '')} · ${MOD[v.modalidade]}</span>
    ${cf ? `<span class="warn small">${ic('alert')} Também em ${esc(cf.map(x => nomeObra(x.obra)).join(', '))} neste dia <button type="button" class="link" data-act="ignorar" data-v="${esc(v.id)}" data-d="${data}">Ignorar</button></span>` : ''}</div>
    <div class="tri" role="group" aria-label="Presença de ${esc(pe.nome || '')} em ${fmtData(data)}">${ops.map(([val, l, al, cls]) => {
      const k = val === null ? 'x' : String(val);
      return `<button type="button" class="${cls}" data-act="cham" data-v="${esc(v.id)}" data-d="${data}" data-p="${k}" data-fk="cham-${esc(v.id)}-${k}" aria-pressed="${p === val}" aria-label="${al}">${l}</button>`;
    }).join('')}</div></li>`;
}
function vincCardHTML(v) {
  const c = calc(v);
  const p = S.pessoas[v.pessoaId] || { nome: '(pessoa removida)' };
  const ab = UI.abertos[v.id] || {};
  const nConf = Object.keys(c.conf).length;
  const fn = [v.funcao || p.funcao, MOD[v.modalidade], v.inicio && 'desde ' + fmtData(v.inicio)].filter(Boolean).join(' · ');
  const sd = c.saldo < 0 ? `<div class="sd"><dt>Pago a mais</dt><dd class="num">${brl(-c.saldo)}</dd></div>` : `<div class="sd"><dt>Saldo a pagar</dt><dd class="num">${brl(c.saldo)}</dd></div>`;
  return `<article class="card vinc" data-vcard="${esc(v.id)}">
    <header class="v-h"><div><h3>${esc(p.nome)}</h3><p class="muted small">${esc(fn)}</p></div>${badge(c.status)}</header>
    <p class="memo num">${esc(c.memorial)}</p>
    ${c.datas ? `<p class="datas"><span class="muted">Datas:</span> ${esc(c.datas)}</p>` : ''}
    ${c.adics.length ? `<p class="small">${c.adics.map(a => esc(linhaAdic(a))).join('<br>')}</p>` : ''}
    ${nConf ? `<p class="warn small">${ic('alert')} ${nConf} ${plural(nConf, 'dia marcado', 'dias marcados')} também em outra obra — confira em Presenças.</p>` : ''}
    <dl class="vfigs">${kv('Bruto', c.bruto)}${kv('Adicionais', c.adic)}${kv('Vales', c.vales)}${kv('Descontos', c.desc)}${kv('Já pago', c.pago)}${sd}</dl>
    <div class="v-actions">
      <button type="button" class="btn" data-act="tog" data-v="${esc(v.id)}" data-s="pres" data-fk="tog-pres-${esc(v.id)}" aria-expanded="${!!ab.pres}">${ic('cal')} Presenças <span class="cnt">${numBR(c.dias)}</span></button>
      <button type="button" class="btn" data-act="tog" data-v="${esc(v.id)}" data-s="lanc" data-fk="tog-lanc-${esc(v.id)}" aria-expanded="${!!ab.lanc}">${ic('list')} Lançamentos <span class="cnt">${c.lancs.length}</span></button>
      <button type="button" class="btn acc" data-act="recibo" data-v="${esc(v.id)}">${ic('chat')} Gerar recibo (WhatsApp)</button>
      <button type="button" class="btn" data-act="editar-vinc" data-v="${esc(v.id)}">${ic('edit')} Editar vínculo</button>
    </div>
    ${ab.pres ? presHTML(v, c) : ''}${ab.lanc ? lancHTML(v, c) : ''}
  </article>`;
}
function presHTML(v, c) {
  let nota = '';
  if (v.modalidade === 'producao') nota = 'Na produção, o registro de presenças é opcional e não altera o cálculo.';
  else if (v.modalidade === 'salario' && v.salModo !== 'proporcional') nota = 'Mês cheio: as presenças ficam registradas, mas não alteram o valor.';
  else if (v.modalidade === 'salario' && v.salDias === 'manual') nota = `Proporcional com ${numBR(num(v.salDiasManual))} dias digitados: as presenças são só informativas.`;
  const comObs = c.pres.filter(x => x.obs);
  const abDias = !!(UI.abertos[v.id] || {}).dias;
  return `<section class="pres" aria-label="Presenças de ${esc(compLongo(v.comp))}">
    <p class="muted small">Toque no dia para alternar: vazio → dia inteiro → meio período → falta → vazio.</p>
    ${nota ? `<p class="note small">${esc(nota)}</p>` : ''}
    ${calHTML(v, c)}
    <div class="legend small"><span><i class="lg p1"></i>Dia inteiro</span><span><i class="lg p05"></i>Meio período</span><span><i class="lg p0"></i>Falta</span><span><i class="lg ob"></i>Com observação</span></div>
    ${conflitosHTML(v, c)}
    <p><strong class="num">${numBR(c.dias)} ${plural(c.dias, 'dia', 'dias')}</strong> <span class="muted small">(${c.inteiros} ${plural(c.inteiros, 'inteiro', 'inteiros')} · ${c.meios} ${plural(c.meios, 'meio período', 'meios períodos')} · ${c.faltas} ${plural(c.faltas, 'falta', 'faltas')})</span></p>
    ${comObs.length ? `<ul class="obs-list small" aria-label="Observações">${comObs.map(x => `<li><strong>${fmtDM(x.data)}</strong> (${DOW_C[dow(x.data)]}) · ${TURNO[String(x.p)]} — ${esc(x.obs)}</li>`).join('')}</ul>` : ''}
    ${c.pres.length ? `<div><button type="button" class="btn" data-act="tog" data-v="${esc(v.id)}" data-s="dias" data-fk="tog-dias-${esc(v.id)}" aria-expanded="${abDias}">${ic('edit')} Observações e turnos por dia (${c.pres.length}) ${ic(abDias ? 'chevU' : 'chevD')}</button></div>${abDias ? `<ul class="plist">${c.pres.map(x => presItem(v, x)).join('')}</ul>` : ''}` : '<p class="muted small">Nenhuma data marcada ainda.</p>'}
  </section>`;
}
function presItem(v, x) {
  const o = [['1', 'Dia inteiro'], ['0.5', 'Meio período'], ['0', 'Falta'], ['x', 'Remover data']];
  return `<li><span class="pd">${fmtDM(x.data)}<small>${DOW_C[dow(x.data)]}</small></span>
    <select data-ch="turno" data-v="${esc(v.id)}" data-d="${x.data}" aria-label="Turno de ${fmtData(x.data)}">${o.map(([k, l]) => `<option value="${k}"${String(x.p) === k ? ' selected' : ''}>${l}</option>`).join('')}</select>
    <input type="text" data-ch="obs" data-v="${esc(v.id)}" data-d="${x.data}" value="${esc(x.obs)}" maxlength="140" placeholder="Observação (opcional)" aria-label="Observação de ${fmtData(x.data)}" enterkeyhint="done" autocomplete="off"></li>`;
}
function calHTML(v, c) {
  const n = diasNoMes(v.comp), first = dow(v.comp + '-01'), hj = hoje();
  let h = DOW_1.map(d => `<span class="dow" aria-hidden="true">${d}</span>`).join('');
  for (let i = 0; i < first; i++) h += '<span aria-hidden="true"></span>';
  for (let d = 1; d <= n; d++) {
    const s = v.comp + '-' + pad(d);
    const e = (v.presencas || {})[s];
    const p = e ? e.p : null;
    const cls = ['day', p === 1 ? 'p1' : p === 0.5 ? 'p05' : p === 0 ? 'p0' : '', e && e.obs ? 'obs' : '', s === hj ? 'today' : '', dow(s) === 0 ? 'sun' : '', c.conf[s] ? 'conf' : '', v.inicio && s < v.inicio && p == null ? 'pre' : ''].filter(Boolean).join(' ');
    const lbl = `${pad(d)}/${v.comp.slice(5)}, ${DOW_L[dow(s)]}: ${p === 1 ? 'dia inteiro' : p === 0.5 ? 'meio período' : p === 0 ? 'falta' : 'sem registro'}${e && e.obs ? ' — ' + e.obs : ''}${c.conf[s] ? ' — também marcado em outra obra' : ''}`;
    h += `<button type="button" class="${cls}" data-act="dia" data-v="${esc(v.id)}" data-d="${s}" data-fk="dia-${esc(v.id)}-${s}" aria-label="${esc(lbl)}">${d}</button>`;
  }
  return `<div class="cal" role="group" aria-label="Calendário de ${esc(compLongo(v.comp))}">${h}</div>`;
}
function conflitosHTML(v, c) {
  const ds = Object.keys(c.conf).sort();
  if (!ds.length) return '';
  const nome = nomePessoa(v.pessoaId).split(' ')[0];
  return `<div class="conf-list">${ds.map(d => `<span class="warn">${ic('alert')} ${fmtDM(d)} (${DOW_C[dow(d)]}): ${esc(nome)} também está marcado em ${esc(c.conf[d].map(x => `${nomeObra(x.obra)} (${TURNO[String(x.p)].toLowerCase()})`).join(', '))}. <button type="button" class="link" data-act="ignorar" data-v="${esc(v.id)}" data-d="${d}">Ignorar</button></span>`).join('')}</div>`;
}
function lancHTML(v, c) {
  const q = ['vale', 'desconto', 'pagamento'].map(t => `<button type="button" class="btn" data-act="novo-lanc" data-v="${esc(v.id)}" data-t="${t}">${ic('plus')} ${t === 'vale' ? 'Vale' : TIPO_L[t]}</button>`).join('');
  const lista = c.lancs.map(l => `<li><div><strong>${TIPO_L[l.tipo]}</strong> <span class="muted small">${fmtData(l.data)}${l.forma ? ' · ' + esc(l.forma) : ''}${l.por ? ' · por ' + esc(l.por) : ''}</span>${l.obs ? `<br><span class="small">${esc(l.obs)}</span>` : ''}</div>
      <strong class="num ${l.tipo}">${brl(l.valor)}</strong>
      <span class="l-act"><button type="button" class="icon-btn" data-act="editar-lanc" data-v="${esc(v.id)}" data-l="${esc(l.id)}" aria-label="Editar lançamento">${ic('edit')}</button><button type="button" class="icon-btn" data-act="excluir-lanc" data-v="${esc(v.id)}" data-l="${esc(l.id)}" aria-label="Excluir lançamento">${ic('trash')}</button></span></li>`).join('');
  return `<section class="lanc" aria-label="Vales, descontos e pagamentos">
    <div class="q-add">${q}</div>
    ${c.lancs.length ? `<ul class="llist">${lista}</ul>` : '<p class="muted small">Nenhum vale, desconto ou pagamento neste vínculo.</p>'}
  </section>`;
}

/* ============================================================
   Tela 3 — Cadastros
   ============================================================ */
function vCadastros() {
  const tabs = [['obras', 'Obras', Object.keys(S.obras).length], ['pessoas', 'Pessoas', Object.keys(S.pessoas).length], ['empresa', 'Empresa', '']];
  return `<div class="wrap pt"><h1 class="pg">Cadastros</h1>
    <div class="seg" role="group" aria-label="Tipo de cadastro" style="margin-bottom:16px">${tabs.map(([k, l, n]) => `<button type="button" data-act="cad-tab" data-k="${k}" data-fk="cad-${k}" aria-pressed="${UI.cad === k}">${l}${n !== '' ? ` <span class="cnt">${n}</span>` : ''}</button>`).join('')}</div>
    ${UI.cad === 'pessoas' ? cadPessoas() : UI.cad === 'empresa' ? empresaForm('cad') : cadObras()}
  </div>`;
}
function buscaCad(ph, rot) {
  return `<label class="search" style="flex:1 1 240px;margin:0"><span class="sr">${rot}</span><input class="inp" type="search" id="cad-q" data-in="cadq" value="${esc(UI.cadQ)}" placeholder="${ph}" autocomplete="off"></label>`;
}
function cadObras() {
  const temFixa = Object.values(S.obras).some(o => norm(o.nome).includes('equipe fixa'));
  return `${!temFixa ? `<div class="card" style="margin-bottom:14px"><p><strong>Dica:</strong> crie a obra “Equipe Fixa / Geral” para mensalistas que atendem várias obras.</p><div class="btn-row" style="margin-top:10px"><button type="button" class="btn" data-act="criar-equipe-fixa">${ic('plus')} Criar “Equipe Fixa / Geral”</button></div></div>` : ''}
    <div class="sec-h">${buscaCad('Buscar por nome, cliente ou endereço', 'Buscar obra')}<button type="button" class="btn pri" data-act="nova-obra">${ic('plus')} Nova obra</button></div>
    <div id="cad-res">${cadObrasTabela()}</div>`;
}
function cadObrasTabela() {
  const q = norm(UI.cadQ);
  const rows = Object.values(S.obras).filter(o => !q || norm([o.nome, o.cliente, o.endereco].join(' ')).includes(q))
    .map(o => ({ ...o, nv: Object.values(S.vinculos).filter(v => v.obraId === o.id).length }));
  return tabela('obras', [
    { k: 'nome', l: 'Obra', h: o => `<strong>${esc(o.nome)}</strong>` },
    { k: 'cliente', l: 'Cliente' },
    { k: 'endereco', l: 'Endereço' },
    { k: 'inicio', l: 'Início', h: o => fmtData(o.inicio) },
    { k: 'status', l: 'Status', h: o => esc(STATUS_OBRA[o.status] || ''), v: o => ORD_ST[o.status] ?? 0 },
    { k: 'nv', l: 'Vínculos', cls: 'r' },
    { k: 'acao', l: 'Ações', ns: true, h: o => `<span class="btn-row"><button type="button" class="btn" data-act="editar-obra" data-id="${esc(o.id)}">${ic('edit')} Editar</button><button type="button" class="btn" data-act="abrir-obra" data-id="${esc(o.id)}">Abrir</button></span>` }
  ], rows, { vazio: q ? 'Nenhuma obra encontrada.' : 'Nenhuma obra cadastrada.' });
}
function cadPessoas() {
  return `<div class="sec-h">${buscaCad('Buscar por nome, função ou telefone', 'Buscar pessoa')}<button type="button" class="btn pri" data-act="nova-pessoa">${ic('plus')} Nova pessoa</button></div>
    <div id="cad-res">${cadPessoasTabela()}</div>`;
}
function cadPessoasTabela() {
  const q = norm(UI.cadQ);
  const rows = Object.values(S.pessoas).filter(p => !q || norm([p.nome, p.funcao, p.telefone, p.pixChave].join(' ')).includes(q))
    .map(p => ({ ...p, nv: Object.values(S.vinculos).filter(v => v.pessoaId === p.id).length }));
  return tabela('pessoas', [
    { k: 'nome', l: 'Nome', h: p => `<strong>${esc(p.nome)}</strong>` },
    { k: 'funcao', l: 'Função' },
    { k: 'telefone', l: 'Telefone' },
    { k: 'pixChave', l: 'PIX', h: p => (p.pixChave ? `<span class="muted small">${esc(p.pixTipo)}</span><br>${esc(p.pixChave)}` : '<span class="muted">Não cadastrado</span>') },
    { k: 'nv', l: 'Vínculos', cls: 'r' },
    { k: 'acao', l: 'Ações', ns: true, h: p => `<button type="button" class="btn" data-act="editar-pessoa" data-id="${esc(p.id)}">${ic('edit')} Editar</button>` }
  ], rows, { vazio: q ? 'Nenhuma pessoa encontrada.' : 'Nenhuma pessoa cadastrada.' });
}
function empresaForm(ctx) {
  const c = S.config;
  return `<form class="card" data-form="empresa" id="form-emp-${ctx}" novalidate>
    <h2>Empresa / pagador</h2>
    <p class="muted small" style="margin-bottom:12px">Aparece no cabeçalho e no fim do recibo de pagamento do WhatsApp.</p>
    <label class="fld"><span>Nome da empresa ou pagador</span><input name="empresa" id="emp-${ctx}-nome" value="${esc(c.empresa)}" maxlength="80" autocomplete="organization" required></label>
    <div class="row2"><label class="fld"><span>Telefone (opcional)</span><input name="telefone" id="emp-${ctx}-tel" type="tel" value="${esc(c.telefone)}" inputmode="tel" autocomplete="tel" maxlength="40" placeholder="(00) 0000-0000"></label>
    <label class="fld"><span>CNPJ ou CPF (opcional)</span><input name="documento" id="emp-${ctx}-doc" value="${esc(c.documento)}" maxlength="40" placeholder="00.000.000/0001-00" autocomplete="off"></label></div>
    <label class="fld"><span>Texto final do recibo — conferência / a pagar</span><textarea name="finalConferencia" id="emp-${ctx}-fc" rows="2" maxlength="400">${esc(c.finalConferencia)}</textarea></label>
    <label class="fld"><span>Texto final do recibo — comprovante de quitação</span><textarea name="finalQuitacao" id="emp-${ctx}-fq" rows="2" maxlength="400">${esc(c.finalQuitacao)}</textarea></label>
    <fieldset><legend>Ao abrir o recibo, já marcar</legend><label class="chk"><input type="checkbox" name="reciboFaltas" id="emp-${ctx}-rf"${c.reciboFaltas ? ' checked' : ''}> Incluir faltas</label><label class="chk"><input type="checkbox" name="reciboObs" id="emp-${ctx}-ro"${c.reciboObs ? ' checked' : ''}> Incluir observações diárias</label></fieldset>
    <button class="btn pri" type="submit">${ic('check')} Salvar dados da empresa</button>
  </form>`;
}

/* ============================================================
   Tela 4 — Extrato, planilhas e backup
   ============================================================ */
function vExtrato() {
  const tabs = [['lanc', 'Lançamentos'], ['dias', 'Dias trabalhados'], ['plan', 'Planilhas e backup']];
  return `<div class="wrap pt"><h1 class="pg">Extrato, planilhas e backup</h1>
    <div class="seg" role="group" aria-label="Seção" style="margin-bottom:16px">${tabs.map(([k, l]) => `<button type="button" data-act="ext-tab" data-k="${k}" data-fk="ext-${k}" aria-pressed="${UI.ext === k}">${l}</button>`).join('')}</div>
    ${UI.ext === 'plan' ? planilhasHTML() : filtrosHTML() + `<div id="ext-res">${UI.ext === 'dias' ? extDias() : extLanc()}</div>`}
  </div>`;
}
function filtrosHTML() {
  const f = UI.f;
  const sel = (k, l, opts) => `<label class="fld"><span>${l}</span><select id="f-${k}" data-ch="f" data-k="${k}">${opts.map(([v, t]) => `<option value="${esc(v)}"${f[k] === v ? ' selected' : ''}>${esc(t)}</option>`).join('')}</select></label>`;
  return `<div class="filtros">
    ${sel('obra', 'Obra', [['', 'Todas as obras'], ...obrasOrdenadas().map(o => [o.id, o.nome])])}
    ${sel('pessoa', 'Pessoa', [['', 'Todas as pessoas'], ...pessoasOrdenadas().map(p => [p.id, p.nome])])}
    ${sel('mod', 'Modalidade', [['', 'Todas'], ...MODS.map(m => [m, MOD[m]])])}
    ${sel('per', 'Período', [['comp', `Competência ${fmtComp(UI.comp)}`], ['todo', 'Todo o período'], ['int', 'Intervalo de datas']])}
    ${f.per === 'int' ? `<label class="fld"><span>De</span><input type="date" id="f-de" data-ch="f" data-k="de" value="${esc(f.de)}"></label><label class="fld"><span>Até</span><input type="date" id="f-ate" data-ch="f" data-k="ate" value="${esc(f.ate)}"></label>` : ''}
    <label class="fld"><span>Buscar</span><input type="search" id="f-q" data-in="fq" value="${esc(f.q)}" placeholder="Nome, obra, observação…" autocomplete="off"></label>
  </div>`;
}
function vincsFiltrados() {
  const f = UI.f;
  return Object.values(S.vinculos).filter(v => (!f.obra || v.obraId === f.obra) && (!f.pessoa || v.pessoaId === f.pessoa) && (!f.mod || v.modalidade === f.mod) && (f.per !== 'comp' || v.comp === UI.comp));
}
const naFaixa = d => UI.f.per !== 'int' || ((!UI.f.de || d >= UI.f.de) && (!UI.f.ate || d <= UI.f.ate));
function extLanc() {
  const q = norm(UI.f.q);
  const rows = [];
  for (const v of vincsFiltrados()) {
    for (const l of v.lancamentos || []) {
      if (!TIPO_L[l.tipo] || !naFaixa(l.data)) continue;
      const r = { data: l.data, obra: nomeObra(v.obraId), pessoa: nomePessoa(v.pessoaId), mod: MOD[v.modalidade], tipo: TIPO_L[l.tipo], tk: l.tipo, valor: num(l.valor), forma: l.forma || '', obs: l.obs || '', por: l.por || '', vid: v.id, lid: l.id };
      if (q && !norm([r.obra, r.pessoa, r.mod, r.tipo, r.forma, r.obs, r.por, brlNum(r.valor), fmtData(r.data)].join(' ')).includes(q)) continue;
      rows.push(r);
    }
  }
  const tot = t => r2(rows.filter(r => r.tk === t).reduce((s, r) => s + r.valor, 0));
  return `<div class="totais"><span>${rows.length} ${plural(rows.length, 'lançamento', 'lançamentos')}</span><span>Vales/Adiantamentos: <b>${brl(tot('vale'))}</b></span><span>Descontos: <b>${brl(tot('desconto'))}</b></span><span>Pagamentos: <b>${brl(tot('pagamento'))}</b></span></div>
  ${tabela('lanc', [
    { k: 'data', l: 'Data', h: r => fmtData(r.data) },
    { k: 'obra', l: 'Obra' }, { k: 'pessoa', l: 'Pessoa' }, { k: 'mod', l: 'Modalidade' }, { k: 'tipo', l: 'Tipo' },
    { k: 'valor', l: 'Valor', cls: 'r num', h: r => brl(r.valor) },
    { k: 'forma', l: 'Forma' }, { k: 'obs', l: 'Observação' }, { k: 'por', l: 'Lançado por' },
    { k: 'ac', l: 'Editar', ns: true, h: r => `<button type="button" class="icon-btn" data-act="editar-lanc" data-v="${esc(r.vid)}" data-l="${esc(r.lid)}" aria-label="Editar lançamento de ${esc(r.pessoa)}">${ic('edit')}</button>` }
  ], rows, { sort: { k: 'data', d: -1 }, vazio: 'Nenhum lançamento com esses filtros.' })}`;
}
function extDias() {
  const q = norm(UI.f.q);
  const rows = [];
  for (const v of vincsFiltrados()) {
    const pres = presencasOrdenadas(v).filter(x => naFaixa(x.data));
    if (!pres.length && UI.f.per === 'int') continue;
    let i = 0, m = 0, fa = 0;
    for (const x of pres) { if (x.p === 1) i++; else if (x.p === 0.5) m++; else fa++; }
    const r = { pessoa: nomePessoa(v.pessoaId), obra: nomeObra(v.obraId), comp: v.comp, mod: MOD[v.modalidade], i, m, fa, dias: i + m / 2, datas: datasResumidas(pres), pid: v.pessoaId };
    if (q && !norm([r.pessoa, r.obra, r.mod, r.datas].join(' ')).includes(q)) continue;
    rows.push(r);
  }
  const porP = new Map();
  for (const r of rows) { const a = porP.get(r.pid) || { nome: r.pessoa, dias: 0 }; a.dias += r.dias; porP.set(r.pid, a); }
  const soma = k => rows.reduce((s, r) => s + r[k], 0);
  const tot = soma('dias');
  return `<div class="totais"><span>${rows.length} ${plural(rows.length, 'vínculo', 'vínculos')}</span><span>Total: <b>${numBR(tot)} ${plural(tot, 'dia', 'dias')}</b></span></div>
    ${porP.size ? `<div class="chips">${Array.from(porP.values()).sort((a, b) => cmpTxt(a.nome, b.nome)).map(a => `<span class="chip"><strong>${esc(a.nome)}</strong> · ${numBR(a.dias)} ${plural(a.dias, 'dia', 'dias')}</span>`).join('')}</div>` : ''}
    ${tabela('dias', [
      { k: 'pessoa', l: 'Pessoa', h: r => `<strong>${esc(r.pessoa)}</strong>` }, { k: 'obra', l: 'Obra' },
      { k: 'comp', l: 'Competência', h: r => fmtComp(r.comp) }, { k: 'mod', l: 'Modalidade' },
      { k: 'i', l: 'Inteiros', cls: 'r' }, { k: 'm', l: 'Meios', cls: 'r' }, { k: 'fa', l: 'Faltas', cls: 'r' },
      { k: 'dias', l: 'Total de dias', cls: 'r num', h: r => numBR(r.dias) },
      { k: 'datas', l: 'Datas' }
    ], rows, { vazio: 'Nenhum dia registrado com esses filtros.', rodape: ['Total', '', '', '', String(soma('i')), String(soma('m')), String(soma('fa')), numBR(tot), ''] })}`;
}
const XL = { estado: 'parado' }; // o gerador de Excel só carrega quando alguém abre as planilhas
function dicaDownload() {
  const t = ehIOS()
    ? 'No iPhone, o arquivo abre a tela de compartilhar: escolha “Salvar em Arquivos” ou mande direto pelo WhatsApp.'
    : 'No Android, o arquivo vai para a pasta Download. Se o download não começar, marque “Compartilhar o arquivo” acima.';
  return `<p class="small muted" style="margin-top:10px">${t}</p>`;
}
function planilhasHTML() {
  if (XL.estado === 'parado') setTimeout(carregarXLSX, 0);
  const p = UI.plan, xl = XL.estado;
  const share = podeCompartilhar();
  const xlBox = xl === 'falhou'
    ? '<p class="small">O gerador de Excel não carregou neste ambiente. Use os arquivos CSV ao lado: eles abrem direto no Excel.</p>'
    : `<button type="button" class="btn acc big" data-act="dl-xlsx"${xl === 'ok' ? '' : ' disabled'}>${ic('sheet')} ${xl === 'ok' ? 'Baixar Excel (.xlsx)' : 'Preparando o Excel…'}</button><p class="small muted">5 abas: Resumo por Obra, Fechamento, Presenças, Lançamentos e Cadastros.</p>`;
  return `<section class="card">
    <h2>Baixar planilhas (Excel Windows)</h2>
    <p class="muted small">Escolha o período e, se quiser, uma obra. Os valores saem como números, prontos para fórmulas no Excel.</p>
    <div class="row2" style="margin-top:12px">
      <fieldset><legend>Período</legend><div class="radio-col">
        <label><input type="radio" name="plan-escopo" value="comp" data-ch="plan" data-k="escopo"${p.escopo === 'comp' ? ' checked' : ''}> Competência atual (${fmtComp(UI.comp)})</label>
        <label><input type="radio" name="plan-escopo" value="todo" data-ch="plan" data-k="escopo"${p.escopo === 'todo' ? ' checked' : ''}> Todo o período</label></div></fieldset>
      <label class="fld"><span>Obra (opcional)</span><select id="plan-obra" data-ch="plan" data-k="obra"><option value="">Todas as obras</option>${obrasOrdenadas().map(o => `<option value="${esc(o.id)}"${p.obra === o.id ? ' selected' : ''}>${esc(o.nome)}</option>`).join('')}</select></label>
    </div>
    <div class="dl-grid">
      <div class="dl-box"><h3>Excel completo (.xlsx)</h3>${xlBox}</div>
      <div class="dl-box${xl === 'falhou' ? ' destaque' : ''}">
        <h3>CSV para Excel em português</h3>
        <button type="button" class="btn${xl === 'falhou' ? ' pri' : ''}" data-act="dl-csv" data-k="resumo">${ic('dl')} Resumo/Fechamento (.csv)</button>
        <button type="button" class="btn${xl === 'falhou' ? ' pri' : ''}" data-act="dl-csv" data-k="presencas">${ic('dl')} Presenças (.csv)</button>
        <button type="button" class="btn${xl === 'falhou' ? ' pri' : ''}" data-act="dl-csv" data-k="lancamentos">${ic('dl')} Lançamentos (.csv)</button>
        <p class="small muted">Resumo/Fechamento: uma linha por pessoa e obra. Separador ponto e vírgula, acentos preservados e vírgula decimal.</p>
      </div>
    </div>
    ${share && !ehIOS() ? `<label class="chk" style="margin-top:10px"><input type="checkbox" id="plan-share" data-ch="share"${UI.share ? ' checked' : ''}> Compartilhar o arquivo (WhatsApp, Drive, e-mail) em vez de baixar</label>` : ''}
    ${dicaDownload()}
  </section>
  <section class="card">
    <h2>Backup</h2>
    <p class="muted small">Cópia completa de obras, pessoas, vínculos, presenças e lançamentos. Serve para guardar, levar para outro aparelho ou restaurar.</p>
    <div class="btn-row" style="margin-top:12px">
      <button type="button" class="btn pri" data-act="bk-exportar">${ic('dl')} Exportar backup (.json)</button>
      <button type="button" class="btn" data-act="bk-copiar">${ic('copy')} Copiar JSON</button>
      ${souAdmin() ? `<button type="button" class="btn" data-act="bk-importar">${ic('up')} Importar backup (.json)</button>
      <button type="button" class="btn" data-act="bk-colar">${ic('clip')} Colar JSON para restaurar</button>` : ''}
    </div>
  </section>`;
}

/* ============================================================
   Config
   ============================================================ */
function armazenamentoHTML() {
  const [st] = textoStatus();
  const proj = FBCFG && FBCFG.projectId ? ` Projeto do Firebase: ${FBCFG.projectId}.` : '';
  const ult = Store.ultimoSalvo ? ` Última gravação na nuvem às ${horaTxt(Store.ultimoSalvo)}.` : '';
  return `<p><strong>${esc(st)}</strong></p><p class="muted small">Os dados ficam na nuvem do Firebase e são os mesmos para toda a equipe. Este aparelho guarda uma cópia: sem internet, dá para continuar lançando, e tudo é enviado quando a conexão voltar.${esc(proj + ult)}</p>${Store.somenteLeitura ? '<p class="err-msg">Sem permissão para salvar.</p>' : ''}`;
}
function vConfig() {
  const adm = souAdmin();
  // Só consulta: conta, instalação e situação da conexão. Nada de equipe, empresa, backup ou valores.
  if (soConsulta()) return `<div class="wrap pt"><h1 class="pg">Configurações</h1>
    ${contaHTML()}
    ${instalarHTML()}
    <section class="card"><h2>Conexão</h2><p><strong>${esc(textoStatus()[0])}</strong></p><p class="muted small">As presenças chegam da nuvem sozinhas, assim que alguém da equipe marca. Sem internet, o app mostra a última cópia guardada neste aparelho.</p></section>
  </div>`;
  return `<div class="wrap pt"><h1 class="pg">Configurações</h1>
    ${contaHTML()}
    ${equipeHTML()}
    ${instalarHTML()}
    <section class="card"><h2>Armazenamento</h2>${armazenamentoHTML()}</section>
    ${empresaForm('cfg')}
    <section class="card"><h2>Backup</h2><p class="muted small">Cópia completa em um arquivo, para guardar fora do Firebase de vez em quando.${adm ? '' : ' Só administradores podem restaurar um backup.'}</p>
      <div class="btn-row" style="margin-top:12px"><button type="button" class="btn pri" data-act="bk-exportar">${ic('dl')} Exportar backup (.json)</button><button type="button" class="btn" data-act="bk-copiar">${ic('copy')} Copiar JSON</button>${adm ? `<button type="button" class="btn" data-act="bk-importar">${ic('up')} Importar (.json)</button><button type="button" class="btn" data-act="bk-colar">${ic('clip')} Colar JSON</button>` : ''}</div></section>
    ${adm ? `<section class="card"><h2>Dados</h2><p class="muted small" style="margin-bottom:12px">Estas ações mudam os dados de toda a equipe. Os dados de exemplo usam as obras Residencial Alpha e Reforma Comercial Centro.</p>
      <div class="btn-row">${temExemplo() ? `<button type="button" class="btn" data-act="exemplo-remover">${ic('trash')} Remover dados de exemplo</button>` : `<button type="button" class="btn" data-act="exemplo-carregar">${ic('sheet')} Carregar dados de exemplo</button>`}<button type="button" class="btn danger" data-act="apagar-tudo">${ic('trash')} Apagar todos os dados</button></div></section>` : ''}
    <section class="card"><h2>Ajuda rápida</h2>
      <ul class="small" style="margin:0;padding-left:18px;display:grid;gap:6px">
        <li>Calendário: cada toque no dia alterna dia inteiro (1), meio período (0,5) e falta (0).</li>
        <li>Duas pessoas podem lançar ao mesmo tempo, até no mesmo vínculo: cada dia e cada lançamento é gravado separado.</li>
        <li>Sem internet, continue lançando normalmente. O ponto no topo fica rosa e tudo sobe quando a conexão voltar.</li>
        <li>Valores aceitam vírgula ou ponto: 180,50 ou 180.50.</li>
        <li>Recibo: “Copiar recibo” e colar no WhatsApp funciona sempre; “Abrir no WhatsApp” já leva o texto pronto.</li>
        <li>Planilhas: o .xlsx e os .csv abrem direto no Excel. No iPhone, escolha “Salvar em Arquivos” na tela de compartilhar; no Android, o arquivo vai para a pasta Download.</li>
        <li>Mensalistas que atendem várias obras: use a obra “Equipe Fixa / Geral”.</li>
      </ul></section>
  </div>`;
}

/* ============================================================
   Painel de presenças (aba Presenças)
   Só leitura: calendário colorido do mês, por obra, sem valores.
   - Só consulta: só as presenças da pessoa ligada à conta (membros/{email}.pessoaId).
   - Administrador e editor (por #presencas): toda a equipe, com filtro por obra e busca.
   - Link das presenças (#ver-…): a mesma tela de uma pessoa, sem login (vPublico).
   ============================================================ */
const PRES_COR = { '1': ['v1', 'dia inteiro'], '0.5': ['v05', 'meio período'], '0': ['v0', 'falta'] };
const LEGENDA_PRES = '<div class="legend legend-p small" aria-label="Legenda das cores"><span><i class="lg v1"></i>Dia inteiro</span><span><i class="lg v05"></i>Meio período</span><span><i class="lg v0"></i>Falta</span><span><i class="lg"></i>Sem registro</span><span><i class="lg ob"></i>Com observação</span></div>';
function presVincs() {
  const q = norm(UI.presQ);
  return vincsDaComp(UI.comp)
    .filter(v => !UI.presObra || v.obraId === UI.presObra)
    .filter(v => !q || norm(nomePessoa(v.pessoaId)).includes(q) || norm(v.funcao).includes(q));
}
function vPresencas() {
  if (!Store.carregado && !temDados()) return vCarregando();
  if (soConsulta()) return vMinhasPresencas();
  const doMes = vincsDaComp(UI.comp);
  const obrasMes = obrasOrdenadas().filter(o => doMes.some(v => v.obraId === o.id));
  if (UI.presObra && !obrasMes.some(o => o.id === UI.presObra)) UI.presObra = '';
  const opc = [`<option value="">Todas as obras (${obrasMes.length})</option>`, ...obrasMes.map(o => `<option value="${esc(o.id)}"${UI.presObra === o.id ? ' selected' : ''}>${esc(o.nome)}</option>`)].join('');
  return `<div class="wrap pt pres-painel"><h1 class="pg">Presenças <span class="muted pres-mes">${esc(compLongo(UI.comp))}</span></h1>
    ${doMes.length ? `<div class="pres-tools">
      <label class="fld"><span>Obra</span><select id="pres-obra" data-ch="pres-obra">${opc}</select></label>
      <label class="fld"><span>Pessoa</span><input class="inp" type="search" id="pres-q" data-in="presq" value="${esc(UI.presQ)}" placeholder="Buscar pelo nome" autocomplete="off"></label>
    </div>
    ${LEGENDA_PRES}
    <div id="pres-res">${presResHTML()}</div>`
    : `<div class="card empty"><p><strong>Nenhuma presença em ${fmtComp(UI.comp)}.</strong></p><p class="muted small">Ninguém foi colocado em obra neste mês. Use o mês no topo da tela para ver outro mês.</p></div>`}
  </div>`;
}
/* Só consulta: as presenças da própria pessoa, uma caixa por obra. */
function vMinhasPresencas() {
  const pe = S.pessoas[Store.pessoaId];
  if (!pe) return `<div class="wrap pt pres-painel"><h1 class="pg">Suas presenças</h1><div class="card empty"><p><strong>Falta ligar o seu acesso ao seu nome.</strong></p>
    <p class="muted small">Peça ao administrador: em Config › Equipe, ao lado do seu e-mail, ele escolhe o seu nome no cadastro. Assim que ele escolher, suas presenças aparecem aqui sozinhas.</p></div></div>`;
  const itens = vincsDaComp(UI.comp).filter(v => v.pessoaId === pe.id)
    .sort((a, b) => cmpTxt(nomeObra(a.obraId), nomeObra(b.obraId)))
    .map(v => ({ id: v.id, comp: v.comp, titulo: nomeObra(v.obraId), sub: v.funcao || pe.funcao || '', presencas: v.presencas }));
  return `<div class="wrap pt pres-painel">${pessoaPainelHTML(pe.nome, UI.comp, itens, '', 'Use o mês no topo da tela para ver outro mês.')}</div>`;
}
/* Tela de uma pessoa (Só consulta e link): título, mês, legenda, resumo e uma caixa por obra. */
function pessoaPainelHTML(nome, comp, itens, nav, dicaMes) {
  return `<h1 class="pg pres-nome">Presenças de ${esc(nome)}</h1>
    ${nav || `<p class="pres-mes-l muted">${esc(compLongo(comp))}</p>`}
    ${itens.length ? `${LEGENDA_PRES}${resumoPresHTML(itens, false)}
      <div class="pres-grid">${itens.map(cartaoPresHTML).join('')}</div>`
    : `<div class="card empty"><p><strong>Nenhum dia registrado em ${fmtComp(comp)}.</strong></p><p class="muted small">${esc(dicaMes)}</p></div>`}`;
}
function resumoPresHTML(itens, nPessoas) {
  let inteiros = 0, meios = 0, faltas = 0;
  for (const it of itens) for (const x of presencasOrdenadas(it)) { if (x.p === 1) inteiros++; else if (x.p === 0.5) meios++; else faltas++; }
  const tile = (cls, rot, val) => `<div class="pres-tile ${cls}"><span>${rot}</span><strong class="num">${val}</strong></div>`;
  return `<div class="pres-resumo">
      ${nPessoas === false ? '' : tile('', plural(nPessoas, 'Pessoa', 'Pessoas'), nPessoas)}${tile('', 'Dias trabalhados', numBR(inteiros + meios * 0.5))}
      ${tile('v1', 'Dias inteiros', inteiros)}${tile('v05', 'Meios períodos', meios)}${tile('v0', 'Faltas', faltas)}
    </div>`;
}
function presResHTML() {
  const vs = presVincs();
  if (!vs.length) return `<div class="card empty"><p>Ninguém encontrado com esse filtro em ${fmtComp(UI.comp)}.</p></div>`;
  const pessoas = new Set(vs.map(v => v.pessoaId)).size;
  const grupos = obrasOrdenadas().map(o => [o, vs.filter(v => v.obraId === o.id).sort(porNomePessoa)]).filter(([, l]) => l.length);
  const soltos = vs.filter(v => !S.obras[v.obraId]).sort(porNomePessoa);
  if (soltos.length) grupos.push([{ id: '', nome: '(obra removida)' }, soltos]);
  const item = v => { const pe = S.pessoas[v.pessoaId] || {}; return { id: v.id, comp: v.comp, titulo: pe.nome || '(pessoa removida)', sub: v.funcao || pe.funcao || '', presencas: v.presencas }; };
  return `${resumoPresHTML(vs, pessoas)}
    ${grupos.map(([o, l]) => `<section class="pres-obra" aria-label="${esc(o.nome)}"><h2>${esc(o.nome)}</h2><div class="pres-grid">${l.map(v => cartaoPresHTML(item(v))).join('')}</div></section>`).join('')}`;
}
/* Caixa com o calendário de um vínculo: { id, comp, titulo, sub, presencas }. */
function cartaoPresHTML(it) {
  const pres = presencasOrdenadas(it);
  let inteiros = 0, meios = 0, faltas = 0;
  for (const x of pres) { if (x.p === 1) inteiros++; else if (x.p === 0.5) meios++; else faltas++; }
  const dias = inteiros + meios * 0.5;
  const comObs = pres.filter(x => x.obs);
  return `<article class="card pres-card" data-pres-v="${esc(it.id)}">
    <header><h3>${esc(it.titulo)}</h3>${it.sub ? `<p class="muted small">${esc(it.sub)}</p>` : ''}</header>
    <p class="pres-cont"><strong class="num">${numBR(dias)} ${plural(dias, 'dia', 'dias')}</strong> <span class="muted small">${inteiros} ${plural(inteiros, 'inteiro', 'inteiros')} · ${meios} ${plural(meios, 'meio', 'meios')} · ${faltas} ${plural(faltas, 'falta', 'faltas')}</span></p>
    ${calLeituraHTML(it, it.titulo)}
    ${comObs.length ? `<ul class="obs-list small" aria-label="Observações">${comObs.map(x => `<li><strong>${fmtDM(x.data)}</strong> (${DOW_C[dow(x.data)]}) · ${TURNO[String(x.p)]} — ${esc(x.obs)}</li>`).join('')}</ul>` : ''}
    ${pres.length ? '' : '<p class="muted small">Nenhum dia marcado ainda neste mês.</p>'}
  </article>`;
}
function calLeituraHTML(v, nome) {
  const n = diasNoMes(v.comp), first = dow(v.comp + '-01'), hj = hoje();
  let h = DOW_1.map(d => `<span class="dow" aria-hidden="true">${d}</span>`).join('');
  for (let i = 0; i < first; i++) h += '<span aria-hidden="true"></span>';
  for (let d = 1; d <= n; d++) {
    const s = v.comp + '-' + pad(d);
    const e = (v.presencas || {})[s];
    const cor = e ? PRES_COR[String(e.p)] : null;
    const cls = ['pday', cor ? cor[0] : '', e && e.obs ? 'obs' : '', s === hj ? 'today' : '', dow(s) === 0 ? 'sun' : ''].filter(Boolean).join(' ');
    const txt = `${cor ? cor[1] : 'sem registro'}${e && e.obs ? ' — ' + e.obs : ''}`;
    h += `<span class="${cls}" data-d="${s}" title="${esc(fmtDM(s) + ': ' + txt)}">${d}<span class="sr">, ${esc(txt)}</span></span>`;
  }
  return `<div class="cal pcal" role="group" aria-label="${esc(`Presenças de ${nome} em ${compLongo(v.comp)}`)}">${h}</div>`;
}

/* ============================================================
   Link das presenças: a pessoa vê o próprio calendário sem entrar no app
   publico/{codigo} guarda só nome, obras e dias (sem valores). O código tem 24 letras e
   números aleatórios e só existe no link (#ver-<nome>-<codigo>); as regras deixam qualquer
   um ler um documento pelo código, mas não listar. Administradores e editores mantêm o
   documento atualizado: depois de cada alteração feita no aparelho deles, o app refaz o
   conteúdo de cada pessoa com link e grava se mudou (sincronizarPublicos).
   ============================================================ */
const TOKEN_OK = /^[A-Za-z0-9]{24}$/;
const tokenOk = t => typeof t === 'string' && TOKEN_OK.test(t);
function novoToken() {
  const c = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789';
  const b = new Uint8Array(24);
  crypto.getRandomValues(b);
  return Array.from(b, x => c[x % c.length]).join('');
}
function tokenDoHash() {
  let h = '';
  try { h = decodeURIComponent(location.hash.slice(1)); } catch (e) { h = ''; }
  const m = /^ver-(?:.*-)?([A-Za-z0-9]{24})$/.exec(h);
  return m ? m[1] : '';
}
const urlLinkPessoa = p => `${urlApp()}#ver-${slug(p.nome)}-${p.link}`;
// No celular de quem recebeu o link (sem conta), o app lembra o link: o ícone da tela inicial abre as presenças.
const LS_LINK = 'herbas-diarias:link';
function lembrarLink(t) { try { if (tokenOk(t)) localStorage.setItem(LS_LINK, t); } catch (e) { /* ignora */ } }
function linkLembrado() { try { const t = localStorage.getItem(LS_LINK); return tokenOk(t) ? t : ''; } catch (e) { return ''; } }
function esquecerLink() { try { localStorage.removeItem(LS_LINK); } catch (e) { /* ignora */ } }

function presLimpa(pres) {
  const o = {};
  for (const [d, e] of Object.entries(pres || {})) {
    if (!ehData(d) || !e || !(e.p === 1 || e.p === 0.5 || e.p === 0)) continue;
    o[d] = e.obs ? { p: e.p, obs: String(e.obs).slice(0, 140) } : { p: e.p };
  }
  return o;
}
function conteudoPublico(p) {
  const vs = Object.values(S.vinculos).filter(v => v.pessoaId === p.id && ehComp(v.comp));
  const comps = [...new Set(vs.map(v => v.comp))].sort().reverse().slice(0, 24); // até 2 anos
  const meses = {};
  for (const c of comps) {
    meses[c] = vs.filter(v => v.comp === c)
      .sort((a, b) => cmpTxt(nomeObra(a.obraId), nomeObra(b.obraId)) || cmpTxt(a.id, b.id))
      .map(v => ({ obra: nomeObra(v.obraId), funcao: v.funcao || p.funcao || '', presencas: presLimpa(v.presencas) }));
  }
  return { nome: p.nome, funcao: p.funcao || '', empresa: S.config.empresa || APP, meses };
}
const PUB_ULT = new Map(); // código → o que este aparelho sabe que está na nuvem
let pubTimer = 0, pubRodando = false, pubDeNovo = false;
function agendarPublicos() { clearTimeout(pubTimer); pubTimer = setTimeout(sincronizarPublicos, 1500); }
const podePublicar = () => Store.fase === 'ok' && Store.carregado && !!Store.db && (Store.papel === 'admin' || Store.papel === 'editor') && !Store.somenteLeitura && !Store.pubSemRegra;
async function sincronizarPublicos() {
  if (pubRodando) { pubDeNovo = true; return; }
  if (!podePublicar()) return;
  pubRodando = true;
  try {
    for (const p of Object.values(S.pessoas)) {
      if (!tokenOk(p.link) || !podePublicar()) continue;
      const dados = conteudoPublico(p);
      const ref = FB.doc(Store.db, 'publico', p.link);
      if (!PUB_ULT.has(p.link)) {
        try {
          const sn = await FB.getDoc(ref);
          if (sn.exists()) { const { atualizado, ...resto } = sn.data(); PUB_ULT.set(p.link, resto); }
        } catch (e) { /* sem internet: grava assim mesmo */ }
      }
      if (igual(PUB_ULT.get(p.link), dados)) continue;
      PUB_ULT.set(p.link, dados);
      gravarPublico(ref, { ...dados, atualizado: agoraTxt() }, p.link);
    }
  } finally {
    pubRodando = false;
    if (pubDeNovo) { pubDeNovo = false; agendarPublicos(); }
  }
}
function gravarPublico(ref, dados, token) {
  Store.pend++; atualizarStatus();
  FB.setDoc(ref, dados)
    .then(() => { Store.ultimoSalvo = Date.now(); }, e => erroPublico(e, token))
    .finally(() => { Store.pend = Math.max(0, Store.pend - 1); atualizarStatus(); });
}
function erroPublico(e, token) {
  if (token) PUB_ULT.delete(token);
  const code = String((e && e.code) || '').replace(/^firestore\//, '');
  console.warn('link das presenças', e);
  if (code === 'permission-denied' && !Store.pubSemRegra) {
    Store.pubSemRegra = true; // não insiste: as regras publicadas ainda não têm publico/{codigo}
    toast('O link das presenças não pôde ser salvo: falta publicar as regras novas do Firestore (docs/CONFIGURAR.md, passo 3).');
  }
}
/* Pessoa excluída ou com o link trocado/desativado: o documento do link antigo sai da nuvem. */
function apagarLinkAntigo(col, antes, novo) {
  if (col !== 'pessoas' || !antes || !tokenOk(antes.link) || (novo && novo.link === antes.link)) return;
  PUB_ULT.delete(antes.link);
  if (!Store.db || Store.pubSemRegra) return;
  FB.deleteDoc(FB.doc(Store.db, 'publico', antes.link)).catch(e => erroPublico(e, ''));
}

/* Na ficha da pessoa (Cadastros › Pessoas › Editar), só para administradores. */
function linkPessoaHTML(p) {
  const tem = tokenOk(p.link);
  return `<h3>Link das presenças</h3>
    <p class="small muted">${tem ? 'Quem abrir este link vê o calendário de presenças desta pessoa, sem precisar de conta no app. Não aparece nenhum valor.'
      : 'Crie um link para esta pessoa ver o próprio calendário de presenças sem precisar de conta no app. Não aparece nenhum valor.'}</p>
    ${tem ? `<p class="pe-url small">${esc(urlLinkPessoa(p))}</p>` : ''}
    <div class="btn-row">${tem
      ? `<button type="button" class="btn pri" data-act="pub-copiar" data-id="${esc(p.id)}">${ic('copy')} Copiar link</button><button type="button" class="btn acc" data-act="pub-whats" data-id="${esc(p.id)}">${ic('chat')} Enviar pelo WhatsApp</button><button type="button" class="btn" data-act="pub-desativar" data-id="${esc(p.id)}">${ic('trash')} Desativar link</button>`
      : `<button type="button" class="btn pri" data-act="pub-criar" data-id="${esc(p.id)}">${ic('plus')} Criar link das presenças</button>`}</div>`;
}
function atualizarSecaoLink(id) { const el = document.getElementById('pe-link'); const p = S.pessoas[id]; if (el && p) el.innerHTML = linkPessoaHTML(p); }
function criarLinkPessoa(id) {
  const p = S.pessoas[id];
  if (!p || !exigirAdmin()) return;
  if (!tokenOk(p.link)) gravarItem('pessoas', { ...p, link: novoToken() });
  atualizarSecaoLink(id);
  toast('Link criado. Agora é só copiar ou mandar pelo WhatsApp.');
}
async function desativarLinkPessoa(id) {
  const p = S.pessoas[id];
  if (!p || !tokenOk(p.link) || !exigirAdmin()) return;
  const ok = await confirmar({ titulo: 'Desativar o link', msg: `O link das presenças de <strong>${esc(p.nome)}</strong> para de funcionar. Dá para criar outro depois, com outro endereço.`, ok: 'Desativar', perigo: true });
  if (!ok || !exigirAdmin() || !S.pessoas[id]) return;
  const { link, ...resto } = S.pessoas[id];
  gravarItem('pessoas', resto);
  atualizarSecaoLink(id);
  toast('Link desativado.');
}
function enviarLinkPessoa(id) {
  const p = S.pessoas[id];
  if (!p || !tokenOk(p.link)) return;
  const t = `Olá, ${p.nome.trim().split(/\s+/)[0]}! Neste link você acompanha os seus dias de trabalho (presenças) na ${S.config.empresa || APP}: ${urlLinkPessoa(p)}`;
  window.open(linkWhatsApp(p.telefone, t), '_blank', 'noopener');
}

/* Quem abriu o link: lê só publico/{codigo}, sem login. */
let pubIniciado = false;
function iniciarPublico() {
  if (Store.unsubPub || !Store.db) return;
  if (!tokenOk(Store.pubToken)) { Store.pubPronto = true; render(); return; }
  try {
    Store.unsubPub = FB.onSnapshot(FB.doc(Store.db, 'publico', Store.pubToken), { includeMetadataChanges: true }, snap => {
      const d = snap.exists() ? snap.data() : null;
      if (!d && snap.metadata.fromCache && !Store.pubPronto) return; // espera a resposta da nuvem
      Store.pub = d; Store.pubPronto = true; Store.pubErro = '';
      render();
    }, e => { console.error(e); Store.pubErro = String((e && e.code) || 'erro'); Store.pubPronto = true; render(); });
  } catch (e) { console.error(e); Store.pubErro = 'erro'; Store.pubPronto = true; render(); }
}
function vPublico() {
  const d = Store.pub;
  const empresa = (d && d.empresa) || APP;
  const topo = `<div class="pub-top"><svg class="logo" viewBox="0 0 32 32" aria-hidden="true"><rect width="32" height="32" rx="9" fill="#dff1f7"/><path d="M7 20.5a9 9 0 0 1 18 0z" fill="#06222e"/><rect x="5" y="20.5" width="22" height="3.6" rx="1.8" fill="#ff2e7e"/><rect x="14.6" y="9" width="2.8" height="7" rx="1.2" fill="#dff1f7"/></svg><span>${esc(empresa)}</span></div>`;
  const sair = `<div class="btn-row pub-sair"><button type="button" class="btn" data-act="pub-sair">Sou da equipe: entrar com e-mail e senha</button></div>`;
  if (!Store.pubPronto) return `<div class="wrap pt pub-painel">${topo}<div class="card"><p>Carregando as presenças…</p><p class="muted small">Na primeira vez, o link precisa de internet.</p></div></div>`;
  if (!d) return `<div class="wrap pt pub-painel">${topo}<div class="card empty"><p><strong>Este link não está ativo.</strong></p>
    <p class="muted small">${Store.pubErro === 'unavailable' ? 'Sem internet no momento. Tente de novo quando a conexão voltar.' : 'Ele pode ter sido desativado ou estar incompleto. Peça um link novo a quem te enviou.'}</p></div>${sair}</div>`;
  const meses = d.meses && typeof d.meses === 'object' ? d.meses : {};
  const comps = Object.keys(meses).filter(ehComp).sort().reverse();
  if (!pubIniciado) { pubIniciado = true; if (!Array.isArray(meses[UI.comp]) && comps.length) UI.comp = comps[0]; }
  const opcs = [...new Set([...comps, UI.comp])].sort().reverse().map(c => `<option value="${c}"${c === UI.comp ? ' selected' : ''}>${esc(compLongo(c))}</option>`).join('');
  const nav = `<div class="pub-nav" role="group" aria-label="Mês"><button type="button" class="icon-btn" data-act="pub-mes" data-k="-1" aria-label="Mês anterior">${ic('chevL')}</button><select data-ch="pub-comp" aria-label="Mês">${opcs}</select><button type="button" class="icon-btn" data-act="pub-mes" data-k="1" aria-label="Próximo mês">${ic('chevR')}</button></div>`;
  const itens = (Array.isArray(meses[UI.comp]) ? meses[UI.comp] : []).filter(x => x && typeof x === 'object')
    .map((x, i) => ({ id: 'pub-' + i, comp: UI.comp, titulo: String(x.obra || 'Obra'), sub: String(x.funcao || ''), presencas: x.presencas && typeof x.presencas === 'object' ? x.presencas : {} }));
  return `<div class="wrap pt pres-painel pub-painel">${topo}${pessoaPainelHTML(String(d.nome || ''), UI.comp, itens, nav, 'Use as setas acima para ver outro mês.')}
    <p class="small muted pub-rodape">${d.atualizado ? `Atualizado em ${esc(fmtData(String(d.atualizado).slice(0, 10)))} às ${esc(String(d.atualizado).slice(11, 16))}. ` : ''}Só para consulta: quem marca as presenças é a equipe da obra.</p>
    ${sair}</div>`;
}

/* ============================================================
   Modais (sem alert/confirm/prompt do navegador)
   ============================================================ */
const MODAIS = [];
let modalSeq = 0;
function abrirModal({ titulo, corpo, rodape = '', tamanho = '', kind = '', args = null, estado = null, fora = true, aoAbrir, aoFechar }) {
  const id = 'm' + (++modalSeq);
  const wrap = document.createElement('div');
  wrap.className = 'modal-wrap';
  wrap.innerHTML = `<div class="modal-bg"${fora ? ' data-fechar' : ''}></div><div class="modal ${tamanho}" role="dialog" aria-modal="true" aria-labelledby="${id}-t" tabindex="-1"><header class="modal-h"><h2 id="${id}-t">${esc(titulo)}</h2><button type="button" class="icon-btn" data-fechar aria-label="Fechar">${ic('x')}</button></header><div class="modal-b">${corpo}</div>${rodape ? `<footer class="modal-f">${rodape}</footer>` : ''}</div>`;
  document.body.appendChild(wrap);
  const m = { id, wrap, el: wrap.querySelector('.modal'), kind, args, estado, aoFechar, foco: document.activeElement };
  MODAIS.push(m);
  document.body.classList.add('has-modal');
  wrap.addEventListener('click', e => { if (e.target.closest('[data-fechar]')) { e.preventDefault(); fecharModal(m); } });
  if (aoAbrir) aoAbrir(m);
  setTimeout(() => {
    if (!document.contains(m.el)) return;
    let alvo = m.el;
    try {
      if (window.matchMedia('(pointer: fine)').matches) alvo = m.el.querySelector('[autofocus]') || m.el.querySelector('.modal-b input:not([type=hidden]):not([type=radio]):not([type=checkbox]):not([readonly]), .modal-b select, .modal-b textarea:not([readonly])') || m.el;
    } catch (e) { /* ignora */ }
    try { alvo.focus({ preventScroll: true }); } catch (e) { /* ignora */ }
  }, 40);
  return m;
}
function fecharModal(m = MODAIS[MODAIS.length - 1]) {
  if (!m) return;
  const i = MODAIS.indexOf(m);
  if (i < 0) return;
  MODAIS.splice(i, 1);
  m.wrap.remove();
  if (!MODAIS.length) document.body.classList.remove('has-modal');
  if (m.aoFechar) m.aoFechar();
  if (m.foco && document.contains(m.foco)) { try { m.foco.focus({ preventScroll: true }); } catch (e) { /* ignora */ } }
}
function confirmar({ titulo, msg, ok = 'Confirmar', perigo = false, cancelar = 'Cancelar', extra = '' }) {
  return new Promise(res => {
    let r = false;
    abrirModal({
      titulo, corpo: `<p>${msg}</p>${extra}`,
      rodape: `<button type="button" class="btn" data-fechar>${esc(cancelar)}</button><button type="button" class="btn ${perigo ? 'danger' : 'pri'}" data-ok autofocus>${esc(ok)}</button>`,
      aoAbrir: m => { m.el.querySelector('[data-ok]').addEventListener('click', () => { r = true; fecharModal(m); }); },
      aoFechar: () => res(r)
    });
  });
}
const segRadios = (name, opts, val) => `<div class="seg" role="radiogroup">${opts.map(([v, l]) => `<label class="${v === val ? 'on' : ''}"><input type="radio" name="${name}" value="${esc(v)}"${v === val ? ' checked' : ''}>${esc(l)}</label>`).join('')}</div>`;
function sincSeg(root) { for (const lb of $$('.seg label', root)) { const i = lb.querySelector('input'); lb.classList.toggle('on', !!(i && i.checked)); } }
function marcarErro(m, campoId, msgId, msg) {
  for (const x of $$('[aria-invalid]', m.el)) x.removeAttribute('aria-invalid');
  const out = $('#' + msgId, m.el);
  if (out) out.textContent = msg || '';
  if (!campoId) return;
  const el = $('#' + campoId, m.el);
  if (el) { el.setAttribute('aria-invalid', 'true'); try { el.focus(); } catch (e) { /* ignora */ } }
}

/* ---------------- Obra ---------------- */
function abrirObra(id, est) {
  const o = id ? S.obras[id] : null;
  if (id && !o) return;
  const e = est || (o ? { nome: o.nome, cliente: o.cliente || '', endereco: o.endereco || '', inicio: o.inicio || '', status: o.status || 'andamento' } : { nome: '', cliente: '', endereco: '', inicio: hoje(), status: 'andamento' });
  const nv = o ? Object.values(S.vinculos).filter(v => v.obraId === o.id).length : 0;
  const corpo = `<form id="f-obra" novalidate>
    <label class="fld"><span>Nome da obra *</span><input id="ob-nome" value="${esc(e.nome)}" maxlength="120" required autocomplete="off"></label>
    <label class="fld"><span>Cliente</span><input id="ob-cliente" value="${esc(e.cliente)}" maxlength="120" autocomplete="off"></label>
    <label class="fld"><span>Endereço (opcional)</span><input id="ob-end" value="${esc(e.endereco)}" maxlength="200" autocomplete="off"></label>
    <div class="row2"><label class="fld"><span>Data de início</span><input type="date" id="ob-inicio" value="${esc(e.inicio)}"></label>
    <label class="fld"><span>Status</span><select id="ob-status">${Object.entries(STATUS_OBRA).map(([k, l]) => `<option value="${k}"${e.status === k ? ' selected' : ''}>${l}</option>`).join('')}</select></label></div>
    <p class="err-msg" id="ob-err" role="alert"></p>
  </form>`;
  const rodape = `${o ? `<button type="button" class="btn danger" data-del>${ic('trash')} Excluir</button><span class="sp"></span>` : ''}<button type="button" class="btn" data-fechar>Cancelar</button><button type="submit" form="f-obra" class="btn pri">${ic('check')} Salvar obra</button>`;
  abrirModal({ titulo: o ? 'Editar obra' : 'Nova obra', corpo, rodape, kind: 'obra', args: { id: id || '' }, estado: e, fora: false, aoAbrir: m => {
    const q = s => $(s, m.el);
    const ler = () => { Object.assign(e, { nome: q('#ob-nome').value, cliente: q('#ob-cliente').value, endereco: q('#ob-end').value, inicio: q('#ob-inicio').value, status: q('#ob-status').value }); m.estado = e; };
    const f = q('#f-obra');
    f.addEventListener('input', ler); f.addEventListener('change', ler);
    f.addEventListener('submit', ev => {
      ev.preventDefault(); ler();
      if (!e.nome.trim()) return marcarErro(m, 'ob-nome', 'ob-err', 'Informe o nome da obra.');
      if (!podeEditar()) return;
      const atual = o ? S.obras[o.id] : null;
      const novo = { ...(atual || o || {}), id: o ? o.id : novoId('o'), nome: e.nome.trim(), cliente: e.cliente.trim(), endereco: e.endereco.trim(), inicio: ehData(e.inicio) ? e.inicio : '', status: STATUS_OBRA[e.status] ? e.status : 'andamento' };
      gravarItem('obras', novo);
      fecharModal(m);
      toast(o ? 'Obra atualizada.' : 'Obra cadastrada.');
      if (!o && UI.tab === 'obras') ir('obra', novo.id); else renderManter();
    });
    const del = m.el.querySelector('[data-del]');
    if (del) del.addEventListener('click', async () => {
      const ok = await confirmar({ titulo: 'Excluir obra', msg: `Excluir <strong>${esc(o.nome)}</strong>${nv ? ` e ${nv} ${plural(nv, 'vínculo', 'vínculos')} (com presenças e lançamentos)` : ''}? Não dá para desfazer.`, ok: 'Excluir obra', perigo: true });
      if (!ok || !podeEditar()) return;
      for (const v of Object.values(S.vinculos)) if (v.obraId === o.id) apagarItem('vinculos', v.id);
      apagarItem('obras', o.id);
      fecharModal(m);
      toast('Obra excluída.');
      if (UI.tab === 'obra' && UI.obraId === o.id) ir('obras'); else renderManter();
    });
  } });
}

/* ---------------- Pessoa ---------------- */
function abrirPessoa(id, est, aoSalvar) {
  const p = id ? S.pessoas[id] : null;
  if (id && !p) return;
  const e = est || (p ? { nome: p.nome, funcao: p.funcao || '', telefone: p.telefone || '', pixTipo: p.pixTipo || '', pixChave: p.pixChave || '' } : { nome: '', funcao: '', telefone: '', pixTipo: '', pixChave: '' });
  const nv = p ? Object.values(S.vinculos).filter(v => v.pessoaId === p.id).length : 0;
  const im = t => (t === 'Celular' ? 'tel' : t === 'E-mail' ? 'email' : 'text');
  const corpo = `<form id="f-pessoa" novalidate>
    <label class="fld"><span>Nome completo *</span><input id="pe-nome" value="${esc(e.nome)}" maxlength="120" required autocomplete="off"></label>
    <label class="fld"><span>Função principal</span><input id="pe-funcao" value="${esc(e.funcao)}" maxlength="80" placeholder="Ex.: Pedreiro" autocomplete="off"></label>
    <label class="fld"><span>Telefone / WhatsApp (com DDD)</span><input id="pe-tel" type="tel" value="${esc(e.telefone)}" inputmode="tel" maxlength="40" placeholder="(00) 00000-0000" autocomplete="off"></label>
    <div class="row2"><label class="fld"><span>Tipo de chave PIX</span><select id="pe-pixtipo"><option value="">Sem PIX</option>${PIX_TIPOS.map(t => `<option value="${t}"${t === e.pixTipo ? ' selected' : ''}>${t}</option>`).join('')}</select></label>
    <label class="fld"><span>Chave PIX</span><input id="pe-pix" value="${esc(e.pixChave)}" maxlength="140" inputmode="${im(e.pixTipo)}" autocomplete="off" autocapitalize="off" spellcheck="false"></label></div>
    <p class="err-msg" id="pe-err" role="alert"></p>
  </form>
  ${p && souAdmin() ? `<section class="pe-link" id="pe-link">${linkPessoaHTML(p)}</section>` : ''}`;
  const rodape = `${p ? `<button type="button" class="btn danger" data-del>${ic('trash')} Excluir</button><span class="sp"></span>` : ''}<button type="button" class="btn" data-fechar>Cancelar</button><button type="submit" form="f-pessoa" class="btn pri">${ic('check')} Salvar pessoa</button>`;
  abrirModal({ titulo: p ? 'Editar pessoa' : 'Nova pessoa', corpo, rodape, kind: aoSalvar ? '' : 'pessoa', args: { id: id || '' }, estado: e, fora: false, aoAbrir: m => {
    const q = s => $(s, m.el);
    const ler = () => { Object.assign(e, { nome: q('#pe-nome').value, funcao: q('#pe-funcao').value, telefone: q('#pe-tel').value, pixTipo: q('#pe-pixtipo').value, pixChave: q('#pe-pix').value }); m.estado = e; q('#pe-pix').setAttribute('inputmode', im(e.pixTipo)); };
    const f = q('#f-pessoa');
    f.addEventListener('input', ler); f.addEventListener('change', ler);
    f.addEventListener('submit', ev => {
      ev.preventDefault(); ler();
      if (!e.nome.trim()) return marcarErro(m, 'pe-nome', 'pe-err', 'Informe o nome.');
      if (e.pixChave.trim() && !e.pixTipo) return marcarErro(m, 'pe-pixtipo', 'pe-err', 'Escolha o tipo da chave PIX.');
      if (e.pixTipo && !e.pixChave.trim()) return marcarErro(m, 'pe-pix', 'pe-err', 'Informe a chave PIX ou escolha “Sem PIX”.');
      if (!podeEditar()) return;
      const atual = p ? S.pessoas[p.id] : null;
      const novo = { ...(atual || p || {}), id: p ? p.id : novoId('p'), nome: e.nome.trim(), funcao: e.funcao.trim(), telefone: e.telefone.trim(), pixTipo: e.pixTipo, pixChave: e.pixChave.trim() };
      gravarItem('pessoas', novo);
      fecharModal(m);
      toast(p ? 'Pessoa atualizada.' : 'Pessoa cadastrada.');
      if (aoSalvar) aoSalvar(novo.id); else renderManter();
    });
    const del = m.el.querySelector('[data-del]');
    if (del) del.addEventListener('click', async () => {
      if (nv) { marcarErro(m, '', 'pe-err', `Esta pessoa tem ${nv} ${plural(nv, 'vínculo', 'vínculos')}. Exclua os vínculos antes de excluir o cadastro.`); return; }
      const ok = await confirmar({ titulo: 'Excluir pessoa', msg: `Excluir o cadastro de <strong>${esc(p.nome)}</strong>?`, ok: 'Excluir', perigo: true });
      if (!ok || !podeEditar()) return;
      apagarItem('pessoas', p.id);
      fecharModal(m); toast('Pessoa excluída.'); renderManter();
    });
  } });
}

/* ---------------- Vínculo (pessoa + obra + mês) ---------------- */
const fmtCampo = (n, t) => (n === '' || n == null ? '' : t === 'brl' ? brlNum(num(n)) : numBR(num(n), 3, false));
function estadoDeVinc(v) {
  return { pessoaId: v.pessoaId, obraId: v.obraId, comp: v.comp, funcao: v.funcao || '', inicio: v.inicio || '', modalidade: v.modalidade,
    valorDiaria: fmtCampo(v.valorDiaria, 'brl'), salario: fmtCampo(v.salario, 'brl'), salModo: v.salModo || 'cheio', salDias: v.salDias || 'calendario', salDiasManual: fmtCampo(v.salDiasManual, 'q'),
    prodModo: v.prodModo || 'unitario', prodDesc: v.prodDesc || '', qtd: fmtCampo(v.qtd, 'q'), unidade: v.unidade || 'm2', valorUnit: fmtCampo(v.valorUnit, 'brl'), empTotal: fmtCampo(v.empTotal, 'brl'), empPct: fmtCampo(v.empPct, 'q'),
    adicionais: (v.adicionais || []).map(a => ({ desc: a.desc || '', qtd: fmtCampo(a.qtd, 'q'), valor: fmtCampo(a.valor, 'brl') })), obs: v.obs || '' };
}
function vincDeEstado(e, v) {
  return { ...(v || {}), id: v ? v.id : '', pessoaId: e.pessoaId, obraId: e.obraId, comp: e.comp, funcao: e.funcao.trim(), inicio: ehData(e.inicio) ? e.inicio : '', modalidade: e.modalidade,
    valorDiaria: numOuVazio(e.valorDiaria), salario: numOuVazio(e.salario), salModo: e.salModo, salDias: e.salDias, salDiasManual: numOuVazio(e.salDiasManual),
    prodModo: e.prodModo, prodDesc: e.prodDesc.trim(), qtd: numOuVazio(e.qtd), unidade: UNIDADES[e.unidade] ? e.unidade : 'm2', valorUnit: numOuVazio(e.valorUnit), empTotal: numOuVazio(e.empTotal), empPct: numOuVazio(e.empPct),
    adicionais: e.adicionais.filter(a => a.desc.trim() || String(a.valor).trim()).map(a => ({ desc: a.desc.trim(), qtd: numOuVazio(a.qtd), valor: numOuVazio(a.valor) })),
    obs: e.obs.trim(), presencas: v ? v.presencas || {} : {}, lancamentos: v ? v.lancamentos || [] : [] };
}
function validarVinc(e) {
  const er = [];
  const n = (val, campo, rot, { obrig = false, max = Infinity } = {}) => {
    if (String(val ?? '').trim() === '') { if (obrig) er.push([campo, `Informe ${rot}.`]); return; }
    const x = parseNum(val);
    if (!Number.isFinite(x) || x < 0) er.push([campo, `Confira ${rot}: use só números (ex.: 180,50).`]);
    else if (x > max) er.push([campo, `Confira ${rot}: máximo ${numBR(max)}.`]);
  };
  if (!e.pessoaId || !S.pessoas[e.pessoaId]) er.push(['vf-pessoa', 'Selecione a pessoa.']);
  if (!e.obraId || !S.obras[e.obraId]) er.push(['vf-obra', 'Selecione a obra.']);
  if (!ehComp(e.comp)) er.push(['vf-comp', 'Selecione o mês/ano.']);
  if (e.modalidade === 'diaria') n(e.valorDiaria, 'vf-diaria', 'o valor da diária', { obrig: true });
  else if (e.modalidade === 'salario') {
    n(e.salario, 'vf-sal', 'o salário mensal', { obrig: true });
    if (e.salModo === 'proporcional' && e.salDias === 'manual') n(e.salDiasManual, 'vf-saldiasn', 'o número de dias', { obrig: true, max: 31 });
  } else if (e.prodModo === 'empreitada') {
    n(e.empTotal, 'vf-emptot', 'o valor total da empreitada', { obrig: true });
    n(e.empPct, 'vf-pct', 'o % concluído', { max: 100 });
  } else {
    n(e.qtd, 'vf-qtd', 'a quantidade');
    n(e.valorUnit, 'vf-vu', 'o valor unitário', { obrig: true });
  }
  e.adicionais.forEach((a, i) => { n(a.qtd, '', `a quantidade do adicional ${i + 1}`); n(a.valor, '', `o valor do adicional ${i + 1}`); });
  return er;
}
function abrirVinc(args, est) {
  const v = args.id ? S.vinculos[args.id] : null;
  if (args.id && !v) return;
  if (!v && !Object.keys(S.obras).length) { toast('Cadastre uma obra primeiro.'); abrirObra(''); return; }
  const comp0 = ehComp(args.comp) ? args.comp : UI.comp;
  const e = est || (v ? estadoDeVinc(v) : { pessoaId: '', obraId: args.obraId || '', comp: comp0, funcao: '', inicio: comp0 + '-01', modalidade: 'diaria', valorDiaria: '', salario: '', salModo: 'cheio', salDias: 'calendario', salDiasManual: '', prodModo: 'unitario', prodDesc: '', qtd: '', unidade: 'm2', valorUnit: '', empTotal: '', empPct: '', adicionais: [], obs: '' });
  const comps = compsOpcoes();
  if (ehComp(e.comp) && !comps.includes(e.comp)) comps.push(e.comp);
  const optP = () => `<option value="">Selecione…</option>${pessoasOrdenadas().map(p => `<option value="${esc(p.id)}"${p.id === e.pessoaId ? ' selected' : ''}>${esc(p.nome)}${p.funcao ? ' — ' + esc(p.funcao) : ''}</option>`).join('')}<option value="__nova">+ Cadastrar nova pessoa…</option>`;
  const optO = `<option value="">Selecione…</option>${obrasOrdenadas().map(o => `<option value="${esc(o.id)}"${o.id === e.obraId ? ' selected' : ''}>${esc(o.nome)}</option>`).join('')}`;
  const r = (name, val, l, cur) => `<label><input type="radio" name="${name}" value="${val}"${cur === val ? ' checked' : ''}> ${l}</label>`;
  const corpo = `<form id="f-vinc" novalidate>
    <div class="row2">
      <label class="fld"><span>Pessoa *</span><select id="vf-pessoa">${optP()}</select></label>
      <label class="fld"><span>Obra *</span><select id="vf-obra">${optO}</select></label>
    </div>
    <div class="row2">
      <label class="fld"><span>Mês/ano (competência) *</span><select id="vf-comp">${comps.map(c => `<option value="${c}"${c === e.comp ? ' selected' : ''}>${fmtComp(c)}</option>`).join('')}</select></label>
      <label class="fld"><span>Data de início</span><input type="date" id="vf-inicio" value="${esc(e.inicio)}"></label>
    </div>
    <label class="fld"><span>Descrição / função na obra</span><input id="vf-funcao" value="${esc(e.funcao)}" maxlength="80" placeholder="Ex.: Pedreiro, Servente, Eletricista" autocomplete="off"></label>
    <fieldset><legend>Modalidade de pagamento (vale só para este vínculo)</legend>${segRadios('vf-mod', MODS.map(m => [m, MOD[m]]), e.modalidade)}</fieldset>
    <div class="mod-sec" data-sec="diaria">
      <label class="fld"><span>Valor da diária (R$) *</span><input id="vf-diaria" value="${esc(e.valorDiaria)}" inputmode="decimal" data-fmt="brl" placeholder="0,00" autocomplete="off"></label>
      <p class="small muted" style="margin-bottom:12px">Os dias são somados do calendário de presenças (meio período = 0,5).</p>
    </div>
    <div class="mod-sec" data-sec="salario">
      <label class="fld"><span>Salário mensal (R$) *</span><input id="vf-sal" value="${esc(e.salario)}" inputmode="decimal" data-fmt="brl" placeholder="0,00" autocomplete="off"></label>
      <fieldset><legend>Cálculo</legend><div class="radio-col">${r('vf-salmodo', 'cheio', 'Mês cheio', e.salModo)}${r('vf-salmodo', 'proporcional', 'Proporcional: (salário ÷ 30) × dias', e.salModo)}</div></fieldset>
      <div data-sub="proporcional">
        <fieldset><legend>Dias do proporcional</legend><div class="radio-col">${r('vf-saldias', 'calendario', 'Usar os dias do calendário de presenças', e.salDias)}${r('vf-saldias', 'manual', 'Digitar o número de dias', e.salDias)}</div></fieldset>
        <label class="fld" data-sub2="manual"><span>Número de dias *</span><input id="vf-saldiasn" value="${esc(e.salDiasManual)}" inputmode="decimal" data-fmt="q" placeholder="Ex.: 18" autocomplete="off"></label>
      </div>
    </div>
    <div class="mod-sec" data-sec="producao">
      <fieldset><legend>Tipo de produção</legend><div class="radio-col">${r('vf-prodmodo', 'unitario', 'Quantidade × valor unitário', e.prodModo)}${r('vf-prodmodo', 'empreitada', 'Empreitada fechada (valor total × % concluído)', e.prodModo)}</div></fieldset>
      <label class="fld"><span>Descrição do serviço (opcional)</span><input id="vf-proddesc" value="${esc(e.prodDesc)}" maxlength="80" placeholder="Ex.: Assentamento de porcelanato" autocomplete="off"></label>
      <div data-sub="unitario" class="row2">
        <label class="fld"><span>Quantidade</span><input id="vf-qtd" value="${esc(e.qtd)}" inputmode="decimal" data-fmt="q" placeholder="0" autocomplete="off"></label>
        <label class="fld"><span>Unidade</span><select id="vf-unid">${Object.entries(UNIDADES).map(([k, u]) => `<option value="${k}"${e.unidade === k ? ' selected' : ''}>${u[0]}</option>`).join('')}</select></label>
        <label class="fld"><span>Valor unitário (R$) *</span><input id="vf-vu" value="${esc(e.valorUnit)}" inputmode="decimal" data-fmt="brl" placeholder="0,00" autocomplete="off"></label>
      </div>
      <div data-sub="empreitada" class="row2">
        <label class="fld"><span>Valor total da empreitada (R$) *</span><input id="vf-emptot" value="${esc(e.empTotal)}" inputmode="decimal" data-fmt="brl" placeholder="0,00" autocomplete="off"></label>
        <label class="fld"><span>% concluído (medição do mês)</span><input id="vf-pct" value="${esc(e.empPct)}" inputmode="decimal" data-fmt="q" placeholder="0 a 100" autocomplete="off"></label>
      </div>
      <p class="small muted" style="margin-bottom:12px">Nesta modalidade, o registro de presenças é opcional.</p>
    </div>
    <fieldset><legend>Adicionais (hora extra, bônus)</legend>
      <div id="vf-adics"></div>
      <div class="btn-row"><button type="button" class="btn" data-add="Hora extra">${ic('plus')} Hora extra</button><button type="button" class="btn" data-add="Bônus">${ic('plus')} Bônus</button><button type="button" class="btn" data-add="">${ic('plus')} Outro</button></div>
    </fieldset>
    <label class="fld"><span>Observação do vínculo (opcional)</span><textarea id="vf-obs" rows="2" maxlength="300">${esc(e.obs)}</textarea></label>
    <div class="preview" id="vf-prev" aria-live="polite"></div>
    <p class="err-msg" id="vf-err" role="alert"></p>
  </form>`;
  const rodape = `${v ? `<button type="button" class="btn danger" data-del>${ic('trash')} Excluir</button><span class="sp"></span>` : ''}<button type="button" class="btn" data-fechar>Cancelar</button><button type="submit" form="f-vinc" class="btn pri">${ic('check')} Salvar vínculo</button>`;
  abrirModal({ titulo: v ? 'Editar vínculo' : 'Novo vínculo', corpo, rodape, tamanho: 'lg', kind: 'vinc', args: { id: args.id || '', obraId: args.obraId || '', comp: comp0 }, estado: e, fora: false, aoAbrir: m => {
    const q = s => $(s, m.el);
    const rad = n => { const x = m.el.querySelector(`input[name="${n}"]:checked`); return x ? x.value : ''; };
    const desenharAdics = () => {
      q('#vf-adics').innerHTML = e.adicionais.length ? e.adicionais.map((a, i) => `<div class="adic-row"><input data-a="desc" data-i="${i}" value="${esc(a.desc)}" placeholder="Descrição" aria-label="Descrição do adicional ${i + 1}" maxlength="80" autocomplete="off"><input data-a="qtd" data-i="${i}" value="${esc(a.qtd)}" inputmode="decimal" data-fmt="q" placeholder="Qtd" aria-label="Quantidade do adicional ${i + 1}" autocomplete="off"><input data-a="valor" data-i="${i}" value="${esc(a.valor)}" inputmode="decimal" data-fmt="brl" placeholder="Valor (R$)" aria-label="Valor unitário do adicional ${i + 1}" autocomplete="off"><button type="button" class="icon-btn" data-rm="${i}" aria-label="Remover adicional ${i + 1}">${ic('x')}</button></div>`).join('') : '<p class="small muted" style="margin-bottom:8px">Nenhum adicional. Hora extra: quantidade de horas × valor da hora.</p>';
    };
    const ler = () => {
      const ps = q('#vf-pessoa').value;
      if (ps !== '__nova') e.pessoaId = ps;
      Object.assign(e, { obraId: q('#vf-obra').value, comp: q('#vf-comp').value, inicio: q('#vf-inicio').value, funcao: q('#vf-funcao').value, modalidade: rad('vf-mod') || 'diaria',
        valorDiaria: q('#vf-diaria').value, salario: q('#vf-sal').value, salModo: rad('vf-salmodo') || 'cheio', salDias: rad('vf-saldias') || 'calendario', salDiasManual: q('#vf-saldiasn').value,
        prodModo: rad('vf-prodmodo') || 'unitario', prodDesc: q('#vf-proddesc').value, qtd: q('#vf-qtd').value, unidade: q('#vf-unid').value, valorUnit: q('#vf-vu').value, empTotal: q('#vf-emptot').value, empPct: q('#vf-pct').value, obs: q('#vf-obs').value });
      for (const inp of $$('#vf-adics input', m.el)) { const a = e.adicionais[+inp.dataset.i]; if (a) a[inp.dataset.a] = inp.value; }
      m.estado = e;
    };
    const mostrar = () => {
      for (const s of $$('[data-sec]', m.el)) s.hidden = s.dataset.sec !== e.modalidade;
      for (const s of $$('[data-sub]', m.el)) s.hidden = !(s.dataset.sub === e.salModo || s.dataset.sub === e.prodModo);
      for (const s of $$('[data-sub2]', m.el)) s.hidden = s.dataset.sub2 !== e.salDias;
      sincSeg(m.el);
    };
    const previa = () => {
      const atual = v ? S.vinculos[v.id] || v : null;
      const tmp = vincDeEstado(e, atual);
      const c = calcular({ ...tmp, id: tmp.id || '__previa' });
      q('#vf-prev').innerHTML = `<p class="small muted">Prévia do cálculo</p><p class="num">${esc(c.memorial)}</p>${c.adics.length ? `<p class="small">${c.adics.map(a => esc(linhaAdic(a))).join('<br>')}</p>` : ''}<p>Bruto + adicionais: <strong class="num">${brl(c.bruto + c.adic)}</strong>${atual ? ` · Saldo a pagar: <strong class="num">${brl(c.saldo)}</strong>` : ''}</p>`;
    };
    const f = q('#f-vinc');
    f.addEventListener('input', () => { ler(); previa(); });
    f.addEventListener('change', ev => {
      if (ev.target.id === 'vf-pessoa') {
        if (ev.target.value === '__nova') {
          ev.target.value = e.pessoaId || '';
          abrirPessoa('', null, novoIdP => {
            e.pessoaId = novoIdP;
            q('#vf-pessoa').innerHTML = optP();
            q('#vf-pessoa').value = novoIdP;
            const np = S.pessoas[novoIdP];
            if (np && !q('#vf-funcao').value.trim()) q('#vf-funcao').value = np.funcao || '';
            ler(); previa();
          });
          return;
        }
        const np = S.pessoas[ev.target.value];
        if (np && !q('#vf-funcao').value.trim()) q('#vf-funcao').value = np.funcao || '';
      }
      ler(); mostrar(); previa();
    });
    m.el.addEventListener('click', ev => {
      const add = ev.target.closest('[data-add]');
      if (add) {
        ler();
        e.adicionais.push({ desc: add.dataset.add, qtd: add.dataset.add === 'Bônus' ? '1' : '', valor: '' });
        desenharAdics(); previa();
        const rows = $$('#vf-adics .adic-row', m.el);
        const ult = rows[rows.length - 1];
        if (ult) ult.querySelector(add.dataset.add ? (add.dataset.add === 'Bônus' ? '[data-a=valor]' : '[data-a=qtd]') : '[data-a=desc]').focus();
        return;
      }
      const rm = ev.target.closest('[data-rm]');
      if (rm) { ler(); e.adicionais.splice(+rm.dataset.rm, 1); desenharAdics(); previa(); }
    });
    f.addEventListener('submit', async ev => {
      ev.preventDefault(); ler();
      const er = validarVinc(e);
      if (er.length) { const c = er.find(x => x[0]); return marcarErro(m, c ? c[0] : '', 'vf-err', er.map(x => x[1]).join(' ')); }
      marcarErro(m, '', 'vf-err', '');
      if (!podeEditar()) return;
      if (!v) {
        const dup = Object.values(S.vinculos).find(x => x.pessoaId === e.pessoaId && x.obraId === e.obraId && x.comp === e.comp && x.modalidade === e.modalidade);
        if (dup && !(await confirmar({ titulo: 'Vínculo parecido já existe', msg: `${esc(nomePessoa(e.pessoaId))} já tem um vínculo de ${MOD[e.modalidade]} em ${esc(nomeObra(e.obraId))} (${fmtComp(e.comp)}). Criar outro mesmo assim?`, ok: 'Criar outro' }))) return;
      }
      const atual = v ? S.vinculos[v.id] : null;
      if (v && !atual) { fecharModal(m); toast('Este vínculo foi excluído em outro aparelho.'); renderManter(); return; }
      const novo = vincDeEstado(e, atual);
      novo.id = v ? v.id : novoId('v');
      gravarItem('vinculos', novo);
      fecharModal(m);
      if (!v) UI.abertos[novo.id] = { pres: novo.modalidade === 'diaria' || (novo.modalidade === 'salario' && novo.salModo === 'proporcional' && novo.salDias !== 'manual') };
      if (novo.comp !== UI.comp) { UI.comp = novo.comp; UI.chamada = ''; toast(`Vínculo salvo em ${fmtComp(novo.comp)}.`); }
      else toast(v ? 'Vínculo atualizado.' : 'Vínculo criado.');
      if (UI.tab !== 'obra' || UI.obraId !== novo.obraId) ir('obra', novo.obraId); else renderManter();
    });
    const del = m.el.querySelector('[data-del]');
    if (del) del.addEventListener('click', async () => {
      const c = calc(v);
      const ok = await confirmar({ titulo: 'Excluir vínculo', msg: `Excluir o vínculo de <strong>${esc(nomePessoa(v.pessoaId))}</strong> em ${esc(nomeObra(v.obraId))} (${fmtComp(v.comp)})? ${c.pres.length} ${plural(c.pres.length, 'data', 'datas')} e ${c.lancs.length} ${plural(c.lancs.length, 'lançamento', 'lançamentos')} também serão apagados.`, ok: 'Excluir vínculo', perigo: true });
      if (!ok || !podeEditar()) return;
      apagarItem('vinculos', v.id);
      fecharModal(m); toast('Vínculo excluído.'); renderManter();
    });
    desenharAdics(); mostrar(); previa();
  } });
}

/* ---------------- Lançamento: vale, desconto ou pagamento ---------------- */
function abrirLanc(args, est) {
  const v = S.vinculos[args.vid];
  if (!v) return;
  const l = args.lid ? (v.lancamentos || []).find(x => x.id === args.lid) : null;
  if (args.lid && !l) return;
  const tipo0 = TIPO_L[args.tipo] ? args.tipo : 'vale';
  const e = est || (l ? { tipo: l.tipo, data: l.data, valor: brlNum(l.valor), forma: l.forma || '', obs: l.obs || '' } : { tipo: tipo0, data: hoje(), valor: '', forma: tipo0 === 'desconto' ? '' : 'PIX', obs: '' });
  const formas = !e.forma || FORMAS.includes(e.forma) ? FORMAS : [...FORMAS, e.forma];
  const corpo = `<form id="f-lanc" novalidate>
    <p class="muted small" style="margin-bottom:12px">${esc(nomePessoa(v.pessoaId))} · ${esc(nomeObra(v.obraId))} · ${fmtComp(v.comp)} · ${MOD[v.modalidade]}</p>
    <fieldset><legend>Tipo</legend>${segRadios('lf-tipo', Object.entries(TIPO_L), e.tipo)}</fieldset>
    <div class="row2"><label class="fld"><span>Data *</span><input type="date" id="lf-data" value="${esc(e.data)}" required></label>
    <label class="fld"><span>Valor (R$) *</span><input id="lf-valor" value="${esc(e.valor)}" inputmode="decimal" data-fmt="brl" placeholder="0,00" autocomplete="off" required></label></div>
    <label class="fld"><span>Forma de pagamento</span><select id="lf-forma"><option value="">—</option>${formas.map(x => `<option value="${esc(x)}"${x === e.forma ? ' selected' : ''}>${esc(x)}</option>`).join('')}</select></label>
    <label class="fld"><span>Observação</span><input id="lf-obs" value="${esc(e.obs)}" maxlength="200" autocomplete="off"></label>
    ${!l ? `<p class="small muted">Saldo atual deste vínculo: <strong class="num">${brl(calc(v).saldo)}</strong></p>` : ''}
    <p class="err-msg" id="lf-err" role="alert"></p>
  </form>`;
  const rodape = `${l ? `<button type="button" class="btn danger" data-del>${ic('trash')} Excluir</button><span class="sp"></span>` : ''}<button type="button" class="btn" data-fechar>Cancelar</button><button type="submit" form="f-lanc" class="btn pri">${ic('check')} Salvar</button>`;
  abrirModal({ titulo: l ? 'Editar lançamento' : 'Novo lançamento', corpo, rodape, kind: 'lanc', args: { vid: args.vid, lid: args.lid || '', tipo: tipo0 }, estado: e, fora: false, aoAbrir: m => {
    const q = s => $(s, m.el);
    const ler = () => {
      const t = m.el.querySelector('input[name="lf-tipo"]:checked');
      Object.assign(e, { tipo: t ? t.value : 'vale', data: q('#lf-data').value, valor: q('#lf-valor').value, forma: q('#lf-forma').value, obs: q('#lf-obs').value });
      m.estado = e; sincSeg(m.el);
    };
    const f = q('#f-lanc');
    f.addEventListener('input', ler); f.addEventListener('change', ler);
    f.addEventListener('submit', ev => {
      ev.preventDefault(); ler();
      if (!ehData(e.data)) return marcarErro(m, 'lf-data', 'lf-err', 'Informe a data.');
      const val = parseNum(e.valor);
      if (!Number.isFinite(val) || val <= 0) return marcarErro(m, 'lf-valor', 'lf-err', 'Informe um valor maior que zero (ex.: 150,00).');
      if (!podeEditar()) return;
      const atual = S.vinculos[v.id];
      if (!atual) { fecharModal(m); toast('Este vínculo foi excluído.'); return; }
      const por = l ? (l.por || '') : quemSou();
      const nl = { id: l ? l.id : novoId('l'), data: e.data, tipo: e.tipo, valor: r2(val), forma: e.forma, obs: e.obs.trim(), ...(por ? { por } : {}) };
      const lancs = (atual.lancamentos || []).filter(x => x.id !== nl.id);
      lancs.push(nl);
      gravarItem('vinculos', { ...atual, lancamentos: lancs });
      UI.abertos[v.id] = { ...(UI.abertos[v.id] || {}), lanc: true };
      fecharModal(m);
      toast(`${TIPO_L[nl.tipo]} de ${brl(nl.valor)} ${l ? 'atualizado' : 'registrado'}.`);
      renderManter();
    });
    const del = m.el.querySelector('[data-del]');
    if (del) del.addEventListener('click', () => { fecharModal(m); excluirLanc(v.id, l.id); });
  } });
}
async function excluirLanc(vid, lid) {
  const v = S.vinculos[vid];
  const l = v && (v.lancamentos || []).find(x => x.id === lid);
  if (!l) return;
  const ok = await confirmar({ titulo: 'Excluir lançamento', msg: `Excluir ${esc(TIPO_L[l.tipo].toLowerCase())} de <strong>${brl(l.valor)}</strong> em ${fmtData(l.data)} (${esc(nomePessoa(v.pessoaId))})?`, ok: 'Excluir', perigo: true });
  if (!ok || !podeEditar()) return;
  const atual = S.vinculos[vid];
  if (!atual) return;
  gravarItem('vinculos', { ...atual, lancamentos: (atual.lancamentos || []).filter(x => x.id !== lid) });
  toast('Lançamento excluído.');
  renderManter();
}

/* ---------------- Recibo de pagamento (WhatsApp) ---------------- */
function linkWhatsApp(tel, texto) {
  let d = String(tel || '').replace(/\D/g, '');
  if (d.length >= 12 && d.startsWith('55')) d = d.slice(2);
  d = d.replace(/^0+/, '');
  return (d.length >= 10 && d.length <= 11 ? `https://wa.me/55${d}` : 'https://wa.me/') + '?text=' + encodeURIComponent(texto);
}
function gerarRecibo(v, o) {
  const c = calc(v);
  const ob = S.obras[v.obraId] || {};
  const p = S.pessoas[v.pessoaId] || {};
  const cfg = S.config;
  const L = [];
  L.push(`*${(o.empresa || APP).trim().toUpperCase()} — RECIBO DE PAGAMENTO*`);
  const contato = [cfg.documento && `CNPJ/CPF ${cfg.documento}`, cfg.telefone && `Tel. ${cfg.telefone}`].filter(Boolean).join(' · ');
  if (contato) L.push(`_${contato}_`);
  L.push(o.tipo === 'quitacao' ? '_Comprovante de quitação_' : '_Conferência / A pagar_');
  L.push('');
  L.push(`*Obra:* ${ob.nome || nomeObra(v.obraId)}${ob.cliente ? ` (${ob.cliente})` : ''}`);
  L.push(`*Pessoa:* ${p.nome || nomePessoa(v.pessoaId)}`);
  L.push(`*Função:* ${v.funcao || p.funcao || '—'}`);
  L.push(`*Período:* ${fmtComp(v.comp)}${v.inicio ? ` (início em ${fmtData(v.inicio)})` : ''}`);
  L.push(`*Modalidade:* ${MOD[v.modalidade]}`);
  const datas = c.pres.filter(x => x.p > 0 || (o.faltas && x.p === 0));
  if (datas.length) {
    L.push('');
    L.push(`*Datas trabalhadas — ${numBR(c.dias)} ${plural(c.dias, 'dia', 'dias')}${o.faltas && c.faltas ? ` (+ ${c.faltas} ${plural(c.faltas, 'falta', 'faltas')})` : ''}:*`);
    for (const x of datas) L.push(`- ${fmtDM(x.data)} (${DOW_C[dow(x.data)]}) — ${TURNO[String(x.p)]}${o.obs && x.obs ? ` _(${x.obs})_` : ''}`);
  }
  L.push('');
  L.push('*Memorial de cálculo:*');
  L.push(c.memorial);
  for (const a of c.adics) L.push(linhaAdic(a));
  if (c.lancs.length) {
    L.push('');
    L.push('*Vales, descontos e pagamentos:*');
    for (const l of c.lancs) L.push(`- ${fmtData(l.data)} — ${TIPO_L[l.tipo]}: ${brl(l.valor)}${l.forma ? ` (${l.forma})` : ''}${o.obs && l.obs ? ` _${l.obs}_` : ''}`);
  }
  L.push('');
  L.push('*Resumo:*');
  L.push(`Valor bruto: ${brl(c.bruto)}`);
  if (c.adic) L.push(`Adicionais: + ${brl(c.adic)}`);
  if (c.vales) L.push(`Vales/Adiantamentos: − ${brl(c.vales)}`);
  if (c.desc) L.push(`Descontos: − ${brl(c.desc)}`);
  if (c.pago) L.push(`Já pago: − ${brl(c.pago)}`);
  if (o.tipo === 'quitacao') {
    L.push(`Total recebido: ${brl(c.vales + c.pago)}`);
    L.push(c.saldo > 0 ? `*SALDO PENDENTE: ${brl(c.saldo)}*` : c.saldo < 0 ? `*QUITADO — pago a mais: ${brl(-c.saldo)}*` : `*SALDO FINAL: ${brl(0)} — QUITADO*`);
  } else {
    L.push(c.saldo >= 0 ? `*SALDO A PAGAR: ${brl(c.saldo)}*` : `*PAGO A MAIS: ${brl(-c.saldo)}*`);
  }
  L.push('');
  L.push(p.pixChave ? `*Chave PIX${p.pixTipo ? ` (${p.pixTipo})` : ''}:* ${p.pixChave}` : '*Chave PIX:* [PIX não cadastrado]');
  if (o.final && o.final.trim()) { L.push(''); L.push(o.final.trim()); }
  L.push('');
  L.push(`_Emitido em ${fmtData(hoje())}_`);
  return L.join('\n');
}
function abrirRecibo(args, est) {
  const v0 = S.vinculos[args.vid];
  if (!v0) return;
  const p = S.pessoas[v0.pessoaId] || {};
  const cfg = S.config;
  const c0 = calc(v0);
  const e = est || { tipo: c0.saldo <= 0 && c0.status !== 'sem' ? 'quitacao' : 'conferencia', faltas: cfg.reciboFaltas !== false, obs: cfg.reciboObs !== false, empresa: cfg.empresa || APP, final: '', editado: '' };
  if (!est) e.final = e.tipo === 'quitacao' ? cfg.finalQuitacao : cfg.finalConferencia;
  const corpo = `<div class="rc-grid">
    <div>
      <div class="seg" role="group" aria-label="Tipo de recibo" style="margin-bottom:10px"><button type="button" data-rt="conferencia">Conferência / A pagar</button><button type="button" data-rt="quitacao">Comprovante de quitação</button></div>
      <div style="margin-bottom:6px"><label class="chk"><input type="checkbox" id="rc-faltas"> Incluir faltas</label><label class="chk"><input type="checkbox" id="rc-obs"> Incluir observações diárias</label></div>
      <div id="rc-aviso" style="display:grid;gap:8px;margin-bottom:8px"></div>
      <details class="rc-mais"${est && (est.empresa !== (cfg.empresa || APP)) ? ' open' : ''}><summary>Empresa/pagador e texto final</summary>
        <label class="fld"><span>Empresa / pagador</span><input id="rc-empresa" maxlength="80" autocomplete="off"></label>
        <label class="fld"><span>Texto final</span><textarea id="rc-final" rows="3" maxlength="400"></textarea></label>
      </details>
    </div>
    <div>
      <label class="fld"><span>Prévia do recibo (dá para ajustar antes de copiar)</span><textarea id="rc-texto" class="rc-texto" rows="18" spellcheck="false"></textarea></label>
      <p class="small muted" id="rc-info"></p>
    </div>
  </div>`;
  const rodape = `<button type="button" class="btn acc big" data-rc="copiar">${ic('copy')} Copiar recibo</button><button type="button" class="btn" data-rc="pix">${ic('copy')} Copiar só a chave PIX</button><a class="btn pri" id="rc-wa" href="https://wa.me/" target="_blank" rel="noopener noreferrer">${ic('chat')} Abrir no WhatsApp</a>`;
  abrirModal({ titulo: `Recibo — ${p.nome || nomePessoa(v0.pessoaId)}`, corpo, rodape, tamanho: 'lg', kind: 'recibo', args: { vid: args.vid }, estado: e, aoAbrir: m => {
    const q = s => $(s, m.el);
    const vinc = () => S.vinculos[args.vid] || v0;
    const info = () => {
      const t = q('#rc-texto').value;
      const url = linkWhatsApp(p.telefone, t);
      q('#rc-wa').href = url;
      const temTel = String(p.telefone || '').replace(/\D/g, '').replace(/^0+/, '').length >= 10;
      const partes = [`${t.length} caracteres.`];
      if (!temTel) partes.push('Pessoa sem telefone válido: o WhatsApp vai pedir para escolher o contato.');
      if (url.length > 1900) partes.push('Recibo longo: se o WhatsApp cortar o texto, use “Copiar recibo” e cole na conversa.');
      if (e.editado) partes.push('Você editou a prévia; mudar as opções ao lado gera o texto de novo.');
      q('#rc-info').textContent = partes.join(' ');
    };
    const atualizar = () => {
      m.estado = e;
      for (const b of $$('[data-rt]', m.el)) b.setAttribute('aria-pressed', String(b.dataset.rt === e.tipo));
      q('#rc-faltas').checked = !!e.faltas; q('#rc-obs').checked = !!e.obs;
      if (q('#rc-empresa').value !== e.empresa) q('#rc-empresa').value = e.empresa;
      if (q('#rc-final').value !== e.final) q('#rc-final').value = e.final;
      const v = vinc();
      const c = calc(v);
      const texto = e.editado || gerarRecibo(v, e);
      if (q('#rc-texto').value !== texto) q('#rc-texto').value = texto;
      const av = [];
      if (e.tipo === 'quitacao' && c.saldo > 0) av.push(`<div class="note small"><strong>Ainda há saldo de ${brl(c.saldo)}.</strong> Registre o pagamento antes de enviar o comprovante de quitação.<div class="btn-row" style="margin-top:8px"><button type="button" class="btn" data-rc="pagar">${ic('check')} Registrar pagamento de ${brl(c.saldo)} hoje (PIX)</button></div></div>`);
      if (!p.pixChave) av.push('<div class="note small">Esta pessoa não tem chave PIX cadastrada: o recibo mostra “[PIX não cadastrado]”. Cadastre em Cadastros › Pessoas.</div>');
      q('#rc-aviso').innerHTML = av.join('');
      info();
    };
    m.el.addEventListener('click', ev => {
      const rt = ev.target.closest('[data-rt]');
      if (rt) {
        const ant = e.tipo;
        e.tipo = rt.dataset.rt;
        const padraoAnt = ant === 'quitacao' ? cfg.finalQuitacao : cfg.finalConferencia;
        if (!e.final.trim() || e.final === padraoAnt) e.final = e.tipo === 'quitacao' ? S.config.finalQuitacao : S.config.finalConferencia;
        e.editado = ''; atualizar(); return;
      }
      const b = ev.target.closest('[data-rc]');
      if (!b) return;
      if (b.dataset.rc === 'copiar') copiar(q('#rc-texto').value, 'Recibo');
      else if (b.dataset.rc === 'pix') { if (p.pixChave) copiar(p.pixChave, 'Chave PIX'); else toast('PIX não cadastrado para esta pessoa.'); }
      else if (b.dataset.rc === 'pagar') {
        const v = S.vinculos[args.vid];
        if (!v || !podeEditar()) return;
        const c = calc(v);
        if (c.saldo <= 0) { atualizar(); return; }
        gravarItem('vinculos', { ...v, lancamentos: [...(v.lancamentos || []), { id: novoId('l'), data: hoje(), tipo: 'pagamento', valor: c.saldo, forma: 'PIX', obs: 'Quitação do saldo', por: quemSou() }] });
        e.editado = ''; atualizar(); agendarRender();
        toast(`Pagamento de ${brl(c.saldo)} registrado.`);
      }
    });
    q('#rc-faltas').addEventListener('change', ev => { e.faltas = ev.target.checked; e.editado = ''; atualizar(); });
    q('#rc-obs').addEventListener('change', ev => { e.obs = ev.target.checked; e.editado = ''; atualizar(); });
    q('#rc-empresa').addEventListener('input', ev => { e.empresa = ev.target.value; e.editado = ''; atualizar(); });
    q('#rc-final').addEventListener('input', ev => { e.final = ev.target.value; e.editado = ''; atualizar(); });
    q('#rc-texto').addEventListener('input', ev => { e.editado = ev.target.value; m.estado = e; info(); });
    atualizar();
  } });
}

/* ---------------- Planilha de uma obra ---------------- */
function abrirPlanilhaObra(args, est) {
  const o = S.obras[args.id];
  if (!o) return;
  const e = est || { escopo: 'comp' };
  if (XL.estado === 'parado') carregarXLSX();
  abrirModal({ titulo: `Planilha — ${o.nome}`, kind: 'planilha-obra', args: { id: o.id }, estado: e, corpo: '<div id="po-b"></div>', aoAbrir: m => {
    const desenhar = () => {
      const xl = XL.estado;
      $('#po-b', m.el).innerHTML = `
        <fieldset><legend>Período</legend><div class="radio-col"><label><input type="radio" name="po-esc" value="comp"${e.escopo === 'comp' ? ' checked' : ''}> Competência atual (${fmtComp(UI.comp)})</label><label><input type="radio" name="po-esc" value="todo"${e.escopo === 'todo' ? ' checked' : ''}> Todo o período</label></div></fieldset>
        <div class="dl-grid">
          <div class="dl-box"><h3>Excel (.xlsx)</h3>${xl === 'falhou' ? '<p class="small">O gerador de Excel não carregou neste ambiente. Use os CSVs ao lado.</p>' : `<button type="button" class="btn acc big" data-po="xlsx"${xl === 'ok' ? '' : ' disabled'}>${ic('sheet')} ${xl === 'ok' ? 'Baixar Excel da obra' : 'Preparando o Excel…'}</button><p class="small muted" style="overflow-wrap:anywhere">herbas-diarias-obra-${esc(slug(o.nome))}-${hoje()}.xlsx</p>`}</div>
          <div class="dl-box${xl === 'falhou' ? ' destaque' : ''}"><h3>CSV (Excel em português)</h3><button type="button" class="btn" data-po="resumo">${ic('dl')} Resumo/Fechamento (.csv)</button><button type="button" class="btn" data-po="presencas">${ic('dl')} Presenças (.csv)</button><button type="button" class="btn" data-po="lancamentos">${ic('dl')} Lançamentos (.csv)</button></div>
        </div>${dicaDownload()}`;
    };
    m.atualizar = desenhar;
    desenhar();
    m.el.addEventListener('change', ev => { if (ev.target.name === 'po-esc') { e.escopo = ev.target.value; m.estado = e; } });
    m.el.addEventListener('click', ev => {
      const b = ev.target.closest('[data-po]');
      if (!b || b.disabled) return;
      const src = { escopo: e.escopo, obra: o.id };
      if (b.dataset.po === 'xlsx') baixarXLSX(src); else baixarCSV(b.dataset.po, src);
    });
  } });
}

/* ---------------- Backup: colar, escolher modo e gravar ---------------- */
function abrirColar(est) {
  abrirModal({ titulo: 'Colar JSON para restaurar', kind: 'colar', args: {}, estado: est || { texto: '' }, fora: false,
    corpo: `<p class="small" style="margin-bottom:8px">Cole aqui o conteúdo do backup (o texto copiado com “Copiar JSON”).</p><textarea class="copy-ta" id="cj-ta" spellcheck="false" aria-label="JSON do backup">${esc((est && est.texto) || '')}</textarea><p class="err-msg" id="cj-err" role="alert"></p>`,
    rodape: `<button type="button" class="btn" data-fechar>Cancelar</button><button type="button" class="btn pri" data-ok>${ic('up')} Restaurar</button>`,
    aoAbrir: m => {
      const ta = $('#cj-ta', m.el);
      ta.addEventListener('input', () => { m.estado = { texto: ta.value.length < 200000 ? ta.value : '' }; });
      m.el.querySelector('[data-ok]').addEventListener('click', () => {
        const t = ta.value.trim();
        if (!t) { $('#cj-err', m.el).textContent = 'Cole o conteúdo do backup.'; return; }
        let d;
        try { d = normalizarBackup(JSON.parse(t.replace(/^\uFEFF/, ''))); }
        catch (er) { $('#cj-err', m.el).textContent = 'Não consegui ler esse JSON: ' + er.message; return; }
        fecharModal(m);
        abrirEscolhaImport(d);
      });
    } });
}
function prepararImportacao(texto) {
  let d;
  try { d = normalizarBackup(JSON.parse(String(texto).replace(/^\uFEFF/, ''))); }
  catch (er) {
    abrirModal({ titulo: 'Backup inválido', corpo: `<p>Não consegui ler o arquivo: ${esc(er.message)}</p><p class="small muted" style="margin-top:8px">Use um arquivo exportado pelo Herbas diárias (herbas-diarias-backup-AAAA-MM-DD.json).</p>`, rodape: '<button type="button" class="btn pri" data-fechar>Entendi</button>' });
    return;
  }
  abrirEscolhaImport(d);
}
function abrirEscolhaImport(d) {
  const res = `${d.obras.length} ${plural(d.obras.length, 'obra', 'obras')}, ${d.pessoas.length} ${plural(d.pessoas.length, 'pessoa', 'pessoas')} e ${d.vinculos.length} ${plural(d.vinculos.length, 'vínculo', 'vínculos')}`;
  const quando = /^\d{4}-\d{2}-\d{2}/.test(d.exportadoEm) ? fmtData(d.exportadoEm.slice(0, 10)) + d.exportadoEm.slice(10) : d.exportadoEm;
  abrirModal({ titulo: 'Restaurar backup',
    corpo: `<p>O backup${quando ? ` de <strong>${esc(quando)}</strong>` : ''} tem ${res}.</p><p class="small muted" style="margin-top:8px"><strong>Substituir</strong> apaga os dados atuais e deixa só os do backup. <strong>Mesclar</strong> junta o backup aos dados atuais (itens iguais são atualizados).</p>`,
    rodape: `<button type="button" class="btn" data-fechar>Cancelar</button><button type="button" class="btn" data-mesclar>Mesclar com os atuais</button><button type="button" class="btn danger" data-subst>Substituir tudo</button>`,
    aoAbrir: m => {
      m.el.querySelector('[data-mesclar]').addEventListener('click', () => { fecharModal(m); executarImportacao(d, false); });
      m.el.querySelector('[data-subst]').addEventListener('click', async () => {
        fecharModal(m);
        if (temDados() && !(await confirmar({ titulo: 'Substituir todos os dados?', msg: 'Os dados atuais serão apagados e trocados pelos do backup.', ok: 'Substituir', perigo: true }))) return;
        executarImportacao(d, true);
      });
    } });
}
async function executarLote(ops, titulo, msgOk) {
  let m = null;
  if (ops.length > 3) {
    m = abrirModal({ titulo, fora: false, corpo: `<p id="lt-txt">Gravando 0 de ${ops.length}…</p><div class="prog"><i id="lt-bar"></i></div><p class="small muted" style="margin-top:10px">Pode continuar usando o app; a gravação segue em segundo plano.</p>` });
  }
  const r = await gravarLote(ops, (i, n) => {
    if (!m || !document.contains(m.el)) return;
    $('#lt-txt', m.el).textContent = `Gravando ${i} de ${n}…`;
    $('#lt-bar', m.el).style.width = (i / n * 100).toFixed(1) + '%';
  });
  if (m) fecharModal(m);
  if (r.falhas) toast(`${r.falhas} ${plural(r.falhas, 'item não foi gravado', 'itens não foram gravados')}. Faça um backup.`);
  else if (r.pendente) toast(`${msgOk} ${Store.online ? 'Terminando de enviar para a nuvem…' : 'Fica salvo no aparelho e vai para a nuvem quando houver internet.'}`);
  else toast(msgOk);
  renderManter();
  return r;
}
async function executarImportacao(d, substituir) {
  if (!exigirAdmin()) return;
  const antes = { obras: Object.keys(S.obras), pessoas: Object.keys(S.pessoas), vinculos: Object.keys(S.vinculos) };
  aplicarDados(d, substituir);
  const ops = [];
  if (d.config) ops.push({ col: 'config', id: 'config' });
  for (const [col, arr] of [['obras', d.obras], ['pessoas', d.pessoas], ['vinculos', d.vinculos]]) for (const x of arr) ops.push({ col, id: x.id });
  if (substituir) for (const col of ['obras', 'pessoas', 'vinculos']) for (const id of antes[col]) if (!S[col][id]) ops.push({ col, id });
  UI.abertos = {};
  if (UI.tab === 'obra' && !S.obras[UI.obraId]) ir('obras'); else render();
  await executarLote(ops, 'Restaurando backup', 'Backup restaurado.');
}
async function carregarExemplo() {
  if (!exigirAdmin()) return;
  const d = gerarExemplo();
  aplicarDados(d, false);
  const ops = [...d.obras.map(o => ({ col: 'obras', id: o.id })), ...d.pessoas.map(p => ({ col: 'pessoas', id: p.id })), ...d.vinculos.map(v => ({ col: 'vinculos', id: v.id }))];
  UI.comp = compHoje(); UI.chamada = ''; UI.fechados.exemplo = false;
  if (UI.tab !== 'obras') ir('obras'); else render();
  await executarLote(ops, 'Carregando exemplo', 'Exemplo carregado: Residencial Alpha e Reforma Comercial Centro.');
}
async function removerExemplo() {
  if (!exigirAdmin()) return;
  const ok = await confirmar({ titulo: 'Remover dados de exemplo', msg: 'Remover as obras, pessoas e vínculos de exemplo? Vínculos criados dentro das obras de exemplo também saem. Seus outros dados ficam.', ok: 'Remover exemplos', perigo: true });
  if (!ok || !exigirAdmin()) return;
  const ops = [];
  const obrasEx = new Set(Object.values(S.obras).filter(o => o.exemplo).map(o => o.id));
  for (const v of Object.values(S.vinculos)) if (v.exemplo || obrasEx.has(v.obraId)) { delete S.vinculos[v.id]; ops.push({ col: 'vinculos', id: v.id }); }
  for (const id of obrasEx) { delete S.obras[id]; ops.push({ col: 'obras', id }); }
  const usadas = new Set(Object.values(S.vinculos).map(v => v.pessoaId));
  for (const p of Object.values(S.pessoas)) if (p.exemplo && !usadas.has(p.id)) { delete S.pessoas[p.id]; ops.push({ col: 'pessoas', id: p.id }); }
  mudou();
  if (UI.tab === 'obra' && !S.obras[UI.obraId]) ir('obras'); else render();
  await executarLote(ops, 'Removendo exemplos', 'Dados de exemplo removidos.');
}
async function apagarTudo() {
  if (!exigirAdmin()) return;
  const ok = await confirmar({ titulo: 'Apagar todos os dados', msg: 'Isso apaga <strong>todas</strong> as obras, pessoas, vínculos, presenças e lançamentos <strong>de toda a equipe</strong>, e volta os dados da empresa ao padrão. Não dá para desfazer. Exporte um backup antes.', ok: 'Apagar tudo', perigo: true,
    extra: `<div class="btn-row" style="margin-top:12px"><button type="button" class="btn" data-act="bk-exportar">${ic('dl')} Exportar backup antes</button></div>` });
  if (!ok || !exigirAdmin()) return;
  const ops = [];
  for (const col of ['obras', 'pessoas', 'vinculos']) for (const id of Object.keys(S[col])) ops.push({ col, id });
  S.obras = {}; S.pessoas = {}; S.vinculos = {}; S.config = { ...CFG_PADRAO };
  mudou();
  ops.push({ col: 'config', id: 'config' });
  UI.abertos = {};
  ir('obras');
  await executarLote(ops, 'Apagando dados', 'Todos os dados foram apagados.');
}
async function repetirVincs(obraId) {
  if (!podeEditar()) return;
  const ant = addMes(UI.comp, -1);
  const vs = vincsDaComp(ant).filter(v => v.obraId === obraId);
  if (!vs.length) return;
  for (const v of vs) {
    const n = { ...clone(v), id: novoId('v'), comp: UI.comp, presencas: {}, lancamentos: [], adicionais: [], salDiasManual: '' };
    if (n.modalidade === 'producao') { if (n.prodModo === 'empreitada') n.empPct = ''; else n.qtd = ''; }
    delete n.exemplo;
    gravarItem('vinculos', n);
  }
  toast(`${vs.length} ${plural(vs.length, 'vínculo repetido', 'vínculos repetidos')} em ${fmtComp(UI.comp)}.`);
  renderManter();
}

/* ============================================================
   Planilhas: as mesmas tabelas alimentam o Excel (.xlsx) e os CSVs
   tipos: s = texto · id = texto que não pode virar número · brl = moeda · n = número · data = AAAA-MM-DD
   ============================================================ */
const MIME = { xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', csv: 'text/csv;charset=utf-8', json: 'application/json' };
const nomeArq = (base, ext) => `herbas-diarias-${base}-${hoje()}.${ext}`;
const cmpComp = (a, b) => (a < b ? -1 : a > b ? 1 : 0);
function vincsEscopo(src) {
  let vs = Object.values(S.vinculos);
  if (src.escopo !== 'todo') vs = vs.filter(v => v.comp === UI.comp);
  if (src.obra) vs = vs.filter(v => v.obraId === src.obra);
  return vs;
}
const ordVinc = (a, b) => cmpTxt(nomeObra(a.obraId), nomeObra(b.obraId)) || cmpComp(a.comp, b.comp) || cmpTxt(nomePessoa(a.pessoaId), nomePessoa(b.pessoaId)) || cmpTxt(a.modalidade, b.modalidade);
function tabResumo(src) {
  const vs = vincsEscopo(src);
  const grupos = new Map();
  const grupo = (obraId, comp) => {
    const k = obraId + '|' + comp;
    if (!grupos.has(k)) grupos.set(k, { o: S.obras[obraId] || { nome: nomeObra(obraId) }, comp, vs: [] });
    return grupos.get(k);
  };
  if (src.escopo !== 'todo') {
    const obras = src.obra ? [S.obras[src.obra]].filter(Boolean) : obrasOrdenadas().filter(o => o.status !== 'concluida' || vs.some(v => v.obraId === o.id));
    for (const o of obras) grupo(o.id, UI.comp);
  }
  for (const v of vs) grupo(v.obraId, v.comp).vs.push(v);
  const linhas = Array.from(grupos.values()).sort((a, b) => cmpTxt(a.o.nome, b.o.nome) || cmpComp(a.comp, b.comp)).map(g => {
    const t = somar(g.vs);
    return [g.o.nome, g.o.cliente || '', STATUS_OBRA[g.o.status] || '', fmtComp(g.comp), t.diaria, t.salario, t.producao, t.bruto, t.adic, t.vales, t.desc, t.pago, t.saldo];
  });
  return { nome: 'Resumo por Obra', linhas, total: true,
    cab: ['Obra', 'Cliente', 'Status', 'Competência', 'Total Diária', 'Total Salário', 'Total Produção', 'Total Bruto', 'Total Adicionais', 'Total Vales', 'Total Descontos', 'Total Já Pago', 'Saldo a Pagar'],
    tipos: ['s', 's', 's', 's', 'brl', 'brl', 'brl', 'brl', 'brl', 'brl', 'brl', 'brl', 'brl'],
    larg: [28, 28, 14, 13, 14, 14, 15, 14, 16, 13, 15, 14, 15] };
}
function tabFechamento(src) {
  const linhas = vincsEscopo(src).sort(ordVinc).map(v => {
    const c = calc(v), p = S.pessoas[v.pessoaId] || {};
    const memorial = c.memorial + (c.adics.length ? ' | ' + c.adics.map(linhaAdic).join(' | ') : '');
    return [nomeObra(v.obraId), p.nome || nomePessoa(v.pessoaId), v.funcao || p.funcao || '', MOD[v.modalidade], fmtComp(v.comp), v.inicio || '', c.diasTrab, c.datas, memorial, c.bruto, c.adic, c.vales, c.desc, c.pago, c.saldo, STATUS_V[c.status], p.pixTipo || '', p.pixChave || '', p.telefone || ''];
  });
  return { nome: 'Fechamento', linhas, total: true,
    cab: ['Obra', 'Pessoa', 'Função', 'Modalidade', 'Competência', 'Data Início', 'Dias Trabalhados', 'Datas Resumidas', 'Memorial de Cálculo', 'Valor Bruto', 'Adicionais', 'Vales', 'Descontos', 'Já Pago', 'Saldo a Pagar', 'Status', 'Tipo PIX', 'Chave PIX', 'Telefone'],
    tipos: ['s', 's', 's', 's', 's', 'data', 'n', 's', 's', 'brl', 'brl', 'brl', 'brl', 'brl', 'brl', 's', 's', 'id', 'id'],
    larg: [26, 28, 20, 12, 13, 12, 10, 34, 52, 13, 12, 12, 12, 12, 14, 14, 11, 32, 18] };
}
function tabPresencas(src) {
  const linhas = [];
  for (const v of vincsEscopo(src).sort(ordVinc)) {
    const p = S.pessoas[v.pessoaId] || {};
    for (const x of presencasOrdenadas(v)) linhas.push([nomeObra(v.obraId), p.nome || nomePessoa(v.pessoaId), v.funcao || p.funcao || '', fmtComp(v.comp), x.data, TURNO[String(x.p)], x.p, x.obs]);
  }
  return { nome: 'Presenças', linhas, total: false,
    cab: ['Obra', 'Pessoa', 'Função', 'Competência', 'Data', 'Turno', 'Peso', 'Observação'],
    tipos: ['s', 's', 's', 's', 'data', 's', 'n', 's'],
    larg: [26, 28, 20, 13, 12, 14, 7, 42] };
}
function tabLancamentos(src) {
  const linhas = [];
  for (const v of vincsEscopo(src)) for (const l of v.lancamentos || []) {
    if (TIPO_L[l.tipo]) linhas.push([l.data, nomeObra(v.obraId), nomePessoa(v.pessoaId), MOD[v.modalidade], TIPO_L[l.tipo], num(l.valor), l.forma || '', l.obs || '', l.por || '']);
  }
  linhas.sort((a, b) => cmpComp(a[0], b[0]) || cmpTxt(a[1], b[1]) || cmpTxt(a[2], b[2]));
  return { nome: 'Lançamentos', linhas, total: false,
    cab: ['Data', 'Obra', 'Pessoa', 'Modalidade', 'Tipo', 'Valor', 'Forma de Pagamento', 'Observação', 'Lançado por'],
    tipos: ['data', 's', 's', 's', 's', 'brl', 's', 's', 's'],
    larg: [12, 26, 28, 12, 19, 13, 19, 42, 18] };
}

/* ---------------- CSV PT-BR (BOM, ponto e vírgula, CRLF, vírgula decimal) ---------------- */
function csvCampo(v, tipo) {
  if (v === null || v === undefined || v === '') return '';
  let s;
  if (tipo === 'brl') { const n = r2(v); s = (Math.abs(n) < 0.005 ? 0 : n).toFixed(2).replace('.', ','); }
  else if (tipo === 'n') s = numBR(v, 3, false);
  else if (tipo === 'data') s = fmtData(v);
  else {
    s = String(v).replace(/\u00a0/g, ' ');
    if (tipo === 'id' && /^\+?\d{6,}$/.test(s)) s = `="${s}"`;
    else if (/^[=+@\t\r]/.test(s) || /^-(?!\d)/.test(s)) s = "'" + s;
  }
  return /[";\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
}
function gerarCSV(t) {
  const linhas = [t.cab.map(h => csvCampo(h, 's')).join(';'), ...t.linhas.map(r => r.map((v, i) => csvCampo(v, t.tipos[i])).join(';'))];
  return '\uFEFF' + linhas.join('\r\n') + '\r\n';
}

/* ---------------- Excel (.xlsx) com SheetJS ---------------- */
const FMT_BRL = '"R$" #,##0.00;[Red]-"R$" #,##0.00';
const FMT_DATA = 'dd/mm/yyyy';
function folhaXLSX(X, t) {
  const aoa = [t.cab, ...t.linhas.map(r => r.map((v, i) => {
    if (v === '' || v == null) return null;
    if (t.tipos[i] === 'data') return ehData(v) ? serialExcel(v) : null;
    if (typeof v === 'string') return v.replace(/\u00a0/g, ' ');
    return v;
  }))];
  const ws = X.utils.aoa_to_sheet(aoa);
  for (let r = 1; r < aoa.length; r++) {
    for (let c = 0; c < t.cab.length; c++) {
      const cell = ws[X.utils.encode_cell({ r, c })];
      if (!cell || cell.t !== 'n') continue;
      if (t.tipos[c] === 'brl') cell.z = FMT_BRL;
      else if (t.tipos[c] === 'data') cell.z = FMT_DATA;
    }
  }
  ws['!cols'] = t.larg.map(w => ({ wch: w }));
  const ult = t.linhas.length;
  if (ult) ws['!autofilter'] = { ref: X.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: ult, c: t.cab.length - 1 } }) };
  if (t.total && ult) {
    const r = ult + 1;
    ws[X.utils.encode_cell({ r, c: 0 })] = { t: 's', v: 'Total' };
    t.tipos.forEach((tp, c) => {
      if (c === 0 || (tp !== 'brl' && tp !== 'n')) return;
      const col = X.utils.encode_col(c);
      const soma = r2(t.linhas.reduce((s, l) => s + (Number(l[c]) || 0), 0));
      ws[X.utils.encode_cell({ r, c })] = { t: 'n', v: soma, f: `SUBTOTAL(9,${col}2:${col}${ult + 1})`, ...(tp === 'brl' ? { z: FMT_BRL } : {}) };
    });
    ws['!ref'] = X.utils.encode_range({ s: { r: 0, c: 0 }, e: { r, c: t.cab.length - 1 } });
  }
  return ws;
}
function folhaCadastros(X, src) {
  let obras = obrasOrdenadas(), pessoas = pessoasOrdenadas();
  if (src.obra) {
    obras = obras.filter(o => o.id === src.obra);
    const ids = new Set(Object.values(S.vinculos).filter(v => v.obraId === src.obra).map(v => v.pessoaId));
    pessoas = pessoas.filter(p => ids.has(p.id));
  }
  const aoa = [['Obras'], ['Nome', 'Cliente', 'Endereço', 'Início', 'Status'],
    ...obras.map(o => [o.nome, o.cliente || null, o.endereco || null, ehData(o.inicio) ? serialExcel(o.inicio) : null, STATUS_OBRA[o.status] || null]),
    [], ['Pessoas'], ['Nome', 'Função', 'Telefone', 'Tipo PIX', 'Chave PIX'],
    ...pessoas.map(p => [p.nome, p.funcao || null, p.telefone || null, p.pixTipo || null, p.pixChave || null])];
  const ws = X.utils.aoa_to_sheet(aoa);
  for (let r = 2; r < 2 + obras.length; r++) { const cell = ws[X.utils.encode_cell({ r, c: 3 })]; if (cell && cell.t === 'n') cell.z = FMT_DATA; }
  ws['!cols'] = [{ wch: 30 }, { wch: 28 }, { wch: 40 }, { wch: 16 }, { wch: 40 }];
  return ws;
}
function gerarXLSX(src) {
  const X = window.XLSX;
  const wb = X.utils.book_new();
  wb.Props = { Title: 'Herbas diárias', Subject: 'Controle financeiro por obra', Author: S.config.empresa || APP, CreatedDate: new Date() };
  for (const t of [tabResumo(src), tabFechamento(src), tabPresencas(src), tabLancamentos(src)]) X.utils.book_append_sheet(wb, folhaXLSX(X, t), t.nome);
  X.utils.book_append_sheet(wb, folhaCadastros(X, src), 'Cadastros');
  return X.write(wb, { bookType: 'xlsx', type: 'array', compression: true });
}
function carregarXLSX() {
  if (XL.estado === 'carregando' || XL.estado === 'ok') return;
  XL.estado = 'carregando';
  if (window.XLSX && window.XLSX.utils) { XL.estado = 'ok'; atualizarPlanilhasUI(); return; }
  let i = 0;
  const tentar = () => {
    if (window.XLSX && window.XLSX.utils) { XL.estado = 'ok'; atualizarPlanilhasUI(); return; }
    if (i >= SHEETJS.length) { XL.estado = 'falhou'; atualizarPlanilhasUI(); return; }
    const [src, sri] = SHEETJS[i++];
    const s = document.createElement('script');
    let fim = false;
    const t = setTimeout(() => { if (!fim) { fim = true; tentar(); } }, 15000);
    s.src = src; s.async = true;
    if (sri) { s.integrity = sri; s.crossOrigin = 'anonymous'; }
    s.onload = () => { if (fim) return; fim = true; clearTimeout(t); if (window.XLSX && window.XLSX.utils) { XL.estado = 'ok'; atualizarPlanilhasUI(); } else tentar(); };
    s.onerror = () => { if (fim) return; fim = true; clearTimeout(t); s.remove(); tentar(); };
    document.head.appendChild(s);
  };
  tentar();
}
function atualizarPlanilhasUI() {
  if (UI.tab === 'extrato' && UI.ext === 'plan' && !campoAtivoNaTela()) renderManter();
  for (const m of MODAIS) if (m.atualizar) m.atualizar();
}

/* ---------------- Entrega do arquivo ----------------
   iPhone: abre a tela de compartilhar (Salvar em Arquivos, WhatsApp, Drive…).
   Android e computador: download direto, ou compartilhar se a pessoa escolher.
   Se o navegador bloquear: aviso com a opção de copiar o conteúdo. */
function podeCompartilhar() {
  try { return !!(navigator.share && navigator.canShare && navigator.canShare({ files: [new File(['x'], 'teste.csv', { type: 'text/csv' })] })); }
  catch (e) { return false; }
}
async function entregarArquivo(nome, data, mime, textoAlt) {
  const blob = data instanceof Blob ? data : new Blob([data], { type: mime });
  if ((UI.share || ehIOS()) && podeCompartilhar()) {
    try {
      const f = new File([blob], nome, { type: mime });
      if (!navigator.canShare || navigator.canShare({ files: [f] })) { await navigator.share({ files: [f], title: nome }); return true; }
    } catch (e) { if (e && e.name === 'AbortError') return false; }
  }
  try {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = nome; a.rel = 'noopener'; a.style.display = 'none';
    document.body.appendChild(a);
    a.click();
    setTimeout(() => { URL.revokeObjectURL(url); a.remove(); }, 10000);
    toast('Download iniciado: ' + nome);
    return true;
  } catch (e) {
    avisoBloqueado(nome, textoAlt, '');
    return false;
  }
}
function avisoBloqueado(nome, texto, extra) {
  const corpo = `<p>Não foi possível baixar <strong>${esc(nome)}</strong> aqui: este visualizador ou navegador bloqueou o download.${extra ? ' ' + esc(extra) : ''}</p>
    <ul class="small" style="padding-left:18px;margin:10px 0">${texto ? '<li>Copie o conteúdo abaixo, cole no Bloco de Notas e salve com o nome do arquivo acima.</li>' : '<li>Use os botões de CSV: eles também podem ser copiados como texto.</li>'}<li>Ou abra o app no navegador do computador (Chrome ou Edge) e baixe de novo.</li></ul>
    ${texto ? `<textarea class="copy-ta" readonly aria-label="Conteúdo do arquivo">${esc(texto.replace(/^\uFEFF/, ''))}</textarea>` : ''}`;
  const rodape = `${texto ? `<button type="button" class="btn acc" data-copiar>${ic('copy')} Copiar conteúdo</button>` : ''}<button type="button" class="btn" data-fechar>Fechar</button>`;
  abrirModal({ titulo: 'Download bloqueado', corpo, rodape, aoAbrir: m => { const b = m.el.querySelector('[data-copiar]'); if (b) b.addEventListener('click', () => copiar(texto.replace(/^\uFEFF/, ''), 'Conteúdo')); } });
}
async function baixarXLSX(src) {
  if (XL.estado !== 'ok' || !window.XLSX) { toast('Gerador de Excel indisponível: use os CSVs.'); return; }
  let buf;
  try { buf = gerarXLSX(src); }
  catch (e) { console.error(e); toast('Não foi possível gerar o Excel. Use os CSVs.'); return; }
  const o = src.obra ? S.obras[src.obra] : null;
  const nome = o ? `herbas-diarias-obra-${slug(o.nome)}-${hoje()}.xlsx` : nomeArq('planilha', 'xlsx');
  await entregarArquivo(nome, new Blob([buf], { type: MIME.xlsx }), MIME.xlsx, null);
}
async function baixarCSV(k, src) {
  const t = k === 'presencas' ? tabPresencas(src) : k === 'lancamentos' ? tabLancamentos(src) : tabFechamento(src);
  const conteudo = gerarCSV(t);
  await entregarArquivo(nomeArq(k === 'presencas' || k === 'lancamentos' ? k : 'resumo', 'csv'), conteudo, MIME.csv, conteudo);
}

/* ---------------- Área de transferência (com alternativa manual) ---------------- */
async function copiar(texto, rotulo) {
  const ativo = document.activeElement;
  try {
    if (navigator.clipboard && navigator.clipboard.writeText) { await navigator.clipboard.writeText(texto); toast(`${rotulo} copiado.`); return true; }
  } catch (e) { /* tenta o próximo método */ }
  try {
    const ta = document.createElement('textarea');
    ta.value = texto; ta.setAttribute('readonly', '');
    ta.style.cssText = 'position:fixed;top:0;left:0;width:1px;height:1px;opacity:0;font-size:16px';
    (MODAIS.length ? MODAIS[MODAIS.length - 1].el : document.body).appendChild(ta);
    ta.focus(); ta.select(); ta.setSelectionRange(0, texto.length);
    const ok = document.execCommand && document.execCommand('copy');
    ta.remove();
    if (ativo && ativo.focus) try { ativo.focus({ preventScroll: true }); } catch (e) { /* ignora */ }
    if (ok) { toast(`${rotulo} copiado.`); return true; }
  } catch (e) { /* abre a cópia manual */ }
  copiaManual(texto, rotulo);
  return false;
}
function copiaManual(texto, rotulo) {
  abrirModal({ titulo: `Copiar ${rotulo.toLowerCase()}`,
    corpo: `<p class="small" style="margin-bottom:8px">A cópia automática foi bloqueada aqui. Selecione o texto e copie (Ctrl+C, ou toque e segure › Copiar).</p><textarea class="copy-ta" id="cm-ta" readonly aria-label="${esc(rotulo)}">${esc(texto)}</textarea>`,
    rodape: '<button type="button" class="btn" data-sel>Selecionar tudo</button><button type="button" class="btn pri" data-fechar>Pronto</button>',
    aoAbrir: m => {
      const ta = $('#cm-ta', m.el);
      const sel = () => { try { ta.focus(); ta.select(); ta.setSelectionRange(0, ta.value.length); } catch (e) { /* ignora */ } };
      m.el.querySelector('[data-sel]').addEventListener('click', sel);
      setTimeout(sel, 80);
    } });
}

/* ---------------- Backup JSON ---------------- */
const backupTexto = () => JSON.stringify(dadosParaBackup(), null, 2);
function exportarBackup() { const t = backupTexto(); entregarArquivo(nomeArq('backup', 'json'), t, MIME.json, t); }

/* ============================================================
   Navegação (rotas no #hash: obras, cadastros, extrato, config, presencas, obra-<id>)
   ============================================================ */
let hashIgnorar = null;
function ir(tab, id) {
  UI.tab = tab;
  if (tab === 'obra') UI.obraId = id;
  render();
  const h = UI.tab === 'obra' ? 'obra-' + UI.obraId : UI.tab; // render() pode ter trocado a aba (só consulta)
  try { if (location.hash.slice(1) !== h) { hashIgnorar = h; location.hash = h; } } catch (e) { /* ignora */ }
}
function rotear() {
  let h = '';
  try { h = decodeURIComponent(location.hash.slice(1)); } catch (e) { h = ''; }
  if (h.startsWith('obra-') && h.length > 5) { UI.tab = 'obra'; UI.obraId = h.slice(5); }
  else if (['obras', 'cadastros', 'extrato', 'config', 'presencas'].includes(h)) UI.tab = h;
}
window.addEventListener('hashchange', () => {
  if (Store.fase === 'publico' || tokenDoHash()) { location.reload(); return; } // link de presenças: começa do zero
  const h = location.hash.slice(1);
  if (hashIgnorar !== null && h === hashIgnorar) { hashIgnorar = null; return; }
  hashIgnorar = null;
  rotear(); render();
});
function setComp(c) {
  if (!ehComp(c)) return;
  UI.comp = c; UI.chamada = '';
  renderManter();
}

/* ============================================================
   Presenças: calendário, chamada do dia e conflitos
   ============================================================ */
function avisarConflito(vid, d) {
  const v = S.vinculos[vid];
  if (!v) return;
  const cf = calc(v).conf[d];
  if (cf) toast(`Atenção: ${nomePessoa(v.pessoaId).split(' ')[0]} também está marcado em ${cf.map(x => nomeObra(x.obra)).join(', ')} em ${fmtDM(d)}.`);
}
function definirPresenca(vid, d, p, atraso) {
  const v = S.vinculos[vid];
  if (!v || !ehData(d) || !podeEditar()) return false;
  const pres = { ...(v.presencas || {}) };
  if (p === null) delete pres[d]; else pres[d] = { ...(pres[d] || {}), p };
  gravarItem('vinculos', { ...v, presencas: pres }, atraso);
  return true;
}
function alternarDia(vid, d) {
  const v = S.vinculos[vid];
  if (!v) return;
  const e = (v.presencas || {})[d];
  const prox = !e ? 1 : e.p === 1 ? 0.5 : e.p === 0.5 ? 0 : null;
  if (!definirPresenca(vid, d, prox, 700)) return;
  renderManter();
  if (prox) avisarConflito(vid, d);
}
function marcarChamada(vid, d, pv) {
  const p = pv === 'x' ? null : Number(pv);
  if (!definirPresenca(vid, d, p, 500)) return;
  renderManter();
  if (p) avisarConflito(vid, d);
}
function marcarTodos(obraId, d) {
  if (!podeEditar()) return;
  let n = 0;
  for (const v of vincsDaComp(d.slice(0, 7)).filter(x => x.obraId === obraId)) {
    if ((v.presencas || {})[d]) continue;
    gravarItem('vinculos', { ...v, presencas: { ...(v.presencas || {}), [d]: { p: 1 } } }, 500);
    n++;
  }
  renderManter();
  toast(n ? `${n} ${plural(n, 'pessoa marcada', 'pessoas marcadas')} com dia inteiro em ${fmtDM(d)}.` : 'Todos já têm registro neste dia.');
}
function ignorarConflito(vid, d) {
  const v = S.vinculos[vid];
  if (!v || !podeEditar()) return;
  const e = (v.presencas || {})[d];
  if (!e) return;
  gravarItem('vinculos', { ...v, presencas: { ...v.presencas, [d]: { ...e, ig: true } } });
  renderManter();
  toast('Alerta ignorado para este dia.');
}
function salvarEmpresa(f) {
  if (!podeEditar()) return;
  const g = n => f.elements[n];
  const nome = g('empresa').value.trim();
  if (!nome) { g('empresa').setAttribute('aria-invalid', 'true'); g('empresa').focus(); toast('Informe o nome da empresa ou pagador.'); return; }
  gravarConfig({ ...S.config, empresa: nome.slice(0, 80), telefone: g('telefone').value.trim().slice(0, 40), documento: g('documento').value.trim().slice(0, 40),
    finalConferencia: g('finalConferencia').value.trim().slice(0, 400), finalQuitacao: g('finalQuitacao').value.trim().slice(0, 400),
    reciboFaltas: g('reciboFaltas').checked, reciboObs: g('reciboObs').checked });
  for (const k of Object.keys(VSUJO)) delete VSUJO[k];
  toast('Dados da empresa salvos.');
  renderManter();
}

/* ============================================================
   Ações (delegação de eventos)
   ============================================================ */
const A = {
  'ir': el => ir(el.dataset.tab),
  'abrir-obra': el => ir('obra', el.dataset.id),
  'comp-mov': el => setComp(addMes(UI.comp, +el.dataset.k)),
  'ir-planilhas': () => { UI.ext = 'plan'; ir('extrato'); },
  'nova-obra': () => abrirObra(''),
  'editar-obra': el => abrirObra(el.dataset.id),
  'nova-pessoa': () => abrirPessoa(''),
  'editar-pessoa': el => abrirPessoa(el.dataset.id),
  'novo-vinc': el => abrirVinc({ id: '', obraId: el.dataset.obra || '', comp: UI.comp }),
  'editar-vinc': el => abrirVinc({ id: el.dataset.v }),
  'repetir-vincs': el => repetirVincs(el.dataset.obra),
  'filtro-mod': el => { UI.filtroMod = el.dataset.m; renderManter(); },
  'tog': el => { const a = UI.abertos[el.dataset.v] = { ...(UI.abertos[el.dataset.v] || {}) }; a[el.dataset.s] = !a[el.dataset.s]; renderManter(); },
  'dia': el => alternarDia(el.dataset.v, el.dataset.d),
  'ignorar': el => ignorarConflito(el.dataset.v, el.dataset.d),
  'novo-lanc': el => abrirLanc({ vid: el.dataset.v, lid: '', tipo: el.dataset.t }),
  'editar-lanc': el => abrirLanc({ vid: el.dataset.v, lid: el.dataset.l }),
  'excluir-lanc': el => excluirLanc(el.dataset.v, el.dataset.l),
  'recibo': el => abrirRecibo({ vid: el.dataset.v }),
  'tog-chamada': () => { UI.chamadaAberta = !UI.chamadaAberta; renderManter(); },
  'cham-mov': el => { UI.chamada = addDia(dataChamada(), +el.dataset.k); renderManter(); },
  'cham': el => marcarChamada(el.dataset.v, el.dataset.d, el.dataset.p),
  'cham-todos': el => marcarTodos(el.dataset.obra, el.dataset.d),
  'planilha-obra': el => abrirPlanilhaObra({ id: el.dataset.id }),
  'dl-xlsx': () => baixarXLSX({ ...UI.plan }),
  'dl-csv': el => baixarCSV(el.dataset.k, { ...UI.plan }),
  'bk-exportar': () => exportarBackup(),
  'bk-copiar': () => copiar(backupTexto(), 'JSON do backup'),
  'bk-importar': () => { const f = $('#bk-file'); f.value = ''; f.click(); },
  'bk-colar': () => abrirColar(),
  'sort': el => { const id = el.dataset.t, k = el.dataset.k; const st = UI.sort[id]; UI.sort[id] = st && st.k === k ? { k, d: -st.d } : { k, d: 1 }; renderManter(); },
  'cad-tab': el => { UI.cad = el.dataset.k; UI.cadQ = ''; renderManter(); },
  'ext-tab': el => { UI.ext = el.dataset.k; renderManter(); },
  'exemplo-carregar': () => carregarExemplo(),
  'exemplo-remover': () => removerExemplo(),
  'apagar-tudo': () => apagarTudo(),
  'criar-equipe-fixa': () => {
    if (!podeEditar()) return;
    gravarItem('obras', { id: novoId('o'), nome: 'Equipe Fixa / Geral', cliente: 'Interno', endereco: '', inicio: hoje(), status: 'andamento' });
    toast('Obra “Equipe Fixa / Geral” criada.'); renderManter();
  },
  'aviso-fechar': el => { UI.fechados[el.dataset.k] = true; if (el.dataset.k === 'instalar') gravarFlag('instalar-fechado'); renderAvisos(); },
  // acesso e equipe
  'acesso': el => { const e = $('#ac-email'); if (e) UI.acEmail = e.value.trim(); UI.acesso = el.dataset.k; UI.acMsg = ''; render(); const c = $('#ac-email'); if (c && matchMedia('(pointer: fine)').matches) c.focus(); },
  'ja-confirmei': () => conferirVerificacao(false),
  'reenviar': async () => { const u = Store.auth && Store.auth.currentUser; if (!u) return; try { await mandarVerificacao(u); toast('E-mail de confirmação reenviado.'); } catch (e) { toast(msgAuth(e)); } },
  'sair': () => sair(),
  'tentar-de-novo': async () => {
    const u = Store.auth && Store.auth.currentUser;
    if (!u) { location.reload(); return; }
    try { await FB.reload(u); await u.getIdToken(true); } catch (e) { /* ignora */ }
    aoMudarUsuario(u);
  },
  'recarregar': () => location.reload(),
  'copiar-email': () => copiar(Store.email, 'E-mail'),
  'copiar-link': () => copiar(urlApp(), 'Link do app'),
  'convite-whatsapp': () => {
    const t = `Oi! Te liberei no ${APP}. Abra ${urlApp()} , toque em “Criar conta” com o seu e-mail e confirme pelo link que chega no e-mail. Depois dá para instalar na tela inicial do celular.`;
    window.open('https://wa.me/?text=' + encodeURIComponent(t), '_blank', 'noopener');
  },
  'membro-remover': el => removerMembro(el.dataset.email),
  'pub-criar': el => criarLinkPessoa(el.dataset.id),
  'pub-copiar': el => { const p = S.pessoas[el.dataset.id]; if (p && tokenOk(p.link)) copiar(urlLinkPessoa(p), 'Link'); },
  'pub-whats': el => enviarLinkPessoa(el.dataset.id),
  'pub-desativar': el => desativarLinkPessoa(el.dataset.id),
  'pub-mes': el => { UI.comp = addMes(UI.comp, +el.dataset.k); render(); },
  'pub-sair': () => { esquecerLink(); try { history.replaceState(null, '', location.pathname); } catch (e) { /* ignora */ } location.reload(); },
  'instalar': () => instalarApp(),
  'atualizar-app': () => atualizarApp()
};
const CH = {
  'comp': el => setComp(el.value),
  'ver-senha': el => { for (const i of $$('#ac-senha, #ac-senha2')) i.type = el.checked ? 'text' : 'password'; },
  'membro-papel': el => mudarPapel(el.dataset.email, el.value, el),
  'membro-pessoa': el => mudarPessoaMembro(el.dataset.email, el.value, el),
  'pub-comp': el => { if (ehComp(el.value)) { UI.comp = el.value; render(); } },
  'turno': el => { if (definirPresenca(el.dataset.v, el.dataset.d, el.value === 'x' ? null : Number(el.value), 300)) avisarConflito(el.dataset.v, el.dataset.d); renderManter(); },
  'obs': el => {
    const v = S.vinculos[el.dataset.v], d = el.dataset.d;
    if (!v || !(v.presencas || {})[d] || !podeEditar()) return;
    const ent = { ...v.presencas[d], obs: el.value.trim().slice(0, 140) };
    if (!ent.obs) delete ent.obs;
    gravarItem('vinculos', { ...v, presencas: { ...v.presencas, [d]: ent } }, 400);
    agendarRender();
  },
  'cham-data': el => { if (ehData(el.value)) { UI.chamada = el.value; renderManter(); } },
  'pres-obra': el => { UI.presObra = el.value; renderManter(); },
  'f': el => { UI.f[el.dataset.k] = el.value; if (el.dataset.k === 'per') renderManter(); else atualizarExtrato(); },
  'plan': el => { UI.plan[el.dataset.k] = el.value; },
  'share': el => { UI.share = el.checked; },
  'bk-arquivo': el => {
    const file = el.files && el.files[0];
    if (!file) return;
    if (file.size > 30e6) { toast('Arquivo grande demais para um backup.'); return; }
    const r = new FileReader();
    r.onload = () => prepararImportacao(String(r.result || ''));
    r.onerror = () => toast('Não foi possível ler o arquivo.');
    r.readAsText(file, 'utf-8');
  }
};
function debounce(fn, ms) { let t = 0; return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); }; }
function atualizarExtrato() { const r = $('#ext-res'); if (r) r.innerHTML = UI.ext === 'dias' ? extDias() : extLanc(); }
const IN = {
  'fq': debounce(el => { UI.f.q = el.value; atualizarExtrato(); }, 150),
  'cadq': debounce(el => { UI.cadQ = el.value; const r = $('#cad-res'); if (r) r.innerHTML = UI.cad === 'pessoas' ? cadPessoasTabela() : cadObrasTabela(); }, 150),
  'presq': debounce(el => { UI.presQ = el.value; const r = $('#pres-res'); if (r) r.innerHTML = presResHTML(); }, 150)
};

document.addEventListener('click', e => {
  const el = e.target.closest('[data-act]');
  if (!el || el.disabled || el.getAttribute('aria-disabled') === 'true') return;
  const f = A[el.dataset.act];
  if (!f) return;
  e.preventDefault();
  try { f(el, e); } catch (err) { console.error(err); toast('Algo deu errado: ' + (err && err.message)); }
});
document.addEventListener('change', e => {
  const el = e.target, k = el && el.dataset && el.dataset.ch;
  if (k && CH[k]) { try { CH[k](el, e); } catch (err) { console.error(err); toast('Algo deu errado: ' + (err && err.message)); } }
});
document.addEventListener('input', e => {
  const el = e.target;
  if (!el || !el.dataset) return;
  const k = el.dataset.in;
  if (k && IN[k]) IN[k](el, e);
  // guarda o que foi digitado (e ainda não salvo) para não perder quando a tela se redesenha com dados da equipe
  if (el.id && el.type !== 'password' && el.closest && el.closest('form[data-form=empresa], form[data-form=membro]')) VSUJO[el.id] = el.type === 'checkbox' ? el.checked : el.value;
  if (el.getAttribute && el.getAttribute('aria-invalid') === 'true' && !el.dataset.fmt) el.removeAttribute('aria-invalid');
});
document.addEventListener('submit', e => {
  const f = e.target;
  const k = f && f.dataset ? f.dataset.form : '';
  const acoes = { empresa: salvarEmpresa, entrar, criar: criarConta, senha: novaSenha, membro: adicionarMembro };
  if (acoes[k]) { e.preventDefault(); acoes[k](f); }
});
document.addEventListener('keydown', e => {
  const m = MODAIS[MODAIS.length - 1];
  if (m && e.key === 'Escape') { e.preventDefault(); fecharModal(m); return; }
  if (m && e.key === 'Tab') {
    const fs = $$('button:not([disabled]), [href], input:not([disabled]):not([type=hidden]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex="-1"])', m.el).filter(x => x.offsetParent !== null);
    if (!fs.length) return;
    const first = fs[0], last = fs[fs.length - 1];
    if (e.shiftKey && (document.activeElement === first || document.activeElement === m.el)) { e.preventDefault(); last.focus(); }
    else if (!e.shiftKey && (document.activeElement === last || !m.el.contains(document.activeElement))) { e.preventDefault(); first.focus(); }
    return;
  }
  if ((e.key === 'Enter' || e.key === ' ') && e.target && e.target.matches && e.target.matches('[data-act][role=link]')) { e.preventDefault(); e.target.click(); }
});
document.addEventListener('focusout', e => {
  const el = e.target;
  if (el && el.dataset && el.dataset.fmt && typeof el.value === 'string' && el.value.trim()) {
    const n = parseNum(el.value);
    if (!Number.isFinite(n) || n < 0) el.setAttribute('aria-invalid', 'true');
    else {
      el.removeAttribute('aria-invalid');
      const nv = el.dataset.fmt === 'brl' ? brlNum(n) : numBR(n, 3, false);
      if (nv !== el.value) { el.value = nv; el.dispatchEvent(new Event('input', { bubbles: true })); }
    }
  }
  if (renderPend) setTimeout(() => { if (renderPend && !campoAtivoNaTela()) { renderPend = false; renderManter(); } }, 0);
});

/* ============================================================
   Recarregar sem perder o que estava aberto
   (ao atualizar o app ou quando o celular fecha a página em segundo plano)
   ============================================================ */
function snapshot() {
  const m = MODAIS.slice().reverse().find(x => x.kind);
  return {
    ui: { tab: UI.tab, obraId: UI.obraId, comp: UI.comp, filtroMod: UI.filtroMod, cad: UI.cad, cadQ: UI.cadQ, ext: UI.ext, presObra: UI.presObra, presQ: UI.presQ, f: UI.f, plan: UI.plan, abertos: UI.abertos, chamadaAberta: UI.chamadaAberta, chamada: UI.chamada, sort: UI.sort },
    modal: m ? { kind: m.kind, args: m.args, estado: m.estado } : null,
    sujos: { ...VSUJO }
  };
}
function restaurarUI(u) {
  if (!u || typeof u !== 'object') return;
  for (const k of ['tab', 'obraId', 'filtroMod', 'cad', 'cadQ', 'ext', 'chamada', 'presObra', 'presQ']) if (typeof u[k] === 'string') UI[k] = u[k];
  if (ehComp(u.comp)) UI.comp = u.comp;
  if (u.f && typeof u.f === 'object') UI.f = { ...UI.f, ...u.f };
  if (u.plan && typeof u.plan === 'object') UI.plan = { ...UI.plan, ...u.plan };
  if (u.abertos && typeof u.abertos === 'object') UI.abertos = u.abertos;
  if (u.sort && typeof u.sort === 'object') UI.sort = u.sort;
  if (typeof u.chamadaAberta === 'boolean') UI.chamadaAberta = u.chamadaAberta;
}
function restaurarModal() {
  const r = RESTAURAR;
  RESTAURAR = null;
  if (!r || !r.kind || MODAIS.length) return;
  const a = r.args || {};
  try {
    if (r.kind === 'obra') abrirObra(a.id || '', r.estado);
    else if (r.kind === 'pessoa') abrirPessoa(a.id || '', r.estado);
    else if (r.kind === 'vinc') abrirVinc(a, r.estado);
    else if (r.kind === 'lanc') abrirLanc(a, r.estado);
    else if (r.kind === 'recibo') abrirRecibo(a, r.estado);
    else if (r.kind === 'planilha-obra') abrirPlanilhaObra(a, r.estado);
    else if (r.kind === 'colar') abrirColar(r.estado);
  } catch (e) { console.error(e); }
}
let iniciado = false;
function iniciar() {
  if (iniciado) return;
  iniciado = true;
  let d = {};
  try { d = JSON.parse(sessionStorage.getItem(SS_KEY) || '{}') || {}; sessionStorage.removeItem(SS_KEY); } catch (e) { d = {}; }
  restaurarUI(d.ui);
  RESTAURAR = d.modal || null;
  VSUJO_REST = d.sujos && typeof d.sujos === 'object' && Object.keys(d.sujos).length ? { ...d.sujos } : null;
  if (ehIOS()) UI.share = true;
  const tk = tokenDoHash();
  if (tk) { Store.pubToken = tk; Store.fase = 'publico'; }
  rotear();
  render();
  iniciarFirebase();
  registrarSW();
}
window.addEventListener('online', () => { Store.online = true; renderAvisos(); atualizarStatus(); });
window.addEventListener('offline', () => { Store.online = false; renderAvisos(); atualizarStatus(); });
document.addEventListener('visibilitychange', () => {
  if (document.visibilityState === 'hidden') { descarregarPendentes(); if (Store.fase === 'ok') salvarSessao(); }
  else if (Store.fase === 'verificar') conferirVerificacao(true);
});
window.addEventListener('pagehide', () => { descarregarPendentes(); if (Store.fase === 'ok') salvarSessao(); });
window.addEventListener('beforeinstallprompt', e => { e.preventDefault(); Store.instalar = e; renderAvisos(); if (UI.tab === 'config' && Store.fase === 'ok') agendarRender(); });
window.addEventListener('appinstalled', () => { Store.instalar = null; gravarFlag('instalar-fechado'); renderAvisos(); toast('App instalado na tela inicial.'); });
iniciar();
})();
