// Funções puras do lançador (sem rede). Também usadas nos testes com Node.
(function (root) {
  const CORTE_DIA = 14;   // fatura fecha no dia 14
  const VENC_DIA = 20;    // linhas do mês ficam com data do dia 20

  // Data JS (local) -> serial do Excel
  function toSerial(y, m, d) { // m = 1..12
    return Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
  }
  function fromSerial(s) {
    const dt = new Date(Date.UTC(1899, 11, 30) + Math.round(s) * 86400000);
    return { y: dt.getUTCFullYear(), m: dt.getUTCMonth() + 1, d: dt.getUTCDate() };
  }

  // Compra em y-m-d -> data da linha da fatura (dia 20)
  function faturaDe(y, m, d) {
    if (d >= CORTE_DIA) { m += 1; if (m > 12) { m = 1; y += 1; } }
    return { y, m, d: VENC_DIA, serial: toSerial(y, m, VENC_DIA) };
  }

  // "45,90" -> "45.9" ; "520,76/3" -> "520.76/3" ; "1.234,56" -> "1234.56"
  function normalizaValor(txt) {
    let s = String(txt || '').trim().replace(/\s+/g, '').replace(/^R\$/i, '');
    if (!s) return { ok: false, erro: 'Informe o valor' };
    if (s.includes(',') && s.includes('.')) s = s.replace(/\./g, '').replace(/,/g, '.');
    else s = s.replace(/,/g, '.');
    if (!/^[0-9.+\-*/()]+$/.test(s)) return { ok: false, erro: 'Use só números e + - * / ( )' };
    let v;
    try { v = Function('"use strict";return (' + s + ')')(); } catch (e) { return { ok: false, erro: 'Expressão inválida' }; }
    if (typeof v !== 'number' || !isFinite(v) || v <= 0) return { ok: false, erro: 'O valor precisa ser maior que zero' };
    if (/^[0-9.]+$/.test(s)) s = String(parseFloat(s)); // 45.90 -> 45.9 (mesmo padrão da planilha)
    return { ok: true, expr: s, valor: Math.round(v * 100) / 100 };
  }

  // índice do ")" que fecha o "(" em pos
  function fechaParen(str, pos) {
    let depth = 0;
    for (let i = pos; i < str.length; i++) {
      if (str[i] === '(') depth++;
      else if (str[i] === ')') { depth--; if (depth === 0) return i; }
    }
    return -1;
  }

  // Soma o gasto dentro dos parênteses. estorno=true subtrai.
  function novaFormula(antiga, expr, estorno) {
    const op = estorno ? '-' : '+';
    let s = (antiga === null || antiga === undefined) ? '' : String(antiga).trim();
    if (s === '' || s === '0' || s === '=0') return '=-(' + (estorno ? '-' : '') + expr + ')';
    if (s[0] !== '=') {
      const n = Number(s);
      if (isFinite(n) && n < 0) return '=-(' + String(-n) + op + expr + ')';
      return '=' + s + (estorno ? '+' : '-') + '(' + expr + ')';
    }
    const body = s.slice(1);
    if (body.startsWith('-(') && fechaParen(body, 1) === body.length - 1) {
      const inner = body.slice(2, -1);
      return '=-(' + inner + op + expr + ')';
    }
    if (/^-[0-9.]+$/.test(body)) return '=-(' + body.slice(1) + op + expr + ')';
    return '=' + body + (estorno ? '+' : '-') + '(' + expr + ')';
  }

  function novoDetalhe(antigo, nota) {
    nota = String(nota || '').trim();
    const a = (antigo === null || antigo === undefined) ? '' : String(antigo).trim();
    if (!nota) return null;            // nada a alterar
    if (!a) return nota;
    return a + ', ' + nota;
  }

  function colLetra(n) { // 1 -> A
    let s = ''; while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); } return s;
  }
  function colNumero(l) { let n = 0; for (const c of l) n = n * 26 + (c.charCodeAt(0) - 64); return n; }

  // "'LANÇAMENTOS 2026'!B1:J647" -> {sheet, col0, row0}
  function parseEndereco(addr) {
    const i = addr.lastIndexOf('!');
    let sheet = addr.slice(0, i);
    if (sheet.startsWith("'")) sheet = sheet.slice(1, -1).replace(/''/g, "'");
    const m = addr.slice(i + 1).match(/^\$?([A-Z]+)\$?(\d+)/);
    return { sheet, col0: colNumero(m[1]), row0: parseInt(m[2], 10) };
  }

  const MESES = ['JAN', 'FEV', 'MAR', 'ABR', 'MAI', 'JUN', 'JUL', 'AGO', 'SET', 'OUT', 'NOV', 'DEZ'];

  root.Logic = { CORTE_DIA, VENC_DIA, toSerial, fromSerial, faturaDe, normalizaValor, novaFormula, novoDetalhe, colLetra, colNumero, parseEndereco, MESES };
})(typeof window !== 'undefined' ? window : globalThis);
