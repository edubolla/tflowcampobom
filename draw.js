// Regras do sorteio, sem nada de tela. Testável no Node (test.js).
(function (root) {
  'use strict';

  // Regulamento "Sorteio Black TFlow": itens 2 (período), 3.2, 4.2 e 4.3 (marcações).
  const BLACK_TFLOW = {
    start: Date.parse('2026-11-18T09:00:00-03:00'),
    end: Date.parse('2026-11-25T23:59:59.999-03:00'),
    brands: ['tflow.campobom', 'usetflow']
  };

  const clean = (value) => String(value ?? '').trim();
  const userKey = (user) => clean(user).replace(/^@+/, '').toLowerCase();

  const mentions = (text) => [...clean(text).matchAll(/@([A-Za-z0-9._]+)/g)]
    .map((m) => m[1].replace(/\.+$/, '').toLowerCase())
    .filter(Boolean);

  /**
   * Converte a data de um comentário em instante (ms). Datas sem fuso são lidas como
   * horário de Brasília. Aceita número de série do Excel, timestamp Unix, ISO e dd/mm/aaaa.
   */
  function parseWhen(value) {
    if (typeof value === 'number') {
      if (value > 20000 && value < 80000) return Math.round((value - 25569) * 86400) * 1000 + 3 * 3600000;
      if (value > 1e12) return value;
      if (value > 1e9) return value * 1000;
      return NaN;
    }
    const text = clean(value);
    if (/^\d{10}(\d{3})?$/.test(text)) return parseWhen(Number(text));
    let m = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:[ ,T]+(?:às )?(\d{1,2})[:h](\d{2})(?::(\d{2}))?)?$/);
    if (m) {
      const [, d, mo, y, h = 0, mi = 0, s = 0] = m;
      return Date.UTC(y, mo - 1, d, Number(h) + 3, mi, s);
    }
    m = text.match(/^(\d{4}-\d{2}-\d{2})(?:[ T](\d{2}:\d{2}(?::\d{2}(?:\.\d+)?)?))?\s*(Z|[+-]\d{2}:?\d{2})?$/i);
    if (m) {
      const zone = (m[3] || '-03:00').replace(/^([+-]\d{2})(\d{2})$/, '$1:$2');
      return Date.parse(`${m[1]}T${m[2] || '00:00'}${zone.toUpperCase()}`);
    }
    return NaN;
  }

  /**
   * rows: matriz da planilha começando em A1, de modo que índice + 1 = linha do Excel.
   * O número de cada linha nunca muda; linhas inválidas apenas não concorrem.
   * rules: null (todas as linhas com usuário concorrem) ou { start, end, brands, excluded, period, unique }.
   * period: false não confere o prazo; unique: false deixa o mesmo amigo contar mais de uma vez.
   */
  function buildEntries(rows, { userCol, textCol, dateCol = -1, dates = rows, hasHeader, rules = null }) {
    const entries = [];
    const rejected = [];
    const used = new Map(); // participante -> amigos já marcados
    const people = new Set();
    const blocked = new Set([...(rules?.brands || []), ...(rules?.excluded || [])].map(userKey));
    const candidates = [];

    rows.forEach((cells, index) => {
      if (hasHeader && index === 0) return;
      const user = clean(cells?.[userCol]);
      const text = textCol < 0 ? '' : clean(cells?.[textCol]);
      if (!user) return;
      const when = dateCol < 0 ? NaN : parseWhen(dates[index]?.[dateCol]);
      candidates.push({ row: index + 1, user, text, key: userKey(user), when });
    });

    // Marcação repetida: vale o comentário mais antigo, mesmo que a planilha venha invertida.
    const ordered = candidates.slice().sort((a, b) => (a.when || 0) - (b.when || 0) || a.row - b.row);

    for (const entry of ordered) {
      let reason = '';
      if (rules) {
        const friends = mentions(entry.text).filter((f) => f !== entry.key && !rules.brands.includes(f));
        const seen = used.get(entry.key) || new Set();
        if (blocked.has(entry.key)) reason = 'perfil não pode participar';
        else if (rules.period !== false && dateCol >= 0 && Number.isNaN(entry.when)) reason = 'data não reconhecida';
        else if (rules.period !== false && (entry.when < rules.start || entry.when > rules.end)) reason = 'fora do período';
        else if (!friends.length) reason = 'sem marcação de amigo';
        else if (rules.unique !== false && friends.every((f) => seen.has(f))) reason = 'amigo já marcado antes';
        else {
          friends.forEach((f) => seen.add(f));
          used.set(entry.key, seen);
        }
      }
      if (reason) rejected.push({ ...entry, reason });
      else {
        entries.push(entry);
        people.add(entry.key);
      }
    }

    const byRow = (a, b) => a.row - b.row;
    return { entries: entries.sort(byRow), rejected: rejected.sort(byRow), people: people.size };
  }

  /** Inteiro uniforme em [0, n), por amostragem com rejeição (sem viés de módulo). */
  function randomIndex(n, fill = (buf) => root.crypto.getRandomValues(buf)) {
    if (!Number.isInteger(n) || n < 1 || n > 0x100000000) throw new RangeError('n inválido');
    const limit = 0x100000000 - (0x100000000 % n);
    const buf = new Uint32Array(1);
    do fill(buf); while (buf[0] >= limit);
    return buf[0] % n;
  }

  /** Sorteia uma linha, fora as pessoas (keys) e os comentários (rows) excluídos. */
  function drawOne(entries, { keys = new Set(), rows = new Set() } = {}, pick = randomIndex) {
    const pool = entries.filter((e) => !keys.has(e.key) && !rows.has(e.row));
    return pool.length ? pool[pick(pool.length)] : null;
  }

  const api = { BLACK_TFLOW, buildEntries, parseWhen, mentions, randomIndex, drawOne, userKey };
  if (typeof module !== 'undefined') module.exports = api;
  else root.Draw = api;
})(typeof window !== 'undefined' ? window : globalThis);
