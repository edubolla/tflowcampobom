(function () {
  'use strict';

  const $ = (id) => document.getElementById(id);
  const number = new Intl.NumberFormat('pt-BR');
  // Página com a lista pronta e criptografada (ver README).
  const locked = location.pathname.replace(/\/+$/, '') === '/black2026' || new URLSearchParams(location.search).has('black2026');
  const handle = (user) => '@' + user.replace(/^@+/, '');
  const wait = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

  const state = {
    workbook: null,
    source: null,      // { name, hash, demo }
    rows: [],
    list: { entries: [], rejected: [], people: 0 },
    dates: [],         // valores crus, para ler as datas
    photo: '',
    session: null,     // sorteio em andamento
    run: 0             // invalida animações quando se volta à configuração
  };

  /* ---------- Planilha ---------- */

  async function sha256(buffer) {
    const digest = await crypto.subtle.digest('SHA-256', buffer);
    return [...new Uint8Array(digest)].map((b) => b.toString(16).padStart(2, '0')).join('');
  }

  async function loadFile(file) {
    if (!window.XLSX) return fail('O leitor de planilhas não carregou. Confira a internet e recarregue a página.');
    try {
      const buffer = await file.arrayBuffer();
      let workbook;
      if (/\.csv$/i.test(file.name)) {
        let text;
        try { text = new TextDecoder('utf-8', { fatal: true }).decode(buffer); }
        catch { text = new TextDecoder('windows-1252').decode(buffer); }
        workbook = XLSX.read(text, { type: 'string', raw: true });
      } else {
        workbook = XLSX.read(buffer, { type: 'array' });
      }
      state.workbook = workbook;
      state.source = { name: file.name, hash: await sha256(buffer), demo: false };
      fillSelect($('sheet'), workbook.SheetNames.map((name) => [name, name]));
      $('mapping').hidden = false;
      readSheet();
    } catch (error) {
      fail('Não consegui ler este arquivo: ' + error.message);
    }
  }

  function fail(message) {
    state.source = null;
    state.rows = [];
    state.list = { entries: [], rejected: [], people: 0 };
    $('warning').hidden = true;
    $('audit').hidden = true;
    $('mapping').hidden = true;
    $('stats').textContent = message;
    $('start').disabled = true;
  }

  function fillSelect(select, options, selected) {
    select.replaceChildren(...options.map(([value, label]) => new Option(label, value)));
    if (selected !== undefined) select.value = selected;
  }

  function readSheet() {
    const sheet = state.workbook.Sheets[$('sheet').value];
    if (!sheet || !sheet['!ref']) return fail('Esta aba está vazia.');
    // Força o início em A1: assim índice + 1 é sempre o número da linha no Excel.
    const range = XLSX.utils.decode_range(sheet['!ref']);
    range.s = { r: 0, c: 0 };
    const options = { header: 1, range, blankrows: true, defval: '' };
    state.rows = XLSX.utils.sheet_to_json(sheet, { ...options, raw: false });
    state.dates = XLSX.utils.sheet_to_json(sheet, { ...options, raw: true });

    const width = range.e.c + 1;
    const header = state.rows[0] || [];
    const columns = Array.from({ length: width }, (_, i) => {
      const title = String(header[i] ?? '').trim();
      return [i, XLSX.utils.encode_col(i) + (title ? ' · ' + title : '')];
    });
    // Tenta cada padrão na ordem: primeiro o nome exato, depois o genérico.
    const find = (patterns, fallback) => {
      for (const pattern of patterns) {
        const i = header.findIndex((cell) => pattern.test(String(cell).trim()));
        if (i >= 0) return i;
      }
      return fallback;
    };
    fillSelect($('col-user'), columns,
      find([/^@?(user ?name|usu[aá]rio|user|perfil|arroba)$/i, /user ?name|usu[aá]rio|arroba/i], 0));
    fillSelect($('col-text'), [[-1, 'Não há'], ...columns],
      find([/^(coment[aá]rio|comment( text)?|texto|text|mensagem)$/i, /^(?!.*(id|data|date|time|like)).*(coment|comment)/i], -1));
    fillSelect($('col-date'), [[-1, 'Não há'], ...columns],
      find([/^(data|date|timestamp|data e hora|created[ _]?at)$/i, /data|date|time|hora|created/i], -1));
    refresh();
  }

  function loadDemo() {
    const rows = [['usuario', 'comentario', 'data']];
    for (let i = 1; i <= 223; i++) {
      const n = String(i).padStart(3, '0');
      rows.push(['@participante_' + n, '@amigo_ficticio_' + n, '20/11/2026 12:00']);
    }
    state.workbook = null;
    state.rows = rows;
    state.dates = rows;
    state.source = { name: 'dados fictícios', hash: 'simulação', demo: true };
    $('file').value = '';
    $('mapping').hidden = true;
    $('has-header').checked = true;
    refresh();
  }

  function refresh() {
    if (!state.source) return;
    // Dados fictícios e lista pronta têm colunas fixas.
    const fixed = state.source.demo || state.source.fixed;
    const useRules = $('rules').checked;
    const dateCol = fixed ? 2 : Number($('col-date').value);
    const textCol = fixed ? 1 : Number($('col-text').value);
    const excluded = $('excluded').value.split(/[\s,;]+/).filter(Boolean);
    state.list = Draw.buildEntries(state.rows, {
      userCol: fixed ? 0 : Number($('col-user').value),
      textCol, dateCol,
      dates: state.dates,
      hasHeader: $('has-header').checked,
      rules: useRules
        ? { ...Draw.BLACK_TFLOW, excluded, period: $('rule-period').checked, unique: $('rule-unique').checked }
        : null
    });
    const { entries, rejected, people } = state.list;
    const reasons = {};
    rejected.forEach((e) => { reasons[e.reason] = (reasons[e.reason] || 0) + 1; });
    const detail = Object.entries(reasons).map(([why, n]) => `${number.format(n)} ${why}`).join(', ');

    $('start').disabled = !entries.length;
    $('audit').hidden = !(entries.length || rejected.length);
    $('stats').textContent = (entries.length
      ? `${state.source.name}: ${number.format(entries.length)} participações válidas de ${number.format(people)} pessoas.`
      : 'Nenhuma participação válida. Confira as colunas escolhidas.') +
      (rejected.length ? ` Fora: ${number.format(rejected.length)} (${detail}).` : '');

    const warnings = [];
    if (useRules && textCol < 0) warnings.push('Sem a coluna do comentário não dá para conferir as marcações.');
    if (useRules && $('rule-period').checked && dateCol < 0) warnings.push('Sem a coluna de data, o prazo NÃO está sendo conferido.');
    if (useRules && !$('rule-period').checked) warnings.push('Comentários fora do prazo estão concorrendo.');
    if (useRules && !$('rule-unique').checked) warnings.push('Marcações repetidas do mesmo amigo estão concorrendo.');
    if (!useRules) warnings.push('Sem critérios: toda linha com usuário concorre.');
    $('warning').textContent = warnings.join(' ');
    $('warning').hidden = !warnings.length;
  }

  // O comprovante diz exatamente o que foi aplicado.
  function describeRules() {
    if (!$('rules').checked) return 'todas as linhas com usuário';
    return [
      'marcação de amigo',
      $('rule-period').checked ? 'no prazo' : 'prazo não aplicado',
      $('rule-unique').checked ? 'amigo conta uma vez' : 'repetidos contam'
    ].join(', ');
  }

  function saveAudit() {
    const { entries, rejected } = state.list;
    const lines = [...entries, ...rejected].sort((a, b) => a.row - b.row)
      .map((e) => [e.row, e.user, e.text, e.reason ? 'não vale' : 'vale', e.reason || '']);
    // .xlsx mantém o texto dos comentários como texto (nunca como fórmula).
    const book = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(book,
      XLSX.utils.aoa_to_sheet([['linha', 'usuario', 'comentario', 'situacao', 'motivo'], ...lines]), 'Conferência');
    XLSX.writeFile(book, 'conferencia-sorteio.xlsx');
  }

  /* ---------- Lista pronta, com senha ---------- */

  const bytes = (base64) => Uint8Array.from(atob(base64), (c) => c.charCodeAt(0));

  async function decrypt(file, password) {
    // Maiúsculas, espaços e traços não fazem diferença na digitação.
    const normalized = password.toLowerCase().replace(/[^a-z0-9]/g, '');
    const material = await crypto.subtle.importKey('raw', new TextEncoder().encode(normalized), 'PBKDF2', false, ['deriveKey']);
    const key = await crypto.subtle.deriveKey(
      { name: 'PBKDF2', hash: 'SHA-256', salt: bytes(file.salt), iterations: file.iterations },
      material, { name: 'AES-GCM', length: 256 }, false, ['decrypt']);
    const plain = await crypto.subtle.decrypt({ name: 'AES-GCM', iv: bytes(file.iv) }, key, bytes(file.data));
    return JSON.parse(new TextDecoder().decode(plain));
  }

  async function unlock(event) {
    event.preventDefault();
    const error = (message) => {
      $('lock-error').textContent = message;
      $('lock-error').hidden = !message;
    };
    error('');
    $('lock-open').disabled = true;
    try {
      let file;
      try {
        const response = await fetch('/black2026.enc.json', { cache: 'no-store' });
        if (!response.ok) throw new Error(response.status);
        file = await response.json();
      } catch {
        return error('Não consegui carregar a lista. Confira a internet e tente de novo.');
      }
      let payload;
      try { payload = await decrypt(file, $('lock-password').value); }
      catch { return error('Senha incorreta.'); }

      state.rows = payload.rows;
      state.dates = payload.rows;
      state.source = { name: payload.name, hash: payload.hash, demo: false, fixed: true };
      // Critérios fixados para esta página.
      $('has-header').checked = true;
      $('rules').checked = true;
      $('rule-period').checked = false;
      $('rule-unique').checked = false;
      $('excluded').value = '';
      ['campaign', 'prize', 'detail', 'winners', 'alternates'].forEach((id) => { $(id).value = $(id).defaultValue; });
      $('auth').value = $('lock-auth').value;
      $('sound').checked = $('lock-sound').checked;
      refresh();
      $('lock-password').value = '';
      open();
    } finally {
      $('lock-open').disabled = false;
    }
  }

  /* ---------- Som ---------- */

  let audio;
  function tone(frequency, duration, volume = 0.08, delay = 0, type = 'triangle') {
    if (!$('sound').checked || !audio) return;
    const start = audio.currentTime + delay;
    const oscillator = audio.createOscillator();
    const gain = audio.createGain();
    oscillator.type = type;
    oscillator.frequency.value = frequency;
    gain.gain.setValueAtTime(volume, start);
    gain.gain.exponentialRampToValueAtTime(0.001, start + duration);
    oscillator.connect(gain).connect(audio.destination);
    oscillator.start(start);
    oscillator.stop(start + duration);
  }
  const fanfare = () => [523, 659, 784, 1047].forEach((f, i) => tone(f, 0.7, 0.1, i * 0.11));

  /* ---------- Palco ---------- */

  function fit() {
    const scale = Math.min(innerWidth / 1080, innerHeight / 1920);
    $('stage').style.transform = `translate(-50%, -50%) scale(${scale})`;
  }

  let currentScene = '';
  function scene(name) {
    currentScene = name;
    document.querySelectorAll('.scene').forEach((el) => el.classList.toggle('active', el.dataset.scene === name));
    $('stage').classList.toggle('light', name === 'winner' || name === 'summary');
    document.activeElement?.blur();
  }

  function open() {
    audio ||= new AudioContext();
    const total = state.list.entries.length;
    const winners = clamp($('winners'), 1, 20);
    const alternates = clamp($('alternates'), 0, 20);
    const auth = $('auth').value.trim();
    state.session = {
      campaign: $('campaign').value.trim() || 'Sorteio TFLOW',
      prize: $('prize').value.trim(),
      detail: $('detail').value.trim(),
      auth, winners, alternates,
      entries: state.list.entries,
      criteria: describeRules(),
      rejected: state.list.rejected.length,
      source: { ...state.source },
      digits: String(state.list.entries.at(-1).row).length,
      results: [], current: null, annulled: [], drawnAt: null,
      bannedKeys: new Set(), bannedRows: new Set()
    };
    $('s-campaign').textContent = state.session.campaign;
    $('s-prize').textContent = state.session.prize;
    $('s-detail').textContent = state.session.detail;
    $('s-winners').textContent = winners === 1 ? '1 ganhador' : winners + ' ganhadores';
    $('s-count').textContent = number.format(total);
    $('s-count-label').textContent = total === 1 ? 'participação válida' : 'participações válidas';
    $('s-auth').textContent = auth ? 'Autorização ' + auth : '';
    $('s-photo').hidden = !state.photo;
    if (state.photo) $('s-photo').src = state.photo;
    $('demo-badge').hidden = !state.source.demo;
    $('show').classList.toggle('demo', state.source.demo);
    $('setup').hidden = true;
    $('lock').hidden = true;
    $('show').hidden = false;
    fit();
    scene('intro');
  }

  function clamp(input, min, max) {
    const value = Math.min(max, Math.max(min, Math.floor(Number(input.value)) || min));
    input.value = value;
    return value;
  }

  function close() {
    const session = state.session;
    if (session?.drawnAt && !session.source.demo && !confirm('O resultado deste sorteio será apagado da tela. Voltar mesmo assim?')) return;
    state.run += 1;
    state.session = null;
    stopConfetti();
    $('show').hidden = true;
    $(locked ? 'lock' : 'setup').hidden = false;
    if (document.fullscreenElement) document.exitFullscreen();
  }

  const label = (index, session) => {
    if (index < session.winners) return session.winners > 1 ? `${index + 1}º ganhador` : 'Ganhador';
    return `${index - session.winners + 1}º suplente`;
  };
  async function countdown(run) {
    scene('countdown');
    for (const value of [3, 2, 1]) {
      const el = $('countdown');
      el.textContent = value;
      el.classList.remove('pop');
      void el.offsetWidth;
      el.classList.add('pop');
      tone(440, 0.25, 0.12);
      await wait(900);
      if (run !== state.run) return false;
    }
    return true;
  }

  function spinReel(el, target, duration, turns, run) {
    const cells = [-1, 0, 1, 2].map(() => el.appendChild(document.createElement('span')));
    const distance = turns * 10 + target;
    const start = performance.now();
    let last = -1;
    return new Promise((resolve) => {
      (function frame(now) {
        if (run !== state.run) return resolve();
        const t = Math.min(1, Math.max(0, (now - start) / duration));
        const position = distance * (1 - Math.pow(1 - t, 3));
        const base = Math.floor(position);
        const shift = position - base;
        cells.forEach((cell, i) => {
          const offset = i - 1;
          cell.textContent = (((base + offset) % 10) + 10) % 10;
          cell.style.transform = `translateY(${(offset - shift) * 200}px)`;
        });
        if (base !== last) { last = base; tone(900, 0.03, 0.025, 0, 'square'); }
        if (t < 1) return requestAnimationFrame(frame);
        el.classList.add('done');
        tone(220, 0.35, 0.18);
        resolve();
      })(start);
    });
  }

  async function reveal() {
    const session = state.session;
    const run = state.run;
    const index = session.results.length;
    const winner = session.current;
    $('annul').hidden = true;
    stopConfetti();
    if (!(await countdown(run))) return;

    scene('spin');
    $('spin-title').textContent = label(index, session);
    $('spin-meta').textContent = `${number.format(session.entries.length)} participações · sorteio pelo número do comentário`;
    const digits = String(winner.row).padStart(session.digits, '0').split('').map(Number);
    $('reels').replaceChildren();
    const spins = digits.map((digit, i) => {
      const el = $('reels').appendChild(document.createElement('div'));
      el.className = 'reel';
      const isLast = i === digits.length - 1;
      return spinReel(el, digit, 3200 + i * 1300 + (isLast ? 1200 : 0), 4 + i * 2, run);
    });
    await Promise.all(spins);
    await wait(1100);
    if (run !== state.run) return;

    $('w-title').textContent = label(index, session);
    $('w-row').textContent = winner.row;
    $('w-user').textContent = handle(winner.user);
    $('w-text').textContent = winner.text ? `“${winner.text}”` : '';
    const last = index === session.winners + session.alternates - 1;
    $('next').textContent = last ? 'Ver resultado' : 'Sortear ' + label(index + 1, session).toLowerCase();
    scene('winner');
    fanfare();
    startConfetti();
  }

  // Cada resultado é definido antes da animação, que apenas o revela.
  function drawNext() {
    const session = state.session;
    const keys = new Set([...session.bannedKeys, ...session.results.map((r) => r.key)]);
    session.current = Draw.drawOne(session.entries, { keys, rows: session.bannedRows });
    if (session.current) reveal();
    else summary();
  }

  function draw() {
    const session = state.session;
    if (!session || session.drawnAt || currentScene !== 'intro') return;
    session.drawnAt = new Date();
    audio.resume();
    drawNext();
  }

  function next() {
    const session = state.session;
    if (!session || currentScene !== 'winner' || !session.current) return;
    session.results.push(session.current);
    session.current = null;
    if (session.results.length < session.winners + session.alternates) drawNext();
    else summary();
  }

  function annul(scope) {
    const session = state.session;
    if (!session || currentScene !== 'winner' || !session.current) return;
    const entry = session.current;
    if (scope === 'comment') session.bannedRows.add(entry.row);
    else session.bannedKeys.add(entry.key);
    session.annulled.push({
      ...entry,
      position: label(session.results.length, session),
      reason: scope === 'comment' ? 'comentário não vale' : 'pessoa desclassificada'
    });
    session.current = null;
    drawNext();
  }

  function proof(session) {
    return [
      ['Data e hora', session.drawnAt.toLocaleString('pt-BR', { timeZoneName: 'short' })],
      ['Participações válidas', number.format(session.entries.length)],
      ['Critérios', `${session.criteria} (${number.format(session.rejected)} fora)`],
      ...(session.annulled.length ? [['Sorteios anulados', session.annulled.map((a) => 'comentário ' + a.row).join(', ')]] : []),
      ['Arquivo', session.source.name],
      ['SHA-256', session.source.hash],
      ...(session.auth ? [['Autorização', session.auth]] : [])
    ];
  }

  function summary() {
    const session = state.session;
    stopConfetti();
    $('r-eyebrow').textContent = session.source.demo ? 'Resultado da simulação' : 'Resultado do sorteio';
    $('r-campaign').textContent = session.campaign;
    $('r-list').replaceChildren(...session.results.map((winner, i) => {
      const item = document.createElement('li');
      const who = item.appendChild(document.createElement('div'));
      who.appendChild(document.createElement('small')).textContent = label(i, session);
      who.append(handle(winner.user));
      item.appendChild(document.createElement('b')).textContent = 'comentário ' + winner.row;
      return item;
    }));
    $('r-proof').replaceChildren(...proof(session).flatMap(([term, value]) => {
      const dt = document.createElement('dt');
      const dd = document.createElement('dd');
      dt.textContent = term;
      dd.textContent = value;
      return [dt, dd];
    }));
    $('again').hidden = !session.source.demo;
    scene('summary');
  }

  /* ---------- Arquivos de resultado ---------- */

  function save(blob, name) {
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = name;
    link.click();
    setTimeout(() => URL.revokeObjectURL(link.href), 1000);
  }

  function saveReport() {
    const session = state.session;
    const lines = [
      session.source.demo ? 'SIMULAÇÃO COM DADOS FICTÍCIOS' : 'COMPROVANTE DO SORTEIO',
      session.campaign,
      session.prize && 'Prêmio: ' + session.prize,
      '',
      ...session.results.map((w, i) => `${label(i, session)}: comentário ${w.row} · ${handle(w.user)}${w.text ? ' · ' + w.text : ''}`),
      '',
      ...session.annulled.map((a) => `Anulado (${a.position}): comentário ${a.row} · ${handle(a.user)} · ${a.reason}`),
      'O número do comentário é o número da linha na planilha.',
      'Resultado sujeito à conferência do regulamento.',
      '',
      ...proof(session).map(([term, value]) => `${term}: ${value}`)
    ].filter((line) => typeof line === 'string');
    save(new Blob([lines.join('\n')], { type: 'text/plain;charset=utf-8' }), 'comprovante-sorteio.txt');
  }

  async function saveImage() {
    const session = state.session;
    const canvas = document.createElement('canvas');
    canvas.width = 1080;
    canvas.height = 1920;
    const ctx = canvas.getContext('2d');
    const logo = document.querySelector('.stage-logo');
    await logo.decode();
    ctx.fillStyle = '#fafaf7';
    ctx.fillRect(0, 0, 1080, 1920);
    ctx.drawImage(logo, 325, 130, 430, 430 * logo.naturalHeight / logo.naturalWidth);
    ctx.fillStyle = '#1d1d1b';
    ctx.textAlign = 'center';
    const text = (value, y, size, weight = 400) => {
      ctx.font = `${weight} ${size}px Outfit, system-ui, sans-serif`;
      ctx.fillText(value, 540, y, 920);
    };
    if (session.source.demo) text('SIMULAÇÃO · DADOS FICTÍCIOS', 80, 30, 600);
    await document.fonts.load('80px Anton');
    ctx.font = '96px Anton, Impact, sans-serif';
    ctx.fillText(session.campaign.toUpperCase(), 540, 420, 920);
    text(session.prize || 'Resultado do sorteio', 490, 40, 600);
    const step = Math.min(150, 1100 / session.results.length);
    session.results.forEach((winner, i) => {
      const y = 590 + i * step;
      text(`${label(i, session)} · comentário ${winner.row}`, y, Math.min(28, step * 0.28));
      text(handle(winner.user), y + step * 0.45, Math.min(52, step * 0.4), 700);
    });
    text('Sujeito à conferência do regulamento', 1640, 24);
    proof(session).forEach(([term, value], i) => text(`${term}: ${value}`, 1690 + i * 30, 20));
    canvas.toBlob((blob) => save(blob, 'resultado-sorteio.png'));
  }

  /* ---------- Confete ---------- */

  let confettiFrame = 0;
  function stopConfetti() {
    cancelAnimationFrame(confettiFrame);
    $('confetti').getContext('2d').clearRect(0, 0, 1080, 1920);
  }

  function startConfetti() {
    const ctx = $('confetti').getContext('2d');
    const colors = ['#0a0a0a', '#3d3d3b', '#8f8f89', '#c9c3b8'];
    const pieces = Array.from({ length: 220 }, () => ({
      x: Math.random() * 1080, y: -Math.random() * 1400 - 20,
      w: 10 + Math.random() * 14, h: 18 + Math.random() * 22,
      vy: 7 + Math.random() * 9, vx: Math.random() * 4 - 2,
      angle: Math.random() * 6, spin: Math.random() * 0.24 - 0.12,
      color: colors[Math.floor(Math.random() * colors.length)]
    }));
    (function frame() {
      ctx.clearRect(0, 0, 1080, 1920);
      let alive = false;
      for (const p of pieces) {
        p.x += p.vx; p.y += p.vy; p.angle += p.spin;
        if (p.y < 1960) alive = true;
        ctx.save();
        ctx.translate(p.x, p.y);
        ctx.rotate(p.angle);
        ctx.fillStyle = p.color;
        ctx.fillRect(-p.w / 2, -p.h / 2, p.w, p.h * Math.abs(Math.cos(p.angle * 2)));
        ctx.restore();
      }
      if (alive) confettiFrame = requestAnimationFrame(frame);
    })();
  }

  /* ---------- Eventos ---------- */

  $('file').addEventListener('change', (e) => e.target.files[0] && loadFile(e.target.files[0]));
  $('demo').addEventListener('click', loadDemo);
  $('sheet').addEventListener('change', readSheet);
  ['col-user', 'col-text', 'col-date', 'has-header', 'rules', 'rule-period', 'rule-unique', 'excluded'].forEach((id) => $(id).addEventListener('change', refresh));
  $('photo').addEventListener('change', (e) => {
    if (state.photo) URL.revokeObjectURL(state.photo);
    state.photo = e.target.files[0] ? URL.createObjectURL(e.target.files[0]) : '';
  });
  $('start').addEventListener('click', open);
  $('audit').addEventListener('click', saveAudit);

  const actions = {
    draw, next, image: saveImage, report: saveReport,
    ask: () => { $('annul').hidden = false; },
    cancel: () => { $('annul').hidden = true; },
    again: () => { state.run += 1; stopConfetti(); open(); },
    annulComment: () => annul('comment'),
    annulPerson: () => annul('person')
  };
  $('stage').addEventListener('click', (e) => actions[e.target.closest('[data-action]')?.dataset.action]?.());

  addEventListener('keydown', (e) => {
    if ($('show').hidden || e.repeat) return;
    if (e.key === 'Escape') close();
    else if (e.key.toLowerCase() === 'f') {
      if (document.fullscreenElement) document.exitFullscreen();
      else $('show').requestFullscreen?.();
    } else if ([' ', 'Enter', 'ArrowRight', 'PageDown'].includes(e.key)) {
      if (e.target.closest?.('button') && e.key !== 'ArrowRight') return;
      e.preventDefault();
      if (currentScene === 'intro') draw();
      else if (currentScene === 'winner' && $('annul').hidden) next();
    }
  });

  let idleTimer;
  addEventListener('pointermove', (e) => {
    if (e.pointerType !== 'mouse') return;
    $('show').classList.remove('idle');
    clearTimeout(idleTimer);
    idleTimer = setTimeout(() => $('show').classList.add('idle'), 2000);
  });
  addEventListener('resize', fit);

  $('lock-form').addEventListener('submit', unlock);
  if (locked) {
    $('setup').hidden = true;
    $('lock').hidden = false;
  }

  // Link de teste (/?teste): abre direto na tela do sorteio, com dados fictícios.
  if (new URLSearchParams(location.search).has('teste')) {
    loadDemo();
    open();
  }
  addEventListener('beforeunload', (e) => { if (state.session?.drawnAt && !state.session.source.demo) e.preventDefault(); });
})();
