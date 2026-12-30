// Lógica de conversão, sem dependências do browser (testada em test/logic.test.js).
(function (root) {
  'use strict';

  const FIELDS = [
    { key: 'fullname', label: 'Nome completo', aliases: ['nome completo', 'nome', 'formando', 'formanda', 'nome do formando', 'nome do a formando a', 'fullname', 'name'] },
    { key: 'firstname', label: 'Nome próprio', aliases: ['nome proprio', 'primeiro nome', 'nomes proprios', 'firstname', 'first name'] },
    { key: 'lastname', label: 'Apelido', aliases: ['apelido', 'apelidos', 'ultimo nome', 'sobrenome', 'lastname', 'last name', 'surname'] },
    { key: 'email', label: 'Email', aliases: ['email', 'e mail', 'mail', 'correio eletronico', 'correio electronico', 'endereco de email', 'endereco de e mail', 'endereco eletronico'] },
    { key: 'username', label: 'Nome de utilizador', aliases: ['username', 'utilizador', 'nome de utilizador', 'login'] },
    { key: 'course', label: 'Disciplina (nome abreviado)', aliases: ['course1', 'nome abreviado', 'nome curto', 'nome abreviado da disciplina'] },
    { key: 'group', label: 'Grupo / turma', aliases: ['grupo', 'turma', 'group1', 'group'] },
  ];

  const clean = (v) => String(v == null ? '' : v).replace(/[\u200B-\u200D\uFEFF]/g, '').replace(/\s+/g, ' ').trim();
  const stripAccents = (s) => s.normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  const normHeader = (v) => stripAccents(clean(v)).toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();

  function matchField(header) {
    const h = normHeader(header);
    const f = h && FIELDS.find((x) => x.aliases.includes(h));
    return f ? f.key : null;
  }

  // Os ficheiros têm por vezes títulos antes da tabela: escolhe, nas primeiras
  // 20 linhas, a que tem mais cabeçalhos reconhecidos.
  function detectHeaderRow(rows) {
    let best = -1, bestScore = 0;
    rows.slice(0, 20).forEach((r, i) => {
      const score = new Set((r || []).map(matchField).filter(Boolean)).size;
      if (score > bestScore) { best = i; bestScore = score; }
    });
    if (best >= 0) return best;
    const first = rows.findIndex((r) => (r || []).some((c) => clean(c)));
    return Math.max(first, 0);
  }

  function guessMapping(headers) {
    const map = {};
    FIELDS.forEach((f) => { map[f.key] = -1; });
    headers.forEach((h, i) => {
      const k = matchField(h);
      if (k && map[k] === -1) map[k] = i;
    });
    // "Nome" ao lado de "Apelido" é o nome próprio, não o nome completo.
    if (map.lastname >= 0 && map.firstname < 0 && map.fullname >= 0) map.firstname = map.fullname;
    if (map.firstname >= 0 && map.lastname >= 0) map.fullname = -1;
    return map;
  }

  function splitName(full) {
    const p = clean(full).split(' ').filter(Boolean);
    return { firstname: p[0] || '', lastname: p.slice(1).join(' ') };
  }

  const slug = (s) => stripAccents(clean(s)).toLowerCase().replace(/[^a-z0-9]/g, '');

  function makeUsername(mode, p) {
    if (mode === 'name') {
      const first = slug(p.firstname.split(' ')[0]);
      const last = slug(p.lastname.split(' ').pop() || '');
      return [first, last].filter(Boolean).join('.');
    }
    return p.email;
  }

  const EMAIL_RE = /^[^\s@,;<>"]+@[^\s@,;<>"]+\.[^\s@,;<>".]{2,}$/;

  function convert(rows, headerRow, map, opts) {
    const people = [];
    const get = (r, k) => (map[k] >= 0 ? clean(r[map[k]]) : '');
    rows.forEach((r, i) => {
      if (i <= headerRow || !r) return;
      const used = Object.values(map).filter((c) => c >= 0);
      if (!used.some((c) => clean(r[c]))) return;

      let firstname = get(r, 'firstname'), lastname = get(r, 'lastname');
      if (!firstname && !lastname) ({ firstname, lastname } = splitName(get(r, 'fullname')));
      const email = get(r, 'email').replace(/^mailto:/i, '').toLowerCase();
      const p = {
        line: i + 1, firstname, lastname, email,
        course: get(r, 'course') || clean(opts.course),
        group: get(r, 'group') || clean(opts.group),
        errors: [], warnings: [],
      };
      p.username = (get(r, 'username') || makeUsername(opts.usernameMode, p)).toLowerCase();

      if (!p.firstname) p.errors.push('Falta o nome próprio');
      if (!p.lastname) p.errors.push('Falta o apelido');
      if (!p.email) p.errors.push('Falta o email');
      else if (!EMAIL_RE.test(p.email)) p.errors.push('Email inválido');
      if (!p.username) { if (p.email) p.errors.push('Falta o nome de utilizador'); }
      else if (/[^-._@a-z0-9]/.test(p.username) && !(p.username === p.email && p.errors.length)) {
        p.errors.push('Nome de utilizador com caracteres que o Moodle não aceita');
      }
      if (!p.course) p.errors.push('Falta a disciplina');
      if (/^\d+$/.test(p.group)) p.warnings.push('O Moodle não aceita nomes de grupo só com números');
      people.push(p);
    });

    const seen = { email: new Map(), username: new Map() };
    people.forEach((p) => {
      const sameEmail = p.email && seen.email.get(p.email);
      const sameUser = p.username && seen.username.get(p.username);
      if (sameEmail) p.errors.push(`Email repetido (linha ${sameEmail})`);
      else if (sameUser) p.errors.push(`Nome de utilizador repetido (linha ${sameUser})`);
      if (p.email && !sameEmail) seen.email.set(p.email, p.line);
      if (p.username && !sameUser) seen.username.set(p.username, p.line);
    });
    return people;
  }

  function toCSV(people, opts) {
    const d = opts.delimiter || ',';
    const q = (v) => (/["\r\n,;\t]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v);
    const cols = [
      ['username', (p) => p.username], ['firstname', (p) => p.firstname],
      ['lastname', (p) => p.lastname], ['email', (p) => p.email],
    ];
    // Sem coluna "password", o Moodle gera uma e envia-a por email.
    if (opts.password) cols.push(['password', () => opts.password]);
    cols.push(['course1', (p) => p.course], ['role1', () => opts.role || 'student']);
    if (people.some((p) => p.group)) cols.push(['group1', (p) => p.group]);
    return [cols.map((c) => c[0]), ...people.map((p) => cols.map((c) => q(c[1](p))))]
      .map((r) => r.join(d)).join('\r\n') + '\r\n';
  }

  // Lista para o YAMM (Google Sheets). Cabeçalhos sem acentos, porque servem de
  // marcadores no rascunho do Gmail: {{Nome}}, {{Email}}...
  function toMailRows(people, opts) {
    const cols = [
      ['Nome', (p) => p.firstname], ['Apelido', (p) => p.lastname], ['Email', (p) => p.email],
      ['Utilizador', (p) => p.username], ['Disciplina', (p) => p.course],
    ];
    if (people.some((p) => p.group)) cols.push(['Grupo', (p) => p.group]);
    if (opts.password) cols.push(['Password', () => opts.password]);
    return [cols.map((c) => c[0]), ...people.map((p) => cols.map((c) => c[1](p)))];
  }

  const api = { FIELDS, detectHeaderRow, guessMapping, splitName, makeUsername, convert, toCSV, toMailRows };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.MoodleCSV = api;
})(typeof self !== 'undefined' ? self : this);
