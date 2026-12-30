(function () {
  'use strict';
  const M = window.MoodleCSV;
  const $ = (id) => document.getElementById(id);
  let workbook = null, rows = [], map = {}, people = [];

  function save(blob, name) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = name;
    document.body.append(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 10000);
  }

  function showError(msg) {
    $('fileError').textContent = msg;
    $('fileError').hidden = !msg;
  }

  async function openFile(file) {
    if (!file) return;
    showError('');
    $('rest').hidden = true;
    $('filename').textContent = file.name;
    try {
      const buf = await file.arrayBuffer();
      if (/\.csv$/i.test(file.name)) {
        let text;
        try { text = new TextDecoder('utf-8', { fatal: true }).decode(buf); }
        catch { text = new TextDecoder('windows-1252').decode(buf); }
        workbook = XLSX.read(text, { type: 'string', raw: true });
      } else {
        workbook = XLSX.read(buf);
      }
    } catch (e) {
      console.error(e);
      showError('Não foi possível ler este ficheiro. Confirme que é um Excel e que não está protegido por palavra-passe.');
      return;
    }
    $('sheet').replaceChildren(...workbook.SheetNames.map((n) => new Option(n, n)));
    $('sheetWrap').hidden = workbook.SheetNames.length < 2;
    const firstFilled = workbook.SheetNames.find((n) => workbook.Sheets[n]['!ref']);
    if (!firstFilled) { showError('O ficheiro está vazio.'); return; }
    $('sheet').value = firstFilled;
    $('rest').hidden = false;
    loadSheet();
  }

  function loadSheet() {
    const ws = workbook.Sheets[$('sheet').value];
    // Começar em A1 mantém os números de linha iguais aos do Excel.
    let range;
    if (ws['!ref']) { range = XLSX.utils.decode_range(ws['!ref']); range.s = { r: 0, c: 0 }; }
    rows = range ? XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: '', blankrows: true, range }) : [];
    $('headerRow').value = M.detectHeaderRow(rows) + 1;
    loadHeaders();
  }

  const headerIndex = () => Math.max(0, (parseInt($('headerRow').value, 10) || 1) - 1);

  function loadHeaders() {
    const headers = rows[headerIndex()] || [];
    map = M.guessMapping(headers);
    const options = () => headers.map((h, i) => new Option(`${XLSX.utils.encode_col(i)}: ${String(h).trim() || '(sem título)'}`, i));
    // Disciplina e grupo ficam no passo 3: escrevem-se uma vez ou vêm de uma coluna.
    ['course', 'group'].forEach((k) => {
      const select = $('map-' + k);
      const cols = options();
      cols.forEach((o) => { o.text = 'Coluna ' + o.text; });
      select.replaceChildren(new Option(k === 'course' ? 'A mesma para todos' : 'O mesmo para todos', -1), ...cols);
      select.value = map[k];
    });
    $('mapping').replaceChildren(...M.FIELDS.filter((f) => f.key !== 'course' && f.key !== 'group').map((f) => {
      const label = document.createElement('label');
      const select = document.createElement('select');
      select.id = 'map-' + f.key;
      select.append(new Option('(não existe)', -1), ...options());
      select.value = map[f.key];
      select.addEventListener('change', () => { map[f.key] = Number(select.value); render(); });
      label.append(f.label, select);
      return label;
    }));
    render();
  }

  const typed = (k) => (map[k] >= 0 ? '' : $(k).value.trim());

  function render() {
    const fixed = $('passwordMode').value === 'fixed';
    $('passwordWrap').hidden = !fixed;
    $('delimName').textContent = $('delimiter').value === ';' ? 'ponto e vírgula' : 'vírgula';
    $('pwStep').textContent = fixed
      ? 'Em «Palavra-passe do novo utilizador», escolha a opção que a lê do ficheiro, e em «Forçar alteração da palavra-passe» escolha «Todos».'
      : 'Em «Palavra-passe do novo utilizador», escolha a opção que a cria e envia por email.';
    if (!workbook) return;

    $('courseWrap').hidden = map.course >= 0;
    $('groupWrap').hidden = map.group >= 0;
    people = M.convert(rows, headerIndex(), map, {
      course: typed('course'), group: typed('group'), usernameMode: $('usernameMode').value,
    });
    $('preview').replaceChildren(...people.map((p) => {
      const tr = document.createElement('tr');
      const notes = [...p.errors, ...p.warnings];
      tr.className = p.errors.length ? 'bad' : p.warnings.length ? 'warn' : '';
      [p.line, p.firstname, p.lastname, p.email, p.username, p.course, p.group, notes.join('; ') || 'OK'].forEach((v) => {
        const td = document.createElement('td');
        td.textContent = v;
        tr.append(td);
      });
      return tr;
    }));

    const ok = people.filter((p) => !p.errors.length).length;
    const bad = people.length - ok;
    const noPassword = fixed && !$('password').value.trim();
    let msg = `${ok} ${ok === 1 ? 'formando pronto' : 'formandos prontos'}.`;
    if (bad) msg += ` ${bad} com problemas: ${bad === 1 ? 'não entra' : 'não entram'} no CSV. Corrija no Excel e volte a escolher o ficheiro, ou ajuste as opções acima.`;
    if (noPassword) msg += ' Falta indicar a palavra-passe inicial.';
    $('summary').textContent = people.length ? msg : 'Não há formandos abaixo da linha dos cabeçalhos.';
    $('download').disabled = !ok || noPassword;
  }

  $('file').addEventListener('change', (e) => { openFile(e.target.files[0]); e.target.value = ''; });
  ['dragover', 'dragleave', 'drop'].forEach((t) => $('drop').addEventListener(t, (e) => {
    e.preventDefault();
    $('drop').classList.toggle('over', t === 'dragover');
    if (t === 'drop') openFile(e.dataTransfer.files[0]);
  }));
  $('sheet').addEventListener('change', loadSheet);
  $('headerRow').addEventListener('change', loadHeaders);
  ['course', 'group'].forEach((k) => $('map-' + k).addEventListener('change', (e) => { map[k] = Number(e.target.value); render(); }));
  ['course', 'group', 'usernameMode', 'passwordMode', 'password', 'role', 'delimiter'].forEach((id) => $(id).addEventListener('input', render));

  $('download').addEventListener('click', () => {
    const csv = M.toCSV(people.filter((p) => !p.errors.length), {
      role: $('role').value.trim(), delimiter: $('delimiter').value,
      password: $('passwordMode').value === 'fixed' ? $('password').value.trim() : '',
    });
    const name = (typed('course') || 'formandos').replace(/[^\p{L}\p{N}._-]+/gu, '_');
    save(new Blob([csv], { type: 'text/csv;charset=utf-8' }), `moodle_${name}.csv`);
  });

  $('template').addEventListener('click', () => {
    const ws = XLSX.utils.aoa_to_sheet([
      ['Nome próprio', 'Apelido', 'Email', 'Turma'],
      ['Maria', 'Exemplo', 'maria@example.com', 'Turma A'],
    ]);
    ws['!cols'] = [{ wch: 20 }, { wch: 24 }, { wch: 32 }, { wch: 14 }];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Formandos');
    save(new Blob([XLSX.write(wb, { type: 'array', bookType: 'xlsx' })]), 'modelo_formandos.xlsx');
  });
})();
