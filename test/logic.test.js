const test = require('node:test');
const assert = require('node:assert');
const M = require('../logic.js');
const opts = { course: 'PT01', group: '', usernameMode: 'email' };

test('deteta cabeçalhos depois de um título', () => {
  assert.equal(M.detectHeaderRow([['Formação 2027'], [], ['Nome', 'E-mail'], ['A B', 'a@b.pt']]), 2);
});

test('"Nome" com "Apelido" é nome próprio', () => {
  const m = M.guessMapping(['Nome', 'Apelido', 'Correio eletrónico']);
  assert.deepEqual([m.firstname, m.lastname, m.fullname, m.email], [0, 1, -1, 2]);
});

test('converte, com acentos e linhas vazias', () => {
  const rows = [['Nome', 'Email'], ['  João  da Silva ', 'Joao@Ex.PT '], ['', '']];
  const p = M.convert(rows, 0, M.guessMapping(rows[0]), opts);
  assert.equal(p.length, 1);
  assert.deepEqual(p[0].errors, []);
  assert.equal(M.toCSV(p, { password: 'X1' }), 'username,firstname,lastname,email,password,course1,role1\r\njoao@ex.pt,João,da Silva,joao@ex.pt,X1,PT01,student\r\n');
});

test('assinala erros e repetidos', () => {
  const rows = [['Nome', 'Email'], ['Ana Sá', 'a@x.pt'], ['Ana Sá', 'A@x.pt'], ['Rui', 'mau'], ['Eva Paz', 'e+1@x.pt']];
  const p = M.convert(rows, 0, M.guessMapping(rows[0]), opts);
  assert.deepEqual(p.map((x) => x.errors), [[], ['Email repetido (linha 2)'], ['Falta o apelido', 'Email inválido'],
    ['Nome de utilizador com caracteres que o Moodle não aceita']]);
});

test('nome.apelido sem acentos', () => {
  assert.equal(M.makeUsername('name', { firstname: 'João Pedro', lastname: 'da Conceição' }), 'joao.conceicao');
});

test('exige disciplina; aspas, grupo e palavra-passe no CSV', () => {
  const rows = [['Nome', 'Email', 'Turma'], ['Ana Sá', 'a@x.pt', 'T1, "noite"']];
  const m = M.guessMapping(rows[0]);
  assert.deepEqual(M.convert(rows, 0, m, { ...opts, course: '' })[0].errors, ['Falta a disciplina']);
  const csv = M.toCSV(M.convert(rows, 0, m, opts), { password: 'Xy;1', delimiter: ';' });
  assert.equal(csv.split('\r\n')[1], 'a@x.pt;Ana;Sá;a@x.pt;"Xy;1";PT01;student;"T1, ""noite"""');
});

test('lista para o YAMM com os campos da APP', () => {
  const rows = [['Nome', 'Email'], ['Ana Maria Sá', 'a@x.pt']];
  const p = M.convert(rows, 0, M.guessMapping(rows[0]), opts);
  assert.deepEqual(M.toMailRows(p, { courseName: 'Escrita Criativa', password: 'X1', link: 'https://m.pt' }), [
    ['name', 'email', 'coursename', 'username', 'password', 'link'],
    ['Ana Maria Sá', 'a@x.pt', 'Escrita Criativa', 'a@x.pt', 'X1', 'https://m.pt']]);
  assert.deepEqual(M.toMailRows(p, { password: 'X1' })[1], ['Ana Maria Sá', 'a@x.pt', 'PT01', 'a@x.pt', 'X1', '']);
});
