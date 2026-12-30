# Excel → Moodle

Página web que converte uma lista de formandos em Excel no CSV aceite por **Carregar utilizadores** do Moodle, criando as contas e inscrevendo-as numa disciplina. Gera também a lista para enviar emails com o YAMM (Yet Another Mail Merge).

## Usar

Abrir `index.html` num browser e seguir os passos. Não é preciso instalar nada.

O Excel é lido no próprio browser. A página não envia dados para nenhum servidor.

## Dados pessoais

Não coloque listas de formandos (Excel ou CSV) neste repositório. O `.gitignore` já exclui esses ficheiros.

## Desenvolvimento

- `logic.js`: conversão e validação
- `app.js`, `index.html`, `style.css`: interface
- `vendor/`: [SheetJS](https://sheetjs.com) 0.20.3 (Apache 2.0)

Testes: `node --test test/`
