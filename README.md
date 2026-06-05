# RE Excel ⇄ DMN

Plugin para o **Camunda Modeler** que converte entre **planilhas Excel (.xlsx)** e **tabelas de decisão DMN**, nos dois sentidos.

## O que faz

Adiciona um botão na barra de ações com um painel que faz:

### Excel → DMN (importar)

- **Escolher Excel...** lê um arquivo `.xlsx`.
- A primeira linha é tratada como **cabeçalho** (colunas); as demais como **regras**.
- Você define quantas colunas finais são **saídas** (*outputs*) — o resto vira **entradas** (*inputs*).
- O **tipo** de cada coluna (string/integer/double/boolean) é inferido pelos valores, e as células viram expressões **FEEL** válidas.
- Escolha a **hit policy**: `UNIQUE`, `FIRST`, `COLLECT`, `ANY` ou `PRIORITY`.
- O resultado pode ser **criado como uma nova aba DMN no editor** ou **salvo como `.dmn`**.

### DMN → Excel (exportar)

- Com um DMN aberto, **Exportar DMN → Excel** gera um `.xlsx` a partir da tabela de decisão (cabeçalhos + regras).

## Instalação

1. Copie a pasta `re-xlsx` para:
   ```
   %APPDATA%\camunda-modeler\resources\plugins\
   ```
   (no Windows, normalmente `C:\Users\<seu-usuário>\AppData\Roaming\camunda-modeler\resources\plugins\`)
2. Reinicie o Camunda Modeler.

## Uso

- **Importar**: clique no botão do plugin, **Escolher Excel...**, ajuste nº de saídas e hit policy, e **Criar DMN no editor** ou **Salvar .dmn**.
- **Exportar**: abra uma aba **DMN** e clique em **Exportar DMN → Excel**.

## Detalhes técnicos

- Plugin **sem etapa de build**: usa `window.react` / `window.components` / `window.plugins`.
- A leitura/escrita de `.xlsx` usa a biblioteca **[SheetJS](https://sheetjs.com)** (`window.XLSX`), embutida no `client.js`.
- O XML do DMN é gerado e lido em **JS puro** (via `DOMParser` nativo) — sem dependências de runtime extras.
- Arquivos:
  - `index.js` — manifesto do plugin.
  - `client.js` — bundle de produção (SheetJS concatenada + código do plugin).
  - `_src.js` — código-fonte legível do plugin (conversor Excel⇄DMN e UI).
  - `_vendor_xlsx.js` — cópia da SheetJS usada na concatenação.
  - `style.css` — estilos do painel.
- Compatível com o Camunda Modeler 5.x.

> **Nota sobre o build:** `client.js` é a concatenação de `_vendor_xlsx.js` + `_src.js`. Para editar o comportamento do plugin, altere o `_src.js` e gere novamente o `client.js` juntando os dois arquivos nessa ordem.
