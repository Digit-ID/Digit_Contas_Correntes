# Conciliador de Contas (Digit)

App web que concilia contas correntes (clientes, fornecedores, salários, etc.) e descarrega um Excel conciliado.
Corre **só no navegador**: nenhum ficheiro sai do computador. Abre-se `index.html` (ou publica-se em qualquer alojamento estático).

## Estrutura
- `index.html` — a app inteira (HTML + CSS + JS), em português, inglês e espanhol.
- `vendor/` — bibliotecas e tipo de letra locais, com versão fixa (zero recursos externos):
  - `xlsx.full.min.js` — SheetJS 0.18.5 (leitura de Excel/CSV)
  - `jszip.min.js` — JSZip 3.10.1 (empacota o Excel escrito à mão em OOXML)
  - `instrument-sans-latin.woff2`, `instrument-sans-latin-ext.woff2`, `OFL.txt` — Instrument Sans (licença OFL)
- Ficheiros Python na raiz: referência histórica do motor original; a app web não os usa.

## Design
Mesmo sistema de design do "Editor de PDF" (tokens claro/escuro, Instrument Sans, botão primário azul #1C5FD4, bordas de 1 px, cantos 12/8 px, `prefers-reduced-motion`, foco azul visível).

## Excel descarregado
Construído com OOXML próprio + JSZip (sem ExcelJS):
- Linha 1: faixas coloridas por grupo (Documento, Movimento, Conciliação); linha 2: sub-cabeçalhos.
- Linhas conciliadas a verde suave, soltas a vermelho suave; bordas finas; cabeçalho e 1.ª coluna fixos; filtro automático.
- Valores numéricos reais (`0.00`) e datas reais (`dd/mm/yyyy`).
- Folha "Legenda" (explica Conciliado/Solta, colunas e cores) e, opcionalmente, folha "Índice" com ligações.

## Privacidade
Tudo é processado localmente. Nota: o script de controlo de acesso do portal Digit (se existir sessão do portal) contacta o Supabase com o email do utilizador; não envia dados de ficheiros.
