# Gerência de Planejamento – Painel de processos (SEMED Manaus)

Página estática (GitHub Pages) que lê e grava os dados por meio de uma API em Google Apps Script.
Os dados ficam numa planilha Google privada; este repositório contém só o código.

- `index.html` – painel (mesmo layout do painel anterior), com login por pessoa.
- `config.js` – endereço da API (`window.API_URL`).
- `apps-script/Code.gs` – código da API, colado em Extensões > Apps Script da planilha.

Níveis: Visualizador (consulta), Contribuidor (inclui/edita), Gestor (+ valores e Custo Eng.), Administrador (+ usuários).
