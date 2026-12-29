# Painel de ficha de RPG

Site que transforma uma planilha do Excel em um painel de jogo (estilo D&D 3.5), com ataques, rolagem de dados, dano e cura, itens, habilidades de classe e talentos. Funciona no computador e no celular.

## Como usar

1. Na página, baixe a planilha de exemplo (ou use `modelo-ficha.xlsx`).
2. Preencha as células amarelas e salve em `.xlsx`.
3. Envie a planilha na página.

## Como rodar em localhost

Windows: instale o Python e clique duas vezes em `iniciar.bat`.

Mac ou Linux:

```bash
python3 -m http.server 8000
```

Abra http://localhost:8000. No celular, no mesmo Wi-Fi, use `http://IP-DO-COMPUTADOR:8000`.

## Arquivos

| Arquivo | O que faz |
| --- | --- |
| `index.html` | página e estilos |
| `app.js` | leitura da planilha e regras do painel |
| `modelo.js` | planilha de exemplo usada no botão de download |
| `modelo-ficha.xlsx` | planilha de exemplo |
| `exceljs.min.js` | biblioteca [ExcelJS](https://github.com/exceljs/exceljs) (licença MIT), usada sem internet |
