# Script Basico Juridico

Demo visual de extracao juridica em Python para apresentacao ao vivo.

O script abre navegadores, consulta fontes juridicas e consolida ementas em uma planilha Excel.

## Fontes

- STF
- STJ
- TJSP
- TJDFT
- LexML
- JusBrasil

## Como rodar

```powershell
uv sync
uv run python demo.py --speed fast
```

Modo apresentacao, com pausas:

```powershell
uv run python demo.py --manual --speed slow
```

Modo mais rapido, mantendo os navegadores visiveis:

```powershell
uv run python demo.py --speed turbo
```

Modo headless nas fontes compativeis:

```powershell
uv run python demo.py --headless
```

No modo headless, STJ e JusBrasil continuam visiveis para preservar captcha/desafios anti-bot.

Tema customizado:

```powershell
uv run python demo.py --termo "dano moral"
```

Escolher onde abrir a grade de 6 navegadores:

```powershell
uv run python demo.py --monitor secundario
uv run python demo.py --monitor principal
uv run python demo.py --monitor 2
```

Ao final, no macOS, a planilha e aberta automaticamente no Numbers quando ele estiver instalado. Para sobrescrever manualmente o aplicativo externo:

```powershell
uv run python demo.py --planilha-app "Microsoft Excel"
uv run python demo.py --planilha-app Numbers
uv run python demo.py --planilha-app LibreOffice
```

No macOS, o modo `auto` tenta localizar Numbers, Excel, LibreOffice ou OpenOffice. Se nenhum deles for encontrado, a planilha nao e aberta pelo app padrao para evitar preview interno.

Os arquivos gerados ficam em `resultados/`.

## Observacao

Esta demo usa Selenium e `undetected-chromedriver`, portanto depende da instalacao local do Google Chrome.

No macOS, mantenha o Google Chrome instalado em:

`/Applications/Google Chrome.app`

Se necessario, force a versao principal do Chrome:

```bash
CHROME_VERSION_MAIN=148 uv run python demo.py --speed fast
```
