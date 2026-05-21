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

Tema customizado:

```powershell
uv run python demo.py --termo "dano moral"
```

Os arquivos gerados ficam em `resultados/`.

## Observacao

Esta demo usa Selenium e `undetected-chromedriver`, portanto depende da instalacao local do Google Chrome.

No macOS, mantenha o Google Chrome instalado em:

`/Applications/Google Chrome.app`

Se necessario, force a versao principal do Chrome:

```bash
CHROME_VERSION_MAIN=148 uv run python demo.py --speed fast
```
