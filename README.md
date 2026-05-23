# Script Básico Jurídico

Demo didática de extração jurídica em Python para aula, estudo e apresentação ao vivo.

O script abre navegadores, consulta fontes jurídicas públicas e consolida as ementas encontradas em uma planilha Excel. A ideia é mostrar, em um exemplo único, como automatizar uma coleta simples, tratar os textos retornados e organizar o resultado final para análise.

## O que o script faz

1. Abre uma grade com até 6 navegadores.
2. Consulta as fontes configuradas usando o termo de busca informado.
3. Extrai dados básicos das decisões, como tribunal, classe, processo, relator, datas, ementa e link.
4. Remove duplicidades quando o mesmo processo aparece em mais de uma fonte.
5. Gera uma planilha `.xlsx` em `resultados/`.

## Fontes consultadas

- STF
- STJ
- TJSP
- TJDFT
- LexML
- JusBrasil

Algumas fontes podem mudar layout, exigir captcha ou bloquear automações. Nesses casos, a demo tenta continuar sem travar a execução inteira.

## Pré-requisitos

- Python 3.12 ou superior.
- `uv` instalado para gerenciar o ambiente Python.
- Google Chrome instalado localmente.
- Acesso à internet.

No macOS, o Chrome deve estar disponível em:

```bash
/Applications/Google Chrome.app
```

Se a detecção automática da versão do Chrome falhar, informe manualmente a versão principal:

```bash
CHROME_VERSION_MAIN=148 uv run python demo.py --speed fast
```

## Como rodar

Instale as dependências:

```bash
uv sync
```

Execute a demo no modo padrão:

```bash
uv run python demo.py --speed fast
```

Modo apresentação, com pausas para condução em aula:

```bash
uv run python demo.py --manual --speed slow
```

Modo mais rápido, mantendo os navegadores visíveis:

```bash
uv run python demo.py --speed turbo
```

Modo headless nas fontes compatíveis:

```bash
uv run python demo.py --headless
```

No modo headless, STJ e JusBrasil continuam visíveis porque podem exibir captcha ou outros desafios anti-bot.

## Termo de busca

Por padrão, o script busca por `medicamento de alto custo`. Para pesquisar outro tema:

```bash
uv run python demo.py --termo "dano moral"
```

## Escolha de monitor

Use `--monitor` para escolher onde abrir a grade de navegadores:

```bash
uv run python demo.py --monitor secundario
uv run python demo.py --monitor principal
uv run python demo.py --monitor 2
```

Os valores do argumento são escritos sem acento porque fazem parte da interface de linha de comando.

## Abertura da planilha

Ao final da execução, o script tenta abrir a planilha gerada em um aplicativo externo.

No macOS, o modo `auto` procura Numbers, Excel, LibreOffice ou OpenOffice. Para escolher manualmente:

```bash
uv run python demo.py --planilha-app "Microsoft Excel"
uv run python demo.py --planilha-app Numbers
uv run python demo.py --planilha-app LibreOffice
```

Se nenhum aplicativo compatível for encontrado no macOS, a planilha não é aberta automaticamente para evitar preview interno.

## Arquivos gerados

Os arquivos ficam em `resultados/` e seguem este padrão:

```text
ementas_<termo_de_busca>_<data_hora>.xlsx
```

A planilha possui:

- aba `Jurisprudência`, com os registros encontrados;
- aba `Estatísticas`, com contagens por tribunal, classe processual e fonte consultada.

## Compatibilidade

- macOS: detecta telas via AppKit, abre a planilha no Numbers quando instalado e posiciona a janela via System Events.
- Windows: detecta telas via API nativa do Windows, abre a planilha no aplicativo padrão associado a `.xlsx` e tenta posicionar a janela na tela escolhida.
- Linux: usa uma área padrão de 1920x1080 para calcular a grade e abre a planilha com `xdg-open`.

## Limitações importantes

- O projeto é uma demo didática, não uma ferramenta de produção.
- A estrutura HTML dos portais pode mudar sem aviso.
- Captchas e bloqueios anti-bot podem impedir a coleta em algumas fontes.
- Os dados extraídos devem ser conferidos antes de uso acadêmico, profissional ou jurídico.
- A referência ABNT gerada é uma aproximação automática e pode exigir revisão manual.

## Para estudar o código

Comece lendo o arquivo `demo.py` nesta ordem:

1. Configurações gerais e detecção de ambiente.
2. Modelo de dados `Ementa`.
3. Funções auxiliares de limpeza e extração.
4. Classe `Demo`, que coordena navegadores, fontes e geração da planilha.
5. Métodos `extrair_*`, um para cada fonte consultada.

Essa ordem ajuda a entender primeiro a estrutura geral e depois os detalhes de cada portal.
