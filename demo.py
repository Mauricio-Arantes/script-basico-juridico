"""
Demo de Extração Jurídica — Apresentação Mestrado em Direito
=============================================================

Abre 5 navegadores simultaneamente, cada um buscando jurisprudência
sobre um tema em um portal diferente. Os resultados são consolidados
em uma planilha Excel com filtros.

Fontes: STF, STJ, TJDFT, LexML, JusBrasil

Uso:
    uv run python demo.py                  # modo automático (tudo em paralelo)
    uv run python demo.py --manual         # passo a passo com pausas
    uv run python demo.py --speed slow     # mais lento para narrar
    uv run python demo.py --termo "dano moral"   # outro tema de busca
"""

from __future__ import annotations

import argparse
import os
import platform
import re
import subprocess
import threading
import time
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from urllib.parse import quote_plus

import undetected_chromedriver as uc
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill


# �══════════════════════════════════════════════════════════════════
# Configurações
# ╚════════════════════════════════════════════════════════════════

PASTA_RESULTADOS = Path(__file__).parent / "resultados"
PASTA_RESULTADOS.mkdir(exist_ok=True)

# Regex que aparecem em mais de uma fonte
PROCESSO_CNJ = re.compile(r"\d{7}-\d{2}\.\d{4}\.\d\.\d{2}\.\d{4}")
DATA_BR = re.compile(r"\d{2}/\d{2}/\d{4}")

# Nomes de ícones do Material Design que poluem o texto de apps Angular
LIXO_ICONES = re.compile(
    r"\b(keyboard_double_arrow_\w+|file_copy|format_quote|arrow_drop_\w+|"
    r"view_list|picture_as_pdf|content_copy|maps_home_work|gavel|"
    r"calendar_month|visibility|expand_\w+|chevron_\w+)\b"
)

# Multiplicador de tempo para cada velocidade
VELOCIDADES = {"fast": 0.4, "normal": 1.0, "slow": 2.0}


def detectar_chrome_major() -> int | None:
    """Detecta a versao principal do Chrome instalado em Windows, macOS ou Linux."""
    valor_env = os.environ.get("CHROME_VERSION_MAIN")
    if valor_env and valor_env.isdigit():
        return int(valor_env)

    sistema = platform.system().lower()

    if sistema == "windows":
        try:
            import winreg

            for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
                try:
                    with winreg.OpenKey(hive, r"Software\Google\Chrome\BLBeacon") as chave:
                        versao, _ = winreg.QueryValueEx(chave, "version")
                except OSError:
                    continue

                match = re.search(r"(\d+)\.", str(versao))
                if match:
                    return int(match.group(1))
        except ImportError:
            pass

    candidatos: list[Path | str] = []
    if sistema == "darwin":
        candidatos.extend(
            [
                Path("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"),
                Path.home() / "Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
            ]
        )
    elif sistema == "windows":
        candidatos.extend(
            [
                Path(os.environ.get("PROGRAMFILES", "")) / "Google/Chrome/Application/chrome.exe",
                Path(os.environ.get("PROGRAMFILES(X86)", ""))
                / "Google/Chrome/Application/chrome.exe",
                Path(os.environ.get("LOCALAPPDATA", "")) / "Google/Chrome/Application/chrome.exe",
            ]
        )
    else:
        candidatos.extend(["google-chrome", "google-chrome-stable", "chromium", "chromium-browser"])

    for candidato in candidatos:
        if isinstance(candidato, Path) and not candidato.exists():
            continue
        try:
            saida = subprocess.check_output(
                [str(candidato), "--version"],
                stderr=subprocess.STDOUT,
                text=True,
                timeout=5,
            )
        except (OSError, subprocess.SubprocessError):
            continue

        match = re.search(r"(\d+)\.", saida)
        if match:
            return int(match.group(1))

    return None


def criar_chrome_options() -> uc.ChromeOptions:
    """Cria opcoes de Chrome mais portaveis para Windows/macOS."""
    opcoes = uc.ChromeOptions()
    opcoes.add_argument("--no-sandbox")
    opcoes.add_argument("--disable-infobars")
    opcoes.add_argument("--disable-dev-shm-usage")
    if platform.system().lower() == "darwin":
        chrome_mac = Path("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome")
        if chrome_mac.exists():
            opcoes.binary_location = str(chrome_mac)
    return opcoes


def abrir_chrome(opcoes: uc.ChromeOptions) -> uc.Chrome:
    """Abre Chrome usando o driver compativel com a versao local do navegador."""
    versao_chrome = detectar_chrome_major()
    if versao_chrome:
        return uc.Chrome(options=opcoes, version_main=versao_chrome)
    return uc.Chrome(options=opcoes)


def _legacy_detectar_chrome_major_windows() -> int | None:
    """Mantido apenas como referencia historica; nao usado."""
    try:
        import winreg

        for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
            try:
                with winreg.OpenKey(hive, r"Software\Google\Chrome\BLBeacon") as chave:
                    versao, _ = winreg.QueryValueEx(chave, "version")
            except OSError:
                continue

            match = re.search(r"(\d+)\.", str(versao))
            if match:
                return int(match.group(1))
    except ImportError:
        pass

    candidatos = [
        Path(os.environ.get("PROGRAMFILES", "")) / "Google/Chrome/Application/chrome.exe",
        Path(os.environ.get("PROGRAMFILES(X86)", "")) / "Google/Chrome/Application/chrome.exe",
        Path(os.environ.get("LOCALAPPDATA", "")) / "Google/Chrome/Application/chrome.exe",
    ]

    for caminho in candidatos:
        if not caminho.exists():
            continue
        try:
            saida = subprocess.check_output(
                [str(caminho), "--version"],
                stderr=subprocess.STDOUT,
                text=True,
                timeout=5,
            )
        except (OSError, subprocess.SubprocessError):
            continue

        match = re.search(r"(\d+)\.", saida)
        if match:
            return int(match.group(1))

    return None


# ╚════════════════════════════════════════════════════════════════
# Modelo de dados — cada linha do Excel
# ╚════════════════════════════════════════════════════════════════

@dataclass
class Ementa:
    fonte: str
    tribunal: str
    classe: str           # tipo processual: REsp, Agravo, Mandado de Segurança...
    processo: str         # número do processo
    relator: str
    orgao_julgador: str   # turma, plenário, câmara...
    data_julgamento: str
    data_publicacao: str
    ementa: str           # texto da ementa
    assuntos: str         # palavras-chave ou tema
    link: str
    extraido_em: str = field(default_factory=lambda: datetime.now().strftime("%Y-%m-%d %H:%M:%S"))


# ╚════════════════════════════════════════════════════════════════
# Funções auxiliares
# ╚════════════════════════════════════════════════════════════════

def limpar_texto(texto: str) -> str:
    """Remove nomes de ícones e espaços extras do texto."""
    texto = LIXO_ICONES.sub("", texto)
    return re.sub(r"\s{2,}", " ", texto).strip()


def extrair(padrao, texto) -> str:
    """Busca um padrão regex no texto e retorna o grupo 1, ou string vazia."""
    match = re.search(padrao, texto, re.IGNORECASE)
    if match:
        return match.group(1).strip().rstrip(".")
    return ""


def primeira_data(texto: str) -> str:
    """Retorna a primeira data dd/mm/aaaa encontrada no texto."""
    match = DATA_BR.search(texto)
    return match.group(0) if match else ""


# ╚════════════════════════════════════════════════════════════════
# Classe principal
# ╚════════════════════════════════════════════════════════════════

class Demo:
    def __init__(self, velocidade="normal", manual=False, termo="medicamento de alto custo"):
        self.ritmo = VELOCIDADES[velocidade]
        self.manual = manual
        self.termo = termo
        self.resultados: list[Ementa] = []
        self.lock = threading.Lock()
        self.navegadores: list[uc.Chrome] = []

    # ── Gerenciamento de navegadores ──────────────────────────────

    def abrir_navegador(self, x: int, y: int) -> uc.Chrome:
        """Abre um Chrome posicionado na coordenada (x, y) da tela."""
        opcoes = criar_chrome_options()
        navegador = abrir_chrome(opcoes)
        navegador.set_window_position(x, y)
        navegador.set_window_size(640, 500)
        self.navegadores.append(navegador)
        return navegador

    # ── Interação ─────────────────────────────────────────────────

    def digitar(self, elemento, texto: str):
        """Digita caractere por caractere (efeito visual para a apresentação)."""
        for caractere in texto:
            elemento.send_keys(caractere)
            time.sleep(0.03 * self.ritmo)

    def aguardar(self, multiplicador=1.0):
        """Pausa proporcional à velocidade escolhida."""
        time.sleep(self.ritmo * multiplicador)

    def pausar(self, mensagem: str):
        """No modo manual, espera o apresentador pressionar Enter."""
        if self.manual:
            input(f"\n>>> {mensagem} [Enter]")

    def salvar_resultados(self, novos: list[Ementa]):
        """Adiciona ementas à lista de resultados (thread-safe)."""
        with self.lock:
            self.resultados.extend(novos)
            for ementa in novos:
                processo = ementa.processo or "–"
                print(f"  [{ementa.fonte}] {processo} | {ementa.ementa[:55]}...")

    # ══════════════════════════════════════════════════════════════
    # Extratores — um por fonte
    # ══════════════════════════════════════════════════════════════

    def extrair_stf(self, navegador: uc.Chrome):
        """
        STF — Portal de Jurisprudência (Angular)
        URL direta com parâmetros de busca. Resultados renderizados em JS.
        """
        print("\n[STF] Buscando...")
        termo_url = quote_plus(self.termo)
        navegador.get(
            f"https://jurisprudencia.stf.jus.br/pages/search"
            f"?base=acordaos&pesquisa_inteiro_teor=false&sinonimo=true"
            f"&plural=true&buscaExata=true&page=1&pageSize=10"
            f"&queryString={termo_url}&sort=_score&sortBy=desc"
        )
        time.sleep(6 * self.ritmo)

        resultados = []
        try:
            WebDriverWait(navegador, 25).until(lambda d: len(d.page_source) > 10000)
            time.sleep(4)  # tempo extra para o Angular renderizar

            html = BeautifulSoup(navegador.page_source, "lxml")
            texto_pagina = limpar_texto(html.get_text("\n"))

            # O STF renderiza cada acórdão começando com "RE 123456" ou "ADI 9999"
            blocos = re.split(r"(?=\b(?:RE|ARE|ADI|ADPF|HC|MS|AG|MI|RCL)\s+\d)", texto_pagina)

            for bloco in blocos[1:9]:  # pular o primeiro (antes do 1º resultado)
                if len(bloco) < 60:
                    continue

                processo = extrair(r"((?:RE|ARE|ADI|ADPF|HC|MS|AG|MI|RCL)\s+[\d.]+)", bloco)
                classe = processo.split()[0] if processo else ""

                relator = (
                    extrair(r"(?:Rel\.?\s*Min\.?|Min\.)\s+([^\n,()]+)", bloco)
                    or extrair(r"Redator[^\n]*Min\.?\s+([^\n,.]+)", bloco)
                )

                # Identificar o órgão julgador pelo texto
                if any(x in bloco for x in ("Tribunal Pleno", "Plenário", "(TP)")):
                    orgao = "Tribunal Pleno"
                elif "Primeira Turma" in bloco or "1ª Turma" in bloco:
                    orgao = "1ª Turma"
                elif "Segunda Turma" in bloco or "2ª Turma" in bloco:
                    orgao = "2ª Turma"
                else:
                    orgao = ""

                # Data: tentar dd/mm/aaaa, senão pegar o ano entre parênteses
                data = primeira_data(bloco)
                if not data:
                    ano = extrair(r"\((\d{4})\)", bloco)
                    data = ano

                tema_match = re.search(r"Tema\s*(\d+)", bloco)
                tema = f"Tema {tema_match.group(1)}" if tema_match else ""

                resultados.append(Ementa(
                    fonte="STF", tribunal="STF", classe=classe,
                    processo=processo, relator=relator, orgao_julgador=orgao,
                    data_julgamento=data, data_publicacao="",
                    ementa=bloco[:1000], assuntos=tema,
                    link=navegador.current_url,
                ))

            if resultados:
                print(f"[STF] {len(resultados)} extraídas")
                self.salvar_resultados(resultados)
        except Exception as e:
            print(f"[STF] Erro: {e}")

    def extrair_stj(self, navegador: uc.Chrome):
        """
        STJ — Sistema SCON
        Navega até a busca, digita o termo e submete.
        Resultados em HTML estruturado com classes .itemlistadocumentos.
        """
        print("\n[STJ] Buscando...")
        navegador.get("https://scon.stj.jus.br/SCON/")
        time.sleep(5 * self.ritmo)

        resultados = []
        try:
            campo_busca = WebDriverWait(navegador, 15).until(
                EC.presence_of_element_located((By.ID, "pesquisaLivre"))
            )
            self.digitar(campo_busca, self.termo)
            campo_busca.send_keys(Keys.RETURN)
            time.sleep(8 * self.ritmo)
            WebDriverWait(navegador, 20).until(lambda d: len(d.page_source) > 50000)

            html = BeautifulSoup(navegador.page_source, "lxml")

            for item in html.select(".itemlistadocumentos")[:8]:
                colunas = item.select("[class*='col-sm-']")
                if len(colunas) < 3:
                    continue

                # Coluna de metadados (processo, ministro, datas)
                processo = ""
                classe = ""
                relator = ""
                data_decisao = ""
                data_publicacao = ""

                for div in colunas[1].select("div"):
                    texto = div.get_text(strip=True)
                    if re.match(r"(REsp|AgInt|AREsp|HC|RMS|EDcl|CC|AgRg|RHC)", texto):
                        processo = texto
                        match_classe = re.match(r"([A-Za-z\s]+)", texto)
                        classe = match_classe.group(1).strip() if match_classe else ""
                    elif texto.startswith("Ministr"):
                        relator = texto.replace("Ministro ", "Min. ").replace("Ministra ", "Min. ")[:80]
                    elif "Decisão:" in texto:
                        data_decisao = primeira_data(texto)
                    elif texto.startswith("DJe") or texto.startswith("DJEN"):
                        data_publicacao = primeira_data(texto)

                # Coluna da ementa
                indicador_el = colunas[2].select_one("[class*='indica']")
                indicador = indicador_el.get_text(strip=True) if indicador_el else ""

                ementa_el = colunas[2].select_one(".clsEmentaCompleta") or colunas[2].select_one(".clsResumoEmenta")
                ementa = (ementa_el.get_text(" ", strip=True) if ementa_el else colunas[2].get_text(" ", strip=True))[:1200]

                # Link para o documento completo
                link_el = item.select_one("a[href*='doc.jsp']")
                link = f"https://scon.stj.jus.br{link_el['href']}" if link_el and link_el.get("href") else navegador.current_url

                if len(ementa) > 30:
                    resultados.append(Ementa(
                        fonte="STJ", tribunal="STJ", classe=classe,
                        processo=processo, relator=relator, orgao_julgador="",
                        data_julgamento=data_decisao, data_publicacao=data_publicacao,
                        ementa=ementa, assuntos=indicador,
                        link=link,
                    ))

            if resultados:
                print(f"[STJ] {len(resultados)} extraídas")
                self.salvar_resultados(resultados)
        except Exception as e:
            print(f"[STJ] Erro: {e}")

    def extrair_tjdft(self, navegador: uc.Chrome):
        """
        TJDFT — JurisDF (sistema Angular novo)
        Digita o termo no campo de busca. Resultados em blocos com separadores
        de texto: Processo, Relator, Turma, Data, Ementa.
        """
        print("\n[TJDFT] Buscando...")
        navegador.get("https://jurisdf.tjdft.jus.br/")
        time.sleep(5 * self.ritmo)

        resultados = []
        try:
            campo_busca = WebDriverWait(navegador, 15).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, "input[name='textoPesquisa']"))
            )
            self.digitar(campo_busca, self.termo)
            campo_busca.send_keys(Keys.RETURN)
            time.sleep(8 * self.ritmo)
            WebDriverWait(navegador, 20).until(lambda d: len(d.page_source) > 50000)
            time.sleep(2)

            html = BeautifulSoup(navegador.page_source, "lxml")
            processos_vistos = set()

            # Encontrar divs que contenham número de processo CNJ
            for div in html.select("div"):
                texto_bruto = div.get_text("|||", strip=True)
                if not PROCESSO_CNJ.search(texto_bruto):
                    continue
                if not (200 < len(texto_bruto) < 2500):
                    continue

                partes = [p.strip() for p in texto_bruto.split("|||") if p.strip()]
                if len(partes) < 8:
                    continue

                # Extrair campos estruturados das partes
                processo = ""
                relator = ""
                turma = ""
                data_julgamento = ""
                data_publicacao = ""
                partes_ementa = []

                for parte in partes:
                    if PROCESSO_CNJ.match(parte):
                        processo = parte
                    elif parte.startswith("Relator"):
                        relator = parte.replace("Relator(a)", "").replace("Relator", "").strip()
                    elif any(x in parte.upper() for x in ("TURMA", "CÂMARA", "CONSELHO")):
                        turma = parte
                    elif re.match(r"\d{2}/\d{2}/\d{4}$", parte) and not data_julgamento:
                        data_julgamento = parte
                    elif parte.startswith("Publicado"):
                        match_data = DATA_BR.search(parte)
                        if match_data:
                            data_publicacao = match_data.group(0)
                    elif len(parte) > 60 and not LIXO_ICONES.search(parte):
                        partes_ementa.append(parte)

                # Pular duplicatas
                if not processo or processo in processos_vistos:
                    continue
                processos_vistos.add(processo)

                resultados.append(Ementa(
                    fonte="TJDFT", tribunal="TJDFT", classe="Acórdão",
                    processo=processo, relator=relator, orgao_julgador=turma,
                    data_julgamento=data_julgamento, data_publicacao=data_publicacao,
                    ementa=" ".join(partes_ementa)[:1200], assuntos="",
                    link=navegador.current_url,
                ))
                if len(resultados) >= 8:
                    break

            if resultados:
                print(f"[TJDFT] {len(resultados)} extraídas")
                self.salvar_resultados(resultados)
        except Exception as e:
            print(f"[TJDFT] Erro: {e}")

    def extrair_lexml(self, navegador: uc.Chrome):
        """
        LexML — Repositório do Senado Federal
        URL direta com parâmetros. Resultados em divs .docHit com labels
        estruturados: Autoridade, Título, Data, Ementa, Assuntos.
        """
        print("\n[LexML] Buscando...")
        termo_url = quote_plus(self.termo)
        navegador.get(f"https://www.lexml.gov.br/busca/search?keyword={termo_url}&f1-tipoDocumento=Jurisprud%C3%AAncia")
        time.sleep(6 * self.ritmo)

        # Mapa para abreviar nomes de tribunais
        ABREVIACAO_TRIBUNAL = {
            "Distrito Federal": "TJDFT", "São Paulo": "TJSP",
            "Minas": "TJMG", "Superior Tribunal": "STJ", "Supremo": "STF",
        }

        resultados = []
        try:
            WebDriverWait(navegador, 20).until(lambda d: len(d.page_source) > 20000)
            html = BeautifulSoup(navegador.page_source, "lxml")

            for item in html.select(".docHit")[:10]:
                partes = [p.strip() for p in item.get_text("|||", strip=True).split("|||") if p.strip()]

                # Percorrer labels e valores
                tribunal = ""
                orgao = ""
                titulo = ""
                data = ""
                assuntos = ""
                link = navegador.current_url
                partes_ementa = []

                i = 0
                while i < len(partes):
                    p = partes[i]

                    if p == "Autoridade" and i + 1 < len(partes):
                        i += 1
                        autoridade = partes[i]
                        # Separar tribunal e órgão: "Tribunal de Justiça... . 4ª Turma Cível"
                        parte_tribunal, _, parte_orgao = autoridade.rpartition(".")
                        orgao = parte_orgao.strip()
                        # Abreviar o nome do tribunal
                        nome_completo = parte_tribunal or autoridade
                        tribunal = next(
                            (sigla for chave, sigla in ABREVIACAO_TRIBUNAL.items() if chave in nome_completo),
                            nome_completo[:12]
                        )
                        # TRF com número
                        if "Regional Federal" in nome_completo:
                            num = re.search(r"(\d)", nome_completo)
                            tribunal = f"TRF{num.group(1)}" if num else "TRF"

                    elif p == "Título" and i + 1 < len(partes):
                        i += 1
                        titulo = partes[i]

                    elif p == "Data" and i + 1 < len(partes):
                        i += 1
                        data = partes[i]

                    elif p == "URN" and i + 1 < len(partes):
                        i += 1
                        link = partes[i]

                    elif p == "Assuntos" and i + 1 < len(partes):
                        i += 1
                        assuntos = partes[i][:200]

                    elif p in ("Localidade", "Adicionar", "mais", "menos [x]", "...", "Ementa"):
                        if p == "Localidade":
                            i += 1  # pular o valor da localidade

                    elif len(p) > 30 and p != titulo:
                        partes_ementa.append(p)

                    i += 1

                # Extrair processo do título
                match_proc = re.search(r"Processo\s*n[ºo]?\s*(\S+)", titulo)
                processo = match_proc.group(1) if match_proc else titulo

                ementa = re.sub(r"\s*URN\s*urn:.*", "", " ".join(partes_ementa))[:1200]

                if len(ementa) > 30:
                    resultados.append(Ementa(
                        fonte="LexML", tribunal=tribunal or "Diversos", classe="Acórdão",
                        processo=processo, relator="", orgao_julgador=orgao,
                        data_julgamento=data, data_publicacao="",
                        ementa=ementa, assuntos=assuntos,
                        link=link,
                    ))

            if resultados:
                print(f"[LexML] {len(resultados)} extraídas")
                self.salvar_resultados(resultados)
        except Exception as e:
            print(f"[LexML] Erro: {e}")

    def extrair_jusbrasil(self, navegador: uc.Chrome):
        """
        JusBrasil — Agregador privado
        URL direta de busca. Cloudflare bypassado pelo undetected-chromedriver.
        Dados limitados (processo mascarado), mas traz tribunal e classe.
        """
        print("\n[JusBrasil] Buscando...")
        termo_url = quote_plus(self.termo)
        navegador.get(f"https://www.jusbrasil.com.br/jurisprudencia/busca?q={termo_url}")
        time.sleep(6 * self.ritmo)

        resultados = []
        try:
            WebDriverWait(navegador, 30).until(
                lambda d: "jusbrasil" in d.title.lower() or len(d.page_source) > 15000
            )
            time.sleep(3)

            html = BeautifulSoup(navegador.page_source, "lxml")

            # Tentar vários seletores (JusBrasil muda o layout frequentemente)
            cards = html.select("[data-testid*='result'], article, [class*='SearchResult'], [class*='ResultItem']")
            if not cards:
                cards = [el for el in html.select("[class*='card'],[class*='result']")
                         if len(el.get_text(strip=True)) > 80]

            for card in cards[:8]:
                texto = card.get_text("\n", strip=True)
                if len(texto) < 50:
                    continue

                tribunal = extrair(r"(TJ-?\w{2}|STJ|STF|TRF-?\d|TRT-?\d+)", texto).replace("-", "")
                classe = extrair(
                    r"(Agravo de Instrumento|Apela[çc][ãa]o C[íi]vel|Mandado de Seguran[çc]a|"
                    r"Recurso (?:Especial|Extraordin[áa]rio)|Habeas Corpus|"
                    r"Agravo (?:Regimental|Interno)|AGRAVO DE INSTRUMENTO)", texto
                )

                link_el = card.select_one("a[href*='jurisprudencia']") or card.select_one("a[href]")
                link = navegador.current_url
                if link_el and link_el.get("href"):
                    href = link_el["href"]
                    link = href if href.startswith("http") else f"https://www.jusbrasil.com.br{href}"

                resultados.append(Ementa(
                    fonte="JusBrasil", tribunal=tribunal, classe=classe,
                    processo="", relator="", orgao_julgador="",
                    data_julgamento=primeira_data(texto), data_publicacao="",
                    ementa=texto[:800], assuntos="",
                    link=link,
                ))

            if resultados:
                print(f"[JusBrasil] {len(resultados)} extraídas")
                self.salvar_resultados(resultados)
        except Exception as e:
            print(f"[JusBrasil] Erro: {e}")

    def extrair_tjsp_eproc(self, navegador: uc.Chrome):
        """
        TJSP — eproc (novo sistema, substituindo e-SAJ)
        Navega visualmente no browser E faz extração via HTTP direto (sem depender do JS).
        O eproc aceita POST sem sessão/cookie — funciona como API.
        """
        print("\n[TJSP eproc] Buscando...")
        import urllib.request
        import urllib.parse

        # Navegar no browser para efeito visual
        navegador.get("https://eproc1g.tjsp.jus.br/eproc/externo_controlador.php?acao=jurisprudencia@jurisprudencia/pesquisar")
        time.sleep(3 * self.ritmo)

        # Extrair via HTTP direto (mais confiável que depender do JS do browser)
        resultados = []
        try:
            url = "https://eproc1g.tjsp.jus.br/eproc/externo_controlador.php?acao=jurisprudencia@jurisprudencia/listar_resultados"
            corpo = urllib.parse.urlencode({
                "txtPesquisa": self.termo,
                "selOrigem[]": "5",  # 5 = Segundo Grau
                "chkAgruparResultados": "on",
                "rdoCampo": "I",     # I = Inteiro teor
                "txtProcesso": "",
                "dtDecisaoInicio": "",
                "dtDecisaoFim": "",
                "dtPublicacaoInicio": "",
                "dtPublicacaoFim": "",
            }).encode()

            req = urllib.request.Request(url, data=corpo, headers={
                "Content-Type": "application/x-www-form-urlencoded",
                "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
            })
            resp = urllib.request.urlopen(req, timeout=25)
            html_bytes = resp.read()
            html_text = html_bytes.decode("latin-1")

            # Atualizar o browser para mostrar os resultados
            navegador.get(url.replace("listar_resultados", "pesquisar"))
            time.sleep(2)

            soup = BeautifulSoup(html_text, "lxml")
            processos_vistos = set()

            # Encontrar blocos de resultado — cada ementa está em divs com texto substancial
            # O eproc estrutura: número do processo, relator, órgão, data, ementa
            divs = soup.select("div")
            for div in divs:
                text = div.get_text("|||", strip=True)
                if not PROCESSO_CNJ.search(text):
                    continue
                if not (200 < len(text) < 4000):
                    continue

                partes = [p.strip() for p in text.split("|||") if p.strip()]
                if len(partes) < 5:
                    continue

                processo = ""
                relator = ""
                orgao = ""
                data_julg = ""
                ementa_parts = []

                for parte in partes:
                    if PROCESSO_CNJ.match(parte):
                        processo = parte
                    elif parte.lower().startswith("relator"):
                        relator = re.sub(r"^Relator[a(]?\)?[:\s]*", "", parte, flags=re.IGNORECASE).strip()
                    elif any(x in parte.upper() for x in ("TURMA", "CÂMARA", "SEÇÃO", "COLENDA")):
                        orgao = parte
                    elif re.match(r"\d{2}/\d{2}/\d{4}$", parte) and not data_julg:
                        data_julg = parte
                    elif len(parte) > 80 and not LIXO_ICONES.search(parte):
                        ementa_parts.append(parte)

                if not processo or processo in processos_vistos:
                    continue
                processos_vistos.add(processo)

                ementa = " ".join(ementa_parts)[:1200]
                if len(ementa) < 30:
                    continue

                resultados.append(Ementa(
                    fonte="TJSP eproc", tribunal="TJSP", classe="Acórdão",
                    processo=processo, relator=relator, orgao_julgador=orgao,
                    data_julgamento=data_julg, data_publicacao="",
                    ementa=ementa, assuntos="",
                    link=f"https://eproc1g.tjsp.jus.br/eproc/externo_controlador.php?acao=jurisprudencia@jurisprudencia/pesquisar",
                ))
                if len(resultados) >= 10:
                    break

            if resultados:
                print(f"[TJSP eproc] {len(resultados)} extraídas")
                self.salvar_resultados(resultados)
            else:
                print("[TJSP eproc] Sem resultados")
        except Exception as e:
            print(f"[TJSP eproc] Erro: {e}")

    # ══════════════════════════════════════════════════════════════
    # Pós-processamento: fusão de duplicatas entre fontes
    # ══════════════════════════════════════════════════════════════

    def _consolidar(self) -> list[dict]:
        """
        Funde ementas que aparecem em mais de uma fonte (mesmo processo).
        O resultado enriquecido agrega dados de todas as fontes:
        - campos vazios são preenchidos pela outra fonte
        - fontes e links são concatenados
        """
        agrupado: dict[str, dict] = {}

        for r in self.resultados:
            # Chave de deduplicação: processo normalizado (sem espaços/pontos extras)
            chave = re.sub(r"[\s.]+", "", r.processo).lower() if r.processo else None

            if not chave or chave not in agrupado:
                # Primeira vez que aparece — ou sem processo (não deduplicável)
                id_unico = chave or f"_sem_proc_{id(r)}"
                agrupado[id_unico] = {
                    "fontes": [r.fonte],
                    "tribunal": r.tribunal,
                    "classe": r.classe,
                    "processo": r.processo,
                    "relator": r.relator,
                    "orgao_julgador": r.orgao_julgador,
                    "data_julgamento": r.data_julgamento,
                    "data_publicacao": r.data_publicacao,
                    "ementa": r.ementa,
                    "assuntos": r.assuntos,
                    "links": [r.link],
                }
            else:
                # Já existe — enriquecer com dados da outra fonte
                existente = agrupado[chave]
                existente["fontes"].append(r.fonte)
                existente["links"].append(r.link)
                # Preencher campos vazios com dados da nova fonte
                for campo in ("tribunal", "classe", "relator", "orgao_julgador",
                              "data_julgamento", "data_publicacao", "assuntos"):
                    if not existente[campo] and getattr(r, campo):
                        existente[campo] = getattr(r, campo)
                # Ementa: manter a mais longa
                if len(r.ementa) > len(existente["ementa"]):
                    existente["ementa"] = r.ementa

        return list(agrupado.values())

    def _citacao_abnt(self, item: dict) -> str:
        """Gera referência no formato ABNT para jurisprudência."""
        tribunal = item["tribunal"] or "Brasil"
        classe = item["classe"] or ""
        processo = item["processo"] or ""
        relator = item["relator"]
        data = item["data_julgamento"] or item["data_publicacao"] or ""

        # Formato: BRASIL. Tribunal. Classe Processo. Relator: Nome. Data.
        partes = ["BRASIL"]
        if tribunal:
            partes.append(tribunal)
        if classe or processo:
            partes.append(f"{classe} {processo}".strip())
        if relator:
            partes.append(f"Rel. {relator}")
        if data:
            partes.append(data)

        return ". ".join(partes) + "."

    # ══════════════════════════════════════════════════════════════
    # Geração do Excel
    # ══════════════════════════════════════════════════════════════

    def gerar_excel(self) -> Path:
        """Cria planilha com 3 abas: Dados, Estatísticas e Metodologia."""
        from openpyxl.utils import get_column_letter

        itens = self._consolidar()
        planilha = Workbook()

        # ── Aba 1: Dados ──────────────────────────────────────────
        aba = planilha.active
        aba.title = "Jurisprudência"

        colunas = [
            "Fontes", "Tribunal", "Classe", "Processo", "Relator",
            "Órgão Julgador", "Data Julgamento", "Data Publicação",
            "Ementa", "Assuntos", "Citação ABNT", "Links",
        ]

        cor_cabecalho = PatternFill(start_color="1A2744", end_color="1A2744", fill_type="solid")
        fonte_cabecalho = Font(bold=True, color="FFFFFF", size=11)

        for col, nome in enumerate(colunas, 1):
            celula = aba.cell(1, col, nome)
            celula.font = fonte_cabecalho
            celula.fill = cor_cabecalho
            celula.alignment = Alignment(horizontal="center")

        for linha, item in enumerate(itens, 2):
            fontes_str = " + ".join(sorted(set(item["fontes"])))
            links_str = "\n".join(dict.fromkeys(item["links"]))  # preservar ordem, sem duplicatas
            citacao = self._citacao_abnt(item)

            valores = [
                fontes_str, item["tribunal"], item["classe"],
                item["processo"], item["relator"], item["orgao_julgador"],
                item["data_julgamento"], item["data_publicacao"],
                item["ementa"][:2000], item["assuntos"],
                citacao, links_str,
            ]
            for col, valor in enumerate(valores, 1):
                celula = aba.cell(linha, col, valor.strip() if valor else "")
                # Hyperlink no primeiro link
                if col == 12 and item["links"] and item["links"][0].startswith("http"):
                    celula.hyperlink = item["links"][0]
                    celula.font = Font(color="0563C1", underline="single")

        larguras = [18, 10, 22, 28, 28, 20, 14, 14, 90, 40, 50, 55]
        for i, largura in enumerate(larguras):
            aba.column_dimensions[chr(65 + i)].width = largura

        for linha in aba.iter_rows(min_row=2, max_row=aba.max_row, min_col=9, max_col=12):
            for celula in linha:
                celula.alignment = Alignment(wrap_text=True, vertical="top")

        aba.auto_filter.ref = f"A1:L{len(itens) + 1}"

        # ── Aba 2: Estatísticas ───────────────────────────────────
        stats = planilha.create_sheet("Estatísticas")
        stats.column_dimensions["A"].width = 25
        stats.column_dimensions["B"].width = 15

        estatisticas = [
            ("Termo de busca", self.termo),
            ("Data da coleta", datetime.now().strftime("%d/%m/%Y %H:%M")),
            ("Total de decisões únicas", str(len(itens))),
            ("Total de registros brutos", str(len(self.resultados))),
            ("Registros enriquecidos (multi-fonte)", str(sum(1 for i in itens if len(i["fontes"]) > 1))),
            ("", ""),
            ("POR TRIBUNAL", "Qtd"),
        ]

        # Contagem por tribunal
        tribunais: dict[str, int] = {}
        for item in itens:
            t = item["tribunal"] or "(não identificado)"
            tribunais[t] = tribunais.get(t, 0) + 1
        for t, qtd in sorted(tribunais.items(), key=lambda x: -x[1]):
            estatisticas.append((t, str(qtd)))

        estatisticas.append(("", ""))
        estatisticas.append(("POR CLASSE PROCESSUAL", "Qtd"))
        classes: dict[str, int] = {}
        for item in itens:
            c = item["classe"] or "(não identificada)"
            classes[c] = classes.get(c, 0) + 1
        for c, qtd in sorted(classes.items(), key=lambda x: -x[1]):
            estatisticas.append((c, str(qtd)))

        estatisticas.append(("", ""))
        estatisticas.append(("POR FONTE CONSULTADA", "Registros"))
        fontes_count: dict[str, int] = {}
        for r in self.resultados:
            fontes_count[r.fonte] = fontes_count.get(r.fonte, 0) + 1
        for f, qtd in sorted(fontes_count.items(), key=lambda x: -x[1]):
            estatisticas.append((f, str(qtd)))

        for linha, (rotulo, valor) in enumerate(estatisticas, 1):
            stats.cell(linha, 1, rotulo)
            stats.cell(linha, 2, valor)
            if rotulo and rotulo.isupper():
                stats.cell(linha, 1).font = Font(bold=True)
                stats.cell(linha, 2).font = Font(bold=True)


        # ── Salvar ────────────────────────────────────────────────
        slug = re.sub(r"[^a-z0-9]+", "_", self.termo.lower()).strip("_")
        caminho = PASTA_RESULTADOS / f"ementas_{slug}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        planilha.save(caminho)
        return caminho

    # ══════════════════════════════════════════════════════════════
    # Orquestração da demo
    # ══════════════════════════════════════════════════════════════

    def executar(self):
        print("=" * 60)
        print(f'  DEMO: Extração Jurídica — "{self.termo}"')
        print("  Fontes: STF · STJ · TJSP · TJDFT · LexML · JusBrasil")
        print("=" * 60)

        self.pausar("Abrir os 6 navegadores?")

        # Posições em grade 3x2
        posicoes = [(0, 0), (650, 0), (1300, 0), (0, 540), (650, 540), (1300, 540)]
        navegadores = []
        for i, (x, y) in enumerate(posicoes):
            navegadores.append(self.abrir_navegador(x, y))
            print(f"  Navegador {i + 1}/6")
            time.sleep(2)

        fontes = [
            ("STF", self.extrair_stf, navegadores[0]),
            ("STJ", self.extrair_stj, navegadores[1]),
            ("TJSP", self.extrair_tjsp_eproc, navegadores[2]),
            ("TJDFT", self.extrair_tjdft, navegadores[3]),
            ("LexML", self.extrair_lexml, navegadores[4]),
            ("JusBrasil", self.extrair_jusbrasil, navegadores[5]),
        ]

        if self.manual:
            # Modo manual: uma fonte por vez, Excel atualizado a cada passo
            self.pausar("Iniciar buscas?")
            for nome, funcao, navegador in fontes:
                self.pausar(f"Buscar em {nome}?")
                thread = threading.Thread(target=funcao, args=(navegador,))
                thread.start()
                thread.join(timeout=120)
                print(f"  Parcial: {len(self.resultados)} ementas")
                if self.resultados:
                    caminho = self.gerar_excel()
                    print(f"  Excel atualizado: {caminho.name}")
                    os.startfile(caminho)
        else:
            # Modo automático: todas em paralelo
            print("\n  Buscando em paralelo...")
            threads = []
            for _, funcao, navegador in fontes:
                thread = threading.Thread(target=funcao, args=(navegador,))
                threads.append(thread)
                thread.start()
                time.sleep(0.5)
            for thread in threads:
                thread.join(timeout=120)

        # Resumo final
        print(f"\n{'=' * 60}")
        print(f"  {len(self.resultados)} ementas de {len(set(r.fonte for r in self.resultados))} fontes")
        for fonte in sorted(set(r.fonte for r in self.resultados)):
            total = sum(1 for r in self.resultados if r.fonte == fonte)
            print(f"    {fonte}: {total}")
        print("=" * 60)

        # Excel final
        self.pausar("Gerar Excel final?")
        caminho = None
        if self.resultados:
            caminho = self.gerar_excel()
            print(f"\n  Arquivo: {caminho}")
            os.startfile(caminho)

        # Encerramento
        self.pausar("Fechar navegadores?")
        if not self.manual:
            time.sleep(5)
        for navegador in self.navegadores:
            try:
                navegador.quit()
            except Exception:
                pass
        print("\n  Demo finalizada.")
        return caminho


# ══════════════════════════════════════════════════════════════════
# Ponto de entrada
# ══════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    # Evitar spam de OSError no Windows ao fechar Chrome
    uc.Chrome.__del__ = lambda self: None

    parser = argparse.ArgumentParser(description="Demo de extração jurídica ao vivo")
    parser.add_argument("--speed", choices=["fast", "normal", "slow"], default="normal",
                        help="Velocidade da demo")
    parser.add_argument("--manual", action="store_true",
                        help="Modo passo a passo com pausas")
    parser.add_argument("--termo", default="medicamento de alto custo",
                        help="Termo de busca jurídica")
    args = parser.parse_args()

    Demo(args.speed, args.manual, args.termo).executar()
