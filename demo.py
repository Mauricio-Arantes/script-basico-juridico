"""
Demo de extração jurídica para aula e apresentação ao vivo.

O script abre até seis navegadores, consulta fontes jurídicas públicas
e consolida as ementas encontradas em uma planilha Excel.

Fontes consultadas: STF, STJ, TJSP, TJDFT, LexML e JusBrasil.

Exemplos:
    uv run python demo.py                         # execução padrão
    uv run python demo.py --manual                # passo a passo com pausas
    uv run python demo.py --speed slow            # ritmo mais lento
    uv run python demo.py --speed turbo           # ritmo mais rápido
    uv run python demo.py --headless              # headless nas fontes compatíveis
    uv run python demo.py --termo "dano moral"    # outro termo de busca
"""

from __future__ import annotations

import argparse
import json
import os
import platform
import re
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
import time
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from urllib.parse import quote_plus

import undetected_chromedriver as uc
from selenium import webdriver
from selenium.common.exceptions import TimeoutException, WebDriverException
from selenium.webdriver.chrome.options import Options as SeleniumChromeOptions
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill


# Configurações gerais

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
VELOCIDADES = {"turbo": 0.15, "fast": 0.4, "normal": 1.0, "slow": 2.0}
APLICATIVOS_PLANILHA_MACOS = ("Numbers", "Microsoft Excel", "LibreOffice", "OpenOffice")
TIMEOUT_FONTE_SEGUNDOS = 120
FONTES_VISIVEIS_NO_HEADLESS = {"STJ", "JusBrasil"}


@dataclass(frozen=True)
class AreaExibicao:
    nome: str
    x: int
    y: int
    largura: int
    altura: int
    principal: bool = False


@dataclass(frozen=True)
class JanelaNavegador:
    x: int
    y: int
    largura: int
    altura: int


# Modelo de dados: cada instância vira uma linha na planilha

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


# Classe principal

class Demo:
    def __init__(
        self,
        velocidade="normal",
        manual=False,
        termo="medicamento de alto custo",
        monitor="secundario",
        planilha_app="auto",
        headless=False,
    ):
        self.ritmo = VELOCIDADES[velocidade]
        self.velocidade = velocidade
        self.manual = manual
        self.termo = termo
        self.monitor = monitor
        self.planilha_app = planilha_app
        self.headless = headless
        self.resultados: list[Ementa] = []
        self.lock = threading.Lock()
        self.navegadores: list[webdriver.Chrome] = []

    # Orquestração da demo

    def executar(self):
        print("=" * 60)
        print(f'  DEMO: Extração Jurídica — "{self.termo}"')
        print("  Fontes: STF · STJ · TJSP · TJDFT · LexML · JusBrasil")
        if self.headless:
            print("  Modo: headless nas fontes compatíveis")
            print("  STJ e JusBrasil permanecem visíveis para preservar captcha/desafios anti-bot.")
        print("=" * 60)

        self.pausar("Abrir os 6 navegadores?")

        area = selecionar_area_exibicao(self.monitor)
        print(
            f"  Monitor alvo: {area.nome} "
            f"({area.largura}x{area.altura} em x={area.x}, y={area.y})"
        )

        # Grade 3x2 ocupando a área disponível do monitor alvo.
        janelas_calculadas = calcular_janelas(area)
        fontes_base = [
            ("STF", self.extrair_stf),
            ("STJ", self.extrair_stj),
            ("TJSP", self.extrair_tjsp_eproc),
            ("TJDFT", self.extrair_tjdft),
            ("LexML", self.extrair_lexml),
            ("JusBrasil", self.extrair_jusbrasil),
        ]

        navegadores = []
        for i, ((nome, _), janela) in enumerate(zip(fontes_base, janelas_calculadas)):
            headless_fonte = self.fonte_roda_headless(nome)
            navegadores.append(self.abrir_navegador(janela, headless=headless_fonte))
            print(f"  Navegador {i + 1}/6")
            self.pausa_operacional_curta(2)

        fontes = [
            (nome, funcao, navegador)
            for (nome, funcao), navegador in zip(fontes_base, navegadores)
        ]

        if self.manual:
            # Modo manual: uma fonte por vez, com Excel atualizado a cada etapa.
            self.pausar("Iniciar buscas?")
            for nome, funcao, navegador in fontes:
                self.pausar(f"Buscar em {nome}?")
                thread = self.iniciar_fonte(nome, funcao, navegador)
                self.aguardar_fonte(nome, thread, navegador)
                print(f"  Parcial: {len(self.resultados)} ementas")
                if self.resultados:
                    caminho = self.gerar_excel()
                    print(f"  Excel atualizado: {caminho.name}")
                    abrir_arquivo(caminho, area=area, aplicativo_planilha=self.planilha_app, tela_cheia=True)
        else:
            # Modo automático: todas as fontes rodam em paralelo.
            print("\n  Buscando em paralelo...")
            threads = []
            for nome, funcao, navegador in fontes:
                thread = self.iniciar_fonte(nome, funcao, navegador)
                threads.append((nome, thread, navegador))
                self.pausa_operacional_curta(0.5)
            for nome, thread, navegador in threads:
                self.aguardar_fonte(nome, thread, navegador)

        # Resumo final da coleta.
        print(f"\n{'=' * 60}")
        print(f"  {len(self.resultados)} ementas de {len(set(r.fonte for r in self.resultados))} fontes")
        for fonte in sorted(set(r.fonte for r in self.resultados)):
            total = sum(1 for r in self.resultados if r.fonte == fonte)
            print(f"    {fonte}: {total}")
        print("=" * 60)

        # Geração e abertura do Excel final.
        self.pausar("Gerar Excel final?")
        caminho = None
        if self.resultados:
            caminho = self.gerar_excel()
            print(f"\n  Arquivo: {caminho}")
            abrir_arquivo(caminho, area=area, aplicativo_planilha=self.planilha_app, tela_cheia=True)

        # Encerramento dos navegadores.
        self.pausar("Fechar navegadores?")
        if not self.manual:
            self.pausa_operacional_curta(5)
        for navegador in self.navegadores:
            self.encerrar_navegador(navegador)
        print("\n  Demo finalizada.")
        return caminho

    # Gerenciamento de navegadores

    def fonte_roda_headless(self, nome: str) -> bool:
        return self.headless and nome not in FONTES_VISIVEIS_NO_HEADLESS

    def abrir_navegador(self, janela: JanelaNavegador, headless: bool | None = None) -> webdriver.Chrome:
        """Abre um Chrome já posicionado na área de tela calculada."""
        navegador = criar_navegador_chrome(janela, headless=self.headless if headless is None else headless)
        aplicar_retangulo_janela(navegador, janela)
        self.navegadores.append(navegador)
        return navegador

    def encerrar_navegador(self, navegador: webdriver.Chrome) -> None:
        processo_chrome = getattr(navegador, "_chrome_process", None)
        perfil_chrome = getattr(navegador, "_chrome_profile", None)
        try:
            navegador.quit()
        except Exception:
            pass
        if processo_chrome is not None:
            processo_chrome.terminate()
            try:
                processo_chrome.wait(timeout=5)
            except subprocess.TimeoutExpired:
                processo_chrome.kill()
        if perfil_chrome:
            shutil.rmtree(perfil_chrome, ignore_errors=True)

    def iniciar_fonte(self, nome: str, funcao, navegador: webdriver.Chrome) -> threading.Thread:
        thread = threading.Thread(target=funcao, args=(navegador,), name=f"fonte-{nome}", daemon=True)
        thread.start()
        return thread

    def aguardar_fonte(self, nome: str, thread: threading.Thread, navegador: webdriver.Chrome) -> None:
        thread.join(timeout=TIMEOUT_FONTE_SEGUNDOS)
        if not thread.is_alive():
            return

        print(f"  [{nome}] Tempo limite de {TIMEOUT_FONTE_SEGUNDOS}s atingido; seguindo sem travar a demo.")
        self.encerrar_navegador(navegador)

    # Interação durante a apresentação

    def digitar(self, elemento, texto: str):
        """Digita caractere por caractere para deixar a busca visível na apresentação."""
        if self.headless:
            elemento.send_keys(texto)
            return
        for caractere in texto:
            elemento.send_keys(caractere)
            time.sleep(0.03 * self.ritmo)

    def aguardar(self, multiplicador=1.0):
        """Aplica uma pausa proporcional à velocidade escolhida."""
        time.sleep(self.ritmo * multiplicador)

    def pausa_visual(self, segundos: float) -> None:
        if self.headless:
            return
        time.sleep(segundos * self.ritmo)

    def pausa_operacional_curta(self, segundos: float) -> None:
        if self.headless or self.velocidade == "turbo":
            time.sleep(min(segundos, 0.2))
            return
        time.sleep(segundos)

    def pausar(self, mensagem: str):
        """No modo manual, espera o apresentador confirmar a próxima etapa."""
        if self.manual:
            input(f"\n>>> {mensagem} [Enter]")

    def salvar_resultados(self, novos: list[Ementa]):
        """Adiciona ementas à lista compartilhada de resultados."""
        with self.lock:
            self.resultados.extend(novos)
            for ementa in novos:
                processo = ementa.processo or "–"
                print(f"  [{ementa.fonte}] {processo} | {ementa.ementa[:55]}...")

    # Extratores: um método para cada fonte consultada

    def extrair_stf(self, navegador: uc.Chrome):
        """
        Consulta o portal de jurisprudência do STF.

        A busca usa uma URL com parâmetros e os resultados são renderizados
        pelo JavaScript da página.
        """
        print("\n[STF] Buscando...")
        termo_url = quote_plus(self.termo)
        navegador.get(
            f"https://jurisprudencia.stf.jus.br/pages/search"
            f"?base=acordaos&pesquisa_inteiro_teor=false&sinonimo=true"
            f"&plural=true&buscaExata=true&page=1&pageSize=10"
            f"&queryString={termo_url}&sort=_score&sortBy=desc"
        )
        self.pausa_visual(6)

        resultados = []
        try:
            WebDriverWait(navegador, 25).until(lambda d: len(d.page_source) > 10000)
            time.sleep(4)  # tempo extra para a página terminar de renderizar

            html = BeautifulSoup(navegador.page_source, "lxml")
            texto_pagina = limpar_texto(html.get_text("\n"))

            # O STF renderiza cada acórdão começando com sigla e número.
            blocos = re.split(r"(?=\b(?:RE|ARE|ADI|ADPF|HC|MS|AG|MI|RCL)\s+\d)", texto_pagina)

            for bloco in blocos[1:9]:  # ignora o texto anterior ao primeiro resultado
                if len(bloco) < 60:
                    continue

                processo = extrair(r"((?:RE|ARE|ADI|ADPF|HC|MS|AG|MI|RCL)\s+[\d.]+)", bloco)
                classe = processo.split()[0] if processo else ""

                relator = (
                    extrair(r"(?:Rel\.?\s*Min\.?|Min\.)\s+([^\n,()]+)", bloco)
                    or extrair(r"Redator[^\n]*Min\.?\s+([^\n,.]+)", bloco)
                )

                # Identifica o órgão julgador a partir de expressões comuns no resultado.
                if any(x in bloco for x in ("Tribunal Pleno", "Plenário", "(TP)")):
                    orgao = "Tribunal Pleno"
                elif "Primeira Turma" in bloco or "1ª Turma" in bloco:
                    orgao = "1ª Turma"
                elif "Segunda Turma" in bloco or "2ª Turma" in bloco:
                    orgao = "2ª Turma"
                else:
                    orgao = ""

                # Primeiro tenta uma data completa; se não houver, usa o ano entre parênteses.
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
        Consulta o sistema SCON do STJ.

        O método abre a página de busca, digita o termo e lê os blocos de
        resultado retornados no HTML.
        """
        print("\n[STJ] Buscando...")
        navegador.get("https://scon.stj.jus.br/SCON/")
        self.pausa_visual(5)

        resultados = []
        try:
            try:
                campo_busca = WebDriverWait(navegador, TIMEOUT_FONTE_SEGUNDOS).until(
                    EC.presence_of_element_located((By.ID, "pesquisaLivre"))
                )
            except TimeoutException:
                if pagina_indica_captcha(navegador):
                    print("[STJ] Captcha ou desafio anti-bot não resolvido dentro do tempo limite; seguindo sem travar.")
                else:
                    print(f"[STJ] Campo de busca não carregou em {TIMEOUT_FONTE_SEGUNDOS}s; seguindo sem travar.")
                return

            campo_busca.clear()
            self.digitar(campo_busca, self.termo)
            campo_busca.send_keys(Keys.RETURN)
            limite = time.monotonic() + TIMEOUT_FONTE_SEGUNDOS

            while time.monotonic() < limite:
                resultados = []
                html = BeautifulSoup(navegador.page_source, "lxml")

                if pagina_indica_captcha(navegador):
                    print("[STJ] Captcha ou desafio anti-bot detectado apos a busca; seguindo sem travar.")
                    return

                for item in html.select(".itemlistadocumentos")[:8]:
                    colunas = item.select("[class*='col-sm-']")
                    if len(colunas) < 3:
                        continue

                    # Coluna de metadados: processo, ministro e datas.
                    processo = ""
                    classe = ""
                    relator = ""
                    data_decisao = ""
                    data_publicacao = ""

                    for div in colunas[1].select("div"):
                        texto = div.get_text(strip=True)
                        if re.match(r"(REsp|AgInt|AREsp|HC|RMS|EDcl|CC|AgRg|RHC|MS|PET)", texto):
                            processo = texto
                            match_classe = re.match(r"([A-Za-zÀ-ÿ\s]+)", texto)
                            classe = match_classe.group(1).strip() if match_classe else ""
                        elif texto.startswith("Ministr"):
                            relator = texto.replace("Ministro ", "Min. ").replace("Ministra ", "Min. ")[:80]
                        elif "Decisão:" in texto:
                            data_decisao = primeira_data(texto)
                        elif texto.startswith("DJe") or texto.startswith("DJEN"):
                            data_publicacao = primeira_data(texto)

                    # Coluna que contém ementa ou resumo.
                    indicador_el = colunas[2].select_one("[class*='indica']")
                    indicador = indicador_el.get_text(strip=True) if indicador_el else ""

                    ementa_el = colunas[2].select_one(".clsEmentaCompleta") or colunas[2].select_one(".clsResumoEmenta")
                    ementa = (ementa_el.get_text(" ", strip=True) if ementa_el else colunas[2].get_text(" ", strip=True))[:1200]

                    # Link para o documento completo, quando disponível.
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
                    break
                self.pausa_operacional_curta(2)

            if resultados:
                print(f"[STJ] {len(resultados)} extraídas")
                self.salvar_resultados(resultados)
            else:
                print(f"[STJ] Erro: nenhum resultado parseado em {TIMEOUT_FONTE_SEGUNDOS}s. Título atual: {navegador.title}")
        except Exception as e:
            print(f"[STJ] Erro: {e}")

    def extrair_tjdft(self, navegador: uc.Chrome):
        """
        Consulta o JurisDF, sistema de jurisprudência do TJDFT.

        A página renderiza os resultados em blocos de texto. O método separa
        processo, relator, turma, datas e ementa.
        """
        print("\n[TJDFT] Buscando...")
        navegador.get("https://jurisdf.tjdft.jus.br/")
        self.pausa_visual(5)

        resultados = []
        try:
            campo_busca = WebDriverWait(navegador, 15).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, "input[name='textoPesquisa']"))
            )
            self.digitar(campo_busca, self.termo)
            campo_busca.send_keys(Keys.RETURN)
            self.pausa_visual(8)
            WebDriverWait(navegador, 20).until(lambda d: len(d.page_source) > 50000)
            time.sleep(2)

            html = BeautifulSoup(navegador.page_source, "lxml")
            processos_vistos = set()

            # Procura blocos que contenham número de processo no padrão CNJ.
            for div in html.select("div"):
                texto_bruto = div.get_text("|||", strip=True)
                if not PROCESSO_CNJ.search(texto_bruto):
                    continue
                if not (200 < len(texto_bruto) < 2500):
                    continue

                partes = [p.strip() for p in texto_bruto.split("|||") if p.strip()]
                if len(partes) < 8:
                    continue

                # Extrai os campos estruturados a partir das partes do bloco.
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

                # Evita repetir o mesmo processo dentro da mesma fonte.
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
        Consulta o LexML, repositório mantido pelo Senado Federal.

        A busca usa uma URL direta. Os resultados aparecem em blocos com
        labels como Autoridade, Título, Data, Ementa e Assuntos.
        """
        print("\n[LexML] Buscando...")
        termo_url = quote_plus(self.termo)
        navegador.get(f"https://www.lexml.gov.br/busca/search?keyword={termo_url}&f1-tipoDocumento=Jurisprud%C3%AAncia")
        self.pausa_visual(6)

        # Mapa simples para abreviar nomes de tribunais frequentes.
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

                # Percorre pares de label e valor dentro do bloco de resultado.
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
                        # Separa tribunal e órgão julgador quando vêm no mesmo texto.
                        parte_tribunal, _, parte_orgao = autoridade.rpartition(".")
                        orgao = parte_orgao.strip()
                        # Abrevia o nome do tribunal para facilitar a leitura da planilha.
                        nome_completo = parte_tribunal or autoridade
                        tribunal = next(
                            (sigla for chave, sigla in ABREVIACAO_TRIBUNAL.items() if chave in nome_completo),
                            nome_completo[:12]
                        )
                        # Preserva o número quando a autoridade for um TRF.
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
                            i += 1  # ignora o valor da localidade

                    elif len(p) > 30 and p != titulo:
                        partes_ementa.append(p)

                    i += 1

                # Usa o título como fallback quando o número do processo não aparece separado.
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
        Consulta o JusBrasil, agregador privado de jurisprudência.

        A busca usa uma URL direta. A página pode exibir desafios anti-bot,
        por isso esta fonte permanece visível mesmo quando `--headless` é usado.
        """
        print("\n[JusBrasil] Buscando...")
        termo_url = quote_plus(self.termo)
        navegador.get(f"https://www.jusbrasil.com.br/jurisprudencia/busca?q={termo_url}")
        self.pausa_visual(6)

        resultados = []
        try:
            WebDriverWait(navegador, 30).until(
                lambda d: "jusbrasil" in d.title.lower() or len(d.page_source) > 15000
            )
            time.sleep(3)

            html = BeautifulSoup(navegador.page_source, "lxml")

            # Tenta seletores alternativos, pois o layout do JusBrasil muda com frequência.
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
        Consulta a jurisprudência do TJSP no eproc.

        O navegador mostra a página para fins de apresentação, enquanto a
        extração usa uma requisição HTTP direta para evitar depender do
        JavaScript da interface.
        """
        print("\n[TJSP eproc] Buscando...")
        import urllib.request
        import urllib.parse

        # Abre a página no navegador para manter a demo visual.
        navegador.get("https://eproc1g.tjsp.jus.br/eproc/externo_controlador.php?acao=jurisprudencia@jurisprudencia/pesquisar")
        self.pausa_visual(3)

        # Faz a coleta via HTTP direto, mais estável que depender do JS da página.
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

            # Retorna o navegador à tela de pesquisa após a requisição direta.
            navegador.get(url.replace("listar_resultados", "pesquisar"))
            self.pausa_visual(2)

            soup = BeautifulSoup(html_text, "lxml")
            processos_vistos = set()

            # Cada resultado fica em um bloco com processo, relator, órgão, data e ementa.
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

    # Pós-processamento: fusão de duplicatas entre fontes

    def _consolidar(self) -> list[dict]:
        """
        Funde ementas que aparecem em mais de uma fonte (mesmo processo).

        O resultado enriquecido agrega dados de todas as fontes:
        - campos vazios são preenchidos pela outra fonte
        - fontes e links são concatenados
        """
        agrupado: dict[str, dict] = {}

        for r in self.resultados:
            # Chave de deduplicação: processo normalizado, sem espaços ou pontos extras.
            chave = re.sub(r"[\s.]+", "", r.processo).lower() if r.processo else None

            if not chave or chave not in agrupado:
                # Primeiro registro deste processo, ou registro sem processo deduplicável.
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
                # Processo já visto: complementa os campos com dados da nova fonte.
                existente = agrupado[chave]
                existente["fontes"].append(r.fonte)
                existente["links"].append(r.link)
                # Preenche campos vazios com dados da nova fonte.
                for campo in ("tribunal", "classe", "relator", "orgao_julgador",
                              "data_julgamento", "data_publicacao", "assuntos"):
                    if not existente[campo] and getattr(r, campo):
                        existente[campo] = getattr(r, campo)
                # Mantém a ementa mais longa como versão mais informativa.
                if len(r.ementa) > len(existente["ementa"]):
                    existente["ementa"] = r.ementa

        return list(agrupado.values())

    def _citacao_abnt(self, item: dict) -> str:
        """Monta uma referência básica em formato inspirado na ABNT."""
        tribunal = item["tribunal"] or "Brasil"
        classe = item["classe"] or ""
        processo = item["processo"] or ""
        relator = item["relator"]
        data = item["data_julgamento"] or item["data_publicacao"] or ""

        # Formato base: BRASIL. Tribunal. Classe Processo. Relator. Data.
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

    # Geração do Excel

    def gerar_excel(self) -> Path:
        """Cria a planilha final com abas de jurisprudência e estatísticas."""
        from openpyxl.utils import get_column_letter

        itens = self._consolidar()
        planilha = Workbook()

        # Aba 1: registros de jurisprudência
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
            links_str = "\n".join(dict.fromkeys(item["links"]))  # preserva ordem, sem duplicatas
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
                # Aplica hyperlink usando o primeiro link disponível.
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

        # Aba 2: estatísticas da coleta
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

        # Contagem por tribunal.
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


        # Salva o arquivo com termo e data no nome.
        slug = re.sub(r"[^a-z0-9]+", "_", self.termo.lower()).strip("_")
        caminho = PASTA_RESULTADOS / f"ementas_{slug}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        planilha.save(caminho)
        return caminho


# Funções auxiliares de ambiente, navegador e arquivos

def detectar_chrome_major() -> int | None:
    """Detecta a versão principal do Chrome instalada no computador."""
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
        Path("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"),
        Path("/usr/bin/google-chrome"),
        Path("/usr/local/bin/google-chrome"),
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


def literal_applescript(texto: str) -> str:
    texto_escapado = texto.replace("\\", "\\\\").replace('"', '\\"')
    return f'"{texto_escapado}"'


def aplicativo_macos_existe(nome: str) -> bool:
    return subprocess.run(
        ["osascript", "-e", f"id of application {literal_applescript(nome)}"],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        check=False,
    ).returncode == 0


def escolher_aplicativo_planilha_macos(preferencia: str) -> str | None:
    preferencia = preferencia.strip()
    if preferencia and preferencia.lower() not in {"auto", "padrao", "default"}:
        return preferencia

    for aplicativo in APLICATIVOS_PLANILHA_MACOS:
        if aplicativo_macos_existe(aplicativo):
            return aplicativo

    return None


def posicionar_aplicativo_macos(aplicativo: str, area: AreaExibicao) -> None:
    script = f"""
tell application {literal_applescript(aplicativo)} to activate
delay 0.5
tell application "System Events"
    repeat 20 times
        if exists process {literal_applescript(aplicativo)} then
            tell process {literal_applescript(aplicativo)}
                set frontmost to true
                if (count of windows) > 0 then
                    set position of front window to {{{area.x}, {area.y}}}
                    set size of front window to {{{area.largura}, {area.altura}}}
                    return "ok"
                end if
            end tell
        end if
        delay 0.5
    end repeat
end tell
return "timeout"
"""
    resultado = subprocess.run(
        ["osascript", "-e", script],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        text=True,
        check=False,
    )
    if resultado.returncode != 0:
        print("  Aviso: não foi possível posicionar a planilha. Verifique a permissão de Acessibilidade do macOS.")


def enumerar_janelas_windows() -> list[tuple[int, str]]:
    """Lista janelas visíveis do Windows para localizar a planilha aberta."""
    if os.name != "nt":
        return []

    import ctypes
    from ctypes import wintypes

    user32 = ctypes.windll.user32
    janelas: list[tuple[int, str]] = []

    def callback(hwnd, _):
        if not user32.IsWindowVisible(hwnd):
            return True

        tamanho = user32.GetWindowTextLengthW(hwnd)
        if tamanho == 0:
            return True

        buffer = ctypes.create_unicode_buffer(tamanho + 1)
        user32.GetWindowTextW(hwnd, buffer, tamanho + 1)
        titulo = buffer.value.strip()
        if titulo:
            janelas.append((int(hwnd), titulo))
        return True

    enum_proc = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)(callback)
    user32.EnumWindows(enum_proc, 0)
    return janelas


def posicionar_planilha_windows(caminho: Path, area: AreaExibicao) -> None:
    """Move a janela da planilha para a área de tela escolhida no Windows."""
    if os.name != "nt":
        return

    import ctypes

    user32 = ctypes.windll.user32
    nome_arquivo = caminho.stem.lower()
    termos = (nome_arquivo, "excel", "libreoffice", "calc")

    for _ in range(20):
        for hwnd, titulo in enumerar_janelas_windows():
            titulo_normalizado = titulo.lower()
            if not any(termo in titulo_normalizado for termo in termos):
                continue

            user32.ShowWindow(hwnd, 9)  # SW_RESTORE
            user32.MoveWindow(hwnd, area.x, area.y, area.largura, area.altura, True)
            return

        time.sleep(0.5)

    print("  Aviso: planilha aberta, mas não foi possível posicionar a janela no Windows.")


def abrir_arquivo(
    caminho: Path,
    area: AreaExibicao | None = None,
    aplicativo_planilha: str = "auto",
    tela_cheia: bool = False,
) -> None:
    """Abre a planilha gerada em um aplicativo externo, quando possível."""
    if sys.platform == "darwin":
        aplicativo = escolher_aplicativo_planilha_macos(aplicativo_planilha)
        if aplicativo:
            resultado = subprocess.run(["open", "-a", aplicativo, str(caminho)], check=False)
            if resultado.returncode != 0:
                print(
                    f"  Aviso: não foi possível abrir com {aplicativo}. "
                    "A planilha não foi aberta pelo aplicativo padrão para evitar preview interno."
                )
                return
            if area is not None and tela_cheia:
                posicionar_aplicativo_macos(aplicativo, area)
            return

        print(
            "  Aviso: nenhum aplicativo de planilha foi localizado. "
            "Instale Numbers/Excel/LibreOffice ou use --planilha-app com o nome do aplicativo. "
            "A planilha não foi aberta pelo aplicativo padrão para evitar preview interno."
        )
    elif os.name == "nt":
        os.startfile(str(caminho))
        if area is not None and tela_cheia:
            posicionar_planilha_windows(caminho, area)
    else:
        subprocess.run(["xdg-open", str(caminho)], check=False)


def porta_livre_local() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.bind(("127.0.0.1", 0))
        return int(sock.getsockname()[1])


def detectar_areas_exibicao_macos() -> list[AreaExibicao]:
    """Detecta monitores no macOS usando AppKit via JavaScript for Automation."""
    script = r"""
ObjC.import("AppKit");
const screens = $.NSScreen.screens;
const main = $.NSScreen.mainScreen;
const result = [];

for (let i = 0; i < screens.count; i++) {
  const screen = screens.objectAtIndex(i);
  const frame = screen.frame;
  const visible = screen.visibleFrame;
  result.push({
    index: i,
    name: ObjC.unwrap(screen.localizedName),
    main: screen.isEqual(main),
    frame: {
      x: frame.origin.x,
      y: frame.origin.y,
      width: frame.size.width,
      height: frame.size.height
    },
    visible: {
      x: visible.origin.x,
      y: visible.origin.y,
      width: visible.size.width,
      height: visible.size.height
    }
  });
}

JSON.stringify(result);
"""
    try:
        saida = subprocess.check_output(
            ["osascript", "-l", "JavaScript", "-e", script],
            stderr=subprocess.DEVNULL,
            text=True,
            timeout=5,
        )
    except (OSError, subprocess.SubprocessError):
        return []

    try:
        telas = json.loads(saida)
    except json.JSONDecodeError:
        return []

    if not telas:
        return []

    tela_principal = next((tela for tela in telas if tela.get("main")), telas[0])
    frame_principal = tela_principal["frame"]
    topo_principal = float(frame_principal["y"]) + float(frame_principal["height"])
    areas: list[AreaExibicao] = []

    for tela in telas:
        visivel = tela.get("visible") or tela.get("frame")
        largura = int(round(float(visivel["width"])))
        altura = int(round(float(visivel["height"])))
        topo_visivel = float(visivel["y"]) + float(visivel["height"])

        areas.append(
            AreaExibicao(
                nome=str(tela.get("name") or f"Monitor {len(areas) + 1}"),
                x=int(round(float(visivel["x"]))),
                y=int(round(topo_principal - topo_visivel)),
                largura=largura,
                altura=altura,
                principal=bool(tela.get("main")),
            )
        )

    return areas


def detectar_areas_exibicao_windows() -> list[AreaExibicao]:
    """Detecta monitores no Windows usando a API nativa de telas."""
    if os.name != "nt":
        return []

    import ctypes
    from ctypes import wintypes

    class RECT(ctypes.Structure):
        _fields_ = [
            ("left", wintypes.LONG),
            ("top", wintypes.LONG),
            ("right", wintypes.LONG),
            ("bottom", wintypes.LONG),
        ]

    class MONITORINFO(ctypes.Structure):
        _fields_ = [
            ("cbSize", wintypes.DWORD),
            ("rcMonitor", RECT),
            ("rcWork", RECT),
            ("dwFlags", wintypes.DWORD),
        ]

    user32 = ctypes.windll.user32
    areas: list[AreaExibicao] = []

    def callback(hmonitor, _, __, ___):
        info = MONITORINFO()
        info.cbSize = ctypes.sizeof(MONITORINFO)
        if not user32.GetMonitorInfoW(hmonitor, ctypes.byref(info)):
            return True

        work = info.rcWork
        largura = int(work.right - work.left)
        altura = int(work.bottom - work.top)
        principal = bool(info.dwFlags & 1)

        areas.append(
            AreaExibicao(
                nome=f"Monitor {len(areas) + 1}",
                x=int(work.left),
                y=int(work.top),
                largura=largura,
                altura=altura,
                principal=principal,
            )
        )
        return True

    monitor_enum_proc = ctypes.WINFUNCTYPE(
        wintypes.BOOL,
        wintypes.HANDLE,
        wintypes.HDC,
        ctypes.POINTER(RECT),
        wintypes.LPARAM,
    )(callback)

    user32.EnumDisplayMonitors(None, None, monitor_enum_proc, 0)
    return areas


def detectar_areas_exibicao() -> list[AreaExibicao]:
    if sys.platform == "darwin":
        return detectar_areas_exibicao_macos()
    if os.name == "nt":
        return detectar_areas_exibicao_windows()

    return [AreaExibicao(nome="Monitor principal", x=0, y=0, largura=1920, altura=1080, principal=True)]


def selecionar_area_exibicao(alvo: str) -> AreaExibicao:
    areas = detectar_areas_exibicao()
    if not areas:
        print("  Aviso: não foi possível detectar monitores; usando área padrão 1920x1080.")
        return AreaExibicao(nome="Área padrão", x=0, y=0, largura=1920, altura=1080, principal=True)

    alvo_normalizado = alvo.strip().lower()
    if alvo_normalizado in {"principal", "primary", "main"}:
        return next((area for area in areas if area.principal), areas[0])

    if alvo_normalizado in {"secundario", "secondary", "estendido", "extended", "externo"}:
        secundaria = next((area for area in areas if not area.principal), None)
        if secundaria:
            return secundaria
        print("  Aviso: monitor secundário não encontrado; se a tela estiver espelhada, o macOS mostra apenas uma área.")
        return areas[0]

    if alvo_normalizado.isdigit():
        indice = int(alvo_normalizado) - 1
        if 0 <= indice < len(areas):
            return areas[indice]
        print(f"  Aviso: monitor {alvo} não encontrado; usando monitor secundário quando disponível.")
        secundaria = next((area for area in areas if not area.principal), None)
        return secundaria or areas[0]

    print(f"  Aviso: monitor '{alvo}' inválido; usando monitor secundário quando disponível.")
    secundaria = next((area for area in areas if not area.principal), None)
    return secundaria or areas[0]


def calcular_janelas(area: AreaExibicao, quantidade: int = 6, colunas: int = 3, linhas: int = 2) -> list[JanelaNavegador]:
    largura_base = area.largura // colunas
    altura_base = area.altura // linhas
    janelas: list[JanelaNavegador] = []

    for indice in range(quantidade):
        coluna = indice % colunas
        linha = indice // colunas
        largura = largura_base if coluna < colunas - 1 else area.largura - (largura_base * (colunas - 1))
        altura = altura_base if linha < linhas - 1 else area.altura - (altura_base * (linhas - 1))

        janelas.append(
            JanelaNavegador(
                x=area.x + (coluna * largura_base),
                y=area.y + (linha * altura_base),
                largura=largura,
                altura=altura,
            )
        )

    return janelas


def adicionar_argumentos_janela(opcoes, janela: JanelaNavegador | None) -> None:
    if janela is None:
        return
    opcoes.add_argument(f"--window-position={janela.x},{janela.y}")
    opcoes.add_argument(f"--window-size={janela.largura},{janela.altura}")


def adicionar_argumentos_headless(opcoes, headless: bool) -> None:
    if not headless:
        return
    opcoes.add_argument("--headless=new")
    opcoes.add_argument("--disable-gpu")


def aplicar_retangulo_janela(navegador: webdriver.Chrome, janela: JanelaNavegador | None) -> None:
    if janela is None:
        return

    try:
        navegador.set_window_rect(janela.x, janela.y, janela.largura, janela.altura)
    except WebDriverException:
        try:
            navegador.set_window_position(janela.x, janela.y)
            navegador.set_window_size(janela.largura, janela.altura)
        except WebDriverException:
            pass


def criar_navegador_chrome_macos_devtools(
    janela: JanelaNavegador | None = None,
    headless: bool = False,
) -> webdriver.Chrome:
    """Abre o Chrome como processo normal e conecta o Selenium via DevTools."""
    chrome_mac = Path("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome")
    if not chrome_mac.exists():
        raise FileNotFoundError(str(chrome_mac))

    porta = porta_livre_local()
    perfil = tempfile.mkdtemp(prefix="script-basico-chrome-")
    argumentos_janela = []
    if janela is not None:
        argumentos_janela = [
            f"--window-position={janela.x},{janela.y}",
            f"--window-size={janela.largura},{janela.altura}",
        ]
    argumentos_headless = []
    if headless:
        argumentos_headless = ["--headless=new", "--disable-gpu"]

    processo = subprocess.Popen(
        [
            str(chrome_mac),
            f"--remote-debugging-port={porta}",
            f"--user-data-dir={perfil}",
            "--no-first-run",
            "--no-default-browser-check",
            *argumentos_headless,
            *argumentos_janela,
            "about:blank",
        ],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )

    try:
        limite = time.monotonic() + 20
        while time.monotonic() < limite:
            opcoes = SeleniumChromeOptions()
            opcoes.add_experimental_option("debuggerAddress", f"127.0.0.1:{porta}")
            try:
                navegador = webdriver.Chrome(options=opcoes)
                navegador._chrome_process = processo
                navegador._chrome_profile = perfil
                aplicar_retangulo_janela(navegador, janela)
                return navegador
            except WebDriverException:
                time.sleep(0.5)
        raise TimeoutError("Chrome DevTools não ficou pronto em 20s.")
    except Exception:
        processo.terminate()
        try:
            processo.wait(timeout=5)
        except subprocess.TimeoutExpired:
            processo.kill()
        shutil.rmtree(perfil, ignore_errors=True)
        raise


def criar_navegador_chrome(
    janela: JanelaNavegador | None = None,
    headless: bool = False,
) -> webdriver.Chrome:
    """Cria o Chrome pela estratégia compatível com o sistema operacional."""
    versao_chrome = detectar_chrome_major()

    if sys.platform == "darwin" and os.environ.get("USAR_UNDETECTED_CHROMEDRIVER") != "1":
        return criar_navegador_chrome_macos_devtools(janela, headless=headless)

    if sys.platform != "darwin" or os.environ.get("USAR_UNDETECTED_CHROMEDRIVER") == "1":
        opcoes_uc = uc.ChromeOptions()
        opcoes_uc.add_argument("--no-sandbox")
        opcoes_uc.add_argument("--disable-infobars")
        adicionar_argumentos_headless(opcoes_uc, headless)
        adicionar_argumentos_janela(opcoes_uc, janela)

        try:
            if versao_chrome:
                navegador = uc.Chrome(options=opcoes_uc, version_main=versao_chrome)
            else:
                navegador = uc.Chrome(options=opcoes_uc)
            aplicar_retangulo_janela(navegador, janela)
            return navegador
        except WebDriverException as erro:
            print(f"  Aviso: undetected-chromedriver falhou ({erro.__class__.__name__}); usando Selenium Chrome.")

    opcoes_selenium = SeleniumChromeOptions()
    opcoes_selenium.add_argument("--no-sandbox")
    opcoes_selenium.add_argument("--disable-infobars")
    opcoes_selenium.add_argument("--disable-blink-features=AutomationControlled")
    adicionar_argumentos_headless(opcoes_selenium, headless)
    adicionar_argumentos_janela(opcoes_selenium, janela)
    opcoes_selenium.add_experimental_option("excludeSwitches", ["enable-automation"])
    opcoes_selenium.add_experimental_option("useAutomationExtension", False)

    navegador = webdriver.Chrome(options=opcoes_selenium)
    aplicar_retangulo_janela(navegador, janela)
    try:
        navegador.execute_cdp_cmd(
            "Page.addScriptToEvaluateOnNewDocument",
            {"source": "Object.defineProperty(navigator, 'webdriver', {get: () => undefined});"},
        )
    except WebDriverException:
        pass
    return navegador


# Funções auxiliares de texto e captcha

def limpar_texto(texto: str) -> str:
    """Remove nomes de ícones e normaliza espaços repetidos."""
    texto = LIXO_ICONES.sub("", texto)
    return re.sub(r"\s{2,}", " ", texto).strip()


def extrair(padrao, texto) -> str:
    """Busca um padrão regex no texto e retorna o primeiro grupo encontrado."""
    match = re.search(padrao, texto, re.IGNORECASE)
    if match:
        return match.group(1).strip().rstrip(".")
    return ""


def primeira_data(texto: str) -> str:
    """Retorna a primeira data no formato dd/mm/aaaa encontrada no texto."""
    match = DATA_BR.search(texto)
    return match.group(0) if match else ""


def pagina_indica_captcha(navegador: webdriver.Chrome) -> bool:
    try:
        amostra = f"{navegador.title}\n{navegador.page_source[:20000]}".lower()
    except WebDriverException:
        return False

    termos = (
        "captcha",
        "recaptcha",
        "hcaptcha",
        "cloudflare",
        "challenge",
        "nao sou um robo",
        "não sou um robô",
        "verifique que voce",
        "verifique que você",
        "checking your browser",
    )
    return any(termo in amostra for termo in termos)


# Ponto de entrada

if __name__ == "__main__":
    # Evita mensagens repetidas de OSError no Windows ao fechar o Chrome.
    uc.Chrome.__del__ = lambda self: None

    parser = argparse.ArgumentParser(description="Demo didática de extração jurídica ao vivo")
    parser.add_argument("--speed", choices=["turbo", "fast", "normal", "slow"], default="normal",
                        help="Velocidade visual da demo")
    parser.add_argument("--headless", action="store_true",
                        help="Usa navegador sem janela nas fontes compatíveis; STJ/JusBrasil ficam visíveis")
    parser.add_argument("--manual", action="store_true",
                        help="Modo passo a passo, com pausas para apresentação")
    parser.add_argument("--termo", default="medicamento de alto custo",
                        help="Termo usado nas buscas jurídicas")
    parser.add_argument("--monitor", default="secundario",
                        help="Monitor para abrir as 6 telas: secundário, principal ou número do monitor (1, 2, ...)")
    parser.add_argument("--planilha-app", default="auto",
                        help="Aplicativo externo para abrir o XLSX; no macOS, auto prefere Numbers quando instalado")
    args = parser.parse_args()

    Demo(
        velocidade=args.speed,
        manual=args.manual,
        termo=args.termo,
        monitor=args.monitor,
        planilha_app=args.planilha_app,
        headless=args.headless,
    ).executar()
