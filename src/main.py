import subprocess
import pyautogui
import argparse
import ctypes
import json
import os
import re
import sys
import tempfile
import time
import unicodedata
from contextlib import contextmanager
from ctypes import wintypes
from datetime import date, datetime
from functools import wraps
from pathlib import Path


from pywinauto import Desktop, keyboard, mouse
from pywinauto.timings import Timings

import pyperclip


# ======================================================================
# CONSTANTES
# ======================================================================
TITULO_INICIAL = (
    "- Recursos Humanos e Folha de Pagamento "
    "[ Versão 3.02 - 17/06/2026 ] "
    "( 066 - RITA DE CASSIA CARVALHO BRANQUINHO )"
)
TITULO_PRINCIPAL = "PREFEITURA MUNICIPAL DE TRÊS CORAÇÕES - Recursos Humanos e Folha de Pagamento"
TITULO_JANELA_PRINCIPAL = (
    "Gerador de Relatórios "
    "( Versão: 4.0 ) - Recursos Humanos e Folha de Pagamento"
)
TITULO_LANCAMENTOS_ESPECIFICOS = "Lancamentos_Especificos__por_Ano"
TITULO_IMPRIMIR = "Imprimir"
TITULO_SOBRESCREVER = "Confirmar Salvar como"
TITULO_SAIDA_IMPRESSAO = "Salvar saída de impressão como"
TITULO_TESTE = "Teste"
TITULO_CADASTRO_FUNCIONARIOS = "Cadastro de Funcionários..."
TITULO_PREPARANDO_RELATORIOS = "Preparando relatório - Lancamentos_Especificos__por_Ano"
DIRETORIO_SERVIDORES = Path(
    r"C:\Users\Joao Castro\Desktop\JOAO\Servidores"
)

SCRIPT = Path(
    r"C:\Users\Joao Castro\Documents\FolhaInicio\src\main.py"
)

TEMPO_LIMITE = 60
TEMPO_ARQUIVO_PDF = 15

# Intervalo de polling. Agora a verificação é barata (ctypes), então pode ser curto.
INTERVALO_VERIFICACAO = 0.05

TEMPO_FOLHA_INICIO = 180      # segundos para o FolhaInicio terminar
INTERVALO_TECLAS = 0.3        # pausa entre as teclas do atalho
INTERVALO_SETAS = 0.0001        # pausa entre as teclas de setas

ATALHO_FICHA = ("{VK_MENU}", "e", "0")   # Alt (sozinho) -> E -> 0

# Pausas de segurança. A busca antiga de janelas era lenta e, sem querer,
# funcionava como "pausa" entre as ações. Como agora é rápida, estas pausas
# curtas garantem que o Delphi processou a ação anterior.
# Se a automação estiver estável, você pode reduzi-las UMA POR VEZ.
PAUSA_APOS_COLAR_MATRICULA = 0.05      # entre colar a matrícula e dar ENTER
PAUSA_APOS_SELECIONAR_FUNCIONARIO = 0.3  # igual ao original
PAUSA_ENTRE_CAMPOS = 0.1               # ano -> lançamento -> botão OK
PAUSA_ANTES_CLIQUE_PREVIEW = 0.3       # preview aberto -> clique por coordenada
PAUSA_APOS_SELECIONAR_IMPRESSORA = 0.1  # igual ao original

# Lançamentos processados para cada ano (inalterado).
CODIGOS_LANCAMENTO = ["619", "682"]

# Entrada de dados
ANO_MINIMO = 1900
ANO_MAXIMO = 2100
LINHAS_BUSCA_CABECALHO = 20

MODO_PLANILHA = "planilha"
MODO_ANOS = "anos"
MODO_JSON = "json"

# Confere (via lista de funcionários do Gerador) que a seleção começa vazia.
VERIFICAR_SELECAO_VAZIA = True
# Tentativas de abrir/reiniciar o Gerador antes de desistir do lote.
TENTATIVAS_FOLHA_INICIO = 3


# ======================================================================
# WIN32 (ctypes): enumeração rápida de janelas
# ======================================================================
_user32 = ctypes.windll.user32

_WNDENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

_user32.EnumWindows.argtypes = [_WNDENUMPROC, wintypes.LPARAM]
_user32.EnumWindows.restype = wintypes.BOOL
_user32.IsWindow.argtypes = [wintypes.HWND]
_user32.IsWindow.restype = wintypes.BOOL
_user32.IsWindowVisible.argtypes = [wintypes.HWND]
_user32.IsWindowVisible.restype = wintypes.BOOL
_user32.IsHungAppWindow.argtypes = [wintypes.HWND]
_user32.IsHungAppWindow.restype = wintypes.BOOL
_user32.GetWindowTextLengthW.argtypes = [wintypes.HWND]
_user32.GetWindowTextLengthW.restype = ctypes.c_int
_user32.GetWindowTextW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
_user32.GetWindowTextW.restype = ctypes.c_int

# Instância única de Desktop, usada só para criar o wrapper da janela escolhida.
_DESKTOP = Desktop(backend="win32")

_AVISOS_TRAVADA = set()


# ======================================================================
# MEDIÇÃO DE DESEMPENHO (opcional: só ativa com --perf)
# ======================================================================
PERF_ATIVO = False
CACHE_ATIVO = True
_TEMPOS = {}


def _registrar_tempo(nome, duracao):
    registro = _TEMPOS.setdefault(nome, [0, 0.0])
    registro[0] += 1
    registro[1] += duracao


@contextmanager
def medir(nome):
    """Mede o tempo de um bloco. Sem efeito se --perf estiver desligado."""
    if not PERF_ATIVO:
        yield
        return

    inicio = time.perf_counter()
    try:
        yield
    finally:
        _registrar_tempo(nome, time.perf_counter() - inicio)


def cronometrar(nome=None):
    """Decorator que mede o tempo total de uma função (só com --perf)."""
    def decorador(func):
        rotulo = nome or func.__name__

        @wraps(func)
        def wrapper(*args, **kwargs):
            if not PERF_ATIVO:
                return func(*args, **kwargs)

            inicio = time.perf_counter()
            try:
                return func(*args, **kwargs)
            finally:
                _registrar_tempo(rotulo, time.perf_counter() - inicio)

        return wrapper
    return decorador


def imprimir_relatorio_tempos():
    if not PERF_ATIVO or not _TEMPOS:
        return

    print("\n" + "=" * 66)
    print(" RELATÓRIO DE DESEMPENHO (--perf)")
    print(" Obs.: tempos aninhados se sobrepõem; não some as linhas.")
    print("=" * 66)
    print(f"{'Etapa':<42}{'Chamadas':>9}{'Total (s)':>11}{'Média (s)':>11}")

    for nome, (chamadas, total) in sorted(
        _TEMPOS.items(), key=lambda item: item[1][1], reverse=True
    ):
        media = total / chamadas if chamadas else 0.0
        print(f"{nome:<42}{chamadas:>9}{total:>11.2f}{media:>11.3f}")

    print("=" * 66)


# ======================================================================
# JANELAS
# ======================================================================
def _listar_janelas_visiveis():
    """Enumera janelas de nível superior visíveis: [(hwnd, titulo), ...]."""
    resultado = []

    def callback(hwnd, _lparam):
        if _user32.IsWindowVisible(hwnd):
            tamanho = _user32.GetWindowTextLengthW(hwnd)
            if tamanho:
                buffer = ctypes.create_unicode_buffer(tamanho + 1)
                _user32.GetWindowTextW(hwnd, buffer, tamanho + 1)
                resultado.append((hwnd, buffer.value))
        return True

    proc = _WNDENUMPROC(callback)
    _user32.EnumWindows(proc, 0)
    return resultado


def _janela_visivel(hwnd):
    return bool(_user32.IsWindow(hwnd)) and bool(_user32.IsWindowVisible(hwnd))


def _buscar_janela(titulos):
    """
    Faz UMA enumeração e retorna (hwnd, titulo_real) da primeira janela
    válida, respeitando a ordem dos títulos informados.
    Comparação: texto idêntico (sem diferenciar maiúsculas/minúsculas),
    como na versão original. Janelas travadas são ignoradas.
    """
    candidatas = {}

    for hwnd, texto in _listar_janelas_visiveis():
        texto = texto.strip()
        candidatas.setdefault(texto.casefold(), []).append((hwnd, texto))

    for titulo in titulos:
        for hwnd, texto in candidatas.get(titulo.strip().casefold(), []):
            if _user32.IsHungAppWindow(hwnd):
                if hwnd not in _AVISOS_TRAVADA:
                    _AVISOS_TRAVADA.add(hwnd)
                    print(f"[AGUARDANDO] Janela sem resposta: {texto}")
                continue

            return hwnd, texto

    return None


def _criar_wrapper(hwnd):
    return _DESKTOP.window(handle=hwnd).wrapper_object()


@cronometrar()
def localizar_janela(titulo_esperado):
    """Verificação única (sem espera). Retorna wrapper ou None."""
    achado = _buscar_janela([titulo_esperado])

    if achado is None:
        return None

    hwnd, titulo = achado
    print(f"[OK] Janela identificada: {titulo}")
    return _criar_wrapper(hwnd)


@cronometrar()
def aguardar_janela(*titulos_esperados, time_limit=TEMPO_LIMITE):
    """
    Aguarda até que uma janela com um dos títulos apareça.
    Retorna o wrapper da primeira janela válida (seguindo a ordem dos
    títulos) ou None se o tempo limite estourar.
    """
    print(
        f"[INFO] Aguardando uma das janelas: "
        f"{', '.join(titulos_esperados)}"
    )

    limite = time.monotonic() + time_limit

    while True:
        with medir("enumerar janelas"):
            achado = _buscar_janela(titulos_esperados)

        if achado is not None:
            hwnd, titulo = achado
            print(f"[OK] Janela identificada: {titulo}")
            return _criar_wrapper(hwnd)

        if time.monotonic() >= limite:
            break

        time.sleep(INTERVALO_VERIFICACAO)

    print(
        f"[INFO] Nenhuma janela válida apareceu em "
        f"{time_limit} segundos: "
        f"{', '.join(titulos_esperados)}"
    )

    return None


def exigir_janela(*titulos_esperados, time_limit=TEMPO_LIMITE):
    janela = aguardar_janela(*titulos_esperados, time_limit=time_limit)

    if janela is None:
        raise RuntimeError(
            "Janela não encontrada: " + ", ".join(titulos_esperados)
        )

    return janela


def aguardar_fechamento(hwnd, time_limit=10):
    """Espera até a janela deixar de existir/ficar visível."""
    limite = time.monotonic() + time_limit

    while _janela_visivel(hwnd) and time.monotonic() < limite:
        time.sleep(INTERVALO_VERIFICACAO)

    return not _janela_visivel(hwnd)


# ======================================================================
# CONTROLES (com cache validado)
# ======================================================================
_CACHE_CONTROLES = {}


def _controle_valido(controle):
    try:
        return _janela_visivel(controle.handle)
    except Exception:
        return False


def obter_controle(chave, janela, buscador):
    """
    Retorna o controle, reutilizando a referência se o handle ainda existir
    e estiver visível. Caso contrário, refaz a busca completa.
    Com --sem-cache, sempre busca de novo (comportamento original).
    """
    chave_cache = (chave, janela.handle)

    if CACHE_ATIVO:
        controle = _CACHE_CONTROLES.get(chave_cache)

        if controle is not None and _controle_valido(controle):
            return controle

    controle = buscador(janela)

    if controle is not None and CACHE_ATIVO:
        _CACHE_CONTROLES[chave_cache] = controle
    else:
        _CACHE_CONTROLES.pop(chave_cache, None)

    return controle


@cronometrar()
def encontrar_campo_funcionario(janela):
    abas = janela.descendants(class_name="TcxTabSheet")

    for aba in abas:
        try:
            if aba.window_text() != "Funcionário":
                continue

            combos = aba.descendants(class_name="TelLookupCombo")

            if combos:
                return combos[0]

        except Exception:
            pass

    return None


@cronometrar()
def encontrar_campo_lancamento(janela):
    abas = janela.descendants(class_name="TcxTabSheet")

    # Primeiro encontramos a aba Funcionário
    aba_funcionario = None

    for aba in abas:
        try:
            if aba.window_text() == "Funcionário":
                aba_funcionario = aba
                break
        except Exception:
            pass

    # Procuramos todos os TelLookupCombo da janela
    combos = janela.descendants(class_name="TelLookupCombo")

    for combo in combos:
        try:
            # Combo dentro da aba Funcionário não é o campo de lançamento.
            if aba_funcionario is not None:
                try:
                    if combo.is_child(aba_funcionario):
                        continue
                except Exception:
                    pass

            # Verificamos o painel pai imediato
            pais = combo.parent()

            if pais is not None:
                combos_pai = pais.descendants(class_name="TelLookupCombo")

                if len(combos_pai) == 1:
                    return combo

        except Exception:
            pass

    return None


@cronometrar()
def encontrar_campo_ano(janela):
    spin_edits = janela.descendants(class_name="TcxSpinEdit")

    for spin in spin_edits:
        try:
            filhos = spin.descendants(class_name="TcxCustomInnerTextEdit")

            for filho in filhos:
                texto = filho.window_text().strip()

                if texto.isdigit() and len(texto) == 4:
                    return filho

        except Exception:
            pass

    return None


@cronometrar()
def encontrar_botao_ok(janela):
    botoes = janela.descendants(class_name="TBitBtn")

    for botao in botoes:
        try:
            if botao.window_text() == "&OK":
                return botao
        except Exception:
            pass

    return None


# ======================================================================
# ENTRADA DE DADOS: PLANILHA / JSON / ANOS  (validação sem automação)
# ======================================================================
class ErroEntrada(Exception):
    """Erro esperado de entrada (argumentos, planilha ou JSON inválidos)."""

    def __init__(self, mensagens):
        if isinstance(mensagens, str):
            mensagens = [mensagens]

        self.mensagens = list(mensagens)
        super().__init__("\n".join(self.mensagens))


class _ErroCampo(Exception):
    """Falha de validação de um único valor."""

    def __init__(self, motivo):
        super().__init__(motivo)
        self.motivo = motivo


CAMPOS_VINCULO = ("matricula", "inicio", "fim")

# Nomes exibidos nas mensagens de erro de cada origem.
ROTULOS_PLANILHA = {
    "matricula": "Matrícula",
    "inicio": "Início",
    "fim": "Fim",
}
ROTULOS_JSON = {campo: campo for campo in CAMPOS_VINCULO}

# Variações aceitas (já normalizadas: sem acento, minúsculas, 1 espaço).
# Só há correspondência EXATA com estas variações (nada de "contém").
SINONIMOS_CABECALHO = {
    "matricula": {
        "matricula", "mat", "matricula funcional",
    },
    "inicio": {
        "inicio", "inicio do vinculo", "inicio vinculo",
        "data inicial", "data de inicio", "data inicio",
    },
    "fim": {
        "fim", "final", "termino", "termino do vinculo",
        "fim do vinculo", "fim vinculo",
        "data final", "data de fim", "data fim", "data de termino",
        "data termino",
    },
}

_CAMPO_POR_CABECALHO = {
    variacao: campo
    for campo, variacoes in SINONIMOS_CABECALHO.items()
    for variacao in variacoes
}


def normalizar_cabecalho(texto):
    """Minúsculas, sem acentos, sem pontuação e sem espaços excedentes."""
    if not isinstance(texto, str):
        return ""

    decomposto = unicodedata.normalize("NFKD", texto)
    sem_acento = "".join(c for c in decomposto if not unicodedata.combining(c))
    limpo = re.sub(r"[^a-z0-9]+", " ", sem_acento.casefold())

    return limpo.strip()


def _vazio(valor):
    if valor is None:
        return True

    if isinstance(valor, str):
        return not valor.strip()

    # NaN / NaT (valor != valor); datas e inteiros nunca caem aqui.
    try:
        return bool(valor != valor)
    except Exception:
        return False


def _mostrar_valor(valor):
    if isinstance(valor, (datetime, date)):
        return valor.strftime("%d/%m/%Y")

    return repr(valor)


def _checar_faixa_ano(ano):
    if not ANO_MINIMO <= ano <= ANO_MAXIMO:
        raise _ErroCampo(
            f"ano {ano} fora do intervalo permitido "
            f"({ANO_MINIMO} a {ANO_MAXIMO})"
        )


def interpretar_matricula(valor, aceitar_float_inteiro=False):
    """
    Valida uma matrícula e a devolve como texto (ex.: "22057").
    Aceita int ou string só com dígitos; rejeita decimais, vazios,
    negativos, zero e booleanos. (Do Excel, 22057.0 é aceito porque o
    Excel guarda números como ponto flutuante.)
    """
    if isinstance(valor, bool):
        raise _ErroCampo("tipo incompatível (booleano)")

    if isinstance(valor, float):
        if aceitar_float_inteiro and valor.is_integer():
            valor = int(valor)
        else:
            raise _ErroCampo("a matrícula deve ser inteira (valor decimal)")

    if isinstance(valor, str):
        texto = valor.strip()

        if not re.fullmatch(r"[0-9]+", texto):
            raise _ErroCampo(
                "a matrícula deve ser um inteiro maior que zero "
                "(apenas dígitos)"
            )

        valor = int(texto)

    elif not isinstance(valor, int):
        raise _ErroCampo(
            f"tipo incompatível ({type(valor).__name__}); "
            "esperado inteiro ou texto numérico"
        )

    if valor <= 0:
        raise _ErroCampo("a matrícula deve ser maior que zero")

    return str(valor)


def interpretar_data(valor):
    """
    Data da planilha. Aceita data do Excel, 'DD/MM/AAAA' e 'AAAA-MM-DD'.
    Retorna (data, ano).
    """
    if isinstance(valor, datetime):
        data = valor.date()

    elif isinstance(valor, date):
        data = valor

    elif isinstance(valor, str):
        texto = valor.strip()
        data = None

        for formato in ("%d/%m/%Y", "%Y-%m-%d"):
            try:
                data = datetime.strptime(texto, formato).date()
                break
            except ValueError:
                continue

        if data is None:
            raise _ErroCampo(
                "data inválida; use DD/MM/AAAA, AAAA-MM-DD "
                "ou uma data do Excel"
            )

    else:
        raise _ErroCampo(
            f"tipo incompatível ({type(valor).__name__}); "
            "esperada uma data"
        )

    _checar_faixa_ano(data.year)

    return data, data.year


def interpretar_ano_json(valor):
    """Ano do JSON: inteiro (ou texto com 4 dígitos). Retorna (ano, ano)."""
    if isinstance(valor, bool) or not isinstance(valor, (int, str)):
        raise _ErroCampo(
            f"tipo incompatível ({type(valor).__name__}); "
            "esperado ano inteiro"
        )

    if isinstance(valor, str):
        texto = valor.strip()

        if not re.fullmatch(r"[0-9]{4}", texto):
            raise _ErroCampo("ano inválido; esperado inteiro de 4 dígitos")

        valor = int(texto)

    _checar_faixa_ano(valor)

    return valor, valor


def validar_vinculo(bruto, interpretar_periodo, aceitar_float_inteiro=False):
    """
    Validação única, compartilhada por Excel e JSON.

    bruto: dict com as chaves "matricula", "inicio", "fim" (podem faltar).
    interpretar_periodo: valor -> (chave_comparavel, ano).

    Retorna ((matricula, ano_inicio, ano_fim), []) se válido, ou
    (None, [(campo, valor, motivo), ...]).
    """
    erros = []
    resultado = {}

    for campo in CAMPOS_VINCULO:
        if campo not in bruto:
            erros.append((campo, None, "campo obrigatório ausente"))
            continue

        valor = bruto[campo]

        if _vazio(valor):
            erros.append((campo, None, "valor vazio ou nulo"))
            continue

        try:
            if campo == "matricula":
                resultado[campo] = interpretar_matricula(
                    valor, aceitar_float_inteiro
                )
            else:
                resultado[campo] = interpretar_periodo(valor)
        except _ErroCampo as erro:
            erros.append((campo, valor, erro.motivo))

    if erros:
        return None, erros

    chave_inicio, ano_inicio = resultado["inicio"]
    chave_fim, ano_fim = resultado["fim"]

    if chave_inicio > chave_fim:
        return None, [(
            "inicio",
            bruto["inicio"],
            "o início não pode ser posterior ao fim",
        )]

    return (resultado["matricula"], ano_inicio, ano_fim), []


def _formatar_erro(local, rotulos, campo, valor, motivo):
    texto = f"{local}, campo '{rotulos[campo]}': {motivo}"

    if valor is not None:
        texto += f" (valor encontrado: {_mostrar_valor(valor)})"

    return texto


# ---------------------------------------------------------------- Excel
def localizar_colunas(linhas):
    """
    Procura o cabeçalho nas primeiras linhas.
    linhas: [(numero_da_linha, valores), ...]
    Retorna (numero_da_linha_do_cabecalho, {campo: indice_da_coluna}).
    """
    for numero, valores in linhas[:LINHAS_BUSCA_CABECALHO]:
        candidatas = {campo: [] for campo in CAMPOS_VINCULO}

        for indice, valor in enumerate(valores):
            campo = _CAMPO_POR_CABECALHO.get(normalizar_cabecalho(valor))

            if campo:
                candidatas[campo].append(indice)

        if not all(candidatas.values()):
            continue

        ambiguos = [c for c, cols in candidatas.items() if len(cols) > 1]

        if ambiguos:
            nomes = ", ".join(ROTULOS_PLANILHA[c] for c in ambiguos)
            raise ErroEntrada(
                f"Cabeçalho na linha {numero} com colunas duplicadas para: "
                f"{nomes}. Mantenha apenas uma coluna para cada campo."
            )

        return numero, {c: cols[0] for c, cols in candidatas.items()}

    raise ErroEntrada(
        "Cabeçalho não encontrado nas primeiras "
        f"{LINHAS_BUSCA_CABECALHO} linhas da primeira aba. "
        "Colunas obrigatórias: Matrícula (ou Mat), "
        "Início (ou Início do vínculo, Data Inicial) e "
        "Fim (ou Final, Término, Data Final)."
    )


def ler_planilha(caminho):
    """
    Lê os vínculos da PRIMEIRA aba de um .xlsx.
    Retorna [(matricula, ano_inicio, ano_fim), ...]. Todos os erros de
    linha são reunidos e levantados juntos (ErroEntrada).
    """
    from openpyxl import load_workbook  # já exigido pelo pandas/.xlsx

    try:
        pasta_trabalho = load_workbook(caminho, data_only=True)
    except Exception as erro:
        raise ErroEntrada(
            f"Não foi possível abrir a planilha '{caminho}': {erro}"
        )

    try:
        aba = pasta_trabalho.worksheets[0]
        linhas = [
            (numero, valores)
            for numero, valores in enumerate(
                aba.iter_rows(min_row=1, values_only=True), start=1
            )
        ]
    finally:
        pasta_trabalho.close()

    numero_cabecalho, colunas = localizar_colunas(linhas)

    vinculos = []
    mensagens = []

    for numero, valores in linhas:
        if numero <= numero_cabecalho:
            continue

        if all(_vazio(v) for v in valores):
            continue

        bruto = {
            campo: (valores[indice] if indice < len(valores) else None)
            for campo, indice in colunas.items()
        }

        vinculo, erros = validar_vinculo(
            bruto, interpretar_data, aceitar_float_inteiro=True
        )

        if erros:
            for campo, valor, motivo in erros:
                mensagens.append(_formatar_erro(
                    f"Linha {numero}", ROTULOS_PLANILHA, campo, valor, motivo
                ))
        else:
            vinculos.append(vinculo)

    if mensagens:
        raise ErroEntrada(
            [f"Planilha inválida ({len(mensagens)} problema(s)):"]
            + [f"  - {m}" for m in mensagens]
        )

    if not vinculos:
        raise ErroEntrada(
            "Nenhum vínculo encontrado na primeira aba da planilha "
            "(abaixo do cabeçalho)."
        )

    for matricula, inicio, fim in vinculos:
        print(f"Vínculo lido: matrícula {matricula} ({inicio}-{fim})")

    return vinculos


# ----------------------------------------------------------------- JSON
def ler_registros_json(texto):
    """
    Interpreta --registros: uma lista JSON de objetos com
    matricula, inicio e fim. Retorna [(matricula, ano_inicio, ano_fim)].
    """
    try:
        dados = json.loads(texto)
    except json.JSONDecodeError as erro:
        raise ErroEntrada(
            f"JSON inválido em --registros: {erro.msg} "
            f"(linha {erro.lineno}, coluna {erro.colno}). "
            "No PowerShell, escape as aspas internas com crase (`\")."
        )

    if not isinstance(dados, list):
        raise ErroEntrada(
            "--registros deve ser uma LISTA JSON de objetos, "
            f"mas foi recebido {type(dados).__name__}."
        )

    if not dados:
        raise ErroEntrada("--registros está vazio: informe ao menos um vínculo.")

    vinculos = []
    mensagens = []

    for indice, item in enumerate(dados):
        local = f"registros[{indice}]"

        if not isinstance(item, dict):
            mensagens.append(
                f"{local}: esperado um objeto JSON, "
                f"recebido {type(item).__name__}."
            )
            continue

        vinculo, erros = validar_vinculo(item, interpretar_ano_json)

        if erros:
            for campo, valor, motivo in erros:
                mensagens.append(_formatar_erro(
                    local, ROTULOS_JSON, campo, valor, motivo
                ))
        else:
            vinculos.append(vinculo)

    if mensagens:
        raise ErroEntrada(
            [f"--registros inválido ({len(mensagens)} problema(s)):"]
            + [f"  - {m}" for m in mensagens]
        )

    return vinculos


# ---------------------------------------------------- Anos (modo --mat)
def interpretar_intervalo_anos(valor):
    """Aceita 'YYYY-YYYY' ou um único ano 'YYYY'. Retorna (inicio, fim)."""
    correspondencia = re.fullmatch(
        r"\s*(\d+)\s*(?:-\s*(\d+)\s*)?", valor
    )

    if correspondencia is None:
        raise ErroEntrada(
            f"Entrada '{valor}' não reconhecida. Informe um arquivo .xlsx, "
            "um ano (2019) ou um intervalo de anos (2017-2024)."
        )

    inicio = int(correspondencia.group(1))
    fim = int(correspondencia.group(2)) if correspondencia.group(2) else inicio

    for ano in (inicio, fim):
        if not ANO_MINIMO <= ano <= ANO_MAXIMO:
            raise ErroEntrada(
                f"Ano {ano} fora do intervalo permitido "
                f"({ANO_MINIMO} a {ANO_MAXIMO})."
            )

    if inicio > fim:
        raise ErroEntrada(
            "O primeiro ano deve ser menor ou igual ao segundo."
        )

    return inicio, fim


# --------------------------------------------------------- Consolidação
def consolidar_vinculos(vinculos):
    """
    {matricula: [anos ordenados sem repetição]}, preservando a ordem em
    que cada matrícula apareceu. A associação matrícula -> anos nunca é
    perdida: anos de uma matrícula não vazam para outra.
    """
    anos_por_matricula = {}

    for matricula, inicio, fim in vinculos:
        anos_por_matricula.setdefault(matricula, set()).update(
            range(inicio, fim + 1)
        )

    return {
        matricula: sorted(anos)
        for matricula, anos in anos_por_matricula.items()
    }


def agrupar_por_matriculas(anos_por_matricula):
    """
    Agrupa as matrículas que precisam do MESMO conjunto completo de anos.
    Retorna [([matriculas], [anos]), ...] na ordem em que o conjunto de
    anos apareceu pela primeira vez. Compartilhar apenas alguns anos não
    agrupa matrículas. Cada par (matrícula, ano) fica em um único grupo.
    """
    grupos = {}

    for matricula, anos in anos_por_matricula.items():
        grupos.setdefault(tuple(anos), []).append(matricula)

    return [(matriculas, list(anos)) for anos, matriculas in grupos.items()]


def anos_se_sobrepoem(grupos):
    """True se algum ano aparece em mais de um grupo (PDFs colidiriam)."""
    vistos = set()

    for _matriculas, anos in grupos:
        for ano in anos:
            if ano in vistos:
                return True
            vistos.add(ano)

    return False


def formatar_anos(anos):
    """[2017, 2018, 2019, 2022] -> '2017-2019, 2022'."""
    faixas = []

    for ano in anos:
        if faixas and ano == faixas[-1][1] + 1:
            faixas[-1][1] = ano
        else:
            faixas.append([ano, ano])

    return ", ".join(
        str(a) if a == b else f"{a}-{b}" for a, b in faixas
    )


# ------------------------------------------------------ Linha de comando
EPILOGO_AJUDA = r"""
MODOS DE EXECUÇÃO (use exatamente UM por execução)

  1) Planilha Excel (.xlsx) - primeira aba
       python src/main.py vinculos.xlsx
     A planilha precisa de um cabeçalho (nas 20 primeiras linhas) com:
       Matrícula | Início | Fim
     (colunas em qualquer ordem; colunas extras são ignoradas; variações
     como Mat, Início do vínculo, Data Inicial, Final, Término e
     Data Final são aceitas). Datas: data do Excel, DD/MM/AAAA ou
     AAAA-MM-DD.

  2) Intervalo (ou ano único) + uma matrícula
       python src/main.py 2017-2024 --mat 22057
       python src/main.py 2019 --mat 22057

  3) Lista de vínculos em JSON
       python src/main.py --registros "[{`"matricula`":`"1234`",`"inicio`":2017,`"fim`":2019}]"
     (no PowerShell, as aspas internas são escapadas com crase `)
     Cada objeto: {"matricula": 1234, "inicio": 2017, "fim": 2019}

Anos aceitos: {min} a {max}. Anos repetidos/sobrepostos são processados
uma única vez por matrícula.

PROCESSAMENTO EM LOTE (todos os modos)
  Cada vínculo é expandido para todos os anos (início..fim, inclusive) e
  consolidado por matrícula (duplicadas são unidas). O Gerador é aberto uma
  vez e todas as matrículas são selecionadas juntas. Para cada lançamento,
  todos os anos distintos da união são processados em ordem crescente. O
  código é preenchido no primeiro ano de cada lançamento; nos anos seguintes,
  somente o ano muda. A ordem dos lançamentos é 619 e depois 682.

DESTINO DOS PDFs (prioridade)
  1. --pasta, se informada (qualquer modo). Criada se não existir.
  2. --registros com MAIS DE UMA matrícula distinta: --pasta é OBRIGATÓRIA
     (conta matrículas distintas após consolidar, não objetos JSON).
  3. Automático, sem --pasta:
       planilha (.xlsx)                -> mesma pasta da planilha;
       --mat / --registros (1 matrícula) -> pasta do servidor, pelo nome lido
                                          na janela, em DIRETORIO_SERVIDORES.
     Se o nome não puder ser identificado, nada é gerado.

RETORNO (--retorno ARQUIVO.json, somente com --registros)
  JSON gravado de forma atômica, no formato do AutoFicha:
    status (sucesso|parcial|falha), sucesso (bool), pastas_processadas,
    total_pastas, total_fichas_salvas, falhas [{pasta, ano, motivo}], erro.
  Só contam PDFs existentes, não vazios e gerados/atualizados nesta execução.

EXEMPLOS
  python src/main.py vinculos.xlsx
  python src/main.py 2017-2024 --mat 22057
  python src/main.py --registros "[...]" --pasta "D:\Fichas" --retorno ret.json
""".replace("{min}", str(ANO_MINIMO)).replace("{max}", str(ANO_MAXIMO))


def criar_parser():
    parser = argparse.ArgumentParser(
        description="Bot de automação do sistema de Recursos Humanos.",
        usage=(
            "main.py ARQUIVO.xlsx | ANOS --mat MATRICULA | "
            "--registros JSON  [--pasta PASTA] [--retorno ARQUIVO] "
            "[--perf] [--rapido] [--sem-cache]"
        ),
        epilog=EPILOGO_AJUDA,
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )

    parser.add_argument(
        "entrada",
        nargs="?",
        help=(
            "Modo 1: arquivo .xlsx com os vínculos. "
            "Modo 2: ano (2019) ou intervalo (2017-2024), junto com --mat."
        ),
    )

    parser.add_argument(
        "--mat",
        type=str,
        help="Modo 2: matrícula associada a todos os anos informados.",
    )

    parser.add_argument(
        "--registros",
        type=str,
        help=(
            "Modo 3: lista JSON de vínculos, ex.: "
            '[{"matricula": "1234", "inicio": 2017, "fim": 2019}]'
        ),
    )

    parser.add_argument(
        "--registros-arquivo",
        type=Path,
        help="Modo 3: lê a lista JSON de vínculos diretamente de um arquivo.",
    )

    parser.add_argument(
        "--pasta",
        type=Path,
        help=(
            "Pasta de destino dos PDFs (prioridade máxima). "
            "Criada automaticamente se não existir."
        ),
    )

    parser.add_argument(
        "--retorno",
        type=Path,
        help="No modo --registros, grava neste JSON a pasta de salvamento utilizada.",
    )

    parser.add_argument(
        "--perf",
        action="store_true",
        help="(Opcional) Exibe relatório detalhado de tempos ao final.",
    )

    parser.add_argument(
        "--rapido",
        action="store_true",
        help=(
            "(Opcional) Reduz as esperas internas do pywinauto "
            "(Timings.fast()). Teste antes de usar no dia a dia."
        ),
    )

    parser.add_argument(
        "--sem-cache",
        action="store_true",
        help=(
            "(Opcional) Desativa o cache de controles e busca tudo "
            "de novo, como na versão original."
        ),
    )

    return parser


def resolver_entrada(parser, args):
    """
    Valida os argumentos e TODOS os dados antes de qualquer automação.
    Retorna (modo, vinculos, caminho_planilha_ou_None).
    """
    tem_registros = args.registros is not None or args.registros_arquivo is not None

    if args.registros is not None and args.registros_arquivo is not None:
        parser.error("use --registros ou --registros-arquivo, não ambos.")

    if args.entrada is None and not tem_registros:
        parser.error(
            "informe exatamente um modo: ARQUIVO.xlsx, "
            "ANOS --mat MATRICULA ou --registros JSON."
        )

    if args.entrada is not None and tem_registros:
        parser.error(
            "use exatamente um modo por execução: --registros não pode ser "
            "combinado com arquivo .xlsx ou intervalo de anos."
        )

    if args.retorno is not None and not tem_registros:
        parser.error("--retorno só pode ser usado junto com --registros.")

    if tem_registros:
        if args.mat is not None:
            parser.error("--mat não pode ser usado com --registros.")

        texto_registros = args.registros
        if args.registros_arquivo is not None:
            try:
                texto_registros = args.registros_arquivo.read_text(encoding="utf-8-sig")
            except OSError as erro:
                raise ErroEntrada(
                    f"Não foi possível ler o arquivo de --registros-arquivo "
                    f"{args.registros_arquivo}: {erro}"
                )

        return MODO_JSON, ler_registros_json(texto_registros), None

    if args.entrada.lower().endswith(".xlsx"):
        if args.mat is not None:
            parser.error("--mat não pode ser usado com planilha .xlsx.")

        caminho = Path(args.entrada)

        if not caminho.exists():
            raise ErroEntrada(f"Planilha não encontrada: {caminho}")

        if not caminho.is_file():
            raise ErroEntrada(
                f"O caminho informado não é um arquivo: {caminho}"
            )

        return MODO_PLANILHA, ler_planilha(caminho), caminho

    # Modo 2: ano ou intervalo + --mat
    if args.mat is None:
        parser.error("o modo de anos exige --mat MATRICULA.")

    inicio, fim = interpretar_intervalo_anos(args.entrada)

    try:
        matricula = interpretar_matricula(args.mat)
    except _ErroCampo as erro:
        raise ErroEntrada(
            f"--mat inválida: {erro.motivo} "
            f"(valor encontrado: {args.mat!r})."
        )

    return MODO_ANOS, [(matricula, inicio, fim)], None


def validar_pasta_gravavel(pasta, origem="destino"):
    """Cria a pasta (se preciso) e confirma que é possível gravar nela."""
    try:
        pasta.mkdir(parents=True, exist_ok=True)

        if not pasta.is_dir():
            raise ErroEntrada(f"{origem}: o caminho não é uma pasta: {pasta}")

        with tempfile.NamedTemporaryFile(
            dir=pasta, prefix=".autofaltas_", suffix=".tmp"
        ):
            pass
    except ErroEntrada:
        raise
    except OSError as erro:
        raise ErroEntrada(
            f"{origem}: não foi possível criar/gravar na pasta {pasta}: {erro}"
        )

    return pasta


def resolver_pasta_explicita(args, modo):
    """
    Retorna a pasta indicada em --pasta (criada e validada) ou None para
    usar a lógica automática.
    """
    if args.pasta is None:
        return None

    pasta = args.pasta.resolve()

    if pasta.exists() and not pasta.is_dir():
        raise ErroEntrada(f"--pasta: o caminho não é uma pasta: {pasta}")

    return validar_pasta_gravavel(pasta, "--pasta")


def validar_destinos(args, modo, anos_por_matricula, caminho_planilha):
    """
    Valida os destinos ANTES de qualquer automação. Retorna a pasta
    explícita (ou None). A exigência de --pasta usa matrículas DISTINTAS
    após a consolidação, não a quantidade de objetos JSON.
    """
    if (
        modo == MODO_JSON
        and args.pasta is None
        and len(anos_por_matricula) > 1
    ):
        raise ErroEntrada(
            "--registros com mais de uma matrícula distinta "
            f"({len(anos_por_matricula)}) exige --pasta com o destino "
            "dos PDFs."
        )

    pasta_explicita = resolver_pasta_explicita(args, modo)

    if pasta_explicita is None:
        if modo == MODO_PLANILHA:
            validar_pasta_gravavel(
                caminho_planilha.resolve().parent, "pasta da planilha"
            )
        else:
            validar_pasta_gravavel(
                DIRETORIO_SERVIDORES.resolve(), "pasta padrão dos servidores"
            )

    return pasta_explicita


# ======================================================================
# ENTRADA DE DADOS (AUTOMAÇÃO)
# ======================================================================
@cronometrar()
def colar_texto(controle, valor):
    """
    Foca o controle UMA vez, copia o valor e cola substituindo o conteúdo.
    set_foreground=False evita que type_keys refaça set_focus a cada chamada
    (por padrão o pywinauto chama set_focus dentro de cada type_keys).
    """
    controle.set_focus()

    pyperclip.copy(str(valor))

    controle.type_keys("^a", set_foreground=False)
    controle.type_keys("^v", set_foreground=False)


@cronometrar()
def selecionar_funcionario(matricula):
    janela = exigir_janela(TITULO_JANELA_PRINCIPAL)

    controle = obter_controle(
        "campo_funcionario", janela, encontrar_campo_funcionario
    )

    if controle is None:
        raise RuntimeError("Campo de matrícula não encontrado.")

    print(
        f"Preenchendo matrícula {matricula} "
        f"(handle atual: {controle.handle})"
    )

    colar_texto(controle, matricula)
    
    # Mesmo comportamento do original: foca o campo antes do ENTER.
    controle.set_focus()
    controle.type_keys("{ENTER}", set_foreground=False)


@cronometrar()
def selecionar_funcionarios(dados):
    print(f"Selecionando {len(dados)} funcionários...")

    for matricula, nome in dados:
        print(f"Selecionando: {matricula} - {nome}")

        try:
            selecionar_funcionario(matricula)
        except Exception as erro:
            raise RuntimeError(
                f"Falha ao selecionar a matrícula {matricula}: {erro}"
            )

        time.sleep(PAUSA_APOS_SELECIONAR_FUNCIONARIO)


@cronometrar()
def preencher_ano(ano, janela):
    controle = obter_controle("campo_ano", janela, encontrar_campo_ano)

    if controle is None:
        raise RuntimeError("Campo de ano não encontrado.")

    print(
        f"Preenchendo ano {ano} "
        f"(handle atual: {controle.handle})"
    )

    colar_texto(controle, ano)

    controle.type_keys("{ENTER}", set_foreground=False)


@cronometrar()
def preencher_lancamento(valor, janela):
    controle = obter_controle(
        "campo_lancamento", janela, encontrar_campo_lancamento
    )

    if controle is None:
        raise RuntimeError("Campo de lançamento não encontrado.")

    print(
        f"Preenchendo lançamento {valor} "
        f"(handle atual: {controle.handle})"
    )

    colar_texto(controle, valor)


# ======================================================================
# PREVIEW / IMPRESSÃO / PDF
# ======================================================================
def clicar_botao_preview():
    janela = exigir_janela(TITULO_LANCAMENTOS_ESPECIFICOS)
    janela.set_focus()

    time.sleep(PAUSA_ANTES_CLIQUE_PREVIEW)

    x = 306
    y = 39

    print(f"Clicando no botão em ({x}, {y})...")

    mouse.click(coords=(x, y))

    print("Botão clicado.")


@cronometrar()
def imprimir_como_pdf(ano, codigo_lancamento, pasta_saida):
    janela = exigir_janela(TITULO_IMPRIMIR)
    janela.set_focus()

    print("Janela de impressão encontrada.")

    combo_impressora = None

    for controle in janela.descendants(class_name="TComboBox"):
        try:
            if "Microsoft Print to PDF" in controle.texts():
                combo_impressora = controle
                break
        except Exception:
            pass

    if combo_impressora is None:
        print("ComboBox da impressora não encontrada.")
        return False

    print("Selecionando Microsoft Print to PDF...")

    try:
        combo_impressora.select("Microsoft Print to PDF")
    except Exception as e:
        print("Erro ao selecionar impressora:", e)
        return False

    time.sleep(PAUSA_APOS_SELECIONAR_IMPRESSORA)

    botao_ok = None

    for controle in janela.descendants(class_name="TButton"):
        try:
            if controle.window_text() == "OK":
                botao_ok = controle
                break
        except Exception:
            pass

    if botao_ok is None:
        print("Botão OK da impressão não encontrado.")
        return False

    print("Clicando em OK da impressão...")

    botao_ok.click()

    return salvar_pdf(ano, codigo_lancamento, pasta_saida)


def confirmar_sobrescrita_pdf(janela):
    print("Verificando confirmação de sobrescrita...")

    janela.type_keys("{LEFT}")

    janela.type_keys("{ENTER}")

    print("Confirmação de sobrescrita enviada.")


def aguardar_arquivo_pdf(caminho_pdf, mtime_antes, time_limit=TEMPO_ARQUIVO_PDF):
    """
    Espera o PDF existir, ter conteúdo e (se já existia) ter sido regravado.
    Se o tempo estourar, devolve apenas se o arquivo existe.
    """
    limite = time.monotonic() + time_limit

    while True:
        try:
            info = caminho_pdf.stat()

            if info.st_size > 0 and (
                mtime_antes is None or info.st_mtime_ns != mtime_antes
            ):
                return True
        except OSError:
            pass

        if time.monotonic() >= limite:
            break

        time.sleep(INTERVALO_VERIFICACAO)

    if caminho_pdf.exists():
        print(
            "[AVISO] O arquivo existe, mas não foi atualizado "
            f"em {time_limit}s (pode ser o PDF antigo)."
        )
        return True

    return False


@cronometrar()
def salvar_pdf(ano, codigo_lancamento, pasta_saida):
    janela = exigir_janela(TITULO_SAIDA_IMPRESSAO)
    janela.set_focus()
    hwnd_salvar = janela.handle

    pasta_saida.mkdir(parents=True, exist_ok=True)

    caminho_pdf = pasta_saida / f"FALTAS {codigo_lancamento} {ano}.pdf"

    print("Pasta de saída:", pasta_saida)
    print("Arquivo:", caminho_pdf)

    campo_nome = None

    for controle in janela.descendants(class_name="Edit"):
        try:
            if controle.rectangle().width() > 500:
                campo_nome = controle
                break
        except Exception:
            pass

    if campo_nome is None:
        print("Campo do nome do arquivo não encontrado.")
        return False

    colar_texto(campo_nome, caminho_pdf)

    botao_salvar = None

    for controle in janela.descendants(class_name="Button"):
        try:
            if controle.window_text() == "Sa&lvar":
                botao_salvar = controle
                break
        except Exception:
            pass

    if botao_salvar is None:
        print("Botão Salvar não encontrado.")
        return False

    try:
        mtime_antes = caminho_pdf.stat().st_mtime_ns
    except OSError:
        mtime_antes = None

    botao_salvar.click()

    print("Comando de salvar enviado.")

    # Espera determinística: ou aparece a confirmação de sobrescrita,
    # ou a janela "Salvar como" fecha sozinha.
    limite = time.monotonic() + TEMPO_LIMITE

    while time.monotonic() < limite:
        confirmacao = localizar_janela(TITULO_SOBRESCREVER)

        if confirmacao is not None:
            confirmacao.set_focus()
            confirmar_sobrescrita_pdf(confirmacao)
            break

        if not _janela_visivel(hwnd_salvar):
            break

        time.sleep(INTERVALO_VERIFICACAO)

    aguardar_fechamento(hwnd_salvar, TEMPO_LIMITE)

    if aguardar_arquivo_pdf(caminho_pdf, mtime_antes):
        print("PDF salvo:", caminho_pdf)
        return True

    print("PDF não encontrado após salvar:", caminho_pdf)
    return False


def fechar_preview():
    janela = aguardar_janela(TITULO_LANCAMENTOS_ESPECIFICOS)

    if janela is None:
        print("Preview não encontrado para fechar.")
        return False

    try:
        hwnd = janela.handle
        janela.set_focus()
        janela.close()
    except Exception as erro:
        print(f"Erro ao fechar o preview: {erro}")
        return False

    # Garante que o preview antigo sumiu antes do próximo ano começar.
    aguardar_fechamento(hwnd)

    print("Preview fechado.")
    return True


@cronometrar()
def processar_resultado(ano, codigo_lancamento, pasta_saida):
    print("Aguardando resultado...")

    clicar_botao_preview()

    salvo = imprimir_como_pdf(ano, codigo_lancamento, pasta_saida)

    if salvo:
        if not fechar_preview():
            raise RuntimeError(
                "PDF salvo, mas o preview não pôde ser fechado."
            )

        return True

    return False

# =========================================================================
# SISTEMA DE ABERTURA DA JANELA DE FICHA FINANCEIRA - GERADOR DE RELATORIOS
# =========================================================================
def folhaInicio():

    print()
    print("=" * 80)
    print("EXECUTANDO FOLHA INÍCIO")
    print("=" * 80)

    print(f"Script: {SCRIPT}")
    print(f"Existe: {SCRIPT.exists()}")
    print(f"Diretório: {SCRIPT.parent}")
    print(f"Diretório existe: {SCRIPT.parent.exists()}")

    if not SCRIPT.exists():

        print(
            "ERRO: main.py do FolhaInicio não encontrado."
        )

        return None

    if not SCRIPT.parent.is_dir():

        print(
            "ERRO: diretório do FolhaInicio inválido."
        )

        return None

    processo = subprocess.Popen(
        ["python", str(SCRIPT)],
        cwd=str(SCRIPT.parent)
    )

    return processo

def _construir_arvore_janelas():
    """
    Enumera as janelas uma única vez (Desktop win32), aplica os filtros originais
    e monta a hierarquia (filhas via GA_PARENT, proprietárias via GW_OWNER).

    Retorna (nos, raizes, raiz_de):
      nos     : {hwnd: {"titulo": str, "filhos": [hwnd, ...]}}  (ordem de enumeração)
      raizes  : [hwnd, ...] janelas sem relação com outra janela exibida
      raiz_de : {hwnd: hwnd_da_raiz} árvore à qual cada janela pertence
    """
    import ctypes
    from ctypes import wintypes
    from pywinauto import Desktop

    ignorar = {
        "lidDialog",
        "DataSetValidDialog",
        "Chart editor",
        "Editor de Cross-tab",
        "Dictionary editor",
        "Rich Edit",
        "Task Host Window",
        "CDA Server",
        "RadeonSoftware",
        "WUIconWindow",
        "OneDrive",
        "ad_msg_wnd",
        "Window",
        "Program Manager",
        "Default IME",
        "M",
    }

    user32 = ctypes.WinDLL("user32", use_last_error=True)
    user32.GetWindow.argtypes = [wintypes.HWND, wintypes.UINT]
    user32.GetWindow.restype = wintypes.HWND
    user32.GetAncestor.argtypes = [wintypes.HWND, wintypes.UINT]
    user32.GetAncestor.restype = wintypes.HWND
    user32.GetDesktopWindow.argtypes = []
    user32.GetDesktopWindow.restype = wintypes.HWND

    GW_OWNER = 4
    GA_PARENT = 1
    desktop_hwnd = user32.GetDesktopWindow()

    # 1) Descoberta + filtros originais
    nos = {}
    ordem = []
    try:
        janelas = Desktop(backend="win32").windows()
    except Exception:
        janelas = []

    for janela in janelas:
        try:
            titulo = janela.window_text().strip()

            if not titulo:
                continue

            if titulo in ignorar:
                continue

            if "GDI+ Window" in titulo:
                continue

            if "cmd.exe" in titulo.lower():
                continue

            if "C:\\Windows" in titulo:
                continue

            if "AMD" in titulo:
                continue

            if "Microsoft" in titulo:
                continue

            if "Realtek" in titulo:
                continue

            if "Bluetooth" in titulo:
                continue

            if "HiddenFax" in titulo:
                continue

            if ".NET-BroadcastEventWindow" in titulo:
                continue

            hwnd = janela.handle
            if hwnd in nos:
                continue

            nos[hwnd] = {"titulo": titulo, "filhos": []}
            ordem.append(hwnd)

        except Exception:
            # janela deixou de existir durante a consulta
            pass

    # 2) Relação direta: filha real (GA_PARENT) > proprietária (GW_OWNER)
    def pai_direto(hwnd):
        pai = user32.GetAncestor(hwnd, GA_PARENT)
        if pai and pai != desktop_hwnd:
            return pai
        return user32.GetWindow(hwnd, GW_OWNER) or None

    # 3) Sobe a cadeia até um ancestral presente entre as janelas descobertas
    def resolver_pai(hwnd):
        visitados = {hwnd}
        candidato = pai_direto(hwnd)
        while candidato and candidato not in visitados:
            if candidato in nos:
                return candidato
            visitados.add(candidato)
            candidato = pai_direto(candidato)
        return None

    pais = {}
    raizes = []
    for hwnd in ordem:
        try:
            pai = resolver_pai(hwnd)
        except Exception:
            pai = None
        pais[hwnd] = pai
        if pai is None:
            raizes.append(hwnd)
        else:
            nos[pai]["filhos"].append(hwnd)

    # 4) Raiz de cada janela (com memoização e proteção contra ciclos)
    raiz_de = {}
    for hwnd in ordem:
        if hwnd in raiz_de:
            continue
        caminho = []
        atual = hwnd
        while atual is not None and atual not in raiz_de and atual not in caminho:
            caminho.append(atual)
            atual = pais[atual]
        raiz = raiz_de[atual] if atual in raiz_de else caminho[-1]
        for h in caminho:
            raiz_de[h] = raiz

    return nos, raizes, raiz_de


def deve_ser_resetado(*titulos):
    """
    True  -> alguma árvore encontrada possui janela não informada.
    False -> nenhuma árvore encontrada possui janela não informada.
    """

    alvo = {str(t).strip() for t in titulos}

    print("\n" + "=" * 70)
    print("[ARVORE] Verificando existência de janelas inesperadas")
    print("=" * 70)

    print(f"[ALVO] {alvo}")

    if not alvo:
        print("[AVISO] Nenhum título informado.")
        return False

    try:
        nos, raizes, raiz_de = _construir_arvore_janelas()

        print(f"[INFO] Janelas identificadas: {len(nos)}")
        print(f"[INFO] Árvores identificadas: {len(raizes)}")

        encontrados = {
            h: no
            for h, no in nos.items()
            if no["titulo"].strip() in alvo
        }

        # Regra obrigatória: nenhum título encontrado -> False imediato.
        # Outras janelas independentes nunca são motivo para retornar True.
        if not encontrados:
            print("\n[RESULTADO] True")
            print("[MOTIVO] Nenhum dos títulos informados foi encontrado (iniciar do zero).")
            
            return True

        # A partir daqui pelo menos um título foi confirmado.
        arvores = {raiz_de[h] for h in encontrados}

        print(f"\n[ENCONTRADOS] {len(encontrados)}")

        for hwnd, no in encontrados.items():
            raiz = raiz_de[hwnd]
            print(
                f"  [OK] {no['titulo']} "
                f"| HWND={hwnd} "
                f"| Raiz={nos[raiz]['titulo']}"
            )

        print(f"\n[INFO] Árvores relevantes: {len(arvores)}")

        inesperadas = []

        for hwnd, no in nos.items():
            raiz = raiz_de[hwnd]

            if raiz not in arvores:
                continue

            titulo = no["titulo"].strip()

            if titulo not in alvo:
                inesperadas.append((hwnd, titulo, raiz))

        if inesperadas:
            print(f"\n[ALERTA] {len(inesperadas)} janela(s) inesperada(s):")

            for hwnd, titulo, raiz in inesperadas:
                print(f"  [!] {titulo} | HWND={hwnd}")
                print(f"      Árvore: {nos[raiz]['titulo']}")

            print("\n[RESULTADO] True")
            print("[MOTIVO] Existem janelas fora dos títulos informados.")
            
            return True

        print("\n[RESULTADO] False")
        print("[MOTIVO] Todas as janelas das árvores correspondentes foram autorizadas.")

        return False

    except Exception as erro:
        print(f"\n[ERRO] Falha ao verificar árvore: {erro}")
        raise

    finally:
        print("=" * 70 + "\n")

@cronometrar()
def ligar_janela_ficha():
    """Abre o sistema (FolhaInicio) e chega ao Gerador pelos atalhos de menu."""
    # verificação rápida se está ligada a outra janela (Gerador aberto de um
    # grupo anterior conta como inesperado -> reinicia e limpa a seleção)
    if deve_ser_resetado(
        TITULO_INICIAL,
        TITULO_TESTE,
        TITULO_PRINCIPAL,
        TITULO_CADASTRO_FUNCIONARIOS,
        TITULO_PREPARANDO_RELATORIOS
    ):
        ultimo_erro = None

        for tentativa in range(1, TENTATIVAS_FOLHA_INICIO + 1):
            try:
                processo = folhaInicio()

                if processo is None:
                    raise RuntimeError("Não foi possível iniciar o FolhaInicio.")

                print(f"Aguardando o FolhaInicio terminar (até {TEMPO_FOLHA_INICIO} s)...")

                try:
                    codigo = processo.wait(timeout=TEMPO_FOLHA_INICIO)
                except subprocess.TimeoutExpired:
                    processo.terminate()
                    raise TimeoutError(
                        f"O FolhaInicio não terminou em {TEMPO_FOLHA_INICIO} segundos."
                    )

                if codigo != 0:
                    raise RuntimeError(
                        f"O FolhaInicio terminou com erro (código {codigo})."
                    )

                print("FolhaInicio concluído.")
                ultimo_erro = None
                break
            except Exception as erro:
                ultimo_erro = erro
                print(
                    f"[ERRO] FolhaInicio, tentativa "
                    f"{tentativa}/{TENTATIVAS_FOLHA_INICIO}: {erro}"
                )

        if ultimo_erro is not None:
            raise RuntimeError(
                f"Falha ao abrir/reiniciar o Gerador após "
                f"{TENTATIVAS_FOLHA_INICIO} tentativa(s): {ultimo_erro}"
            )

    janela = exigir_janela(TITULO_INICIAL)
    janela.set_focus()

    for tecla in ATALHO_FICHA:
        keyboard.send_keys(tecla, vk_packet=False)
        time.sleep(INTERVALO_TECLAS)

    # Executar seta para baixo 30 vezes
    pyautogui.press(
        "down",
        presses=30,
        interval=.001
    )

    # Confirmar com Enter
    pyautogui.press("enter")

    return exigir_janela(TITULO_JANELA_PRINCIPAL)


# ======================================================================
# FLUXO PRINCIPAL
# ======================================================================
def _assinatura_arquivo(caminho):
    """(mtime_ns, tamanho) do arquivo, ou None se não existir."""
    try:
        info = caminho.stat()
        return (info.st_mtime_ns, info.st_size)
    except OSError:
        return None


def _pdf_novo(caminho, assinatura_antes):
    """True se o PDF existe, não é vazio e foi criado/regravado nesta execução."""
    atual = _assinatura_arquivo(caminho)

    if atual is None or atual[1] <= 0:
        return False

    return assinatura_antes is None or atual != assinatura_antes


def processar_anos(caminho_saida, anos, codigo_lancamento,
                   registro=None, contexto=""):
    """
    Processa cada ano da lista (já consolidada e sem repetições).
    Retorna a lista de anos cujo PDF foi gerado e confirmado nesta execução.
    Exceções (estado da tela incerto) sobem para o chamador, que interrompe
    o lote.
    """
    concluidos = []
    prefixo = f"{contexto}: " if contexto else ""

    def falha(motivo, ano):
        if registro is not None:
            registro.registrar_falha(prefixo + motivo, ano, caminho_saida)

    for ano in anos:

        with medir(f"ano completo (lançamento {codigo_lancamento})"):

            print()
            print("=" * 60)
            print(
                f"PROCESSANDO ANO {ano} - "
                f"LANÇAMENTO {codigo_lancamento}"
            )
            print("=" * 60)

            janela = exigir_janela(TITULO_JANELA_PRINCIPAL)
            janela.set_focus()

            preencher_ano(ano, janela)
            time.sleep(PAUSA_ENTRE_CAMPOS)

            # O código permanece no campo entre os anos. Preenchemos no
            # primeiro ano de cada ciclo (e novamente ao trocar o código).
            if ano == anos[0]:
                preencher_lancamento(codigo_lancamento, janela)
                time.sleep(PAUSA_ENTRE_CAMPOS)

            # Clicar no botão OK do Gerador
            botao = obter_controle("botao_ok", janela, encontrar_botao_ok)

            if botao is None:
                raise RuntimeError(
                    f"Botão OK não encontrado (ano {ano}, "
                    f"lançamento {codigo_lancamento})."
                )

            caminho_pdf = (
                caminho_saida / f"FALTAS {codigo_lancamento} {ano}.pdf"
            )
            assinatura_antes = _assinatura_arquivo(caminho_pdf)

            print("Clicando em OK")

            botao.click()

            salvo = processar_resultado(ano, codigo_lancamento, caminho_saida)

            if salvo and _pdf_novo(caminho_pdf, assinatura_antes):
                print()
                print("[OK] PDF CONFIRMADO:")
                print(caminho_pdf)
                print(f"Tamanho: {caminho_pdf.stat().st_size:,} bytes")

                if registro is None or registro.registrar_pdf(caminho_pdf):
                    concluidos.append(ano)
                else:
                    falha("PDF inexistente ou vazio após o salvamento", ano)

            elif salvo:
                print()
                print("[ERRO] O PDF não foi gerado/atualizado nesta execução:")
                print(caminho_pdf)
                falha(
                    f"PDF do lançamento {codigo_lancamento} não foi "
                    "gerado ou atualizado nesta execução",
                    ano,
                )

            else:
                print()
                print(
                    f"[ERRO] Falha ao gerar "
                    f"FALTAS {codigo_lancamento} {ano}.pdf"
                )
                falha(
                    f"Falha ao gerar PDF do lançamento {codigo_lancamento}",
                    ano,
                )

    return concluidos


def ler_codigos_selecionados(janela):
    """Códigos (int) dos funcionários listados como selecionados no Gerador."""
    codigos = set()

    for listbox in janela.descendants(class_name="TListBox"):
        try:
            itens = listbox.texts()
        except Exception:
            continue

        for item in itens:
            item = item.strip()

            if " - " not in item:
                continue

            codigo, nome = item.split(" - ", 1)
            codigo = codigo.strip()

            if codigo.isdigit() and nome.strip():
                codigos.add(int(codigo))

    return codigos


def verificar_selecao_vazia(janela):
    """Garante que a seleção inicial do Gerador está vazia."""
    restantes = ler_codigos_selecionados(janela)

    if restantes:
        raise RuntimeError(
            "A seleção inicial não está vazia; matrículas ainda "
            f"selecionadas: {', '.join(map(str, sorted(restantes)))}."
        )


def confirmar_selecao(janela, matriculas):
    """Confere se a seleção do Gerador é exatamente a do lote."""
    esperados = {int(m) for m in matriculas}
    selecionados = ler_codigos_selecionados(janela)

    faltantes = sorted(esperados - selecionados)
    extras = sorted(selecionados - esperados)

    if faltantes:
        raise RuntimeError(
            "Matrícula(s) não localizada(s) ou não selecionada(s): "
            f"{', '.join(map(str, faltantes))}."
        )

    if extras:
        raise RuntimeError(
            "A seleção contém matrícula(s) fora do lote: "
            f"{', '.join(map(str, extras))}."
        )

    print(f"[OK] Seleção confirmada: {', '.join(map(str, sorted(esperados)))}")


def executar_lote_no_gerador(matriculas, anos, anos_por_matricula, janela, modo,
                             caminho_planilha, pasta_explicita, registro,
                             retorno=None, rapido=False):
    """
    Executa o lote: seleciona todas as matrículas uma vez e processa a união
    dos anos em cada lançamento.
    Levanta exceção (sem gerar nada) se a seleção não for confirmada.
    """
    rotulo = f"Lote (matrículas {', '.join(matriculas)})"

    if rapido:
        Timings.fast()

    if VERIFICAR_SELECAO_VAZIA:
        verificar_selecao_vazia(janela)

    print(f"Matriculas passadas: {matriculas}")

    selecionar_funcionarios(
        [(m, "Matrícula informada") for m in matriculas]
    )
    confirmar_selecao(janela, matriculas)

    pasta_saida = definir_pasta_grupo(
        modo, matriculas, caminho_planilha, pasta_explicita,
        len(matriculas),
    )

    concluidos_por_ano = {}

    for codigo_lancamento in CODIGOS_LANCAMENTO:
        print()
        print("#" * 60)
        print(f"INICIANDO LANÇAMENTO {codigo_lancamento}")
        print("#" * 60)

        with medir(f"TOTAL lançamento {codigo_lancamento}"):
            feitos = processar_anos(
                pasta_saida, anos, codigo_lancamento, registro,
                contexto=f"{rotulo}, lançamento {codigo_lancamento}",
            )

        for ano in feitos:
            concluidos_por_ano.setdefault(ano, set()).add(codigo_lancamento)

        gravar_parcial(retorno, registro)

    anos_completos = [
        ano for ano in anos
        if concluidos_por_ano.get(ano, set()) >= set(CODIGOS_LANCAMENTO)
    ]
    for ano in anos_completos:
        registro.combinacoes_concluidas += sum(
            ano in anos_matricula
            for anos_matricula in anos_por_matricula.values()
        )
    for matricula, anos_matricula in anos_por_matricula.items():
        if all(ano in anos_completos for ano in anos_matricula):
            registro.matriculas_processadas.add(matricula)


def gravar_parcial(retorno, registro):
    if retorno is not None:
        gravar_retorno(
            retorno, registro, False, "Execução ainda não concluída."
        )


def executar_lote(modo, caminho_planilha, pasta_explicita,
                  anos_por_matricula, registro, retorno=None, rapido=False):
    """
    Abre o Gerador uma vez para todas as matrículas e para a união dos anos.
    """
    matriculas = list(anos_por_matricula)
    anos = sorted({ano for lista in anos_por_matricula.values() for ano in lista})
    rotulo = f"Lote (matrículas {', '.join(matriculas)})"
    print("\n" + "#" * 60)
    print(f"LOTE - todas as matrículas; anos: {formatar_anos(anos)}")
    print("#" * 60)
    try:
        janela = ligar_janela_ficha()
        executar_lote_no_gerador(
            matriculas, anos, anos_por_matricula, janela, modo,
            caminho_planilha, pasta_explicita, registro, retorno, rapido,
        )
        registro.lotes_processados += 1
    except Exception as erro:
        registro.lotes_com_falha += 1
        registro.registrar_falha(f"{rotulo}: {erro}")
        print(f"[ERRO] {rotulo}: {erro}")
    gravar_parcial(retorno, registro)


def obter_nome_funcionario(janela):
    listboxes = janela.descendants(class_name="TListBox")

    for listbox in listboxes:
        try:
            for item in listbox.texts():
                item = item.strip()

                if " - " not in item:
                    continue

                codigo, nome = item.split(" - ", 1)

                if codigo.strip().isdigit() and nome.strip():
                    return nome.strip()

        except Exception:
            pass

    return None


def obter_pasta_servidor(nome_funcionario):
    nome = re.sub(r'[<>:"/\\|?*]', "_", nome_funcionario)
    nome = nome.strip().rstrip(".")

    if not nome:
        raise ValueError("O nome do servidor está vazio.")

    return DIRETORIO_SERVIDORES / nome


def _pasta_do_servidor_selecionado(matricula):
    """Lógica original do modo --mat: pasta individual do servidor."""
    janela = exigir_janela(TITULO_JANELA_PRINCIPAL)
    janela.set_focus()
    nome_funcionario = obter_nome_funcionario(janela)

    if not nome_funcionario:
        raise RuntimeError(
            f"Não foi possível identificar o nome do servidor "
            f"da matrícula {matricula}. "
            "Nenhum relatório será gerado."
        )

    pasta_saida = obter_pasta_servidor(nome_funcionario)
    pasta_saida.mkdir(parents=True, exist_ok=True)

    print()
    print("=" * 60)
    print(f"Matrícula: {matricula}")
    print(f"Servidor: {nome_funcionario}")
    print(f"Pasta de saída: {pasta_saida}")
    print("=" * 60)

    return pasta_saida


def definir_pasta_grupo(modo, matriculas, caminho_planilha,
                        pasta_explicita, total_matriculas,
                        numero_grupo=None, usar_subpastas=False):
    """
    Prioridade: --pasta (já resolvida) > lógica automática
    (planilha -> pasta da planilha; matrícula única -> pasta do servidor).
    A pasta é criada e testada para gravação antes de gerar qualquer PDF.
    """
    if pasta_explicita is not None:
        base = pasta_explicita

    elif modo == MODO_PLANILHA:
        base = caminho_planilha.resolve().parent

    elif total_matriculas == 1:
        base = _pasta_do_servidor_selecionado(matriculas[0])

    else:
        raise RuntimeError(
            "Destino indefinido: informe --pasta para várias matrículas."
        )

    if usar_subpastas and numero_grupo is not None:
        base = base / f"Grupo {numero_grupo}"

    return validar_pasta_gravavel(base.resolve(), "destino dos PDFs")


class RegistroRetorno:
    """Registra apenas PDFs existentes e não vazios para o retorno do painel."""

    def __init__(self):
        self.pdfs_por_pasta = {}
        self.falhas = []
        # Contadores só do resumo (não vão para o JSON de retorno).
        self.lotes_processados = 0
        self.lotes_com_falha = 0
        self.matriculas_processadas = set()
        self.combinacoes_concluidas = 0

    def registrar_pdf(self, caminho):
        caminho = Path(caminho)
        try:
            valido = caminho.is_file() and caminho.stat().st_size > 0
        except OSError:
            valido = False
        if valido:
            pasta = caminho.parent.as_posix()
            arquivos = self.pdfs_por_pasta.setdefault(pasta, [])
            if caminho.as_posix() not in arquivos:
                arquivos.append(caminho.as_posix())
            return True
        return False

    def registrar_falha(self, motivo, ano=None, pasta=None):
        self.falhas.append({
            "pasta": Path(pasta).as_posix() if pasta is not None else None,
            "ano": ano,
            "motivo": str(motivo),
        })

    def para_dict(self, sucesso, erro=""):
        pastas = []
        total = 0
        for pasta, arquivos in self.pdfs_por_pasta.items():
            validos = []
            for arquivo in arquivos:
                try:
                    alvo = Path(arquivo)
                    if alvo.is_file() and alvo.stat().st_size > 0:
                        validos.append(arquivo)
                except OSError:
                    continue
            if validos:
                pastas.append(pasta)
                total += len(validos)
        if sucesso and not erro and not self.falhas and total > 0:
            status = "sucesso"
        elif total > 0:
            status = "parcial"
        else:
            status = "falha"
            if not erro and not self.falhas:
                erro = "Nenhum PDF foi gerado."
        return {
            "status": status,
            "sucesso": status == "sucesso",
            "pastas_processadas": pastas,
            "total_pastas": len(pastas),
            "total_fichas_salvas": total,
            "falhas": self.falhas,
            "erro": erro,
        }


def gravar_retorno(caminho, registro, sucesso, erro=""):
    """Grava retorno no esquema do AutoFicha, de forma atômica."""
    caminho = caminho.resolve()
    try:
        caminho.parent.mkdir(parents=True, exist_ok=True)
        temporario = caminho.with_name(caminho.name + ".tmp")
        temporario.write_text(
            json.dumps(registro.para_dict(sucesso, erro), ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        os.replace(temporario, caminho)
    except OSError as erro:
        print(f"[ERRO] Não foi possível gravar o retorno em {caminho}: {erro}")


def imprimir_resumo(registro, anos_por_matricula, tempo_total):
    previstas = sum(len(anos) for anos in anos_por_matricula.values())
    dados = registro.para_dict(False)

    print("\n" + "=" * 60)
    print(" RESUMO DA EXECUÇÃO")
    print("=" * 60)
    print(
        f" Lotes processados: {registro.lotes_processados}/1"
        f" (com falha: {registro.lotes_com_falha})"
    )
    print(
        f" Matrículas processadas: {len(registro.matriculas_processadas)}"
        f"/{len(anos_por_matricula)}"
    )
    print(
        f" Combinações matrícula/ano: {registro.combinacoes_concluidas}"
        f" concluídas de {previstas} previstas"
    )
    print(f" PDFs salvos: {dados['total_fichas_salvas']}")
    print(f" Falhas: {len(registro.falhas)}")
    for falha in registro.falhas:
        ano = f" [ano {falha['ano']}]" if falha["ano"] is not None else ""
        print(f"   - {falha['motivo']}{ano}")
    print(f" Pastas utilizadas ({dados['total_pastas']}):")
    for pasta in dados["pastas_processadas"]:
        print(f"   - {pasta}")
    print(f" Tempo total: {tempo_total:.2f} segundos")
    print("=" * 60)


def main():
    global PERF_ATIVO, CACHE_ATIVO

    inicio_execucao = time.perf_counter()

    parser = criar_parser()
    args = parser.parse_args()

    PERF_ATIVO = args.perf
    CACHE_ATIVO = not args.sem_cache
    registro_retorno = RegistroRetorno()

    # ------------------------------------------------------------------
    # 1) VALIDAÇÃO COMPLETA (nenhuma janela/automação antes disto):
    #    argumentos, planilha/JSON, consolidação e destinos.
    # ------------------------------------------------------------------
    try:
        modo, vinculos, caminho_planilha = resolver_entrada(parser, args)
        anos_por_matricula = consolidar_vinculos(vinculos)
        pasta_explicita = validar_destinos(
            args, modo, anos_por_matricula, caminho_planilha
        )
    except ErroEntrada as erro:
        for mensagem in erro.mensagens:
            print(mensagem, file=sys.stderr)
        if args.retorno is not None:
            gravar_retorno(
                args.retorno, registro_retorno, False,
                "Entrada inválida: " + "\n".join(erro.mensagens),
            )
        sys.exit(2)

    total_matriculas = len(anos_por_matricula)

    print(f"Modo de entrada: {modo}")

    for matricula, anos in anos_por_matricula.items():
        print(
            f"Matrícula {matricula}: anos {formatar_anos(anos)} "
            f"({len(anos)} ano(s))"
        )

    anos_lote = sorted({ano for anos in anos_por_matricula.values() for ano in anos})
    print(
        f"1 lote: {total_matriculas} matrícula(s), "
        f"{len(anos_lote)} ano(s) distintos (uma abertura do Gerador)."
    )

    # ------------------------------------------------------------------
    # 2) AUTOMAÇÃO: todas as matrículas em uma única seleção
    # ------------------------------------------------------------------
    gravar_parcial(args.retorno, registro_retorno)

    try:
        executar_lote(
            modo, caminho_planilha, pasta_explicita,
            anos_por_matricula, registro_retorno,
            retorno=args.retorno, rapido=args.rapido,
        )
    except BaseException as erro:
        if args.retorno is not None:
            gravar_retorno(
                args.retorno, registro_retorno, False,
                f"Execução interrompida: {erro!r}",
            )
        raise

    if args.retorno is not None:
        # Um PDF por ano distinto e por código de lançamento.
        total_esperado = len(anos_lote) * len(CODIGOS_LANCAMENTO)
        total_salvos = registro_retorno.para_dict(False)["total_fichas_salvas"]
        gravar_retorno(
            args.retorno, registro_retorno,
            total_salvos == total_esperado and not registro_retorno.falhas,
        )

    tempo_total = time.perf_counter() - inicio_execucao

    imprimir_resumo(registro_retorno, anos_por_matricula, tempo_total)
    imprimir_relatorio_tempos()


if __name__ == "__main__":
    main()
