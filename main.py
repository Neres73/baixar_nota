"""
Download de notas fiscais em lote — SAP + portal web + verificação.

Lê a planilha de ocorrências do mês e baixa o PDF de cada nota, com menu no
terminal:

    1 - Baixar no SAP as notas de serviço (transação NIXNFSE)
    2 - Baixar no portal web as que não saíram pelo SAP
        (e, se nem lá, na CV04N do SAP: documento -> arquivo PDF -> Adobe)
    3 - Verificar planilha × pasta
    4 - Fluxo completo (1 → 2 → 3)
    5 - Rebaixar só o que está faltando (3 → 1 → 2 → 3)
    6 - Trocar a planilha de entrada (só nesta sessão)

O SAP só tem notas de SERVIÇO. O portal tem TODAS as notas (serviço e
material). Por isso tudo o que não sai pelo SAP — não encontrada OU erro ao
salvar o PDF — é marcado como "Portal" no relatório e baixado na etapa 2.

Todas as etapas leem a planilha pela MESMA função (ler_planilha), então o
nome do arquivo de cada linha é sempre o mesmo em todo o fluxo:
  1ª vez que a nota aparece → '12345.pdf'
  2ª vez                    → '12345 (2).pdf'  ... e assim por diante.

Configuração (planilha, pasta de destino e URL do portal) no arquivo .env —
veja o .env.example.
"""
import os
import re
import time
import shutil
import tempfile
import traceback
import unicodedata
from collections import defaultdict
from datetime import datetime, timedelta

import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter, column_index_from_string


# =====================================================================
#                       CONFIGURAÇÕES GERAIS
# =====================================================================
try:                                   # lê o .env, se o python-dotenv estiver instalado
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

# Planilha de entrada (a que VOCÊ atualiza todo mês). Dá para trocar em
# tempo de execução pela opção 6 do menu, sem editar o código.
ARQUIVO_LISTA = os.getenv("ARQUIVO_LISTA", "").strip().strip('"')
PASTA_DESTINO = os.getenv("PASTA_DESTINO", os.path.join(os.getcwd(), "notas")).strip().strip('"')

ABA = None           # None = aba ativa

# ---------- COLUNAS DA PLANILHA ----------
# O script procura as colunas PELO NOME DO CABEÇALHO (em qualquer posição e
# em qualquer uma das primeiras LINHAS_BUSCA_CABECALHO linhas), mostra o que
# achou e pede confirmação. A planilha original NÃO é alterada.
# Se o cabeçalho da sua planilha tiver outro nome, acrescente aqui (sem se
# preocupar com acento ou maiúscula).
NOMES_COL_NOTA = ["nota fiscal", "nota", "nf", "nfs-e", "nfse", "numero nf",
                  "nº nf", "numero da nota", "n nota", "nº nota"]
NOMES_COL_OCOR = ["ocorrência", "ocorrencia", "wf gaia", "ocorrência gaia",
                  "id ocorrência", "nº ocorrência"]
# Cabeçalhos com estas palavras nunca são escolhidos (ex.: "Valor da Nota").
PALAVRAS_IGNORADAS = ["valor", "data", "serie", "chave", "status", "tipo",
                      "vencimento", "emissao", "cnpj"]
LINHAS_BUSCA_CABECALHO = 10

# Usados só se o cabeçalho NÃO for encontrado pelo nome.
COL_NOTA = "D"
COL_OCOR = "H"
LINHA_INICIO = 2

# Processa só as N primeiras notas na etapa do SAP (teste). 0 = todas.
LIMITE_NOTAS = 0

# Arquivos gerados na pasta de destino
RELATORIO_EXCEL     = os.path.join(PASTA_DESTINO, "_relatorio_nfse.xlsx")
ARQUIVO_VERIFICACAO = os.path.join(PASTA_DESTINO, "_verificacao_nfse.xlsx")
PASTA_DIAGNOSTICO   = os.path.join(PASTA_DESTINO, "_diagnostico_nix")


# =====================================================================
#                       CONFIGURAÇÕES — SAP
# =====================================================================
# ---------- MODO SEGUNDO PLANO (captura do arquivo temporário) ----------
# Deixando None, o script descobre sozinho as pastas temporárias, mede o
# tempo de varredura e descarta as lentas. Depois da 1ª nota capturada,
# trava na pasta que funcionou. Para fixar:
#   PASTAS_MONITORADAS = [r"C:\Users\SEU_USUARIO\AppData\Local\Temp"]
PASTAS_MONITORADAS = None
PROFUNDIDADE_VARREDURA = 2
LIMITE_TEMPO_VARREDURA = 1.5

TIMEOUT_CAPTURA   = 8.0
INTERVALO_CAPTURA = 0.2
TAMANHO_MAXIMO_PDF = 50 * 1024 * 1024
TAMANHO_MINIMO_PDF = 2048
LEITURAS_ESTAVEIS  = 2

# Se a captura falhar, tenta o método antigo (3 pontos + Salvar como).
# Quando dispara, precisa da tela livre naquele instante.
USAR_FALLBACK_PYAUTOGUI = False

TRES_PONTOS = (800, 160)
SETAS_ATE_SALVAR = 2
ESPERA_RENDER = 3.0
ESPERA_MENU   = 0.8
TIMEOUT_PDF    = 8.0
INTERVALO_POLL = 0.2

# (EXPERIMENTAL) reaproveita a tela de seleção do NIXNFSE entre as notas
REUSAR_TELA_SELECAO = False
VOLTAS_ATE_SELECAO = 2

PARCIAL_A_CADA = 10
TIPOS_PDF_ACEITOS = ["PDF Files", "PDF (*.pdf)", "Arquivos PDF", "PDF", "Todos os arquivos (*.*)"]


# =====================================================================
#                       CONFIGURAÇÕES — NIX WEB
# =====================================================================
# Página de busca de ocorrências do portal web (fica no .env)
URL_NIX  = os.getenv("NIX_URL", "")
PERFIL_NAVEGADOR = os.path.join(os.environ.get("USERPROFILE", os.path.expanduser("~")),
                                "AppData", "Local", "nix_playwright_profile")
ESPERA_BUSCA = 10.0
TIMEOUT_RESPOSTA_PDF = 15000  # ms
COLUNA_OCORRENCIA = "WF GAIA"
# =====================================================================


# =====================================================================
#            IMPORTS "SOB DEMANDA" (só quando a etapa é usada)
# =====================================================================
# Assim a verificação roda mesmo sem SAP aberto, e o menu abre na hora
# (pywinauto e playwright demoram para importar).
win32com = pyautogui = pyperclip = Desktop = None
sync_playwright = PlaywrightTimeout = None


def _carregar_libs_sap():
    global win32com, pyautogui, pyperclip, Desktop
    if Desktop is not None:
        return
    import win32com.client          # noqa: F401  (vincula o nome global win32com)
    import pyautogui as _pyautogui
    import pyperclip as _pyperclip
    try:
        import win32ui  # noqa: F401   (só o print de janela do pywinauto usa; antivírus às vezes apaga)
    except ImportError:
        import sys as _sys
        import types
        _sys.modules["win32ui"] = types.ModuleType("win32ui")
    from pywinauto import Desktop as _Desktop
    pyautogui, pyperclip, Desktop = _pyautogui, _pyperclip, _Desktop
    pyautogui.PAUSE = 0.02


def _carregar_libs_nix():
    global sync_playwright, PlaywrightTimeout
    if sync_playwright is not None:
        return
    from playwright.sync_api import sync_playwright as _sp, TimeoutError as _te
    sync_playwright, PlaywrightTimeout = _sp, _te


# =====================================================================
#                       FUNÇÕES COMUNS
# =====================================================================
FILL_VERDE    = PatternFill("solid", fgColor="C6EFCE")
FILL_AMARELO  = PatternFill("solid", fgColor="FFEB9C")
FILL_VERMELHO = PatternFill("solid", fgColor="FFC7CE")
FILL_TITULO   = PatternFill("solid", fgColor="1F3864")
FILL_CABEC    = PatternFill("solid", fgColor="2E75B6")
FONTE_TITULO  = Font(name="Calibri", bold=True, size=14, color="FFFFFF")
FONTE_CABEC   = Font(name="Calibri", bold=True, size=11, color="FFFFFF")
FONTE_NORMAL  = Font(name="Calibri", size=11)
BORDA = Border(left=Side(style="thin"), right=Side(style="thin"),
               top=Side(style="thin"), bottom=Side(style="thin"))
CENTRO = Alignment(horizontal="center", vertical="center")


def limpar(valor):
    if valor is None:
        return ""
    if isinstance(valor, float) and valor.is_integer():
        return str(int(valor))
    return str(valor).strip()


def tem_digitos(valor):
    """Separa dado real de cabeçalho/legenda ('Ocorrência', 'NF'...)."""
    return bool(re.search(r"\d", limpar(valor)))


def extrair_ocorrencia(valor):
    """'4800000001 - FIN0000001' → '4800000001' (o SAP não aceita o formato composto)."""
    valor = limpar(valor)
    m = re.match(r"^(\d+)\s*-\s*FIN\d*", valor, re.IGNORECASE)
    if m:
        return m.group(1)
    return valor


_PYPDF = {"lib": False}


def _pypdf():
    """pypdf (para ler o número da nota no PDF). Vem junto do programa em pypdf.zip, sem instalar nada."""
    if _PYPDF["lib"] is False:
        _PYPDF["lib"] = None
        try:
            import pypdf
            _PYPDF["lib"] = pypdf
        except ImportError:
            import sys
            pacote = os.path.join(os.path.dirname(os.path.abspath(__file__)), "pypdf.zip")
            if os.path.isfile(pacote):
                sys.path.insert(0, pacote)
                try:
                    import pypdf
                    _PYPDF["lib"] = pypdf
                except Exception:
                    pass
    return _PYPDF["lib"]


def numeros_de_nota_no_pdf(caminho):
    """Números de nota que o próprio PDF mostra: o da chave de acesso (44 dígitos) e o "N. 000015694" /
    "Nº 000.008.076" da DANFE. Conjunto vazio = PDF sem texto (imagem) ou sem esses campos."""
    lib = _pypdf()
    if lib is None:
        return set()
    try:
        leitor = lib.PdfReader(caminho)
        texto = "\n".join((pg.extract_text() or "") for pg in leitor.pages[:2])
    except Exception:
        return set()
    achados = set()
    for chave in re.findall(r"(?<!\d)(?:\d{4}\s?){10}\d{4}(?!\d)", texto):
        d = re.sub(r"\D", "", chave)
        if len(d) == 44 and d[20:22] in ("55", "65"):            # modelo NF-e / NFC-e
            achados.add(int(d[25:34]))
    for numero in re.findall(r"N[º°o]?\.?\s*:?\s*(0{2,}[\d.]{4,})", texto):
        d = re.sub(r"\D", "", numero)
        if d:
            achados.add(int(d))
    return achados


def conferir_nota_do_pdf(caminho, nota):
    """(True, "") se o PDF é da nota esperada ou se não dá para saber; (False, motivo) se ele mostra
    outro número de nota (a captura pegou o arquivo de outra nota)."""
    esperado = re.sub(r"\D", "", str(nota).split("-")[0].split("/")[0])
    if not esperado:
        return True, ""
    achados = numeros_de_nota_no_pdf(caminho)
    if not achados or int(esperado) in achados:
        return True, ""
    return False, f"o PDF capturado é de outra nota (NF {', '.join(str(n) for n in sorted(achados))})"


def pdf_valido(caminho):
    """True se o arquivo começa com a assinatura %PDF-."""
    try:
        if not os.path.exists(caminho) or os.path.getsize(caminho) == 0:
            return False
        with open(caminho, "rb") as f:
            return f.read(5) == b"%PDF-"
    except Exception:
        return False


def formatar_duracao(segundos):
    segundos = int(segundos)
    h, resto = divmod(segundos, 3600)
    m, s = divmod(resto, 60)
    if h:
        return f"{h}h{m:02d}m"
    if m:
        return f"{m}m{s:02d}s"
    return f"{s}s"


def cabecalho_planilha(ws, titulo, cabecalhos, larguras):
    """Título mesclado na linha 1 + cabeçalhos formatados na linha 2."""
    ultima = get_column_letter(len(cabecalhos))
    ws.merge_cells(f"A1:{ultima}1")
    ws["A1"] = titulo
    ws["A1"].font = FONTE_TITULO
    ws["A1"].fill = FILL_TITULO
    ws["A1"].alignment = CENTRO
    ws.row_dimensions[1].height = 30
    for col, cab in enumerate(cabecalhos, 1):
        cell = ws.cell(row=2, column=col, value=cab)
        cell.font = FONTE_CABEC
        cell.fill = FILL_CABEC
        cell.alignment = CENTRO
        cell.border = BORDA
    ws.row_dimensions[2].height = 22
    for col, larg in enumerate(larguras, 1):
        ws.column_dimensions[get_column_letter(col)].width = larg


def escrever_linha(ws, row_idx, valores, fill, col_texto_esquerda):
    for col_idx, val in enumerate(valores, 1):
        cell = ws.cell(row=row_idx, column=col_idx, value=val)
        cell.font = FONTE_NORMAL
        cell.fill = fill
        cell.alignment = Alignment(
            horizontal="left" if col_idx == col_texto_esquerda else "center",
            vertical="center")
        cell.border = BORDA


# ---------------- detecção das colunas pelo cabeçalho ----------------
def _normalizar_texto(valor):
    """'Nº Ocorrência:' → 'n ocorrencia' (sem acento, minúsculo, sem símbolos)."""
    texto = unicodedata.normalize("NFKD", limpar(valor))
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    texto = re.sub(r"[º°ª.:#/_\-()]", " ", texto.lower())
    return re.sub(r"\s+", " ", texto).strip()


def _pontuar_cabecalho(texto, apelidos):
    """3 = nome idêntico a um apelido | 2 = contém o apelido | 0 = não serve."""
    if not texto:
        return 0
    palavras = texto.split()
    if any(_normalizar_texto(p) in palavras for p in PALAVRAS_IGNORADAS):
        return 0
    apelidos = [_normalizar_texto(a) for a in apelidos]
    if texto in apelidos:
        return 3
    for a in apelidos:
        if re.search(rf"\b{re.escape(a)}\b", texto):
            return 2
    return 0


def detectar_colunas(ws):
    """
    Procura os cabeçalhos de Nota e Ocorrência nas primeiras linhas.
    Devolve (col_nota, col_ocor, linha_inicio, achou_pelo_nome).
    Se não achar, devolve os valores fixos da configuração.
    """
    melhor = {"nota": (0, None, None), "ocor": (0, None, None)}  # (pontos, coluna, linha)
    ultima = min(ws.max_row, LINHAS_BUSCA_CABECALHO)

    for linha in range(1, ultima + 1):
        for cell in ws[linha]:
            if cell.value is None:
                continue
            texto = _normalizar_texto(cell.value)
            for chave, apelidos in (("nota", NOMES_COL_NOTA), ("ocor", NOMES_COL_OCOR)):
                pontos = _pontuar_cabecalho(texto, apelidos)
                if pontos > melhor[chave][0]:
                    melhor[chave] = (pontos, get_column_letter(cell.column), linha)

    _, col_nota, lin_nota = melhor["nota"]
    _, col_ocor, lin_ocor = melhor["ocor"]

    if col_nota and col_ocor and col_nota != col_ocor:
        return col_nota, col_ocor, max(lin_nota, lin_ocor) + 1, True
    return COL_NOTA, COL_OCOR, LINHA_INICIO, False


def _exemplo_coluna(ws, coluna, linha_inicio):
    """Primeiro valor com dígitos da coluna — só para você conferir no terminal."""
    for i in range(linha_inicio, min(ws.max_row, linha_inicio + 50) + 1):
        valor = limpar(ws[f"{coluna}{i}"].value)
        if tem_digitos(valor):
            return valor
    return "(nenhum valor numérico encontrado)"


_COLUNAS_CONFIRMADAS = {}   # (caminho, data de modificação) → (col_nota, col_ocor, inicio)


def obter_colunas(ws, caminho):
    """
    Detecta as colunas, mostra o resultado e pede confirmação UMA vez por
    planilha na sessão. Se o arquivo for salvo de novo (colunas mexidas),
    pergunta de novo.
    """
    try:
        chave = (os.path.abspath(caminho), os.path.getmtime(caminho))
    except OSError:
        chave = (os.path.abspath(caminho), 0)
    if chave in _COLUNAS_CONFIRMADAS:
        return _COLUNAS_CONFIRMADAS[chave]

    col_nota, col_ocor, inicio, achou = detectar_colunas(ws)
    manual = False

    while True:
        cab = inicio - 1
        titulo_nota = limpar(ws[f"{col_nota}{cab}"].value) if cab >= 1 else ""
        titulo_ocor = limpar(ws[f"{col_ocor}{cab}"].value) if cab >= 1 else ""

        print("\n" + "-" * 64)
        if manual:
            print("  Colunas definidas por você:")
        elif achou:
            print("  Colunas encontradas pelo cabeçalho:")
        else:
            print("  ⚠ Não achei os cabeçalhos pelo nome — usando as colunas da configuração:")
        print(f"    Nota       → coluna {col_nota}  ('{titulo_nota}')  "
              f"ex.: {_exemplo_coluna(ws, col_nota, inicio)}")
        print(f"    Ocorrência → coluna {col_ocor}  ('{titulo_ocor}')  "
              f"ex.: {_exemplo_coluna(ws, col_ocor, inicio)}")
        print(f"    Dados a partir da linha {inicio}")
        print("-" * 64)

        resp = input("  ENTER confirma | ou digite NOTA OCORRÊNCIA [linha inicial] "
                     "(ex.: D H  ou  C G 3): ").strip().upper()
        if not resp:
            break

        partes = resp.replace(",", " ").split()
        try:
            nova_nota, nova_ocor = partes[0], partes[1]
            column_index_from_string(nova_nota)
            column_index_from_string(nova_ocor)
            novo_inicio = int(partes[2]) if len(partes) > 2 else inicio
            if nova_nota == nova_ocor or novo_inicio < 1:
                raise ValueError
        except (IndexError, ValueError):
            print("  Entrada inválida. Exemplo: D H   (nota na D, ocorrência na H)")
            continue
        col_nota, col_ocor, inicio, manual = nova_nota, nova_ocor, novo_inicio, True

    _COLUNAS_CONFIRMADAS[chave] = (col_nota, col_ocor, inicio)
    return col_nota, col_ocor, inicio


NOMES_COL_DOWNLOAD = ["download", "status download", "baixada", "baixado"]


def _coluna_download(ws, linha_cabecalho):
    """Coluna "DOWNLOAD" (OK / PENDENTE) da planilha, se existir: as linhas OK não são baixadas de novo."""
    if linha_cabecalho < 1:
        return None
    for cell in ws[linha_cabecalho]:
        if _normalizar_texto(cell.value) in NOMES_COL_DOWNLOAD:
            return get_column_letter(cell.column)
    return None


def ler_planilha(caminho):
    """
    Lê a planilha de entrada e devolve uma lista de registros, cada um com
    um NOME DE ARQUIVO ÚNICO ('12345', '12345 (2)', ...).

    É a ÚNICA leitura da planilha no script inteiro: SAP, verificação e
    reprocessamento usam exatamente os mesmos nomes.
    """
    if not os.path.exists(caminho):
        print(f"ERRO: planilha de entrada não encontrada em:\n  {caminho}")
        return []

    wb = openpyxl.load_workbook(caminho, data_only=True)
    ws = wb[ABA] if ABA else wb.active
    col_nota, col_ocor, linha_inicio = obter_colunas(ws, caminho)
    col_download = _coluna_download(ws, linha_inicio - 1)

    registros, ignoradas, ja_ok = [], [], []
    contagem_nota = defaultdict(int)

    for i in range(linha_inicio, ws.max_row + 1):
        ocorrencia_bruta = limpar(ws[f"{col_ocor}{i}"].value)
        num_nota         = limpar(ws[f"{col_nota}{i}"].value)

        if not ocorrencia_bruta:
            if num_nota:
                ignoradas.append((i, "", num_nota))
            continue

        if not tem_digitos(ocorrencia_bruta) or not tem_digitos(num_nota):
            ignoradas.append((i, ocorrencia_bruta, num_nota))
            continue

        contagem_nota[num_nota] += 1           # conta também as que ficam de fora: os nomes não mudam
        vez = contagem_nota[num_nota]
        if col_download and _normalizar_texto(ws[f"{col_download}{i}"].value) == "ok":
            ja_ok.append(i)
            continue

        registros.append({
            "linha": i,
            "ocorrencia": extrair_ocorrencia(ocorrencia_bruta),
            "ocorrencia_bruta": ocorrencia_bruta,
            "nota": num_nota,
            "nome_unico": num_nota if vez == 1 else f"{num_nota} ({vez})",
            "duplicada": vez > 1,
        })

    duplicadas = sum(1 for r in registros if r["duplicada"])
    print(f"{len(registros)} linha(s) lidas de {os.path.basename(caminho)} "
          f"({duplicadas} com número de nota repetido).")
    if ja_ok:
        print(f"{len(ja_ok)} linha(s) com DOWNLOAD = OK na planilha: ficam de fora (já foram baixadas).")

    if ignoradas:
        print(f"{len(ignoradas)} linha(s) ignorada(s) (sem ocorrência/nota numérica):")
        for i, ocor, nota in ignoradas:
            print(f"    Linha {i}: ocorrência='{ocor or '(vazio)'}' | nota='{nota or '(vazio)'}'")

    return registros


# =====================================================================
#                ETAPA 1 — SAP (NIXNFSE) — antigo main.py
# =====================================================================
SESSAO_ESCOLHIDA = None   # a janela do SAP em que o NIXNFSE abriu (vale também para a CV04N)


def _todas_as_sessoes():
    """Todas as janelas do SAP abertas, de todas as conexões (ambientes) do SAP Logon."""
    app = win32com.client.GetObject("SAPGUI").GetScriptingEngine
    for c in range(app.Children.Count):
        conexao = app.Children(c)
        for s in range(conexao.Children.Count):
            yield conexao.Children(s)


def _nome_da_sessao(session):
    try:
        info = session.Info
        return f"{info.SystemName}/{info.Client} ({info.User})"
    except Exception:
        return "?"


def conectar_sap():
    global SESSAO_ESCOLHIDA
    if SESSAO_ESCOLHIDA is not None:
        try:
            SESSAO_ESCOLHIDA.findById("wnd[0]")
            return SESSAO_ESCOLHIDA
        except Exception:
            SESSAO_ESCOLHIDA = None
    sap_gui = win32com.client.GetObject("SAPGUI")
    app = sap_gui.GetScriptingEngine
    connection = app.Children(0)
    return connection.Children(0)


def escolher_sessao_nix(session):
    """Com mais de um SAP aberto (outro ambiente, outro mandante), a primeira janela pode não ter o
    NIXNFSE. Testa a primeira e, se ela não abrir a transação, as outras janelas abertas."""
    global SESSAO_ESCOLHIDA
    tentadas = []
    candidatas = [session] + [s for s in _todas_as_sessoes() if s is not session]
    for s in candidatas:
        try:
            if any(s.Id == t.Id for t in tentadas):
                continue
        except Exception:
            pass
        tentadas.append(s)
        try:
            abrir_selecao(s)
        except TransacaoNixIndisponivel:
            print(f"  O SAP {_nome_da_sessao(s)} não tem a transação NIXNFSE.")
            continue
        if s is not session:
            print(f"  Usando o SAP {_nome_da_sessao(s)}, onde o NIXNFSE abre.")
        SESSAO_ESCOLHIDA = s
        return s
    raise TransacaoNixIndisponivel("nenhum SAP aberto tem a transação NIXNFSE ("
                                   + ", ".join(_nome_da_sessao(s) for s in tentadas) + ")")


def esperar_pdf_pronto(caminho, timeout=TIMEOUT_PDF, intervalo=INTERVALO_POLL):
    """Espera ativa: sai assim que o PDF existir, for válido e com tamanho estável."""
    fim = time.time() + timeout
    tam_anterior, estavel = -1, 0
    while time.time() < fim:
        if pdf_valido(caminho):
            try:
                tam = os.path.getsize(caminho)
            except Exception:
                tam = -1
            if tam == tam_anterior and tam > 0:
                estavel += 1
                if estavel >= 2:
                    return True
            else:
                estavel = 0
                tam_anterior = tam
        time.sleep(intervalo)
    return False


# ---------------- captura do PDF temporário ----------------
def _candidatas_padrao():
    local  = os.environ.get("LOCALAPPDATA", "")
    roam   = os.environ.get("APPDATA", "")
    perfil = os.environ.get("USERPROFILE", "")
    return [
        tempfile.gettempdir(),
        os.path.join(local, "Temp"),
        os.path.join(local, "SAP"),
        os.path.join(roam,  "SAP"),
        os.path.join(perfil, "Documents", "SAP"),
        os.path.join(perfil, "SapWorkDir"),
        os.path.join(local, "Microsoft", "Windows", "INetCache"),
    ]


def _varrer_pasta(raiz):
    """{caminho: (mtime, tamanho)} com profundidade limitada (os.scandir)."""
    encontrados = {}
    pilha = [(raiz, 0)]
    while pilha:
        atual, nivel = pilha.pop()
        try:
            with os.scandir(atual) as it:
                for entrada in it:
                    try:
                        if entrada.is_dir(follow_symlinks=False):
                            if nivel < PROFUNDIDADE_VARREDURA:
                                pilha.append((entrada.path, nivel + 1))
                        elif entrada.is_file(follow_symlinks=False):
                            st = entrada.stat()
                            if st.st_size <= TAMANHO_MAXIMO_PDF:
                                encontrados[entrada.path] = (st.st_mtime, st.st_size)
                    except OSError:
                        continue
        except (PermissionError, OSError):
            continue
    return encontrados


_PASTAS = None
_PASTA_TRAVADA = False
_ORIGENS_USADAS = {}   # impede reaproveitar o mesmo temporário em outra nota
_ULTIMA_ORIGEM = {"caminho": ""}   # de onde veio o último PDF capturado (para fechar a aba do Adobe)


def calibrar_pastas():
    global _PASTAS
    if _PASTA_TRAVADA and _PASTAS:
        return _PASTAS   # já descobriu a pasta certa numa rodada anterior da sessão

    brutas = list(PASTAS_MONITORADAS) if PASTAS_MONITORADAS else _candidatas_padrao()
    vistas = []
    for c in brutas:
        if not c:
            continue
        c = os.path.normpath(c)
        if os.path.isdir(c) and c not in vistas:
            vistas.append(c)

    print("\n  Calibrando pastas de captura...")
    aprovadas = []
    for pasta in vistas:
        t0 = time.time()
        arquivos = _varrer_pasta(pasta)
        gasto = time.time() - t0
        if gasto > LIMITE_TEMPO_VARREDURA:
            print(f"    [ignorada] {gasto:5.2f}s  {len(arquivos):>6} arq  {pasta}")
            print(f"               (lenta demais — passaria {gasto*2:.1f}s por nota)")
        else:
            print(f"    [ok]       {gasto:5.2f}s  {len(arquivos):>6} arq  {pasta}")
            aprovadas.append(pasta)

    _PASTAS = aprovadas
    if not _PASTAS:
        print("\n  AVISO: nenhuma pasta aprovada. A captura vai falhar e o script")
        print("  vai depender do método antigo (tela ocupada).")
    return _PASTAS


def tirar_foto():
    if _PASTAS is None:
        calibrar_pastas()
    encontrados = {}
    for raiz in _PASTAS:
        encontrados.update(_varrer_pasta(raiz))
    return encontrados


def _copiar_com_retry(origem, destino, tentativas=5, espera=0.3):
    for _ in range(tentativas):
        try:
            shutil.copy2(origem, destino)
            return True
        except (PermissionError, OSError):
            time.sleep(espera)
    return False


def capturar_pdf_novo(foto_antes, caminho_destino,
                      timeout=TIMEOUT_CAPTURA, intervalo=INTERVALO_CAPTURA):
    """Espera surgir um PDF novo no temp (estável, válido, não reutilizado) e copia."""
    inicio = time.time()
    fim = inicio + timeout
    corte_mtime = inicio - 2.0
    leituras = {}
    novos_ignorados = {}

    while time.time() < fim:
        candidatos = []
        for caminho, (mtime, tamanho) in tirar_foto().items():
            anterior = foto_antes.get(caminho)
            if anterior is not None and anterior == (mtime, tamanho):
                continue
            if mtime < corte_mtime:
                continue
            if _ORIGENS_USADAS.get(caminho) == (mtime, tamanho):
                continue
            if tamanho < TAMANHO_MINIMO_PDF or not pdf_valido(caminho):
                if tamanho > 0:
                    novos_ignorados[caminho] = tamanho
                leituras.pop(caminho, None)
                continue

            tam_anterior, repeticoes = leituras.get(caminho, (None, 0))
            repeticoes = repeticoes + 1 if tam_anterior == tamanho else 0
            leituras[caminho] = (tamanho, repeticoes)
            if repeticoes >= LEITURAS_ESTAVEIS:
                candidatos.append((mtime, caminho, tamanho))

        if candidatos:
            candidatos.sort(reverse=True)
            _, origem, tamanho = candidatos[0]
            if _copiar_com_retry(origem, caminho_destino):
                _ULTIMA_ORIGEM["caminho"] = origem
                try:
                    _ORIGENS_USADAS[origem] = (os.path.getmtime(origem), tamanho)
                except OSError:
                    _ORIGENS_USADAS[origem] = (0, tamanho)
                if not _PASTA_TRAVADA:
                    _travar_na_pasta(origem)
                return True

        time.sleep(intervalo)

    _relatar_falha_captura(novos_ignorados)
    return False


def _travar_na_pasta(origem):
    global _PASTAS, _PASTA_TRAVADA
    vencedora = next((raiz for raiz in _PASTAS if origem.startswith(raiz)), None)
    if vencedora:
        _PASTAS = [vencedora]
        _PASTA_TRAVADA = True
        print(f"\n  >> Captura confirmada. Pasta usada pelo SAP:")
        print(f"     {os.path.dirname(origem)}")
        print(f"     A varredura agora fica restrita a: {vencedora}")
        print(f"     (para acelerar de vez, fixe isso em PASTAS_MONITORADAS)\n")


def _relatar_falha_captura(novos_ignorados):
    print(f"    (debug) nenhum PDF novo em {TIMEOUT_CAPTURA:.0f}s. Pastas vigiadas: {_PASTAS}")
    if novos_ignorados:
        print(f"    (debug) {len(novos_ignorados)} arquivo(s) novo(s) apareceram, "
              f"mas nenhum tem assinatura de PDF. Os maiores:")
        for caminho, tamanho in sorted(novos_ignorados.items(), key=lambda x: -x[1])[:5]:
            print(f"              {tamanho:>10} bytes  {caminho}")
    else:
        print("    (debug) nenhum arquivo novo apareceu — provável sinal de que o "
              "SAP renderiza em memória, ou de que a pasta certa ficou de fora.")


# ---------------- método antigo (fallback) ----------------
def selecionar_tipo_pdf(dlg):
    try:
        combos = dlg.children(class_name="ComboBox") or dlg.children(class_name="ComboBoxEx32")
        for combo in combos:
            try:
                itens = combo.item_texts()
            except Exception:
                continue
            for alvo in TIPOS_PDF_ACEITOS:
                for item in itens:
                    if alvo.lower() in item.lower():
                        combo.select(item)
                        time.sleep(0.2)
                        return True
    except Exception as e:
        print(f"  aviso: não foi possível checar/selecionar tipo de arquivo: {e}")
    return False


def salvar_via_pywinauto(caminho_completo):
    try:
        desktop = Desktop(backend="win32")
        dlg = desktop.window(title_re="Salvar como|Save As|Salvar Saída de Impressão")
        dlg.wait("visible", timeout=10)
        time.sleep(0.15)
        selecionar_tipo_pdf(dlg)
        try:
            dlg.child_window(class_name="Edit").set_edit_text(caminho_completo)
        except Exception:
            edits = dlg.children(class_name="Edit")
            if edits:
                edits[-1].set_edit_text(caminho_completo)
        time.sleep(0.2)
        try:
            dlg.child_window(title_re="&Salvar|Salvar|Save", class_name="Button").click()
        except Exception:
            dlg.type_keys("{ENTER}")
        return True
    except Exception as e:
        # Só digita se a janela da frente for mesmo o "Salvar como". Antes digitava às cegas e o Ctrl+A /
        # Ctrl+V / Enter podiam cair no SAP ou em outro programa.
        if not re.search(r"Salvar como|Save As|Salvar Saída de Impressão", _titulo_da_frente(), re.I):
            print(f"  pywinauto erro: {e} — a janela de salvar não está na frente; não digitei nada")
            return False
        print(f"  pywinauto erro: {e} — tentando fallback pyautogui...")
        pyperclip.copy(caminho_completo)
        pyautogui.hotkey("ctrl", "a")
        time.sleep(0.2)
        pyautogui.hotkey("ctrl", "v")
        time.sleep(0.3)
        pyautogui.press("enter")
        return False


def _titulo_da_frente():
    try:
        import win32gui
        return win32gui.GetWindowText(win32gui.GetForegroundWindow()) or ""
    except Exception:
        return ""


def _trazer_para_frente(janela):
    """
    Põe a janela na frente. O Windows recusa o SetForegroundWindow quando outro programa está em foco
    ("SetForegroundWindow: No error message"); aí usa o jeito que o Windows aceita: liga a fila de teclado
    do programa da frente à nossa por um instante. Devolve True só se a janela ficou mesmo na frente.
    """
    try:
        import ctypes
        import win32api
        import win32con
        import win32gui
        import win32process
        hwnd = janela.handle
        if win32gui.IsIconic(hwnd):
            win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
        try:
            janela.set_focus()
        except Exception:
            pass
        if win32gui.GetForegroundWindow() != hwnd:
            frente = win32gui.GetForegroundWindow()
            t_frente = win32process.GetWindowThreadProcessId(frente)[0] if frente else 0
            t_eu = win32api.GetCurrentThreadId()
            ligou = bool(t_frente and t_frente != t_eu and
                         ctypes.windll.user32.AttachThreadInput(t_eu, t_frente, True))
            try:
                win32gui.BringWindowToTop(hwnd)
                win32gui.SetForegroundWindow(hwnd)
            except Exception:
                pass
            finally:
                if ligou:
                    ctypes.windll.user32.AttachThreadInput(t_eu, t_frente, False)
        time.sleep(0.3)
        return win32gui.GetForegroundWindow() == hwnd
    except Exception:
        try:
            janela.set_focus()
            return True
        except Exception:
            return False


def salvar_nfse_fallback(session, caminho_completo):
    """MÉTODO ANTIGO — exige a tela livre e o SAP em primeiro plano."""
    pyautogui.click(*TRES_PONTOS)
    time.sleep(ESPERA_MENU)
    for _ in range(SETAS_ATE_SALVAR):
        pyautogui.press("down")
        time.sleep(0.2)
    pyautogui.press("enter")
    time.sleep(0.4)
    salvar_via_pywinauto(caminho_completo)


# ---------------- navegação no NIXNFSE ----------------
class TransacaoNixIndisponivel(RuntimeError):
    """O SAP desta pessoa não abre o NIXNFSE: não adianta tentar nota por nota."""


CAMPO_OCORRENCIA_NIX = "wnd[0]/usr/ssubSUB_SEL:/MIDAS/NIXNFSE_COCKPIT:0001/txtS_OCOR-LOW"
ARVORE_MENU = "wnd[0]/usr/cntlIMAGE_CONTAINER/shellcont/shell/shellcont[0]/shell"
# códigos para tentar digitar; o que abrir fica guardado para as próximas notas
TRANSACOES_NIX = ["/MIDAS/NIXNFSE", "NIXNFSE", "/MIDAS/NIXNFSE_COCKPIT"]
TRANSACAO_NIX_ACHADA = None
ITEM_MENU_NIX = None          # chave do item do menu/favoritos que abriu o NIX, quando foi por lá


def _na_selecao_nix(session):
    try:
        session.findById(CAMPO_OCORRENCIA_NIX)
        return True
    except Exception:
        return False


def _digitar_transacao(session, codigo):
    session.findById("wnd[0]/tbar[0]/okcd").Text = "/n" + codigo
    session.findById("wnd[0]").sendVKey(0)
    return _na_selecao_nix(session)


def _pelo_menu(session, so_esta=None):
    """Devolve a chave do item que abriu o NIX (ou None). Entra pelo Easy Access: primeiro um item do menu/favoritos com NIX e NFS no nome, depois o 3º
    favorito (F00003), que era o caminho antigo."""
    session.findById("wnd[0]/tbar[0]/okcd").Text = "/n"
    session.findById("wnd[0]").sendVKey(0)
    try:
        arvore = session.findById(ARVORE_MENU)
    except Exception:
        return None
    if so_esta:
        try:
            arvore.doubleClickNode(so_esta)
            return so_esta if _na_selecao_nix(session) else None
        except Exception:
            return None
    candidatos = []
    try:
        chaves = arvore.GetAllNodeKeys()
        for i in range(chaves.Count if hasattr(chaves, "Count") else len(chaves)):
            chave = chaves(i) if hasattr(chaves, "Count") else chaves[i]
            texto = str(arvore.GetNodeTextByKey(chave) or "").upper()
            if "NIX" in texto and ("NFS" in texto or "COCKPIT" in texto):
                candidatos.append(chave)
    except Exception:
        pass
    for chave in candidatos + ["F00003"]:
        try:
            arvore.doubleClickNode(chave)
        except Exception:
            continue
        if _na_selecao_nix(session):
            return chave
        session.findById("wnd[0]/tbar[0]/okcd").Text = "/n"
        session.findById("wnd[0]").sendVKey(0)
        try:
            arvore = session.findById(ARVORE_MENU)
        except Exception:
            return None
    return None


def abrir_selecao(session):
    """Abre a tela de seleção do NIX (cockpit de NFS-e). Tenta o código já achado, os códigos conhecidos
    e, por fim, o menu/favoritos. Só desiste (TransacaoNixIndisponivel) se nada abrir a tela."""
    global TRANSACAO_NIX_ACHADA, ITEM_MENU_NIX
    if ITEM_MENU_NIX and _pelo_menu(session, so_esta=ITEM_MENU_NIX):
        return
    if TRANSACAO_NIX_ACHADA and _digitar_transacao(session, TRANSACAO_NIX_ACHADA):
        return
    for codigo in TRANSACOES_NIX:
        if codigo != TRANSACAO_NIX_ACHADA and _digitar_transacao(session, codigo):
            if TRANSACAO_NIX_ACHADA != codigo:
                print(f"  NIX aberto pela transação {codigo}")
            TRANSACAO_NIX_ACHADA = codigo
            return
    chave = _pelo_menu(session)
    if chave:
        ITEM_MENU_NIX = chave
        try:
            codigo = str(session.Info.Transaction or "").strip()
        except Exception:
            codigo = ""
        print(f"  NIX aberto pelo menu do SAP (item {chave}"
              + (f", transação {codigo}" if codigo else "") + ")")
        return
    try:
        texto = str(session.findById("wnd[0]/sbar").Text or "").strip()
    except Exception:
        texto = ""
    raise TransacaoNixIndisponivel("o SAP não abriu o NIX de NFS-e (tentei " + ", ".join(TRANSACOES_NIX)
                                   + " e o menu/favoritos" + (f"; o SAP disse: {texto}" if texto else "") + ")")


def voltar_para_selecao(session):
    for _ in range(VOLTAS_ATE_SELECAO):
        try:
            session.findById("wnd[0]").sendVKey(3)
            time.sleep(0.3)
        except Exception:
            break
    try:
        session.findById("wnd[0]/usr/ssubSUB_SEL:/MIDAS/NIXNFSE_COCKPIT:0001/txtS_OCOR-LOW")
        return True
    except Exception:
        return False


def limpar_extras(pasta, nome_base):
    pasta_files = os.path.join(pasta, f"{nome_base}_files")
    if os.path.isdir(pasta_files):
        shutil.rmtree(pasta_files, ignore_errors=True)
    try:
        for nome in os.listdir(pasta):
            base, ext = os.path.splitext(nome)
            if base == nome_base and ext.lower() != ".pdf":
                try:
                    os.remove(os.path.join(pasta, nome))
                except Exception:
                    pass
    except Exception:
        pass


def imprimir_parcial(processadas, total, ok, para_portal, inicio):
    decorrido = time.time() - inicio
    media = decorrido / processadas if processadas else 0
    eta_seg = media * (total - processadas)
    hora_fim = (datetime.now() + timedelta(seconds=eta_seg)).strftime("%H:%M")
    pct = (processadas / total * 100) if total else 0
    print(f"  ── PARCIAL {processadas}/{total} ({pct:.0f}%) | "
          f"✔ {ok} OK | → {para_portal} para o portal | "
          f"média {media:.1f}s/nota | restam ~{formatar_duracao(eta_seg)} "
          f"(término ~{hora_fim}) ──")


def baixar_notas_sap(registros):
    """Baixa as notas de serviço do SAP para cada registro. Devolve os dados do relatório."""
    _carregar_libs_sap()
    os.makedirs(PASTA_DESTINO, exist_ok=True)

    total = len(registros)
    if LIMITE_NOTAS and total > LIMITE_NOTAS:
        registros = registros[:LIMITE_NOTAS]
        total = len(registros)
        print(f"\n  *** MODO TESTE: processando só as {LIMITE_NOTAS} primeiras "
              f"notas (LIMITE_NOTAS). Coloque 0 para rodar tudo. ***")

    print("=" * 64)
    print(f"  SAP — INÍCIO {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}")
    print(f"  Destino  : {PASTA_DESTINO}")
    print(f"  Notas a processar: {total}")
    print("=" * 64)

    # Memória: o que já está na pasta (PDF válido) não é baixado de novo. Assim dá para rodar de novo
    # depois de uma parada ou de uma atualização, e só vai o que falta.
    dados_relatorio = []
    ja_baixadas = [r for r in registros if pdf_valido(os.path.join(PASTA_DESTINO, f"{r['nome_unico']}.pdf"))]
    if ja_baixadas:
        print(f"  {len(ja_baixadas)} nota(s) já estão na pasta: não serão baixadas de novo.")
        for n, r in enumerate(ja_baixadas, start=1):
            dados_relatorio.append({"linha": r["linha"], "ocorrencia": r["ocorrencia"], "nota": r["nota"],
                                    "arquivo": r["nome_unico"], "tipo": TIPO_SAP, "status": "OK",
                                    "obs": "já estava na pasta"})
            print(f"[já baixada {n}/{len(ja_baixadas)}] Ocorrência {r['ocorrencia']} → ✔ já estava na pasta")
        nomes = {r["nome_unico"] for r in ja_baixadas}
        registros = [r for r in registros if r["nome_unico"] not in nomes]
        total = len(registros)
        if not registros:
            print("  Nada para baixar no SAP: todas já estão na pasta.")
            return dados_relatorio
    print(f"  A baixar agora: {total}")

    calibrar_pastas()
    session = conectar_sap()
    try:
        session = escolher_sessao_nix(session)
    except TransacaoNixIndisponivel as e:
        for r2 in registros:
            dados_relatorio.append({"linha": r2["linha"], "ocorrencia": r2["ocorrencia"], "nota": r2["nota"],
                                    "arquivo": r2["nome_unico"], "tipo": TIPO_PORTAL,
                                    "status": "NIXNFSE indisponível", "obs": f"{e} — será baixada no portal"})
        print("\n" + "!" * 64)
        print(f"  {e}.")
        print(f"  A etapa do SAP foi pulada e as {len(registros)} nota(s) seguem para o portal.")
        print("  Abra o SAP no mesmo ambiente de quem já usa o programa (mesma entrada no SAP Logon")
        print("  e mesmo mandante) ou peça o acesso ao NIX.")
        print("!" * 64 + "\n")
        dados_relatorio.sort(key=lambda d: (d["linha"] if isinstance(d["linha"], (int, float)) else 0))
        return dados_relatorio
    if USAR_FALLBACK_PYAUTOGUI:
        session.findById("wnd[0]").maximize()

    selecao_pronta = False
    inicio_geral = time.time()
    processadas = cont_ok = cont_portal = 0

    for r in registros:
        i                = r["linha"]
        ocorrencia       = r["ocorrencia"]
        ocorrencia_bruta = r["ocorrencia_bruta"]
        num_nota         = r["nota"]
        nome_base        = r["nome_unico"]
        nome_arquivo     = f"{nome_base}.pdf"
        caminho          = os.path.join(PASTA_DESTINO, nome_arquivo)

        processadas += 1
        inicio_nota = time.time()
        prefixo = f"[{processadas}/{total}] Linha {i}"
        print(f"{prefixo} | Ocorrência {ocorrencia} | Arquivo {nome_arquivo} → processando...")

        base_rel = {"linha": i, "ocorrencia": ocorrencia, "nota": num_nota,
                    "arquivo": nome_base}

        try:
            if REUSAR_TELA_SELECAO and selecao_pronta:
                if not voltar_para_selecao(session):
                    abrir_selecao(session)
            else:
                abrir_selecao(session)
            selecao_pronta = True

            session.findById(
                "wnd[0]/usr/ssubSUB_SEL:/MIDAS/NIXNFSE_COCKPIT:0001/ctxtS_DTINTE-LOW").Text = ""
            session.findById(
                "wnd[0]/usr/ssubSUB_SEL:/MIDAS/NIXNFSE_COCKPIT:0001/txtS_OCOR-LOW").Text = ocorrencia
            session.findById("wnd[0]/tbar[1]/btn[8]").press()

            try:
                grid = session.findById("wnd[0]/usr/cntlCONT_COCKPIT/shellcont/shell")
                row_count = grid.RowCount
            except Exception:
                row_count = 0

            if row_count == 0:
                dados_relatorio.append({**base_rel, "tipo": TIPO_PORTAL,
                                        "status": "Não encontrada no SAP",
                                        "obs": "NFS-e não localizada no SAP — será baixada no portal"})
                cont_portal += 1
                print(f"{prefixo} → PORTAL (não está no SAP) "
                      f"[{time.time() - inicio_nota:.1f}s]")
                if REUSAR_TELA_SELECAO:
                    selecao_pronta = False
                if processadas % PARCIAL_A_CADA == 0:
                    imprimir_parcial(processadas, total, cont_ok, cont_portal, inicio_geral)
                continue

            print(f"{prefixo} → encontrada no SAP, abrindo PDF...")
            grid.currentCellColumn = "OCORRENCIA"
            grid.selectedRows = "0"
            grid.clickCurrentCell()
            try:
                session.findById("wnd[1]").sendVKey(0)
            except Exception:
                pass

            # a foto TEM que ser tirada antes de mandar abrir a nota
            foto = tirar_foto()
            session.findById("wnd[0]/tbar[1]/btn[7]").press()

            print(f"{prefixo} → capturando {nome_arquivo}...")
            capturado = capturar_pdf_novo(foto, caminho)

            if not capturado and USAR_FALLBACK_PYAUTOGUI:
                print(f"{prefixo} → captura falhou, usando o método antigo "
                      f"(NÃO MEXA NO COMPUTADOR AGORA)...")
                time.sleep(ESPERA_RENDER)
                salvar_nfse_fallback(session, caminho)
                esperar_pdf_pronto(caminho)

            limpar_extras(PASTA_DESTINO, nome_base)

            if pdf_valido(caminho):
                # (quem chama sem o nº da nota, como o Correção de Pedidos, manda a ocorrência no lugar dele)
                certo, motivo_errado = conferir_nota_do_pdf(caminho, num_nota) if num_nota != ocorrencia \
                    else (True, "")
                if not certo:
                    print(f"{prefixo} → ✘ {motivo_errado}: descartado")
                    try:
                        os.remove(caminho)
                    except Exception:
                        pass
            if pdf_valido(caminho):
                obs = caminho
                if ocorrencia != ocorrencia_bruta:
                    obs += f"  (ocorrência original: {ocorrencia_bruta} → usada: {ocorrencia})"
                dados_relatorio.append({**base_rel, "tipo": TIPO_SAP, "status": "OK", "obs": obs})
                cont_ok += 1
                print(f"{prefixo} → ✔ {nome_arquivo} salvo [{time.time() - inicio_nota:.1f}s]")
            else:
                if os.path.exists(caminho):
                    try:
                        os.remove(caminho)
                    except Exception:
                        pass
                # O portal tem todas as notas: em vez de parar aqui, tenta lá
                dados_relatorio.append({**base_rel, "tipo": TIPO_PORTAL,
                                        "status": "Erro no SAP",
                                        "obs": "A nota abriu no SAP mas o PDF não foi capturado "
                                               "— será baixada no portal"})
                cont_portal += 1
                print(f"{prefixo} → PORTAL (PDF não capturado no SAP) "
                      f"[{time.time() - inicio_nota:.1f}s]")

        except TransacaoNixIndisponivel as e:
            restantes = registros[processadas - 1:]
            for r2 in restantes:
                dados_relatorio.append({"linha": r2["linha"], "ocorrencia": r2["ocorrencia"], "nota": r2["nota"],
                                        "arquivo": r2["nome_unico"], "tipo": TIPO_PORTAL,
                                        "status": "NIXNFSE indisponível",
                                        "obs": f"{e} — será baixada no portal"})
            cont_portal += len(restantes)
            print("\n" + "!" * 64)
            print(f"  O SAP respondeu: {e}")
            print("  Este SAP não abre a transação NIXNFSE, então a etapa do SAP foi pulada")
            print(f"  e as {len(restantes)} nota(s) seguem para o portal.")
            print("  Confira se o SAP aberto é o mesmo ambiente de quem já usa o programa")
            print("  (mesma entrada no SAP Logon e mesmo mandante) e se você tem acesso ao NIX.")
            print("!" * 64 + "\n")
            break
        except Exception as e:
            dados_relatorio.append({**base_rel, "tipo": TIPO_PORTAL, "status": "Erro no SAP",
                                    "obs": f"{e} — será baixada no portal"})
            cont_portal += 1
            print(f"{prefixo} → PORTAL (erro no SAP: {e}) [{time.time() - inicio_nota:.1f}s]")
            selecao_pronta = False

        if processadas % PARCIAL_A_CADA == 0:
            imprimir_parcial(processadas, total, cont_ok, cont_portal, inicio_geral)

    duracao = time.time() - inicio_geral
    if total:
        print(f"\nSAP concluído em {formatar_duracao(duracao)} "
              f"({duracao / total:.1f}s por nota em média).")
    dados_relatorio.sort(key=lambda d: (d["linha"] if isinstance(d["linha"], (int, float)) else 0))
    return dados_relatorio


# Relatório do SAP: a coluna "Arquivo" leva o nome único, e é por ela que o
# NIX sabe com que nome salvar o PDF (ex.: '12345 (2).pdf').
CABECALHOS_RELATORIO = ["Linha", "Ocorrência", "Nota Fiscal", "Arquivo",
                        "Baixar no", "Status PDF", "Observação"]

# Coluna "Baixar no": de onde a nota sai. O SAP só tem notas de serviço;
# o portal tem todas, então tudo que não sai pelo SAP vira "Portal".
TIPO_SAP = "SAP"
TIPO_PORTAL = "Portal"
TIPOS_PORTAL_ACEITOS = ("portal", "material")   # "material" = relatórios antigos
COL_REL_STATUS = 6
COL_REL_OBS = 7


def gerar_relatorio_excel(dados):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Relatório NFS-e"
    cabecalho_planilha(ws,
                       f"Relatório NFS-e  —  Gerado em {datetime.now().strftime('%d/%m/%Y %H:%M')}",
                       CABECALHOS_RELATORIO, [8, 18, 18, 20, 12, 22, 35])

    for row_idx, d in enumerate(dados, 3):
        # verde = já baixada | amarelo = pendente, vai para o portal
        fill = FILL_VERDE if d["status"] == "OK" else FILL_AMARELO
        valores = [d["linha"], d["ocorrencia"], d["nota"], d["arquivo"],
                   d["tipo"], d["status"], d.get("obs", "")]
        escrever_linha(ws, row_idx, valores, fill, col_texto_esquerda=COL_REL_OBS)

    try:
        wb.save(RELATORIO_EXCEL)
    except PermissionError:
        print("\n⚠️  FECHE o _relatorio_nfse.xlsx no Excel — não foi possível salvá-lo.")
        return None
    return RELATORIO_EXCEL


def imprimir_relatorio_sap(dados):
    ok           = [d for d in dados if d["status"] == "OK"]
    nao_achadas  = [d for d in dados if d["status"] == "Não encontrada no SAP"]
    erros_sap    = [d for d in dados if d["status"] == "Erro no SAP"]

    print("\n" + "=" * 60)
    print("           RELATÓRIO FINAL — SAP (NFS-e)")
    print("=" * 60)
    print(f"  Total de ocorrências            : {len(dados)}")
    print(f"  ✔  Baixadas pelo SAP            : {len(ok)}")
    print(f"  →  Para o portal                : {len(nao_achadas) + len(erros_sap)}")
    print(f"       não estão no SAP           : {len(nao_achadas)}")
    print(f"       deram erro no SAP          : {len(erros_sap)}")
    print("=" * 60)

    if erros_sap:
        print("\n  Deram erro no SAP (serão tentadas no portal):")
        for d in erros_sap:
            print(f"    Linha {d['linha']:>4} | Ocorrência {d['ocorrencia']} | {d['obs']}")
    print("=" * 60 + "\n")


# =====================================================================
#     ETAPA 2 — PORTAL WEB (tudo que não saiu pelo SAP) — antigo nix_material.py
# =====================================================================
_INDICE_COLUNA_CACHE = None


def normalizar_ocorrencia(valor):
    digitos = re.sub(r"\D", "", str(valor))
    return digitos if digitos else None


def ler_pendentes_portal():
    """Lê do relatório do SAP as linhas marcadas para baixar no portal."""
    if not os.path.exists(RELATORIO_EXCEL):
        print(f"ERRO: relatório não encontrado em:\n  {RELATORIO_EXCEL}")
        print("Rode a etapa do SAP (opção 1) primeiro.")
        return []

    wb = openpyxl.load_workbook(RELATORIO_EXCEL, data_only=True)
    ws = wb.active
    formato_novo = ws.cell(row=2, column=4).value == "Arquivo"

    pendentes, ignoradas = [], 0
    for row in ws.iter_rows(min_row=3, values_only=True):
        if not row or not row[0]:
            continue
        if formato_novo:
            linha, ocorrencia, nota, arquivo, tipo = row[:5]
        else:  # relatório gerado pelo main.py antigo (sem coluna Arquivo)
            linha, ocorrencia, nota, tipo = row[:4]
            arquivo = nota
        if str(tipo).strip().lower() not in TIPOS_PORTAL_ACEITOS:
            continue
        ocorrencia_num = normalizar_ocorrencia(ocorrencia)
        if not ocorrencia_num:
            ignoradas += 1
            print(f"  ⚠ Linha {linha}: ocorrência '{ocorrencia}' não é numérica — pulando.")
            continue
        pendentes.append({"linha": linha, "ocorrencia": ocorrencia_num,
                          "nota": limpar(nota), "arquivo": limpar(arquivo)})

    print(f"{len(pendentes)} nota(s) para baixar no portal.")
    if ignoradas:
        print(f"{ignoradas} linha(s) ignorada(s) por não terem ocorrência numérica.")
    return pendentes


def atualizar_relatorio(resultados):
    try:
        wb = openpyxl.load_workbook(RELATORIO_EXCEL)
    except Exception as e:
        print(f"\n⚠️  Não consegui abrir o _relatorio_nfse.xlsx.\n{e}")
        return

    ws = wb.active
    if ws.cell(row=2, column=4).value == "Arquivo":
        col_status, col_obs, ultima_col = COL_REL_STATUS, COL_REL_OBS, 7
    else:
        col_status, col_obs, ultima_col = 5, 6, 6

    for row_idx in range(3, ws.max_row + 1):
        linha_planilha = ws.cell(row=row_idx, column=1).value
        if linha_planilha in resultados:
            r = resultados[linha_planilha]
            # depois do portal: verde = baixada | vermelho = não saiu em lugar nenhum
            fill = FILL_VERDE if r["status"] == "OK" else FILL_VERMELHO
            for col in range(1, ultima_col + 1):
                cell = ws.cell(row=row_idx, column=col)
                cell.fill = fill
                cell.font = FONTE_NORMAL
                cell.border = BORDA
            ws.cell(row=row_idx, column=col_status).value = r["status"]
            ws.cell(row=row_idx, column=col_obs).value = r["obs"]

    try:
        wb.save(RELATORIO_EXCEL)
        print("Relatório atualizado com sucesso.")
    except PermissionError:
        print("\n⚠️  Feche o _relatorio_nfse.xlsx e tente novamente.")


def encontrar_botao_download(pagina, timeout_ms):
    """Procura o #download do PDF.js na página e, se não achar, dentro dos iframes."""
    try:
        btn = pagina.locator("#download")
        btn.wait_for(state="visible", timeout=2000)
        return btn
    except PlaywrightTimeout:
        pass

    deadline = time.time() + (timeout_ms / 1000)
    while time.time() < deadline:
        for frame in pagina.frames:
            try:
                btn = frame.locator("#download")
                if btn.count() > 0:
                    btn.wait_for(state="visible", timeout=1000)
                    return btn
            except Exception:
                continue
        pagina.wait_for_timeout(300)

    try:
        print(f"    (debug) frames encontrados na página: {[f.url for f in pagina.frames]}")
    except Exception:
        pass
    return None


def salvar_diagnostico_visual(pagina, nome_base):
    os.makedirs(PASTA_DIAGNOSTICO, exist_ok=True)
    caminho_print = os.path.join(PASTA_DIAGNOSTICO, f"{nome_base}_falha.png")
    try:
        pagina.screenshot(path=caminho_print, timeout=5000)
    except Exception:
        caminho_print = None
    return caminho_print


def _indice_coluna(linha, nome_coluna):
    """Posição da coluna no grid DevExpress (cabeçalhos são td.dxgvHeader, não <th>)."""
    containers = [
        "xpath=ancestor::table[1]",
        "xpath=ancestor::table[last()]",
        "xpath=ancestor::div[contains(@class,'dxgv')][last()]",
        "xpath=ancestor::div[last()]",
    ]
    seletores_header = [
        ".//td[contains(@class,'dxgvHeader')]",
        ".//th[contains(@class,'dxgvHeader')]",
        ".//*[self::td or self::th][contains(@class,'Header')]",
        ".//thead//th",
        ".//tr[th][1]/th",
    ]
    alvo = re.sub(r"\s+", " ", nome_coluna).strip().lower()

    try:
        total_td = linha.locator("xpath=./td").count()
    except Exception:
        return None

    textos_vistos = []
    for container_xpath in containers:
        try:
            container = linha.locator(container_xpath)
            if container.count() == 0:
                continue
        except Exception:
            continue

        for seletor in seletores_header:
            try:
                cabecalhos = container.locator(f"xpath={seletor}")
                total_th = cabecalhos.count()
            except Exception:
                continue
            if total_th == 0:
                continue

            for i in range(total_th):
                try:
                    texto = cabecalhos.nth(i).inner_text(timeout=2000)
                except Exception:
                    continue
                texto = re.sub(r"\s+", " ", texto).strip().lower()
                if texto:
                    textos_vistos.append(texto)
                if alvo in texto:
                    return i + max(total_td - total_th, 0)

    if textos_vistos:
        print(f"    (debug) cabecalhos lidos no grid: {sorted(set(textos_vistos))}")
    return None


def _digitos_celula(celulas, indice, timeout=3000):
    try:
        return re.sub(r"\D", "", celulas.nth(indice).inner_text(timeout=timeout))
    except Exception:
        return None


def verificar_resultado_correto(botao_visualizar, ocorrencia_esperada, silencioso=False):
    """Confere, por igualdade exata dos dígitos, se a linha é a ocorrência buscada."""
    global _INDICE_COLUNA_CACHE

    try:
        linha = botao_visualizar.locator("xpath=ancestor::tr[1]")
        celulas = linha.locator("xpath=./td")
        total_td = celulas.count()
    except Exception:
        return False
    if total_td == 0:
        return False

    idx = _INDICE_COLUNA_CACHE
    if idx is None:
        idx = _indice_coluna(linha, COLUNA_OCORRENCIA)
        if idx is not None:
            _INDICE_COLUNA_CACHE = idx

    if idx is not None and idx < total_td:
        valor = _digitos_celula(celulas, idx)
        if valor == ocorrencia_esperada:
            return True
        if not silencioso:
            print(f"    (debug) coluna '{COLUNA_OCORRENCIA}' (posicao {idx}) da linha "
                  f"exibida = '{valor or '(vazio)'}' | esperado = '{ocorrencia_esperada}'")
        return False

    if not silencioso:
        print(f"    (aviso) coluna '{COLUNA_OCORRENCIA}' nao localizada no cabecalho; "
              f"conferindo celula a celula.")
    for i in range(total_td):
        valor = _digitos_celula(celulas, i, timeout=2000)
        if valor and valor == ocorrencia_esperada:
            return True
    return False


def aguardar_linha_da_ocorrencia(page, ocorrencia_esperada, timeout_ms):
    """Espera o grid mostrar a linha da ocorrência buscada (a busca é AJAX)."""
    deadline = time.time() + (timeout_ms / 1000)
    while time.time() < deadline:
        botoes = page.locator("a.MvcGridSearchButton")
        try:
            total = botoes.count()
        except Exception:
            total = 0
        for i in range(total):
            btn = botoes.nth(i)
            try:
                if not btn.is_visible():
                    continue
            except Exception:
                continue
            if verificar_resultado_correto(btn, ocorrencia_esperada, silencioso=True):
                return btn
        page.wait_for_timeout(300)
    return None


def descrever_linha_exibida(page, ocorrencia_esperada):
    try:
        botoes = page.locator("a.MvcGridSearchButton")
        if botoes.count() == 0:
            print("    (debug) nenhum resultado no grid.")
            return
        verificar_resultado_correto(botoes.first, ocorrencia_esperada, silencioso=False)
    except Exception:
        pass


def baixar_pdf_via_botao_viewer(page, context, botao_visualizar, caminho_destino,
                                timeout_ms=TIMEOUT_RESPOSTA_PDF):
    pagina_viewer = page
    try:
        with context.expect_page(timeout=5000) as new_page_info:
            botao_visualizar.click()
        pagina_viewer = new_page_info.value
        pagina_viewer.wait_for_load_state("domcontentloaded", timeout=timeout_ms)
    except PlaywrightTimeout:
        try:
            page.locator("#divModalTitle").wait_for(state="visible", timeout=5000)
        except Exception:
            pass
        pagina_viewer = page

    try:
        btn_download = encontrar_botao_download(pagina_viewer, timeout_ms)
        if btn_download is None:
            caminho_print = salvar_diagnostico_visual(
                pagina_viewer, os.path.splitext(os.path.basename(caminho_destino))[0])
            raise Exception(
                "Botão de download do visualizador não encontrado (nem na página "
                "nem em iframes)." + (f" Screenshot salvo em: {caminho_print}" if caminho_print else ""))

        with pagina_viewer.expect_download(timeout=timeout_ms) as download_info:
            btn_download.click()
        download_info.value.save_as(caminho_destino)
        return True
    finally:
        if pagina_viewer is not page:
            try:
                pagina_viewer.close()
            except Exception:
                pass


MAX_QUEDAS_SEGUIDAS = 2   # quantas vezes o navegador pode cair na MESMA nota antes de parar


def _navegador_fechado(erro):
    """True se o erro indica que o navegador/aba morreu (e não um erro da nota)."""
    texto = str(erro).lower()
    return ("has been closed" in texto or "target closed" in texto
            or "browser has disconnected" in texto or "target crashed" in texto)


def abrir_navegador_nix(p):
    """Abre o Edge com o perfil da macro, entra no NIX e trata o login."""
    context = p.chromium.launch_persistent_context(
        PERFIL_NAVEGADOR, headless=False, accept_downloads=True,
        channel="msedge", ignore_https_errors=True,
        args=["--start-maximized"], no_viewport=True)

    page = context.pages[0] if context.pages else context.new_page()
    # se a aba travar, aparece no terminal (diferencia "travou" de "fechou")
    page.on("crash", lambda *_: print("    (debug) a aba do navegador TRAVOU (crash)."))

    page.goto(URL_NIX, wait_until="domcontentloaded")
    time.sleep(2)

    if "Login" in page.title() or "Account" in page.url:
        print("Tela de login detectada — clicando em Entrar...")
        try:
            btn_entrar = page.locator("#btn-modal")
            btn_entrar.wait_for(state="visible", timeout=5000)
            btn_entrar.click()
            time.sleep(2)
            page.wait_for_url(lambda url: "Login" not in url and "Account" not in url,
                              timeout=15000)
            print("Login realizado com sucesso!")
        except Exception as e:
            print(f"Não consegui clicar em Entrar automaticamente: {e}")
            input("Faça o login manualmente e pressione ENTER...")
        page.goto(URL_NIX, wait_until="domcontentloaded")
        time.sleep(2)

    return context, page


def _baixar_uma_nota_portal(page, context, item, n, total):
    """
    Baixa UMA nota no portal (serviço ou material).
    Devolve (resultado, navegador_caiu). Se navegador_caiu for True, quem
    chamou reabre o navegador e tenta esta mesma nota de novo.
    """
    ocorrencia = item["ocorrencia"]
    linha      = item["linha"]
    nome_pdf   = f"{item['arquivo']}.pdf"
    caminho    = os.path.join(PASTA_DESTINO, nome_pdf)

    print(f"\n[{n}/{total}] Linha {linha}: ocorrência {ocorrencia} "
          f"→ buscando no NIX ({nome_pdf})...")

    try:
        if URL_NIX not in page.url:
            page.goto(URL_NIX, wait_until="domcontentloaded")
            time.sleep(1.5)

        campo_ocor = page.locator("#GaiaOccurenceId")
        campo_ocor.wait_for(state="visible", timeout=10000)
        campo_ocor.fill(ocorrencia)
        for seletor in ("#InitialDateCreate", "#EndDateCreate"):
            campo_data = page.locator(seletor)
            try:
                if campo_data.is_enabled(timeout=2000):
                    campo_data.fill("")
            except Exception:
                pass
        time.sleep(0.3)
        campo_ocor.press("Enter")

        btn_visualizar = aguardar_linha_da_ocorrencia(page, ocorrencia, int(ESPERA_BUSCA * 1000))

        if btn_visualizar is None:
            descrever_linha_exibida(page, ocorrencia)
            caminho_print = salvar_diagnostico_visual(page, f"linha{linha}_ocor{ocorrencia}")
            print(f"  → [FALHOU] Ocorrência {ocorrencia} não apareceu no grid "
                  f"dentro de {ESPERA_BUSCA:.0f}s.")
            return {"status": "ERRO: ocorrência não encontrada no NIX",
                    "obs": "A busca não retornou uma linha com esta ocorrência "
                           "(ou o grid não atualizou a tempo); nada foi baixado para "
                           "evitar salvar a nota errada."
                           + (f" Screenshot: {caminho_print}" if caminho_print else "")}, False

        baixar_pdf_via_botao_viewer(page, context, btn_visualizar, caminho)

        if pdf_valido(caminho):
            print(f"  → {nome_pdf} salvo com sucesso [OK]")
            resultado = {"status": "OK", "obs": caminho}
        else:
            if os.path.exists(caminho):
                os.remove(caminho)
            print("  → [FALHOU] arquivo baixado não é um PDF válido")
            resultado = {"status": "ERRO: arquivo baixado não é PDF válido",
                         "obs": "O download ocorreu mas o conteúdo salvo não tem assinatura de PDF"}

    except Exception as e:
        if _navegador_fechado(e):
            print(f"  → [NAVEGADOR CAIU] {e}")
            return {"status": "ERRO: navegador fechou durante a nota", "obs": str(e)}, True
        print(f"  → [FALHOU] {e}")
        resultado = {"status": f"ERRO: {e}", "obs": str(e)}

    # volta para a tela de busca limpa para a próxima nota
    try:
        page.goto(URL_NIX, wait_until="domcontentloaded")
        time.sleep(1.5)
    except Exception as e:
        if _navegador_fechado(e):
            return resultado, True
    return resultado, False


def processar_portal(pendentes):
    _carregar_libs_nix()
    os.makedirs(PERFIL_NAVEGADOR, exist_ok=True)
    resultados = {}
    total = len(pendentes)

    with sync_playwright() as p:
        context, page = abrir_navegador_nix(p)

        idx = 0
        quedas_seguidas = 0
        while idx < total:
            item = pendentes[idx]
            resultado, caiu = _baixar_uma_nota_portal(page, context, item, idx + 1, total)

            if caiu:
                quedas_seguidas += 1
                try:
                    context.close()
                except Exception:
                    pass

                if quedas_seguidas >= MAX_QUEDAS_SEGUIDAS:
                    resultados[item["linha"]] = resultado
                    restantes = total - idx - 1
                    print("\n" + "!" * 64)
                    print(f"  O navegador caiu {quedas_seguidas}x seguidas na MESMA nota "
                          f"(linha {item['linha']}).")
                    print("  Isso indica problema no Edge/Playwright, não na nota.")
                    print(f"  Etapa do NIX interrompida — {restantes} nota(s) ficaram sem processar")
                    print("  e continuam como pendentes (dá para retomar pela opção 5).")
                    print("!" * 64)
                    return resultados

                print("  ↻ Reabrindo o navegador e tentando esta nota de novo...")
                context, page = abrir_navegador_nix(p)
                continue          # mesma nota, sem avançar o idx

            quedas_seguidas = 0
            resultados[item["linha"]] = resultado
            idx += 1

        try:
            context.close()
        except Exception:
            pass

    return resultados


# =====================================================================
#     ETAPA 2b — CV04N (o que não saiu nem no NIXNFSE nem no portal)
# =====================================================================
# Gravação da equipe: CV04N -> nº do documento = ocorrência -> F8 -> duplo clique no documento ->
# duplo clique no arquivo (abre o PDF no Adobe). O SAP copia o arquivo para uma pasta temporária antes de
# abrir no Adobe: o programa pega essa cópia (mesma captura da etapa do SAP) e salva na pasta das notas.
USAR_CV04N = True
TIMEOUT_CAPTURA_CV04N = 30.0
# O SAP grava o original numa pasta fixa (ex.: C:\temp\IMGNFE.PDF) e, antes, abre a janela "Segurança SAPGUI"
# ("O sistema está tentando substituir o seguinte file... Permitir / Rejeitar") - às vezes mais de uma vez.
PASTAS_CV04N = [r"C:\temp", r"C:\Temp"]
TITULOS_SEGURANCA = r"(?i).*(Seguran.a.*SAP|SAP.*Seguran.a|SAP.*Security|Security.*SAP).*"
BOTAO_PERMITIR = re.compile(r"^\s*&?(Permitir|Allow)\b", re.I)
CV04N_CAMPO = ("wnd[0]/usr/tabsMAINSTRIP/tabpTAB1/ssubSUBSCRN:SAPLCV100:0401/subSCR_MAIN:SAPLCV100:0402/"
               "ctxtSTDOKNR-LOW")
CV04N_GRID = "wnd[0]/usr/cntlGRID1/shellcont/shell/shellcont[1]/shell/shellcont[1]/shell"
CV04N_ARQUIVOS = ("wnd[0]/usr/tabsTAB_MAIN/tabpTSMAIN/ssubSCR_MAIN:SAPLCV110:0102/cntlCTL_FILES1/shellcont/shell/"
                  "shellcont[1]/shell[1]")


class VigiaSegurancaSAP:
    """Enquanto a CV04N roda, responde "Permitir" nas janelas "Segurança SAPGUI" (são do Windows, não do
    SAP Scripting: a gravação do SAP não pega, e o duplo clique fica esperando por elas). Não marca
    "Memorizar minha decisão": cada vez é só aquela permissão."""

    def __init__(self):
        import threading
        self.parar = threading.Event()
        self.cliques = 0
        self.thread = threading.Thread(target=self._vigiar, daemon=True)

    def __enter__(self):
        self.thread.start()
        return self

    def __exit__(self, *_):
        self.parar.set()
        self.thread.join(timeout=2)

    def _vigiar(self):
        vistas = set()
        while not self.parar.is_set():
            try:
                for janela in Desktop(backend="win32").windows(title_re=TITULOS_SEGURANCA, visible_only=True):
                    self._permitir(janela, vistas)
            except Exception:
                pass
            self.parar.wait(0.25)

    @staticmethod
    def _botoes(janela):
        try:
            return [(c, (c.window_text() or "").strip()) for c in janela.children() if c.class_name() == "Button"]
        except Exception:
            return []

    def _permitir(self, janela, vistas):
        """Clica SÓ no "Permitir": pelo botão (sem precisar da janela na frente) e, se o botão não for um botão
        comum do Windows, pela automação de interface. Nunca manda teclas para uma janela que não está na frente
        (a tecla ia parar em outro lugar, a pergunta ficava aberta e o SAP acabava recusando sozinho)."""
        titulo = ""
        try:
            titulo = janela.window_text()
        except Exception:
            pass
        botoes = self._botoes(janela)
        for botao, texto in botoes:
            if BOTAO_PERMITIR.match(texto):
                try:
                    botao.click()                       # BM_CLICK: vai direto no botão, com ou sem foco
                    self.cliques += 1
                    print(f"    segurança do SAP ({titulo}): cliquei em \"{texto.replace('&', '')}\"")
                    return
                except Exception:
                    break
        try:                                            # botão desenhado (não é Button do Windows): UIA
            from pywinauto import Desktop as _D
            uia = _D(backend="uia").window(handle=janela.handle)
            for b in uia.descendants(control_type="Button"):
                if BOTAO_PERMITIR.match(b.window_text() or ""):
                    b.invoke()
                    self.cliques += 1
                    print(f"    segurança do SAP ({titulo}): cliquei em \"Permitir\" (automação de interface)")
                    return
        except Exception:
            pass
        if janela.handle not in vistas:
            vistas.add(janela.handle)
            print(f"    segurança do SAP ({titulo}): não achei o botão Permitir. Botões: "
                  f"{[x for _b, x in botoes] or 'nenhum botão comum'}")
        try:
            if _trazer_para_frente(janela):             # só com a janela de segurança na frente
                janela.type_keys("%p")
                self.cliques += 1
        except Exception:
            pass


def _foto_pdfs_cv04n():
    """{caminho: (mtime, tamanho)} dos PDFs nas pastas onde a CV04N grava (e no temp do Windows)."""
    vistos = {}
    for pasta in [*PASTAS_CV04N, tempfile.gettempdir()]:
        try:
            with os.scandir(pasta) as it:
                for e in it:
                    if e.is_file() and e.name.lower().endswith(".pdf"):
                        st = e.stat()
                        vistos[e.path] = (st.st_mtime, st.st_size)
        except OSError:
            continue
    return vistos


def _capturar_pdf_cv04n(antes, caminho, timeout=TIMEOUT_CAPTURA_CV04N):
    """Espera um PDF novo (ou o IMGNFE.PDF regravado) ficar estável e copia para a pasta das notas."""
    fim = time.time() + timeout
    leituras = {}
    while time.time() < fim:
        for arq, (mtime, tamanho) in _foto_pdfs_cv04n().items():
            if antes.get(arq) == (mtime, tamanho) or tamanho < TAMANHO_MINIMO_PDF:
                continue
            if not pdf_valido(arq):
                continue
            anterior, repete = leituras.get(arq, (None, 0))
            repete = repete + 1 if anterior == tamanho else 0
            leituras[arq] = (tamanho, repete)
            if repete >= LEITURAS_ESTAVEIS and _copiar_com_retry(arq, caminho):
                _ULTIMA_ORIGEM["caminho"] = arq
                return True
        time.sleep(0.3)
    return False


def _colecao(c):
    """Lista de uma coleção do SAP Scripting (o win32com às vezes não deixa iterar direto)."""
    try:
        return [str(x) for x in c]
    except Exception:
        pass
    try:
        return [str(c.Item(i)) for i in range(int(c.Count))]
    except Exception:
        return []


def _nos_pdf(arvore):
    """Chaves dos arquivos PDF na lista "Originais" do documento. A CV04N costuma trazer o PDF e o XML da
    nota, às vezes repetidos muitas vezes: só os PDFs interessam (abrir o XML não adianta)."""
    try:
        colunas = _colecao(arvore.GetColumnNames())
    except Exception:
        colunas = []
    pdfs = []
    for chave in _colecao(arvore.GetAllNodeKeys()):
        textos = []
        try:
            textos.append(str(arvore.GetNodeTextByKey(chave) or ""))
        except Exception:
            pass
        for col in colunas:
            try:
                textos.append(str(arvore.GetItemText(chave, col) or ""))
            except Exception:
                pass
        textos = [t.strip().upper() for t in textos if t and t.strip()]
        nomes = [t for t in textos if re.search(r"\.(PDF|XML)$", t)]
        if nomes:                              # o nome do arquivo decide (IMGNFE.PDF x XMLNFE.XML)
            if nomes[0].endswith(".PDF"):
                pdfs.append(chave)
        elif "PDF" in textos and "XML" not in textos:     # senão, a coluna "Aplic."
            pdfs.append(chave)
    return pdfs


def _barra_sap(session):
    try:
        return str(session.findById("wnd[0]/sbar").Text or "").strip()
    except Exception:
        return ""


def _janelas_adobe():
    try:
        return [w for w in Desktop(backend="win32").windows()
                if re.search(r"Adobe|Acrobat", w.window_text() or "", re.I) and w.is_visible()]
    except Exception:
        return []


def _fechar_aba_adobe(nome_arquivo):
    """Fecha só a aba do PDF que o programa abriu (Ctrl+W), para o Adobe não acumular abas."""
    if not nome_arquivo:
        return
    base = os.path.splitext(os.path.basename(nome_arquivo))[0].lower()
    for w in _janelas_adobe():
        if base and base in (w.window_text() or "").lower():
            try:
                if _trazer_para_frente(w):          # Ctrl+W só com o Adobe na frente (nunca no SAP)
                    pyautogui.hotkey("ctrl", "w")
                    time.sleep(0.5)
            except Exception:
                pass
            return


def _preso(arquivo):
    """True se outro programa (o Adobe) está com o arquivo aberto: o SAP não consegue gravar por cima."""
    if not os.path.exists(arquivo):
        return False
    try:
        with open(arquivo, "r+b"):
            return False
    except OSError:
        return True


def _fechar_aba_sem_foco(nome_arquivo):
    """Ctrl+W enviado direto para a janela do Adobe que mostra o arquivo (não precisa estar na frente)."""
    base = os.path.splitext(os.path.basename(nome_arquivo))[0].lower()
    for w in _janelas_adobe():
        if base and base in (w.window_text() or "").lower():
            try:
                w.send_keystrokes("^w")
            except Exception:
                pass


def _liberar_copia_cv04n():
    """
    A CV04N grava sempre o mesmo arquivo (C:\\temp\\IMGNFE.PDF). Se o Adobe ainda está com o da nota anterior
    aberto, o SAP não consegue gravar o novo: pergunta se pode substituir e, mesmo com "Permitir", a gravação não
    acontece (foi o que travou a nota 100985953 e as notas que pareciam "rejeitadas"). Antes de cada nota, fecha
    a aba que ficou aberta. Devolve False se não conseguiu liberar o arquivo.
    """
    livre = True
    for pasta in PASTAS_CV04N:
        arq = os.path.join(pasta, "IMGNFE.PDF")
        for tentativa in range(4):
            if not _preso(arq):
                break
            if tentativa % 2 == 0:
                _fechar_aba_sem_foco(arq)
            else:
                _fechar_aba_adobe(arq)
            time.sleep(0.8)
        if _preso(arq):
            livre = False
            print(f"    atenção: o Adobe ainda está com {arq} aberto")
    return livre


def _salvar_pelo_adobe(caminho):
    """Reserva: o PDF abriu no Adobe mas a cópia temporária não apareceu -> Salvar como (Ctrl+Shift+S)."""
    janelas = _janelas_adobe()
    if not janelas:
        return False
    try:
        if not _trazer_para_frente(janelas[0]):
            print("    Adobe: não consegui trazer a janela para a frente; não digitei nada")
            return False
        time.sleep(0.4)
        pyautogui.hotkey("ctrl", "shift", "s")
        time.sleep(1.5)
        salvar_via_pywinauto(caminho)
        return esperar_pdf_pronto(caminho, timeout=15)
    except Exception as e:
        print(f"    Adobe: não consegui salvar ({e})")
        return False


def _baixar_uma_cv04n(session, ocorrencia, caminho):
    """(ok, motivo)."""
    if not _liberar_copia_cv04n():
        # com a nota anterior presa no Adobe, o SAP não grava a nova e o Adobe mostraria a ANTERIOR: salvar
        # daria a nota errada com o nome desta ocorrência. Melhor não baixar e dizer o porquê.
        return False, ("o Adobe ficou com a nota anterior aberta (C:\\temp\\IMGNFE.PDF): feche o Adobe e rode "
                       "de novo para baixar esta")
    session.findById("wnd[0]/tbar[0]/okcd").Text = "/nCV04N"
    session.findById("wnd[0]").sendVKey(0)
    campo = session.findById(CV04N_CAMPO)
    campo.Text = str(ocorrencia)
    session.findById("wnd[0]").sendVKey(0)
    session.findById("wnd[0]/tbar[1]/btn[8]").press()
    time.sleep(0.5)
    grid = None
    try:
        grid = session.findById(CV04N_GRID)
    except Exception:
        pass
    if grid is not None:
        try:
            if int(grid.RowCount or 0) == 0:
                return False, "não encontrada na CV04N"
            grid.currentCellRow = 0
        except Exception:
            pass
        grid.currentCellColumn = "DOKNR"
        grid.doubleClickCurrentCell()
    try:
        arvore = session.findById(CV04N_ARQUIVOS)
    except Exception:
        return False, _barra_sap(session) or "não encontrada na CV04N"
    pdfs = _nos_pdf(arvore)
    if not pdfs:
        # não deu para ler a lista (ou ela não diz o tipo): vai pela posição da gravação, como antes
        pdfs = ["          2", "          1"]
        print("    não consegui identificar o PDF na lista de originais: tentando pela posição")
    elif len(pdfs) > 1:
        print(f"    {len(pdfs)} PDFs iguais na lista de originais: abrindo só o primeiro")
    for no in pdfs[:2]:                    # o primeiro PDF; se ele não vier, mais um
        foto = tirar_foto()
        foto_cv04n = _foto_pdfs_cv04n()
        try:
            arvore.selectNode(no)
            arvore.topNode = no
            arvore.doubleClickNode(no)
        except Exception:
            continue
        try:                               # pergunta do SAP antes de abrir (aplicativo/visualização): confirma
            session.findById("wnd[1]").sendVKey(0)
        except Exception:
            pass
        if _capturar_pdf_cv04n(foto_cv04n, caminho) or capturar_pdf_novo(foto, caminho, timeout=5):
            _fechar_aba_adobe(_ULTIMA_ORIGEM["caminho"])
            return True, ""
    if not _janelas_adobe():
        return False, "o arquivo da CV04N não abriu como PDF"
    print("    cópia temporária não apareceu; salvando pelo Adobe (não mexa no computador agora)...")
    if _salvar_pelo_adobe(caminho) and pdf_valido(caminho):
        return True, ""
    return False, "o PDF abriu pela CV04N, mas não consegui salvar"


def _sap_caiu(erro) -> bool:
    """Conexão com o SAP perdida (ele fechou ou travou): não adianta seguir para a próxima nota."""
    texto = str(erro)
    return any(x in texto for x in ("-2147023174", "-2147417848", "-2147023170", "RPC",
                                    "objeto chamado foi desconectado", "object invoked has disconnected"))


def baixar_notas_cv04n(pendentes):
    """pendentes: [{"linha", "ocorrencia", "arquivo"}]. Devolve {linha: {"status", "obs"}} só com o resultado
    da CV04N (OK ou o motivo)."""
    _carregar_libs_sap()
    os.makedirs(PASTA_DESTINO, exist_ok=True)
    calibrar_pastas()
    session = conectar_sap()
    total = len(pendentes)
    print("=" * 64)
    print(f"  CV04N — {total} nota(s) que não saíram pelo NIXNFSE nem pelo portal")
    print("=" * 64)
    resultados = {}
    for n, item in enumerate(pendentes, start=1):
        nome = item.get("arquivo") or item["ocorrencia"]
        caminho = os.path.join(PASTA_DESTINO, f"{nome}.pdf")
        inicio = time.time()
        prefixo = f"[CV04N {n}/{total}] Ocorrência {item['ocorrencia']}"
        try:
            with VigiaSegurancaSAP():
                ok, motivo = _baixar_uma_cv04n(session, item["ocorrencia"], caminho)
        except Exception as e:
            if _sap_caiu(e):
                print(f"{prefixo} → ✘ o SAP fechou ou travou no meio (a conexão com ele caiu).")
                print("    Parei a CV04N aqui. Abra o SAP de novo, faça login e rode outra vez: "
                      "só as notas que faltam são baixadas.")
                for resto in pendentes[n - 1:]:
                    resultados[resto["linha"]] = {"status": "ERRO: o SAP fechou no meio da CV04N",
                                                  "obs": "o SAP fechou no meio da CV04N"}
                break
            ok, motivo = False, f"erro na CV04N: {e}"
        limpar_extras(PASTA_DESTINO, nome)
        if ok and pdf_valido(caminho):
            nota_esperada = item.get("nota") or ""
            certo, motivo_errado = conferir_nota_do_pdf(caminho, nota_esperada) \
                if nota_esperada and nota_esperada != item["ocorrencia"] else (True, "")
            if not certo:
                ok, motivo = False, motivo_errado
                try:
                    os.remove(caminho)
                except Exception:
                    pass
        if ok and pdf_valido(caminho):
            resultados[item["linha"]] = {"status": "OK", "obs": f"{caminho} (CV04N)"}
            print(f"{prefixo} → ✔ {nome}.pdf salvo [{time.time() - inicio:.1f}s]")
        else:
            resultados[item["linha"]] = {"status": f"ERRO: {motivo}", "obs": motivo}
            print(f"{prefixo} → ✘ {motivo} [{time.time() - inicio:.1f}s]")
    try:
        session.findById("wnd[0]/tbar[0]/okcd").Text = "/n"
        session.findById("wnd[0]").sendVKey(0)
    except Exception:
        pass
    return resultados


def tentar_cv04n(pendentes, resultados):
    """Depois do portal: o que ainda não saiu vai para a CV04N. Junta os resultados (o motivo do portal fica)."""
    if not USAR_CV04N:
        return resultados
    faltam = [p for p in pendentes if (resultados.get(p["linha"]) or {}).get("status") != "OK"]
    if not faltam:
        return resultados
    try:
        cv = baixar_notas_cv04n(faltam)
    except Exception as e:
        print(f"\nCV04N não rodou: {e}")
        return resultados
    for linha, r in cv.items():
        antes = resultados.get(linha)
        if r["status"] == "OK" or antes is None:
            resultados[linha] = r
        else:
            resultados[linha] = {"status": antes["status"], "obs": f"{antes.get('obs', '')} | CV04N: {r['obs']}"}
    return resultados


def imprimir_resumo_nix(resultados):
    ok    = [r for r in resultados.values() if r["status"] == "OK"]
    erros = [r for r in resultados.values() if r["status"] != "OK"]
    print("\n" + "=" * 60)
    print("        RELATÓRIO FINAL — PORTAL")
    print("=" * 60)
    print(f"  Total processado      : {len(resultados)}")
    print(f"  ✔  Salvos com sucesso : {len(ok)}")
    print(f"  ✘  Erros              : {len(erros)}")
    print("=" * 60 + "\n")


# =====================================================================
#            ETAPA 3 — VERIFICAÇÃO — antigo verificanota.py
# =====================================================================
def verificar(registros):
    resultados = []
    for r in registros:
        caminho = os.path.join(PASTA_DESTINO, f"{r['nome_unico']}.pdf")
        existe = os.path.exists(caminho)
        valido = pdf_valido(caminho) if existe else False

        if valido:
            situacao, detalhe = "OK", f"{r['nome_unico']}.pdf presente e válido"
        elif existe:
            situacao, detalhe = "PDF CORROMPIDO", f"{r['nome_unico']}.pdf existe mas não é um PDF válido"
        else:
            situacao = "FALTANDO"
            detalhe = f"Esperado '{r['nome_unico']}.pdf' — não está na pasta"
            if r["duplicada"]:
                detalhe += " (nota com número repetido)"

        resultados.append({**r, "situacao": situacao, "detalhe": detalhe})
    return resultados


def listar_pdfs_orfaos(registros):
    esperados = {r["nome_unico"] for r in registros}
    orfaos = []
    try:
        for nome in os.listdir(PASTA_DESTINO):
            base, ext = os.path.splitext(nome)
            if ext.lower() == ".pdf" and base not in esperados:
                orfaos.append(nome)
    except Exception:
        pass
    return sorted(orfaos)


def gerar_planilha_verificacao(resultados, orfaos):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Verificação"
    cabecalho_planilha(ws,
                       f"Verificação NFS-e — {datetime.now().strftime('%d/%m/%Y %H:%M')}",
                       ["Linha", "Ocorrência", "Nota Fiscal", "Arquivo esperado",
                        "Duplicada?", "Situação", "Detalhe"],
                       [8, 20, 18, 24, 12, 16, 60])

    for row_idx, r in enumerate(resultados, 3):
        fill = {"OK": FILL_VERDE, "FALTANDO": FILL_AMARELO}.get(r["situacao"], FILL_VERMELHO)
        valores = [r["linha"], r["ocorrencia"], r["nota"], f"{r['nome_unico']}.pdf",
                   "SIM" if r["duplicada"] else "", r["situacao"], r["detalhe"]]
        escrever_linha(ws, row_idx, valores, fill, col_texto_esquerda=7)

    if orfaos:
        ws2 = wb.create_sheet("PDFs fora da lista")
        ws2["A1"] = "Arquivos .pdf presentes na pasta mas sem linha correspondente"
        ws2["A1"].font = Font(bold=True)
        for idx, nome in enumerate(orfaos, 3):
            ws2.cell(row=idx, column=1, value=nome)
        ws2.column_dimensions["A"].width = 40

    try:
        wb.save(ARQUIVO_VERIFICACAO)
    except PermissionError:
        print("\n⚠️  FECHE o _verificacao_nfse.xlsx no Excel — não foi possível salvá-lo.")
        return None
    return ARQUIVO_VERIFICACAO


def imprimir_resumo_verificacao(resultados, orfaos):
    ok          = [r for r in resultados if r["situacao"] == "OK"]
    faltando    = [r for r in resultados if r["situacao"] == "FALTANDO"]
    corrompidos = [r for r in resultados if r["situacao"] == "PDF CORROMPIDO"]
    duplicadas  = [r for r in resultados if r["duplicada"]]

    print("\n" + "=" * 64)
    print("          VERIFICAÇÃO — PLANILHA × PASTA DE NOTAS")
    print("=" * 64)
    print(f"  Linhas na planilha              : {len(resultados)}")
    print(f"  Linhas com nota duplicada       : {len(duplicadas)}")
    print("-" * 64)
    print(f"  ✔  OK (arquivo próprio na pasta): {len(ok)}")
    print(f"  ⚠  FALTANDO                     : {len(faltando)}")
    print(f"  ✘  PDF corrompido               : {len(corrompidos)}")
    print(f"  PDFs na pasta fora da lista     : {len(orfaos)}")
    print("=" * 64)

    if not faltando and not corrompidos:
        print("\n  ✅ TUDO CERTO: cada linha da planilha tem seu próprio PDF na pasta.")
    else:
        print(f"\n  ❌ {len(faltando) + len(corrompidos)} linha(s) precisam ser (re)baixadas "
              f"— use a opção 5 do menu.")

    if faltando:
        print("\n  FALTANDO:")
        for r in faltando:
            dup = " [DUPLICADA]" if r["duplicada"] else ""
            print(f"    Linha {str(r['linha']):>4} | Ocorrência {r['ocorrencia']} | "
                  f"{r['nome_unico']}.pdf{dup}")
    if corrompidos:
        print("\n  PDF CORROMPIDO:")
        for r in corrompidos:
            print(f"    Linha {str(r['linha']):>4} | Ocorrência {r['ocorrencia']} | "
                  f"{r['nome_unico']}.pdf")
    if orfaos:
        print("\n  PDFs na pasta sem linha na planilha:")
        for nome in orfaos:
            print(f"    {nome}")
    print("=" * 64 + "\n")


# =====================================================================
#                              FLUXOS
# =====================================================================
def fluxo_sap(registros=None):
    if registros is None:
        registros = ler_planilha(ARQUIVO_LISTA)
    if not registros:
        return
    input("\nDeixe o SAP aberto e logado. ENTER para começar (Ctrl+C cancela)...")
    dados = baixar_notas_sap(registros)
    imprimir_relatorio_sap(dados)
    caminho = gerar_relatorio_excel(dados)
    if caminho:
        print(f"Relatório salvo em: {caminho}")


def fluxo_nix():
    pendentes = ler_pendentes_portal()
    if not pendentes:
        print("Nada para baixar no portal — tudo saiu pelo SAP.")
        return
    if URL_NIX:
        resultados = processar_portal(pendentes)
    else:
        print("NIX_URL não configurada — pulando o portal web e indo direto para a CV04N.")
        resultados = {}
    resultados = tentar_cv04n(pendentes, resultados)
    atualizar_relatorio(resultados)
    imprimir_resumo_nix(resultados)


def fluxo_verificar():
    """Roda a verificação e devolve a lista de linhas pendentes."""
    registros = ler_planilha(ARQUIVO_LISTA)
    if not registros:
        return []
    resultados = verificar(registros)
    orfaos = listar_pdfs_orfaos(registros)
    imprimir_resumo_verificacao(resultados, orfaos)
    caminho = gerar_planilha_verificacao(resultados, orfaos)
    if caminho:
        print(f"Planilha de verificação salva em: {caminho}")
    return [r for r in resultados if r["situacao"] in ("FALTANDO", "PDF CORROMPIDO")]


def fluxo_completo():
    fluxo_sap()
    fluxo_nix()
    fluxo_verificar()


def fluxo_reprocessar():
    """Verifica, rebaixa só as pendentes (SAP → NIX) e verifica de novo.
    Substitui o antigo PEGARNOTAS_FALTANTES.xlsx + troca manual do ARQUIVO_LISTA."""
    pendentes = fluxo_verificar()
    if not pendentes:
        return
    resp = input(f"Rebaixar {len(pendentes)} nota(s) pendente(s) agora? (s/n): ").strip().lower()
    if resp != "s":
        return
    # Os PDFs corrompidos são apagados para a captura gravar por cima sem conflito
    for r in pendentes:
        caminho = os.path.join(PASTA_DESTINO, f"{r['nome_unico']}.pdf")
        if os.path.exists(caminho) and not pdf_valido(caminho):
            try:
                os.remove(caminho)
            except Exception:
                pass
    fluxo_sap(pendentes)
    fluxo_nix()
    print("\n>>> Conferindo de novo depois do reprocessamento:")
    fluxo_verificar()


def trocar_planilha():
    global ARQUIVO_LISTA
    print(f"\nPlanilha atual: {ARQUIVO_LISTA}")
    novo = input("Novo caminho (pode arrastar o arquivo para cá; ENTER mantém): ").strip().strip('"')
    if not novo:
        return
    if not os.path.exists(novo):
        print("⚠️  Arquivo não encontrado — mantida a planilha atual.")
        return
    ARQUIVO_LISTA = novo
    print("Planilha trocada para esta sessão.")


OPCOES = {
    "1": ("Baixar no SAP as notas de serviço (NIXNFSE)", fluxo_sap),
    "2": ("Baixar no portal as que não saíram pelo SAP", fluxo_nix),
    "3": ("Verificar planilha × pasta", fluxo_verificar),
    "4": ("Fluxo completo (1 → 2 → 3)", fluxo_completo),
    "5": ("Rebaixar só o que está faltando", fluxo_reprocessar),
    "6": ("Trocar a planilha de entrada", trocar_planilha),
}


def menu():
    while True:
        print("\n" + "=" * 64)
        print("              DOWNLOAD DE NOTAS — MENU")
        print("=" * 64)
        print(f"  Planilha: {os.path.basename(ARQUIVO_LISTA)}")
        print(f"  Pasta   : {PASTA_DESTINO}")
        print("-" * 64)
        for chave, (descricao, _) in OPCOES.items():
            print(f"  {chave} - {descricao}")
        print("  0 - Sair")
        escolha = input("\nEscolha uma opção: ").strip()

        if escolha == "0":
            print("Até mais!")
            break
        if escolha not in OPCOES:
            print("Opção inválida.")
            continue

        descricao, funcao = OPCOES[escolha]
        print(f"\n>>> {descricao}\n")
        try:
            funcao()
        except KeyboardInterrupt:
            print("\n\n⏹  Interrompido (Ctrl+C) — voltando ao menu.")
        except Exception:
            print("\n✘ Erro inesperado nesta etapa:")
            traceback.print_exc()
            print("Voltando ao menu.")


if __name__ == "__main__":
    menu()