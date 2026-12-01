"""Acesso à planilha principal que fica no SharePoint/OneDrive, via Excel (COM).

Como a planilha é .xlsx (sem macros), quem grava os dados é este módulo:
1. Se a planilha já está aberta no Excel desktop deste PC, grava nela (o
   AutoSave/Salvar envia ao SharePoint na hora).
2. Senão, abre a cópia sincronizada pelo OneDrive (o link do SharePoint é
   convertido na pasta local pelo registro do OneDrive), grava, salva e fecha.
   O OneDrive envia ao SharePoint.
3. Último recurso: abre o próprio link https (exige Office conectado à conta Klabin).

Configuração por computador em ``local.json`` (criado pelo instalador):
  {"planilha_url": "https://klabin-my.sharepoint.com/.../arquivo.xlsx",
   "planilha_local": ""}   <- opcional: caminho local se o OneDrive não mapear
"""
from __future__ import annotations

import json
import re
import shutil
import tempfile
import time
import winreg
from datetime import datetime
from pathlib import Path
from urllib.parse import unquote, urlsplit

import pythoncom
import pywintypes
import win32com.client as win32

BASE = Path(__file__).resolve().parent
ARQ_LOCAL = BASE / "local.json"
ABA_CTRL = "Automação"
NOME_BOTAO = "btnAtualizarPowerBI"
NOME_LINK_PAINEL = "btnPainelGMA"
PROTOCOLO = "gma-atualizar"
MESES = ["JAN", "FEV", "MAR", "ABR", "MAI", "JUN", "JUL", "AGO", "SET", "OUT", "NOV", "DEZ"]
OCUPADO = (-2147418111, -2147417846)  # RPC_E_CALL_REJECTED / SERVERCALL_RETRYLATER


def tentar(fn, *a, vezes=120, **kw):
    """Repete chamadas COM rejeitadas enquanto o Excel está ocupado (ex.: usuário editando célula)."""
    for i in range(vezes):
        try:
            return fn(*a, **kw)
        except pywintypes.com_error as e:
            if e.args[0] in OCUPADO and i < vezes - 1:
                time.sleep(1)
                continue
            raise


def esperar_pronto(xl, wb, limite_s=180):
    """Logo após abrir (ou com o usuário editando uma célula) o Excel recusa chamadas."""
    fim = time.time() + limite_s
    while time.time() < fim:
        try:
            if xl.Ready and wb.Worksheets.Count > 0:
                return
        except pywintypes.com_error as e:
            if e.args[0] not in OCUPADO:
                raise
        time.sleep(1)
    raise RuntimeError("O Excel não respondeu (há alguma janela/aviso aberto no Excel?).")


# --------------------------------------------------------------------------- config
def ler_local() -> dict:
    if ARQ_LOCAL.exists():
        return json.loads(ARQ_LOCAL.read_text(encoding="utf8"))
    return {}


def gravar_local(dados: dict) -> None:
    ARQ_LOCAL.write_text(json.dumps(dados, ensure_ascii=False, indent=1), encoding="utf8")


def normalizar_url(url: str) -> str:
    """Link de compartilhamento (/:x:/r/...?) ou link direto -> https://host/personal/.../arquivo.xlsx"""
    url = (url or "").strip().strip('"')
    if not url:
        return ""
    p = urlsplit(url)
    caminho = unquote(p.path)
    caminho = re.sub(r"^/:[a-z]:/[a-z]/", "/", caminho)  # remove "/:x:/r/"
    return f"{p.scheme}://{p.netloc}{caminho}"


def _mapeamentos_onedrive() -> list[tuple[str, str]]:
    out = []
    raiz = r"Software\SyncEngines\Providers\OneDrive"
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, raiz) as k:
            i = 0
            while True:
                try:
                    sub = winreg.EnumKey(k, i)
                except OSError:
                    break
                i += 1
                try:
                    with winreg.OpenKey(k, sub) as s:
                        url = winreg.QueryValueEx(s, "UrlNamespace")[0]
                        mp = winreg.QueryValueEx(s, "MountPoint")[0]
                        out.append((unquote(url), mp))
                except OSError:
                    pass
    except OSError:
        pass
    return out


def caminho_sincronizado(url: str) -> Path | None:
    """Converte o link do SharePoint no arquivo local sincronizado pelo OneDrive."""
    alvo = normalizar_url(url).lower()
    for ns, mp in sorted(_mapeamentos_onedrive(), key=lambda x: -len(x[0])):
        ns_n = ns.rstrip("/").lower() + "/"
        if alvo.startswith(ns_n):
            rel = normalizar_url(url)[len(ns_n):]
            p = Path(mp, *rel.split("/"))
            if p.exists():
                return p
    return None


# --------------------------------------------------------------------------- abrir
class Planilha:
    """Abre a planilha principal; ``fechar()`` salva e só fecha se foi este script que abriu."""

    def __init__(self, url: str | None = None, caminho: str | None = None):
        loc = ler_local()
        if caminho:            # caminho explícito: não mistura com o link configurado
            self.url = normalizar_url(url or "")
            self.caminho_cfg = caminho
        else:
            self.url = normalizar_url(url or loc.get("planilha_url", ""))
            self.caminho_cfg = loc.get("planilha_local") or ""
        self.xl = None
        self.wb = None
        self.abriu = False   # True = instância/pasta aberta por nós (fechar no fim)
        self.origem = ""
        self.destino = None    # arquivo sincronizado pelo OneDrive a substituir no fim
        self.trabalho = None   # cópia local em que o Excel grava
        self.assinatura = None
        self.conferir = None   # usuário com a planilha aberta: confirma o envio pelo arquivo sincronizado
        self.assinatura_conf = None
        self.confirmado = None  # True/False após fechar(); None = não verificável

    def _nome(self) -> str:
        return (self.url.rsplit("/", 1)[-1] if self.url else Path(self.caminho_cfg).name).lower()

    def _procurar_aberta(self):
        """Planilha já aberta pelo usuário no Excel desktop.

        1º procura a própria pasta de trabalho na tabela de objetos em execução (ROT):
        ela é registrada assim que abre. O Excel.Application só entra na ROT depois que
        o Excel perde o foco, então GetActiveObject falha logo após o clique no botão.
        """
        nome = self._nome()
        if not nome:          # sem nome de arquivo não procura (evita casar com qualquer pasta aberta)
            return None
        # Compara o CAMINHO COMPLETO (link do SharePoint / pasta sincronizada / caminho configurado):
        # uma cópia baixada com o mesmo nome (ex.: Downloads) não é a planilha principal.
        alvos = set()
        if self.url:
            alvos.add(self.url.lower())
            sinc = caminho_sincronizado(self.url)
            if sinc:
                alvos.add(str(sinc).replace("\\", "/").lower())
        if self.caminho_cfg:
            alvos.add(str(Path(self.caminho_cfg).resolve()).replace("\\", "/").lower())

        def e_alvo(ident: str) -> bool:
            return unquote(str(ident)).replace("\\", "/").lower() in alvos

        # Reserva: a planilha foi movida de pasta no SharePoint/OneDrive. Aceita o mesmo
        # nome de arquivo desde que esteja no MESMO site (nunca uma cópia em Downloads).
        base_url = self.url.lower().split("/documents/")[0] + "/" if "/documents/" in self.url.lower() else ""

        def e_movida(ident: str) -> bool:
            s = unquote(str(ident)).replace("\\", "/").lower()
            return bool(base_url) and s.startswith(base_url) and s.rsplit("/", 1)[-1] == nome

        def corrigir_link(ident: str) -> None:
            # Atualiza só as entradas que apontavam para ESTE arquivo (mesmo nome)
            novo = unquote(str(ident))
            loc = ler_local()
            if normalizar_url(loc.get("planilha_url", "")).rsplit("/", 1)[-1].lower() == nome:
                loc["planilha_url"] = novo
            for k, u in (loc.get("planilhas_mes") or {}).items():
                if normalizar_url(u).rsplit("/", 1)[-1].lower() == nome:
                    loc["planilhas_mes"][k] = novo
            gravar_local(loc)
            self.url = normalizar_url(novo)

        movida = None
        try:
            rot = pythoncom.GetRunningObjectTable()
            ctx = pythoncom.CreateBindCtx(0)
            for mk in rot:
                try:
                    dn = mk.GetDisplayName(ctx, None)
                except pywintypes.com_error:
                    continue
                if e_alvo(dn) or (movida is None and e_movida(dn)):
                    obj = rot.GetObject(mk).QueryInterface(pythoncom.IID_IDispatch)
                    wb = win32.Dispatch(obj)
                    if e_alvo(dn):
                        return tentar(lambda: wb.Application), wb
                    movida = (dn, wb)
            if movida:
                corrigir_link(movida[0])
                wb = movida[1]
                return tentar(lambda: wb.Application), wb
        except pywintypes.com_error:
            pass
        try:
            xl = win32.GetActiveObject("Excel.Application")
        except pywintypes.com_error:
            return None
        livros = [(str(tentar(lambda: wb.FullName)), wb) for wb in tentar(lambda: list(xl.Workbooks))]
        for fn, wb in livros:
            if e_alvo(fn):
                return xl, wb
        for fn, wb in livros:
            if e_movida(fn):
                corrigir_link(fn)
                return xl, wb
        return None

    def abrir(self, somente_leitura: bool = False):
        pythoncom.CoInitialize()
        achou = self._procurar_aberta()
        if achou:
            self.xl, self.wb = achou
            self.origem = "Excel aberto pelo usuário"
            esperar_pronto(self.xl, self.wb)
            self.conferir = caminho_sincronizado(self.url) if self.url else None
            if self.conferir:
                self.assinatura_conf = (self.conferir.stat().st_size, self.conferir.stat().st_mtime)
            return self
        alvos = []
        p = caminho_sincronizado(self.url) if self.url else None
        if p:
            alvos.append((str(p), "pasta sincronizada do OneDrive"))
        if self.caminho_cfg and Path(self.caminho_cfg).exists():
            alvos.append((self.caminho_cfg, "caminho de local.json"))
        if not alvos and self.url:
            alvos.append((self.url, "link do SharePoint"))
        if not alvos:
            raise RuntimeError("Planilha não encontrada: rode INSTALAR.bat ou ajuste planilha_local em local.json.")
        self.xl = win32.DispatchEx("Excel.Application")
        tentar(setattr, self.xl, "Visible", False)
        tentar(setattr, self.xl, "DisplayAlerts", False)
        self.abriu = True
        erros = []
        for alvo, desc in alvos:
            try:
                abrir_em = alvo
                if not alvo.lower().startswith("http"):
                    # O Excel trata o arquivo sincronizado como documento da nuvem e o "Salvar"
                    # depende da conta do Office. Por isso grava numa cópia local comum e,
                    # no fim, substitui o arquivo sincronizado: quem envia é o OneDrive.
                    self.destino = Path(alvo)
                    dados = self.destino.read_bytes()   # também baixa arquivo "somente online"
                    pasta = Path(tempfile.gettempdir()) / "automacao_gma"
                    pasta.mkdir(exist_ok=True)
                    self.trabalho = pasta / self.destino.name
                    self.trabalho.write_bytes(dados)
                    self.assinatura = self._assinatura()
                    abrir_em = str(self.trabalho)
                self.wb = tentar(self.xl.Workbooks.Open, abrir_em, UpdateLinks=0, ReadOnly=somente_leitura)
                self.origem = desc
                esperar_pronto(self.xl, self.wb)
                return self
            except Exception as e:  # noqa: BLE001
                erros.append(f"{desc}: {e}")
        self.fechar(salvar=False)
        raise RuntimeError("Não consegui abrir a planilha:\n" + "\n".join(erros))

    def _assinatura(self):
        st = self.destino.stat()
        return st.st_size, st.st_mtime

    def backup(self) -> Path:
        pasta = BASE / "backups"
        pasta.mkdir(exist_ok=True)
        nome = Path(unquote(str(self.wb.Name)))
        destino = pasta / f"{datetime.now():%Y%m%d_%H%M%S}_{nome.stem}{nome.suffix}"
        if self.destino is not None:
            shutil.copyfile(self.destino, destino)
        else:
            tentar(self.wb.SaveCopyAs, str(destino))
        antigos = sorted(pasta.glob("*" + nome.suffix))[:-15]   # guarda os 15 mais recentes
        for a in antigos:
            try:
                a.unlink()
            except OSError:
                pass
        return destino

    def fechar(self, salvar: bool = True):
        try:
            if self.wb is not None and salvar:
                tentar(self.wb.Save)
            if self.abriu:
                if self.wb is not None:
                    tentar(self.wb.Close, False)
                if self.xl is not None:
                    tentar(self.xl.Quit, vezes=10)
        finally:
            self.wb = None
            self.xl = None
        if salvar and self.destino is not None and self.trabalho is not None:
            if self._assinatura() != self.assinatura:
                raise RuntimeError("A planilha foi alterada no SharePoint durante a gravação. "
                                   "Nada foi sobrescrito; clique no botão de novo.")
            for i in range(30):
                try:
                    shutil.copyfile(self.trabalho, self.destino)
                    break
                except PermissionError:
                    if i == 29:
                        raise RuntimeError("O arquivo sincronizado está bloqueado (aberto em outro programa?).")
                    time.sleep(2)
        if salvar and self.destino is not None:
            self.confirmado = True
        if salvar and not self.abriu and self.conferir is not None:
            # O Excel do usuário salvou no SharePoint? O OneDrive baixa a nova versão
            # para a pasta sincronizada; se não mudar, o Office não está enviando.
            self.confirmado = False
            for _ in range(45):
                st = self.conferir.stat()
                if (st.st_size, st.st_mtime) != self.assinatura_conf:
                    self.confirmado = True
                    break
                time.sleep(2)
        if self.trabalho is not None:
            try:
                self.trabalho.unlink()
            except OSError:
                pass
            self.trabalho = None


# --------------------------------------------------------------------------- aba de controle
def garantir_aba_controle(wb):
    nomes = tentar(lambda: [ws.Name for ws in wb.Worksheets])
    if ABA_CTRL in nomes:
        return wb.Worksheets(ABA_CTRL)
    ws = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = ABA_CTRL
    ws.Range("A1").Value = "AUTOMAÇÃO - ATUALIZAÇÃO POWER BI"
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14
    rot = ["Computador que executou", "Início manual (opcional, uso único)", "Fim manual (opcional, uso único)",
           "Última execução", "Período usado", "Ano da planilha (vazio = ano da Capa!A24)"]
    for i, t in enumerate(rot):
        ws.Cells(3 + i, 1).Value = t
    ws.Range("C4").Value = "Vazio = segunda-feira da semana do clique (segunda-feira fecha a semana anterior)"
    ws.Range("C5").Value = "Vazio = dia/hora do clique. Datas manuais são apagadas após cada execução."
    ws.Range("A10:E10").Value = ("Data/hora", "Aba", "Status", "Mensagem", "Valor")
    ws.Range("A10:E10").Font.Bold = True
    ws.Columns("A").ColumnWidth = 42
    ws.Columns("B").ColumnWidth = 28
    ws.Columns("C").ColumnWidth = 14
    ws.Columns("D").ColumnWidth = 90
    return ws


def _como_data(v):
    if isinstance(v, datetime):
        return v.replace(tzinfo=None)
    if hasattr(v, "year"):
        return datetime(v.year, v.month, v.day)
    if isinstance(v, str) and v.strip():
        for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d/%m/%y"):
            try:
                return datetime.strptime(v.strip(), fmt)
            except ValueError:
                pass
    return None


def ler_datas_manuais(wb):
    if ABA_CTRL not in tentar(lambda: [w.Name for w in wb.Worksheets]):
        return None, None
    ws = tentar(wb.Worksheets, ABA_CTRL)
    return _como_data(tentar(lambda: ws.Range("B4").Value)), _como_data(tentar(lambda: ws.Range("B5").Value))


def ano_da_planilha(wb) -> int:
    s = ""
    try:
        s = str(wb.Worksheets(ABA_CTRL).Range("B8").Value or "")
    except pywintypes.com_error:
        pass
    if not re.fullmatch(r"\d{4}(\.0)?", s):
        try:
            s = str(wb.Worksheets("Capa").Range("A24").Value or "")
        except pywintypes.com_error:
            s = ""
    m = re.search(r"(20\d\d)", s)
    return int(m.group(1)) if m else datetime.now().year


def _coluna_do_mes(ws, mes: str, cache: dict) -> int:
    if ws.Name not in cache:
        grade = tentar(lambda: ws.Range("A1:T12").Value) or ()
        achado = {}
        for linha in grade:
            for c, v in enumerate(linha, start=1):
                t = str(v or "").strip().upper()
                if t in MESES and t not in achado:
                    achado[t] = c
        cache[ws.Name] = achado
    return cache[ws.Name].get(mes.upper(), 0)


def _valor(s: str):
    if s == "" or re.search(r"[^0-9.eE+\-]", s):
        return s
    try:
        return float(s)
    except ValueError:
        return s


def aplicar_resultado(wb, arq_tsv: str, periodo_txt: str, computador: str) -> dict:
    """Grava o resultado do atualizar.py nas abas. Retorna contagens."""
    wsC = garantir_aba_controle(wb)
    ano = tentar(ano_da_planilha, wb)
    abas = tentar(lambda: {ws.Name: ws for ws in wb.Worksheets})
    cont = {"ok": 0, "pend": 0, "erro": 0}
    log = []
    agora = datetime.now()

    def reg(aba, st, msg, val=""):
        log.append((agora.strftime("%d/%m/%Y %H:%M:%S"), aba, st, msg, val))

    cache_col: dict = {}
    listas: dict = {}
    linhas = Path(arq_tsv).read_text(encoding="utf8").splitlines()[1:]
    for ln in linhas:
        c = ln.split("\t")
        if len(c) < 8:
            continue
        tipo, aba = c[0], c[1]
        if tipo in ("MES", "CEL"):
            ws = abas.get(aba)
            if ws is None:
                reg(aba, "ERRO", "Aba não encontrada")
                cont["erro"] += 1
                continue
            v = _valor(c[5])
            if tipo == "CEL":
                tentar(setattr, ws.Range(c[4]), "Value", v)
                cont["ok"] += 1
                continue
            if c[4] and c[4].isdigit() and int(c[4]) != ano:
                reg(aba, "IGNORADO", f"{c[3]}/{c[4]} pertence a outra planilha anual (esta é {ano})", c[5])
                continue
            col = _coluna_do_mes(ws, c[3], cache_col)
            if not col:
                reg(aba, "ERRO", f"Coluna do mês {c[3]} não encontrada")
                cont["erro"] += 1
                continue
            cel = tentar(ws.Cells, int(c[2]), col)
            if tentar(lambda: cel.HasFormula):
                reg(aba, "IGNORADO", f"Célula {tentar(cel.GetAddress, False, False)} tem fórmula", c[5])
                continue
            tentar(setattr, cel, "Value", v)
            cont["ok"] += 1
        elif tipo == "LOG":
            reg(aba, c[6], c[7])
            if c[6] in ("PENDENTE", "SEM_ACESSO"):
                cont["pend"] += 1
            elif c[6] == "ERRO":
                cont["erro"] += 1
        elif tipo == "LST":
            if c[4] and c[4].isdigit() and int(c[4]) != ano:
                continue
            listas.setdefault((aba, c[2], c[3]), []).append((c[5], c[7]))

    # Listas de texto (ocorrências / acidentes): uma linha por item, sem duplicar
    for (aba, ancora, mes), itens in listas.items():
        ws = abas.get(aba)
        if ws is None:
            reg(aba, "ERRO", "Aba não encontrada")
            cont["erro"] += 1
            continue
        try:
            n = tentar(inserir_lista, ws, ancora, mes, itens)
            cont["ok"] += n
            if n:
                reg(aba, "OK", f"{n} linha(s) nova(s) em {MESES_NOME[MESES.index(mes)]} ({ancora})")
        except Exception as e:  # noqa: BLE001
            reg(aba, "ERRO", f"Lista {ancora}/{mes}: {e}")
            cont["erro"] += 1

    tentar(wsC.Range("A11:E3000").ClearContents)
    if log:
        tentar(setattr, wsC.Range(wsC.Cells(11, 1), wsC.Cells(10 + len(log), 5)), "Value", log)
    tentar(setattr, wsC.Range("B3"), "Value", computador)
    tentar(setattr, wsC.Range("B6"), "Value", agora.strftime("%d/%m/%Y %H:%M"))
    tentar(setattr, wsC.Range("B7"), "Value", periodo_txt)
    tentar(wsC.Range("B4:B5").ClearContents)   # datas manuais valem para UMA execução
    return cont


# --------------------------------------------------------------------------- planilha por mês
# Uma planilha por mês na mesma pasta do OneDrive. local.json:
#   "planilhas_mes": {"2026-11": "<link>", "2026-12": "<link>"}   e   "planilha_url" = a do mês mais recente.
MESES_TITULO = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto",
                "Setembro", "Outubro", "Novembro", "Dezembro"]


def chave_mes(ano: int, mes: int) -> str:
    return f"{ano}-{mes:02d}"


def mapa_planilhas() -> dict:
    """{'2026-11': link, ...}. Sem mapa ainda: a planilha configurada é a do mês da Capa (ou do mês atual)."""
    loc = ler_local()
    mapa = dict(loc.get("planilhas_mes") or {})
    if not mapa and loc.get("planilha_url"):
        hoje = datetime.now()
        mapa[chave_mes(hoje.year, hoje.month)] = normalizar_url(loc["planilha_url"])
    return dict(sorted(mapa.items()))


def nome_planilha_mes(ano: int, mes: int) -> str:
    return f"Relatório de Gestão GMA {ano} - {mes:02d} {MESES_TITULO[mes - 1]}.xlsx"


def garantir_planilha_mes(ano: int, mes: int, log=print) -> tuple[str, bool]:
    """Link da planilha do mês. Se não existir, cria copiando a do mês anterior mais recente
    (mesma pasta do OneDrive), troca a Capa!A24 para o mês novo e registra em local.json.
    Retorna (link, criada_agora)."""
    mapa = mapa_planilhas()
    k = chave_mes(ano, mes)
    if k in mapa:
        return mapa[k], False
    anteriores = [x for x in mapa if x < k]
    if not anteriores:
        raise RuntimeError(f"Não há planilha anterior a {MESES_TITULO[mes - 1]}/{ano} para copiar.")
    url_base = mapa[anteriores[-1]]
    origem = caminho_sincronizado(url_base)
    if origem is None:
        raise RuntimeError(f"A planilha {url_base.rsplit('/', 1)[-1]} não está na pasta sincronizada do OneDrive.")
    nome = nome_planilha_mes(ano, mes)
    destino = origem.parent / nome
    url = url_base.rsplit("/", 1)[0] + "/" + nome
    if not destino.exists():
        base = Planilha(url=url_base)
        pythoncom.CoInitialize()
        aberta = base._procurar_aberta()
        if aberta:   # aberta no Excel: o arquivo fica travado; copia o que está no Excel
            tentar(aberta[1].SaveCopyAs, str(destino))
        else:
            shutil.copyfile(origem, destino)
        log(f"Planilha do mês criada: {destino}")
    # prepara a cópia para o mês novo
    pl = Planilha(url=url).abrir()
    try:
        tentar(setattr, pl.wb.Worksheets("Capa").Range("A24"), "Value", f"{MESES_TITULO[mes - 1]} {ano}")
        ws = garantir_aba_controle(pl.wb)
        tentar(ws.Range("B4:B5").ClearContents)
        tentar(ws.Range("B6:B7").ClearContents)
        tentar(ws.Range("A11:E3000").ClearContents)
        if str(tentar(lambda: ws.Range("B8").Value) or "").strip():
            tentar(setattr, ws.Range("B8"), "Value", ano)
        tentar(mostrar_progresso, pl.wb, None,
               f"Planilha de {MESES_TITULO[mes - 1]}/{ano} criada em {datetime.now():%d/%m/%Y %H:%M}")
    finally:
        pl.fechar(salvar=True)
    loc = ler_local()
    loc.setdefault("planilhas_mes", {})
    loc["planilhas_mes"].update(mapa)
    loc["planilhas_mes"][k] = url
    loc["planilhas_mes"] = dict(sorted(loc["planilhas_mes"].items()))
    if k == max(loc["planilhas_mes"]):
        loc["planilha_url"] = url
    gravar_local(loc)
    return url, True


# --------------------------------------------------------------------------- listas
MESES_NOME = ["JANEIRO", "FEVEREIRO", "MARÇO", "ABRIL", "MAIO", "JUNHO", "JULHO", "AGOSTO",
              "SETEMBRO", "OUTUBRO", "NOVEMBRO", "DEZEMBRO"]
_PLACEHOLDER = re.compile(r"^\s*(n[ãa]o (foram registrad|tivemos|houve)|sem ocorr|-?\s*$)", re.I)


def _sa(s) -> str:
    import unicodedata
    s = unicodedata.normalize("NFKD", str(s or ""))
    return "".join(ch for ch in s if not unicodedata.combining(ch)).lower()


def _ja_existe(chave: str, textos: list[str]) -> bool:
    partes = [p.replace(" ", "").lower() for p in chave.split("|")[:2] if p]
    def achou(p, n):
        # "37min" pode vir colado no número da nota ("37min002000131955"): depois de
        # letra só exige que não siga outra letra; depois de dígito, nem dígito nem letra
        fim = r"(?![a-z])" if p[-1:].isalpha() else r"(?![0-9a-z])"
        return re.search(r"(?<![0-9a-z])" + re.escape(_sa(p)) + fim, n)
    for t in textos:
        n = _sa(t).replace(" ", "")
        if all(achou(p, n) for p in partes):
            return True
    return False


_PREFIXO_ITEM = re.compile(r"^\s*\d{1,2}/\d{1,2}\s*-\s*[^-(]+?(?=\s*-)")


def formatar_item(ws, r: int, texto: str) -> None:
    """Mesmo padrão das linhas digitadas: 'dd/mm - Área' em negrito, resto normal, altura ajustada."""
    cel = ws.Cells(r, 2)
    tentar(setattr, cel.Font, "Bold", False)
    m = _PREFIXO_ITEM.match(texto)
    if m:
        tentar(setattr, cel.GetCharacters(1, len(m.group(0).rstrip())).Font, "Bold", True)
    _ajustar_altura(ws, r, texto)


def _nova_linha(ws, r_modelo: int) -> int:
    """Insere uma linha abaixo de r_modelo com a mesma formatação/mescla da coluna B."""
    r = r_modelo + 1
    ws.Rows(r).Insert(Shift=-4121, CopyOrigin=0)        # xlDown, formato da linha de cima
    area = ws.Cells(r_modelo, 2).MergeArea
    ncol = area.Columns.Count
    if ncol > 1:
        ws.Range(ws.Cells(r, 2), ws.Cells(r, 1 + ncol)).Merge()
    ws.Cells(r, 1).Value = None
    return r


def _ajustar_altura(ws, r: int, texto: str):
    """Altura exata da linha: o Excel não faz AutoFit em célula mesclada, então mede o texto
    numa célula auxiliar (mesma largura total e fonte) fora da área usada e copia a altura."""
    cel = ws.Cells(r, 2)
    if not cel.WrapText:
        return
    area = cel.MergeArea
    largura = sum(area.Columns(i).ColumnWidth for i in range(1, area.Columns.Count + 1))
    ur = ws.UsedRange
    col_aux = ur.Column + ur.Columns.Count + 2
    aux = ws.Cells(r, col_aux)
    larg_ant = ws.Columns(col_aux).ColumnWidth
    try:
        ws.Columns(col_aux).ColumnWidth = min(255, largura)
        # soma de larguras em "caracteres" perde o espaçamento entre colunas: iguala em pontos
        for _ in range(2):
            ws.Columns(col_aux).ColumnWidth = min(255, ws.Columns(col_aux).ColumnWidth
                                                  * area.Width / ws.Columns(col_aux).Width)
        aux.Font.Name, aux.Font.Size = cel.Font.Name, cel.Font.Size
        aux.WrapText = True
        aux.Value = texto
        m = _PREFIXO_ITEM.match(texto)
        if m:
            aux.GetCharacters(1, len(m.group(0).rstrip())).Font.Bold = True
        ws.Rows(r).AutoFit()
        altura = ws.Rows(r).RowHeight
    finally:
        aux.Clear()
        ws.Columns(col_aux).ColumnWidth = larg_ant
    ws.Rows(r).RowHeight = max(15, altura)


def inserir_lista(ws, ancora: str, mes: str, itens: list[tuple[str, str]]) -> int:
    """Acrescenta os itens no bloco do mês (ex.: 'NOVEMBRO:') abaixo da linha-âncora
    (ex.: 'DESTAQUES PMAD L6'). Não duplica (compara data + minutos / data + tipo),
    substitui textos como 'Não tivemos ocorrências' e cria o rótulo do mês se faltar."""
    col_a = ws.Range("A1:A600").Value
    textos_a = [_sa(v[0]).strip() for v in col_a]
    r_anc = next((i + 1 for i, t in enumerate(textos_a) if t.startswith(_sa(ancora))), None)
    if r_anc is None:
        raise RuntimeError(f"Âncora '{ancora}' não encontrada na coluna A")
    alvo = _sa(MESES_NOME[MESES.index(mes)])
    rotulos = {}
    for i in range(r_anc, len(textos_a)):
        t = textos_a[i].rstrip(":").strip()
        if t in [_sa(m) for m in MESES_NOME]:
            rotulos[t] = i + 1

    def fim_bloco(r_ini):
        r = r_ini + 1
        while r < r_ini + 200:
            a = ws.Cells(r, 1).Value
            b = ws.Cells(r, 2).Value
            if (a not in (None, "")) or b is None:
                return r - 1
            r += 1
        return r - 1

    r_mes = rotulos.get(alvo)
    if r_mes is None:
        # cria o rótulo depois do último mês anterior existente
        anteriores = [rotulos[_sa(m)] for m in MESES_NOME[:MESES.index(mes)] if _sa(m) in rotulos]
        if not anteriores:
            raise RuntimeError(f"Nenhum mês anterior a {mes} no bloco '{ancora}'")
        r_ult = max(anteriores)
        r_fim = fim_bloco(r_ult)
        r_mes = _nova_linha(ws, r_fim)
        ws.Cells(r_ult, 1).Copy(ws.Cells(r_mes, 1))
        ws.Cells(r_mes, 1).Value = MESES_NOME[MESES.index(mes)] + ":"
        ws.Cells(r_mes, 2).Value = None

    r_fim = fim_bloco(r_mes)
    linhas_bloco = list(range(r_mes, r_fim + 1))
    textos = [str(ws.Cells(r, 2).Value or "") for r in linhas_bloco]
    reais = [t for t in textos if not _PLACEHOLDER.match(t)]
    livres = [r for r, t in zip(linhas_bloco, textos) if _PLACEHOLDER.match(t)]

    novos = [(t, k) for t, k in itens if k != "VAZIO" and not _ja_existe(k, reais)]
    if not novos:
        if not reais and any(k == "VAZIO" for _, k in itens):
            vazio = next(t for t, k in itens if k == "VAZIO")
            ws.Cells(r_mes, 2).Value = vazio
        return 0
    escritos = 0
    ultimo = r_fim
    for texto, _ in novos:
        if livres:
            r = livres.pop(0)
        else:
            r = _nova_linha(ws, ultimo)
        ws.Cells(r, 2).Value = texto
        formatar_item(ws, r, texto)
        ultimo = max(ultimo, r)
        escritos += 1
    for r in livres:                       # sobra de "Não tivemos ocorrências" abaixo de itens reais
        if r != r_mes:
            ws.Cells(r, 2).Value = None
    return escritos


# --------------------------------------------------------------------------- botão
# Os botões são CÉLULAS com hyperlink (não formas): o Excel na web (OneDrive/SharePoint)
# só seleciona a forma ao clicar, mas segue links de célula - assim funcionam nos dois.
CEL_BOTAO = "M18:P19"
CEL_PAINEL = "M21:P21"
CEL_BARRA = "M23:P23"      # barra de progresso da automação (Capa)
CEL_ETAPA = "M24:P24"      # texto da etapa atual


def barra_texto(frac: float, largura: int = 28) -> str:
    n = max(0, min(largura, round(frac * largura)))
    return "█" * n + "░" * (largura - n) + f"  {frac:.0%}"


def mostrar_progresso(wb, frac: float | None, etapa: str, erro: bool = False) -> None:
    """Desenha a barra de progresso na Capa (célula com texto: funciona no desktop e na web).

    ``frac`` None limpa a barra. Rápido e tolerante: se o Excel estiver ocupado (usuário
    editando uma célula), pula esta atualização em vez de travar a automação."""
    capa = wb.Worksheets("Capa")
    barra, txt = capa.Range(CEL_BARRA), capa.Range(CEL_ETAPA)
    if not barra.MergeCells:
        barra.Merge()
        barra.HorizontalAlignment = -4108
        barra.VerticalAlignment = -4108
        barra.Font.Name = "Consolas"
        barra.Font.Size = 10
        barra.Font.Bold = True
    if not txt.MergeCells:
        txt.Merge()
        txt.HorizontalAlignment = -4108
        txt.VerticalAlignment = -4160      # topo
        txt.WrapText = True
        txt.Font.Name = "Calibri"
        txt.Font.Size = 9
        txt.Font.Italic = True
    if frac is None:
        barra.Cells(1, 1).Value = ""
        txt.Cells(1, 1).Value = etapa
    else:
        barra.Cells(1, 1).Value = barra_texto(frac)
        txt.Cells(1, 1).Value = etapa
    cor = 0x2E2EC0 if erro else 0x3D8400   # BGR: vermelho / verde Klabin
    barra.Font.Color = cor
    txt.Font.Color = 0x2E2EC0 if erro else 0x505050


def _remover_formas(capa, *nomes) -> None:
    for shp in list(capa.Shapes):
        if shp.Name in nomes:
            shp.Delete()


def _botao_celula(capa, ender: str, texto: str, url: str, cor_bgr: int, dica: str, tam: int) -> None:
    rng = capa.Range(ender)
    for h in list(rng.Hyperlinks):
        h.Delete()
    rng.UnMerge()
    rng.ClearContents()
    rng.Merge()
    capa.Hyperlinks.Add(Anchor=rng.Cells(1, 1), Address=url, ScreenTip=dica, TextToDisplay=texto)
    # Com protocolo próprio (gma-atualizar:) o Excel ignora TextToDisplay e mostra o endereço:
    # grava o rótulo direto na célula (o link continua).
    rng.Cells(1, 1).Value = texto
    rng.Interior.Color = cor_bgr
    rng.HorizontalAlignment = -4108   # centro
    rng.VerticalAlignment = -4108
    rng.WrapText = True
    f = rng.Font
    f.Color = 0xFFFFFF
    f.Bold = True
    f.Underline = -4142               # sem sublinhado
    f.Size = tam
    f.Name = "Calibri"
    for b in (7, 8, 9, 10):           # bordas brancas finas = aparência de botão
        rng.Borders(b).LineStyle = 1
        rng.Borders(b).Color = 0xFFFFFF
        rng.Borders(b).Weight = 4 if b in (9,) else 2


def criar_botao(wb) -> None:
    """Botão ATUALIZAR na Capa: célula com link para o protocolo gma-atualizar: (sem macro)."""
    capa = wb.Worksheets("Capa")
    _remover_formas(capa, NOME_BOTAO)
    _botao_celula(capa, CEL_BOTAO, "⟳  ATUALIZAR DADOS POWER BI", f"{PROTOCOLO}:executar", 0x53992B,
                  "Busca os dados no Power BI (roda no PC onde a automação está instalada)", 13)


def criar_link_painel(wb, url_painel: str) -> None:
    """Botão 'ABRIR PAINEL GMA' na Capa: célula com link para o painel HTML no SharePoint."""
    capa = wb.Worksheets("Capa")
    _remover_formas(capa, NOME_LINK_PAINEL)
    # Abre pelo protocolo da automação: o painel vai direto para o navegador (arquivo sincronizado do
    # OneDrive), sem o visualizador do SharePoint. url_painel fica só como referência.
    _botao_celula(capa, CEL_PAINEL, "▶  ABRIR PAINEL GMA (APRESENTAÇÃO)", f"{PROTOCOLO}:painel", 0x2A4A0A,
                  "Abre o painel de indicadores no navegador deste PC", 12)

