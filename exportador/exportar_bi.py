# -*- coding: utf-8 -*-
"""
Exporta os dados dos 6 painéis Excel da SOLB para o BI web (GitHub Pages).

Lê SOMENTE as tabelas tratadas que alimentam as tabelas dinâmicas dos painéis
(sem nome de paciente, CPF ou telefone), soma as linhas repetidas, criptografa
tudo com a senha do login (AES-256 + HMAC-SHA256, chave PBKDF2) e grava
"dados.enc" na pasta do site. Opcionalmente faz commit e push no GitHub.

Uso:
  python exportar_bi.py                 -> gera e publica (git push)
  python exportar_bi.py --sem-publicar  -> só gera o arquivo
Configuração: seção [bi] do config.ini (usuários e pasta do repositório).
"""
import argparse
import base64
import configparser
import datetime as dt
import glob
import gzip
import hashlib
import hmac
import json
import os
import re
import secrets
import subprocess
import sys
import zipfile
import xml.etree.ElementTree as ET

import openpyxl
from openpyxl.utils import range_boundaries

AQUI = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, AQUI)
from aes_puro import aes_cbc_encrypt  # noqa: E402
NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
ITERACOES = 250000

PAINEIS = {
    "agend": "PAINEL DE AGENDAMENTOS",
    "atend": "PAINEL DE ATENDIMENTOS",
    "cirurg": "PAINEL DE CIRURGIAS",
    "exames": "PAINEL DE EXAMES",
    "comp": "PAINEL COMPARATIVO",
    "cx": "PAINEL LIGA",
}


def log(msg):
    print(dt.datetime.now().strftime("%H:%M:%S"), msg, flush=True)


# ----------------------------------------------------------------- leitura xlsx
def tabelas_do_arquivo(caminho):
    """{nome_tabela: (nome_aba, ref)} lendo o XML do xlsx (rápido, sem abrir tudo)."""
    out = {}
    with zipfile.ZipFile(caminho) as z:
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rmap = {r.get("Id"): r.get("Target") for r in rels}
        rid = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
        for sh in wb.find("m:sheets", NS):
            alvo = rmap[sh.get(rid)].lstrip("/")
            alvo = alvo if alvo.startswith("xl/") else "xl/" + alvo
            relp = alvo.replace("worksheets/", "worksheets/_rels/") + ".rels"
            if relp not in z.namelist():
                continue
            for r in ET.fromstring(z.read(relp)):
                if r.get("Type", "").endswith("/table"):
                    tp = os.path.normpath(os.path.join(os.path.dirname(alvo), r.get("Target"))).replace("\\", "/")
                    t = ET.fromstring(z.read(tp))
                    out[t.get("displayName") or t.get("name")] = (sh.get("name"), t.get("ref"))
    return out


def formulas_calculadas(caminho):
    """{campo_calculado: formula} das tabelas dinâmicas (ex.: '% do Geral': 'Quantidade/ 36066')."""
    out = {}
    with zipfile.ZipFile(caminho) as z:
        for n in z.namelist():
            if n.startswith("xl/pivotCache/pivotCacheDefinition") and n.endswith(".xml"):
                for cf in ET.fromstring(z.read(n)).iter("{%s}cacheField" % NS["m"]):
                    if cf.get("formula"):
                        out[cf.get("name")] = cf.get("formula")
    return out


def listas_manuais_exames(caminho):
    """Listas de exames marcadas à mão nas tabelas dinâmicas dos cartões
    TOTAL DE RESSONANCIAS / USG / TOMOGRAFIAS (o Excel só soma os nomes marcados)."""
    m = "{%s}" % NS["m"]
    with zipfile.ZipFile(caminho) as z:
        caches = {}
        for n in z.namelist():
            if n.startswith("xl/pivotCache/pivotCacheDefinition") and n.endswith(".xml"):
                caches[n] = ET.fromstring(z.read(n))
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = {r.get("Id"): r.get("Target") for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
        rid = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
        cache_por_id = {pc.get("cacheId"): caches.get("xl/" + rels[pc.get(rid)].lstrip("/").replace("xl/", ""))
                        for pc in wb.iter(m + "pivotCache")}
        listas = {}
        for n in z.namelist():
            if not (n.startswith("xl/pivotTables/pivotTable") and n.endswith(".xml")):
                continue
            pt = ET.fromstring(z.read(n))
            cd = cache_por_id.get(pt.get("cacheId"))
            if cd is None:
                continue
            campos = list(cd.iter(m + "cacheField"))
            linhas = [int(f.get("x")) for f in pt.iter(m + "field") if int(f.get("x")) >= 0]
            pfs = list(pt.find(m + "pivotFields"))
            for i, pf in enumerate(pfs):
                if i >= len(campos) or campos[i].get("name") != "Tipo de Exame" or i not in linhas:
                    continue
                itens = pf.find(m + "items")
                if itens is None or not any(it.get("h") == "1" for it in itens):
                    continue
                valores = [x.get("v") for x in campos[i].find(m + "sharedItems")]
                vis = sorted({valores[int(it.get("x"))] for it in itens
                              if it.get("x") is not None and it.get("h") != "1"})
                up = [v.upper() for v in vis]
                if sum(v.startswith("RM") for v in up) > len(up) / 2:
                    listas["RM"] = vis
                elif sum("TOMOGRAFIA" in v for v in up) > len(up) / 2:
                    listas["TOMOGRAFIA"] = vis
                elif sum("USG" in v for v in up) > len(up) / 2:
                    listas["USG"] = vis
        return listas


def ler_tabela(wb, aba, ref):
    c1, r1, c2, r2 = range_boundaries(ref)
    linhas = wb[aba].iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2, values_only=True)
    cab = [str(x).strip() if x is not None else "" for x in next(linhas)]
    dados = [list(l) for l in linhas if any(v not in (None, "") for v in l)]
    return cab, dados


def achar_arquivo(pasta, prefixo):
    achados = [f for f in glob.glob(os.path.join(pasta, "*.xlsx"))
               if os.path.basename(f).upper().startswith(prefixo) and not os.path.basename(f).startswith("~$")]
    if not achados:
        raise SystemExit("Não achei o painel '%s' em %s" % (prefixo, pasta))
    return max(achados, key=os.path.getmtime)


def num(v):
    if v is None or v == "":
        return 0
    if isinstance(v, bool):
        return int(v)
    if isinstance(v, (int, float)):
        return v
    if isinstance(v, dt.timedelta):  # Excel guarda número como "duração" (dias)
        return round(v.total_seconds() / 86400, 6)
    if isinstance(v, dt.time):
        return round((v.hour * 3600 + v.minute * 60 + v.second) / 86400, 6)
    try:
        return float(str(v).replace(".", "").replace(",", ".")) if "," in str(v) else float(v)
    except ValueError:
        return 0


def txt(v):
    if v is None:
        return "(vazio)"
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def constante(formula, padrao):
    """Divisor da fórmula do campo calculado, ex. 'QTD/ 192781' -> 192781; '(25737/9)' -> 25737/9."""
    if not formula:
        return padrao
    m = re.search(r"/\s*\(?\s*([\d.]+)\s*(?:/\s*([\d.]+))?\s*\)?\s*\)?\s*$", formula)
    if not m:
        return padrao
    v = float(m.group(1))
    if m.group(2):
        v = v / float(m.group(2))
    return v


# ------------------------------------------------------------- agregação compacta
class Conjunto:
    """Tabela agregada com dicionário de textos: linhas = [idx_dim1, idx_dim2, ..., medida1, ...]."""

    def __init__(self, dims, medidas):
        self.dims, self.medidas = dims, medidas
        self.dic = {d: {} for d in dims}
        self.agg = {}

    def add(self, valores_dims, valores_medidas):
        chave = []
        for d, v in zip(self.dims, valores_dims):
            idx = self.dic[d].setdefault(v, len(self.dic[d]))
            chave.append(idx)
        chave = tuple(chave)
        atual = self.agg.get(chave)
        if atual is None:
            self.agg[chave] = list(valores_medidas)
        else:
            for i, v in enumerate(valores_medidas):
                atual[i] += v

    def json(self):
        def limpo(x):
            return int(x) if isinstance(x, float) and x.is_integer() else (round(x, 4) if isinstance(x, float) else x)
        return {
            "dims": self.dims,
            "medidas": self.medidas,
            "dic": {d: list(m.keys()) for d, m in self.dic.items()},
            "linhas": [list(k) + [limpo(v) for v in vals] for k, vals in self.agg.items()],
        }


def col(cab, *nomes):
    up = [c.upper() for c in cab]
    for n in nomes:
        if n.upper() in up:
            return up.index(n.upper())
    raise SystemExit("Coluna %s não encontrada em %s" % (nomes, cab))


def exportar(pasta_paineis):
    saida = {"gerado_em": dt.datetime.now().strftime("%d/%m/%Y %H:%M"), "paineis": {}, "constantes": {}}
    arquivos = {k: achar_arquivo(pasta_paineis, p) for k, p in PAINEIS.items()}
    saida["arquivos"] = {k: os.path.basename(v) for k, v in arquivos.items()}

    def abrir(k):
        log("Lendo " + os.path.basename(arquivos[k]))
        tabs = tabelas_do_arquivo(arquivos[k])
        wb = openpyxl.load_workbook(arquivos[k], read_only=True, data_only=True)
        return tabs, wb, formulas_calculadas(arquivos[k])

    # AGENDAMENTOS: INPUT A:D (category, Titulo, Mês, Ano)
    tabs, wb, f = abrir("agend")
    aba, ref = next(v for v in tabs.values() if v[0] == "INPUT" and v[1].startswith("A1:D"))
    cab, dados = ler_tabela(wb, aba, ref)
    c = Conjunto(["usuario", "mes", "ano"], ["qtd"])
    iu, iq, im, ia = col(cab, "category"), col(cab, "Titulo"), col(cab, "Mês"), col(cab, "Ano")
    for l in dados:
        c.add([txt(l[iu]), txt(l[im]), txt(l[ia])], [num(l[iq])])
    saida["paineis"]["agend"] = c.json()
    wb.close()

    # ATENDIMENTOS: DADOS TRATADOS
    tabs, wb, f = abrir("atend")
    aba, ref = next(v for v in tabs.values() if v[0] == "DADOS TRATADOS")
    cab, dados = ler_tabela(wb, aba, ref)
    c = Conjunto(["convenio", "tipo", "medico", "unidade", "mes", "ano"], ["qtd"])
    ix = [col(cab, n) for n in ("Convênio", "Tipo", "Médico", "Unidade", "Mês", "Ano")]
    iq = col(cab, "Quantidade")
    for l in dados:
        c.add([txt(l[i]) for i in ix], [num(l[iq])])
    saida["paineis"]["atend"] = c.json()
    saida["constantes"]["atend_pct"] = constante(f.get("% do Geral"), 36066)
    wb.close()

    # CIRURGIAS: DADOS TRATADOS
    tabs, wb, f = abrir("cirurg")
    aba, ref = next(v for v in tabs.values() if v[0] == "DADOS TRATADOS")
    cab, dados = ler_tabela(wb, aba, ref)
    c = Conjunto(["profissional", "unidade", "convenio", "mes", "ano"], ["qtd"])
    ix = [col(cab, n) for n in ("Profissional Solicitante", "Unidade", "Convenio", "Mês", "Ano")]
    iq = col(cab, "QTD")
    for l in dados:
        c.add([txt(l[i]) for i in ix], [num(l[iq])])
    saida["paineis"]["cirurg"] = c.json()
    saida["constantes"]["cirurg_pct"] = constante(f.get("Total"), 1899)
    wb.close()

    # EXAMES: DADOS TRATADOS
    tabs, wb, f = abrir("exames")
    aba, ref = next(v for v in tabs.values() if v[0] == "DADOS TRATADOS")
    cab, dados = ler_tabela(wb, aba, ref)
    c = Conjunto(["exame", "profissional", "mes", "unidade", "convenio", "tipo", "ano"], ["qtd"])
    ix = [col(cab, n) for n in ("Tipo de Exame", "Profissional Solicitante", "Mês", "Unidade", "Convenio", "Tipo", "Ano")]
    iq = col(cab, "QTD")
    for l in dados:
        c.add([txt(l[i]) for i in ix], [num(l[iq])])
    saida["paineis"]["exames"] = c.json()
    saida["constantes"]["exames_pct"] = constante(f.get("Porcent"), 192781)
    saida["listas_exames"] = listas_manuais_exames(arquivos["exames"])
    wb.close()

    # COMPARATIVO: TRATADO
    tabs, wb, f = abrir("comp")
    aba, ref = next(v for v in tabs.values() if v[0] == "TRATADO")
    cab, dados = ler_tabela(wb, aba, ref)
    c = Conjunto(["profissional", "mes", "ano"], ["consultas", "exames", "cirurgias"])
    ix = [col(cab, n) for n in ("Profissional", "Mês", "Ano")]
    iv = [col(cab, n) for n in ("Consultas", "Exames", "Cirurgias")]
    for l in dados:
        c.add([txt(l[i]) for i in ix], [num(l[i]) for i in iv])
    saida["paineis"]["comp"] = c.json()
    saida["constantes"]["comp_pct_consultas"] = constante(f.get("% de Consultas"), 25737 / 9)
    saida["constantes"]["comp_pct_exames"] = constante(f.get("% de Exames"), 19636 / 9)
    wb.close()

    # LIGAÇÕES 3CX: Tabela1 (ANO, Mês, Recebidas, Atendidas) e Tabela2 (NOME, ATENDIMENTOS, TTA, TMA, MÊS, ANO)
    tabs, wb, f = abrir("cx")
    aba, ref = tabs["Tabela1"]
    cab, dados = ler_tabela(wb, aba, ref)
    c = Conjunto(["ano", "mes"], ["recebidas", "atendidas"])
    ia, im, ir, iat = col(cab, "ANO"), col(cab, "Mês"), col(cab, "Recebidas"), col(cab, "Atendidas")
    for l in dados:
        c.add([txt(l[ia]), txt(l[im])], [num(l[ir]), num(l[iat])])
    saida["paineis"]["cx_mes"] = c.json()
    aba, ref = tabs["Tabela2"]
    cab, dados = ler_tabela(wb, aba, ref)
    c = Conjunto(["nome", "mes", "ano"], ["atendimentos", "tta", "tma"])
    ix = [col(cab, n) for n in ("NOME", "MÊS", "ANO")]
    iv = [col(cab, n) for n in ("ATENDIMENTOS", "TTA", "TMA")]
    for l in dados:
        c.add([txt(l[i]) for i in ix], [num(l[i]) for i in iv])
    saida["paineis"]["cx_agente"] = c.json()
    wb.close()
    return saida


# ---------------------------------------------------------------- criptografia
def pbkdf2(senha, sal):
    return hashlib.pbkdf2_hmac("sha256", senha.encode("utf-8"), sal, ITERACOES, 64)


def selar(chave64, dados):
    """AES-256-CBC (primeiros 32 bytes da chave) + HMAC-SHA256 (últimos 32) sobre iv||ct."""
    iv = secrets.token_bytes(16)
    ct = aes_cbc_encrypt(chave64[:32], iv, dados)
    mac = hmac.new(chave64[32:], iv + ct, hashlib.sha256).digest()
    return {"iv": base64.b64encode(iv).decode(), "ct": base64.b64encode(ct).decode(),
            "mac": base64.b64encode(mac).decode()}


def criptografar(payload, usuarios):
    bruto = gzip.compress(json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode("utf-8"), 9)
    chave_dados = secrets.token_bytes(64)
    acessos = {}
    for login, senha in usuarios.items():
        sal = secrets.token_bytes(16)
        info = selar(pbkdf2(senha, sal), chave_dados)
        info["sal"] = base64.b64encode(sal).decode()
        acessos[hashlib.sha256(("solb-bi:" + login.strip().lower()).encode()).hexdigest()] = info
    return {"v": 1, "iter": ITERACOES, "acessos": acessos, "dados": selar(chave_dados, bruto)}


# ------------------------------------------------------------------ publicação
def publicar(repo):
    def git(*a):
        r = subprocess.run(["git", "-C", repo] + list(a), capture_output=True, text=True)
        if r.returncode:
            raise SystemExit("git %s falhou: %s" % (" ".join(a), r.stderr.strip()))
        return r.stdout
    git("pull", "--rebase", "--autostash")
    git("add", "dados.enc")
    if not git("status", "--porcelain", "dados.enc").strip():
        log("Nada mudou no dados.enc; nada a publicar.")
        return
    git("commit", "-m", "Atualiza dados do BI " + dt.datetime.now().strftime("%Y-%m-%d %H:%M"))
    git("push")
    log("Publicado no GitHub.")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--config", default=os.path.join(AQUI, "config.ini"))
    ap.add_argument("--paineis", help="pasta dos painéis atualizados")
    ap.add_argument("--repo", help="pasta do repositório do site")
    ap.add_argument("--json", help="também salva o JSON aberto (só para conferência local)")
    ap.add_argument("--sem-publicar", action="store_true")
    ap.add_argument("--forcar", action="store_true", help="regrava mesmo sem mudança (use depois de trocar usuários/senhas)")
    a = ap.parse_args()

    cfg = configparser.ConfigParser()
    cfg.read(a.config, encoding="utf-8")
    bi = cfg["bi"] if cfg.has_section("bi") else {}
    pasta = a.paineis or bi.get("pasta_paineis") or os.path.join(AQUI, "atualizados")
    repo = a.repo or bi.get("pasta_repositorio")
    usuarios = {}
    for linha in (bi.get("usuarios") or "").splitlines():
        if ":" in linha:
            u, s = linha.strip().split(":", 1)
            if not s.strip():
                log("Usuário '%s' sem senha no config.ini; ficou de fora." % u.strip())
                continue
            usuarios[u.strip()] = s.strip()
    if not usuarios:
        raise SystemExit("Cadastre pelo menos um usuário em [bi] usuarios = login:senha no config.ini")

    payload = exportar(pasta)
    # Só regrava/publica se os números (ou os usuários) mudaram; a tarefa roda todo dia.
    marca = hashlib.sha256((json.dumps({k: v for k, v in payload.items() if k != "gerado_em"}, sort_keys=True,
                                        ensure_ascii=False) + json.dumps(sorted(usuarios.items()))).encode()).hexdigest()
    arq_marca = os.path.join(os.path.dirname(os.path.abspath(a.config)), "dados", "saida", "bi-ultima-publicacao.txt")
    try:
        anterior = open(arq_marca, encoding="utf-8").read().strip()
    except OSError:
        anterior = ""
    if marca == anterior and not a.forcar and not a.json:
        log("Dados do BI iguais aos já publicados; nada a fazer.")
        return
    if a.json:
        with open(a.json, "w", encoding="utf-8") as fh:
            json.dump(payload, fh, ensure_ascii=False)
    log("Criptografando para %d usuário(s)..." % len(usuarios))
    pacote = criptografar(payload, usuarios)
    destino = os.path.join(repo, "dados.enc") if repo else os.path.join(AQUI, "dados.enc")
    with open(destino, "w", encoding="utf-8") as fh:
        json.dump(pacote, fh, separators=(",", ":"))
    log("Gravado %s (%.0f KB)" % (destino, os.path.getsize(destino) / 1024))
    if repo and not a.sem_publicar:
        publicar(repo)
        os.makedirs(os.path.dirname(arq_marca), exist_ok=True)
        with open(arq_marca, "w", encoding="utf-8") as fh:
            fh.write(marca)


if __name__ == "__main__":
    main()
