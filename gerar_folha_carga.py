"""
Gera a folha de carga (Produto | Quantidade) a partir do PDF
"Relatório de produtos - Pré-Venda" do sistema.

Uso:
    python gerar_folha_carga.py MAPA_A_2026_11_10.pdf
    python gerar_folha_carga.py MAPA_A_2026_11_10.pdf --ordem sistema      (ordem do PDF)
    python gerar_folha_carga.py MAPA_A_2026_11_10.pdf --ordem alfabetica
    python gerar_folha_carga.py MAPA_A_2026_11_10.pdf --ordem volume       (maior volume primeiro)

Por padrão a folha sai separada e ordenada como o MAPA_ATUAL (usa o mapa_ordem.csv).
Itens que não estão no mapa ou no cadastro ganham uma linha no fim da seção certa.
    python gerar_folha_carga.py MAPA_A_2026_11_10.pdf --cadastro relatorio_Lista_de_produtos_2026-11-10.xlsx

Precisa de: pip install pdfplumber openpyxl

Apelidos (opcional): crie um arquivo apelidos.csv ao lado do script, com duas
colunas (sem acento no cabeçalho):
    base,nome_curto
    CERV ANTARTICA PILSEN 350ML,Antarctica Pilsen 350ML
A coluna "base" é o nome do cadastro SEM a embalagem (FD 12X1, CX 24X1, UN...).
"""

import argparse
import contextlib
import csv
import datetime
import glob
import math
import os
import re
import socket
import sys
import time
import unicodedata

import pdfplumber
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break

RANK_TIPO = {"FD": 0, "CX": 1, "UN": 2}
SIGLAS_MAIUSCULAS = {"RET", "NS", "PET", "KS", "LT", "ICE", "H2O"}

RE_EMBALAGEM = re.compile(
    r"\s+(FD|CX|UN)\.?(?:\s*(\d+)\s*[Xx]\s*(\d+))?\s*$", re.IGNORECASE
)


# --------------------------------------------------------------------------
def normaliza(s):
    return re.sub(r"\s+", " ", str(s).strip())


def separa_nome(nome):
    """'SPRITE 350ML FD 12X1' -> ('SPRITE 350ML', 'FD', 12)"""
    nome = normaliza(nome)
    m = RE_EMBALAGEM.search(nome)
    if not m:
        return nome, None, None
    arranjo = int(m.group(2)) if m.group(2) else None
    return nome[: m.start()].strip(), m.group(1).upper(), arranjo


def chave(base):
    """Chave de agrupamento: maiúsculas, sem pontos, espaços únicos."""
    return normaliza(base.upper().replace(".", " "))


def nome_bonito(base):
    palavras = []
    for w in base.split():
        if any(c.isdigit() for c in w) or w.upper().strip(".") in SIGLAS_MAIUSCULAS:
            palavras.append(w.upper())
        else:
            palavras.append(w.capitalize())
    return " ".join(palavras)


# --------------------------------------------------------------------------
def _como_texto(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def le_nomes_cadastro(caminho):
    """Lê a planilha do cadastro do sistema como ela está: {referência: nome}, na ordem dela."""
    wb = load_workbook(caminho, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        linhas = ws.iter_rows(values_only=True)
        try:
            cab = [_como_texto(c).lower() for c in next(linhas)]
        except StopIteration:
            raise RuntimeError("O cadastro está vazio.")
        if "referencia" not in cab or "nome" not in cab:
            raise RuntimeError("O cadastro não tem as colunas 'referencia' e 'nome'.")
        i_ref, i_nome = cab.index("referencia"), cab.index("nome")
        nomes = {}
        for lin in linhas:
            if lin is None or len(lin) <= max(i_ref, i_nome):
                continue
            ref, nome = _como_texto(lin[i_ref]), _como_texto(lin[i_nome])
            if ref and nome:
                nomes[ref] = nome
    finally:
        wb.close()
    return nomes


def aplica_ajustes(nomes, ajustes):
    """Junta o cadastro do sistema com os ajustes feitos na aba Produtos:
    nome preenchido = produto novo ou nome trocado; nome vazio = produto excluído."""
    nomes = dict(nomes)
    for ref, nome in (ajustes or {}).items():
        if nome:
            nomes[ref] = nome
        else:
            nomes.pop(ref, None)
    return nomes


def monta_cadastro(nomes):
    """{referência: nome} -> (por_ref, variantes), como o resto do programa usa."""
    por_ref = {}
    variantes = {}
    for ref, nome in nomes.items():
        base, tipo, arr = separa_nome(nome)
        por_ref[ref] = (base, tipo, arr)
        if tipo and arr:
            variantes.setdefault((chave(base), tipo), set()).add(arr)
    return por_ref, variantes


def le_cadastro(caminho, ajustes=None):
    return monta_cadastro(aplica_ajustes(le_nomes_cadastro(caminho), ajustes))


# --------------------------------------------------------------------------
# Ajustes do cadastro (aba Produtos): cadastro_ajustes.csv ao lado do programa, com as
# colunas referencia,nome. Vale por cima da planilha do sistema, então não se perde
# quando o cadastro é exportado de novo. Nome vazio = produto excluído.
NOME_AJUSTES = "cadastro_ajustes.csv"


def caminho_ajustes_cadastro():
    return os.path.join(pasta_dados(), NOME_AJUSTES)


def le_ajustes_cadastro(caminho=None):
    """{referência: nome ('' = excluído)}. Sem arquivo = sem ajustes."""
    caminho = caminho or caminho_ajustes_cadastro()
    if not os.path.exists(caminho):
        return {}
    ajustes = {}
    with open(caminho, encoding="utf-8-sig", newline="") as f:
        leitor = csv.DictReader(f, delimiter=_separador_csv(f))
        cab = [c.strip().lower() for c in (leitor.fieldnames or [])]
        if not {"referencia", "nome"} <= set(cab):
            raise RuntimeError(f"O {os.path.basename(caminho)} precisa das colunas: referencia, nome.")
        for r in leitor:
            r = {(k or "").strip().lower(): (v or "").strip() for k, v in r.items()}
            if r.get("referencia"):
                ajustes[r["referencia"]] = " ".join(r.get("nome", "").split())
    return ajustes


def salva_ajustes_cadastro(ajustes, caminho=None):
    """Grava os ajustes (PermissionError se o arquivo estiver aberto no Excel)."""
    caminho = caminho or caminho_ajustes_cadastro()
    temp = caminho + ".tmp"
    with open(temp, "w", encoding="utf-8-sig", newline="") as f:
        escritor = csv.writer(f, lineterminator="\n")
        escritor.writerow(["referencia", "nome"])
        for ref, nome in ajustes.items():
            escritor.writerow([ref.strip(), nome])
    try:
        os.replace(temp, caminho)
    except OSError:
        os.remove(temp)
        raise


def altera_ajustes_cadastro(mudancas, caminho=None):
    """Aplica só as mudanças pedidas ({referência: nome, '' = excluir, None = desfazer})
    em cima do arquivo como ele está agora (assim não apaga o que outra pessoa mudou
    ao mesmo tempo) e devolve os ajustes completos."""
    caminho = caminho or caminho_ajustes_cadastro()
    with trava(caminho):
        ajustes = le_ajustes_cadastro(caminho)
        for ref, nome in mudancas.items():
            if nome is None:
                ajustes.pop(ref, None)
            else:
                ajustes[ref] = nome
        salva_ajustes_cadastro(ajustes, caminho)
    return ajustes


def situacao_produto(ref, nomes_sistema, ajustes):
    """'Sistema', 'Alterado', 'Novo' ou 'Excluído'."""
    if ref not in ajustes:
        return "Sistema"
    if not ajustes[ref]:
        return "Excluído"
    return "Alterado" if ref in nomes_sistema else "Novo"


def texto_embalagem(nome):
    """Como o programa lê a embalagem do nome: 'FD 12', 'CX 24', 'UN' ou '' (não reconheceu)."""
    _base, tipo, arr = separa_nome(nome)
    if not tipo:
        return ""
    return f"{tipo} {arr}" if arr else tipo


# --------------------------------------------------------------------------
def le_apelidos(caminho):
    apelidos = {}
    if caminho and os.path.exists(caminho):
        with open(caminho, encoding="utf-8-sig", newline="") as f:
            for linha in csv.DictReader(f):
                if linha.get("base") and linha.get("nome_curto"):
                    apelidos[chave(linha["base"])] = linha["nome_curto"].strip()
    return apelidos


# --------------------------------------------------------------------------
def num(txt):
    """Número no formato brasileiro: 1.234,50 -> 1234.5 (usado no total do rodapé)."""
    return float(txt.replace(".", "").replace(",", "."))


def le_pdf(caminho):
    linhas = []
    with pdfplumber.open(caminho) as pdf:
        for pagina in pdf.pages:
            linhas += (pagina.extract_text() or "").splitlines()

    padrao_ref = re.compile(r"^\d\w*$")
    padrao_linha = re.compile(
        r"^(?P<nome>.+?)\s+(?P<qtd>\d[\d.]*)\s+(?P<vm>[\d.]*,\d\d)\s+(?P<vt>[\d.]*,\d\d)$"
    )

    itens, ref, total, data, grupo = [], None, None, None, ""
    espera_total = False
    for l in linhas:
        l = l.strip()
        if espera_total:
            m = re.match(r"([\d.]*,\d+)", l)
            if m:
                total = num(m.group(1))
                espera_total = False
                continue
        m = re.match(r"Quantidade total:\s*([\d.]*,\d+)?", l)
        if m:
            if m.group(1):
                total = num(m.group(1))
            else:
                espera_total = True
            continue
        m = re.match(r"Intervalo:\s*(\d{2})/(\d{2})/(\d{4})", l)
        if m:
            data = f"{m.group(1)}/{m.group(2)}/{m.group(3)}"
        m = re.match(r"Grupo do Pedido:\s*(.+)$", l)
        if m:
            grupo = m.group(1).strip()
        if l.startswith(("Ano/m", "Produto ", "Gerado")):
            continue
        if padrao_ref.match(l) and len(l) >= 6:
            ref = l
            continue
        m = padrao_linha.match(l)
        if m and ref:
            qtd = float(m.group("qtd"))
            itens.append(
                {"ref": ref, "nome": normaliza(m.group("nome")), "qtd": qtd}
            )
            ref = None
    return itens, total, data, grupo


# --------------------------------------------------------------------------
RE_VOLUME = re.compile(r"(?<![\w.,])(\d+(?:[.,]\d+)?)\s*(ML|L)\b", re.IGNORECASE)


def volume_ml(base):
    """Volume do produto em ml, lido do nome ('2L' -> 2000, '1,5L' -> 1500, '350ML' -> 350)."""
    m = RE_VOLUME.search(base)
    if not m:
        return None
    v = float(m.group(1).replace(",", "."))
    return v * 1000 if m.group(2).upper() == "L" else v


# Seções do MAPA_ATUAL, na ordem em que aparecem na folha (código, título impresso).
SECOES = [
    ("600ML", "600ML"),
    ("LATAS", "LATAS"),
    ("200ML", "200ML"),
    ("AGUAS", "ÁGUAS"),
    ("ENERGETICOS", "ENERGÉTICOS"),
    ("SUCOS", "SUCOS"),
    ("2L", "2L / 2,25L"),
    ("RETORNAVEIS", "RETORNÁVEIS"),
    ("CERVEJAS", "CERVEJAS"),
    ("CERVEJAS RET", "CERVEJAS RETORNÁVEIS"),
    ("DESTILADOS", "DESTILADOS"),
    ("ICES", "ICES"),
    ("LIMPEZA", "LIMPEZA"),
    ("OUTROS", "OUTROS"),
]
ORDEM_SECOES = [c for c, _ in SECOES]
TITULO_SECAO = dict(SECOES)


def secao_da_base(nome, vol=None):
    """Em qual seção do mapa um produto entra, pelo nome (usado para produtos
    que não estão no mapa ou nem no cadastro)."""
    t = _sem_acento(nome).upper()
    if vol is None:
        vol = volume_ml(nome)
    ret = bool(re.search(r"\bRET\b|\bKS\b|\bNS\b", t.replace(".", " ")))
    if "SANITARIA" in t:
        return "LIMPEZA"
    if re.search(r"AGUA DE COCO|KERO ?COCO", t):
        return "SUCOS"
    if t.startswith("AGUA") or t.startswith("H2O"):
        return "AGUAS"
    if re.search(r"MONSTER|ENERGETICO|RED BULL", t):
        return "ENERGETICOS"
    if re.search(r"GATORADE|POWERADE|DEL VALLE|KAPO|TODDYNHO|TAMPICO|NATIVO|GUARAVITON|GROSELHA|ICE TEA|SUCO", t):
        return "SUCOS"
    if re.search(r"^(51 )?ICE\b", t):
        return "ICES"
    if re.search(r"^CERV|SPATEN|ESTRELLA|THEREZOPOLIS|HEINEKEN|BUDWEISER|STELLA|CORONA|AMSTEL|SKOL|BRAHMA|CHOPP", t):
        return "CERVEJAS RET" if ret or (vol is not None and vol in (300, 600, 1000)) else "CERVEJAS"
    if re.search(r"CACHACA|VODKA|CONHAQUE|COQUETEL|COROTE|RECORD|VINHO|CAPANGA|CYNAR|CAMPARI|JURUBEBA|CATUABA|AGUARDENTE|APERITIVO|WHISKY|GIN\b|PARATUDO|YPIOCA|PAIZANO",
                 t):
        return "DESTILADOS"
    if re.search(r"CAIXA PLASTICA|GARRAFA DE VIDRO", t):
        return "OUTROS"
    if ret:
        return "RETORNAVEIS"
    if vol is None:
        return "OUTROS"
    if vol >= 1500:
        return "2L"
    if vol >= 500:
        return "600ML"
    if vol >= 250:
        return "LATAS"
    return "200ML"


# --------------------------------------------------------------------------
def monta_linhas(itens, por_ref, variantes, apelidos, ordem, ordem_mapa=None):
    """Devolve (linhas, nao_cadastrados, sem_tipo, fora_do_mapa).
    linhas = [(nome, texto, [quantidades numéricas], volume_ml, chave_do_produto)]."""
    grupos = {}
    avisos_nao_cadastrados = []
    for it in itens:
        if it["ref"] in por_ref:
            base, tipo, arr = por_ref[it["ref"]]
        else:
            base, tipo, arr = separa_nome(it["nome"])
            avisos_nao_cadastrados.append(it["nome"])
        k = chave(base)
        g = grupos.setdefault(k, {"base": base, "itens": []})
        g["itens"].append({"tipo": tipo, "arr": arr, "qtd": it["qtd"]})

    linhas = []
    sem_tipo = []
    for k, g in grupos.items():
        partes = []
        for i in g["itens"]:
            tipo, arr = i["tipo"], i["arr"]
            if tipo is None:
                rotulo = "?"
                sem_tipo.append(g["base"])
                plain = True
            elif tipo == "UN":
                rotulo, plain = "UN", True
            elif tipo == "FD":
                # FD na folha = fardo de 12 (nos produtos de 1L ou mais, fardo de 6).
                # Fardo com outra quantidade sai como (C/6), (C/18)...
                # Ex.: Sprite Zero 350ML só tem FD 6X1 -> sai (C/6), nunca (FD).
                vol = volume_ml(g["base"])
                padrao = 6 if vol is not None and vol >= 1000 else 12
                if arr is None:
                    rotulo, plain = "FD", True
                else:
                    plain = arr == padrao
                    rotulo = "FD" if plain else f"C/{arr}"
            else:
                vs = variantes.get((k, tipo), set())
                if len(vs) <= 1 or arr is None:
                    rotulo, plain = tipo, True
                else:
                    padrao = 12 if 12 in vs else max(vs)
                    plain = arr == padrao
                    rotulo = tipo if plain else f"C/{arr}"
            q = int(i["qtd"]) if float(i["qtd"]).is_integer() else i["qtd"]
            partes.append(
                (RANK_TIPO.get(tipo, 9), 0 if plain else 1, arr or 0, q, f"{q}({rotulo})")
            )
        partes.sort()
        nome = apelidos.get(k) or nome_bonito(g["base"])
        linhas.append(
            (
                nome,
                "; ".join(p[4] for p in partes),
                [p[3] for p in partes],
                volume_ml(g["base"]),
                k,
            )
        )

    # "sistema": mantém a ordem em que os produtos aparecem no PDF.
    if ordem == "volume":
        # Maior volume primeiro; produtos sem volume no nome vão para o fim.
        # Empate: ordem alfabética.
        linhas.sort(key=lambda x: (x[3] is None, -(x[3] or 0), x[0].upper()))
    elif ordem == "alfabetica":
        linhas.sort(key=lambda x: x[0].upper())
    fora_do_mapa = []
    if ordem == "mapa":
        om = ordem_mapa or {}
        # Itens fora do mapa entram no fim da seção deles (posição .5 depois do último).
        fim_secao = {}
        for pos, sec in om.values():
            fim_secao[sec] = max(fim_secao.get(sec, pos), pos)
        maior = max([p for p, _ in om.values()] or [0])
        novas = []
        for x in linhas:
            if x[4] in om:
                pos, sec = om[x[4]]
                novo = False
            else:
                sec = secao_da_base(grupos[x[4]]["base"], x[3])
                if sec in fim_secao:
                    pos = fim_secao[sec] + 0.5
                else:
                    pos = maior + 1 + ORDEM_SECOES.index(sec if sec in ORDEM_SECOES else "OUTROS")
                novo = True
                fora_do_mapa.append(x[0])
            novas.append((x + (sec, novo), pos))
        # Ordena primeiro pela seção e depois pela posição no mapa: assim cada seção sai
        # num bloco só. (Só pela posição, um item novo no fim de uma seção — ex.: LATAS
        # termina em 32.502, +0.5 = 33.002 — passava do primeiro item da seção seguinte
        # e a folha ganhava um segundo título LATAS.)
        idx_secao = {s: i for i, s in enumerate(ORDEM_SECOES)}
        novas.sort(
            key=lambda t: (
                idx_secao.get(t[0][5], len(ORDEM_SECOES)),
                t[1],
                -(t[0][3] or 0),
                t[0][0].upper(),
            )
        )
        linhas = [t[0] for t in novas]
    return linhas, avisos_nao_cadastrados, sem_tipo, fora_do_mapa


# --------------------------------------------------------------------------
# Vasilhames: a garrafa retornável que vai cheia no caminhão volta vazia.
# A folha mostra, no fim (abaixo do TOTAL), quanto de cada vasilhame deve voltar.
# Quais produtos voltam em qual casco fica no vasilhames.csv (editável no Excel):
#     produto,vasilhame,garrafas_por_casco
#     COCA COLA KS 290ML RET,KS,24
# - produto: o nome do cadastro SEM a embalagem (como no mapa_ordem.csv);
# - vasilhame: o nome da linha na folha; produtos com o mesmo nome somam juntos;
#   vazio = o produto não tem vasilhame (e não gera o aviso de retornável esquecido);
# - garrafas_por_casco: o programa soma as garrafas e divide por este número.
# A ordem das linhas na folha é a ordem em que cada vasilhame aparece no arquivo.
RE_PARECE_RETORNAVEL = re.compile(r"\b(RET|KS|LITRINHO)\b")


def _chave_vasilhame(base):
    return _sem_acento(chave(base))


COLUNAS_VASILHAMES = ["produto", "vasilhame", "garrafas_por_casco"]


def le_linhas_vasilhames(caminho):
    """Lê o vasilhames.csv como está, linha por linha (para a tela de vasilhames).
    Devolve uma lista de dicts com produto, vasilhame e garrafas_por_casco (texto)."""
    nome_arq = os.path.basename(caminho)
    with open(caminho, encoding="utf-8-sig", newline="") as f:
        leitor = csv.DictReader(f, delimiter=_separador_csv(f))
        cab = [c.strip().lower() for c in (leitor.fieldnames or [])]
        if not set(COLUNAS_VASILHAMES) <= set(cab):
            raise RuntimeError(
                f"O {nome_arq} precisa das colunas: produto, vasilhame, garrafas_por_casco."
            )
        linhas = []
        for r in leitor:
            r = {(k or "").strip().lower(): (v or "").strip() for k, v in r.items()}
            linhas.append({c: r.get(c, "") for c in COLUNAS_VASILHAMES})
    return linhas


def regras_de_linhas(linhas, nome_arq="vasilhames.csv"):
    """Monta as regras (veja le_vasilhames) a partir das linhas do arquivo.
    Levanta RuntimeError com a linha do problema se algo estiver errado."""
    regras = {"produtos": {}, "casco": {}, "ordem": []}
    for n_linha, r in enumerate(linhas, start=2):
        produto, vasilhame = r["produto"].strip(), r["vasilhame"].strip()
        casco = str(r["garrafas_por_casco"]).strip()
        if not produto:
            continue
        k = _chave_vasilhame(produto)
        if not vasilhame:
            regras["produtos"][k] = None
            continue
        try:
            casco = int(float(casco.replace(",", ".")))
            if casco <= 0:
                raise ValueError
        except ValueError:
            raise RuntimeError(
                f"{nome_arq}, linha {n_linha} ({produto}): 'garrafas_por_casco' precisa ser "
                f"um número maior que zero (está '{casco}')."
            )
        if vasilhame in regras["casco"] and regras["casco"][vasilhame] != casco:
            raise RuntimeError(
                f"{nome_arq}, linha {n_linha} ({produto}): o vasilhame '{vasilhame}' está com "
                f"{casco} garrafas por casco, mas numa linha anterior está com "
                f"{regras['casco'][vasilhame]}. Use o mesmo número em todas as linhas dele."
            )
        if vasilhame not in regras["casco"]:
            regras["casco"][vasilhame] = casco
            regras["ordem"].append(vasilhame)
        regras["produtos"][k] = vasilhame
    return regras


def le_vasilhames(caminho):
    """Lê o vasilhames.csv. Devolve um dict:
    produtos = {chave do produto: nome do vasilhame, ou None se não tem vasilhame};
    casco = {nome do vasilhame: garrafas por casco}; ordem = nomes na ordem do arquivo.
    Levanta RuntimeError com a linha do problema se o arquivo estiver errado."""
    if not caminho:
        return {"produtos": {}, "casco": {}, "ordem": []}
    return regras_de_linhas(le_linhas_vasilhames(caminho), os.path.basename(caminho))


def salva_vasilhames(caminho, linhas, marca_lida=False):
    """Confere e grava o vasilhames.csv (separado por vírgula). Não grava nada se houver
    erro (RuntimeError) ou produto repetido. PermissionError se o arquivo estiver aberto."""
    linhas = [
        {c: str(r.get(c, "") or "").strip() for c in COLUNAS_VASILHAMES}
        for r in linhas
        if str(r.get("produto", "") or "").strip()
    ]
    vistos = {}
    for n_linha, r in enumerate(linhas, start=2):
        k = _chave_vasilhame(r["produto"])
        if k in vistos:
            raise RuntimeError(
                f"O produto '{r['produto']}' aparece duas vezes (linhas {vistos[k]} e {n_linha})."
            )
        vistos[k] = n_linha
        if not r["vasilhame"]:
            r["garrafas_por_casco"] = ""
    regras_de_linhas(linhas, os.path.basename(caminho))
    with trava(caminho):
        # marca_lida = data do arquivo quando a lista foi lida (False = não conferir).
        if marca_lida is not False and marca_arquivo(caminho) != marca_lida:
            raise ArquivoMudou(
                "Outra pessoa mudou a lista de vasilhames enquanto ela estava aberta aqui. "
                "A lista foi atualizada: confira e faça a sua mudança de novo."
            )
        temp = caminho + ".tmp"
        with open(temp, "w", encoding="utf-8", newline="") as f:
            escritor = csv.DictWriter(f, fieldnames=COLUNAS_VASILHAMES, lineterminator="\n")
            escritor.writeheader()
            escritor.writerows(linhas)
        try:
            os.replace(temp, caminho)
        except OSError:
            os.remove(temp)
            raise


def insere_linha_vasilhame(linhas, nova):
    """Põe a linha nova logo depois da última linha do mesmo vasilhame (assim a ordem dos
    vasilhames na folha não muda); vasilhame novo ou produto sem vasilhame vai no fim."""
    linhas = list(linhas)
    pos = len(linhas)
    if nova["vasilhame"]:
        iguais = [i for i, r in enumerate(linhas) if r["vasilhame"] == nova["vasilhame"]]
        if iguais:
            pos = iguais[-1] + 1
    linhas.insert(pos, nova)
    return linhas


def caminho_vasilhames_editavel():
    """Onde a tela de vasilhames salva: ao lado do programa (vale no lugar do que vai
    dentro do .exe)."""
    return os.path.join(pasta_dados(), "vasilhames.csv")


def _separador_csv(f):
    """Vírgula ou ponto e vírgula (o Excel em português salva CSV com ';')."""
    inicio = f.readline()
    f.seek(0)
    return ";" if inicio.count(";") > inicio.count(",") else ","


def acha_vasilhames_csv():
    """vasilhames.csv: primeiro ao lado do programa (editável), depois o que vai dentro do .exe."""
    cands = [os.path.join(pasta_dados(), "vasilhames.csv")]
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        cands.append(os.path.join(sys._MEIPASS, "vasilhames.csv"))
    cands.append(os.path.join(os.getcwd(), "vasilhames.csv"))
    for c in cands:
        if os.path.exists(c):
            return c
    return None


def tipo_vasilhame(base, regras):
    """Nome do vasilhame do produto ('KS', 'Refri 2L'...), ou None se não tem vasilhame."""
    return regras["produtos"].get(_chave_vasilhame(base))


def _base_do_item(it, por_ref):
    if it["ref"] in por_ref:
        return por_ref[it["ref"]]
    return separa_nome(it["nome"])


def conta_vasilhames(itens, por_ref, regras):
    """Soma os vasilhames do PDF. Devolve uma lista (na ordem do vasilhames.csv, só os
    que aparecem na carga) de dicts:
    nome = 'KS', 'Refri 2L'...; por_tipo = {'CX': cascos cheios, 'UN': garrafas soltas};
    garrafas = total de garrafas; chaves = produtos daquele vasilhame;
    sem_tamanho = produtos cuja embalagem não diz quantas garrafas tem."""
    contas = {}
    for it in itens:
        base, tipo, arr = _base_do_item(it, por_ref)
        nome = tipo_vasilhame(base, regras)
        if not nome:
            continue
        v = contas.setdefault(
            nome, {"nome": nome, "por_tipo": {}, "garrafas": 0, "chaves": set(), "sem_tamanho": []}
        )
        v["chaves"].add(chave(base))
        q = it["qtd"]
        if tipo == "UN":
            v["garrafas"] += q
        elif tipo in ("CX", "FD") and arr:
            v["garrafas"] += q * arr
        else:
            v["sem_tamanho"].append(nome_bonito(base))
    inteiro = lambda x: int(x) if float(x).is_integer() else x
    saida = []
    for nome in regras["ordem"]:
        if nome in contas:
            v = contas[nome]
            v["garrafas"] = inteiro(v["garrafas"])
            # Ex.: Refri 2L: 7 FD 6X1 = 42 garrafas = 3 cascos de 12 + 6 garrafas soltas.
            cascos, soltas = divmod(v["garrafas"], regras["casco"][nome])
            v["por_tipo"] = {t: inteiro(q) for t, q in (("CX", cascos), ("UN", soltas)) if q}
            v["sem_tamanho"] = sorted(set(v["sem_tamanho"]))
            saida.append(v)
    return saida


def retornaveis_sem_vasilhame(itens, por_ref, regras):
    """Produtos da carga com cara de retornável (RET, KS ou LITRINHO no nome) que não
    estão no vasilhames.csv: o casco deles não entra na conta, então a tela avisa."""
    faltando = set()
    for it in itens:
        base = _base_do_item(it, por_ref)[0]
        k = _chave_vasilhame(base)
        if RE_PARECE_RETORNAVEL.search(k) and k not in regras["produtos"]:
            faltando.add(nome_bonito(base))
    return sorted(faltando)


def texto_vasilhame(v):
    """(coluna Produto, coluna Quantidade) da linha de um vasilhame."""
    partes = [f"{v['por_tipo'][t]} {t}" for t in ("CX", "FD", "UN") if v["por_tipo"].get(t)]
    return f"Vasilhame {v['nome']} que volta ({v['garrafas']} garrafas)", " + ".join(partes) or "0"


# --------------------------------------------------------------------------
# Tamanho da letra da folha (em pontos, como no Excel) e a menor altura de linha em que
# ela cabe sem cortar.
TAMANHO_FONTE = 10
ALTURA_MIN_LINHA = 14.0

# Quadradinho de cada linha, para quem carrega ir marcando o que já subiu no caminhão.
CAIXINHA = "☐"
LARGURA_CAIXINHA = 5
# Soma máxima das larguras A+B+C que cabe no A4 em pé com margens de 0,5".
LARGURA_MAX_FOLHA = 94


def escreve_xlsx(linhas, saida, data, grupo, total_pdf, titulo=None, vasilhames=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "Carga"

    # Monta a folha: títulos de seção (quando há) + itens.
    com_secao = any(len(l) > 5 for l in linhas)
    folha = []
    sec_atual = None
    for l in linhas:
        if com_secao and l[5] != sec_atual:
            sec_atual = l[5]
            folha.append(("secao", TITULO_SECAO.get(sec_atual, sec_atual)))
        folha.append(("item", l))

    # Vasilhames: ficam num bloco próprio no fim da folha, depois do TOTAL
    # (título VASILHAMES QUE DEVEM VOLTAR + uma linha por vasilhame). Não entram no TOTAL.
    vas = [texto_vasilhame(v) for v in vasilhames or []]

    n = len(folha)
    linha_total = n + 2
    linha_titulo_vas = linha_total + 1 if vas else None
    linha_fim = linha_total + (1 + len(vas) if vas else 0)
    # Linhas que imprimem, fora o cabeçalho (que se repete em cada página).
    por_pagina = math.ceil((linha_fim - 1) / 2)
    # Fonte fixa em 10. A altura das linhas acompanha a quantidade de itens para caber em
    # uma folha frente e verso, mas nunca fica menor que ALTURA_MIN_LINHA (senão a letra
    # corta). Se nem assim couber, a folha passa de 2 páginas e a tela avisa.
    altura_ideal = 730.0 / (por_pagina + 1)
    altura = max(ALTURA_MIN_LINHA, min(20.0, altura_ideal))
    fonte = TAMANHO_FONTE
    aviso_fonte = altura_ideal < ALTURA_MIN_LINHA

    borda = Side(style="thin", color="000000")
    caixa = Border(left=borda, right=borda, top=borda, bottom=borda)
    fundo_secao = PatternFill("solid", start_color="D9D9D9", end_color="D9D9D9")

    # Coluna C: quadradinho para conferir a carga (entra na impressão).
    # Colunas extras (fora da área de impressão) com as quantidades numéricas.
    max_partes = max(len(l[2]) for l in linhas)
    col_ini = 4
    col_fim = col_ini + max_partes - 1
    letra_ini, letra_fim = get_column_letter(col_ini), get_column_letter(col_fim)

    ws.append(["Produto", "Quantidade", "OK"])
    linhas_secao = []
    linhas_novas = []
    for tipo, conteudo in folha:
        if tipo == "secao":
            ws.append([conteudo])
            linhas_secao.append(ws.max_row)
            continue
        l = conteudo
        ws.append([l[0], l[1], CAIXINHA] + l[2])
        if len(l) > 6 and l[6]:
            linhas_novas.append(ws.max_row)

    # Linha de total
    ws.cell(row=linha_total, column=1, value="TOTAL")
    ws.cell(
        row=linha_total,
        column=2,
        value=f"=SUM({letra_ini}2:{letra_fim}{n + 1})",
    )

    # Bloco dos vasilhames, abaixo do TOTAL.
    linhas_vasilhame = []
    if vas:
        ws.cell(row=linha_titulo_vas, column=1, value="VASILHAMES QUE DEVEM VOLTAR")
        linhas_secao.append(linha_titulo_vas)
        for k, (produto, qtd) in enumerate(vas, start=linha_titulo_vas + 1):
            ws.cell(row=k, column=1, value=produto)
            ws.cell(row=k, column=2, value=qtd)
            ws.cell(row=k, column=3, value=CAIXINHA)
            linhas_vasilhame.append(k)

    # As linhas de vasilhame são em negrito (letra mais larga): conta com uma folga a mais.
    larg_a = min(60, max([len(l[0]) + 2 for l in linhas] + [math.ceil(len(c[0]) * 1.12) + 3 for c in vas]))
    larg_b = min(34, max([len(l[1]) + 2 for l in linhas + [("", "Quantidade", [], 0, "")]] + [len(c[1]) + 4 for c in vas]))
    # A + B + C precisam caber na largura do A4 em pé: se passar, encolhe só a coluna A.
    larg_a = max(min(larg_a, LARGURA_MAX_FOLHA - LARGURA_CAIXINHA - max(larg_b, 12)), 12)
    ws.column_dimensions["A"].width = larg_a
    ws.column_dimensions["B"].width = max(larg_b, 12)
    ws.column_dimensions["C"].width = LARGURA_CAIXINHA

    for r in range(1, linha_fim + 1):
        ws.row_dimensions[r].height = altura
        negrito = r in (1, linha_total) or r in linhas_secao or r in linhas_vasilhame
        for c in (1, 2, 3):
            cel = ws.cell(row=r, column=c)
            # O ☐ não existe na Arial; a Segoe UI Symbol (Windows) desenha ele certinho.
            fonte_nome = "Segoe UI Symbol" if c == 3 and r > 1 else "Arial"
            cel.font = Font(name=fonte_nome, size=fonte, bold=negrito, italic=r in linhas_novas and c < 3)
            cel.border = caixa
            cel.alignment = Alignment(
                horizontal="center" if c >= 2 or negrito else "left",
                vertical="center",
                indent=0 if c >= 2 or negrito else 1,
            )
    fundo_vasilhame = PatternFill("solid", start_color="FFF2CC", end_color="FFF2CC")
    for r in linhas_vasilhame:
        for c in (1, 2, 3):
            ws.cell(row=r, column=c).fill = fundo_vasilhame
        ws.cell(row=r, column=1).alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for r in linhas_secao:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        for c in (1, 2, 3):
            ws.cell(row=r, column=c).fill = fundo_secao
    ws.cell(row=linha_total, column=1).alignment = Alignment(
        horizontal="right", vertical="center", indent=1
    )

    # Colunas de apoio em cinza (não entram na impressão).
    cinza = Font(name="Arial", size=9, color="808080")
    ws.cell(row=1, column=col_ini, value="Quantidades numéricas por embalagem (não imprime)")
    ws.cell(row=1, column=col_ini).font = cinza
    for r in range(2, n + 2):
        for c in range(col_ini, col_fim + 1):
            ws.cell(row=r, column=c).font = cinza
    for c in range(col_ini, col_fim + 1):
        ws.column_dimensions[get_column_letter(c)].width = 9

    col_conf = col_fim + 2
    L1, L2 = get_column_letter(col_conf), get_column_letter(col_conf + 1)
    ws.column_dimensions[L1].width = 22
    ws.column_dimensions[L2].width = 14
    if total_pdf is not None:
        ws.cell(row=1, column=col_conf, value="Total do PDF (sistema)")
        ws.cell(row=1, column=col_conf + 1, value=int(total_pdf))
        ws.cell(row=2, column=col_conf, value="Confere com a folha?")
        ws.cell(
            row=2,
            column=col_conf + 1,
            value=f'=IF(B{linha_total}={L2}1,"OK","DIFERENTE")',
        )
        for r in (1, 2):
            for c in (col_conf, col_conf + 1):
                ws.cell(row=r, column=c).font = Font(name="Arial", size=9, bold=True, color="808080")

    # Quebra de página na metade (frente e verso), sem deixar título de seção sozinho no fim da página.
    # Se a quebra cair logo depois de um título de seção, sobe uma linha.
    quebra = por_pagina + 1
    while quebra in linhas_secao and quebra > 2:
        quebra -= 1

    ws.page_setup.paperSize = 9
    ws.page_setup.orientation = "portrait"
    ws.page_margins.left = ws.page_margins.right = 0.5
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    ws.page_margins.header = ws.page_margins.footer = 0.2
    ws.print_title_rows = "1:1"
    ws.print_area = f"A1:C{linha_fim}"
    ws.print_options.horizontalCentered = True
    if linha_fim > 3:
        ws.row_breaks.append(Break(id=quebra))
    cab = titulo or f"Carga {data or ''}  {grupo or ''}".strip()
    ws.oddHeader.center.text = cab
    ws.oddHeader.center.size = 9
    wb.calculation.fullCalcOnLoad = True
    try:
        wb.save(saida)
    except PermissionError:
        # O arquivo do dia está aberto no Excel: salva com outro nome.
        base, ext = os.path.splitext(saida)
        n_alt = 2
        while True:
            alt = f"{base}_{n_alt}{ext}"
            try:
                wb.save(alt)
                break
            except PermissionError:
                n_alt += 1
                if n_alt > 20:
                    raise RuntimeError(
                        "Não consegui salvar. Feche o arquivo Carga_... no Excel e tente de novo."
                    )
        saida = alt
    return por_pagina, aviso_fonte, saida


# --------------------------------------------------------------------------
DIAS_SEMANA = {
    "SEGUNDA": "Segunda",
    "TERCA": "Terça",
    "QUARTA": "Quarta",
    "QUINTA": "Quinta",
    "SEXTA": "Sexta",
    "SABADO": "Sábado",
    "DOMINGO": "Domingo",
}


def _sem_acento(t):
    return "".join(c for c in unicodedata.normalize("NFD", t) if unicodedata.category(c) != "Mn")


def rotulo_do_arquivo(pdf):
    """Lê o nome do PDF (ex.: MAPA_PALMEIRAS_QUARTA_2026_11_10.pdf) e devolve
    (rotulo, dia_da_semana): ('Palmeiras', 'Quarta'). MAPA_A_2026_11_10.pdf -> ('A', None)."""
    nome = os.path.splitext(os.path.basename(pdf))[0]
    rotulo, dia = [], None
    for parte in re.split(r"[\s_\-]+", nome):
        limpa = re.sub(r"[^\w]", "", parte)
        if not limpa or limpa.isdigit():
            continue
        u = _sem_acento(limpa).upper()
        if u in ("MAPA", "MAPAS", "FEIRA"):
            continue
        if u in DIAS_SEMANA:
            dia = DIAS_SEMANA[u]
            continue
        rotulo.append(limpa)
    return " ".join(rotulo).title(), dia


def nome_seguro(t):
    return re.sub(r'[\\/:*?"<>|]+', " ", t).strip()


def monta_rotulo(pdf, grupo_pdf):
    """Rótulo do mapa: o nome escrito no arquivo (Palmeiras) ou, se for só uma letra
    (MAPA_A), o 'Grupo do Pedido' do relatório (Grupo A)."""
    rot, dia = rotulo_do_arquivo(pdf)
    if len(rot) >= 2:
        nome = rot
    elif grupo_pdf:
        nome = grupo_pdf.strip().title()
    elif rot:
        nome = f"Grupo {rot.upper()}"
    else:
        nome = "Carga"
    return nome_seguro(nome), dia


# --------------------------------------------------------------------------
# Histórico: um arquivo só, na pasta das folhas, com uma linha por folha gerada
# (a mais nova sempre no fim, então fica em ordem cronológica).
NOME_HISTORICO = "Histórico de cargas.xlsx"
CABECALHO_HISTORICO = [
    "Gerado em",
    "Data do mapa",
    "Mapa",
    "Linhas na folha",
    "Volumes",
    "Total do sistema",
    "Conferência",
    "Arquivo",
    "Comentário",
]
LARGURAS_HISTORICO = [19, 14, 26, 15, 10, 16, 14, 50, 60]
COL_COMENTARIO = CABECALHO_HISTORICO.index("Comentário") + 1


def _garante_coluna_comentario(ws):
    """Históricos criados antes do comentário não têm a coluna: acrescenta o título."""
    if _como_texto(ws.cell(row=1, column=COL_COMENTARIO).value) != "Comentário":
        cel = ws.cell(row=1, column=COL_COMENTARIO, value="Comentário")
        cel.font = Font(name="Arial", size=10, bold=True)
        ws.column_dimensions[get_column_letter(COL_COMENTARIO)].width = LARGURAS_HISTORICO[-1]


def _numero(v):
    if v is None:
        return None
    return int(v) if float(v).is_integer() else float(v)


def registra_historico(pasta, saida, mapa, data, n_linhas, soma, total_pdf, ok, agora=None):
    """Acrescenta uma linha no 'Histórico de cargas.xlsx' da pasta (cria o arquivo na
    primeira vez) e devolve o caminho dele. Se o histórico estiver aberto no Excel,
    levanta PermissionError; o arquivo existente nunca é apagado nem recriado."""
    caminho = os.path.join(pasta, NOME_HISTORICO)
    with trava(caminho):
        return _registra_historico(caminho, saida, mapa, data, n_linhas, soma, total_pdf, ok, agora)


def _registra_historico(caminho, saida, mapa, data, n_linhas, soma, total_pdf, ok, agora):
    agora = agora or datetime.datetime.now().replace(microsecond=0)
    if os.path.exists(caminho):
        wb = load_workbook(caminho)
        ws = wb.active
        _garante_coluna_comentario(ws)
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Histórico"
        ws.append(CABECALHO_HISTORICO)
        for c, larg in enumerate(LARGURAS_HISTORICO, start=1):
            ws.cell(row=1, column=c).font = Font(name="Arial", size=10, bold=True)
            ws.column_dimensions[get_column_letter(c)].width = larg
        ws.freeze_panes = "A2"
        # Se imprimir: deitado, todas as colunas numa página de largura.
        ws.page_setup.paperSize = 9
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_title_rows = "1:1"

    if total_pdf is None:
        conferencia = "SEM TOTAL"
    else:
        conferencia = "OK" if ok else "NÃO BATEU"
    arquivo = os.path.basename(saida)
    ws.append(
        [agora, data or "", mapa, n_linhas, _numero(soma), _numero(total_pdf), conferencia, arquivo]
    )
    r = ws.max_row
    for c in range(1, len(CABECALHO_HISTORICO) + 1):
        ws.cell(row=r, column=c).font = Font(name="Arial", size=10)
    ws.cell(row=r, column=1).number_format = "dd/mm/yyyy hh:mm"
    if conferencia == "NÃO BATEU":
        ws.cell(row=r, column=7).font = Font(name="Arial", size=10, bold=True, color="B00020")
    # Clicar no nome abre a folha (ela fica na mesma pasta do histórico).
    ws.cell(row=r, column=8).hyperlink = arquivo
    ws.cell(row=r, column=8).font = Font(name="Arial", size=10, color="0563C1", underline="single")
    ws.auto_filter.ref = f"A1:{get_column_letter(len(CABECALHO_HISTORICO))}{r}"
    wb.save(caminho)
    return caminho


def le_historico(pasta):
    """Lê o 'Histórico de cargas.xlsx' da pasta e devolve a lista de folhas geradas,
    em ordem cronológica (a mais nova no fim). Cada item é um dict com as colunas do
    histórico e 'caminho' = caminho completo da folha. Sem histórico na pasta: []."""
    caminho = os.path.join(pasta, NOME_HISTORICO)
    if not os.path.exists(caminho):
        return []
    wb = load_workbook(caminho, read_only=True, data_only=True)
    try:
        linhas = list(wb.worksheets[0].iter_rows(values_only=True))
    finally:
        wb.close()
    if not linhas:
        return []
    cab = [_como_texto(c) for c in linhas[0]]
    folhas = []
    for n_linha, lin in enumerate(linhas[1:], start=2):
        if not lin or all(c is None for c in lin):
            continue
        d = {nome: (lin[i] if i < len(lin) else None) for i, nome in enumerate(cab) if nome}
        arquivo = _como_texto(d.get("Arquivo"))
        d["caminho"] = os.path.join(pasta, arquivo) if arquivo else None
        d["linha"] = n_linha  # linha no Excel, para gravar o comentário
        d.setdefault("Comentário", None)
        folhas.append(d)
    return folhas


def salva_comentario(pasta, linha, arquivo, texto):
    """Grava o comentário de uma folha no histórico. Confere se a linha ainda é a da
    mesma folha (RuntimeError se o histórico mudou). PermissionError se estiver aberto."""
    caminho = os.path.join(pasta, NOME_HISTORICO)
    with trava(caminho):
        _salva_comentario(caminho, linha, arquivo, texto)


def _salva_comentario(caminho, linha, arquivo, texto):
    wb = load_workbook(caminho)
    ws = wb.active
    if _como_texto(ws.cell(row=linha, column=CABECALHO_HISTORICO.index("Arquivo") + 1).value) != (arquivo or ""):
        raise RuntimeError("O histórico mudou desde que a lista foi lida. Clique em Atualizar e tente de novo.")
    _garante_coluna_comentario(ws)
    texto = (texto or "").strip()
    cel = ws.cell(row=linha, column=COL_COMENTARIO)
    cel.value = texto or None  # (ws.cell(..., value=None) não apagaria o comentário antigo)
    cel.font = Font(name="Arial", size=10)
    cel.alignment = Alignment(wrap_text=True, vertical="top")
    wb.save(caminho)


def pasta_folhas_padrao():
    """Documentos\\Folhas de Carga (a pasta Documentos de verdade, mesmo se estiver no OneDrive)."""
    docs = None
    if sys.platform == "win32":
        try:
            import ctypes

            buf = ctypes.create_unicode_buffer(260)
            if ctypes.windll.shell32.SHGetFolderPathW(None, 5, None, 0, buf) == 0:  # 5 = Meus Documentos
                docs = buf.value
        except Exception:
            docs = None
    if not docs:
        docs = os.path.join(os.path.expanduser("~"), "Documents")
        if not os.path.isdir(docs):
            docs = os.path.expanduser("~")
    return os.path.join(docs, "Folhas de Carga")


# --------------------------------------------------------------------------
# Pasta compartilhada: quando escolhida na janela, os arquivos editáveis
# (vasilhames.csv, cadastro_ajustes.csv, mapa_ordem.csv, apelidos.csv e o cadastro)
# são lidos e gravados nela, em vez de ao lado do programa. As folhas e o histórico
# ficam na subpasta "Folhas de Carga".
_PASTA_DADOS = None
SUBPASTA_FOLHAS = "Folhas de Carga"


def definir_pasta_dados(pasta):
    global _PASTA_DADOS
    _PASTA_DADOS = os.path.normpath(pasta) if pasta else None


def pasta_dados():
    return _PASTA_DADOS or pasta_do_app()


def acha_cadastro_compartilhado():
    """O cadastro mais novo da pasta compartilhada (relatorio_Lista_de_produtos*.xlsx), ou None."""
    if not _PASTA_DADOS:
        return None
    achados = glob.glob(os.path.join(_PASTA_DADOS, "relatorio_Lista_de_produtos*.xlsx"))
    return max(achados, key=os.path.getmtime) if achados else None


@contextlib.contextmanager
def trava(caminho, espera=20):
    """Evita que duas pessoas gravem o mesmo arquivo da pasta compartilhada ao mesmo
    tempo: cria '<arquivo>.trava' enquanto grava. Uma trava esquecida (programa fechado
    no meio) é ignorada depois de 2 minutos."""
    nome = caminho + ".trava"
    limite = time.time() + espera
    while True:
        try:
            fd = os.open(nome, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
        except FileExistsError:
            try:
                if time.time() - os.path.getmtime(nome) > 120:
                    os.remove(nome)
                    continue
            except OSError:
                pass
            if time.time() > limite:
                raise RuntimeError(
                    f"Outra pessoa está salvando o '{os.path.basename(caminho)}' agora. "
                    "Espere alguns segundos e tente de novo."
                )
            time.sleep(0.3)
            continue
        try:
            os.write(fd, f"{socket.gethostname()} {os.getpid()}".encode("utf-8"))
        finally:
            os.close(fd)
        break
    try:
        yield
    finally:
        try:
            os.remove(nome)
        except OSError:
            pass


def marca_arquivo(caminho):
    """Data da última mudança do arquivo (None se não existe): para saber se outra
    pessoa mudou o arquivo enquanto a lista estava aberta na tela."""
    try:
        return os.path.getmtime(caminho)
    except OSError:
        return None


class ArquivoMudou(RuntimeError):
    pass


def pasta_do_app():
    """Pasta onde estão o script (ou o .exe), usada para achar apelidos.csv e o cadastro."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def acha_mapa_csv():
    """mapa_ordem.csv: primeiro ao lado do programa (editável), depois o que vai dentro do .exe."""
    cands = [os.path.join(pasta_dados(), "mapa_ordem.csv")]
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        cands.append(os.path.join(sys._MEIPASS, "mapa_ordem.csv"))
    cands.append(os.path.join(os.getcwd(), "mapa_ordem.csv"))
    for c in cands:
        if os.path.exists(c):
            return c
    return None


def le_ordem_mapa(caminho):
    """chave do produto -> (posição no mapa atual, seção)."""
    ordem = {}
    with open(caminho, encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f):
            try:
                pos = float(r["ordem"])
            except (KeyError, ValueError):
                continue
            k = chave(r.get("base_cadastro", ""))
            sec = (r.get("secao") or "").strip().upper() or "OUTROS"
            if sec not in ORDEM_SECOES:
                sec = "OUTROS"
            if k and (k not in ordem or pos < ordem[k][0]):
                ordem[k] = (pos, sec)
    return ordem


def acha_cadastro(pasta_pdf, pasta_script):
    for pasta in (_PASTA_DADOS, pasta_pdf, os.getcwd(), pasta_script):
        if not pasta:
            continue
        achados = glob.glob(os.path.join(pasta, "relatorio_Lista_de_produtos*.xlsx"))
        if achados:
            return max(achados, key=os.path.getmtime)
    return None


def processar(
    pdf, cadastro=None, apelidos_csv=None, ordem="mapa", saida_dir=None, mapa_csv=None, vasilhames_csv=None
):
    """Faz tudo: lê PDF e cadastro, monta a folha e salva o Excel.
    Devolve um dicionário com o resultado (usado pelo terminal e pela janela).
    Levanta RuntimeError com uma mensagem clara quando não dá para continuar."""
    pasta_pdf = os.path.dirname(os.path.abspath(pdf))
    cadastro = cadastro or acha_cadastro(pasta_pdf, pasta_dados())
    if not cadastro or not os.path.exists(cadastro):
        raise RuntimeError(
            "Não achei o cadastro (relatorio_Lista_de_produtos...xlsx). Escolha o arquivo do cadastro."
        )
    apelidos_csv = apelidos_csv or os.path.join(pasta_dados(), "apelidos.csv")

    ajustes = le_ajustes_cadastro()
    por_ref, variantes = le_cadastro(cadastro, ajustes)
    apelidos = le_apelidos(apelidos_csv)
    itens, total_pdf, data, grupo = le_pdf(pdf)
    if not itens:
        raise RuntimeError(
            "Não consegui ler nenhum produto desse PDF. Ele é o 'Relatório de produtos - Pré-Venda' do sistema?"
        )

    ordem_mapa = None
    sem_mapa = False
    if ordem == "mapa":
        mapa_csv = mapa_csv or acha_mapa_csv()
        if mapa_csv:
            ordem_mapa = le_ordem_mapa(mapa_csv)
        else:
            ordem_mapa, sem_mapa = {}, True
    linhas, nao_cad, sem_tipo, fora_do_mapa = monta_linhas(
        itens, por_ref, variantes, apelidos, ordem, ordem_mapa
    )
    vasilhames_csv = vasilhames_csv or acha_vasilhames_csv()
    regras_vas = le_vasilhames(vasilhames_csv)
    vasilhames = conta_vasilhames(itens, por_ref, regras_vas)
    ret_sem_vasilhame = retornaveis_sem_vasilhame(itens, por_ref, regras_vas)

    soma = sum(i["qtd"] for i in itens)
    rotulo, dia = monta_rotulo(pdf, grupo)
    data_arq = data.replace("/", "-") if data else "sem-data"
    partes_nome = ["Carga", rotulo] if rotulo != "Carga" else ["Carga"]
    nome_arq = " ".join(partes_nome) + (f" - {dia}" if dia else "") + f" - {data_arq}.xlsx"
    titulo = " ".join(partes_nome) + (f" - {dia}" if dia else "") + (f" - {data}" if data else "")
    saida_dir = saida_dir or pasta_pdf
    os.makedirs(saida_dir, exist_ok=True)
    saida = os.path.join(saida_dir, nome_arq)
    por_pagina, fonte_pequena, saida_final = escreve_xlsx(
        linhas, saida, data, grupo, total_pdf, titulo=titulo, vasilhames=vasilhames
    )
    ok = total_pdf is not None and abs(soma - total_pdf) < 0.001

    # A folha já está salva; um problema no histórico só vira aviso.
    historico, aviso_historico = None, None
    mapa = rotulo + (f" - {dia}" if dia else "")
    try:
        historico = registra_historico(
            saida_dir, saida_final, mapa, data, len(linhas), soma, total_pdf, ok
        )
    except PermissionError:
        aviso_historico = (
            f"Não anotei esta folha no '{NOME_HISTORICO}' porque ele está aberto no Excel. "
            "Feche o histórico e gere a folha de novo para ela entrar na lista."
        )
    except Exception as e:
        aviso_historico = f"Não consegui anotar esta folha no '{NOME_HISTORICO}': {e}"

    return {
        "saida": saida_final,
        "renomeado": saida_final != saida,
        "n_itens_pdf": len(itens),
        "n_linhas": len(linhas),
        "por_pagina": por_pagina,
        "soma": soma,
        "total_pdf": total_pdf,
        "ok": ok,
        "historico": historico,
        "vasilhames": vasilhames,
        "ret_sem_vasilhame": ret_sem_vasilhame,
        "sem_vasilhames_csv": not vasilhames_csv,
        "aviso_historico": aviso_historico,
        "nao_cadastrados": nao_cad,
        # (referência, nome no PDF) dos que não estão no cadastro, para a aba Produtos.
        "nao_cadastrados_ref": sorted({(it["ref"], it["nome"]) for it in itens if it["ref"] not in por_ref}),
        "ajustes_cadastro": len(ajustes),
        "sem_tipo": sorted(set(sem_tipo)),
        "fora_do_mapa": [] if sem_mapa else fora_do_mapa,
        "sem_mapa": sem_mapa,
        "fonte_pequena": fonte_pequena,
        "data": data,
        "grupo": grupo,
        "cadastro": cadastro,
    }


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawTextHelpFormatter)
    ap.add_argument("pdf")
    ap.add_argument("--cadastro")
    ap.add_argument("--apelidos")
    ap.add_argument(
        "--ordem",
        choices=["mapa", "volume", "sistema", "alfabetica"],
        default="mapa",
        help="mapa (padrão): seções e ordem do MAPA_ATUAL; volume: maior volume primeiro; sistema: ordem do PDF; alfabetica",
    )
    ap.add_argument("--saida", help="pasta de saída (padrão: a mesma do PDF)")
    ap.add_argument("--mapa", help="arquivo mapa_ordem.csv (padrão: o que está ao lado do programa)")
    ap.add_argument("--vasilhames", help="arquivo vasilhames.csv (padrão: o que está ao lado do programa)")
    a = ap.parse_args()

    try:
        r = processar(a.pdf, a.cadastro, a.apelidos, a.ordem, a.saida, a.mapa, a.vasilhames)
    except RuntimeError as e:
        sys.exit(str(e))

    if r["renomeado"]:
        print("Atenção: o arquivo do dia estava aberto no Excel; salvei com outro nome.")
    print(f"PDF: {r['n_itens_pdf']} itens, soma das quantidades = {r['soma']:g}")
    print(f"Folha: {r['n_linhas']} linhas ({r['por_pagina']} por página, frente e verso)")
    if r["ok"]:
        print(f"CONFERÊNCIA OK: total do PDF = {r['total_pdf']:g}")
    else:
        print("!!! CONFERÊNCIA NÃO BATEU !!!")
        print(f"    soma lida = {r['soma']:g} | total no rodapé do PDF = {r['total_pdf']}")
        print("    Confira a folha antes de imprimir.")
    if r["nao_cadastrados"]:
        print("\nAtenção - produtos que NÃO estão no cadastro (use o cadastro mais novo):")
        for n in r["nao_cadastrados"]:
            print("  -", n)
    if r["sem_tipo"]:
        print("\nAtenção - embalagem não reconhecida (marcada com '?'):")
        for n in r["sem_tipo"]:
            print("  -", n)
    if r.get("sem_mapa"):
        print("\nAtenção: não achei o mapa_ordem.csv; separei pelas seções, mas sem a ordem do mapa.")
    if r["fora_do_mapa"]:
        print("\nItens que NÃO estão no mapa atual (ganharam uma linha no fim da seção, em itálico):")
        for n in r["fora_do_mapa"]:
            print("  -", n)
    if r["fonte_pequena"]:
        print("\nAtenção: muitos itens; com a fonte 10 a folha não cabe em uma folha frente e verso (vai para 3 páginas).")
    if r["vasilhames"]:
        print()
    for v in r["vasilhames"]:
        print(" = ".join(texto_vasilhame(v)))
        if v["sem_tamanho"]:
            print(f"Atenção - {v['nome']} sem tamanho de caixa no cadastro (não entrou nas garrafas):")
            for n in v["sem_tamanho"]:
                print("  -", n)
    if r["sem_vasilhames_csv"]:
        print("\nAtenção: não achei o vasilhames.csv; a folha saiu sem o bloco de vasilhames.")
    if r["ret_sem_vasilhame"]:
        print("\nAtenção - parecem retornáveis mas NÃO estão no vasilhames.csv (o casco não entrou na conta):")
        for n in r["ret_sem_vasilhame"]:
            print("  -", n)
    if r["aviso_historico"]:
        print("\nAtenção: " + r["aviso_historico"])
    print(f"\nArquivo gerado: {r['saida']}")
    if r["historico"]:
        print(f"Anotado no histórico: {r['historico']}")
    sys.exit(0 if r["ok"] else 1)


if __name__ == "__main__":
    main()
