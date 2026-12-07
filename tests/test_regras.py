import time
import datetime
import pytest
"""
Testes das regras da folha de carga. Rodar com:  python -m pytest
Servem para garantir que uma mudança nova não quebre o que já funciona.
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import gerar_folha_carga as core  # noqa: E402

PASTA_REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
REGRAS = core.le_vasilhames(os.path.join(PASTA_REPO, "vasilhames.csv"))


def linha_de(itens, cadastro, ordem="sistema", ordem_mapa=None, apelidos=None):
    """Monta as linhas da folha a partir de itens do PDF e de um cadastro {ref: nome}."""
    por_ref, variantes = {}, {}
    for ref, nome in cadastro.items():
        base, tipo, arr = core.separa_nome(nome)
        por_ref[ref] = (base, tipo, arr)
        if tipo and arr:
            variantes.setdefault((core.chave(base), tipo), set()).add(arr)
    return core.monta_linhas(itens, por_ref, variantes, apelidos or {}, ordem, ordem_mapa)


def test_separa_nome():
    assert core.separa_nome("SPRITE 350ML FD 12X1") == ("SPRITE 350ML", "FD", 12)
    assert core.separa_nome("CACHACA 51 965ML UN") == ("CACHACA 51 965ML", "UN", None)
    assert core.separa_nome("PRODUTO SEM EMBALAGEM") == ("PRODUTO SEM EMBALAGEM", None, None)


def test_fardo_de_12_sai_como_fd_e_outros_como_c():
    cadastro = {"1001": "SPRITE 350ML FD 12X1", "1002": "SPRITE 350ML FD 6X1"}
    itens = [
        {"ref": "1001", "nome": "SPRITE 350ML FD 12X1", "qtd": 12.0},
        {"ref": "1002", "nome": "SPRITE 350ML FD 6X1", "qtd": 2.0},
    ]
    linhas, *_ = linha_de(itens, cadastro)
    assert linhas[0][0] == "Sprite 350ML"
    assert linhas[0][1] == "12(FD); 2(C/6)"


def test_fardo_de_6_abaixo_de_1l_nunca_vira_fd():
    # Caso real: Sprite Zero 350ML só tem FD 6X1 no cadastro.
    cadastro = {"2001": "SPRITE ZERO 350ML FD 6X1"}
    itens = [{"ref": "2001", "nome": "SPRITE ZERO 350ML FD 6X1", "qtd": 21.0}]
    linhas, *_ = linha_de(itens, cadastro)
    assert linhas[0][1] == "21(C/6)"


def test_fardo_de_6_de_2l_e_o_fd_normal():
    cadastro = {"3001": "COCA COLA 2L FD 6X1"}
    itens = [{"ref": "3001", "nome": "COCA COLA 2L FD 6X1", "qtd": 5.0}]
    linhas, *_ = linha_de(itens, cadastro)
    assert linhas[0][1] == "5(FD)"


def test_un_e_cx_na_mesma_linha():
    cadastro = {"4001": "CACHACA 51 965ML UN", "4002": "CACHACA 51 965ML CX 12X1"}
    itens = [
        {"ref": "4001", "nome": "CACHACA 51 965ML UN", "qtd": 2.0},
        {"ref": "4002", "nome": "CACHACA 51 965ML CX 12X1", "qtd": 4.0},
    ]
    linhas, *_ = linha_de(itens, cadastro)
    assert linhas[0][1] == "4(CX); 2(UN)"


def test_produto_fora_do_cadastro_gera_aviso():
    itens = [{"ref": "9999", "nome": "PRODUTO NOVO 600ML FD 12X1", "qtd": 1.0}]
    linhas, nao_cad, sem_tipo, fora = linha_de(itens, {})
    assert nao_cad == ["PRODUTO NOVO 600ML FD 12X1"]
    assert linhas[0][1] == "1(FD)"


def test_apelido_troca_o_nome():
    cadastro = {"5001": "CERV ANTARTICA PILSEN 350ML FD 12X1"}
    itens = [{"ref": "5001", "nome": "CERV ANTARTICA PILSEN 350ML FD 12X1", "qtd": 3.0}]
    apelidos = {core.chave("CERV ANTARTICA PILSEN 350ML"): "Antarctica Pilsen 350ML"}
    linhas, *_ = linha_de(itens, cadastro, apelidos=apelidos)
    assert linhas[0][0] == "Antarctica Pilsen 350ML"


def test_secao_por_nome():
    assert core.secao_da_base("AGUA CRYSTAL S/ GAS 500ML") == "AGUAS"
    assert core.secao_da_base("MONSTER ENERGY 473ML") == "ENERGETICOS"
    assert core.secao_da_base("CERV SKOL 350ML") == "CERVEJAS"
    assert core.secao_da_base("CERV SKOL 600ML RET") == "CERVEJAS RET"
    assert core.secao_da_base("VODKA SMIRNOFF 998ML") == "DESTILADOS"
    assert core.secao_da_base("GUARANA ANTARCTICA 2L") == "2L"


def test_ordem_do_mapa_e_item_fora_do_mapa():
    cadastro = {
        "1": "COCA COLA 600ML FD 12X1",
        "2": "FANTA UVA 600ML FD 12X1",
        "3": "GUARANA NOVO 600ML FD 12X1",
    }
    itens = [
        {"ref": "3", "nome": "", "qtd": 1.0},
        {"ref": "2", "nome": "", "qtd": 1.0},
        {"ref": "1", "nome": "", "qtd": 1.0},
    ]
    ordem_mapa = {
        core.chave("COCA COLA 600ML"): (1.0, "600ML"),
        core.chave("FANTA UVA 600ML"): (2.0, "600ML"),
    }
    linhas, _, _, fora = linha_de(itens, cadastro, ordem="mapa", ordem_mapa=ordem_mapa)
    assert [l[0] for l in linhas] == ["Coca Cola 600ML", "Fanta Uva 600ML", "Guarana Novo 600ML"]
    assert fora == ["Guarana Novo 600ML"]


def test_mapa_ordem_csv_do_repositorio_carrega():
    pasta = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    ordem = core.le_ordem_mapa(os.path.join(pasta, "mapa_ordem.csv"))
    assert len(ordem) > 250
    assert ordem[core.chave("COCA COLA 600ML")] == (1.0, "600ML")


def test_escreve_xlsx(tmp_path):
    cadastro = {"1": "COCA COLA 600ML FD 12X1"}
    itens = [{"ref": "1", "nome": "", "qtd": 3.0}]
    linhas, *_ = linha_de(itens, cadastro, ordem="mapa", ordem_mapa={core.chave("COCA COLA 600ML"): (1.0, "600ML")})
    saida = str(tmp_path / "Carga.xlsx")
    _, _, final = core.escreve_xlsx(linhas, saida, "25/11/2026", "A", 3.0)
    assert os.path.exists(final)


def test_quadradinho_para_conferir_a_carga(tmp_path):
    from openpyxl import load_workbook

    cadastro = {"1": "COCA COLA 600ML FD 12X1", "2": "FANTA UVA 600ML FD 12X1"}
    itens = [{"ref": "1", "nome": "", "qtd": 3.0}, {"ref": "2", "nome": "", "qtd": 2.0}]
    ordem_mapa = {
        core.chave("COCA COLA 600ML"): (1.0, "600ML"),
        core.chave("FANTA UVA 600ML"): (2.0, "600ML"),
    }
    linhas, *_ = linha_de(itens, cadastro, ordem="mapa", ordem_mapa=ordem_mapa)
    _, _, final = core.escreve_xlsx(linhas, str(tmp_path / "Carga.xlsx"), "25/11/2026", "A", 5.0)
    ws = load_workbook(final).active

    # Linha 1: cabeçalho; linha 2: título da seção; linhas 3 e 4: itens.
    assert [ws.cell(row=1, column=c).value for c in (1, 2, 3)] == ["Produto", "Quantidade", "OK"]
    assert ws.cell(row=2, column=3).value is None  # título de seção não tem quadradinho
    assert [ws.cell(row=r, column=3).value for r in (3, 4)] == ["☐", "☐"]
    # O quadradinho imprime; as colunas de apoio continuam fora da impressão.
    assert ws.print_area.endswith("$A$1:$C$5")
    # O total continua somando só as quantidades numéricas (agora a partir da coluna D).
    assert ws.cell(row=5, column=2).value == "=SUM(D2:D4)"
    assert ws.cell(row=3, column=4).value == 3


def test_historico_cria_e_acrescenta_em_ordem_cronologica(tmp_path):
    import datetime

    from openpyxl import load_workbook

    pasta = str(tmp_path)
    dia1 = datetime.datetime(2026, 11, 25, 7, 42)
    dia2 = datetime.datetime(2026, 11, 26, 7, 35)
    core.registra_historico(pasta, "Carga Palmeiras - 25-11-2026.xlsx", "Palmeiras", "25/11/2026",
                            48, 312.0, 312.0, True, agora=dia1)
    caminho = core.registra_historico(pasta, "Carga Grupo A - 26-11-2026.xlsx", "Grupo A", "26/11/2026",
                                      55, 270.0, 271.0, False, agora=dia2)

    ws = load_workbook(caminho).active
    linhas = [[c.value for c in row] for row in ws.iter_rows()]
    assert linhas[0] == core.CABECALHO_HISTORICO
    assert linhas[1] == [dia1, "25/11/2026", "Palmeiras", 48, 312, 312, "OK", "Carga Palmeiras - 25-11-2026.xlsx", None]
    assert linhas[2] == [dia2, "26/11/2026", "Grupo A", 55, 270, 271, "NÃO BATEU", "Carga Grupo A - 26-11-2026.xlsx", None]
    assert len(linhas) == 3


def _processar_com_pdf_falso(tmp_path, monkeypatch):
    from openpyxl import Workbook

    wb = Workbook()
    wb.active.append(["referencia", "nome"])
    wb.active.append(["1", "COCA COLA 600ML FD 12X1"])
    cadastro = str(tmp_path / "relatorio_Lista_de_produtos.xlsx")
    wb.save(cadastro)
    itens = [{"ref": "1", "nome": "COCA COLA 600ML FD 12X1", "qtd": 3.0}]
    monkeypatch.setattr(core, "le_pdf", lambda pdf: (itens, 3.0, "26/11/2026", None))
    # Ajustes do cadastro numa pasta de teste (não usa o arquivo de quem roda os testes).
    monkeypatch.setattr(core, "caminho_ajustes_cadastro", lambda: str(tmp_path / core.NOME_AJUSTES))
    pdf = str(tmp_path / "MAPA_PALMEIRAS_QUINTA_2026_11_26.pdf")
    return core.processar(pdf, cadastro=cadastro)


def test_processar_anota_no_historico(tmp_path, monkeypatch):
    from openpyxl import load_workbook

    r = _processar_com_pdf_falso(tmp_path, monkeypatch)
    assert r["aviso_historico"] is None
    assert r["historico"] == str(tmp_path / core.NOME_HISTORICO)
    ws = load_workbook(r["historico"]).active
    assert ws.max_row == 2
    assert ws.cell(row=2, column=3).value == "Palmeiras - Quinta"
    assert ws.cell(row=2, column=7).value == "OK"
    assert ws.cell(row=2, column=8).value == os.path.basename(r["saida"])


def test_historico_aberto_no_excel_nao_impede_a_folha(tmp_path, monkeypatch):
    def aberto(*a, **k):
        raise PermissionError("arquivo em uso")

    monkeypatch.setattr(core, "registra_historico", aberto)
    r = _processar_com_pdf_falso(tmp_path, monkeypatch)
    assert os.path.exists(r["saida"])  # a folha saiu
    assert r["historico"] is None
    assert "aberto no Excel" in r["aviso_historico"]


CADASTRO_RET = {
    "10": "COCA COLA KS 290ML RET CX 24X1",
    "11": "COCA COLA ZERO KS 290ML RET CX 24X1",
    "12": "FANTA LARANJA KS 290ML RET CX 24X1",
    "13": "SPRITE KS 290ML RET UN",
    "20": "COCA COLA 2L RET FD 6X1",
    "21": "COCA COLA ZERO 2L RET FD 6X1",
    "22": "FANTA LARANJA 2L RET FD 6X1",
    "30": "GUARANA ANTARCTICA 300ML RET CX 24X1",
    "31": "GUARANA ANTARCTICA 300ML RET UN",
    "40": "CERV ANTARCTICA 300ML RET. CX 23X1",
}
ITENS_RET = [
    {"ref": "20", "nome": "", "qtd": 4.0},
    {"ref": "21", "nome": "", "qtd": 2.0},
    {"ref": "22", "nome": "", "qtd": 1.0},
    {"ref": "10", "nome": "", "qtd": 5.0},
    {"ref": "11", "nome": "", "qtd": 2.0},
    {"ref": "12", "nome": "", "qtd": 3.0},
    {"ref": "13", "nome": "", "qtd": 5.0},
    {"ref": "30", "nome": "", "qtd": 7.0},
    {"ref": "31", "nome": "", "qtd": 3.0},
    {"ref": "40", "nome": "", "qtd": 1.0},
]


def _por_ref(cadastro):
    return {ref: core.separa_nome(nome) for ref, nome in cadastro.items()}


def _vasilhames(itens=ITENS_RET, cadastro=CADASTRO_RET):
    return {v["nome"]: v for v in core.conta_vasilhames(itens, _por_ref(cadastro), REGRAS)}


def test_tipo_de_vasilhame_pelo_nome():
    assert core.tipo_vasilhame("COCA COLA KS 290ML RET", REGRAS) == "KS"
    assert core.tipo_vasilhame("SPRITE KS 290ML RET", REGRAS) == "KS"
    assert core.tipo_vasilhame("COCA COLA 2L RET", REGRAS) == "Refri 2L"
    assert core.tipo_vasilhame("COCA COLA ZERO 2L RET", REGRAS) == "Refri 2L"
    assert core.tipo_vasilhame("FANTA LARANJA 2L RET", REGRAS) == "Refri 2L"
    assert core.tipo_vasilhame("FANTA UVA 2L RET", REGRAS) == "Refri 2L"
    assert core.tipo_vasilhame("GUARANA ANTARCTICA 300ML RET", REGRAS) == "300ML"
    assert core.tipo_vasilhame("GUARANÁ ANTARCTICA 300ML RET", REGRAS) == "300ML"
    # Não são vasilhame (por enquanto):
    assert core.tipo_vasilhame("COCA COLA 2L", REGRAS) is None  # 2L descartável
    # Cerveja litrinho 300ML usa o mesmo vasilhame do Guaraná 300ML:
    assert core.tipo_vasilhame("CERV ANTARCTICA 300ML RET.", REGRAS) == "300ML"
    assert core.tipo_vasilhame("CERV SKOL 300ML RET.", REGRAS) == "300ML"
    assert core.tipo_vasilhame("CERV BRAHMA CHOPP 300ML RET.", REGRAS) == "300ML"
    assert core.tipo_vasilhame("CERV ORIGINAL LITRINHO 300ML", REGRAS) == "300ML"  # sem RET no nome
    # Cervejas 600ML e litrão retornáveis:
    assert core.tipo_vasilhame("CERV SKOL 600ML RET", REGRAS) == "600ML"
    assert core.tipo_vasilhame("CERV BRAHMA CHOPP 600ML RET.", REGRAS) == "600ML"
    assert core.tipo_vasilhame("CERV ANTARTICA SUB-ZERO 600ML RET", REGRAS) == "600ML"
    assert core.tipo_vasilhame("CERV SPATEN RET. 600ML", REGRAS) == "600ML"  # RET antes do 600ML
    assert core.tipo_vasilhame("CERV SKOL LITRÃO 1L RET.", REGRAS) == "Litrão 1L"
    assert core.tipo_vasilhame("CERV BRAHMA LITRAO 1L RET.", REGRAS) == "Litrão 1L"
    assert core.tipo_vasilhame("CERV SPATEN DESC 600ML", REGRAS) is None  # descartável
    # Amstel 600ML volta junto com as da Ambev; Heineken 600ML e Amstel Litrão têm casco próprio.
    assert core.tipo_vasilhame("CERV AMSTEL 600ML RET.", REGRAS) == "600ML"
    assert core.tipo_vasilhame("CERV HEINEKEN 600ML", REGRAS) == "Heineken 600ML"
    assert core.tipo_vasilhame("CERV HEINEKEN DESC 600ML", REGRAS) is None
    assert core.tipo_vasilhame("CERV AMSTEL LITRÃO 1L RET.", REGRAS) == "Litrão Amstel e Glacial"
    assert core.tipo_vasilhame("CERV GLACIAL LITRÃO 1L RET.", REGRAS) == "Litrão Amstel e Glacial"


def test_vasilhame_ks_conta_coca_fanta_sprite_ks():
    v = _vasilhames()["KS"]
    # 5 + 2 + 3 engradados de 24 = 240 garrafas, mais 5 garrafas soltas de Sprite KS.
    assert (v["por_tipo"], v["garrafas"]) == ({"CX": 10, "UN": 5}, 245)
    assert core.texto_vasilhame(v) == ("Vasilhame KS que volta (245 garrafas)", "10 CX + 5 UN")


def test_vasilhame_refri_2l_casco_de_12():
    v = _vasilhames()["Refri 2L"]
    # Coca 4 FD + Coca Zero 2 FD + Fanta 1 FD, de 6 garrafas = 42 garrafas
    # = 3 cascos de 12 + 6 garrafas soltas.
    assert core.texto_vasilhame(v) == ("Vasilhame Refri 2L que volta (42 garrafas)", "3 CX + 6 UN")


def test_vasilhame_refri_2l_conta_exata_e_unidades():
    cadastro = {"20": "COCA COLA 2L RET FD 6X1", "23": "COCA COLA 2L RET UN"}
    itens = [{"ref": "20", "nome": "", "qtd": 4.0}]
    v = core.conta_vasilhames(itens, _por_ref(cadastro), REGRAS)[0]
    assert core.texto_vasilhame(v) == ("Vasilhame Refri 2L que volta (24 garrafas)", "2 CX")
    itens = [{"ref": "23", "nome": "", "qtd": 5.0}]
    v = core.conta_vasilhames(itens, _por_ref(cadastro), REGRAS)[0]
    assert core.texto_vasilhame(v) == ("Vasilhame Refri 2L que volta (5 garrafas)", "5 UN")


def test_vasilhame_300ml_junta_guarana_e_cerveja_litrinho():
    v = _vasilhames()["300ML"]
    # Guaraná: 7 caixas de 24 + 3 soltas = 171; mais a caixa de 23 da cerveja Antarctica 300ML
    # (mesmo vasilhame) = 194 garrafas = 8 cascos de 24 + 2 soltas.
    assert core.texto_vasilhame(v) == ("Vasilhame 300ML que volta (194 garrafas)", "8 CX + 2 UN")


def test_vasilhames_na_ordem_do_mapa():
    assert [v["nome"] for v in core.conta_vasilhames(ITENS_RET, _por_ref(CADASTRO_RET), REGRAS)] == [
        "Refri 2L", "KS", "300ML"
    ]


def test_sem_retornavel_nao_tem_vasilhame():
    cadastro = {"1": "COCA COLA 2L FD 6X1", "2": "SPRITE 350ML FD 12X1"}  # 2L descartável não volta
    itens = [{"ref": "1", "nome": "", "qtd": 4.0}, {"ref": "2", "nome": "", "qtd": 3.0}]
    assert core.conta_vasilhames(itens, _por_ref(cadastro), REGRAS) == []


def test_vasilhame_sem_tamanho_de_caixa_gera_aviso():
    itens = [{"ref": "99", "nome": "COCA COLA KS 290ML RET CX", "qtd": 2.0}]
    v = core.conta_vasilhames(itens, {}, REGRAS)[0]
    assert v["sem_tamanho"] == ["Coca Cola KS 290ML RET"]
    assert v["garrafas"] == 0


def test_heineken_e_amstel_litrao_em_linhas_proprias():
    cadastro = {
        "1": "CERV SKOL 600ML RET CX 24X1",
        "2": "CERV AMSTEL 600ML RET. CX 24X1",
        "3": "CERV HEINEKEN 600ML CX 24X1",
        "4": "CERV SKOL LITRÃO 1L RET. CX 12X1",
        "5": "CERV AMSTEL LITRÃO 1L RET. CX 12X1",
    }
    itens = [{"ref": r, "nome": "", "qtd": q} for r, q in (("1", 3.0), ("2", 2.0), ("3", 4.0), ("4", 1.0), ("5", 2.0))]
    vas = core.conta_vasilhames(itens, _por_ref(cadastro), REGRAS)
    assert [core.texto_vasilhame(v) for v in vas] == [
        ("Vasilhame 600ML que volta (120 garrafas)", "5 CX"),  # Skol + Amstel
        ("Vasilhame Heineken 600ML que volta (96 garrafas)", "4 CX"),
        ("Vasilhame Litrão 1L que volta (12 garrafas)", "1 CX"),
        ("Vasilhame Litrão Amstel e Glacial que volta (24 garrafas)", "2 CX"),
    ]


def test_le_historico(tmp_path):
    import datetime

    pasta = str(tmp_path)
    assert core.le_historico(pasta) == []  # ainda não tem histórico
    dia1 = datetime.datetime(2026, 11, 25, 7, 42)
    dia2 = datetime.datetime(2026, 11, 26, 7, 35)
    core.registra_historico(pasta, "Carga A.xlsx", "Palmeiras", "25/11/2026", 48, 312.0, 312.0, True, agora=dia1)
    core.registra_historico(pasta, "Carga B.xlsx", "Grupo A", "26/11/2026", 55, 270.0, 271.0, False, agora=dia2)
    folhas = core.le_historico(pasta)
    assert [f["Mapa"] for f in folhas] == ["Palmeiras", "Grupo A"]  # ordem cronológica
    assert folhas[0]["Gerado em"] == dia1
    assert folhas[1]["Conferência"] == "NÃO BATEU"
    assert folhas[1]["caminho"] == os.path.join(pasta, "Carga B.xlsx")


def test_vasilhame_de_destilados():
    sim = [
        "CACHAÇA 51 965ML", "CACHACA 51 OURO 965ML", "CACHAÇA 51 SELEÇÃO 965ML",
        "CACHAÇA VELHO BARREIRO 910ML", "AGUARDENTE VILLA VELHA CARVALHO 965ML",
        "CACHAÇA 61 970ML RET.", "VODKA MOSCOWITA RET. 965ML", "CACHAÇA JAMEL 965ml",
        "RECORD CANA E MEL 900ML", "RECORD CANELINHA 900ML", "RECORD FERNET 960ML", "RECORD COCO 960ML",
    ]
    nao = [
        "COROTE RECORD AMENDOIM 500ML", "VODKA RECORD LIMAO 500ML", "GROSELHA RECORD 500ML",
        "51 ICE BALADA 275ML", "VODKA SMIRNOFF 998ML",
    ]
    for nome in sim:
        assert core.tipo_vasilhame(nome, REGRAS) == "Destilados", nome
    for nome in nao:
        assert core.tipo_vasilhame(nome, REGRAS) is None, nome


def test_destilados_casco_de_12_garrafas():
    cadastro = {"1": "CACHAÇA 51 965ML UN", "2": "RECORD FERNET 960ML CX 6X1"}
    # 12 garrafas soltas de 51 = 1 casco cheio; 3 caixas de 6 de Record = 18 garrafas.
    itens = [{"ref": "1", "nome": "", "qtd": 12.0}, {"ref": "2", "nome": "", "qtd": 3.0}]
    v = core.conta_vasilhames(itens, _por_ref(cadastro), REGRAS)[0]
    assert core.texto_vasilhame(v) == ("Vasilhame Destilados que volta (30 garrafas)", "2 CX + 6 UN")


def test_guarana_300ml_casco_de_24_garrafas():
    cadastro = {"1": "GUARANA ANTARCTICA 300ML RET UN", "2": "GUARANA ANTARCTICA 300ML RET CX 12X1"}
    # 30 garrafas soltas + 1 caixa de 12 = 42 garrafas = 1 casco de 24 + 18 soltas.
    itens = [{"ref": "1", "nome": "", "qtd": 30.0}, {"ref": "2", "nome": "", "qtd": 1.0}]
    v = core.conta_vasilhames(itens, _por_ref(cadastro), REGRAS)[0]
    assert core.texto_vasilhame(v) == ("Vasilhame 300ML que volta (42 garrafas)", "1 CX + 18 UN")


def test_cerveja_300ml_casco_de_24_garrafas():
    cadastro = {
        "1": "CERV SKOL 300ML RET. CX 23X1",
        "2": "CERV ORIGINAL LITRINHO 300ML CX 23X1",
        "3": "CERV BRAHMA CHOPP 300ML RET. UN",
    }
    # 1 caixa de 23 + 1 caixa de 23 + 2 soltas = 48 garrafas = 2 cascos de 24.
    itens = [{"ref": "1", "nome": "", "qtd": 1.0}, {"ref": "2", "nome": "", "qtd": 1.0}, {"ref": "3", "nome": "", "qtd": 2.0}]
    v = core.conta_vasilhames(itens, _por_ref(cadastro), REGRAS)[0]
    assert core.texto_vasilhame(v) == ("Vasilhame 300ML que volta (48 garrafas)", "2 CX")


def test_item_fora_do_mapa_nao_cria_secao_repetida(tmp_path):
    # Caso real: LATAS termina em 32.502 no mapa e 200ML começa em 33. Uma lata que não
    # está no mapa ia para 33.002, depois do primeiro item de 200ML, e a folha saía com
    # dois títulos "LATAS".
    from openpyxl import load_workbook

    pasta = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    ordem_mapa = core.le_ordem_mapa(os.path.join(pasta, "mapa_ordem.csv"))
    cadastro = {
        "1": "COCA COLA 350ML FD 12X1",       # LATAS, no mapa
        "2": "FANTA MORANGO 350ML FD 12X1",   # LATAS, fora do mapa
        "3": "COCA COLA 200ML FD 12X1",       # 200ML, no mapa
        "4": "SPRITE 200ML FD 12X1",          # 200ML, no mapa
        "5": "GUARANA NOVO 200ML FD 12X1",    # 200ML, fora do mapa
        "6": "AGUA MINALICE S/ GÁS 510ML FD 12X1",  # ÁGUAS, no mapa
    }
    itens = [{"ref": r, "nome": "", "qtd": 1.0} for r in cadastro]
    linhas, _, _, fora = linha_de(itens, cadastro, ordem="mapa", ordem_mapa=ordem_mapa)
    assert sorted(fora) == ["Fanta Morango 350ML", "Guarana Novo 200ML"]

    # Cada seção aparece num bloco só, na ordem do mapa, com o item novo no fim dela.
    assert [(l[0], l[5]) for l in linhas] == [
        ("Coca Cola 350ML", "LATAS"),
        ("Fanta Morango 350ML", "LATAS"),
        ("Coca Cola 200ML", "200ML"),
        ("Sprite 200ML", "200ML"),
        ("Guarana Novo 200ML", "200ML"),
        ("Agua Minalice S/ Gás 510ML", "AGUAS"),
    ]
    _, _, final = core.escreve_xlsx(linhas, str(tmp_path / "Carga.xlsx"), "26/11/2026", "A", 6.0)
    col_a = [c.value for c in load_workbook(final).active["A"]]
    for titulo in ("LATAS", "200ML", "ÁGUAS"):
        assert col_a.count(titulo) == 1, titulo


def test_600ml_casco_de_24_e_litrao_casco_de_12():
    cadastro = {
        "1": "CERV SKOL 600ML RET UN",
        "2": "CERV HEINEKEN 600ML CX 12X1",
        "3": "CERV BRAHMA LITRÃO 1L RET. UN",
        "4": "CERV AMSTEL LITRÃO 1L RET. CX 6X1",
    }
    itens = [{"ref": r, "nome": "", "qtd": q} for r, q in (("1", 30.0), ("2", 4.0), ("3", 13.0), ("4", 5.0))]
    assert [core.texto_vasilhame(v) for v in core.conta_vasilhames(itens, _por_ref(cadastro), REGRAS)] == [
        ("Vasilhame 600ML que volta (30 garrafas)", "1 CX + 6 UN"),     # 30 = 24 + 6
        ("Vasilhame Heineken 600ML que volta (48 garrafas)", "2 CX"),           # 4 x 12 = 48 = 2 x 24
        ("Vasilhame Litrão 1L que volta (13 garrafas)", "1 CX + 1 UN"),         # 13 = 12 + 1
        ("Vasilhame Litrão Amstel e Glacial que volta (30 garrafas)", "2 CX + 6 UN"),  # 5 x 6 = 30 = 2 x 12 + 6
    ]


def test_ks_casco_de_24_e_meia_caixa():
    cadastro = {"1": "COCA COLA KS 290ML RET CX 24X1", "2": "FANTA LARANJA KS 290ML RET UN"}
    # Meia caixa = 12 garrafas: não completa um casco, sai como 12 UN.
    itens = [{"ref": "2", "nome": "", "qtd": 12.0}]
    v = core.conta_vasilhames(itens, _por_ref(cadastro), REGRAS)[0]
    assert core.texto_vasilhame(v) == ("Vasilhame KS que volta (12 garrafas)", "12 UN")
    # 3 caixas + meia caixa = 84 garrafas = 3 cascos + 12 soltas.
    itens = [{"ref": "1", "nome": "", "qtd": 3.0}, {"ref": "2", "nome": "", "qtd": 12.0}]
    v = core.conta_vasilhames(itens, _por_ref(cadastro), REGRAS)[0]
    assert core.texto_vasilhame(v) == ("Vasilhame KS que volta (84 garrafas)", "3 CX + 12 UN")
    # Duas meias caixas (de clientes diferentes) fecham um casco.
    itens = [{"ref": "2", "nome": "", "qtd": 24.0}]
    v = core.conta_vasilhames(itens, _por_ref(cadastro), REGRAS)[0]
    assert core.texto_vasilhame(v) == ("Vasilhame KS que volta (24 garrafas)", "1 CX")


def _folha_com_vasilhames(tmp_path, itens, cadastro, total):
    from openpyxl import load_workbook

    pasta = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    ordem_mapa = core.le_ordem_mapa(os.path.join(pasta, "mapa_ordem.csv"))
    linhas, *_ = linha_de(itens, cadastro, ordem="mapa", ordem_mapa=ordem_mapa)
    vas = core.conta_vasilhames(itens, _por_ref(cadastro), REGRAS)
    _, _, final = core.escreve_xlsx(linhas, str(tmp_path / "Carga.xlsx"), "26/11/2026", "A", total, vasilhames=vas)
    return load_workbook(final).active


def test_vasilhames_ficam_no_fim_da_folha_abaixo_do_total(tmp_path):
    cadastro = dict(CADASTRO_RET, **{
        "50": "CERV SKOL 600ML RET CX 24X1",
        "51": "CACHAÇA 29 600ML RET UN",
        "60": "CERV SKOL LITRÃO 1L RET. CX 12X1",
        "70": "CACHAÇA 51 965ML UN",
        "80": "VODKA SMIRNOFF 998ML UN",
    })
    extra = [("50", 3.0), ("51", 6.0), ("60", 2.0), ("70", 2.0), ("80", 1.0)]
    itens = ITENS_RET + [{"ref": r, "nome": "", "qtd": q} for r, q in extra]
    total = sum(i["qtd"] for i in itens)
    ws = _folha_com_vasilhames(tmp_path, itens, cadastro, total)
    col_a = [c.value for c in ws["A"]]

    i_total = col_a.index("TOTAL")
    # Depois do TOTAL: o título e as linhas dos vasilhames, na ordem do mapa.
    assert col_a[i_total + 1:] == [
        "VASILHAMES QUE DEVEM VOLTAR",
        "Vasilhame Refri 2L que volta (42 garrafas)",
        "Vasilhame KS que volta (245 garrafas)",
        "Vasilhame 300ML que volta (194 garrafas)",
        "Vasilhame 600ML que volta (78 garrafas)",
        "Vasilhame Litrão 1L que volta (24 garrafas)",
        "Vasilhame Destilados que volta (2 garrafas)",
    ]
    # Nenhuma linha de vasilhame no meio das seções.
    assert not any(str(v).startswith("Vasilhame") for v in col_a[:i_total])
    linha_total = i_total + 1
    assert ws.cell(row=linha_total + 2, column=2).value == "3 CX + 6 UN"
    assert ws.cell(row=linha_total + 2, column=3).value == "☐"
    # O TOTAL soma só os produtos (as linhas de vasilhame ficam abaixo dele).
    assert ws.cell(row=linha_total, column=2).value == f"=SUM(D2:E{linha_total - 1})"
    numeros = [ws.cell(row=r, column=c).value for r in range(2, linha_total) for c in (4, 5)]
    assert sum(n for n in numeros if isinstance(n, (int, float))) == total
    for r in range(linha_total + 1, ws.max_row + 1):
        assert ws.cell(row=r, column=4).value is None
    # O bloco entra na impressão.
    assert ws.print_area.endswith(f"$A$1:$C${ws.max_row}")


def test_sem_vasilhame_a_folha_termina_no_total(tmp_path):
    cadastro = {"1": "COCA COLA 600ML FD 12X1"}
    ws = _folha_com_vasilhames(tmp_path, [{"ref": "1", "nome": "", "qtd": 3.0}], cadastro, 3.0)
    assert ws.cell(row=ws.max_row, column=1).value == "TOTAL"
    assert "VASILHAMES QUE DEVEM VOLTAR" not in [c.value for c in ws["A"]]



def test_litrao_amstel_e_glacial_voltam_juntos():
    cadastro = {
        "1": "CERV SKOL LITRÃO 1L RET. CX 12X1",
        "2": "CERV AMSTEL LITRÃO 1L RET. CX 12X1",
        "3": "CERV GLACIAL LITRÃO 1L RET. UN",
    }
    itens = [{"ref": r, "nome": "", "qtd": q} for r, q in (("1", 2.0), ("2", 1.0), ("3", 15.0))]
    assert [core.texto_vasilhame(v) for v in core.conta_vasilhames(itens, _por_ref(cadastro), REGRAS)] == [
        ("Vasilhame Litrão 1L que volta (24 garrafas)", "2 CX"),
        # Amstel 12 + Glacial 15 = 27 garrafas = 2 cascos de 12 + 3 soltas.
        ("Vasilhame Litrão Amstel e Glacial que volta (27 garrafas)", "2 CX + 3 UN"),
    ]


def test_coca_1l_ret_casco_de_12_e_coca_ns_200ml_casco_de_24():
    assert core.tipo_vasilhame("COCA COLA 1L RET", REGRAS) == "Coca 1L"
    assert core.tipo_vasilhame("COCA COLA NS 200ML RET", REGRAS) == "Coca NS 200ML"
    assert core.tipo_vasilhame("COCA COLA 1L", REGRAS) is None  # 1L descartável não volta
    assert core.tipo_vasilhame("COCA COLA 200ML", REGRAS) is None  # 200ML descartável não volta
    cadastro = {
        "1": "COCA COLA 2L RET FD 6X1",
        "2": "COCA COLA 1L RET FD 6X1",
        "3": "COCA COLA NS 200ML RET CX 24X1",
        "4": "COCA COLA NS 200ML RET UN",
        "5": "COCA COLA KS 290ML RET CX 24X1",
    }
    itens = [{"ref": r, "nome": "", "qtd": q} for r, q in (("1", 2.0), ("2", 3.0), ("3", 1.0), ("4", 6.0), ("5", 1.0))]
    # Na ordem do mapa: 2L, 1L, NS, KS.
    assert [core.texto_vasilhame(v) for v in core.conta_vasilhames(itens, _por_ref(cadastro), REGRAS)] == [
        ("Vasilhame Refri 2L que volta (12 garrafas)", "1 CX"),
        ("Vasilhame Coca 1L que volta (18 garrafas)", "1 CX + 6 UN"),      # 3 x 6 = 18 = 12 + 6
        ("Vasilhame Coca NS 200ML que volta (30 garrafas)", "1 CX + 6 UN"),  # 24 + 6 = 30
        ("Vasilhame KS que volta (24 garrafas)", "1 CX"),
    ]


def _csv(tmp_path, texto, nome="vasilhames.csv"):
    caminho = tmp_path / nome
    caminho.write_text(texto, encoding="utf-8")
    return str(caminho)


def test_le_vasilhames_com_ponto_e_virgula_e_vasilhame_vazio(tmp_path):
    # O Excel em português salva CSV com ';'. Vasilhame vazio = produto sem vasilhame.
    regras = core.le_vasilhames(_csv(tmp_path, (
        "produto;vasilhame;garrafas_por_casco\n"
        "COCA COLA KS 290ML RET;KS;24\n"
        "CACHAÇA 51 965ML;Destilados;12\n"
        "FANTA UVA 2L RET;;\n"
    )))
    assert regras["ordem"] == ["KS", "Destilados"]
    assert regras["casco"] == {"KS": 24, "Destilados": 12}
    assert core.tipo_vasilhame("COCA COLA KS 290ML RET", regras) == "KS"
    assert core.tipo_vasilhame("CACHACA 51 965ML", regras) == "Destilados"  # sem acento também acha
    assert core.tipo_vasilhame("FANTA UVA 2L RET", regras) is None


def test_le_vasilhames_avisa_erro_de_digitacao(tmp_path):
    import pytest

    with pytest.raises(RuntimeError, match="linha 2 .*garrafas_por_casco"):
        core.le_vasilhames(_csv(tmp_path, "produto,vasilhame,garrafas_por_casco\nCOCA COLA KS 290ML RET,KS,doze\n"))
    with pytest.raises(RuntimeError, match="linha 3 .*mesmo número"):
        core.le_vasilhames(_csv(tmp_path, (
            "produto,vasilhame,garrafas_por_casco\n"
            "COCA COLA KS 290ML RET,KS,24\n"
            "SPRITE KS 290ML RET,KS,12\n"
        )))
    with pytest.raises(RuntimeError, match="precisa das colunas"):
        core.le_vasilhames(_csv(tmp_path, "nome,casco\nCOCA,24\n"))


def test_aviso_de_retornavel_que_nao_esta_no_vasilhames_csv():
    cadastro = {
        "1": "COCA COLA KS 290ML RET CX 24X1",       # está no vasilhames.csv
        "2": "FANTA GUARANA 2L RET FD 6X1",          # RET, mas não está: avisa
        "3": "CERV BOHEMIA LITRINHO 300ML CX 24X1",  # LITRINHO, não está: avisa
        "4": "COCA COLA 600ML FD 12X1",              # descartável: não avisa
    }
    itens = [{"ref": r, "nome": "", "qtd": 1.0} for r in cadastro]
    assert core.retornaveis_sem_vasilhame(itens, _por_ref(cadastro), REGRAS) == [
        "Cerv Bohemia Litrinho 300ML",
        "Fanta Guarana 2L RET",
    ]


def test_retornavel_com_vasilhame_vazio_nao_gera_aviso(tmp_path):
    regras = core.le_vasilhames(_csv(tmp_path, "produto,vasilhame,garrafas_por_casco\nFANTA GUARANA 2L RET,,\n"))
    cadastro = {"2": "FANTA GUARANA 2L RET FD 6X1"}
    itens = [{"ref": "2", "nome": "", "qtd": 1.0}]
    assert core.retornaveis_sem_vasilhame(itens, _por_ref(cadastro), regras) == []
    assert core.conta_vasilhames(itens, _por_ref(cadastro), regras) == []


def test_todo_retornavel_do_mapa_esta_no_vasilhames_csv():
    # Proteção: se alguém tirar uma linha do vasilhames.csv por engano, este teste avisa.
    import csv

    with open(os.path.join(PASTA_REPO, "mapa_ordem.csv"), encoding="utf-8-sig") as f:
        bases = [r["base_cadastro"] for r in csv.DictReader(f)]
    faltando = [
        b for b in bases
        if core.RE_PARECE_RETORNAVEL.search(core._chave_vasilhame(b))
        and core._chave_vasilhame(b) not in REGRAS["produtos"]
    ]
    assert faltando == []


def test_processar_usa_vasilhames_csv_ao_lado_e_avisa_esquecido(tmp_path, monkeypatch):
    from openpyxl import Workbook, load_workbook

    wb = Workbook()
    wb.active.append(["referencia", "nome"])
    wb.active.append(["1", "COCA COLA KS 290ML RET CX 24X1"])
    wb.active.append(["2", "FANTA GUARANA 2L RET FD 6X1"])
    cadastro = str(tmp_path / "relatorio_Lista_de_produtos.xlsx")
    wb.save(cadastro)
    itens = [{"ref": "1", "nome": "", "qtd": 2.0}, {"ref": "2", "nome": "", "qtd": 1.0}]
    monkeypatch.setattr(core, "le_pdf", lambda pdf: (itens, 3.0, "04/12/2026", None))
    # Um vasilhames.csv editado (aqui o KS com casco de 12, só para o teste) tem prioridade.
    editado = _csv(tmp_path, "produto,vasilhame,garrafas_por_casco\nCOCA COLA KS 290ML RET,KS,12\n")
    r = core.processar(str(tmp_path / "MAPA_A_2026_12_04.pdf"), cadastro=cadastro, vasilhames_csv=editado)
    assert [core.texto_vasilhame(v) for v in r["vasilhames"]] == [("Vasilhame KS que volta (48 garrafas)", "4 CX")]
    assert r["ret_sem_vasilhame"] == ["Fanta Guarana 2L RET"]
    assert r["sem_vasilhames_csv"] is False
    col_a = [c.value for c in load_workbook(r["saida"]).active["A"]]
    assert "Vasilhame KS que volta (48 garrafas)" in col_a

    # Sem vasilhames.csv nenhum: a folha sai sem o bloco, e a tela avisa.
    monkeypatch.setattr(core, "acha_vasilhames_csv", lambda: None)
    r = core.processar(str(tmp_path / "MAPA_A_2026_12_04.pdf"), cadastro=cadastro)
    assert r["sem_vasilhames_csv"] is True and r["vasilhames"] == []


def test_fonte_10_em_toda_a_folha(tmp_path):
    from openpyxl import load_workbook

    def gera(n_itens, nome):
        cadastro = {str(i): f"PRODUTO TESTE {i} 600ML FD 12X1" for i in range(n_itens)}
        itens = [{"ref": r, "nome": "", "qtd": 1.0} for r in cadastro]
        linhas, *_ = linha_de(itens, cadastro)
        por_pagina, aviso, final = core.escreve_xlsx(linhas, str(tmp_path / nome), "04/12/2026", "A", float(n_itens))
        ws = load_workbook(final).active
        tamanhos = {ws.cell(row=r, column=c).font.size for r in range(1, ws.max_row + 1) for c in (1, 2)}
        alturas = {ws.row_dimensions[r].height for r in range(1, ws.max_row + 1)}
        return tamanhos, alturas, aviso

    # Poucos itens: fonte 10, linhas mais altas, sem aviso.
    tamanhos, alturas, aviso = gera(10, "poucos.xlsx")
    assert tamanhos == {10} and min(alturas) >= core.ALTURA_MIN_LINHA and not aviso
    # Muitos itens: continua 10 (não diminui), a linha não fica baixa demais e a tela avisa.
    tamanhos, alturas, aviso = gera(150, "muitos.xlsx")
    assert tamanhos == {10} and min(alturas) == core.ALTURA_MIN_LINHA and aviso


# ---- Tela de vasilhames: ler, gravar e inserir linhas no vasilhames.csv ----
def test_salva_e_le_vasilhames_de_volta(tmp_path):
    linhas = core.le_linhas_vasilhames(os.path.join(PASTA_REPO, "vasilhames.csv"))
    destino = str(tmp_path / "vasilhames.csv")
    core.salva_vasilhames(destino, linhas)
    assert core.le_linhas_vasilhames(destino) == linhas
    assert core.le_vasilhames(destino) == REGRAS


def test_salva_vasilhames_recusa_erro_sem_gravar(tmp_path):
    destino = tmp_path / "vasilhames.csv"
    destino.write_text("produto,vasilhame,garrafas_por_casco\nA RET,X,12\n", encoding="utf-8")
    ruins = [
        [{"produto": "A RET", "vasilhame": "X", "garrafas_por_casco": "12"},
         {"produto": "a  ret", "vasilhame": "X", "garrafas_por_casco": "12"}],  # repetido
        [{"produto": "A RET", "vasilhame": "X", "garrafas_por_casco": "12"},
         {"produto": "B RET", "vasilhame": "X", "garrafas_por_casco": "24"}],  # casco diferente
        [{"produto": "A RET", "vasilhame": "X", "garrafas_por_casco": "zero"}],
    ]
    for linhas in ruins:
        with pytest.raises(RuntimeError):
            core.salva_vasilhames(str(destino), linhas)
    assert destino.read_text(encoding="utf-8") == "produto,vasilhame,garrafas_por_casco\nA RET,X,12\n"


def test_sem_vasilhame_grava_casco_vazio(tmp_path):
    destino = str(tmp_path / "v.csv")
    core.salva_vasilhames(destino, [{"produto": "SODA RET", "vasilhame": "", "garrafas_por_casco": "12"}])
    assert core.le_linhas_vasilhames(destino) == [{"produto": "SODA RET", "vasilhame": "", "garrafas_por_casco": ""}]
    assert core.le_vasilhames(destino)["produtos"] == {"SODA RET": None}


def test_insere_linha_no_fim_do_grupo_do_vasilhame():
    linhas = [
        {"produto": "A", "vasilhame": "X", "garrafas_por_casco": "12"},
        {"produto": "B", "vasilhame": "Y", "garrafas_por_casco": "24"},
        {"produto": "C", "vasilhame": "X", "garrafas_por_casco": "12"},
        {"produto": "D", "vasilhame": "Z", "garrafas_por_casco": "6"},
    ]
    nova = {"produto": "E", "vasilhame": "X", "garrafas_por_casco": "12"}
    assert [r["produto"] for r in core.insere_linha_vasilhame(linhas, nova)] == ["A", "B", "C", "E", "D"]
    nova = {"produto": "F", "vasilhame": "Novo", "garrafas_por_casco": "12"}
    assert [r["produto"] for r in core.insere_linha_vasilhame(linhas, nova)][-1] == "F"
    assert len(linhas) == 4  # não mexe na lista original


# ---- Aba Produtos: ajustes do cadastro (cadastro_ajustes.csv) ----
def test_ajustes_novo_alterado_excluido():
    sistema = {"1": "COCA COLA 600ML FD 12X1", "2": "FANTA UVA 600ML FD 12X1", "3": "SPRITE 350ML FD 12X1"}
    ajustes = {"2": "FANTA UVA 600ML CX 24X1", "3": "", "9": "GUARANA KS 290ML RET CX 24X1"}
    nomes = core.aplica_ajustes(sistema, ajustes)
    assert nomes == {"1": "COCA COLA 600ML FD 12X1", "2": "FANTA UVA 600ML CX 24X1", "9": "GUARANA KS 290ML RET CX 24X1"}
    assert sistema["3"] == "SPRITE 350ML FD 12X1"  # não mexe no original
    sit = {r: core.situacao_produto(r, sistema, ajustes) for r in ("1", "2", "3", "9")}
    assert sit == {"1": "Sistema", "2": "Alterado", "3": "Excluído", "9": "Novo"}
    por_ref, variantes = core.monta_cadastro(nomes)
    assert por_ref["9"] == ("GUARANA KS 290ML RET", "CX", 24)
    assert core.texto_embalagem("SPRITE 350ML FD 12X1") == "FD 12"
    assert core.texto_embalagem("PRODUTO SEM EMBALAGEM") == ""


def test_ajustes_gravar_e_ler(tmp_path):
    caminho = str(tmp_path / "ajustes.csv")
    assert core.le_ajustes_cadastro(caminho) == {}  # sem arquivo = sem ajustes
    ajustes = {"2": "FANTA UVA 600ML CX 24X1", "3": "", "9": "CACHAÇA NOVA 965ML CX 12X1"}
    core.salva_ajustes_cadastro(ajustes, caminho)
    assert core.le_ajustes_cadastro(caminho) == ajustes


def test_processar_usa_os_ajustes(tmp_path, monkeypatch):
    core.salva_ajustes_cadastro(
        {"1": "COCA COLA 600ML CX 6X1"}, str(tmp_path / core.NOME_AJUSTES)
    )
    r = _processar_com_pdf_falso(tmp_path, monkeypatch)
    assert r["ajustes_cadastro"] == 1
    assert r["nao_cadastrados"] == []
    from openpyxl import load_workbook

    ws = load_workbook(r["saida"]).active
    textos = [ws.cell(row=i, column=2).value for i in range(1, ws.max_row + 1)]
    assert any("C/6" in str(t) or "CX" in str(t) for t in textos)


def test_produto_excluido_vira_fora_do_cadastro(tmp_path, monkeypatch):
    core.salva_ajustes_cadastro({"1": ""}, str(tmp_path / core.NOME_AJUSTES))
    r = _processar_com_pdf_falso(tmp_path, monkeypatch)
    assert r["nao_cadastrados_ref"] == [("1", "COCA COLA 600ML FD 12X1")]


# ---- Comentário por folha no histórico ----
def _hist_com_duas(tmp_path):
    for i, mapa in enumerate(("Palmeiras", "Grupo A")):
        core.registra_historico(
            str(tmp_path), str(tmp_path / f"Carga {mapa}.xlsx"), mapa, "25/11/2026", 10, 100, 100, True,
            agora=datetime.datetime(2026, 11, 25, 8 + i, 0),
        )


def test_comentario_grava_e_le(tmp_path):
    _hist_com_duas(tmp_path)
    f = core.le_historico(str(tmp_path))
    assert [x["linha"] for x in f] == [2, 3] and f[1]["Comentário"] is None
    core.salva_comentario(str(tmp_path), 3, "Carga Grupo A.xlsx", "Faltou 2 CX de Skol\nMotorista João")
    f = core.le_historico(str(tmp_path))
    assert f[1]["Comentário"] == "Faltou 2 CX de Skol\nMotorista João" and f[0]["Comentário"] is None
    core.salva_comentario(str(tmp_path), 3, "Carga Grupo A.xlsx", "   ")  # apagar
    assert core.le_historico(str(tmp_path))[1]["Comentário"] is None


def test_comentario_recusa_linha_de_outra_folha(tmp_path):
    _hist_com_duas(tmp_path)
    with pytest.raises(RuntimeError):
        core.salva_comentario(str(tmp_path), 2, "Carga Grupo A.xlsx", "errado")


def test_historico_antigo_ganha_coluna_comentario(tmp_path):
    from openpyxl import Workbook, load_workbook

    wb = Workbook()
    ws = wb.active
    ws.append(core.CABECALHO_HISTORICO[:-1])  # como era antes: sem Comentário
    ws.append([datetime.datetime(2026, 11, 20, 8), "20/11/2026", "Velho", 5, 50, 50, "OK", "Carga Velho.xlsx"])
    wb.save(tmp_path / core.NOME_HISTORICO)
    assert core.le_historico(str(tmp_path))[0]["Comentário"] is None
    core.salva_comentario(str(tmp_path), 2, "Carga Velho.xlsx", "ok")
    core.registra_historico(str(tmp_path), str(tmp_path / "Carga Novo.xlsx"), "Novo", "", 1, 1, 1, True)
    ws = load_workbook(tmp_path / core.NOME_HISTORICO).active
    assert ws.cell(row=1, column=9).value == "Comentário"
    assert [x["Comentário"] for x in core.le_historico(str(tmp_path))] == ["ok", None]


def test_pasta_padrao_em_documentos():
    p = core.pasta_folhas_padrao()
    assert os.path.basename(p) == "Folhas de Carga"


# ---- Pasta compartilhada ----
def test_trava_impede_dois_ao_mesmo_tempo(tmp_path):
    arq = str(tmp_path / "x.csv")
    with core.trava(arq):
        assert os.path.exists(arq + ".trava")
        with pytest.raises(RuntimeError, match="Outra pessoa"):
            with core.trava(arq, espera=0.5):
                pass
    assert not os.path.exists(arq + ".trava")  # soltou
    with core.trava(arq):  # dá para travar de novo
        pass


def test_trava_esquecida_e_ignorada(tmp_path):
    arq = str(tmp_path / "x.csv")
    open(arq + ".trava", "w").close()
    velho = time.time() - 600
    os.utime(arq + ".trava", (velho, velho))
    with core.trava(arq, espera=0.5):
        pass


def test_vasilhames_mudou_enquanto_estava_aberto(tmp_path):
    arq = str(tmp_path / "vasilhames.csv")
    core.salva_vasilhames(arq, [{"produto": "A RET", "vasilhame": "X", "garrafas_por_casco": "12"}])
    marca = core.marca_arquivo(arq)
    os.utime(arq, (marca + 5, marca + 5))  # outra pessoa gravou depois
    with pytest.raises(core.ArquivoMudou):
        core.salva_vasilhames(arq, [{"produto": "B RET", "vasilhame": "X", "garrafas_por_casco": "12"}], marca)
    assert core.le_linhas_vasilhames(arq)[0]["produto"] == "A RET"
    core.salva_vasilhames(arq, [{"produto": "B RET", "vasilhame": "X", "garrafas_por_casco": "12"}], marca + 5)


def test_ajustes_de_duas_pessoas_nao_se_apagam(tmp_path):
    arq = str(tmp_path / "aj.csv")
    core.altera_ajustes_cadastro({"1": "PRODUTO UM 600ML FD 12X1"}, arq)  # pessoa A
    core.altera_ajustes_cadastro({"2": ""}, arq)  # pessoa B, com a tela aberta antes da mudança de A
    assert core.le_ajustes_cadastro(arq) == {"1": "PRODUTO UM 600ML FD 12X1", "2": ""}
    assert core.altera_ajustes_cadastro({"1": None}, arq) == {"2": ""}  # desfazer


def test_pasta_compartilhada_muda_onde_os_arquivos_ficam(tmp_path):
    try:
        core.definir_pasta_dados(str(tmp_path))
        assert core.caminho_vasilhames_editavel() == str(tmp_path / "vasilhames.csv")
        assert core.caminho_ajustes_cadastro() == str(tmp_path / core.NOME_AJUSTES)
        assert core.acha_cadastro_compartilhado() is None
        (tmp_path / "relatorio_Lista_de_produtos_1.xlsx").write_bytes(b"")
        assert core.acha_cadastro_compartilhado() == str(tmp_path / "relatorio_Lista_de_produtos_1.xlsx")
    finally:
        core.definir_pasta_dados(None)
    assert core.caminho_vasilhames_editavel() == os.path.join(core.pasta_do_app(), "vasilhames.csv")
