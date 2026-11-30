"""Converte um PDF em Excel mantendo o layout de cada página.

Todas as páginas ficam numa aba só, uma embaixo da outra (com quebra
de página entre elas para a impressão). As posições do PDF definem a
grade de linhas e colunas; faixas coloridas viram cores de célula, fotos ficam no mesmo
lugar e os textos mantêm fonte, tamanho, cor e negrito. Preços viram
números de verdade, formatados como no PDF, para poderem ser editados
e recalculados.
"""

import bisect
import io
import math
import re

import pymupdf
from openpyxl import Workbook
from openpyxl.drawing.image import Image as ExcelImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break
from openpyxl.worksheet.properties import PageSetupProperties

from colunas_pdf import segmentos_do_span

PT_PARA_PX = 96 / 72
TOLERANCIA_X = 2.0  # pontos: bordas mais próximas que isso viram uma só
TOLERANCIA_Y = 1.0
# O Excel arredonda alturas de linha e larguras de coluna para pixels
# inteiros (1 px = 0,75 pt). A grade usa só múltiplos disso, para que
# nada encolha no arredondamento (com muitas linhas finas, a perda
# somada cortava os textos na altura).
PASSO_PT = 0.75
MARGEM_PAGINA_PT = 6  # branco mantido acima e abaixo do conteúdo de cada página

PRECO_COMPLETO = re.compile(r"(R\$\s*)?(?:\d{1,3}(?:\.\d{3})+|\d+),\d{2}")


# ----------------------------------------------------------
# Leitura da página
# ----------------------------------------------------------

def _cor_hex(cor):
    if isinstance(cor, int):
        r, g, b = (cor >> 16) & 255, (cor >> 8) & 255, cor & 255
    else:
        r, g, b = (max(0, min(255, round(c * 255))) for c in cor[:3])
    return f"{r:02X}{g:02X}{b:02X}"


def _nome_fonte_excel(nome_pdf):
    """'ABCDEF+Calibri-Bold' -> 'Calibri'; 'TimesNewRomanPSMT' -> 'Times New Roman'."""
    nome = str(nome_pdf).split("+")[-1]
    nome = re.split(r"[-,]", nome)[0]
    nome = re.sub(r"(PSMT|MT|PS)$", "", nome)
    nome = re.sub(r"(?<=[a-z])(?=[A-Z])", " ", nome).strip()
    # Nomes internos ("CIDFont+F1" -> "F1") não existem no Excel.
    if len(nome) < 3 or re.fullmatch(r"[A-Z]{0,2}\d+", nome) or nome.lower().startswith("cidfont"):
        return "Arial"
    # Fontes padrão do PDF que o Excel do Windows não tem (ex.: preços
    # reescritos pelo próprio app, em Helvetica).
    equivalentes = {"helvetica": "Arial", "times": "Times New Roman", "courier": "Courier New"}
    return equivalentes.get(nome.lower(), nome)


def mapa_fontes_reais(documento):
    """'CIDFont+F1' -> 'Arial Bold', lendo o nome gravado dentro da fonte.

    Muitos PDFs gerados pelo Excel/Word guardam as fontes com nomes
    internos genéricos; o nome verdadeiro fica no próprio arquivo da fonte.
    """
    mapa = {}
    vistos = set()
    for pagina in documento:
        for xref, _, _, nome_pdf, *_ in pagina.get_fonts(full=True):
            if xref in vistos or nome_pdf in mapa:
                continue
            vistos.add(xref)
            try:
                arquivo_fonte = documento.extract_font(xref)[3]
                if arquivo_fonte:
                    nome_real = pymupdf.Font(fontbuffer=arquivo_fonte).name
                    if nome_real and not nome_real.lower().startswith("cidfont"):
                        mapa[nome_pdf] = nome_real
            except Exception:
                # Sem o nome real, cai na regra pelo nome do PDF.
                pass
    return mapa


def _estilo_span(span, fontes_reais):
    nome_pdf = span.get("font", "")
    nome_real = fontes_reais.get(nome_pdf, nome_pdf)
    nome = (str(nome_pdf) + " " + str(nome_real)).lower()
    flags = int(span.get("flags", 0) or 0)
    familia = re.sub(
        r"\s+(Regular|Bold|Italic|Oblique|Black|Heavy)(\s+(Italic|Oblique))?$",
        "", str(nome_real),
    )
    return {
        "fonte": _nome_fonte_excel(familia),
        "tamanho": round(float(span.get("size", 10)), 1),
        "cor": _cor_hex(span.get("color", 0)),
        "negrito": bool(flags & 16) or any(p in nome for p in ("bold", "black", "heavy")),
        "italico": bool(flags & 2) or "italic" in nome or "oblique" in nome,
    }


def _textos_da_pagina(pagina, fontes_reais):
    """Trechos de texto com caixa exata (sem espaços nas pontas) e estilo.

    Spans vizinhos na mesma linha e com o mesmo estilo são juntados, para
    "R$ 1.042,00" não virar duas células quando estão colados.
    """
    itens = []
    for bloco in pagina.get_text("rawdict").get("blocks", []):
        if bloco.get("type") != 0:
            continue
        for linha in bloco.get("lines", []):
            atual = None
            for span, seg in (
                (s, g) for s in linha.get("spans", []) for g in segmentos_do_span(s)
            ):
                # Cada pedaço do span separado (o PDF pode ter juntado
                # textos vizinhos, ex.: "AMADEIRADO      R$").
                texto = seg["texto"].strip()
                if not texto:
                    continue

                x0, x1 = seg["x0"], seg["x1"]
                y0, y1 = span["bbox"][1], span["bbox"][3]
                estilo = _estilo_span(span, fontes_reais)
                tamanho = estilo["tamanho"]

                if (
                    atual is not None
                    and atual["estilo"] == estilo
                    and 0 <= x0 - atual["x1"] < tamanho * 0.6
                ):
                    espaco = " " if x0 - atual["x1"] > tamanho * 0.15 else ""
                    atual["texto"] += espaco + texto
                    atual["x1"] = x1
                    atual["y0"] = min(atual["y0"], y0)
                    atual["y1"] = max(atual["y1"], y1)
                    continue

                atual = {
                    "texto": texto, "x0": x0, "x1": x1,
                    "y0": y0, "y1": y1, "estilo": estilo,
                }
                itens.append(atual)
    return _juntar_moeda_e_valor(itens)


NUMERO_PRECO = re.compile(r"(?:\d{1,3}(?:\.\d{3})+|\d+),\d{2}")


def _juntar_moeda_e_valor(itens):
    """Junta um "R$" solto com o número à direita na mesma linha.

    No PDF eles costumam ser textos separados (R$ à esquerda, número à
    direita). Em células separadas o número fica sem espaço e o Excel
    mostra "#####"; juntos, viram uma célula com formato contábil.
    """
    usados = set()
    juntos = []
    for i, moeda in enumerate(itens):
        if i in usados or moeda["texto"].upper() != "R$":
            continue
        altura = moeda["y1"] - moeda["y0"]
        centro = (moeda["y0"] + moeda["y1"]) / 2
        candidatos = [
            (j, t) for j, t in enumerate(itens)
            if j not in usados and j != i
            and NUMERO_PRECO.fullmatch(t["texto"])
            # Folga maior: o número reescrito pelo app (Helvetica) tem
            # caixa um pouco diferente da do "R$" original.
            and abs((t["y0"] + t["y1"]) / 2 - centro) < altura * 0.6
            and -1 <= t["x0"] - moeda["x1"] < 80
        ]
        if not candidatos:
            continue
        j, numero = min(candidatos, key=lambda par: par[1]["x0"])
        usados.update((i, j))
        juntos.append({
            "texto": "R$ " + numero["texto"],
            "x0": moeda["x0"], "x1": numero["x1"],
            "y0": min(moeda["y0"], numero["y0"]),
            "y1": max(moeda["y1"], numero["y1"]),
            "estilo": numero["estilo"],
        })
    return [t for k, t in enumerate(itens) if k not in usados] + juntos


def _retangulos_preenchidos(pagina):
    retangulos = []
    area = pagina.rect
    recortes = []  # (nível, retângulo) dos recortes (clip) ativos
    for desenho in pagina.get_drawings(extended=True):
        nivel = desenho.get("level", 0)
        while recortes and recortes[-1][0] >= nivel:
            recortes.pop()
        tipo = desenho.get("type")
        if tipo == "clip":
            recortes.append((nivel, pymupdf.Rect(desenho["scissor"])))
            continue
        if tipo == "group":
            continue
        preenchimento = desenho.get("fill")
        if preenchimento is None:
            continue
        if (desenho.get("fill_opacity") or 1) < 0.5:
            continue
        rect = pymupdf.Rect(desenho["rect"]) & area
        # Respeita o recorte: a faixa só aparece onde o PDF deixa.
        for _, recorte in recortes:
            rect &= recorte
        if rect.is_empty or rect.width < 1 or rect.height < 1:
            continue
        retangulos.append((rect, _cor_hex(preenchimento)))
    return retangulos


def _png_da_imagem(documento, pagina, info, caixa):
    """Imagem original (pelo xref); se não der, renderiza a área."""
    xref = info.get("xref") or 0
    if xref > 0:
        try:
            dados = documento.extract_image(xref)
            smask = dados.get("smask") if dados else 0
            # Foto JPG/PNG simples: usa o arquivo original, sem regravar
            # (JPG regravado como PNG fica várias vezes maior).
            if (
                dados and not smask
                and dados.get("ext") in ("jpeg", "jpg", "png")
                and dados.get("colorspace") in (1, 3)
            ):
                return dados["image"]
            pix = pymupdf.Pixmap(documento, xref)
            if smask:
                pix = pymupdf.Pixmap(pix, pymupdf.Pixmap(documento, smask))
            if pix.colorspace and pix.colorspace.n not in (1, 3):
                pix = pymupdf.Pixmap(pymupdf.csRGB, pix)
            # Não guarda resolução muito acima do tamanho impresso (~250 dpi).
            while pix.width > caixa.width * 3.5 * 2 and pix.width > 200:
                pix.shrink(1)
            return pix.tobytes("png")
        except Exception:
            pass
    pix = pagina.get_pixmap(matrix=pymupdf.Matrix(3, 3), clip=caixa, alpha=False)
    return pix.tobytes("png")


def _imagens_da_pagina(documento, pagina):
    imagens = []
    for info in pagina.get_image_info(xrefs=True):
        caixa = pymupdf.Rect(info["bbox"]) & pagina.rect
        if caixa.is_empty or caixa.width < 2 or caixa.height < 2:
            continue
        imagens.append((caixa, _png_da_imagem(documento, pagina, info, caixa)))
    return imagens


# ----------------------------------------------------------
# Grade de linhas e colunas
# ----------------------------------------------------------

def _agrupar_bordas(valores, tolerancia):
    bordas = []
    for valor in sorted(valores):
        if not bordas or valor - bordas[-1] > tolerancia:
            bordas.append(valor)
    return bordas


def _indice(bordas, valor):
    """Índice da borda mais próxima de valor."""
    i = bisect.bisect_left(bordas, valor)
    candidatos = [j for j in (i - 1, i) if 0 <= j < len(bordas)]
    return min(candidatos, key=lambda j: abs(bordas[j] - valor))


def _altura_por_ponto(texto):
    """Altura que a célula precisa, em múltiplos do tamanho da fonte.

    O Excel centraliza a linha de texto na célula e corta o que passar.
    O que precisa caber é o desenho das letras: menos em "ESPELHOS"
    (só maiúsculas, nada abaixo da linha) do que em "Pés Mel: 30cm"
    (acento em maiúscula e letras que descem, como p e g).
    """
    desce = any(c in "gjpqy,;()[]{}|" for c in texto)
    acento_alto = any(c in "ÁÀÂÃÉÊÍÓÔÕÚÇÄËÏÖÜ" for c in texto)
    # Linha centralizada: a folga de cima e a de baixo crescem juntas,
    # então o lado mais exigente define a altura.
    if acento_alto:
        return 1.22  # til/crase em maiúscula sobem acima da linha
    if desce:
        return 1.02
    return 0.86


def _grade(valores, tolerancia):
    """Bordas agrupadas e encaixadas na grade de pixels do Excel."""
    return sorted({
        round(v / PASSO_PT) * PASSO_PT
        for v in _agrupar_bordas(valores, tolerancia)
    })


def _faixa(bordas, inicio, fim):
    """Faixa [a, b) de linhas/colunas da grade que cobre inicio..fim."""
    a = _indice(bordas, inicio)
    b = max(_indice(bordas, fim), a + 1)
    return a, min(b, len(bordas) - 1)


def _largura_coluna_excel(pontos):
    """Largura em pontos -> unidade de coluna do Excel.

    A unidade é a largura de um dígito da fonte padrão (Calibri 11 = 7 px)
    e já inclui a folga da célula: pixels = largura x 7.
    """
    return round(pontos * PT_PARA_PX / 7, 4)


# ----------------------------------------------------------
# Montagem da aba
# ----------------------------------------------------------

def _valor_celula(texto):
    """Preço vira número com formato de moeda; o resto fica como texto."""
    correspondencia = PRECO_COMPLETO.fullmatch(texto)
    if not correspondencia:
        return texto, None
    numero = texto.upper().replace("R$", "").strip()
    numero = numero.replace(".", "").replace(",", ".")
    try:
        valor = float(numero)
    except ValueError:
        return texto, None
    if correspondencia.group(1):
        # Contábil: "R$" encostado à esquerda e o número à direita, como no PDF.
        return valor, '"R$" * #,##0.00'
    return valor, "#,##0.00"


def _conteudo_da_pagina(documento, pagina, fontes_reais):
    return {
        "largura": pagina.rect.width,
        "altura": pagina.rect.height,
        "textos": _textos_da_pagina(pagina, fontes_reais or {}),
        "retangulos": _retangulos_preenchidos(pagina),
        "imagens": _imagens_da_pagina(documento, pagina),
    }


def _bordas_x(conteudo):
    xs = [0, conteudo["largura"]]
    for t in conteudo["textos"]:
        xs += [t["x0"], t["x1"]]
    for caixa, _ in conteudo["retangulos"] + conteudo["imagens"]:
        xs += [caixa.x0, caixa.x1]
    return xs


def montar_pagina_no_excel(planilha, conteudo, bx, linha_inicial=0):
    """Desenha uma página do PDF a partir da linha linha_inicial (0 = linha 1).

    bx são as bordas das colunas, comuns a todas as páginas da aba.
    Retorna quantas linhas a página ocupou.
    """
    altura = conteudo["altura"]
    textos = conteudo["textos"]
    retangulos = conteudo["retangulos"]
    imagens = conteudo["imagens"]
    L = linha_inicial

    # Só a faixa da página que tem conteúdo (+ uma margem): numa aba única,
    # o branco do fim de uma página somado ao do começo da próxima virava
    # um buraco grande. Fundos brancos não contam como conteúdo.
    ys_conteudo = []
    for t in textos:
        ys_conteudo += [t["y0"], t["y1"]]
    for caixa, cor in retangulos:
        if cor != "FFFFFF":
            ys_conteudo += [caixa.y0, caixa.y1]
    for caixa, _ in imagens:
        ys_conteudo += [caixa.y0, caixa.y1]
    topo = max(0, min(ys_conteudo, default=0) - MARGEM_PAGINA_PT)
    base = min(altura, max(ys_conteudo, default=altura) + MARGEM_PAGINA_PT)

    ys = [topo, base]
    for t in textos:
        ys += [t["y0"], t["y1"]]
    for caixa, _ in retangulos + imagens:
        ys += [caixa.y0, caixa.y1]
    by = _grade([min(max(y, topo), base) for y in ys], TOLERANCIA_Y)
    total_colunas, total_linhas = len(bx) - 1, len(by) - 1

    for r in range(total_linhas):
        planilha.row_dimensions[L + r + 1].height = round(by[r + 1] - by[r], 2)

    # Cores de fundo, na ordem em que o PDF desenha (o último vence).
    cor_celula = {}
    for caixa, cor in retangulos:
        r0, r1 = _faixa(by, caixa.y0, caixa.y1)
        c0, c1 = _faixa(bx, caixa.x0, caixa.x1)
        for r in range(r0, r1):
            for c in range(c0, c1):
                cor_celula[(r, c)] = cor
    for (r, c), cor in cor_celula.items():
        if cor != "FFFFFF":
            planilha.cell(L + r + 1, c + 1).fill = PatternFill(
                fill_type="solid", fgColor=cor
            )

    # Células reservadas: caixas de texto e áreas de imagem.
    reservadas = set()
    caixas_texto = []
    for t in textos:
        r0, r1 = _faixa(by, t["y0"], t["y1"])
        c0, c1 = _faixa(bx, t["x0"], t["x1"])
        caixas_texto.append((r0, r1, c0, c1))
        reservadas.update((r, c) for r in range(r0, r1) for c in range(c0, c1))
    for caixa, _ in imagens:
        r0, r1 = _faixa(by, caixa.y0, caixa.y1)
        c0, c1 = _faixa(bx, caixa.x0, caixa.x1)
        reservadas.update((r, c) for r in range(r0, r1) for c in range(c0, c1))

    usadas = set()
    ancoras = {}      # (linha, coluna) -> célula com texto
    fim_ancora = {}   # (linha, coluna) -> (linha_fim, coluna_fim) exclusivos
    # Preços primeiro: se o número não cabe na célula o Excel mostra
    # "#####", então eles pegam o espaço livre antes dos outros textos.
    ordem = sorted(
        range(len(textos)),
        key=lambda i: 0 if _valor_celula(textos[i]["texto"])[1] else 1,
    )
    for i in ordem:
        t, (r0, r1, c0, c1) = textos[i], caixas_texto[i]
        valor, formato = _valor_celula(t["texto"])
        alinhar_direita = formato is not None
        r0_original = r0

        def linha_ocupada(r):
            return any((r, c) in usadas for c in range(c0, c1))

        # A caixa do PDF inclui a folga da fonte e pode encostar no texto
        # de cima ou de baixo: recua para as linhas livres.
        while r0 < r1 and linha_ocupada(r0):
            r0 += 1
        while r1 > r0 and linha_ocupada(r1 - 1):
            r1 -= 1
        if r0 >= r1 or any((r, c) in usadas for r in range(r0, r1) for c in range(c0, c1)):
            # Sem espaço próprio: junta ao texto que já ocupa o lugar,
            # para nada se perder.
            r_ref, c_ref = r0_original, c0
            for (r_a, c_a), celula_a in ancoras.items():
                r_fim, c_fim = fim_ancora[(r_a, c_a)]
                if r_a <= r_ref < r_fim and c_a <= c_ref < c_fim:
                    celula_a.value = str(celula_a.value) + " " + t["texto"]
                    break
            continue

        # A célula mesclada inteira usa a cor da primeira célula: mantém
        # só as linhas com a cor de onde as letras ficam (ex.: título numa
        # faixa vermelha cuja caixa começa um pouco acima da faixa).
        # As letras ficam na parte de baixo da caixa (a folga é em cima).
        y_letras = t["y0"] + 0.65 * (t["y1"] - t["y0"])
        r_letras = min(max(bisect.bisect_right(by, y_letras) - 1, r0), r1 - 1)
        cor_ancora = cor_celula.get((r_letras, c0), "FFFFFF")
        while r1 - r0 > 1 and cor_celula.get((r0, c0), "FFFFFF") != cor_ancora:
            r0 += 1
        while r1 - r0 > 1 and cor_celula.get((r1 - 1, c0), "FFFFFF") != cor_ancora:
            r1 -= 1

        # Altura: o Excel corta o texto que não cabe na altura da célula.
        # Cresce para linhas livres de mesma cor; quando falta pouco, só
        # aceita linhas pequenas (uma linha grande vizinha tiraria o texto
        # do lugar). O que ainda faltar é resolvido diminuindo a fonte.
        tamanho = t["estilo"]["tamanho"]
        ALTURA_POR_PONTO = _altura_por_ponto(t["texto"])
        altura_necessaria = tamanho * ALTURA_POR_PONTO

        def aceita(r):
            falta = altura_necessaria - (by[r1] - by[r0])
            altura_linha = by[r + 1] - by[r]
            return falta >= altura_necessaria * 0.12 or altura_linha <= max(2.0, falta * 2.5)

        def linha_livre(r):
            return 0 <= r < total_linhas and all(
                (r, c) not in reservadas and (r, c) not in usadas
                and cor_celula.get((r, c), "FFFFFF") == cor_ancora
                for c in range(c0, c1)
            )

        # Cresce para o lado que mantém o meio da célula mais perto do meio
        # do texto (o texto é centralizado na vertical e não pode "descer").
        centro_texto = (t["y0"] + t["y1"]) / 2
        while by[r1] - by[r0] < altura_necessaria:
            opcoes = []
            if linha_livre(r1) and aceita(r1):
                opcoes.append((abs((by[r0] + by[r1 + 1]) / 2 - centro_texto), "baixo"))
            if linha_livre(r0 - 1) and aceita(r0 - 1):
                opcoes.append((abs((by[r0 - 1] + by[r1]) / 2 - centro_texto), "cima"))
            if not opcoes:
                break
            if min(opcoes)[1] == "baixo":
                r1 += 1
            else:
                r0 -= 1
        # Arredonda para baixo (meio ponto), para nunca passar da altura.
        tamanho_excel = min(
            tamanho,
            max(6, math.floor((by[r1] - by[r0]) / ALTURA_POR_PONTO * 2) / 2),
        )

        # Dá folga para o texto não ser cortado (a fonte do Excel pode
        # ficar um pouco mais larga), usando só células livres de mesma cor.
        def livre(c):
            return 0 <= c < total_colunas and all(
                (r, c) not in reservadas and (r, c) not in usadas
                and cor_celula.get((r, c), "FFFFFF") == cor_ancora
                for r in range(r0, r1)
            )

        # Largura que o texto deve precisar no Excel (as fontes do Excel
        # costumam sair mais largas que no PDF). Para números conta o
        # texto exibido, ex.: "R$ 2.485,00".
        necessario = max(
            (t["x1"] - t["x0"]) * 1.15,
            len(t["texto"]) * tamanho * (0.66 if alinhar_direita else 0.5),
        ) + 6

        def largura(a, b):
            return bx[b] - bx[a]

        if formato and "R$" in formato:
            # Contábil: a célula começa onde o "R$" está no PDF e vai até
            # a borda da faixa, para todos os R$ e números ficarem alinhados.
            while livre(c1):
                c1 += 1
            while largura(c0, c1) < necessario and livre(c0 - 1):
                c0 -= 1
        elif alinhar_direita:
            while largura(c0, c1) < necessario and livre(c0 - 1):
                c0 -= 1
            # Sem espaço à esquerda: usa o que houver à direita.
            while largura(c0, c1) < necessario and livre(c1):
                c1 += 1
        else:
            while largura(c0, c1) < necessario and livre(c1):
                c1 += 1

        usadas.update((r, c) for r in range(r0, r1) for c in range(c0, c1))

        celula = planilha.cell(L + r0 + 1, c0 + 1, valor)
        ancoras[(r0, c0)] = celula
        fim_ancora[(r0, c0)] = (r1, c1)
        if formato:
            celula.number_format = formato
        e = t["estilo"]
        celula.font = Font(
            name=e["fonte"], size=tamanho_excel, bold=e["negrito"],
            italic=e["italico"], color=e["cor"],
        )
        celula.alignment = Alignment(
            horizontal="right" if alinhar_direita else "left",
            vertical="center",
            wrap_text=False,
        )
        if r1 - r0 > 1 or c1 - c0 > 1:
            planilha.merge_cells(
                start_row=L + r0 + 1, start_column=c0 + 1,
                end_row=L + r1, end_column=c1,
            )

    # Fotos presas às células, para acompanharem a grade.
    for caixa, png in imagens:
        r0, r1 = _faixa(by, caixa.y0, caixa.y1)
        c0, c1 = _faixa(bx, caixa.x0, caixa.x1)
        imagem = ExcelImage(io.BytesIO(png))
        imagem.anchor = TwoCellAnchor(
            editAs="oneCell",
            _from=AnchorMarker(col=c0, row=L + r0),
            to=AnchorMarker(col=c1, row=L + r1),
        )
        planilha.add_image(imagem)

    return total_linhas


def inserir_pagina_como_imagem(planilha, pagina, linha_inicial=0):
    """Plano B: a página inteira como imagem. Retorna as linhas ocupadas."""
    pix = pagina.get_pixmap(matrix=pymupdf.Matrix(1.4, 1.4), alpha=False)
    imagem = ExcelImage(io.BytesIO(pix.tobytes("png")))
    imagem.width = pagina.rect.width * PT_PARA_PX
    imagem.height = pagina.rect.height * PT_PARA_PX
    imagem.anchor = "A" + str(linha_inicial + 1)
    planilha.add_image(imagem)
    # Linhas que somam a altura da página (o Excel limita cada linha a 409 pt).
    partes = max(1, math.ceil(pagina.rect.height / 400))
    for r in range(partes):
        planilha.row_dimensions[linha_inicial + r + 1].height = round(
            pagina.rect.height / partes, 2
        )
    return partes


def converter_pdf_para_excel(arquivo_pdf):
    """Todas as páginas numa aba só, uma embaixo da outra.

    Retorna (bytes do xlsx, quantidade de páginas, páginas que viraram imagem).
    """
    documento = pymupdf.open(stream=arquivo_pdf, filetype="pdf")
    fontes_reais = mapa_fontes_reais(documento)
    paginas_como_imagem = []

    conteudos = []
    for numero_pagina, pagina in enumerate(documento, start=1):
        try:
            conteudos.append(_conteudo_da_pagina(documento, pagina, fontes_reais))
        except Exception:
            # Não perde a página: ela entra como imagem.
            conteudos.append(None)
            paginas_como_imagem.append(numero_pagina)

    # Colunas comuns a todas as páginas (numa aba só, todas as linhas
    # dividem as mesmas colunas).
    largura = max(p.rect.width for p in documento)
    xs = [0, largura]
    for conteudo in conteudos:
        if conteudo:
            xs += _bordas_x(conteudo)
    bx = _grade([min(max(x, 0), largura) for x in xs], TOLERANCIA_X)

    workbook = Workbook()
    planilha = workbook.active
    planilha.title = "Tabela"
    for c in range(len(bx) - 1):
        planilha.column_dimensions[get_column_letter(c + 1)].width = (
            _largura_coluna_excel(bx[c + 1] - bx[c])
        )

    linha = 0
    for pagina, conteudo in zip(documento, conteudos):
        if linha:
            # Na impressão, cada página do PDF começa numa folha nova.
            planilha.row_breaks.append(Break(id=linha))
        if conteudo:
            linha += montar_pagina_no_excel(planilha, conteudo, bx, linha)
        else:
            linha += inserir_pagina_como_imagem(planilha, pagina, linha)

    # Visual e impressão iguais ao PDF: largura de uma folha, uma página
    # do PDF por folha.
    primeira = documento[0].rect
    planilha.sheet_view.showGridLines = False
    planilha.sheet_view.zoomScale = 100
    planilha.page_setup.paperSize = planilha.PAPERSIZE_A4
    planilha.page_setup.orientation = (
        "landscape" if primeira.width > primeira.height else "portrait"
    )
    planilha.page_setup.fitToWidth = 1
    planilha.page_setup.fitToHeight = 0
    planilha.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    for lado in ("left", "right", "top", "bottom"):
        setattr(planilha.page_margins, lado, 0.2)
    planilha.print_area = "A1:{}{}".format(
        get_column_letter(max(len(bx) - 1, 1)), max(linha, 1)
    )

    quantidade_paginas = documento.page_count
    documento.close()

    arquivo_final = io.BytesIO()
    workbook.save(arquivo_final)
    return arquivo_final.getvalue(), quantidade_paginas, paginas_como_imagem
