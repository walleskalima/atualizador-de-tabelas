import hashlib
import io
import re
from decimal import Decimal, InvalidOperation, ROUND_CEILING
from pathlib import Path

import pandas as pd
import pymupdf
import streamlit as st
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter

from colunas_pdf import detectar_colunas, remover_colunas
from pdf_para_excel import converter_pdf_para_excel


# ==========================================================
# CONFIGURAÇÃO
# ==========================================================

st.set_page_config(
    page_title="Dress Móveis · Reajuste de preços",
    page_icon="🪑",
    layout="centered",
)

# ==========================================================
# PREÇOS E ARREDONDAMENTO
# ==========================================================

# Aceita "926,82", "1.073,88", "1073,88" e "R$ 926,82".
# Os lookarounds impedem casar só um pedaço de um número maior.
PADRAO_PRECO = re.compile(
    r"(?<![\d.,])(?:R\$\s*)?\d+(?:\.\d{3})*,\d{2}(?!\d)"
)


def arredondar_sempre_para_cima(valor):
    """
    Exemplos:
    10,01 -> 11
    10,99 -> 11
    20,00 -> 20
    """
    return int(
        Decimal(str(valor)).quantize(
            Decimal("1"),
            rounding=ROUND_CEILING,
        )
    )


def texto_preco_para_decimal(texto_preco):
    """
    Converte:
    R$ 926,82 -> Decimal("926.82")
    R$ 1.073,88 -> Decimal("1073.88")
    """
    texto = str(texto_preco).upper()
    texto = texto.replace("R$", "").strip()
    texto = texto.replace(".", "").replace(",", ".")

    try:
        return Decimal(texto)
    except InvalidOperation:
        return None


def formatar_preco_brasileiro(valor_inteiro):
    """
    Converte:
    2210 -> R$ 2.210,00
    """
    numero = f"{valor_inteiro:,}"
    numero = numero.replace(",", ".")
    return f"R$ {numero},00"


def calcular_novo_preco(texto_preco, multiplicador):
    """
    Novo preço = teto(preço original x multiplicador)
    """
    valor_original = texto_preco_para_decimal(texto_preco)

    if valor_original is None:
        return None

    resultado = valor_original * Decimal(str(multiplicador))

    return arredondar_sempre_para_cima(resultado)


# ==========================================================
# PDF -> PDF
# ==========================================================

def rgb_inteiro_para_tupla(cor):
    if not isinstance(cor, int):
        return (0, 0, 0)

    vermelho = ((cor >> 16) & 255) / 255
    verde = ((cor >> 8) & 255) / 255
    azul = (cor & 255) / 255

    return (vermelho, verde, azul)


def escolher_fonte_pdf(nome_fonte_original, flags=0):
    """Escolhe a fonte base-14 equivalente, detectando negrito pelo
    nome da fonte OU pelas flags do span (bit 16 = bold)."""
    nome = str(nome_fonte_original).lower()
    negrito = (
        "bold" in nome
        or "black" in nome
        or "heavy" in nome
        or bool(int(flags or 0) & 16)
    )

    if "times" in nome:
        return "tibo" if negrito else "tiro"

    if "courier" in nome:
        return "cobo" if negrito else "cour"

    return "hebo" if negrito else "helv"


def medir_largura_texto(texto, fonte, tamanho):
    try:
        return pymupdf.get_text_length(
            texto,
            fontname=fonte,
            fontsize=tamanho,
        )
    except Exception:
        return len(texto) * tamanho * 0.6


def inserir_preco(
    pagina,
    texto,
    fonte,
    tamanho,
    cor,
    baseline_y,
    x_min,
    x_max,
    alinhar="dir",
):
    """Escreve o preço na linha de base original.

    Mede o texto e, se não couber entre x_min e x_max, diminui a fonte
    em vez de deixar o número ser cortado.
    alinhar="dir": a borda direita do texto fica em x_max.
    alinhar="esq": a borda esquerda do texto fica em x_min.
    """
    largura_disponivel = max(x_max - x_min, 1)
    largura = medir_largura_texto(texto, fonte, tamanho)

    while largura > largura_disponivel and tamanho > 6:
        tamanho -= 0.5
        largura = medir_largura_texto(texto, fonte, tamanho)

    if alinhar == "dir":
        x = x_max - largura
    else:
        x = x_min

    pagina.insert_text(
        pymupdf.Point(x, baseline_y),
        texto,
        fontname=fonte,
        fontsize=tamanho,
        color=cor,
        overlay=True,
    )


def localizar_cabecalhos_tabelas(pagina):
    """Retorna o centro horizontal dos cabeçalhos TAB 1, TAB 2 e TAB 3."""
    centros = {}
    estrutura = pagina.get_text("dict")

    for bloco in estrutura.get("blocks", []):
        if bloco.get("type") != 0:
            continue
        for linha in bloco.get("lines", []):
            for span in linha.get("spans", []):
                texto = span.get("text", "").strip()
                correspondencia = re.fullmatch(
                    r"TAB\s*([123])|CIF", texto, re.IGNORECASE
                )
                if correspondencia:
                    numero = int(correspondencia.group(1)) if correspondencia.group(1) else 1
                    x0, _, x1, _ = span["bbox"]
                    centros[numero] = (x0 + x1) / 2

    return centros


def calcular_limites_colunas(pagina, centros):
    """Limites horizontais de cada coluna TAB, a partir dos cabeçalhos."""
    limites = {}
    centros_ordenados = sorted(centros.items(), key=lambda item: item[1])

    for indice, (numero, centro) in enumerate(centros_ordenados):
        if indice > 0:
            esquerda = (centros_ordenados[indice - 1][1] + centro) / 2
        elif len(centros_ordenados) > 1:
            distancia_direita = centros_ordenados[1][1] - centro
            esquerda = centro - distancia_direita / 2
        else:
            esquerda = centro - 25

        if indice < len(centros_ordenados) - 1:
            direita = (centro + centros_ordenados[indice + 1][1]) / 2
        elif len(centros_ordenados) > 1:
            distancia_esquerda = centro - centros_ordenados[indice - 1][1]
            direita = centro + distancia_esquerda / 2
        else:
            direita = centro + 25

        limites[numero] = (max(0, esquerda), min(pagina.rect.width, direita))

    return limites


NOMES_COLUNAS_TAB = {1: "TAB 1 / CIF", 2: "TAB 2", 3: "TAB 3"}


def colunas_de_preco(documento, colunas_documento):
    """Colunas onde os preços podem estar.

    Usa as colunas do cabeçalho do documento (detectar_colunas). Se não
    houver cabeçalho reconhecível, cai nos cabeçalhos TAB 1/2/3 ou CIF.
    Retorna [{'nome', 'x0', 'x1'}].
    """
    if colunas_documento:
        return list(colunas_documento)
    for pagina in documento:
        centros = localizar_cabecalhos_tabelas(pagina)
        if centros:
            limites = calcular_limites_colunas(pagina, centros)
            return [
                {"nome": NOMES_COLUNAS_TAB[n], "x0": x0, "x1": x1}
                for n, (x0, x1) in sorted(limites.items(), key=lambda i: i[1][0])
            ]
    return []


def contar_precos_por_coluna(documento, colunas):
    """Quantos preços existem em cada coluna do documento inteiro."""
    contagem = {c["nome"]: 0 for c in colunas}
    for pagina in documento:
        for preco in localizar_precos_na_pagina(pagina, colunas):
            contagem[preco["coluna"]] += 1
    return contagem


def localizar_precos_na_pagina(pagina, colunas, nomes_precos=None):
    """Localiza preços nas colunas escolhidas (nomes_precos; None = todas).

    Usa 'rawdict' para obter a caixa EXATA do preço (por caractere),
    em vez de estimar por proporção de letras.
    """
    encontrados = []
    if not colunas:
        return encontrados

    limites = {c["nome"]: (c["x0"], c["x1"]) for c in colunas}
    estrutura = pagina.get_text("rawdict")

    for bloco in estrutura.get("blocks", []):
        if bloco.get("type") != 0:
            continue
        for linha in bloco.get("lines", []):
            for span in linha.get("spans", []):
                chars = span.get("chars", [])
                if not chars:
                    continue

                texto_span = "".join(c["c"] for c in chars)

                for correspondencia in PADRAO_PRECO.finditer(texto_span):
                    inicio, fim = correspondencia.span()

                    x0 = chars[inicio]["bbox"][0]
                    x1 = chars[fim - 1]["bbox"][2]
                    y0 = span["bbox"][1]
                    y1 = span["bbox"][3]
                    caixa_preco = pymupdf.Rect(x0, y0, x1, y1)

                    centro_preco = (x0 + x1) / 2
                    coluna_encontrada = None
                    for nome, (esquerda, direita) in limites.items():
                        if esquerda <= centro_preco <= direita:
                            coluna_encontrada = nome
                            break

                    if coluna_encontrada is None:
                        continue
                    if nomes_precos is not None and coluna_encontrada not in nomes_precos:
                        continue

                    encontrados.append({
                        "coluna": coluna_encontrada,
                        "texto_original": correspondencia.group(0),
                        "rect": caixa_preco,
                        "fonte_original": span.get("font", "helv"),
                        "flags": span.get("flags", 0),
                        "tamanho_fonte": span.get("size", 10),
                        "cor": rgb_inteiro_para_tupla(span.get("color", 0)),
                        "baseline_y": span["origin"][1],
                        "x_esquerda_coluna": limites[coluna_encontrada][0],
                        "x_direita_coluna": limites[coluna_encontrada][1],
                    })

    return encontrados


def colocar_fundo_branco(pagina):
    pagina.draw_rect(
        pagina.rect,
        color=None,
        fill=(1, 1, 1),
        overlay=False,
    )


def achar_corte(pagina_origem, altura, largura):
    """Escolhe a altura de corte da página.

    1) Prefere uma linha horizontal separadora entre produtos.
    2) Senão, usa o maior espaço vazio (sem texto e sem imagem) perto do meio.
    3) Senão, corta na borda de uma foto de produto (fotos coladas umas
       nas outras), desde que nenhum texto ou imagem seja atravessado.
    4) Só em último caso corta em altura/2.
    """
    separadores = []

    for desenho in pagina_origem.get_drawings():
        for item in desenho.get("items", []):
            if item[0] == "l":
                a, b = item[1], item[2]
                if abs(a.y - b.y) <= 1.5 and abs(a.x - b.x) >= largura * 0.72:
                    y = (a.y + b.y) / 2
                    if altura * 0.30 < y < altura * 0.72:
                        separadores.append(y)

    if separadores:
        return min(separadores, key=lambda y: abs(y - altura / 2))

    faixas_texto = [(w[1], w[3]) for w in pagina_origem.get_text("words")]
    faixas_imagem = []
    try:
        for info in pagina_origem.get_image_info():
            bbox = info.get("bbox")
            if bbox:
                faixas_imagem.append((bbox[1], bbox[3]))
    except Exception:
        # Sem a posição das imagens, o corte usa só o texto.
        pass
    faixas = faixas_texto + faixas_imagem

    faixas.sort()
    lacunas = []
    fim = 0.0
    for y0, y1 in faixas:
        if y0 > fim + 2:
            lacunas.append((fim + y0) / 2)
        fim = max(fim, y1)

    candidatos = [y for y in lacunas if altura * 0.30 < y < altura * 0.70]
    if candidatos:
        return min(candidatos, key=lambda y: abs(y - altura / 2))

    def atravessa(y):
        if any(y0 < y - 1 and y1 > y + 1 for y0, y1 in faixas_texto):
            return True
        return any(y0 < y - 3 and y1 > y + 3 for y0, y1 in faixas_imagem)

    bordas = {borda for faixa in faixas_imagem for borda in faixa}
    candidatos = [
        y for y in bordas
        if altura * 0.30 < y < altura * 0.70 and not atravessa(y)
    ]
    if candidatos:
        return min(candidatos, key=lambda y: abs(y - altura / 2))

    return altura / 2


def ampliar_catalogo_para_impressao(pdf_bytes):
    """Reorganiza cada página original em duas páginas A4 horizontais.

    O corte é feito sobre um separador/espaço vazio entre produtos, o
    conteúdo é ampliado para ocupar a folha e a fonte fica maior.
    """
    origem = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    saida = pymupdf.open()
    largura_pagina = 842  # A4 horizontal, pontos PDF
    altura_pagina = 595
    margem = 18

    for pagina_origem in origem:
        largura = pagina_origem.rect.width
        altura = pagina_origem.rect.height
        corte = achar_corte(pagina_origem, altura, largura)

        faixas = [(0.0, corte), (corte, altura)]
        for y0, y1 in faixas:
            clip = pymupdf.Rect(0, max(0, y0), largura, min(altura, y1))
            if clip.height < 80:
                continue
            texto_faixa = pagina_origem.get_text("text", clip=clip).strip()
            if not texto_faixa:
                continue

            pagina_nova = saida.new_page(width=largura_pagina, height=altura_pagina)
            escala = min((largura_pagina - 2 * margem) / clip.width,
                         (altura_pagina - 2 * margem) / clip.height)
            w = clip.width * escala
            h = clip.height * escala
            x0_destino = (largura_pagina - w) / 2
            y0_destino = (altura_pagina - h) / 2
            destino = pymupdf.Rect(x0_destino, y0_destino,
                                   x0_destino + w, y0_destino + h)
            pagina_nova.show_pdf_page(destino, origem, pagina_origem.number,
                                      clip=clip, keep_proportion=True)

    resultado = saida.tobytes(garbage=4, deflate=True)
    saida.close()
    origem.close()
    return resultado


def atualizar_pdf_mantendo_layout(
    arquivo_pdf,
    multiplicador,
    deixar_fundo_branco=True,
    formato_saida="Manter layout original",
    colunas_precos=None,
    colunas_documento=(),
    colunas_manter=None,
):
    """colunas_precos: nomes das colunas cujos preços são alterados
    (None = todas). colunas_documento vem de detectar_colunas; só as
    colunas cujos nomes estão em colunas_manter ficam no PDF final
    (None = todas)."""
    documento = pymupdf.open(
        stream=arquivo_pdf,
        filetype="pdf",
    )

    conferencias = []
    aumentar_preco = formato_saida == "A4 horizontal + letras maiores"

    if deixar_fundo_branco:
        for pagina in documento:
            colocar_fundo_branco(pagina)

    # As colunas valem para o documento todo (o cabeçalho costuma
    # aparecer só na primeira página).
    colunas_busca = colunas_de_preco(documento, colunas_documento)
    nomes_precos = set(colunas_precos) if colunas_precos is not None else None

    for numero_pagina, pagina in enumerate(documento, start=1):
        precos_pagina = localizar_precos_na_pagina(
            pagina, colunas_busca, nomes_precos
        )
        substituicoes = []

        for preco in precos_pagina:
            texto_original = preco["texto_original"]

            novo_valor = calcular_novo_preco(
                texto_original,
                multiplicador,
            )

            if novo_valor is None:
                continue

            texto_novo = formatar_preco_brasileiro(novo_valor)
            tinha_rs = "R$" in texto_original.upper()
            # Se o "R$" é um texto separado no PDF, escreve só o número.
            texto_pdf = texto_novo if tinha_rs else texto_novo.replace("R$ ", "")
            caixa_original = preco["rect"]

            pagina.add_redact_annot(
                pymupdf.Rect(
                    caixa_original.x0 - 1.5,
                    caixa_original.y0 - 1.0,
                    caixa_original.x1 + 1.5,
                    caixa_original.y1 + 1.0,
                ),
                fill=False,  # não pinta de branco: mantém o fundo cinza
            )

            substituicoes.append(
                {
                    "texto_original": texto_original,
                    "texto_novo": texto_novo,
                    "texto_pdf": texto_pdf,
                    "tinha_rs": tinha_rs,
                    "caixa_original": caixa_original,
                    "fonte": escolher_fonte_pdf(
                        preco["fonte_original"], preco["flags"]
                    ),
                    "tamanho": preco["tamanho_fonte"],
                    "cor": preco["cor"],
                    "baseline_y": preco["baseline_y"],
                    "x_esquerda_coluna": preco["x_esquerda_coluna"],
                    "x_direita_coluna": preco["x_direita_coluna"],
                }
            )

        if substituicoes:
            pagina.apply_redactions(
                images=pymupdf.PDF_REDACT_IMAGE_NONE,
                graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
                text=pymupdf.PDF_REDACT_TEXT_REMOVE,
            )

        for item in substituicoes:
            caixa = item["caixa_original"]
            # Mesmo tamanho do preço original. No formato A4 a página
            # inteira já é ampliada depois; aumentar só o preço fazia o
            # número invadir o "R$" ao lado e passar da linha de corte.
            tamanho = item["tamanho"]

            # Sempre alinhado à direita, na borda do preço original
            # (e não no limite estimado da coluna, que era curto demais).
            if item["tinha_rs"]:
                x_min = caixa.x0 - 2
            else:
                x_min = caixa.x0 - 15

            inserir_preco(
                pagina,
                item["texto_pdf"],
                item["fonte"],
                tamanho,
                item["cor"],
                baseline_y=item["baseline_y"],
                x_min=x_min,
                x_max=caixa.x1,
                alinhar="dir",
            )

            conferencias.append(
                {
                    "Página": numero_pagina,
                    "Preço original": item["texto_original"],
                    "Preço atualizado": item["texto_novo"],
                }
            )

    arquivo_final = io.BytesIO()

    documento.save(
        arquivo_final,
        garbage=4,
        deflate=True,
    )

    documento.close()
    arquivo_final.seek(0)

    pdf_processado = arquivo_final.getvalue()

    if colunas_documento and colunas_manter is not None:
        pdf_processado = remover_colunas(
            pdf_processado, colunas_documento, colunas_manter
        )

    if aumentar_preco:
        pdf_processado = ampliar_catalogo_para_impressao(pdf_processado)

    return pdf_processado, conferencias


# ==========================================================
# EXCEL -> EXCEL
# ==========================================================

def converter_valor_excel_para_decimal(valor):
    """
    Aceita:
    926.82     -> 926.82
    926,82     -> 926.82
    1073,88    -> 1073.88
    1.073,88   -> 1073.88
    1.051      -> 1051   (ponto seguido de 3 dígitos = milhar)
    R$ 1.073,88
    """
    if valor is None:
        return None

    if isinstance(valor, bool):
        return None

    if isinstance(valor, (int, float, Decimal)):
        return Decimal(str(valor))

    texto = str(valor).strip()

    if not texto:
        return None

    texto = texto.upper().replace("R$", "").strip()
    texto = texto.replace(" ", "")

    if "," in texto and "." in texto:
        texto = texto.replace(".", "").replace(",", ".")
    elif "," in texto:
        texto = texto.replace(",", ".")
    elif re.fullmatch(r"\d{1,3}(?:\.\d{3})+", texto):
        # "1.051" ou "R$ 1.051" significa mil e cinquenta e um,
        # não um valor decimal de 1,051 (padrão brasileiro).
        texto = texto.replace(".", "")

    try:
        return Decimal(texto)
    except InvalidOperation:
        return None


def parece_preco_excel(valor):
    """
    Aceita números e preços.
    Evita alterar medidas e códigos.
    """
    if isinstance(valor, bool):
        return False

    if isinstance(valor, (int, float, Decimal)):
        return True

    # O arquivo DUE DECOR usa texto rico nas células de preço.
    # Com rich_text=True, o openpyxl retorna CellRichText, não str.
    if not isinstance(valor, str):
        if valor.__class__.__name__ == "CellRichText":
            valor = str(valor)
        else:
            return False

    padrao = (
        r"^\s*"
        r"(R\$\s*)?"
        r"(?:"
        r"\d{1,3}(?:\.\d{3})+(?:,\d{1,2})?"  # 1.073 / 1.073,88
        r"|\d+(?:,\d{1,2})?"                 # 926 / 1073,88
        r"|\d+\.\d{1,2}"                     # 926.82
        r")"
        r"\s*$"
    )

    return bool(re.match(padrao, valor))


def calcular_novo_valor_excel(valor_original, multiplicador):
    """Valor que a célula vai receber, ou None se ela não for alterada.

    Usada tanto na prévia quanto na geração, para as duas sempre baterem.
    """
    if not parece_preco_excel(valor_original):
        return None

    valor_decimal = converter_valor_excel_para_decimal(valor_original)
    if valor_decimal is None:
        return None

    novo_valor = arredondar_sempre_para_cima(
        valor_decimal * Decimal(str(multiplicador))
    )

    if "R$" in str(valor_original).upper():
        return formatar_preco_brasileiro(novo_valor)
    return novo_valor


def detectar_colunas_precos_excel(planilha, limite_amostra=20000):
    # Limite alto: em tabelas longas, colunas de preço que só aparecem
    # depois da linha 500 ficavam de fora.
    """Identifica colunas com maior concentração de valores que parecem preços."""
    pontuacao = {}
    for numero_coluna in range(1, planilha.max_column + 1):
        encontrados = 0
        for numero_linha in range(1, min(planilha.max_row, limite_amostra) + 1):
            valor = planilha.cell(numero_linha, numero_coluna).value
            if valor is None or e_formula(valor):
                continue
            if planilha.cell(numero_linha, numero_coluna).is_date:
                continue
            if parece_preco_excel(valor):
                encontrados += 1
        if encontrados:
            pontuacao[numero_coluna] = encontrados
    return pontuacao


def e_formula(valor):
    return isinstance(valor, str) and valor.startswith("=")


def manter_formula_original(formula_original):
    """
    Mantém a fórmula original da planilha sem multiplicá-la.

    O multiplicador é aplicado somente aos valores digitados
    diretamente nas células, e não às fórmulas.
    """
    return formula_original


def atualizar_excel(
    arquivo_excel,
    nome_aba,
    linha_inicio,
    numeros_colunas,
    multiplicador,
):
    """
    Atualiza as colunas escolhidas em uma aba ou em todas as abas.
    Quando nome_aba=None, processa todas as abas do arquivo.
    Fórmulas são mantidas sem multiplicação.
    """

    workbook = load_workbook(
        io.BytesIO(arquivo_excel),
        data_only=False,
        keep_links=True,
        rich_text=True,
    )

    planilhas = (
        workbook.worksheets
        if nome_aba is None
        else [workbook[nome_aba]]
    )
    conferencias = []

    for planilha in planilhas:
        for numero_coluna in numeros_colunas:
            for numero_linha in range(
                linha_inicio,
                planilha.max_row + 1,
            ):
                celula = planilha.cell(numero_linha, numero_coluna)
                valor_original = celula.value

                if valor_original is None:
                    continue

                # Evita multiplicar datas que ficam na mesma coluna dos preços.
                if celula.is_date:
                    continue

                # Fórmula: mantém exatamente como está.
                if e_formula(valor_original):
                    celula.value = manter_formula_original(valor_original)
                    conferencias.append({
                        "Aba": planilha.title,
                        "Linha": numero_linha,
                        "Célula": celula.coordinate,
                        "Valor original": valor_original,
                        "Valor atualizado": valor_original,
                        "Tipo": "Fórmula mantida (NÃO multiplicada)",
                    })
                    continue

                novo_valor = calcular_novo_valor_excel(
                    valor_original, multiplicador
                )
                if novo_valor is None:
                    continue

                celula.value = novo_valor
                if isinstance(novo_valor, int):
                    formato_anterior = str(celula.number_format)
                    if "R$" in formato_anterior or "$" in formato_anterior:
                        celula.number_format = "R$ #,##0"

                conferencias.append({
                    "Aba": planilha.title,
                    "Linha": numero_linha,
                    "Célula": celula.coordinate,
                    "Valor original": valor_original,
                    "Valor atualizado": celula.value,
                    "Tipo": "Valor multiplicado",
                })

    # Faz o Excel recalcular as fórmulas ao abrir.
    workbook.calculation.fullCalcOnLoad = True
    workbook.calculation.forceFullCalc = True
    workbook.calculation.calcMode = "auto"

    arquivo_final = io.BytesIO()
    workbook.save(arquivo_final)
    arquivo_final.seek(0)

    return arquivo_final.getvalue(), conferencias


# ==========================================================
# INTERFACE PRINCIPAL
# ==========================================================
# Pensada para quem não lida com tecnologia: passos numerados, letra
# grande, botões grandes, linguagem simples e tudo já configurado.
# As opções técnicas ficam em "Mais opções", fechado.

MIME_XLSX = (
    "application/vnd.openxmlformats-officedocument."
    "spreadsheetml.sheet"
)

ESTILO = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Raleway:wght@500;700;800&display=swap');

html, body, [class*="css"] { font-size: 18px; }
.block-container { max-width: 860px; padding-top: 2rem; padding-bottom: 4rem; }
#MainMenu, footer, [data-testid="stToolbar"], [data-testid="stDecoration"] { display: none !important; }

/* Cabeçalho com o nome da loja */
.dress-topo { text-align: center; padding: 1.6rem 1rem 1.4rem; margin-bottom: 1.8rem;
  background: #2E2E2E; border-radius: 14px; color: #FFFFFF; }
.dress-marca { font-family: 'Raleway', sans-serif; font-weight: 800; font-size: 2.3rem;
  letter-spacing: .32em; line-height: 1.1; margin-right: -.32em; }
.dress-linha { width: 64px; height: 3px; background: #B88A5E; margin: .7rem auto .6rem; border-radius: 2px; }
.dress-sub { font-family: 'Raleway', sans-serif; font-weight: 500; font-size: 1.05rem;
  letter-spacing: .08em; color: #E9E2D8; }

/* Passos numerados */
.dress-passo { display: flex; align-items: center; gap: .8rem; margin: 2.2rem 0 .6rem; }
.dress-numero { flex: none; width: 2.4rem; height: 2.4rem; border-radius: 50%;
  background: #8A5A3B; color: #FFFFFF; font-weight: 700; font-size: 1.2rem;
  display: flex; align-items: center; justify-content: center; }
.dress-titulo { font-family: 'Raleway', sans-serif; font-weight: 700; font-size: 1.45rem; color: #2B2B2B; }
.dress-dica { color: #5F5A54; font-size: 1.02rem; margin: -.2rem 0 .8rem 3.2rem; }
.dress-exemplo { background: #FFFFFF; border: 1px solid #E2D9CE; border-radius: 10px;
  padding: .9rem 1.1rem; font-size: 1.1rem; margin-top: .4rem; }
.dress-exemplo b { color: #8A5A3B; }
.dress-pronto { background: #EEF6EE; border: 2px solid #5E9B63; border-radius: 12px;
  padding: 1.1rem 1.3rem; font-size: 1.3rem; font-weight: 600; color: #24502A; margin: .6rem 0 1rem; }

/* Rótulos e campos maiores */
[data-testid="stWidgetLabel"] p { font-size: 1.1rem !important; font-weight: 600; }
[data-testid="stNumberInput"] input { font-size: 1.35rem !important; height: 3.2rem; }
[data-testid="stFileUploaderDropzone"] { padding: 2rem 1.2rem; border: 2px dashed #B88A5E;
  background: #FFFFFF; border-radius: 12px; }
[data-testid="stFileUploaderDropzone"] button { font-size: 1.05rem; padding: .6rem 1.2rem; }
/* Esconde o texto em inglês ("200MB per file") */
[data-testid="stFileUploaderDropzoneInstructions"] { display: none !important; }

/* Escolhas em formato de cartão grande */
[data-testid="stRadio"] [role="radiogroup"] { gap: .7rem; }
[data-testid="stRadio"], [data-testid="stRadioGroup"], [data-testid="stRadioGroup"] > div { width: 100%; }
[data-testid="stRadioOption"] { background: #FFFFFF; border: 2px solid #E2D9CE; box-sizing: border-box;
  border-radius: 12px; padding: 1rem 1.1rem; width: 100%; margin: 0 0 .6rem 0; cursor: pointer; }
[data-testid="stRadioOption"][data-selected="true"] { border-color: #8A5A3B; background: #F7F0E8; }
[data-testid="stRadioOption"] p { font-size: 1.15rem !important; }
[data-testid="stExpander"] { margin-top: 1rem; }

/* Botões grandes */
.stButton > button, [data-testid="stDownloadButton"] > button {
  min-height: 3.6rem; font-size: 1.25rem !important; font-weight: 700; border-radius: 12px; }
.stButton > button p, [data-testid="stDownloadButton"] > button p { font-size: 1.25rem !important; }

[data-testid="stExpander"] summary p { font-size: 1.05rem !important; }
</style>
"""

st.markdown(ESTILO, unsafe_allow_html=True)
st.markdown(
    """
    <div class="dress-topo">
      <div class="dress-marca">DRESS MÓVEIS</div>
      <div class="dress-linha"></div>
      <div class="dress-sub">Reajuste de tabelas de preço</div>
    </div>
    """,
    unsafe_allow_html=True,
)


def passo(numero, titulo, dica=None):
    st.markdown(
        f'<div class="dress-passo"><div class="dress-numero">{numero}</div>'
        f'<div class="dress-titulo">{titulo}</div></div>'
        + (f'<div class="dress-dica">{dica}</div>' if dica else ""),
        unsafe_allow_html=True,
    )


def erro_amigavel(mensagem, erro):
    st.error(mensagem)
    with st.expander("Detalhes para quem dá suporte"):
        st.code(f"{type(erro).__name__}: {erro}")


def miniatura_pdf(pdf_bytes):
    """Imagem da primeira página, para a pessoa ver que deu certo."""
    documento = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    imagem = documento[0].get_pixmap(matrix=pymupdf.Matrix(0.9, 0.9), alpha=False).tobytes("png")
    documento.close()
    return imagem


def reais(valor):
    return formatar_preco_brasileiro(valor)


def escolher_colunas_preco(pdf_bytes, colunas_documento):
    """Escolha das colunas de preço (dentro de "Mais opções").

    Todas as colunas do documento aparecem, com quantos preços cada uma
    tem, e a de mais preços já vem marcada. Retorna os nomes escolhidos,
    ou [] se o PDF não tiver colunas reconhecíveis.
    """
    documento_detect = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    colunas_busca = colunas_de_preco(documento_detect, colunas_documento)
    precos_por_coluna = contar_precos_por_coluna(documento_detect, colunas_busca)
    documento_detect.close()
    if not colunas_busca:
        st.caption("Não encontrei as colunas desta tabela para procurar os preços.")
        return []

    opcoes = [c["nome"] for c in colunas_busca]
    mais_precos = max(opcoes, key=lambda n: precos_por_coluna[n])
    selecionadas = st.multiselect(
        "Coluna onde estão os preços",
        options=opcoes,
        default=[mais_precos] if precos_por_coluna[mais_precos] else [],
        format_func=lambda n: f"{n} ({precos_por_coluna[n]} preço(s))",
        help="Já vem marcada a coluna com mais preços. Ao lado de cada coluna aparece quantos preços ela tem.",
        key="colunas_precos_pdf",
    )
    return [n for n in opcoes if n in selecionadas]


# ----------------------------------------------------------
# Passo 1: arquivo
# ----------------------------------------------------------

passo(
    1, "Envie a tabela de preços",
    "Clique no botão do quadro abaixo e escolha o arquivo (PDF ou Excel), "
    "ou arraste o arquivo para dentro do quadro.",
)
arquivo = st.file_uploader(
    "Arquivo da tabela (PDF ou Excel)",
    type=["pdf", "xlsx"],
    label_visibility="collapsed",
)

if arquivo is None:
    st.stop()

nome_arquivo = arquivo.name
extensao = Path(nome_arquivo).suffix.lower()
conteudo_arquivo = arquivo.getvalue()
# Identifica o arquivo pelo conteúdo, não só pelo nome.
id_arquivo = hashlib.sha256(conteudo_arquivo).hexdigest()

OPC_PDF = "📄  Tabela em PDF com os preços novos"
OPC_EXCEL = "📊  Planilha do Excel com os preços novos"
OPC_EXCEL_ORIGINAL = "📊  Planilha do Excel com os preços de hoje (sem reajuste)"

# ----------------------------------------------------------
# Passo 2: o que receber
# ----------------------------------------------------------

passo(2, "O que você quer receber?")
if extensao == ".pdf":
    escolha = st.radio(
        "O que você quer receber?",
        [OPC_PDF, OPC_EXCEL, OPC_EXCEL_ORIGINAL],
        label_visibility="collapsed",
        key="escolha_saida",
    )
else:
    escolha = OPC_EXCEL
    st.markdown(
        '<div class="dress-exemplo">📊 Você vai receber <b>a mesma planilha</b> com os preços novos.</div>',
        unsafe_allow_html=True,
    )

reajustar = escolha != OPC_EXCEL_ORIGINAL

# ----------------------------------------------------------
# Passo 3: reajuste
# ----------------------------------------------------------

numero_passo = 3
multiplicador = 1.0
if reajustar:
    passo(numero_passo, "Confira o reajuste", "Só mude este número se o reajuste for outro.")
    multiplicador = st.number_input(
        "Multiplicar os preços por",
        min_value=0.000001,
        value=2.383949988,
        step=0.01,
        format="%.9f",
        key="multiplicador",
    )
    exemplo = arredondar_sempre_para_cima(Decimal("100") * Decimal(str(multiplicador)))
    st.markdown(
        f'<div class="dress-exemplo">Exemplo: um produto de <b>R$ 100,00</b> '
        f'vai passar a custar <b>{reais(exemplo)}</b> '
        f'(o valor é sempre arredondado para cima, sem centavos).</div>',
        unsafe_allow_html=True,
    )
    numero_passo += 1

# ----------------------------------------------------------
# Mais opções (fechado): colunas, formato, planilha
# ----------------------------------------------------------

colunas_documento = []
colunas_manter = None
colunas_precos = []
formato_saida = "A4 horizontal + letras maiores"
deixar_fundo_branco = True
config_excel = None

with st.expander("⚙️  Mais opções (normalmente não precisa mexer)"):
    if extensao == ".pdf":
        documento_colunas = pymupdf.open(stream=conteudo_arquivo, filetype="pdf")
        colunas_documento = detectar_colunas(documento_colunas)
        documento_colunas.close()

        if colunas_documento:
            nomes_colunas_documento = [c["nome"] for c in colunas_documento]
            escolhidas = st.multiselect(
                "Colunas que aparecem no arquivo",
                options=nomes_colunas_documento,
                # Por padrão as tabelas TAB 2 e TAB 3 saem, como antes.
                default=[
                    n for n in nomes_colunas_documento
                    if not re.fullmatch(r"TAB\s*[23]", n, re.IGNORECASE)
                ],
                help="Tire uma coluna para ela não aparecer; as da direita encostam nas da esquerda.",
                key="colunas_manter_pdf",
            )
            colunas_manter = [n for n in nomes_colunas_documento if n in escolhidas]
        else:
            st.caption("Não encontrei os nomes das colunas desta tabela; o arquivo sai com todas.")

        if reajustar:
            colunas_precos = escolher_colunas_preco(conteudo_arquivo, colunas_documento)

        if escolha == OPC_PDF:
            formato_saida = st.radio(
                "Formato do PDF",
                ["A4 horizontal + letras maiores", "Manter layout original"],
                help="A4 horizontal deixa as letras maiores para imprimir; pode gerar mais páginas.",
                key="formato_saida_pdf",
            )
            deixar_fundo_branco = st.checkbox(
                "Fundo branco atrás dos elementos", value=True, key="fundo_branco"
            )
    else:
        try:
            workbook_preview = load_workbook(
                io.BytesIO(conteudo_arquivo), data_only=False,
                keep_links=True, rich_text=True,
            )
        except Exception as erro:
            erro_amigavel("Não consegui abrir esta planilha. Confira se é um arquivo do Excel (.xlsx).", erro)
            st.stop()

        st.caption(
            "Células com fórmula (ex.: =E80/3) ficam como estão. "
            "Gráficos e alguns formatos especiais podem se perder."
        )
        todas_abas = st.checkbox(
            "Procurar preços em todas as abas", value=True, key="todas_abas",
        )
        if todas_abas:
            nome_aba, linha_inicio = None, 1
            planilhas_previa = workbook_preview.worksheets
            pontuacao = {}
            for aba in planilhas_previa:
                for n, q in detectar_colunas_precos_excel(aba).items():
                    pontuacao[n] = pontuacao.get(n, 0) + q
            letras_opcoes = [get_column_letter(n) for n in sorted(pontuacao)]
            letras = st.multiselect(
                "Colunas com preços (em todas as abas)",
                options=letras_opcoes,
                default=letras_opcoes,
                format_func=lambda l: f"{l} ({pontuacao[column_index_from_string(l)]} preço(s))",
                key="colunas_excel_todas",
            )
        else:
            nome_aba = st.selectbox("Aba", workbook_preview.sheetnames, key="aba_excel")
            planilha_preview = workbook_preview[nome_aba]
            linha_inicio = st.number_input(
                "Linha onde começam os preços", min_value=1,
                max_value=max(1, planilha_preview.max_row), value=1, step=1,
                help="Exemplo: se o primeiro preço estiver em E5, informe 5.",
                key="linha_inicio_excel",
            )
            sugestoes = [get_column_letter(n) for n in detectar_colunas_precos_excel(planilha_preview)]
            letras = st.multiselect(
                "Colunas com preços",
                [get_column_letter(n) for n in range(1, planilha_preview.max_column + 1)],
                default=sugestoes,
                key="colunas_excel_aba",
            )
            planilhas_previa = [planilha_preview]

        numeros_colunas = [column_index_from_string(l) for l in letras]
        config_excel = (nome_aba, linha_inicio, numeros_colunas)

        # Prévia com a mesma regra da geração (só as primeiras linhas).
        LINHAS_PREVIA = 10
        dados_previa = []
        for planilha_atual in planilhas_previa:
            for letra, numero_coluna in zip(letras, numeros_colunas):
                for numero_linha in range(
                    linha_inicio, min(planilha_atual.max_row + 1, linha_inicio + LINHAS_PREVIA)
                ):
                    celula = planilha_atual.cell(numero_linha, numero_coluna)
                    valor_original = celula.value
                    if valor_original is None:
                        continue
                    if celula.is_date:
                        novo = "Não muda (data)"
                    elif e_formula(valor_original):
                        novo = str(valor_original) + " (fórmula mantida)"
                    else:
                        novo = calcular_novo_valor_excel(valor_original, multiplicador)
                        novo = "Não muda" if novo is None else novo
                    dados_previa.append({
                        "Aba": planilha_atual.title,
                        "Célula": letra + str(numero_linha),
                        "Hoje": str(valor_original),
                        "Novo": str(novo),
                    })
        if dados_previa:
            st.caption(f"Prévia das primeiras {LINHAS_PREVIA} linhas de cada coluna:")
            st.dataframe(pd.DataFrame(dados_previa), use_container_width=True, hide_index=True)

# ----------------------------------------------------------
# Último passo: gerar e baixar
# ----------------------------------------------------------

passo(numero_passo, "Gere e baixe o arquivo")

parametros = (
    id_arquivo, escolha, multiplicador if reajustar else None,
    tuple(colunas_manter or ()), tuple(colunas_precos),
    formato_saida if escolha == OPC_PDF else None,
    deixar_fundo_branco if escolha == OPC_PDF else None,
    repr(config_excel),
)

# Com o arquivo já pronto, o destaque vai para o "Baixar" (logo abaixo),
# para ninguém clicar em gerar de novo achando que é o de baixar.
_pronto = (st.session_state.get("resultado") or {}).get("parametros") == parametros
if st.button(
    "Gerar de novo" if _pronto else "Gerar arquivo",
    type="secondary" if _pronto else "primary",
    use_container_width=True,
):
    st.session_state.pop("resultado", None)
    try:
        with st.spinner("Preparando o arquivo... pode levar alguns segundos."):
            conferencias = []
            miniatura = None

            if extensao == ".pdf":
                if reajustar and not colunas_precos:
                    st.warning(
                        "Não encontrei preços para reajustar nesta tabela. "
                        "Abra **Mais opções** e confira a coluna onde estão os preços."
                    )
                    st.stop()

                if escolha == OPC_PDF:
                    dados, conferencias = atualizar_pdf_mantendo_layout(
                        arquivo_pdf=conteudo_arquivo,
                        multiplicador=multiplicador,
                        deixar_fundo_branco=deixar_fundo_branco,
                        formato_saida=formato_saida,
                        colunas_precos=colunas_precos,
                        colunas_documento=colunas_documento,
                        colunas_manter=colunas_manter,
                    )
                    miniatura = miniatura_pdf(dados)
                    nome_saida = Path(nome_arquivo).stem + "_precos_novos.pdf"
                    mime, rotulo = "application/pdf", "⬇️  Baixar a tabela em PDF"
                else:
                    if reajustar:
                        # Mesmo processo do PDF com preços novos, no layout original.
                        pdf_base, conferencias = atualizar_pdf_mantendo_layout(
                            arquivo_pdf=conteudo_arquivo,
                            multiplicador=multiplicador,
                            deixar_fundo_branco=False,
                            formato_saida="Manter layout original",
                            colunas_precos=colunas_precos,
                            colunas_documento=colunas_documento,
                            colunas_manter=colunas_manter,
                        )
                    elif colunas_documento:
                        pdf_base = remover_colunas(conteudo_arquivo, colunas_documento, colunas_manter)
                    else:
                        pdf_base = conteudo_arquivo
                    dados, _, _ = converter_pdf_para_excel(pdf_base)
                    miniatura = miniatura_pdf(pdf_base)
                    sufixo = "_precos_novos.xlsx" if reajustar else "_planilha.xlsx"
                    nome_saida = Path(nome_arquivo).stem + sufixo
                    mime, rotulo = MIME_XLSX, "⬇️  Baixar a planilha do Excel"
            else:
                nome_aba, linha_inicio, numeros_colunas = config_excel
                if not numeros_colunas:
                    st.warning(
                        "Não encontrei preços nesta planilha. "
                        "Abra **Mais opções** e escolha as colunas dos preços."
                    )
                    st.stop()
                dados, conferencias = atualizar_excel(
                    arquivo_excel=conteudo_arquivo,
                    nome_aba=nome_aba,
                    linha_inicio=linha_inicio,
                    numeros_colunas=numeros_colunas,
                    multiplicador=multiplicador,
                )
                conferencias = [c for c in conferencias if c["Tipo"] == "Valor multiplicado"]
                nome_saida = Path(nome_arquivo).stem + "_precos_novos.xlsx"
                mime, rotulo = MIME_XLSX, "⬇️  Baixar a planilha do Excel"

        st.session_state["resultado"] = {
            "parametros": parametros,
            "dados": dados,
            "nome": nome_saida,
            "mime": mime,
            "rotulo": rotulo,
            "conferencias": conferencias,
            "miniatura": miniatura,
            "reajustou": reajustar,
        }
        gerou = True
    except Exception as erro:
        gerou = False
        erro_amigavel(
            "Não consegui preparar o arquivo. Confira se é a tabela certa "
            "e tente de novo. Se continuar, peça ajuda a quem cuida do sistema.",
            erro,
        )
    if gerou:
        # Redesenha a tela para o botão "Gerar" já aparecer claro
        # e o destaque ficar no "Baixar".
        st.rerun()

resultado = st.session_state.get("resultado")
if resultado and resultado["parametros"] != parametros:
    st.info("Você mudou alguma escolha. Clique em **Gerar arquivo** de novo.")
elif resultado:
    quantidade = len(resultado["conferencias"])
    if resultado["reajustou"] and quantidade == 0:
        st.warning(
            "O arquivo foi gerado, mas nenhum preço foi reajustado. "
            "Abra **Mais opções** e confira a coluna dos preços."
        )
    else:
        texto = (
            f"✅ Pronto! {quantidade} preço(s) reajustado(s)."
            if resultado["reajustou"] else "✅ Pronto! A planilha está pronta."
        )
        st.markdown(f'<div class="dress-pronto">{texto}</div>', unsafe_allow_html=True)

    st.download_button(
        resultado["rotulo"],
        data=resultado["dados"],
        file_name=resultado["nome"],
        mime=resultado["mime"],
        type="primary",
        use_container_width=True,
    )

    if resultado["miniatura"]:
        st.image(resultado["miniatura"], caption="Como ficou a primeira página", width=520)

    if resultado["conferencias"]:
        with st.expander("Ver a lista de preços (antes e depois)"):
            st.dataframe(
                pd.DataFrame(resultado["conferencias"]).astype(str),
                use_container_width=True,
                hide_index=True,
            )
