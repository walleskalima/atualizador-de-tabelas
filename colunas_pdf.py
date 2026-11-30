"""Detecta as colunas de uma tabela em PDF e remove as escolhidas.

As colunas vêm da linha de cabeçalho (ex.: PRODUTOS, DIMENSÕES, CORES,
CIF). Os limites entre colunas ficam onde quase nenhum texto ou imagem do
documento atravessa. Ao remover uma coluna, as da direita encostam nas da
esquerda; títulos que atravessavam a coluna removida são reescritos na
posição nova.
"""

import re

import pymupdf


# ----------------------------------------------------------
# Trechos de texto
# ----------------------------------------------------------

def segmentos_do_span(span, fator=0.6):
    """Divide um span (do 'rawdict') onde há um espaço grande entre letras.

    Ao salvar, o PDF pode juntar textos vizinhos num só span (ex.:
    "AMADEIRADO      R$"). Separados, cada pedaço volta a ser tratado
    como o texto independente que é. Retorna [{'texto', 'x0', 'x1'}].
    """
    chars = span.get("chars", [])
    tamanho = span.get("size", 10) or 10
    segmentos = []
    inicio = ultimo = None
    for i, c in enumerate(chars):
        if c["c"].isspace():
            continue
        if ultimo is not None and c["bbox"][0] - chars[ultimo]["bbox"][2] > tamanho * fator:
            segmentos.append((inicio, ultimo))
            inicio = None
        if inicio is None:
            inicio = i
        ultimo = i
    if inicio is not None:
        segmentos.append((inicio, ultimo))
    return [
        {
            "texto": "".join(c["c"] for c in chars[a:b + 1]),
            "x0": chars[a]["bbox"][0],
            "x1": chars[b]["bbox"][2],
        }
        for a, b in segmentos
    ]


# ----------------------------------------------------------
# Detecção
# ----------------------------------------------------------

def _parece_rotulo(texto):
    texto = texto.strip()
    letras = [c for c in texto if c.isalpha()]
    if not letras or len(texto) > 30:
        return False
    maiusculas = sum(1 for c in letras if c.isupper())
    return maiusculas / len(letras) >= 0.8


def _linha_de_cabecalho(pagina):
    """Spans da linha de cabeçalho mais alta da página, ou None."""
    linhas = {}
    for bloco in pagina.get_text("dict").get("blocks", []):
        if bloco.get("type") != 0:
            continue
        for linha in bloco.get("lines", []):
            for span in linha.get("spans", []):
                if not span.get("text", "").strip():
                    continue
                chave = round(span["origin"][1] / 2)
                linhas.setdefault(chave, []).append(span)

    for chave in sorted(linhas):
        spans = sorted(linhas[chave], key=lambda s: s["bbox"][0])
        if len(spans) >= 3 and all(_parece_rotulo(s["text"]) for s in spans):
            return spans
    return None


def _cobertura(documento, largura, ignorar):
    """Quantos textos/imagens atravessam cada x (de ponto em ponto)."""
    contagem = [0] * (int(largura) + 2)
    for pagina in documento:
        caixas = []
        for bloco in pagina.get_text("dict").get("blocks", []):
            if bloco.get("type") != 0:
                continue
            for linha in bloco.get("lines", []):
                for span in linha.get("spans", []):
                    if span.get("text", "").strip():
                        caixas.append(tuple(span["bbox"]))
        for info in pagina.get_image_info():
            caixas.append(tuple(info["bbox"]))
        for x0, y0, x1, y1 in caixas:
            if (pagina.number, round(x0), round(y0)) in ignorar:
                continue
            for x in range(max(0, int(x0) + 1), min(len(contagem), int(x1))):
                contagem[x] += 1
    return contagem


def detectar_colunas(documento):
    """Lista de colunas [{'nome', 'x0', 'x1'}] ou [] se não houver cabeçalho."""
    for pagina in documento:
        spans = _linha_de_cabecalho(pagina)
        if spans:
            break
    else:
        return []

    largura = pagina.rect.width
    ignorar = {(pagina.number, round(s["bbox"][0]), round(s["bbox"][1])) for s in spans}
    contagem = _cobertura(documento, largura, ignorar)

    limites = [0.0]
    for esquerda, direita in zip(spans, spans[1:]):
        inicio = int(esquerda["bbox"][2]) + 1
        fim = int(direita["bbox"][0])
        if fim <= inicio:
            limites.append((esquerda["bbox"][2] + direita["bbox"][0]) / 2)
            continue
        menor = min(contagem[inicio:fim])
        # Meio do maior trecho com a menor cobertura.
        melhor, atual = (inicio, inicio), None
        for x in range(inicio, fim + 1):
            if x < fim and contagem[x] == menor:
                atual = (atual[0], x) if atual else (x, x)
            else:
                if atual and atual[1] - atual[0] > melhor[1] - melhor[0]:
                    melhor = atual
                atual = None
        if contagem[melhor[0]] != menor:
            melhor = next((x, x) for x in range(inicio, fim) if contagem[x] == menor)
        limites.append((melhor[0] + melhor[1]) / 2 + 0.5)
    limites.append(largura)

    return [
        {"nome": re.sub(r"\s+", " ", s["text"]).strip(), "x0": limites[i], "x1": limites[i + 1]}
        for i, s in enumerate(spans)
    ]


# ----------------------------------------------------------
# Remoção
# ----------------------------------------------------------

def _mapear_x(x, colunas, manter):
    """Posição x da página original -> posição na página sem as colunas removidas."""
    deslocamento = 0.0
    for coluna in colunas:
        dentro = coluna["x0"] <= x <= coluna["x1"]
        if coluna["nome"] in manter:
            if dentro:
                return deslocamento + (x - coluna["x0"])
            deslocamento += coluna["x1"] - coluna["x0"]
        elif dentro:
            return deslocamento
    return deslocamento


def _cor_tupla(cor):
    return (((cor >> 16) & 255) / 255, ((cor >> 8) & 255) / 255, (cor & 255) / 255)


def remover_colunas(pdf_bytes, colunas, manter):
    """Novo PDF só com as colunas cujos nomes estão em `manter`."""
    manter = set(manter)
    removidas = [c for c in colunas if c["nome"] not in manter]
    mantidas = [c for c in colunas if c["nome"] in manter]
    if not removidas or not mantidas:
        return pdf_bytes

    origem = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    saida = pymupdf.open()

    for pagina in origem:
        altura = pagina.rect.height
        largura = pagina.rect.width

        # Textos que atravessam coluna removida e coluna mantida (títulos
        # de seção, título da página): tira da página e reescreve depois.
        reescrever = []
        obstaculos = [pymupdf.Rect(i["bbox"]) for i in pagina.get_image_info()]
        for bloco in pagina.get_text("rawdict").get("blocks", []):
            if bloco.get("type") != 0:
                continue
            for linha in bloco.get("lines", []):
                for span in linha.get("spans", []):
                    # Cada pedaço do span separado: textos vizinhos que o
                    # PDF juntou num span só são decididos um a um.
                    for seg in segmentos_do_span(span):
                        x0, x1 = seg["x0"], seg["x1"]
                        y0, y1 = span["bbox"][1], span["bbox"][3]

                        def sobrepoe(c):
                            return min(x1, c["x1"]) - max(x0, c["x0"]) > 1

                        toca_mantidas = sum(1 for c in mantidas if sobrepoe(c))
                        toca_removida = any(sobrepoe(c) for c in removidas)
                        # Título centralizado na página que passa por mais de
                        # uma coluna: precisa ser centralizado de novo.
                        centralizado = (
                            toca_mantidas >= 2
                            and abs((x0 + x1) / 2 - largura / 2) < largura * 0.12
                        )
                        if toca_mantidas and (toca_removida or centralizado):
                            reescrever.append({
                                "texto": seg["texto"].strip(),
                                "bbox": (x0, y0, x1, y1),
                                "origin": span["origin"],
                                "size": span["size"],
                                "flags": span.get("flags", 0),
                                "font": span.get("font", ""),
                                "color": span.get("color", 0),
                            })
                            # Um pouco para dentro, para não apagar letras
                            # de textos encostados (ex.: o preço ao lado).
                            pagina.add_redact_annot(
                                pymupdf.Rect(x0 + 0.5, y0, x1 - 0.5, y1), fill=False
                            )
                        else:
                            obstaculos.append(pymupdf.Rect(x0, y0, x1, y1))
        if reescrever:
            pagina.apply_redactions(
                images=pymupdf.PDF_REDACT_IMAGE_NONE,
                graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
                text=pymupdf.PDF_REDACT_TEXT_REMOVE,
            )

        nova_largura = sum(c["x1"] - c["x0"] for c in mantidas)
        nova = saida.new_page(width=nova_largura, height=altura)

        x_destino = 0.0
        for coluna in mantidas:
            w = coluna["x1"] - coluna["x0"]
            nova.show_pdf_page(
                pymupdf.Rect(x_destino, 0, x_destino + w, altura),
                origem,
                pagina.number,
                clip=pymupdf.Rect(coluna["x0"], 0, coluna["x1"], altura),
            )
            x_destino += w

        escrita = pymupdf.TextWriter(nova.rect)
        for span in reescrever:
            texto = span["texto"]
            negrito = bool(int(span.get("flags", 0)) & 16) or "bold" in span.get("font", "").lower()
            # Fonte embutida pelo TextWriter: não depende de nomes de fonte
            # ("helv"/"hebo") que o PDF de origem já possa ter usado.
            fonte = pymupdf.Font("hebo" if negrito else "helv")
            x0, y0, x1, y1 = span["bbox"]

            # Espaço livre na mesma altura: entre o que fica à esquerda
            # (ex.: logo) e o que fica à direita, já na posição nova.
            def mesma_linha(o):
                sobreposicao = min(o.y1, y1) - max(o.y0, y0)
                return sobreposicao > 0.4 * min(o.height, y1 - y0)

            na_linha = [o for o in obstaculos if mesma_linha(o)]
            esquerda = max(
                [_mapear_x(o.x1, colunas, manter) for o in na_linha if o.x1 <= x0 + 1],
                default=0.0,
            ) + 3
            direita = min(
                [_mapear_x(o.x0, colunas, manter) for o in na_linha if o.x0 >= x1 - 1],
                default=nova_largura,
            ) - 3

            def medir(tamanho):
                return fonte.text_length(texto, fontsize=tamanho) * 1.02

            tamanho = span["size"]
            largura_texto = medir(tamanho)
            while largura_texto > direita - esquerda and tamanho > 6:
                tamanho -= 0.5
                largura_texto = medir(tamanho)

            centro = (x0 + x1) / 2
            if abs(centro - largura / 2) < largura * 0.12:
                x = (nova_largura - largura_texto) / 2  # estava centralizado
            else:
                x = _mapear_x(x0, colunas, manter)
            x = max(esquerda, min(x, direita - largura_texto))

            escrita.append(
                pymupdf.Point(x, span["origin"][1]), texto,
                font=fonte, fontsize=tamanho,
            )
            escrita.color = _cor_tupla(span.get("color", 0))
            escrita.write_text(nova)
            escrita = pymupdf.TextWriter(nova.rect)

    resultado = saida.tobytes(garbage=4, deflate=True)
    saida.close()
    origem.close()
    return resultado
