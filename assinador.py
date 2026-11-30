import os
import pymupdf

pymupdf.TOOLS.mupdf_display_errors(False)


def _inserir_imagem(pagina, centro_x: float, base_y: float, imagem_path: str, offset_y: float = 9):
    largura = 110
    altura = 45
    x0 = centro_x - (largura / 2)
    y0 = base_y - altura + offset_y
    retangulo = pymupdf.Rect(x0, y0, x0 + largura, y0 + altura)
    pagina.insert_image(retangulo, filename=imagem_path)


def assinar_pdf(
    pdf_entrada: str,
    pdf_saida: str,
    imagem_assinatura: str,
    modo: str = "cliente",
    tipo_doc: str = "",
) -> bool:
    """
    Modos de assinatura:
    - 'cliente': TRT assinada apenas acima do Contratante; Anexo E normal (2 lugares); Termo normal.
    - 'procuracao': TRT assinada nos 2 lugares (Responsável Técnico + Contratante); Anexo E normal; Termo normal.
    - 'none': não assina.
    Anexo F e Diagrama Unifilar nunca são assinados.
    """
    if not imagem_assinatura or modo == "none":
        return False

    if modo == "auto":
        modo = "procuracao"

    if modo not in ("cliente", "procuracao"):
        return False

    tipo = (tipo_doc or "").strip().lower()
    if tipo not in ("anexo_e", "termo", "trt"):
        return False

    doc = pymupdf.open(pdf_entrada)
    assinado = False

    if tipo == "anexo_e":
        for pagina in doc:
            ocorrencias = pagina.search_for("Assinatura do Responsável")
            for rect in ocorrencias:
                centro_x = (rect.x0 + rect.x1) / 2
                _inserir_imagem(pagina, centro_x=centro_x, base_y=rect.y0, imagem_path=imagem_assinatura, offset_y=-4)
                assinado = True

    elif tipo == "termo":
        for pagina in reversed(doc):
            ocorrencias = pagina.search_for("Assinatura do Titular:")
            if ocorrencias:
                rect = ocorrencias[0]
                _inserir_imagem(pagina, centro_x=rect.x1 + 115, base_y=rect.y1, imagem_path=imagem_assinatura, offset_y=2)
                assinado = True
                break

    elif tipo == "trt":
        for pagina in reversed(doc):
            ocorrencias_rt = pagina.search_for("Responsável Técnico:")
            ocorrencias_cont = pagina.search_for("Contratante:")

            if ocorrencias_rt or ocorrencias_cont:
                rect_rt = ocorrencias_rt[0] if ocorrencias_rt else None

                if modo == "procuracao" and rect_rt:
                    _inserir_imagem(
                        pagina,
                        centro_x=rect_rt.x0 + 85,
                        base_y=rect_rt.y0,
                        imagem_path=imagem_assinatura,
                        offset_y=9,
                    )
                    assinado = True

                rect_cont = None
                if ocorrencias_cont:
                    if rect_rt:
                        rect_cont = next((r for r in ocorrencias_cont if abs(r.y0 - rect_rt.y0) < 25), ocorrencias_cont[0])
                    else:
                        rect_cont = ocorrencias_cont[0]

                if rect_cont:
                    base_y_cont = rect_rt.y0 if (rect_rt and abs(rect_cont.y0 - rect_rt.y0) < 25) else rect_cont.y0
                    _inserir_imagem(
                        pagina,
                        centro_x=rect_cont.x0 + 80,
                        base_y=base_y_cont,
                        imagem_path=imagem_assinatura,
                        offset_y=9,
                    )
                    assinado = True
                elif modo == "procuracao" and rect_rt:
                    _inserir_imagem(
                        pagina,
                        centro_x=rect_rt.x0 + 360,
                        base_y=rect_rt.y0,
                        imagem_path=imagem_assinatura,
                        offset_y=9,
                    )
                    assinado = True

                if assinado:
                    break

    if assinado:
        temp_out = f"{pdf_saida}.tmp.pdf"
        try:
            doc.save(temp_out, garbage=4, deflate=True)
        except Exception:
            doc.save(temp_out)
        doc.close()

        if os.path.exists(temp_out):
            os.replace(temp_out, pdf_saida)
    else:
        doc.close()

    return assinado