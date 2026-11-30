import os
import re
import shutil
import subprocess
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
import pymupdf
from pypdf import PdfReader
from docx import Document
import openpyxl

W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

TABELA_PADRAO_GED13 = {
    ("Monofásico", 30):  ("A3", "6 mm²"),
    ("Monofásico", 32):  ("A3", "6 mm²"),
    ("Monofásico", 40):  ("A3", "10 mm²"),
    ("Monofásico", 50):  ("A4", "10 mm²"),
    ("Monofásico", 60):  ("A4", "16 mm²"),
    ("Monofásico", 63):  ("A4", "16 mm²"),
    ("Monofásico", 70):  ("A4", "16 mm²"),
    ("Bifásico", 40):    ("B3", "10 mm²"),
    ("Bifásico", 50):    ("B3", "10 mm²"),
    ("Bifásico", 63):    ("B3", "16 mm²"),
    ("Bifásico", 70):    ("B3", "16 mm²"),
    ("Trifásico", 30):   ("C7", "6 mm²"),
    ("Trifásico", 40):   ("C7", "10 mm²"),
    ("Trifásico", 50):   ("C7", "10 mm²"),
    ("Trifásico", 63):   ("C8", "16 mm²"),
    ("Trifásico", 70):   ("C8", "16 mm²"),
    ("Trifásico", 80):   ("C9", "25 mm²"),
    ("Trifásico", 100):  ("C10", "35 mm²"),
    ("Trifásico", 125):  ("C11", "50 mm²"),
    ("Trifásico", 150):  ("C12", "70 mm²"),
}


def parse_float_br(val_str: str) -> float:
    if not val_str:
        return 0.0
    clean = re.sub(r"[^\d,\.]", "", val_str)
    if "," in clean and "." in clean:
        clean = clean.replace(".", "").replace(",", ".")
    elif "," in clean:
        clean = clean.replace(",", ".")
    try:
        return float(clean)
    except ValueError:
        return 0.0


def format_float_br(val: float, decimals: int = 2) -> str:
    return f"{val:.{decimals}f}".replace(".", ",")


def limpar_nome_arquivo(nome: str) -> str:
    limpo = re.sub(r'[\\/*?:"<>|]', "", nome)
    limpo = re.sub(r"\s+", " ", limpo).strip()
    return limpo[:60].strip()


def encontrar_modelo(pasta_modelos: str, candidatos: list[str]) -> str | None:
    if not os.path.exists(pasta_modelos):
        return None
    mapa_lower = {arq.lower(): arq for arq in os.listdir(pasta_modelos)}
    for cand in candidatos:
        if cand.lower() in mapa_lower:
            return os.path.join(pasta_modelos, mapa_lower[cand.lower()])
    return None


def encontrar_modelo_diagrama(pasta_modelos: str) -> str | None:
    if not os.path.exists(pasta_modelos):
        return None
    for arq in sorted(os.listdir(pasta_modelos)):
        if not arq.startswith("~$") and arq.lower().endswith(".docx") and "diagrama" in arq.lower():
            return os.path.join(pasta_modelos, arq)
    return None


def _converter_lote_word_windows(pares_word: list[tuple[str, str]]):
    if not pares_word:
        return
    comandos_arquivos = []
    for orig_abs, pdf_abs in pares_word:
        orig_ps = orig_abs.replace("'", "''")
        pdf_ps = pdf_abs.replace("'", "''")
        comandos_arquivos.append(
            f"$doc = $word.Documents.Open('{orig_ps}', $false, $true); "
            f"$doc.ExportAsFixedFormat('{pdf_ps}', 17); "
            "$doc.Close($false);"
        )
    bloco_docs = " ".join(comandos_arquivos)
    ps_cmd = (
        "$ErrorActionPreference = 'Stop'; "
        "$word = New-Object -ComObject Word.Application; "
        "$word.Visible = $false; $word.DisplayAlerts = 0; "
        f"try {{ {bloco_docs} }} "
        "finally { $word.Quit(); [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null; }"
    )
    subprocess.run(["powershell", "-NoProfile", "-Command", ps_cmd], capture_output=True, text=True, timeout=60)


def _converter_lote_excel_windows(pares_excel: list[tuple[str, str]]):
    if not pares_excel:
        return
    comandos_arquivos = []
    for orig_abs, pdf_abs in pares_excel:
        orig_ps = orig_abs.replace("'", "''")
        pdf_ps = pdf_abs.replace("'", "''")
        comandos_arquivos.append(
            f"$wb = $excel.Workbooks.Open('{orig_ps}', 0, $true); "
            f"$wb.ExportAsFixedFormat(0, '{pdf_ps}'); "
            "$wb.Close($false);"
        )
    bloco_wbs = " ".join(comandos_arquivos)
    ps_cmd = (
        "$ErrorActionPreference = 'Stop'; "
        "$excel = New-Object -ComObject Excel.Application; "
        "$excel.Visible = $false; $excel.DisplayAlerts = $false; "
        f"try {{ {bloco_wbs} }} "
        "finally { $excel.Quit(); [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null; }"
    )
    subprocess.run(["powershell", "-NoProfile", "-Command", ps_cmd], capture_output=True, text=True, timeout=60)


def converter_lote_para_pdf(pares_origem_pdf: list[tuple[str, str]]) -> dict[str, bool]:
    """
    Converte todos os arquivos Word/Excel para PDF de uma única vez:
    - No Linux/Docker: passa todos os arquivos em uma única chamada do LibreOffice.
    - No Windows: abre 1 instância do Word para todos os .docx e 1 do Excel em paralelo.
    """
    if not pares_origem_pdf:
        return {}

    pares_abs = [(os.path.abspath(o), os.path.abspath(p)) for o, p in pares_origem_pdf]
    for _, pdf_abs in pares_abs:
        if os.path.exists(pdf_abs):
            os.remove(pdf_abs)

    # 1. LibreOffice em lote único (Linux / Docker)
    soffice = shutil.which("soffice")
    if soffice:
        por_pasta: dict[str, list[tuple[str, str]]] = {}
        for orig_abs, pdf_abs in pares_abs:
            pasta_dest = os.path.dirname(pdf_abs)
            por_pasta.setdefault(pasta_dest, []).append((orig_abs, pdf_abs))

        for pasta_dest, lista in por_pasta.items():
            origens = [o for o, _ in lista]
            subprocess.run(
                [soffice, "--headless", "--norestore", "--nofirststartwizard", "--convert-to", "pdf", "--outdir", pasta_dest, *origens],
                capture_output=True,
                text=True,
                timeout=60,
            )
            for orig_abs, pdf_abs in lista:
                gerado_padrao = os.path.join(pasta_dest, os.path.splitext(os.path.basename(orig_abs))[0] + ".pdf")
                if not os.path.exists(pdf_abs) and os.path.exists(gerado_padrao):
                    os.replace(gerado_padrao, pdf_abs)

        return {pdf_abs: os.path.exists(pdf_abs) for _, pdf_abs in pares_abs}

    # 2. Windows: 1 instância do Word + 1 instância do Excel rodando ao mesmo tempo
    if os.name == "nt":
        pares_word = [(o, p) for o, p in pares_abs if os.path.splitext(o)[1].lower() in (".doc", ".docx")]
        pares_excel = [(o, p) for o, p in pares_abs if os.path.splitext(o)[1].lower() in (".xls", ".xlsx")]

        with ThreadPoolExecutor(max_workers=2) as executor:
            fut_w = executor.submit(_converter_lote_word_windows, pares_word) if pares_word else None
            fut_e = executor.submit(_converter_lote_excel_windows, pares_excel) if pares_excel else None
            if fut_w:
                fut_w.result()
            if fut_e:
                fut_e.result()

        return {pdf_abs: os.path.exists(pdf_abs) for _, pdf_abs in pares_abs}

    return {pdf_abs: False for _, pdf_abs in pares_abs}


def converter_para_pdf(origem_path: str, pdf_path: str) -> bool:
    pdf_abs = os.path.abspath(pdf_path)
    res = converter_lote_para_pdf([(origem_path, pdf_abs)])
    return res.get(pdf_abs, False)


def extrair_texto_pdf(pdf_path: str) -> tuple[str, str]:
    texto_p1, texto_p2 = "", ""
    try:
        doc = pymupdf.open(pdf_path)
        if len(doc) > 0:
            texto_p1 = doc[0].get_text("text", sort=True) or ""
        if len(doc) > 1:
            texto_p2 = "\n".join((doc[i].get_text("text", sort=True) or "") for i in range(1, len(doc)))
        doc.close()
    except Exception:
        pass

    if not texto_p1.strip():
        with open(pdf_path, "rb") as f:
            reader = PdfReader(f)
            texto_p1 = reader.pages[0].extract_text() or ""
            texto_p2 = "\n".join((p.extract_text() or "") for p in reader.pages[1:])

    return texto_p1, texto_p2


def extrair_dados_nativiair(pdf_path: str, tecnico_nome_perfil: str, tecnico_reg_perfil: str) -> dict:
    texto_p1, texto_p2 = extrair_texto_pdf(pdf_path)

    def buscar(padrao: str, texto: str = texto_p1, default: str = "", dotall: bool = False) -> str:
        flags = re.IGNORECASE | re.MULTILINE | (re.DOTALL if dotall else 0)
        m = re.search(padrao, texto, flags=flags)
        return m.group(1).strip() if m else default

    bloco_cliente = buscar(r"DADOS DO CLIENTE(.*?)ENDEREÇO DA INSTALAÇÃO", texto_p1, dotall=True) or texto_p1
    tipo_pessoa = buscar(r"Tipo de pessoa\s+(\S+)", bloco_cliente).lower()
    razao_social = buscar(r"Raz[ãa]o social\s+(.+)", bloco_cliente)
    nome_completo = buscar(r"Nome completo\s+(.+)", bloco_cliente)
    cnpj = buscar(r"CNPJ\s+([\d\.\-/]+)", bloco_cliente)
    cpf = buscar(r"CPF\s+([\d\.\-/]+)", bloco_cliente)

    if "jur" in tipo_pessoa or razao_social:
        nome_cliente = razao_social or nome_completo
        cpf_cnpj = cnpj or cpf
    else:
        nome_cliente = nome_completo or razao_social
        cpf_cnpj = cpf or cnpj

    nome_cliente = re.split(
        r"\s{2,}|\b(?:Unidade consumidora|Concession[áa]ria|CPF|CNPJ|Tipo de pessoa)\b",
        nome_cliente,
        flags=re.IGNORECASE,
    )[0].strip()
    nome_cliente = re.sub(r"\s+", " ", nome_cliente)

    email = buscar(r"E-mail\s+(\S+@\S+)", bloco_cliente)
    telefone = buscar(r"(?:Celular|Telefone)\s+(\(?\d{2}\)?\s*[\d\-]+)", bloco_cliente)
    uc = buscar(r"Unidade consumidora\s+([\d\.\-]+)", texto_p1)

    bloco_end = buscar(r"ENDEREÇO DA INSTALAÇÃO(.*?)DADOS TÉCNICOS", texto_p1, dotall=True) or texto_p1
    cep = buscar(r"CEP\s+(\d{5}-?\d{3})", bloco_end)
    logradouro = buscar(r"Logradouro\s*(.+?)\s{2,}", bloco_end) or buscar(r"Logradouro\s*(.+?)\s+Número", bloco_end) or buscar(r"Logradouro\s*(.+)", bloco_end)
    numero = buscar(r"Número\s+(\S+)", bloco_end)
    complemento = buscar(r"Complemento\s+(.+?)\s{2,}", bloco_end) or buscar(r"Complemento\s+(.+?)\s+Bairro", bloco_end)
    bairro = buscar(r"Bairro\s+(.+?)(?:\s{2,}|\s+Cidade|$)", bloco_end)
    cidade = buscar(r"Cidade\s+(.+?)(?:\s{2,}|$)", bloco_end)
    uf = buscar(r"UF\s+([A-Z]{2})\b", bloco_end)

    partes_end = []
    if logradouro:
        end_base = f"{logradouro}, {numero}" if numero and numero not in ("—", "-") else logradouro
        partes_end.append(end_base)
    if complemento and complemento not in ("—", "-", ""):
        partes_end.append(f"({complemento})")
    if bairro and bairro not in ("—", "-", ""):
        partes_end.append(f"- {bairro}")
    endereco = re.sub(r"\s+", " ", " ".join(partes_end)).strip() or buscar(r"Endereço\s+(.+)", bloco_end)

    m_dms = re.search(r"Coordenadas \(DMS\)\s+([^\n]+)\n\s*([^\n]+)", bloco_end)
    coord_s = re.split(r"\s{2,}", m_dms.group(1).strip())[0] if m_dms else ""
    coord_w = re.split(r"\s{2,}", m_dms.group(2).strip())[0] if m_dms else ""

    bloco_tec = buscar(r"DADOS TÉCNICOS(.*?)(?:INFORMAÇÕES COMPLEMENTARES|RESPONSÁVEL TÉCNICO|COMENTÁRIOS|$)", texto_p1, dotall=True) or texto_p1
    tipo_conexao_raw = (
        buscar(r"(Monof[áa]sic[ao]|Bif[áa]sic[ao]|Trif[áa]sic[ao])", bloco_tec)
        or buscar(r"(Monof[áa]sic[ao]|Bif[áa]sic[ao]|Trif[áa]sic[ao])", texto_p1)
    )
    mapa_fases = {
        "monofásica": ("Monofásico", "1"), "monofasica": ("Monofásico", "1"),
        "monofásico": ("Monofásico", "1"), "monofasico": ("Monofásico", "1"),
        "bifásica": ("Bifásico", "2"), "bifasica": ("Bifásico", "2"),
        "bifásico": ("Bifásico", "2"), "bifasico": ("Bifásico", "2"),
        "trifásica": ("Trifásico", "3"), "trifasica": ("Trifásico", "3"),
        "trifásico": ("Trifásico", "3"), "trifasico": ("Trifásico", "3"),
    }
    fases_disjuntor, polos_padrao = mapa_fases.get(tipo_conexao_raw.lower(), (tipo_conexao_raw, "1"))

    tensao_uc_raw = buscar(r"\b(127|220|380)\s*V\b", bloco_tec) or buscar(r"\b(127|220|380)\s*V\b", texto_p1)
    disjuntor_raw = (
        buscar(r"Disjuntor do padrão\s+(\d+\s*A)", bloco_tec)
        or buscar(r"\b(\d{2,3}\s*A)\b", bloco_tec)
        or buscar(r"\b(\d{2,3}\s*A)\b", texto_p1)
    )
    disjuntor_amp = int(re.sub(r"\D", "", disjuntor_raw)) if disjuntor_raw else 0
    carga_instalada = buscar(r"Carga instalada\s+([\d,\.]+\s*kW)", bloco_tec) or buscar(r"([\d,\.]+\s*kW)\b", bloco_tec)

    padrao_cat, cabo_padrao = TABELA_PADRAO_GED13.get((fases_disjuntor, disjuntor_amp), ("", ""))

    area_modulos = buscar(r"Área de arranjo\s+([\d,\.]+)", bloco_tec) or buscar(r"([\d,\.]+)\s*m²", bloco_tec)
    pot_modulos_str = buscar(r"Potência dos módulos\s+([\d,\.]+)", bloco_tec) or buscar(r"([\d,\.]+)\s*kWp\b", bloco_tec)
    pot_inversores_str = buscar(r"Potência dos inversores\s+([\d,\.]+)", bloco_tec)
    if not pot_inversores_str:
        valores_kw = re.findall(r"([\d,\.]+)\s*kW\b", bloco_tec, flags=re.IGNORECASE)
        if valores_kw:
            pot_inversores_str = valores_kw[-1]

    tecnico_nome = tecnico_nome_perfil.strip() or "NÃO CONFIGURADO"
    tecnico_registro = tecnico_reg_perfil.strip()

    fichas = re.split(r"(?=FICHA TÉCNICA\s*(?:[—–-]|\n))", texto_p2)
    mods_modelos, mods_marcas, total_qnt_mod = [], [], 0
    invs_modelos, invs_marcas, total_qnt_inv = [], [], 0
    vnom_ca_val = 0.0
    qtd_dj_inv, corrente_dj_inv, cabo_ca_inv = "", "", ""

    for bloco in fichas:
        m_cab = re.search(r"FICHA TÉCNICA\s*(?:[—–-]\s*|\n\s*)(.+?)\s*\(([^)]+)\)", bloco)
        if not m_cab:
            continue
        modelo_item = re.sub(r"\s+", " ", m_cab.group(1)).strip()
        marca_item = re.sub(r"\s+", " ", m_cab.group(2)).strip()
        m_qtd = re.search(r"Quantidade no projeto\s+(\d+)", bloco)
        qtd_item = int(m_qtd.group(1)) if m_qtd else 0

        if "ENTRADA (CC)" in bloco or "SAÍDA (CA)" in bloco:
            if modelo_item not in invs_modelos:
                invs_modelos.append(modelo_item)
            if marca_item not in invs_marcas:
                invs_marcas.append(marca_item)
            total_qnt_inv += qtd_item

            if not vnom_ca_val:
                vnom_ca_val = parse_float_br(buscar(r"Vnom-ca\s+([\d,\.]+)\s*V", bloco))
            if not qtd_dj_inv:
                qtd_dj_inv = buscar(r"Qtd\.\s*disjuntor CA\s+(\d+)", bloco)
            if not corrente_dj_inv:
                val_dj = parse_float_br(buscar(r"Corrente do disjuntor CA\s+([\d,\.]+)\s*A", bloco))
                corrente_dj_inv = str(int(round(val_dj))) if val_dj else ""
            if not cabo_ca_inv:
                val_cabo = parse_float_br(buscar(r"Seção mínima do cabo\s+([\d,\.]+)\s*mm", bloco))
                if val_cabo:
                    cabo_num = str(int(val_cabo)) if val_cabo.is_integer() else format_float_br(val_cabo, 1)
                    cabo_ca_inv = f"{cabo_num} mm²"
        else:
            if modelo_item not in mods_modelos:
                mods_modelos.append(modelo_item)
            if marca_item not in mods_marcas:
                mods_marcas.append(marca_item)
            total_qnt_mod += qtd_item

    polos_inv = qtd_dj_inv or ("3" if "trif" in texto_p2.lower() else "1")
    if tensao_uc_raw == "380":
        tensao_padrao = "380" if polos_padrao in ("2", "3") else "220"
        tensao_inv_ca = "380" if polos_inv in ("2", "3") else "220"
    elif tensao_uc_raw == "127":
        tensao_padrao = "220" if polos_padrao in ("2", "3") else "127"
        tensao_inv_ca = "220" if polos_inv in ("2", "3") else "127"
    else:
        tensao_padrao = "380" if (polos_padrao in ("2", "3") and int(round(vnom_ca_val)) != 127) else "220"
        tensao_inv_ca = "380" if (polos_inv in ("2", "3") and int(round(vnom_ca_val)) != 127) else "220"

    disjuntor_padrao_diag = f"{polos_padrao}-{disjuntor_amp} A / {tensao_padrao} Vca" if disjuntor_amp else ""
    corrente_dj_ca_diag = f"{polos_inv}-{corrente_dj_inv} A / {tensao_inv_ca} Vca" if corrente_dj_inv else ""

    val_pico = parse_float_br(pot_modulos_str)
    val_inv = parse_float_br(pot_inversores_str)
    val_instalada = min(val_pico, val_inv) if (val_pico > 0 and val_inv > 0) else (val_inv or val_pico)

    potencia_pico = format_float_br(val_pico) if val_pico else pot_modulos_str
    potencia_inversor = format_float_br(val_inv) if val_inv else pot_inversores_str
    potencia_instalada = format_float_br(val_instalada)

    return {
        "{{nome_cliente}}": nome_cliente,
        "{{cliente}}": nome_cliente,
        "{{cpf_cnpj}}": cpf_cnpj,
        "{{uc}}": uc,
        "{{endereco}}": endereco,
        "{{endereço}}": endereco,
        "{{cep}}": cep,
        "{{municipio}}": cidade,
        "{{cidade}}": cidade,
        "{{estado}}": uf,
        "{{tecnico}}": tecnico_nome,
        "{{registro}}": tecnico_registro,
        "{{coordenadas s}}": coord_s,
        "{{coordenadas w}}": coord_w,
        "{{telefone}}": telefone,
        "{{email}}": email,
        "{{padrão}}": padrao_cat,
        "{{padrao}}": padrao_cat,
        "{{fases_disjuntor}}": fases_disjuntor,
        "{{cabo_padrão}}": cabo_padrao,
        "{{cabo_padrao}}": cabo_padrao,
        "{{cabo_ca}}": cabo_ca_inv,
        "{{carga_disjuntor}}": carga_instalada,
        "{{disjuntor}}": disjuntor_raw,
        "{{disjuntor_padrao}}": disjuntor_padrao_diag,
        "{{corrente_disjuntor_ca}}": corrente_dj_ca_diag,
        "{{qnt_modulos}}": str(total_qnt_mod) if total_qnt_mod else "",
        "{{marca_modulos}}": " / ".join(mods_marcas),
        "{{modelo_modulos}}": " / ".join(mods_modelos),
        "{{area_modulos}}": area_modulos,
        "{{qnt_inversor}}": str(total_qnt_inv) if total_qnt_inv else "",
        "{{marca_inversor}}": " / ".join(invs_marcas),
        "{{marca}}": " / ".join(invs_marcas),
        "{{modelo_inversor}}": " / ".join(invs_modelos),
        "{{modelo}}": " / ".join(invs_modelos),
        "{{potencia_pico}}": potencia_pico,
        "{{potencia_inversor}}": potencia_inversor,
        "{{potencia_instalada}}": potencia_instalada,
        "{{data}}": datetime.now().strftime("%d/%m/%Y"),
    }


def substituir_tags_texto(texto: str, mapa_tags: dict) -> str:
    resultado = texto
    for chave, valor in mapa_tags.items():
        resultado = re.sub(re.escape(chave), lambda _: valor, resultado, flags=re.IGNORECASE)
    return resultado


def _coletar_ts_proprios(p) -> list:
    ts = []
    tag_txbx, tag_p, tag_t = W_NS + "txbxContent", W_NS + "p", W_NS + "t"

    def percorrer(no):
        for filho in no:
            if filho.tag in (tag_txbx, tag_p):
                continue
            if filho.tag == tag_t:
                ts.append(filho)
            else:
                percorrer(filho)

    percorrer(p)
    return ts


def _substituir_nos_textos_xml(elemento, mapa_tags: dict, regex_termo: bool = False):
    ts = _coletar_ts_proprios(elemento)
    if not ts:
        return
    texto_completo = "".join(t.text or "" for t in ts)
    texto_original = texto_completo
    texto_completo = substituir_tags_texto(texto_completo, mapa_tags)

    if regex_termo:
        for padrao, valor in [
            (r"\bUC\b", mapa_tags.get("{{uc}}", "")),
            (r"\bCIDADE\b", mapa_tags.get("{{cidade}}", "")),
            (r"\bESTADO\b", mapa_tags.get("{{estado}}", "")),
            (r"\bDATA\b", mapa_tags.get("{{data}}", "")),
        ]:
            texto_completo = re.sub(padrao, lambda _: valor, texto_completo)

    if texto_completo.strip() == ".":
        texto_completo = "__________________________"

    if texto_completo != texto_original:
        ts[0].text = texto_completo
        ts[0].set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        for t in ts[1:]:
            t.text = ""


def preencher_docx(modelo: str, destino: str, mapa_tags: dict, regex_termo: bool = False):
    doc = Document(modelo)
    prot = doc.settings.element.find(W_NS + "documentProtection")
    if prot is not None:
        doc.settings.element.remove(prot)

    raizes = [doc.element.body] + [s.header._element for s in doc.sections] + [s.footer._element for s in doc.sections]
    for raiz in raizes:
        for tag in ("permStart", "permEnd"):
            for el in raiz.findall(".//" + W_NS + tag):
                if el.getparent() is not None:
                    el.getparent().remove(el)
        for sdt in raiz.findall(".//" + W_NS + "sdt"):
            sdt_pr = sdt.find(W_NS + "sdtPr")
            if sdt_pr is not None and sdt_pr.find(W_NS + "placeholder") is not None:
                sdt_pr.remove(sdt_pr.find(W_NS + "placeholder"))
            sdt_content = sdt.find(W_NS + "sdtContent")
            if sdt_content is not None and sdt_content.find(".//" + W_NS + "p") is None:
                _substituir_nos_textos_xml(sdt_content, mapa_tags, regex_termo=regex_termo)
        for p in raiz.findall(".//" + W_NS + "p"):
            _substituir_nos_textos_xml(p, mapa_tags, regex_termo=regex_termo)

    doc.save(destino)


def preencher_xlsx(modelo: str, destino: str, mapa_tags: dict):
    wb = openpyxl.load_workbook(modelo)
    for ws in wb.worksheets:
        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                val = ws.cell(r, c).value
                if isinstance(val, str) and "{{" in val:
                    ws.cell(r, c).value = substituir_tags_texto(val, mapa_tags)
    wb.save(destino)


def _gerar_documentos_rge(
    mapa: dict,
    pasta_modelos: str,
    pasta_destino: str,
    eh_fast_track: bool,
) -> tuple[str, list[dict]]:
    modelo_f = encontrar_modelo(pasta_modelos, ["Anexo F -.xlsx", "Anexo F.xlsx"])
    modelo_e = encontrar_modelo(
        pasta_modelos,
        ["Anexo E FAST TRACK -.docx", "Anexo E FAST TRACK.docx"]
        if eh_fast_track
        else ["Anexo E SEM FAST TRACK -.docx", "Anexo E SEM FAST TRACK.docx"],
    )
    modelo_termo = encontrar_modelo(pasta_modelos, ["TERMO DE ACEITE -.docx", "TERMO DE ACEITE.docx", "Termo de aceite -.docx"])
    modelo_diag = encontrar_modelo_diagrama(pasta_modelos)

    if not modelo_f or not modelo_e:
        raise RuntimeError("Modelos base da RGE (Anexo F / Anexo E) não encontrados na pasta MODELOS.")

    cliente = limpar_nome_arquivo(mapa["{{nome_cliente}}"] or "Cliente_Sem_Nome")
    os.makedirs(pasta_destino, exist_ok=True)

    itens_pipeline = []
    pares_conversao = []

    # 1. Anexo F
    f_xlsx_abs = os.path.join(pasta_destino, f"Anexo F - {cliente}.xlsx")
    f_pdf = f"Anexo F - {cliente}.pdf"
    f_pdf_abs = os.path.join(pasta_destino, f_pdf)
    preencher_xlsx(modelo_f, f_xlsx_abs, mapa)
    itens_pipeline.append((f_xlsx_abs, "Anexo F", f_pdf, f_pdf_abs))
    pares_conversao.append((f_xlsx_abs, f_pdf_abs))

    # 2. Anexo E
    sufixo_e = "Anexo E FAST TRACK" if eh_fast_track else "Anexo E SEM FAST TRACK"
    e_docx_abs = os.path.join(pasta_destino, f"{sufixo_e} - {cliente}.docx")
    e_pdf = f"{sufixo_e} - {cliente}.pdf"
    e_pdf_abs = os.path.join(pasta_destino, e_pdf)
    preencher_docx(modelo_e, e_docx_abs, mapa)
    itens_pipeline.append((e_docx_abs, sufixo_e, e_pdf, e_pdf_abs))
    pares_conversao.append((e_docx_abs, e_pdf_abs))

    # 3. Termo de Aceite
    if eh_fast_track and modelo_termo:
        t_docx_abs = os.path.join(pasta_destino, f"TERMO DE ACEITE - {cliente}.docx")
        t_pdf = f"TERMO DE ACEITE - {cliente}.pdf"
        t_pdf_abs = os.path.join(pasta_destino, t_pdf)
        preencher_docx(modelo_termo, t_docx_abs, mapa, regex_termo=True)
        itens_pipeline.append((t_docx_abs, "Termo de Aceite", t_pdf, t_pdf_abs))
        pares_conversao.append((t_docx_abs, t_pdf_abs))

    # 4. Diagrama Unifilar
    if modelo_diag:
        d_docx_abs = os.path.join(pasta_destino, f"DIAGRAMA - {cliente}.docx")
        d_pdf = f"DIAGRAMA - {cliente}.pdf"
        d_pdf_abs = os.path.join(pasta_destino, d_pdf)
        preencher_docx(modelo_diag, d_docx_abs, mapa)
        itens_pipeline.append((d_docx_abs, "Diagrama Unifilar", d_pdf, d_pdf_abs))
        pares_conversao.append((d_docx_abs, d_pdf_abs))

    # Converte todos os arquivos em lote único
    status_pdfs = converter_lote_para_pdf(pares_conversao)

    arquivos_gerados = []
    for edit_abs, tit_pdf, arq_pdf, pdf_abs in itens_pipeline:
        if os.path.exists(edit_abs):
            try:
                os.remove(edit_abs)
            except Exception:
                pass
        if status_pdfs.get(os.path.abspath(pdf_abs)):
            arquivos_gerados.append({"titulo": tit_pdf, "arquivo": arq_pdf, "tipo": "pdf"})

    return cliente, arquivos_gerados


def processar_projeto_rge(
    pdf_nativiair_path: str,
    pasta_modelos: str,
    pasta_destino: str,
    eh_fast_track: bool,
    tecnico_nome: str,
    tecnico_registro: str,
) -> dict:
    mapa = extrair_dados_nativiair(pdf_nativiair_path, tecnico_nome, tecnico_registro)
    cliente, arquivos_gerados = _gerar_documentos_rge(mapa, pasta_modelos, pasta_destino, eh_fast_track)

    dados_estruturados = {
        "cliente_nome": mapa["{{nome_cliente}}"],
        "cpf_cnpj": mapa["{{cpf_cnpj}}"],
        "email": mapa["{{email}}"],
        "telefone": mapa["{{telefone}}"],
        "uc": mapa["{{uc}}"],
        "endereco": mapa["{{endereco}}"],
        "cidade": mapa["{{cidade}}"],
        "cep": mapa["{{cep}}"],
        "potencia_kw": mapa["{{potencia_instalada}}"],
        "potencia_modulos_kwp": mapa["{{potencia_pico}}"],
        "qtd_modulos": mapa["{{qnt_modulos}}"],
        "marca_modulo": mapa["{{marca_modulos}}"],
        "modelo_modulo": mapa["{{modelo_modulos}}"],
        "qtd_inversores": mapa["{{qnt_inversor}}"],
        "marca_inversor": mapa["{{marca_inversor}}"],
        "modelo_inversor": mapa["{{modelo_inversor}}"],
        "padrao_ged13": f"{mapa['{{fases_disjuntor}}'].upper()} - {mapa['{{disjuntor}}'].replace(' ', '')}".strip(" -"),
    }

    return {
        "cliente_nome": cliente,
        "uc": mapa["{{uc}}"],
        "potencia_kw": mapa["{{potencia_instalada}}"],
        "padrao_ged13": f"{mapa['{{padrão}}']} ({mapa['{{fases_disjuntor}}']} {mapa['{{disjuntor}}']})".strip(),
        "dados": dados_estruturados,
        "arquivos": arquivos_gerados,
    }


def processar_projeto_rge_manual(
    dados_form: dict,
    pasta_modelos: str,
    pasta_destino: str,
    eh_fast_track: bool = True,
    tecnico_nome: str = "",
    tecnico_registro: str = "",
) -> dict:
    cliente_nome = (dados_form.get("cliente_nome") or "CLIENTE").strip()
    cpf_cnpj = dados_form.get("cpf_cnpj", "").strip()
    rg = dados_form.get("rg", "").strip()
    email = dados_form.get("email", "").strip()
    telefone = dados_form.get("telefone", "").strip()
    uc = dados_form.get("uc", "").strip()
    endereco_base = dados_form.get("endereco", "").strip()
    bairro = dados_form.get("bairro", "").strip()
    cidade_raw = dados_form.get("cidade", "").strip()
    cep = dados_form.get("cep", "").strip()
    padrao_raw = dados_form.get("padrao_ged13", "TRIFÁSICO - 3F-50A").strip()

    endereco_completo = f"{endereco_base} - {bairro}" if (endereco_base and bairro and bairro.lower() not in endereco_base.lower()) else endereco_base

    cidade = cidade_raw
    uf = dados_form.get("estado", "").strip().upper()
    m_cid_uf = re.match(r"^(.+?)\s*[/\-]\s*([A-Za-z]{2})$", cidade_raw)
    if m_cid_uf:
        cidade = m_cid_uf.group(1).strip()
        if not uf:
            uf = m_cid_uf.group(2).strip().upper()

    p_low = padrao_raw.lower()
    if "trif" in p_low or "3f" in p_low:
        fases_disjuntor, polos_padrao, tensao_padrao = "Trifásico", "3", "380"
    elif "bif" in p_low or "2f" in p_low:
        fases_disjuntor, polos_padrao, tensao_padrao = "Bifásico", "2", "380"
    else:
        fases_disjuntor, polos_padrao, tensao_padrao = "Monofásico", "1", "220"

    m_amp = re.search(r"(\d{2,3})\s*A", padrao_raw, flags=re.IGNORECASE)
    disjuntor_amp = int(m_amp.group(1)) if m_amp else 0
    disjuntor_raw = f"{disjuntor_amp} A" if disjuntor_amp else ""
    padrao_cat, cabo_padrao = TABELA_PADRAO_GED13.get((fases_disjuntor, disjuntor_amp), ("", ""))
    disjuntor_padrao_diag = f"{polos_padrao}-{disjuntor_amp} A / {tensao_padrao} Vca" if disjuntor_amp else ""

    val_inv = parse_float_br(dados_form.get("potencia_kw", ""))
    val_pico = parse_float_br(dados_form.get("potencia_modulos_kwp", ""))
    val_instalada = min(val_pico, val_inv) if (val_pico > 0 and val_inv > 0) else (val_inv or val_pico)

    potencia_inversor = format_float_br(val_inv) if val_inv else dados_form.get("potencia_kw", "").strip()
    potencia_pico = format_float_br(val_pico) if val_pico else dados_form.get("potencia_modulos_kwp", "").strip()
    potencia_instalada = format_float_br(val_instalada) if val_instalada else potencia_inversor

    qtd_modulos = str(dados_form.get("qtd_modulos", "")).strip()
    marca_modulo = dados_form.get("marca_modulo", "").strip()
    modelo_modulo = dados_form.get("modelo_modulo", "").strip()
    qtd_inversores = str(dados_form.get("qtd_inversores", "1")).strip()
    marca_inversor = dados_form.get("marca_inversor", "").strip()
    modelo_inversor = dados_form.get("modelo_inversor", "").strip()

    mapa = {
        "{{nome_cliente}}": cliente_nome,
        "{{cliente}}": cliente_nome,
        "{{cpf_cnpj}}": cpf_cnpj,
        "{{rg}}": rg,
        "{{uc}}": uc,
        "{{endereco}}": endereco_completo,
        "{{endereço}}": endereco_completo,
        "{{cep}}": cep,
        "{{municipio}}": cidade,
        "{{cidade}}": cidade,
        "{{estado}}": uf,
        "{{tecnico}}": tecnico_nome.strip() or "NÃO CONFIGURADO",
        "{{registro}}": tecnico_registro.strip(),
        "{{coordenadas s}}": "",
        "{{coordenadas w}}": "",
        "{{telefone}}": telefone,
        "{{email}}": email,
        "{{padrão}}": padrao_cat,
        "{{padrao}}": padrao_cat,
        "{{fases_disjuntor}}": fases_disjuntor,
        "{{cabo_padrão}}": cabo_padrao,
        "{{cabo_padrao}}": cabo_padrao,
        "{{cabo_ca}}": cabo_padrao,
        "{{carga_disjuntor}}": f"{potencia_instalada} kW" if potencia_instalada else "",
        "{{disjuntor}}": disjuntor_raw,
        "{{disjuntor_padrao}}": disjuntor_padrao_diag,
        "{{corrente_disjuntor_ca}}": "",
        "{{qnt_modulos}}": qtd_modulos,
        "{{marca_modulos}}": marca_modulo,
        "{{modelo_modulos}}": modelo_modulo,
        "{{area_modulos}}": "",
        "{{qnt_inversor}}": qtd_inversores,
        "{{marca_inversor}}": marca_inversor,
        "{{marca}}": marca_inversor,
        "{{modelo_inversor}}": modelo_inversor,
        "{{modelo}}": modelo_inversor,
        "{{potencia_pico}}": potencia_pico,
        "{{potencia_inversor}}": potencia_inversor,
        "{{potencia_instalada}}": potencia_instalada,
        "{{data}}": datetime.now().strftime("%d/%m/%Y"),
    }

    cliente, arquivos_gerados = _gerar_documentos_rge(mapa, pasta_modelos, pasta_destino, eh_fast_track)

    return {
        "cliente_nome": cliente,
        "uc": uc,
        "potencia_kw": potencia_instalada,
        "padrao_ged13": f"{padrao_cat} ({fases_disjuntor} {disjuntor_raw})".strip() if padrao_cat else padrao_raw,
        "dados": dados_form,
        "arquivos": arquivos_gerados,
    }