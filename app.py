import os
import json
import uuid
import shutil
import zipfile
import html as html_lib
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from fastapi import FastAPI, Request, Form, UploadFile, File, HTTPException
from fastapi.responses import HTMLResponse, RedirectResponse, FileResponse
from starlette.middleware.sessions import SessionMiddleware

from database import (
    init_db,
    get_conn,
    hash_senha,
    verificar_senha,
    contar_projetos_mes_atual,
    registrar_uso_projeto,
)
import rge_engine
from rge_engine import processar_projeto_rge, limpar_nome_arquivo
from assinador import assinar_pdf

app = FastAPI(title="LiberaSol - Gestão de Projetos Solares")
app.add_middleware(SessionMiddleware, secret_key=os.environ.get("SECRET_KEY", "chave-secreta-trocar-em-producao-2026"))

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
PASTA_MODELOS = os.path.join(BASE_DIR, "MODELOS")
PASTA_STORAGE = os.path.join(BASE_DIR, "storage")
PASTA_ASSINATURAS = os.path.join(PASTA_STORAGE, "assinaturas")
PASTA_PROJETOS = os.path.join(PASTA_STORAGE, "projetos")

os.makedirs(PASTA_MODELOS, exist_ok=True)
os.makedirs(PASTA_ASSINATURAS, exist_ok=True)
os.makedirs(PASTA_PROJETOS, exist_ok=True)

init_db()

COLUNAS_KANBAN = [
    ("projeto_aberto", "Projeto aberto", "#38bdf8"),
    ("emissao_trt", "Emissão de TRT", "#f59e0b"),
    ("documentacao_tecnica", "Documentação técnica", "#818cf8"),
    ("em_analise", "Em análise", "#a78bfa"),
    ("em_obras", "Em obras", "#fb923c"),
    ("projeto_aprovado", "Projeto aprovado", "#2dd4bf"),
    ("projeto_em_vistoria", "Projeto em vistoria", "#60a5fa"),
    ("projeto_finalizado", "Projeto finalizado", "#10b981"),
]
CHAVES_KANBAN = {c[0] for c in COLUNAS_KANBAN}

ETAPAS_PADRAO = [
    ("documentacao_feita", "Documentação feita", "#38bdf8"),
    ("projeto_finalizado", "Projeto finalizado", "#10b981"),
]
CHAVES_PADRAO = {e[0] for e in ETAPAS_PADRAO}

OPCOES_PADRAO_GED13 = [
    ("MONOFÁSICO - 1F-30A", "Monofásico 30A (A3 - 6 mm²)"),
    ("MONOFÁSICO - 1F-32A", "Monofásico 32A (A3 - 6 mm²)"),
    ("MONOFÁSICO - 1F-40A", "Monofásico 40A (A3 - 10 mm²)"),
    ("MONOFÁSICO - 1F-50A", "Monofásico 50A (A4 - 10 mm²)"),
    ("MONOFÁSICO - 1F-60A", "Monofásico 60A (A4 - 16 mm²)"),
    ("MONOFÁSICO - 1F-63A", "Monofásico 63A (A4 - 16 mm²)"),
    ("MONOFÁSICO - 1F-70A", "Monofásico 70A (A4 - 16 mm²)"),
    ("BIFÁSICO - 2F-40A", "Bifásico 40A (B3 - 10 mm²)"),
    ("BIFÁSICO - 2F-50A", "Bifásico 50A (B3 - 10 mm²)"),
    ("BIFÁSICO - 2F-63A", "Bifásico 63A (B3 - 16 mm²)"),
    ("BIFÁSICO - 2F-70A", "Bifásico 70A (B3 - 16 mm²)"),
    ("TRIFÁSICO - 3F-30A", "Trifásico 30A (C7 - 6 mm²)"),
    ("TRIFÁSICO - 3F-40A", "Trifásico 40A (C7 - 10 mm²)"),
    ("TRIFÁSICO - 3F-50A", "Trifásico 50A (C7 - 10 mm²)"),
    ("TRIFÁSICO - 3F-63A", "Trifásico 63A (C8 - 16 mm²)"),
    ("TRIFÁSICO - 3F-70A", "Trifásico 70A (C8 - 16 mm²)"),
    ("TRIFÁSICO - 3F-80A", "Trifásico 80A (C9 - 25 mm²)"),
    ("TRIFÁSICO - 3F-100A", "Trifásico 100A (C10 - 35 mm²)"),
    ("TRIFÁSICO - 3F-125A", "Trifásico 125A (C11 - 50 mm²)"),
    ("TRIFÁSICO - 3F-150A", "Trifásico 150A (C12 - 70 mm²)"),
]


def esc(valor) -> str:
    return html_lib.escape(str(valor or ""), quote=True)


def render_opcoes_ged13(selecionado: str = "TRIFÁSICO - 3F-50A") -> str:
    sel_norm = (selecionado or "").strip().upper()
    html_opts = ""
    encontrou = False
    for val, label in OPCOES_PADRAO_GED13:
        is_sel = val.upper() == sel_norm
        if is_sel:
            encontrou = True
        html_opts += f'<option value="{esc(val)}" {"selected" if is_sel else ""}>{esc(label)}</option>'
    if sel_norm and not encontrou:
        html_opts = f'<option value="{esc(selecionado)}" selected>{esc(selecionado)}</option>' + html_opts
    return html_opts


def usuario_tem_kanban(user: dict) -> bool:
    return bool(user.get("is_admin") or int(user.get("pode_kanban") or 0) == 1)


def normalizar_status_projeto(status_raw: str | None, tem_kanban: bool = True) -> str:
    s = (status_raw or "").strip().lower()
    if not tem_kanban:
        if s in ("projeto_finalizado", "finalizado"):
            return "projeto_finalizado"
        return "documentacao_feita"

    if s in CHAVES_KANBAN:
        return s
    mapa_antigo = {
        "incompleto": "projeto_aberto",
        "pronto": "documentacao_tecnica",
        "documentacao_feita": "documentacao_tecnica",
        "finalizado": "projeto_finalizado",
    }
    return mapa_antigo.get(s, "projeto_aberto")


def aplicar_assinaturas_arquivos(arquivos: list[dict], pasta_base: str, assinatura_path: str | None, modo_assinatura: str):
    if modo_assinatura == "none" or not assinatura_path or not os.path.exists(assinatura_path):
        return

    tarefas = []
    for item in arquivos:
        if item.get("tipo") == "pdf":
            ident = f"{item.get('titulo', '')} {item.get('arquivo', '')}".lower()
            if "anexo e" in ident:
                tipo_doc = "anexo_e"
            elif "termo" in ident:
                tipo_doc = "termo"
            elif "trt" in ident or "art" in ident:
                tipo_doc = "trt"
            else:
                tipo_doc = ""

            if tipo_doc:
                arq_pdf = os.path.join(pasta_base, item["arquivo"])
                if os.path.exists(arq_pdf):
                    tarefas.append((arq_pdf, tipo_doc))

    if not tarefas:
        return

    with ThreadPoolExecutor(max_workers=len(tarefas)) as ex:
        for arq_pdf, tipo_doc in tarefas:
            ex.submit(assinar_pdf, arq_pdf, arq_pdf, assinatura_path, modo_assinatura, tipo_doc)


def extrair_dados_edicao(proj: dict) -> dict:
    try:
        raw = json.loads(proj.get("dados_json") or "{}")
    except Exception:
        raw = {}

    d_lower = {str(k).strip().lower(): v for k, v in raw.items()} if isinstance(raw, dict) else {}

    def pegar(*chaves, padrao=""):
        for k in chaves:
            v = d_lower.get(k.lower())
            if v is not None and str(v).strip() != "":
                return str(v).strip()
        return padrao

    return {
        "cliente_nome": pegar("cliente_nome", "nome", "cliente", "titular", padrao=proj.get("cliente_nome") or ""),
        "cpf_cnpj": pegar("cpf_cnpj", "cpf", "cnpj", "documento", padrao=proj.get("cpf_cnpj") or ""),
        "rg": pegar("rg"),
        "email": pegar("email", "e_mail"),
        "telefone": pegar("telefone", "celular", "whatsapp", "fone"),
        "uc": pegar("uc", "instalacao", "conta_contrato", padrao=proj.get("uc") or ""),
        "endereco": pegar("endereco", "logradouro", "rua", padrao=proj.get("endereco") or ""),
        "bairro": pegar("bairro"),
        "cidade": pegar("cidade", "municipio", "cidade_uf", padrao=proj.get("cidade") or ""),
        "padrao_ged13": pegar("padrao_ged13", "padrao", "padrao_entrada", padrao=proj.get("padrao_ged13") or "TRIFÁSICO - 3F-50A"),
        "potencia_kw": pegar("potencia_kw", "potencia_inversor", "potencia", "potencia_ca", padrao=proj.get("potencia_kw") or ""),
        "potencia_modulos_kwp": pegar("potencia_modulos_kwp", "potencia_modulos", "potencia_kwp", "potencia_cc"),
        "qtd_modulos": pegar("qtd_modulos", "modulos_qtd", "quantidade_modulos", padrao="1"),
        "marca_modulo": pegar("marca_modulo", "modulo_marca", "fabricante_modulo"),
        "modelo_modulo": pegar("modelo_modulo", "modulo_modelo"),
        "qtd_inversores": pegar("qtd_inversores", "inversores_qtd", "quantidade_inversores", padrao="1"),
        "marca_inversor": pegar("marca_inversor", "inversor_marca", "fabricante_inversor"),
        "modelo_inversor": pegar("modelo_inversor", "inversor_modelo"),
    }


def get_perfis_usuario(user: dict) -> list[dict]:
    qtd = max(1, min(3, int(user.get("multi_tecnico") or 1)))
    try:
        lista = json.loads(user.get("perfis_json") or "[]")
    except Exception:
        lista = []

    while len(lista) < qtd:
        idx = len(lista)
        lista.append({
            "nome": user["tecnico_nome"] if idx == 0 else "",
            "registro": user["tecnico_registro"] if idx == 0 else "",
            "assinatura_path": user["assinatura_path"] if idx == 0 else "",
        })
    return lista[:qtd]


def get_usuario_logado(request: Request):
    uid = request.session.get("user_id")
    if not uid:
        return None
    conn = get_conn()
    user = conn.execute("SELECT * FROM usuarios WHERE id = ?", (uid,)).fetchone()
    conn.close()
    if not user or not user["ativo"]:
        request.session.clear()
        return None
    return dict(user)


def layout_html(titulo: str, conteudo: str, user: dict | None = None, msg: str = "", erro: str = "", wide: bool = False) -> str:
    nav = ""
    if user:
        kanban_link = '<a href="/kanban" class="nav-link">Kanban</a>' if usuario_tem_kanban(user) else ""
        admin_link = '<a href="/admin" class="nav-link">Painel Admin (Cotas)</a>' if user["is_admin"] else ""
        nav = f"""
        <header class="topbar">
            <a href="/" class="brand" style="text-decoration:none;">☀️ LiberaSol</a>
            <nav>
                <a href="/" class="nav-link">Projetos</a>
                {kanban_link}
                <a href="/novo" class="nav-link">+ Novo Projeto</a>
                <a href="/perfil" class="nav-link">Assinatura</a>
                {admin_link}
                <a href="/logout" class="nav-link danger">Sair ({esc(user['nome_acesso'])})</a>
            </nav>
        </header>
        """
    alerta_ok = f'<div class="alert ok">{esc(msg)}</div>' if msg else ""
    alerta_err = f'<div class="alert err">{esc(erro)}</div>' if erro else ""
    max_w = "1680px" if wide else "1180px"
    return f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{esc(titulo)} - LiberaSol</title>
<style>
    * {{ box-sizing: border-box; font-family: 'Segoe UI', system-ui, sans-serif; }}
    body {{ margin: 0; background: #0f172a; color: #e2e8f0; }}
    .topbar {{ background: #1e293b; padding: 14px 28px; display: flex; justify-content: space-between; align-items: center; border-bottom: 1px solid #334155; flex-wrap: wrap; gap: 10px; }}
    .brand {{ font-size: 1.25rem; font-weight: 700; color: #f59e0b; }}
    .badge {{ background: #0284c7; color: #fff; font-size: 0.72rem; padding: 2px 8px; border-radius: 99px; vertical-align: middle; }}
    nav {{ display: flex; gap: 14px; align-items: center; flex-wrap: wrap; }}
    .nav-link {{ color: #cbd5e1; text-decoration: none; font-size: 0.92rem; padding: 6px 10px; border-radius: 6px; }}
    .nav-link:hover {{ background: #334155; color: #fff; }}
    .nav-link.danger {{ color: #fca5a5; }}
    .container {{ max-width: {max_w}; margin: 26px auto; padding: 0 20px; }}
    .card {{ background: #1e293b; border: 1px solid #334155; border-radius: 12px; padding: 22px; margin-bottom: 20px; }}
    h1, h2, h3 {{ margin-top: 0; color: #f8fafc; }}
    label {{ display: block; font-size: 0.85rem; color: #94a3b8; margin-bottom: 5px; font-weight: 600; }}
    input, select {{ width: 100%; padding: 10px 12px; border-radius: 8px; border: 1px solid #475569; background: #0f172a; color: #f8fafc; margin-bottom: 14px; font-size: 0.94rem; }}
    input:focus, select:focus {{ outline: none; border-color: #f59e0b; }}
    .btn {{ display: inline-block; background: #0284c7; color: #fff; border: none; padding: 10px 18px; border-radius: 8px; font-weight: 600; cursor: pointer; text-decoration: none; font-size: 0.92rem; }}
    .btn:hover {{ background: #0369a1; }}
    .btn.amber {{ background: #f59e0b; color: #0f172a; }}
    .btn.amber:hover {{ background: #d97706; }}
    .btn.sec {{ background: #334155; color: #f8fafc; }}
    .btn.sec:hover {{ background: #475569; }}
    .btn.green {{ background: #059669; color: #fff; }}
    .btn.green:hover {{ background: #047857; }}
    .btn.red {{ background: #dc2626; color: #fff; padding: 6px 12px; font-size: 0.82rem; }}
    .btn.red:hover {{ background: #b91c1c; }}
    .grid-2 {{ display: grid; grid-template-columns: 1fr 1fr; gap: 16px; }}
    .grid-3 {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 16px; }}
    .grid-4 {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 16px; }}
    @media (max-width: 900px) {{ .grid-4 {{ grid-template-columns: repeat(2, 1fr); }} }}
    @media (max-width: 768px) {{ .grid-2, .grid-3, .grid-4 {{ grid-template-columns: 1fr; }} }}
    .alert {{ padding: 12px 16px; border-radius: 8px; margin-bottom: 18px; font-weight: 500; }}
    .alert.ok {{ background: #064e3b; border: 1px solid #10b981; color: #a7f3d0; }}
    .alert.err {{ background: #7f1d1d; border: 1px solid #ef4444; color: #fecaca; }}
    table {{ width: 100%; border-collapse: collapse; font-size: 0.9rem; }}
    th, td {{ text-align: left; padding: 12px; border-bottom: 1px solid #334155; }}
    th {{ color: #94a3b8; font-weight: 600; }}
    .stat-card {{ background: #1e293b; border: 1px solid #334155; border-radius: 12px; padding: 18px; display: flex; align-items: center; gap: 14px; }}
    .stat-icon {{ width: 42px; height: 42px; border-radius: 50%; display: flex; align-items: center; justify-content: center; font-size: 1.2rem; }}
    .stat-num {{ font-size: 1.45rem; font-weight: 700; color: #f8fafc; }}
    .stat-label {{ font-size: 0.82rem; color: #94a3b8; }}
    .proj-card {{ background: #0f172a; border: 1px solid #334155; border-radius: 10px; padding: 14px; margin-bottom: 12px; transition: border-color 0.2s; }}
    .proj-card:hover {{ border-color: #f59e0b; }}
    .doc-chip {{ display: inline-block; background: #1e293b; border: 1px solid #475569; color: #cbd5e1; font-size: 0.76rem; padding: 3px 8px; border-radius: 6px; margin: 3px 3px 0 0; text-decoration: none; }}
    .doc-chip:hover {{ border-color: #38bdf8; color: #fff; }}
    .tabs {{ display: flex; gap: 8px; flex-wrap: wrap; margin-bottom: 16px; }}
    .tab-btn {{ background: #0f172a; color: #cbd5e1; border: 1px solid #334155; padding: 9px 14px; border-radius: 8px; cursor: pointer; font-weight: 600; }}
    .tab-btn.active {{ background: #0284c7; color: #fff; border-color: #0284c7; }}
    iframe.pdf-viewer {{ width: 100%; height: 680px; border: 1px solid #334155; border-radius: 8px; background: #fff; }}
    .hint {{ font-size: 0.78rem; color: #94a3b8; margin-top: -8px; margin-bottom: 12px; display: block; }}
    .step-pill {{ display: inline-block; padding: 6px 14px; border-radius: 99px; font-size: 0.84rem; font-weight: 600; cursor: pointer; border: 1px solid #475569; background: #0f172a; color: #94a3b8; }}
    .step-pill.active {{ background: #f59e0b; color: #0f172a; border-color: #f59e0b; }}
    .kanban-board {{ display: flex; gap: 14px; overflow-x: auto; padding-bottom: 14px; align-items: flex-start; }}
    .kanban-col {{ min-width: 285px; max-width: 285px; flex: 0 0 285px; background: #1e293b; border: 1px solid #334155; border-radius: 12px; padding: 14px; }}
    .kanban-col-header {{ display: flex; justify-content: space-between; align-items: center; gap: 8px; margin-bottom: 12px; padding-bottom: 8px; border-bottom: 1px solid #334155; }}
    .kanban-col-title {{ font-size: 0.92rem; font-weight: 700; color: #f8fafc; }}
</style>
</head>
<body>
{nav}
<div class="container">
    {alerta_ok}
    {alerta_err}
    {conteudo}
</div>
</body>
</html>"""


@app.get("/login", response_class=HTMLResponse)
def login_page(request: Request):
    if get_usuario_logado(request):
        return RedirectResponse("/", status_code=302)
    html = """
    <div style="max-width: 420px; margin: 70px auto;">
        <div class="card">
            <h2 style="text-align:center; color:#f59e0b;">☀️ LiberaSol</h2>
            <p style="text-align:center; color:#94a3b8; font-size:0.9rem; margin-bottom:22px;">Plataforma de Projetos Solares</p>
            <form method="post" action="/login">
                <label>E-mail de acesso</label>
                <input type="email" name="email" required placeholder="seu@email.com">
                <label>Senha</label>
                <input type="password" name="senha" required placeholder="••••••••">
                <button type="submit" class="btn amber" style="width:100%;">Entrar no Sistema</button>
            </form>
        </div>
    </div>
    """
    return layout_html("Login", html)


@app.post("/login", response_class=HTMLResponse)
def login_submit(request: Request, email: str = Form(...), senha: str = Form(...)):
    conn = get_conn()
    user = conn.execute("SELECT * FROM usuarios WHERE email = ?", (email.lower().strip(),)).fetchone()
    conn.close()

    if not user or not verificar_senha(senha, user["senha_hash"]):
        return layout_html("Login", """
        <div style="max-width: 420px; margin: 70px auto;">
            <div class="card">
                <h2 style="text-align:center; color:#f59e0b;">☀️ LiberaSol</h2>
                <form method="post" action="/login">
                    <label>E-mail de acesso</label>
                    <input type="email" name="email" required>
                    <label>Senha</label>
                    <input type="password" name="senha" required>
                    <button type="submit" class="btn amber" style="width:100%;">Entrar no Sistema</button>
                </form>
            </div>
        </div>""", erro="E-mail ou senha inválidos.")

    if not user["ativo"]:
        return layout_html("Login", '<div class="card"><p>Seu acesso está pausado. Entre em contato com o administrador.</p><a href="/login" class="btn">Voltar</a></div>', erro="Acesso suspenso.")

    request.session["user_id"] = user["id"]
    return RedirectResponse("/", status_code=302)


@app.get("/logout")
def logout(request: Request):
    request.session.clear()
    return RedirectResponse("/login", status_code=302)


# ==============================================================================
# DASHBOARD DE PROJETOS (DOCUMENTOS / IMPRESSÃO / EDIÇÃO / EXCLUSÃO)
# ==============================================================================
@app.get("/", response_class=HTMLResponse)
def dashboard_projetos(request: Request, q: str = "", msg: str = "", erro: str = ""):
    user = get_usuario_logado(request)
    if not user:
        return RedirectResponse("/login", status_code=302)

    tem_kanban = usuario_tem_kanban(user)

    conn = get_conn()
    if q.strip():
        like = f"%{q.strip()}%"
        rows = conn.execute(
            "SELECT * FROM projetos WHERE usuario_id = ? AND (cliente_nome LIKE ? OR uc LIKE ? OR codigo LIKE ?) ORDER BY id DESC",
            (user["id"], like, like, like),
        ).fetchall()
    else:
        rows = conn.execute(
            "SELECT * FROM projetos WHERE usuario_id = ? ORDER BY id DESC",
            (user["id"],),
        ).fetchall()
    conn.close()

    lista_proj = [dict(r) for r in rows]
    usados_mes = contar_projetos_mes_atual(user["id"])
    limite = user["limite_mensal"]
    ciclo_txt = f"{usados_mes} / {limite}" if not user["is_admin"] else f"{usados_mes} / ∞"

    if tem_kanban:
        rotulos_etapa = {chave: titulo for chave, titulo, _ in COLUNAS_KANBAN}
        c1_label, c1_num = "Projetos abertos", sum(1 for p in lista_proj if normalizar_status_projeto(p.get("status"), True) == "projeto_aberto")
        c2_label, c2_num = "Em andamento", sum(
            1 for p in lista_proj
            if normalizar_status_projeto(p.get("status"), True) not in ("projeto_aberto", "projeto_finalizado")
        )
        c3_label, c3_num = "Projeto finalizado", sum(1 for p in lista_proj if normalizar_status_projeto(p.get("status"), True) == "projeto_finalizado")
        subtitulo_topo = 'Visualize, edite, baixe ou imprima os documentos • Acompanhe as etapas na aba <a href="/kanban" style="color:#f59e0b; text-decoration:none; font-weight:600;">Kanban</a>'
        btn_kanban = '<a href="/kanban" class="btn sec">🗂 Ver Kanban</a>'
    else:
        rotulos_etapa = {chave: titulo for chave, titulo, _ in ETAPAS_PADRAO}
        c1_label, c1_num = "Documentação feita", sum(1 for p in lista_proj if normalizar_status_projeto(p.get("status"), False) == "documentacao_feita")
        c2_label, c2_num = "Projeto finalizado", sum(1 for p in lista_proj if normalizar_status_projeto(p.get("status"), False) == "projeto_finalizado")
        c3_label, c3_num = "Total de projetos", len(lista_proj)
        subtitulo_topo = "Selecione um projeto para visualizar, editar, baixar ou imprimir os documentos"
        btn_kanban = ""

    if not lista_proj:
        cards_html = '<p style="color:#94a3b8; text-align:center; padding:24px 0;">Nenhum projeto encontrado.</p>'
    else:
        cards_html = '<div class="grid-3">'
        for p in lista_proj:
            cod = p["codigo"] or f"PRJ{p['id']:05d}"
            etapa_chave = normalizar_status_projeto(p.get("status"), tem_kanban)
            etapa_nome = rotulos_etapa.get(etapa_chave, "Documentação feita")
            arqs = json.loads(p["arquivos_json"] or "[]")
            chips = ""
            for a in arqs:
                chips += f'<a href="/projeto/{p["id"]}?doc={esc(a["arquivo"])}" class="doc-chip">📄 {esc(a["titulo"])}</a>'
            local_txt = f"{p['endereco']} - {p['cidade']}" if (p["endereco"] or p["cidade"]) else f"UC: {p['uc'] or 'Não informada'} • {p['potencia_kw'] or '0'} kW"
            nome_confirm = (p["cliente_nome"] or "").replace("'", "\\'").replace('"', "&quot;")
            cards_html += f"""
            <div class="proj-card" style="border-left: 3px solid #38bdf8;">
                <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:6px; gap:6px; flex-wrap:wrap;">
                    <span style="font-size:0.76rem; color:#94a3b8; font-weight:700;">{esc(cod)} • {esc(etapa_nome)}</span>
                    <div style="display:flex; gap:5px; align-items:center;">
                        <a href="/projeto/{p['id']}" class="btn green" style="padding:5px 9px; font-size:0.78rem;" title="Abrir Documentos">🖨 Abrir</a>
                        <a href="/projeto/{p['id']}/editar" class="btn sec" style="padding:5px 8px; font-size:0.78rem;" title="Editar Projeto">✏️</a>
                        <a href="/projeto/{p['id']}/zip" class="btn sec" style="padding:5px 8px; font-size:0.78rem;" title="Baixar ZIP">⬇</a>
                        <form method="post" action="/projeto/{p['id']}/excluir" style="margin:0; display:inline;" onsubmit="return confirm('Tem certeza que deseja EXCLUIR o projeto de {nome_confirm}? Todos os arquivos deste projeto serão apagados.');">
                            <input type="hidden" name="origem" value="/">
                            <button type="submit" class="btn red" style="padding:5px 8px; font-size:0.78rem;" title="Excluir Projeto">🗑</button>
                        </form>
                    </div>
                </div>
                <a href="/projeto/{p['id']}" style="text-decoration:none; color:#f8fafc; font-weight:700; font-size:1rem; display:block; margin-bottom:4px;">
                    {esc(p['cliente_nome'])}
                </a>
                <div style="font-size:0.82rem; color:#94a3b8; margin-bottom:6px;">{esc(local_txt)}</div>
                <div style="font-size:0.78rem; color:#64748b; margin-bottom:6px;">{esc(p['concessionaria'])} ({esc(p['modalidade'])}) • {esc(p['criado_em'][:10])}</div>
                <div>{chips}</div>
            </div>
            """
        cards_html += "</div>"

    html = f"""
    <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:12px; margin-bottom:20px;">
        <div>
            <h1 style="margin-bottom:4px;">Projetos</h1>
            <span style="color:#94a3b8; font-size:0.88rem;">{subtitulo_topo}</span>
        </div>
        <div style="display:flex; gap:10px; align-items:center; flex-wrap:wrap;">
            <form method="get" action="/" style="display:flex; gap:8px; margin:0;">
                <input type="text" name="q" value="{esc(q)}" placeholder="Buscar cliente, UC ou código..." style="margin:0; width:230px;">
                <button type="submit" class="btn sec">Buscar</button>
            </form>
            {btn_kanban}
            <a href="/novo" class="btn amber">+ Adicionar</a>
        </div>
    </div>

    <div class="grid-4" style="margin-bottom:22px;">
        <div class="stat-card">
            <div class="stat-icon" style="background:rgba(56,189,248,0.15); color:#38bdf8;">📄</div>
            <div>
                <div class="stat-label">{c1_label}</div>
                <div class="stat-num">{c1_num}</div>
            </div>
        </div>
        <div class="stat-card">
            <div class="stat-icon" style="background:rgba(245,158,11,0.15); color:#f59e0b;">⚙️</div>
            <div>
                <div class="stat-label">{c2_label}</div>
                <div class="stat-num">{c2_num}</div>
            </div>
        </div>
        <div class="stat-card">
            <div class="stat-icon" style="background:rgba(16,185,129,0.15); color:#10b981;">✅</div>
            <div>
                <div class="stat-label">{c3_label}</div>
                <div class="stat-num">{c3_num}</div>
            </div>
        </div>
        <div class="stat-card">
            <div class="stat-icon" style="background:rgba(148,163,184,0.15); color:#cbd5e1;">📅</div>
            <div>
                <div class="stat-label">Ciclo mensal</div>
                <div class="stat-num">{ciclo_txt}</div>
            </div>
        </div>
    </div>

    <div class="card">
        <h3>Documentos Gerados</h3>
        {cards_html}
    </div>
    """
    return layout_html("Projetos", html, user=user, msg=msg, erro=erro)


# ==============================================================================
# ABA KANBAN TÉCNICO (8 ETAPAS — LIBERADA PELO ADMIN)
# ==============================================================================
@app.get("/kanban", response_class=HTMLResponse)
def kanban_page(request: Request, q: str = "", msg: str = "", erro: str = ""):
    user = get_usuario_logado(request)
    if not user:
        return RedirectResponse("/login", status_code=302)
    if not usuario_tem_kanban(user):
        return RedirectResponse("/", status_code=302)

    conn = get_conn()
    if q.strip():
        like = f"%{q.strip()}%"
        rows = conn.execute(
            "SELECT * FROM projetos WHERE usuario_id = ? AND (cliente_nome LIKE ? OR uc LIKE ? OR codigo LIKE ?) ORDER BY id DESC",
            (user["id"], like, like, like),
        ).fetchall()
    else:
        rows = conn.execute(
            "SELECT * FROM projetos WHERE usuario_id = ? ORDER BY id DESC",
            (user["id"],),
        ).fetchall()
    conn.close()

    por_coluna = {chave: [] for chave, _, _ in COLUNAS_KANBAN}
    for r in rows:
        item = dict(r)
        chave = normalizar_status_projeto(item.get("status"), True)
        por_coluna[chave].append(item)

    colunas_html = ""
    for chave, titulo, cor in COLUNAS_KANBAN:
        itens = por_coluna[chave]
        cards = ""
        if not itens:
            cards = '<p style="color:#64748b; font-size:0.84rem; text-align:center; padding:14px 0; margin:0;">Nenhum projeto aqui.</p>'
        else:
            for p in itens:
                cod = p["codigo"] or f"PRJ{p['id']:05d}"
                local_txt = f"{p['endereco']} - {p['cidade']}" if (p["endereco"] or p["cidade"]) else f"UC: {p['uc'] or '—'}"
                nome_confirm = (p["cliente_nome"] or "").replace("'", "\\'").replace('"', "&quot;")
                opcoes_select = ""
                for opt_chave, opt_titulo, _ in COLUNAS_KANBAN:
                    sel = "selected" if opt_chave == chave else ""
                    opcoes_select += f'<option value="{opt_chave}" {sel}>{opt_titulo}</option>'

                cards += f"""
                <div class="proj-card" style="border-left: 3px solid {cor};">
                    <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:6px; gap:4px;">
                        <span style="font-size:0.75rem; color:#94a3b8; font-weight:700;">{esc(cod)}</span>
                        <div style="display:flex; gap:4px; align-items:center;">
                            <a href="/projeto/{p['id']}" class="btn sec" style="padding:4px 8px; font-size:0.75rem;">Abrir</a>
                            <a href="/projeto/{p['id']}/editar" class="btn sec" style="padding:4px 7px; font-size:0.75rem;" title="Editar">✏️</a>
                            <form method="post" action="/projeto/{p['id']}/excluir" style="margin:0; display:inline;" onsubmit="return confirm('Excluir o projeto de {nome_confirm}?');">
                                <input type="hidden" name="origem" value="/kanban">
                                <button type="submit" class="btn red" style="padding:4px 7px; font-size:0.75rem;" title="Excluir">🗑</button>
                            </form>
                        </div>
                    </div>
                    <a href="/projeto/{p['id']}" style="text-decoration:none; color:#f8fafc; font-weight:700; font-size:0.94rem; display:block; margin-bottom:4px;">
                        {esc(p['cliente_nome'])}
                    </a>
                    <div style="font-size:0.78rem; color:#94a3b8; margin-bottom:4px;">{esc(local_txt)}</div>
                    <div style="font-size:0.76rem; color:#cbd5e1; margin-bottom:10px;">
                        {esc(p['potencia_kw'] or '—')} kW • {esc(p['padrao_ged13'] or '—')}
                    </div>
                    <form method="post" action="/kanban/mover" style="display:flex; gap:6px; align-items:center; margin:0;">
                        <input type="hidden" name="projeto_id" value="{p['id']}">
                        <select name="novo_status" style="margin:0; padding:6px 8px; font-size:0.78rem;">
                            {opcoes_select}
                        </select>
                        <button type="submit" class="btn" style="padding:6px 10px; font-size:0.78rem;">Mover</button>
                    </form>
                </div>
                """

        colunas_html += f"""
        <div class="kanban-col">
            <div class="kanban-col-header" style="border-bottom-color:{cor};">
                <span class="kanban-col-title">{titulo}</span>
                <span class="badge" style="background:{cor}; color:#0f172a; font-weight:700;">{len(itens)}</span>
            </div>
            {cards}
        </div>
        """

    html = f"""
    <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:12px; margin-bottom:20px;">
        <div>
            <h1 style="margin-bottom:4px;">Kanban Técnico</h1>
            <span style="color:#94a3b8; font-size:0.88rem;">Acompanhe e mova os projetos entre as 8 etapas do processo</span>
        </div>
        <div style="display:flex; gap:10px; align-items:center; flex-wrap:wrap;">
            <form method="get" action="/kanban" style="display:flex; gap:8px; margin:0;">
                <input type="text" name="q" value="{esc(q)}" placeholder="Buscar cliente, UC ou código..." style="margin:0; width:230px;">
                <button type="submit" class="btn sec">Buscar</button>
            </form>
            <a href="/novo" class="btn amber">+ Adicionar</a>
        </div>
    </div>

    <div class="kanban-board">
        {colunas_html}
    </div>
    """
    return layout_html("Kanban Técnico", html, user=user, msg=msg, erro=erro, wide=True)


@app.post("/kanban/mover")
def mover_projeto_kanban(request: Request, projeto_id: int = Form(...), novo_status: str = Form(...)):
    user = get_usuario_logado(request)
    if not user:
        return RedirectResponse("/login", status_code=302)
    if not usuario_tem_kanban(user):
        return RedirectResponse("/", status_code=302)
    if novo_status not in CHAVES_KANBAN:
        return RedirectResponse("/kanban?erro=Etapa inválida.", status_code=302)

    conn = get_conn()
    conn.execute("UPDATE projetos SET status = ? WHERE id = ? AND usuario_id = ?", (novo_status, projeto_id, user["id"]))
    conn.commit()
    conn.close()
    return RedirectResponse("/kanban?msg=Etapa do projeto atualizada!", status_code=302)


# ==============================================================================
# ADICIONAR PROJETO (MANUAL POR ETAPAS OU VIA IMPORTAÇÃO DE PDF)
# ==============================================================================
@app.get("/novo", response_class=HTMLResponse)
def novo_projeto_page(request: Request, msg: str = "", erro: str = ""):
    user = get_usuario_logado(request)
    if not user:
        return RedirectResponse("/login", status_code=302)

    tem_kanban = usuario_tem_kanban(user)
    status_rascunho = "projeto_aberto" if tem_kanban else "documentacao_feita"
    status_gerado = "documentacao_tecnica" if tem_kanban else "documentacao_feita"

    tem_assinatura = bool(user["assinatura_path"] and os.path.exists(user["assinatura_path"]))
    aviso_perfil = ""
    if not user["tecnico_nome"] or not tem_assinatura:
        aviso_perfil = """
        <div class="alert err">
            ⚠️ Complete seu <strong>Nome Técnico, Registro CFT/CREA e Assinatura (.png)</strong> na aba
            <a href="/perfil" style="color:#fff; text-decoration:underline;">Assinatura</a> (ou envie uma assinatura avulsa abaixo).
        </div>"""

    bloco_perfil_rapido = ""
    qtd_tec = int(user.get("multi_tecnico") or 1)
    if qtd_tec > 1:
        perfis = get_perfis_usuario(user)
        botoes_tec = ""
        for idx, p in enumerate(perfis):
            nome_btn = p["nome"].split()[0] if p["nome"].strip() else f"Técnico {idx + 1}"
            esta_ativo = (p["nome"].strip() != "" and p["nome"].strip() == (user["tecnico_nome"] or "").strip())
            classe_btn = "green" if esta_ativo else "sec"
            botoes_tec += f"""
            <form method="post" action="/perfil/selecionar-slot/{idx}?next=/novo" style="margin:0;">
                <button type="submit" class="btn {classe_btn}" style="padding:7px 12px; font-size:0.84rem;">👤 {esc(nome_btn)}</button>
            </form>
            """
        bloco_perfil_rapido = f"""
        <div style="background:#0f172a; border:1px solid #334155; border-radius:8px; padding:12px 16px; margin-bottom:18px; display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px;">
            <div>
                <span style="font-size:0.85rem; color:#94a3b8;">Responsável Técnico ativo neste projeto:</span><br>
                <strong style="color:#38bdf8;">{esc(user['tecnico_nome'] or 'Não definido')}</strong> <span style="color:#94a3b8;">({esc(user['tecnico_registro'] or 'Sem registro')})</span>
            </div>
            <div style="display:flex; gap:8px; flex-wrap:wrap;">{botoes_tec}</div>
        </div>
        """

    opcoes_ged13_html = render_opcoes_ged13("TRIFÁSICO - 3F-50A")

    html = f"""
    {aviso_perfil}
    <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; margin-bottom:18px;">
        <div>
            <h1 style="margin-bottom:4px;">Adicionar Projeto</h1>
            <span style="color:#94a3b8; font-size:0.9rem;">Preencha os dados manualmente ou importe um PDF para leitura automática</span>
        </div>
        <div style="display:flex; gap:8px;">
            <button type="button" id="btn-modo-manual" class="step-pill active" onclick="alternarModo('manual')">✍️ Preencher Manualmente</button>
            <button type="button" id="btn-modo-pdf" class="step-pill" onclick="alternarModo('pdf')">📄 Importar via PDF</button>
        </div>
    </div>

    <div class="card">
        {bloco_perfil_rapido}

        <!-- FORMULÁRIO 1: PREENCHIMENTO MANUAL -->
        <form id="form-manual" method="post" action="/gerar" enctype="multipart/form-data">
            <input type="hidden" name="origem_dados" value="manual">

            <h3 style="color:#f59e0b; border-bottom:1px solid #334155; padding-bottom:8px;">1. Dados do Cliente & Unidade Consumidora</h3>
            <div class="grid-3">
                <div>
                    <label>Nome Completo / Razão Social *</label>
                    <input type="text" name="cliente_nome" required placeholder="Ex: João da Silva">
                </div>
                <div>
                    <label>CPF / CNPJ *</label>
                    <input type="text" name="cpf_cnpj" required placeholder="000.000.000-00">
                </div>
                <div>
                    <label>Número da Instalação (UC) *</label>
                    <input type="text" name="uc" required placeholder="Ex: 3012345678">
                </div>
            </div>
            <div class="grid-3">
                <div>
                    <label>RG (Opcional)</label>
                    <input type="text" name="rg" placeholder="Número do RG">
                </div>
                <div>
                    <label>E-mail do Cliente</label>
                    <input type="email" name="email" placeholder="cliente@email.com">
                </div>
                <div>
                    <label>Telefone / WhatsApp</label>
                    <input type="text" name="telefone" placeholder="(51) 99999-9999">
                </div>
            </div>

            <h3 style="color:#f59e0b; border-bottom:1px solid #334155; padding-bottom:8px; margin-top:10px;">2. Localização da Obra</h3>
            <div class="grid-3">
                <div>
                    <label>Endereço Completo (Rua, Número) *</label>
                    <input type="text" name="endereco" required placeholder="Ex: Rua das Flores, 123">
                </div>
                <div>
                    <label>Bairro</label>
                    <input type="text" name="bairro" placeholder="Ex: Centro">
                </div>
                <div>
                    <label>Cidade / UF *</label>
                    <input type="text" name="cidade" required placeholder="Ex: Santa Cruz do Sul / RS">
                </div>
            </div>

            <h3 style="color:#f59e0b; border-bottom:1px solid #334155; padding-bottom:8px; margin-top:10px;">3. Dados Técnicos & Componentes</h3>
            <div class="grid-3">
                <div>
                    <label>Concessionária</label>
                    <select name="concessionaria">
                        <option value="RGE" selected>CPFL / RGE</option>
                    </select>
                </div>
                <div>
                    <label>Modalidade do Projeto</label>
                    <select name="modalidade">
                        <option value="fast">Fast Track (Anexo F + Anexo E FT + Termo + Diagrama)</option>
                        <option value="normal">Sem Fast Track (Anexo F + Anexo E + Diagrama)</option>
                    </select>
                </div>
                <div>
                    <label>Padrão de Entrada (GED-13) *</label>
                    <select name="padrao_ged13">
                        {opcoes_ged13_html}
                    </select>
                </div>
            </div>

            <div class="grid-2">
                <div>
                    <label>Potência Total Inversor (kW) *</label>
                    <input type="text" name="potencia_kw" required placeholder="Ex: 5.0">
                </div>
                <div>
                    <label>Potência Total Módulos (kWp) *</label>
                    <input type="text" name="potencia_modulos_kwp" required placeholder="Ex: 6.20">
                </div>
            </div>

            <div class="grid-3">
                <div>
                    <label>Qtd. de Módulos *</label>
                    <input type="number" name="qtd_modulos" min="1" required placeholder="Ex: 10">
                </div>
                <div>
                    <label>Marca do Módulo *</label>
                    <input type="text" name="marca_modulo" required placeholder="Ex: RONMA">
                </div>
                <div>
                    <label>Modelo do Módulo *</label>
                    <input type="text" name="modelo_modulo" required placeholder="Ex: RM-620-182R/132TB">
                </div>
            </div>

            <div class="grid-3">
                <div>
                    <label>Qtd. de Inversores *</label>
                    <input type="number" name="qtd_inversores" min="1" value="1" required placeholder="Ex: 1">
                </div>
                <div>
                    <label>Marca do Inversor *</label>
                    <input type="text" name="marca_inversor" required placeholder="Ex: DEYE">
                </div>
                <div>
                    <label>Modelo do Inversor *</label>
                    <input type="text" name="modelo_inversor" required placeholder="Ex: SUN-5K-G05">
                </div>
            </div>

            <h3 style="color:#f59e0b; border-bottom:1px solid #334155; padding-bottom:8px; margin-top:10px;">4. Anexos Opcionais & Assinatura</h3>
            <div class="grid-3">
                <div>
                    <label>Assinatura Automática nos PDFs</label>
                    <select name="modo_assinatura">
                        <option value="cliente" selected>Modo Cliente (TRT só Contratante + Anexo E + Termo)</option>
                        <option value="procuracao">Modo Procuração (TRT nos 2 campos + Anexo E + Termo)</option>
                        <option value="none">Não assinar agora</option>
                    </select>
                </div>
                <div>
                    <label>PDF da TRT / ART (Opcional)</label>
                    <input type="file" name="pdf_trt" accept=".pdf">
                    <span class="hint">Assina junto com os anexos.</span>
                </div>
                <div>
                    <label>Assinatura Avulsa (.PNG)</label>
                    <input type="file" name="assinatura_avulsa" accept=".png,image/png">
                    <span class="hint">Opcional. Substitui a assinatura padrão neste projeto.</span>
                </div>
            </div>

            <div style="display:flex; gap:10px; justify-content:flex-end; margin-top:10px;">
                <a href="/" class="btn sec">Cancelar</a>
                <button type="submit" name="status_projeto" value="{status_rascunho}" class="btn sec">💾 Salvar Rascunho</button>
                <button type="submit" name="status_projeto" value="{status_gerado}" class="btn green">⚡ Gerar Documentos</button>
            </div>
        </form>

        <!-- FORMULÁRIO 2: IMPORTAÇÃO VIA PDF -->
        <form id="form-pdf" method="post" action="/gerar" enctype="multipart/form-data" style="display:none;">
            <input type="hidden" name="origem_dados" value="pdf">
            <input type="hidden" name="status_projeto" value="{status_gerado}">

            <div class="grid-3">
                <div>
                    <label>Concessionária</label>
                    <select name="concessionaria">
                        <option value="RGE" selected>CPFL / RGE</option>
                    </select>
                </div>
                <div>
                    <label>Modalidade do Projeto</label>
                    <select name="modalidade">
                        <option value="fast">Fast Track (Anexo F + Anexo E FT + Termo + Diagrama)</option>
                        <option value="normal">Sem Fast Track (Anexo F + Anexo E + Diagrama)</option>
                    </select>
                </div>
                <div>
                    <label>Assinatura Automática nos PDFs</label>
                    <select name="modo_assinatura">
                        <option value="cliente" selected>Modo Cliente (TRT só Contratante + Anexo E + Termo)</option>
                        <option value="procuracao">Modo Procuração (TRT nos 2 campos + Anexo E + Termo)</option>
                        <option value="none">Não assinar agora</option>
                    </select>
                </div>
            </div>

            <div class="grid-3">
                <div>
                    <label>1. PDF do Projeto / Memorial *</label>
                    <input type="file" name="pdf_projeto" accept=".pdf" required>
                    <span class="hint">Extrai automaticamente cliente, UC, endereço e equipamentos.</span>
                </div>
                <div>
                    <label>2. PDF da TRT / ART (Opcional)</label>
                    <input type="file" name="pdf_trt" accept=".pdf">
                    <span class="hint">Assina junto com os anexos.</span>
                </div>
                <div>
                    <label>3. Assinatura Avulsa (.PNG)</label>
                    <input type="file" name="assinatura_avulsa" accept=".png,image/png">
                    <span class="hint">Se vazio, usa a assinatura do cadastro.</span>
                </div>
            </div>

            <div style="display:flex; gap:10px; justify-content:flex-end;">
                <a href="/" class="btn sec">Cancelar</a>
                <button type="submit" class="btn green">⚡ Importar e Gerar Documentos</button>
            </div>
        </form>
    </div>

    <script>
    function alternarModo(modo) {{
        const formManual = document.getElementById('form-manual');
        const formPdf = document.getElementById('form-pdf');
        const btnManual = document.getElementById('btn-modo-manual');
        const btnPdf = document.getElementById('btn-modo-pdf');

        if (modo === 'manual') {{
            formManual.style.display = 'block';
            formPdf.style.display = 'none';
            btnManual.classList.add('active');
            btnPdf.classList.remove('active');
        }} else {{
            formManual.style.display = 'none';
            formPdf.style.display = 'block';
            btnPdf.classList.add('active');
            btnManual.classList.remove('active');
        }}
    }}
    </script>
    """
    return layout_html("Adicionar Projeto", html, user=user, msg=msg, erro=erro)


@app.post("/gerar", response_class=HTMLResponse)
async def gerar_projeto(
    request: Request,
    origem_dados: str = Form("manual"),
    status_projeto: str = Form("documentacao_feita"),
    concessionaria: str = Form("RGE"),
    modalidade: str = Form("fast"),
    modo_assinatura: str = Form("cliente"),
    cliente_nome: str = Form(""),
    cpf_cnpj: str = Form(""),
    rg: str = Form(""),
    email: str = Form(""),
    telefone: str = Form(""),
    uc: str = Form(""),
    endereco: str = Form(""),
    bairro: str = Form(""),
    cidade: str = Form(""),
    padrao_ged13: str = Form("TRIFÁSICO - 3F-50A"),
    potencia_kw: str = Form(""),
    potencia_modulos_kwp: str = Form(""),
    qtd_modulos: str = Form("1"),
    marca_modulo: str = Form(""),
    modelo_modulo: str = Form(""),
    qtd_inversores: str = Form("1"),
    marca_inversor: str = Form(""),
    modelo_inversor: str = Form(""),
    pdf_projeto: UploadFile | None = File(None),
    pdf_trt: UploadFile | None = File(None),
    assinatura_avulsa: UploadFile | None = File(None),
):
    user = get_usuario_logado(request)
    if not user:
        return RedirectResponse("/login", status_code=302)

    usados = contar_projetos_mes_atual(user["id"])
    if not user["is_admin"] and usados >= user["limite_mensal"]:
        return RedirectResponse(
            f"/novo?erro=Limite mensal atingido ({usados}/{user['limite_mensal']} projetos). Fale com o administrador.",
            status_code=302,
        )

    tem_kanban = usuario_tem_kanban(user)
    status_limpo = normalizar_status_projeto(status_projeto, tem_kanban)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    pasta_temp = os.path.join(PASTA_PROJETOS, f"user_{user['id']}", timestamp)
    os.makedirs(pasta_temp, exist_ok=True)

    assinatura_para_usar = user["assinatura_path"]
    if assinatura_avulsa and assinatura_avulsa.filename:
        caminho_avulsa = os.path.join(pasta_temp, "assinatura_avulsa.png")
        with open(caminho_avulsa, "wb") as f:
            f.write(await assinatura_avulsa.read())
        assinatura_para_usar = caminho_avulsa

    try:
        if origem_dados == "pdf" and pdf_projeto and pdf_projeto.filename:
            caminho_pdf_in = os.path.join(pasta_temp, "entrada_projeto.pdf")
            with open(caminho_pdf_in, "wb") as f:
                f.write(await pdf_projeto.read())

            resultado = processar_projeto_rge(
                pdf_nativiair_path=caminho_pdf_in,
                pasta_modelos=PASTA_MODELOS,
                pasta_destino=pasta_temp,
                eh_fast_track=(modalidade == "fast"),
                tecnico_nome=user["tecnico_nome"],
                tecnico_registro=user["tecnico_registro"],
            )
            dados_salvos = resultado.get("dados", {})
        else:
            dados_form = {
                "cliente_nome": cliente_nome,
                "cpf_cnpj": cpf_cnpj,
                "rg": rg,
                "email": email,
                "telefone": telefone,
                "uc": uc,
                "endereco": endereco,
                "bairro": bairro,
                "cidade": cidade,
                "padrao_ged13": padrao_ged13,
                "potencia_kw": potencia_kw,
                "potencia_modulos_kwp": potencia_modulos_kwp,
                "qtd_modulos": qtd_modulos,
                "marca_modulo": marca_modulo,
                "modelo_modulo": modelo_modulo,
                "qtd_inversores": qtd_inversores,
                "marca_inversor": marca_inversor,
                "modelo_inversor": modelo_inversor,
            }
            if hasattr(rge_engine, "processar_projeto_rge_manual"):
                resultado = rge_engine.processar_projeto_rge_manual(
                    dados_form=dados_form,
                    pasta_modelos=PASTA_MODELOS,
                    pasta_destino=pasta_temp,
                    eh_fast_track=(modalidade == "fast"),
                    tecnico_nome=user["tecnico_nome"],
                    tecnico_registro=user["tecnico_registro"],
                )
            else:
                resultado = {
                    "cliente_nome": cliente_nome.strip().upper() or "CLIENTE",
                    "uc": uc.strip(),
                    "potencia_kw": potencia_kw.strip(),
                    "padrao_ged13": padrao_ged13.strip(),
                    "arquivos": [],
                }
            dados_salvos = dados_form

        if pdf_trt and pdf_trt.filename:
            nome_trt = f"TRT - {resultado['cliente_nome']}.pdf"
            caminho_trt = os.path.join(pasta_temp, nome_trt)
            with open(caminho_trt, "wb") as f:
                f.write(await pdf_trt.read())
            resultado["arquivos"].append({"titulo": "TRT / ART", "arquivo": nome_trt, "tipo": "pdf"})

        aplicar_assinaturas_arquivos(resultado["arquivos"], pasta_temp, assinatura_para_usar, modo_assinatura)

        codigo_proj = uuid.uuid4().hex[:8].upper()
        criado_em_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        conn = get_conn()
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO projetos (usuario_id, codigo, status, concessionaria, modalidade, cliente_nome, cpf_cnpj, uc, endereco, cidade, potencia_kw, padrao_ged13, dados_json, pasta_saida, arquivos_json, criado_em)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            user["id"],
            codigo_proj,
            status_limpo,
            concessionaria,
            "Fast Track" if modalidade == "fast" else "Sem Fast Track",
            resultado["cliente_nome"],
            cpf_cnpj.strip() or str(dados_salvos.get("cpf_cnpj", "")).strip(),
            resultado["uc"],
            endereco.strip() or str(dados_salvos.get("endereco", "")).strip(),
            cidade.strip() or str(dados_salvos.get("cidade", "")).strip(),
            resultado["potencia_kw"],
            resultado["padrao_ged13"],
            json.dumps(dados_salvos, ensure_ascii=False),
            pasta_temp,
            json.dumps(resultado["arquivos"], ensure_ascii=False),
            criado_em_str,
        ))
        projeto_id = cur.lastrowid
        conn.commit()
        conn.close()

        registrar_uso_projeto(user["id"], criado_em_str)

        return RedirectResponse(f"/projeto/{projeto_id}", status_code=302)

    except Exception as e:
        shutil.rmtree(pasta_temp, ignore_errors=True)
        return RedirectResponse(f"/novo?erro=Erro ao gerar projeto: {str(e)}", status_code=302)


# ==============================================================================
# EDITAR PROJETO EXISTENTE (MANUAL OU REIMPORTANDO PDF)
# ==============================================================================
@app.get("/projeto/{projeto_id}/editar", response_class=HTMLResponse)
def editar_projeto_page(request: Request, projeto_id: int, msg: str = "", erro: str = ""):
    user = get_usuario_logado(request)
    if not user:
        return RedirectResponse("/login", status_code=302)

    conn = get_conn()
    proj = conn.execute("SELECT * FROM projetos WHERE id = ?", (projeto_id,)).fetchone()
    conn.close()

    if not proj or (proj["usuario_id"] != user["id"] and not user["is_admin"]):
        raise HTTPException(status_code=404, detail="Projeto não encontrado.")

    proj_dict = dict(proj)
    d = extrair_dados_edicao(proj_dict)
    tem_kanban = usuario_tem_kanban(user)
    status_atual = normalizar_status_projeto(proj_dict.get("status"), tem_kanban)
    etapas_opcoes = COLUNAS_KANBAN if tem_kanban else ETAPAS_PADRAO

    opcoes_status = ""
    for opt_chave, opt_titulo, _ in etapas_opcoes:
        sel = "selected" if opt_chave == status_atual else ""
        opcoes_status += f'<option value="{opt_chave}" {sel}>{opt_titulo}</option>'

    eh_fast = (proj_dict.get("modalidade") or "").strip().lower() == "fast track"
    opcoes_ged13_html = render_opcoes_ged13(d["padrao_ged13"])

    html = f"""
    <div style="margin-bottom:14px; display:flex; gap:8px; flex-wrap:wrap;">
        <a href="/projeto/{projeto_id}" class="btn sec" style="padding:7px 12px; font-size:0.85rem;">← Voltar ao Projeto</a>
        <a href="/" class="btn sec" style="padding:7px 12px; font-size:0.85rem;">Lista de Projetos</a>
    </div>

    <div class="card">
        <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; margin-bottom:18px;">
            <div>
                <span style="font-size:0.8rem; color:#f59e0b; font-weight:700;">EDITANDO PROJETO • {esc(proj_dict['codigo'] or f'PRJ{projeto_id:05d}')}</span>
                <h2 style="margin:4px 0 0 0;">{esc(d['cliente_nome'])}</h2>
            </div>
            <div style="display:flex; gap:8px;">
                <button type="button" id="btn-modo-manual" class="step-pill active" onclick="alternarModo('manual')">✍️ Editar Manualmente</button>
                <button type="button" id="btn-modo-pdf" class="step-pill" onclick="alternarModo('pdf')">📄 Reimportar via PDF</button>
            </div>
        </div>

        <!-- FORMULÁRIO 1: EDIÇÃO MANUAL -->
        <form id="form-manual" method="post" action="/projeto/{projeto_id}/editar" enctype="multipart/form-data">
            <input type="hidden" name="origem_dados" value="manual">

            <h3 style="color:#f59e0b; border-bottom:1px solid #334155; padding-bottom:8px;">1. Dados do Cliente & Unidade Consumidora</h3>
            <div class="grid-3">
                <div>
                    <label>Nome Completo / Razão Social *</label>
                    <input type="text" name="cliente_nome" value="{esc(d['cliente_nome'])}" required>
                </div>
                <div>
                    <label>CPF / CNPJ *</label>
                    <input type="text" name="cpf_cnpj" value="{esc(d['cpf_cnpj'])}" required>
                </div>
                <div>
                    <label>Número da Instalação (UC) *</label>
                    <input type="text" name="uc" value="{esc(d['uc'])}" required>
                </div>
            </div>
            <div class="grid-3">
                <div>
                    <label>RG (Opcional)</label>
                    <input type="text" name="rg" value="{esc(d['rg'])}">
                </div>
                <div>
                    <label>E-mail do Cliente</label>
                    <input type="email" name="email" value="{esc(d['email'])}">
                </div>
                <div>
                    <label>Telefone / WhatsApp</label>
                    <input type="text" name="telefone" value="{esc(d['telefone'])}">
                </div>
            </div>

            <h3 style="color:#f59e0b; border-bottom:1px solid #334155; padding-bottom:8px; margin-top:10px;">2. Localização da Obra</h3>
            <div class="grid-3">
                <div>
                    <label>Endereço Completo (Rua, Número) *</label>
                    <input type="text" name="endereco" value="{esc(d['endereco'])}" required>
                </div>
                <div>
                    <label>Bairro</label>
                    <input type="text" name="bairro" value="{esc(d['bairro'])}">
                </div>
                <div>
                    <label>Cidade / UF *</label>
                    <input type="text" name="cidade" value="{esc(d['cidade'])}" required>
                </div>
            </div>

            <h3 style="color:#f59e0b; border-bottom:1px solid #334155; padding-bottom:8px; margin-top:10px;">3. Dados Técnicos & Componentes</h3>
            <div class="grid-4">
                <div>
                    <label>Etapa do Projeto</label>
                    <select name="status_projeto">
                        {opcoes_status}
                    </select>
                </div>
                <div>
                    <label>Concessionária</label>
                    <select name="concessionaria">
                        <option value="RGE" selected>CPFL / RGE</option>
                    </select>
                </div>
                <div>
                    <label>Modalidade do Projeto</label>
                    <select name="modalidade">
                        <option value="fast" {"selected" if eh_fast else ""}>Fast Track</option>
                        <option value="normal" {"selected" if not eh_fast else ""}>Sem Fast Track</option>
                    </select>
                </div>
                <div>
                    <label>Padrão de Entrada (GED-13) *</label>
                    <select name="padrao_ged13">
                        {opcoes_ged13_html}
                    </select>
                </div>
            </div>

            <div class="grid-2">
                <div>
                    <label>Potência Total Inversor (kW) *</label>
                    <input type="text" name="potencia_kw" value="{esc(d['potencia_kw'])}" required>
                </div>
                <div>
                    <label>Potência Total Módulos (kWp) *</label>
                    <input type="text" name="potencia_modulos_kwp" value="{esc(d['potencia_modulos_kwp'])}" required>
                </div>
            </div>

            <div class="grid-3">
                <div>
                    <label>Qtd. de Módulos *</label>
                    <input type="number" name="qtd_modulos" min="1" value="{esc(d['qtd_modulos'])}" required>
                </div>
                <div>
                    <label>Marca do Módulo *</label>
                    <input type="text" name="marca_modulo" value="{esc(d['marca_modulo'])}" required>
                </div>
                <div>
                    <label>Modelo do Módulo *</label>
                    <input type="text" name="modelo_modulo" value="{esc(d['modelo_modulo'])}" required>
                </div>
            </div>

            <div class="grid-3">
                <div>
                    <label>Qtd. de Inversores *</label>
                    <input type="number" name="qtd_inversores" min="1" value="{esc(d['qtd_inversores'])}" required>
                </div>
                <div>
                    <label>Marca do Inversor *</label>
                    <input type="text" name="marca_inversor" value="{esc(d['marca_inversor'])}" required>
                </div>
                <div>
                    <label>Modelo do Inversor *</label>
                    <input type="text" name="modelo_inversor" value="{esc(d['modelo_inversor'])}" required>
                </div>
            </div>

            <h3 style="color:#f59e0b; border-bottom:1px solid #334155; padding-bottom:8px; margin-top:10px;">4. Anexos & Assinatura ao Regerar</h3>
            <div class="grid-3">
                <div>
                    <label>Assinatura Automática nos PDFs</label>
                    <select name="modo_assinatura">
                        <option value="cliente" selected>Modo Cliente (TRT só Contratante + Anexo E + Termo)</option>
                        <option value="procuracao">Modo Procuração (TRT nos 2 campos + Anexo E + Termo)</option>
                        <option value="none">Não assinar</option>
                    </select>
                </div>
                <div>
                    <label>Substituir PDF da TRT / ART (Opcional)</label>
                    <input type="file" name="pdf_trt" accept=".pdf">
                    <span class="hint">Se deixar vazio, mantém a TRT já anexada (se houver).</span>
                </div>
                <div>
                    <label>Assinatura Avulsa (.PNG)</label>
                    <input type="file" name="assinatura_avulsa" accept=".png,image/png">
                    <span class="hint">Opcional. Substitui a assinatura padrão neste projeto.</span>
                </div>
            </div>

            <div style="display:flex; gap:10px; justify-content:flex-end; margin-top:10px;">
                <a href="/projeto/{projeto_id}" class="btn sec">Cancelar</a>
                <button type="submit" class="btn green">💾 Salvar Alterações e Regerar Documentos</button>
            </div>
        </form>

        <!-- FORMULÁRIO 2: REIMPORTAÇÃO VIA NOVO PDF -->
        <form id="form-pdf" method="post" action="/projeto/{projeto_id}/editar" enctype="multipart/form-data" style="display:none;">
            <input type="hidden" name="origem_dados" value="pdf">

            <div class="grid-4">
                <div>
                    <label>Etapa do Projeto</label>
                    <select name="status_projeto">
                        {opcoes_status}
                    </select>
                </div>
                <div>
                    <label>Concessionária</label>
                    <select name="concessionaria">
                        <option value="RGE" selected>CPFL / RGE</option>
                    </select>
                </div>
                <div>
                    <label>Modalidade do Projeto</label>
                    <select name="modalidade">
                        <option value="fast" {"selected" if eh_fast else ""}>Fast Track</option>
                        <option value="normal" {"selected" if not eh_fast else ""}>Sem Fast Track</option>
                    </select>
                </div>
                <div>
                    <label>Assinatura Automática nos PDFs</label>
                    <select name="modo_assinatura">
                        <option value="cliente" selected>Modo Cliente (TRT só Contratante + Anexo E + Termo)</option>
                        <option value="procuracao">Modo Procuração (TRT nos 2 campos + Anexo E + Termo)</option>
                        <option value="none">Não assinar</option>
                    </select>
                </div>
            </div>

            <div class="grid-3">
                <div>
                    <label>1. Novo PDF do Projeto / Memorial *</label>
                    <input type="file" name="pdf_projeto" accept=".pdf" required>
                    <span class="hint">Substitui os dados anteriores e regera todos os anexos.</span>
                </div>
                <div>
                    <label>2. Substituir PDF da TRT / ART (Opcional)</label>
                    <input type="file" name="pdf_trt" accept=".pdf">
                    <span class="hint">Se deixar vazio, mantém a TRT já anexada (se houver).</span>
                </div>
                <div>
                    <label>3. Assinatura Avulsa (.PNG)</label>
                    <input type="file" name="assinatura_avulsa" accept=".png,image/png">
                    <span class="hint">Opcional. Substitui a assinatura padrão neste projeto.</span>
                </div>
            </div>

            <div style="display:flex; gap:10px; justify-content:flex-end; margin-top:10px;">
                <a href="/projeto/{projeto_id}" class="btn sec">Cancelar</a>
                <button type="submit" class="btn green">⚡ Reimportar PDF e Regerar Documentos</button>
            </div>
        </form>
    </div>

    <script>
    function alternarModo(modo) {{
        const formManual = document.getElementById('form-manual');
        const formPdf = document.getElementById('form-pdf');
        const btnManual = document.getElementById('btn-modo-manual');
        const btnPdf = document.getElementById('btn-modo-pdf');

        if (modo === 'manual') {{
            formManual.style.display = 'block';
            formPdf.style.display = 'none';
            btnManual.classList.add('active');
            btnPdf.classList.remove('active');
        }} else {{
            formManual.style.display = 'none';
            formPdf.style.display = 'block';
            btnPdf.classList.add('active');
            btnManual.classList.remove('active');
        }}
    }}
    </script>
    """
    return layout_html(f"Editar Projeto - {d['cliente_nome']}", html, user=user, msg=msg, erro=erro)


@app.post("/projeto/{projeto_id}/editar")
async def editar_projeto_submit(
    request: Request,
    projeto_id: int,
    origem_dados: str = Form("manual"),
    status_projeto: str = Form("documentacao_feita"),
    concessionaria: str = Form("RGE"),
    modalidade: str = Form("fast"),
    modo_assinatura: str = Form("cliente"),
    cliente_nome: str = Form(""),
    cpf_cnpj: str = Form(""),
    rg: str = Form(""),
    email: str = Form(""),
    telefone: str = Form(""),
    uc: str = Form(""),
    endereco: str = Form(""),
    bairro: str = Form(""),
    cidade: str = Form(""),
    padrao_ged13: str = Form("TRIFÁSICO - 3F-50A"),
    potencia_kw: str = Form(""),
    potencia_modulos_kwp: str = Form(""),
    qtd_modulos: str = Form("1"),
    marca_modulo: str = Form(""),
    modelo_modulo: str = Form(""),
    qtd_inversores: str = Form("1"),
    marca_inversor: str = Form(""),
    modelo_inversor: str = Form(""),
    pdf_projeto: UploadFile | None = File(None),
    pdf_trt: UploadFile | None = File(None),
    assinatura_avulsa: UploadFile | None = File(None),
):
    user = get_usuario_logado(request)
    if not user:
        return RedirectResponse("/login", status_code=302)

    conn = get_conn()
    proj = conn.execute("SELECT * FROM projetos WHERE id = ?", (projeto_id,)).fetchone()
    if not proj or (proj["usuario_id"] != user["id"] and not user["is_admin"]):
        conn.close()
        raise HTTPException(status_code=404, detail="Projeto não encontrado.")

    proj_dict = dict(proj)
    tem_kanban = usuario_tem_kanban(user)
    status_limpo = normalizar_status_projeto(status_projeto, tem_kanban)

    pasta_destino = proj_dict["pasta_saida"]
    if not pasta_destino:
        pasta_destino = os.path.join(PASTA_PROJETOS, f"user_{user['id']}", datetime.now().strftime("%Y%m%d_%H%M%S"))
    os.makedirs(pasta_destino, exist_ok=True)

    assinatura_para_usar = user["assinatura_path"]
    caminho_avulsa = os.path.join(pasta_destino, "assinatura_avulsa.png")
    if assinatura_avulsa and assinatura_avulsa.filename:
        with open(caminho_avulsa, "wb") as f:
            f.write(await assinatura_avulsa.read())
        assinatura_para_usar = caminho_avulsa
    elif os.path.exists(caminho_avulsa):
        assinatura_para_usar = caminho_avulsa

    arquivos_antigos = json.loads(proj_dict.get("arquivos_json") or "[]")
    trt_existente = None
    for a in arquivos_antigos:
        ident_a = f"{a.get('titulo', '')} {a.get('arquivo', '')}".lower()
        if "trt" in ident_a or "art" in ident_a:
            caminho_trt_antigo = os.path.join(pasta_destino, a["arquivo"])
            if os.path.exists(caminho_trt_antigo):
                trt_existente = a
                break

    manter_nomes = {"assinatura_avulsa.png"}
    if origem_dados != "pdf":
        manter_nomes.add("entrada_projeto.pdf")
    if trt_existente and not (pdf_trt and pdf_trt.filename):
        manter_nomes.add(trt_existente["arquivo"])

    for nome_f in os.listdir(pasta_destino):
        if nome_f not in manter_nomes:
            caminho_f = os.path.join(pasta_destino, nome_f)
            if os.path.isfile(caminho_f):
                try:
                    os.remove(caminho_f)
                except Exception:
                    pass

    try:
        if origem_dados == "pdf":
            if not pdf_projeto or not pdf_projeto.filename:
                conn.close()
                return RedirectResponse(f"/projeto/{projeto_id}/editar?erro=Selecione o arquivo PDF do projeto.", status_code=302)

            caminho_pdf_in = os.path.join(pasta_destino, "entrada_projeto.pdf")
            with open(caminho_pdf_in, "wb") as f:
                f.write(await pdf_projeto.read())

            resultado = processar_projeto_rge(
                pdf_nativiair_path=caminho_pdf_in,
                pasta_modelos=PASTA_MODELOS,
                pasta_destino=pasta_destino,
                eh_fast_track=(modalidade == "fast"),
                tecnico_nome=user["tecnico_nome"],
                tecnico_registro=user["tecnico_registro"],
            )
            dados_salvos = resultado.get("dados", {})
            cpf_final = str(dados_salvos.get("cpf_cnpj") or dados_salvos.get("cpf") or proj_dict.get("cpf_cnpj") or "").strip()
            end_final = str(dados_salvos.get("endereco") or dados_salvos.get("logradouro") or proj_dict.get("endereco") or "").strip()
            cid_final = str(dados_salvos.get("cidade") or dados_salvos.get("municipio") or proj_dict.get("cidade") or "").strip()
        else:
            dados_form = {
                "cliente_nome": cliente_nome,
                "cpf_cnpj": cpf_cnpj,
                "rg": rg,
                "email": email,
                "telefone": telefone,
                "uc": uc,
                "endereco": endereco,
                "bairro": bairro,
                "cidade": cidade,
                "padrao_ged13": padrao_ged13,
                "potencia_kw": potencia_kw,
                "potencia_modulos_kwp": potencia_modulos_kwp,
                "qtd_modulos": qtd_modulos,
                "marca_modulo": marca_modulo,
                "modelo_modulo": modelo_modulo,
                "qtd_inversores": qtd_inversores,
                "marca_inversor": marca_inversor,
                "modelo_inversor": modelo_inversor,
            }
            if hasattr(rge_engine, "processar_projeto_rge_manual"):
                resultado = rge_engine.processar_projeto_rge_manual(
                    dados_form=dados_form,
                    pasta_modelos=PASTA_MODELOS,
                    pasta_destino=pasta_destino,
                    eh_fast_track=(modalidade == "fast"),
                    tecnico_nome=user["tecnico_nome"],
                    tecnico_registro=user["tecnico_registro"],
                )
            else:
                resultado = {
                    "cliente_nome": cliente_nome.strip().upper() or "CLIENTE",
                    "uc": uc.strip(),
                    "potencia_kw": potencia_kw.strip(),
                    "padrao_ged13": padrao_ged13.strip(),
                    "arquivos": [],
                }
            dados_salvos = dados_form
            cpf_final = cpf_cnpj.strip()
            end_final = endereco.strip()
            cid_final = cidade.strip()

        aplicar_assinaturas_arquivos(resultado["arquivos"], pasta_destino, assinatura_para_usar, modo_assinatura)

        if pdf_trt and pdf_trt.filename:
            nome_trt = f"TRT - {resultado['cliente_nome']}.pdf"
            caminho_trt = os.path.join(pasta_destino, nome_trt)
            with open(caminho_trt, "wb") as f:
                f.write(await pdf_trt.read())
            item_trt = {"titulo": "TRT / ART", "arquivo": nome_trt, "tipo": "pdf"}
            aplicar_assinaturas_arquivos([item_trt], pasta_destino, assinatura_para_usar, modo_assinatura)
            resultado["arquivos"].append(item_trt)
        elif trt_existente:
            resultado["arquivos"].append(trt_existente)

        conn.execute("""
            UPDATE projetos
            SET status = ?, concessionaria = ?, modalidade = ?, cliente_nome = ?, cpf_cnpj = ?, uc = ?, endereco = ?, cidade = ?, potencia_kw = ?, padrao_ged13 = ?, dados_json = ?, pasta_saida = ?, arquivos_json = ?
            WHERE id = ?
        """, (
            status_limpo,
            concessionaria,
            "Fast Track" if modalidade == "fast" else "Sem Fast Track",
            resultado["cliente_nome"],
            cpf_final,
            resultado["uc"],
            end_final,
            cid_final,
            resultado["potencia_kw"],
            resultado["padrao_ged13"],
            json.dumps(dados_salvos, ensure_ascii=False),
            pasta_destino,
            json.dumps(resultado["arquivos"], ensure_ascii=False),
            projeto_id,
        ))
        conn.commit()
        conn.close()

        return RedirectResponse(f"/projeto/{projeto_id}?msg=Projeto atualizado e documentos regerados com sucesso!", status_code=302)

    except Exception as e:
        conn.close()
        return RedirectResponse(f"/projeto/{projeto_id}/editar?erro=Erro ao salvar alterações: {str(e)}", status_code=302)


# ==============================================================================
# EXCLUIR PROJETO (MANTÉM O CONTADOR DE USO MENSAL)
# ==============================================================================
@app.post("/projeto/{projeto_id}/excluir")
def excluir_projeto(request: Request, projeto_id: int, origem: str = Form("/")):
    user = get_usuario_logado(request)
    if not user:
        return RedirectResponse("/login", status_code=302)

    conn = get_conn()
    proj = conn.execute("SELECT * FROM projetos WHERE id = ?", (projeto_id,)).fetchone()
    if not proj or (proj["usuario_id"] != user["id"] and not user["is_admin"]):
        conn.close()
        return RedirectResponse("/?erro=Projeto não encontrado.", status_code=302)

    pasta_saida = proj["pasta_saida"]
    if pasta_saida and os.path.exists(pasta_saida):
        shutil.rmtree(pasta_saida, ignore_errors=True)

    conn.execute("DELETE FROM projetos WHERE id = ?", (projeto_id,))
    conn.commit()
    conn.close()

    destino = origem if origem in ("/", "/kanban") else "/"
    return RedirectResponse(f"{destino}?msg=Projeto excluído com sucesso!", status_code=302)


# ==============================================================================
# VISUALIZAR / IMPRIMIR / ALTERAR ETAPA DO PROJETO
# ==============================================================================
@app.get("/projeto/{projeto_id}", response_class=HTMLResponse)
def visualizar_projeto(request: Request, projeto_id: int, doc: str = "", msg: str = "", erro: str = ""):
    user = get_usuario_logado(request)
    if not user:
        return RedirectResponse("/login", status_code=302)

    conn = get_conn()
    proj = conn.execute("SELECT * FROM projetos WHERE id = ?", (projeto_id,)).fetchone()
    conn.close()

    if not proj or (proj["usuario_id"] != user["id"] and not user["is_admin"]):
        raise HTTPException(status_code=404, detail="Projeto não encontrado.")

    tem_kanban = usuario_tem_kanban(user)
    arquivos = json.loads(proj["arquivos_json"] or "[]")
    pdfs = [a for a in arquivos if a["tipo"] == "pdf"]
    editaveis = [a for a in arquivos if a["tipo"] != "pdf"]

    arquivo_inicial = doc if any(p["arquivo"] == doc for p in pdfs) else (pdfs[0]["arquivo"] if pdfs else "")

    botoes_abas = ""
    for p in pdfs:
        ativo = "active" if p["arquivo"] == arquivo_inicial else ""
        botoes_abas += f'<button type="button" class="tab-btn {ativo}" onclick="trocarDoc(\'{esc(p["arquivo"])}\', this)">📄 {esc(p["titulo"])}</button>'

    primeiro_pdf = f"/projeto/{projeto_id}/arquivo/{arquivo_inicial}" if arquivo_inicial else ""

    links_download = f'<a href="/projeto/{projeto_id}/zip" class="btn green">📦 Baixar Tudo (.ZIP)</a> '
    for a in editaveis:
        links_download += f'<a href="/projeto/{projeto_id}/arquivo/{esc(a["arquivo"])}?download=1" class="btn sec" style="font-size:0.85rem; padding:8px 12px;">⬇ {esc(a["titulo"])}</a> '

    status_atual = normalizar_status_projeto(proj["status"], tem_kanban)
    etapas_opcoes = COLUNAS_KANBAN if tem_kanban else ETAPAS_PADRAO
    opcoes_status = ""
    for opt_chave, opt_titulo, _ in etapas_opcoes:
        sel = "selected" if opt_chave == status_atual else ""
        opcoes_status += f'<option value="{opt_chave}" {sel}>{opt_titulo}</option>'

    seletor_status = f"""
    <form method="post" action="/projeto/{projeto_id}/status" style="display:inline-flex; gap:6px; align-items:center; margin:0;">
        <select name="novo_status" style="margin:0; padding:7px 10px; width:auto;">
            {opcoes_status}
        </select>
        <button type="submit" class="btn sec" style="padding:8px 12px; font-size:0.84rem;">Atualizar Etapa</button>
    </form>
    """

    nome_confirm = (proj["cliente_nome"] or "").replace("'", "\\'").replace('"', "&quot;")
    botoes_gerenciar = f"""
    <a href="/projeto/{projeto_id}/editar" class="btn amber" style="padding:8px 14px; font-size:0.85rem;">✏️ Editar</a>
    <form method="post" action="/projeto/{projeto_id}/excluir" style="display:inline; margin:0;" onsubmit="return confirm('Tem certeza que deseja EXCLUIR o projeto de {nome_confirm}? Todos os arquivos deste projeto serão apagados.');">
        <input type="hidden" name="origem" value="/">
        <button type="submit" class="btn red" style="padding:8px 14px; font-size:0.85rem;">🗑 Excluir</button>
    </form>
    """

    btn_voltar_kanban = '<a href="/kanban" class="btn sec" style="padding:7px 12px; font-size:0.85rem;">🗂 Ir para o Kanban</a>' if tem_kanban else ""

    bloco_viewer = (
        f"""
        <div class="tabs">{botoes_abas}</div>
        <div style="margin-bottom:12px;">
            <a id="btn-baixar-atual" href="{primeiro_pdf}?download=1" class="btn" style="font-size:0.88rem; padding:8px 14px;">⬇ Baixar este PDF selecionado</a>
        </div>
        <iframe id="frame-pdf" class="pdf-viewer" src="{primeiro_pdf}"></iframe>
        """
        if pdfs
        else '<p style="color:#94a3b8;">Nenhum PDF gerado ainda para este projeto.</p>'
    )

    html = f"""
    <div style="margin-bottom:14px; display:flex; gap:8px; flex-wrap:wrap;">
        <a href="/" class="btn sec" style="padding:7px 12px; font-size:0.85rem;">← Voltar para Projetos</a>
        {btn_voltar_kanban}
    </div>
    <div class="card">
        <div style="display:flex; justify-content:space-between; align-items:flex-start; flex-wrap:wrap; gap:14px;">
            <div>
                <span style="font-size:0.8rem; color:#f59e0b; font-weight:700;">CÓDIGO: {esc(proj['codigo'] or f'PRJ{proj["id"]:05d}')}</span>
                <h2 style="margin:4px 0 6px 0;">{esc(proj['cliente_nome'])}</h2>
                <p style="margin:0; color:#94a3b8; font-size:0.92rem;">
                    <strong>Concessionária:</strong> {esc(proj['concessionaria'])} ({esc(proj['modalidade'])}) |
                    <strong>UC:</strong> {esc(proj['uc'] or '—')} |
                    <strong>Potência:</strong> {esc(proj['potencia_kw'] or '—')} kW |
                    <strong>Padrão:</strong> {esc(proj['padrao_ged13'] or '—')}
                </p>
            </div>
            <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center;">
                {seletor_status}
                {botoes_gerenciar}
                {links_download}
            </div>
        </div>
    </div>

    <div class="card">
        <h3>Documentos do Projeto</h3>
        {bloco_viewer}
    </div>

    <script>
    function trocarDoc(nomeArquivo, btn) {{
        document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
        btn.classList.add('active');
        const url = `/projeto/{projeto_id}/arquivo/` + encodeURIComponent(nomeArquivo);
        document.getElementById('frame-pdf').src = url;
        document.getElementById('btn-baixar-atual').href = url + '?download=1';
    }}
    </script>
    """
    return layout_html(f"Projeto - {proj['cliente_nome']}", html, user=user, msg=msg, erro=erro)


@app.post("/projeto/{projeto_id}/status")
def atualizar_status_projeto(request: Request, projeto_id: int, novo_status: str = Form(...)):
    user = get_usuario_logado(request)
    if not user:
        return RedirectResponse("/login", status_code=302)

    tem_kanban = usuario_tem_kanban(user)
    chaves_validas = CHAVES_KANBAN if tem_kanban else CHAVES_PADRAO
    if novo_status not in chaves_validas:
        return RedirectResponse(f"/projeto/{projeto_id}", status_code=302)

    conn = get_conn()
    conn.execute("UPDATE projetos SET status = ? WHERE id = ? AND usuario_id = ?", (novo_status, projeto_id, user["id"]))
    conn.commit()
    conn.close()
    return RedirectResponse(f"/projeto/{projeto_id}?msg=Etapa atualizada!", status_code=302)


@app.get("/projeto/{projeto_id}/arquivo/{nome_arquivo}")
def servir_arquivo_projeto(request: Request, projeto_id: int, nome_arquivo: str, download: int = 0):
    user = get_usuario_logado(request)
    if not user:
        raise HTTPException(status_code=401)

    conn = get_conn()
    proj = conn.execute("SELECT * FROM projetos WHERE id = ?", (projeto_id,)).fetchone()
    conn.close()

    if not proj or (proj["usuario_id"] != user["id"] and not user["is_admin"]):
        raise HTTPException(status_code=404)

    caminho = os.path.join(proj["pasta_saida"], os.path.basename(nome_arquivo))
    if not os.path.exists(caminho):
        raise HTTPException(status_code=404)

    if download:
        return FileResponse(caminho, filename=os.path.basename(nome_arquivo))
    return FileResponse(caminho)


@app.get("/projeto/{projeto_id}/zip")
def baixar_zip_projeto(request: Request, projeto_id: int):
    user = get_usuario_logado(request)
    if not user:
        raise HTTPException(status_code=401)

    conn = get_conn()
    proj = conn.execute("SELECT * FROM projetos WHERE id = ?", (projeto_id,)).fetchone()
    conn.close()

    if not proj or (proj["usuario_id"] != user["id"] and not user["is_admin"]):
        raise HTTPException(status_code=404)

    arquivos = json.loads(proj["arquivos_json"] or "[]")
    nome_zip = f"{limpar_nome_arquivo(proj['cliente_nome'])} - {proj['concessionaria']}.zip"
    caminho_zip = os.path.join(proj["pasta_saida"], nome_zip)

    with zipfile.ZipFile(caminho_zip, "w", zipfile.ZIP_DEFLATED) as zf:
        for item in arquivos:
            arq_path = os.path.join(proj["pasta_saida"], item["arquivo"])
            if os.path.exists(arq_path):
                zf.write(arq_path, arcname=item["arquivo"])

    return FileResponse(caminho_zip, filename=nome_zip)


# ==============================================================================
# PERFIL DO COMPRADOR (1, 2 OU 3 TÉCNICOS) E ASSINATURAS
# ==============================================================================
@app.get("/perfil", response_class=HTMLResponse)
def perfil_page(request: Request, msg: str = "", erro: str = ""):
    user = get_usuario_logado(request)
    if not user:
        return RedirectResponse("/login", status_code=302)

    ts_cache = int(datetime.now().timestamp())
    perfis = get_perfis_usuario(user)

    cartoes = ""
    for idx, p in enumerate(perfis):
        tem_png = bool(p["assinatura_path"] and os.path.exists(p["assinatura_path"]))
        preview_png = (
            f'<div style="background:#fff; padding:10px; border-radius:8px; display:inline-block; margin-bottom:14px;"><img src="/perfil/slot-img/{idx}?v={ts_cache}" style="max-height:80px;"></div>'
            if tem_png
            else "<p style='color:#94a3b8; font-size:0.88rem;'>Nenhuma assinatura enviada neste técnico.</p>"
        )
        titulo_slot = f"Responsável Técnico {idx + 1}" if len(perfis) > 1 else "Minha Assinatura & Dados Técnicos"
        ativo_tag = (
            '<span class="badge" style="background:#059669; margin-left:8px;">Ativo</span>'
            if (len(perfis) > 1 and p["nome"].strip() and p["nome"].strip() == (user["tecnico_nome"] or "").strip())
            else ""
        )

        cartoes += f"""
        <div class="card">
            <h3>{titulo_slot}{ativo_tag}</h3>
            <form method="post" action="/perfil/salvar-slot/{idx}" enctype="multipart/form-data">
                <div class="grid-2">
                    <div>
                        <label>Nome Completo do Responsável Técnico</label>
                        <input type="text" name="tecnico_nome" value="{esc(p['nome'])}" required placeholder="Augusto Cheiz">
                    </div>
                    <div>
                        <label>Registro / CPF / CFT / CREA</label>
                        <input type="text" name="tecnico_registro" value="{esc(p['registro'])}" required placeholder="04130415069">
                    </div>
                </div>
                <label>Imagem da Assinatura (.PNG com fundo transparente)</label>
                <input type="file" name="assinatura_png" accept=".png,image/png">
                <div>
                    <label>Assinatura Salva:</label>
                    {preview_png}
                </div>
                <button type="submit" class="btn green">Salvar Técnico {idx + 1}</button>
            </form>
        </div>
        """

    return layout_html("Minha Assinatura", cartoes, user=user, msg=msg, erro=erro)


@app.post("/perfil/salvar-slot/{slot_idx}")
async def salvar_slot_tecnico(
    request: Request,
    slot_idx: int,
    tecnico_nome: str = Form(...),
    tecnico_registro: str = Form(...),
    assinatura_png: UploadFile | None = File(None),
):
    user = get_usuario_logado(request)
    if not user:
        return RedirectResponse("/login", status_code=302)

    perfis = get_perfis_usuario(user)
    if slot_idx < 0 or slot_idx >= len(perfis):
        return RedirectResponse("/perfil", status_code=302)

    ass_path = perfis[slot_idx]["assinatura_path"]
    if assinatura_png and assinatura_png.filename:
        ass_path = os.path.join(PASTA_ASSINATURAS, f"user_{user['id']}_slot_{slot_idx}.png")
        with open(ass_path, "wb") as f:
            f.write(await assinatura_png.read())

    perfis[slot_idx] = {
        "nome": tecnico_nome.strip(),
        "registro": tecnico_registro.strip(),
        "assinatura_path": ass_path,
    }

    conn = get_conn()
    conn.execute(
        "UPDATE usuarios SET tecnico_nome = ?, tecnico_registro = ?, assinatura_path = ?, perfis_json = ? WHERE id = ?",
        (
            perfis[slot_idx]["nome"],
            perfis[slot_idx]["registro"],
            perfis[slot_idx]["assinatura_path"],
            json.dumps(perfis, ensure_ascii=False),
            user["id"],
        ),
    )
    conn.commit()
    conn.close()

    return RedirectResponse(f"/perfil?msg=Dados e assinatura do Técnico {slot_idx + 1} atualizados com sucesso!", status_code=302)


@app.post("/perfil/selecionar-slot/{slot_idx}")
def selecionar_slot_tecnico(request: Request, slot_idx: int, next: str = "/"):
    user = get_usuario_logado(request)
    if not user:
        return RedirectResponse(next, status_code=302)

    perfis = get_perfis_usuario(user)
    if slot_idx < 0 or slot_idx >= len(perfis):
        return RedirectResponse(next, status_code=302)

    escolhido = perfis[slot_idx]
    if not escolhido["nome"].strip():
        return RedirectResponse("/perfil?erro=Preencha primeiro o nome e a assinatura deste técnico.", status_code=302)

    conn = get_conn()
    conn.execute(
        "UPDATE usuarios SET tecnico_nome = ?, tecnico_registro = ?, assinatura_path = ? WHERE id = ?",
        (escolhido["nome"], escolhido["registro"], escolhido["assinatura_path"], user["id"]),
    )
    conn.commit()
    conn.close()

    sep = "&" if "?" in next else "?"
    return RedirectResponse(f"{next}{sep}msg=Responsável Técnico ativo alterado para {escolhido['nome']}!", status_code=302)


@app.get("/perfil/slot-img/{slot_idx}")
def ver_slot_img(request: Request, slot_idx: int):
    user = get_usuario_logado(request)
    if not user:
        raise HTTPException(status_code=404)
    perfis = get_perfis_usuario(user)
    if slot_idx < 0 or slot_idx >= len(perfis):
        raise HTTPException(status_code=404)
    caminho = perfis[slot_idx]["assinatura_path"]
    if not caminho or not os.path.exists(caminho):
        raise HTTPException(status_code=404)
    return FileResponse(caminho, headers={"Cache-Control": "no-store"})


# ==============================================================================
# PAINEL ADMINISTRATIVO (GERENCIAR COMPRADORES, LIMITES, KANBAN E EXCLUSÃO)
# ==============================================================================
@app.get("/admin", response_class=HTMLResponse)
def admin_page(request: Request, msg: str = "", erro: str = ""):
    user = get_usuario_logado(request)
    if not user or not user["is_admin"]:
        return RedirectResponse("/", status_code=302)

    conn = get_conn()
    usuarios = conn.execute("SELECT * FROM usuarios ORDER BY id ASC").fetchall()
    conn.close()

    linhas = ""
    for u in usuarios:
        usados_mes = contar_projetos_mes_atual(u["id"])
        status_badge = '<span style="color:#34d399;">Ativo</span>' if u["ativo"] else '<span style="color:#f87171;">Bloqueado</span>'
        cota_str = "Ilimitado (Admin)" if u["is_admin"] else f"<strong>{usados_mes}</strong> / {u['limite_mensal']} este mês"
        qtd_tec = int(u["multi_tecnico"] or 1)
        tec_badge = f' <span class="badge" style="background:#059669;">{qtd_tec} Técnicos</span>' if qtd_tec > 1 else ""
        kanban_ativo = bool(u["is_admin"] or int(u["pode_kanban"] or 0) == 1)
        kanban_badge = ' <span class="badge" style="background:#f59e0b; color:#0f172a;">Kanban</span>' if kanban_ativo else ""

        acoes = "—"
        if not u["is_admin"]:
            txt_btn_status = "Bloquear" if u["ativo"] else "Ativar"
            txt_btn_kanban = "Revogar Kanban" if kanban_ativo else "Liberar Kanban"
            cor_btn_kanban = "sec" if kanban_ativo else "amber"
            nome_seguro = u["nome_acesso"].replace("'", "\\'").replace('"', "&quot;")
            email_seguro = u["email"].replace("'", "\\'").replace('"', "&quot;")
            acoes = f"""
            <form method="post" action="/admin/atualizar-cota" style="display:inline-flex; gap:6px; align-items:center; margin:0;">
                <input type="hidden" name="target_id" value="{u['id']}">
                <input type="number" name="limite_mensal" value="{u['limite_mensal']}" min="0" style="width:75px; margin:0; padding:5px 8px;">
                <button type="submit" class="btn" style="padding:6px 10px; font-size:0.82rem;">Salvar Limite</button>
            </form>
            <form method="post" action="/admin/alternar-kanban" style="display:inline; margin-left:6px;">
                <input type="hidden" name="target_id" value="{u['id']}">
                <button type="submit" class="btn {cor_btn_kanban}" style="padding:6px 10px; font-size:0.82rem;">{txt_btn_kanban}</button>
            </form>
            <form method="post" action="/admin/alternar-status" style="display:inline; margin-left:6px;">
                <input type="hidden" name="target_id" value="{u['id']}">
                <button type="submit" class="btn sec" style="padding:6px 10px; font-size:0.82rem;">{txt_btn_status}</button>
            </form>
            <form method="post" action="/admin/excluir-usuario" style="display:inline; margin-left:6px;" onsubmit="return confirm('Tem certeza que deseja EXCLUIR permanentemente o cadastro de {nome_seguro} ({email_seguro}) e todos os seus projetos? Essa ação não pode ser desfeita.');">
                <input type="hidden" name="target_id" value="{u['id']}">
                <button type="submit" class="btn red">🗑 Excluir</button>
            </form>
            """

        linhas += f"""
        <tr>
            <td>{esc(u['nome_acesso'])}{tec_badge}{kanban_badge}<br><small style="color:#94a3b8;">{esc(u['email'])}</small></td>
            <td>{esc(u['tecnico_nome']) if u['tecnico_nome'] else '<span style="color:#64748b;">Não preenchido</span>'}</td>
            <td>{cota_str}</td>
            <td>{status_badge}</td>
            <td>{acoes}</td>
        </tr>"""

    html = f"""
    <div class="card">
        <h2>Cadastrar Novo Cliente (Comprador)</h2>
        <form method="post" action="/admin/criar-usuario">
            <div class="grid-2">
                <div>
                    <label>Nome do Comprador / Empresa</label>
                    <input type="text" name="nome_acesso" required placeholder="Ex: Empresa Solar LTDA">
                </div>
                <div>
                    <label>E-mail de Login</label>
                    <input type="email" name="email" required placeholder="cliente@email.com">
                </div>
            </div>
            <div class="grid-3">
                <div>
                    <label>Senha Inicial</label>
                    <input type="text" name="senha" required placeholder="Crie uma senha">
                </div>
                <div>
                    <label>Limite de Projetos por Mês</label>
                    <input type="number" name="limite_mensal" value="20" min="1" required>
                </div>
                <div>
                    <label>Quantidade de Técnicos na Conta</label>
                    <select name="multi_tecnico">
                        <option value="1" selected>1 Técnico</option>
                        <option value="2">2 Técnicos</option>
                        <option value="3">3 Técnicos</option>
                    </select>
                </div>
            </div>
            <label style="display:inline-flex; align-items:center; gap:8px; cursor:pointer; color:#f8fafc; margin-bottom:14px;">
                <input type="checkbox" name="pode_kanban" value="1" style="width:auto; margin:0;">
                Liberar acesso à aba Kanban (8 etapas)
            </label>
            <br>
            <button type="submit" class="btn green">+ Criar Acesso</button>
        </form>
    </div>

    <div class="card">
        <h2>Controle de Clientes e Cotas Mensais</h2>
        <table>
            <thead>
                <tr>
                    <th>Cliente / Login</th>
                    <th>Responsável Técnico Ativo</th>
                    <th>Uso Mensal / Limite</th>
                    <th>Status</th>
                    <th>Gerenciar Cota, Kanban e Acesso</th>
                </tr>
            </thead>
            <tbody>{linhas}</tbody>
        </table>
    </div>
    """
    return layout_html("Painel Admin", html, user=user, msg=msg, erro=erro)


@app.post("/admin/criar-usuario")
def admin_criar_usuario(
    request: Request,
    nome_acesso: str = Form(...),
    email: str = Form(...),
    senha: str = Form(...),
    limite_mensal: int = Form(10),
    multi_tecnico: int = Form(1),
    pode_kanban: int = Form(0),
):
    user = get_usuario_logado(request)
    if not user or not user["is_admin"]:
        return RedirectResponse("/", status_code=302)

    qtd = max(1, min(3, multi_tecnico))
    kanban_flag = 1 if int(pode_kanban or 0) == 1 else 0
    slots_iniciais = [{"nome": "", "registro": "", "assinatura_path": ""} for _ in range(qtd)]

    try:
        conn = get_conn()
        conn.execute("""
            INSERT INTO usuarios (nome_acesso, email, senha_hash, is_admin, ativo, limite_mensal, multi_tecnico, pode_kanban, tecnico_nome, tecnico_registro, perfis_json, criado_em)
            VALUES (?, ?, ?, 0, 1, ?, ?, ?, '', '', ?, ?)
        """, (
            nome_acesso.strip(),
            email.lower().strip(),
            hash_senha(senha.strip()),
            limite_mensal,
            qtd,
            kanban_flag,
            json.dumps(slots_iniciais, ensure_ascii=False),
            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        ))
        conn.commit()
        conn.close()
        return RedirectResponse("/admin?msg=Cliente cadastrado com sucesso!", status_code=302)
    except Exception:
        return RedirectResponse("/admin?erro=Este e-mail já está cadastrado.", status_code=302)


@app.post("/admin/atualizar-cota")
def admin_atualizar_cota(request: Request, target_id: int = Form(...), limite_mensal: int = Form(...)):
    user = get_usuario_logado(request)
    if not user or not user["is_admin"]:
        return RedirectResponse("/", status_code=302)

    conn = get_conn()
    conn.execute("UPDATE usuarios SET limite_mensal = ? WHERE id = ? AND is_admin = 0", (limite_mensal, target_id))
    conn.commit()
    conn.close()
    return RedirectResponse("/admin?msg=Limite mensal atualizado!", status_code=302)


@app.post("/admin/alternar-kanban")
def admin_alternar_kanban(request: Request, target_id: int = Form(...)):
    user = get_usuario_logado(request)
    if not user or not user["is_admin"]:
        return RedirectResponse("/", status_code=302)

    conn = get_conn()
    conn.execute(
        "UPDATE usuarios SET pode_kanban = CASE WHEN pode_kanban = 1 THEN 0 ELSE 1 END WHERE id = ? AND is_admin = 0",
        (target_id,),
    )
    conn.commit()
    conn.close()
    return RedirectResponse("/admin?msg=Permissão do Kanban atualizada!", status_code=302)


@app.post("/admin/alternar-status")
def admin_alternar_status(request: Request, target_id: int = Form(...)):
    user = get_usuario_logado(request)
    if not user or not user["is_admin"]:
        return RedirectResponse("/", status_code=302)

    conn = get_conn()
    conn.execute("UPDATE usuarios SET ativo = CASE WHEN ativo = 1 THEN 0 ELSE 1 END WHERE id = ? AND is_admin = 0", (target_id,))
    conn.commit()
    conn.close()
    return RedirectResponse("/admin?msg=Status do acesso alterado!", status_code=302)


@app.post("/admin/excluir-usuario")
def admin_excluir_usuario(request: Request, target_id: int = Form(...)):
    user = get_usuario_logado(request)
    if not user or not user["is_admin"]:
        return RedirectResponse("/", status_code=302)

    conn = get_conn()
    alvo = conn.execute("SELECT * FROM usuarios WHERE id = ? AND is_admin = 0", (target_id,)).fetchone()
    if not alvo:
        conn.close()
        return RedirectResponse("/admin?erro=Cadastro não encontrado ou não pode ser excluído.", status_code=302)

    if alvo["assinatura_path"] and os.path.exists(alvo["assinatura_path"]):
        try:
            os.remove(alvo["assinatura_path"])
        except Exception:
            pass

    for slot_idx in range(3):
        slot_png = os.path.join(PASTA_ASSINATURAS, f"user_{target_id}_slot_{slot_idx}.png")
        if os.path.exists(slot_png):
            try:
                os.remove(slot_png)
            except Exception:
                pass

    pasta_user = os.path.join(PASTA_PROJETOS, f"user_{target_id}")
    if os.path.exists(pasta_user):
        shutil.rmtree(pasta_user, ignore_errors=True)

    conn.execute("DELETE FROM projetos WHERE usuario_id = ?", (target_id,))
    conn.execute("DELETE FROM uso_mensal WHERE usuario_id = ?", (target_id,))
    conn.execute("DELETE FROM usuarios WHERE id = ? AND is_admin = 0", (target_id,))
    conn.commit()
    conn.close()

    return RedirectResponse(f"/admin?msg=Cadastro de {alvo['nome_acesso']} excluído com sucesso!", status_code=302)