import traceback
from xmlrpc import client

import pandas as pd
import io
import os
import json
import requests
import datetime
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, Cm
from docx.enum.table import WD_TABLE_ALIGNMENT
import firebase_admin 
from firebase_admin import auth, credentials, firestore
from google.oauth2 import service_account
from google.cloud import firestore
from datetime import datetime, timezone, timedelta
from nicegui import app, ui
from functools import lru_cache
from nicegui import app, run, ui
import sys
import traceback 

# =========================================================================
# 1. ARQUIVOS ESTÁTICOS & INICIALIZAÇÃO SEGURA DO FIREBASE
# =========================================================================

app.add_static_files("/static", ".")

import json
import os
import firebase_admin
from firebase_admin import credentials
from firebase_admin import firestore as fb_firestore


def inicializar_firebase():
    if not firebase_admin._apps:
        firebase_json_str = os.environ.get("FIREBASE_CREDENTIALS")

        if firebase_json_str:
            try:
                # Tenta converter a string JSON direto
                cred_dict = json.loads(firebase_json_str)
            except json.JSONDecodeError:
                # Se houver falha de formatação/aspas no Railway, limpa a string
                cleaned_str = firebase_json_str.strip().strip("'").strip('"')
                cred_dict = json.loads(cleaned_str)

            cred = credentials.Certificate(cred_dict)
            firebase_admin.initialize_app(cred)
        else:
            cred = credentials.Certificate("credenciais.json")
            firebase_admin.initialize_app(cred)

    return fb_firestore.client()

# =========================================================================
# 2. IDENTIDADE VISUAL BIBLIOKHAN (ROXO, LILÁS, BRANCO E AZUL TECH)
# =========================================================================

def aplicar_tema_bibliokhan():
    """Injeta a paleta oficial da BiblioKhan nos componentes NiceGUI/Quasar."""
    ui.colors(
        primary="#6D28D9",    # Roxo principal (ações e destaques)
        secondary="#0284C7",  # Azul Tech (botões secundários, links e ícones)
        accent="#B19FFB",     # Lilás oficial BiblioKhan
        dark="#1E1B4B",       # Roxo-azulado profundo
        positive="#059669",
        negative="#DC2626",
        warning="#D97706",
    )
    ui.add_head_html('''
    <style>
        .bibliokhan-gradient {
            background: linear-gradient(135deg, #4A154B 0%, #1E1B4B 100%);
        }
    </style>
''')


# =========================================================================
# 3. REGRAS DE NEGÓCIO: CRÉDITOS, HISTÓRICO, ABNT E EXPORTAÇÃO DOCX
# =========================================================================

def atualizar_saldo_usuario(uid: str) -> int:
    if not uid:
        return 0
    db = inicializar_firebase() # <--- Inicializa o banco aqui
    try:
        doc_ref = db.collection("usuarios").document(uid)
        doc = doc_ref.get()

        if doc.exists:
            dados = doc.to_dict()
            saldo = dados.get("creditos", 0)
        else:
            saldo = 4
            email_usuario = app.storage.user.get("usuario_atual", "").lower().strip()
            doc_ref.set({
                "email": email_usuario,
                "creditos": saldo
            }, merge=True)

        app.storage.user["creditos_ativos"] = saldo
        return saldo
    except Exception as e:
        ui.notify(f"Erro ao sincronizar/consultar saldo: {e}", type="negative")
        return app.storage.user.get("creditos_ativos", 0)


from datetime import date, datetime


def _licenca_instituicao_valida(dados_inst: dict) -> bool:
    """Verifica se a licença institucional está ativa e dentro da validade_licenca."""
    if not dados_inst.get("ativa", True):
        return False

    valor = dados_inst.get("validade_licenca")
    if not valor:
        return True

    data_str = (
        valor.strftime("%Y-%m-%d")
        if hasattr(valor, "strftime")
        else str(valor).strip()[:10]
    )
    try:
        return datetime.strptime(data_str, "%Y-%m-%d").date() >= date.today()
    except ValueError:
        return True


def descontar_credito_usuario(uid: str):
    if not uid:
        return None

    db = inicializar_firebase()

    try:
        user_ref = db.collection("usuarios").document(uid)
        transaction = db.transaction()

        @firestore.transactional
        def _transacao_desconto(tx):
            user_snap = user_ref.get(transaction=tx)
            if not user_snap.exists:
                return None

            dados_user = user_snap.to_dict() or {}
            inst_id = dados_user.get("instituicao_id")

            # 1. Se o usuário está vinculado a uma instituição, tenta descontar do saldo compartilhado
            if inst_id:
                inst_ref = db.collection("instituicoes").document(inst_id)
                inst_snap = inst_ref.get(transaction=tx)

                if inst_snap.exists:
                    dados_inst = inst_snap.to_dict() or {}
                    saldo_inst = int(dados_inst.get("creditos_ativos", 0))

                    if _licenca_instituicao_valida(dados_inst) and saldo_inst > 0:
                        novo_saldo_inst = saldo_inst - 1
                        tx.update(inst_ref, {"creditos_ativos": novo_saldo_inst})
                        return novo_saldo_inst

                # Se a licença institucional estiver inativa, expirada ou zerada, bloqueia o desconto
                return None

            # 2. Caso contrário (modo individual), desconta dos créditos pessoais do usuário
            saldo_atual = int(dados_user.get("creditos", 0))
            if saldo_atual <= 0:
                return None

            novo_saldo = saldo_atual - 1
            tx.update(user_ref, {"creditos": novo_saldo})
            return novo_saldo

        return _transacao_desconto(transaction)
    except Exception:
        sys.stderr.write(traceback.format_exc())
        sys.stderr.flush()
        return None


def salvar_historico_firestore(
    uid_usuario: str, email_usuario: str, titulo_livro: str, assuntos_lista: list
) -> bool:
    db = inicializar_firebase() # <--- Inicializa o banco aqui
    try:
        db.collection("historico").add({
            "uid": uid_usuario,
            "email": email_usuario,
            "titulo": titulo_livro,
            "assuntos": assuntos_lista,
            "data": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
        })
        return True
    except Exception as e:
        print(f"Erro ao salvar histórico: {e}")
        return False


def api_obter_produtividade_juridica(uid_usuario: str) -> pd.DataFrame:
    db = inicializar_firebase() # <--- Inicializa o banco aqui
    try:
        docs = db.collection("historico").where("uid", "==", uid_usuario).stream()
        lista_dados = []
        for doc in docs:
            dados = doc.to_dict()
            assuntos = dados.get("assuntos", [])
            assuntos_str = ", ".join(assuntos) if isinstance(assuntos, list) else str(assuntos)
            lista_dados.append({
                "data": dados.get("data", ""),
                "email": dados.get("email", ""),
                "titulo": dados.get("titulo", ""),
                "assunto": assuntos_str,
            })
        df = pd.DataFrame(lista_dados)
        if df.empty:
            df = pd.DataFrame(columns=["data", "email", "titulo", "assunto"])
        return df
    except Exception as e:
        ui.notify(f"Erro ao carregar produtividade: {e}", type="negative")
        return pd.DataFrame(columns=["data", "email", "titulo", "assunto"])

import sys
import traceback
from nicegui import app, run, ui


def carregar_dados_perfil_firestore(uid_user: str = "", email_user: str = "") -> dict:
    if "inicializar_firebase" not in globals():
        return {}

    db = inicializar_firebase()
    try:
        doc = None
        if uid_user:
            snap = db.collection("usuarios").document(uid_user).get()
            if snap.exists:
                doc = snap.to_dict() or {}
        elif email_user:
            docs = (
                db.collection("usuarios")
                .where("email", "==", email_user.lower().strip())
                .limit(1)
                .stream()
            )
            for item in docs:
                doc = item.to_dict() or {}
                break

        if not doc:
            return {}

        return {
            "profissao": doc.get("profissao", "") or "",
            "instituicao": doc.get("instituicao", "") or "",
            "foto_perfil": doc.get("foto_perfil", "") or "",
        }
    except Exception:
        sys.stderr.write(traceback.format_exc())
        sys.stderr.flush()
        return {}


async def hidratar_perfil_ao_iniciar():
    client = ui.context.client
    uid_user = app.storage.user.get("user_uid") or ""
    email_user = (
        app.storage.user.get("email")
        or app.storage.user.get("usuario_atual")
        or ""
    ).lower().strip()

    if not uid_user and not email_user:
        return

    dados = await run.io_bound(carregar_dados_perfil_firestore, uid_user, email_user)
    if not dados:
        return

    with client:
        app.storage.user["profissao"] = dados["profissao"]
        app.storage.user["instituicao"] = dados["instituicao"]
        app.storage.user["foto_perfil"] = dados["foto_perfil"]


def formatar_nome_autor_abnt(nome_completo: str) -> str:
    partes = nome_completo.strip().split()
    if not partes:
        return ""
    if len(partes) == 1:
        return partes[0].upper()
    sobrenome = partes[-1].upper()
    prenomes = " ".join(partes[:-1])
    return f"{sobrenome}, {prenomes}"


def obter_data_acesso_abnt() -> str:
    meses_abnt = {
        1: "jan.", 2: "fev.", 3: "mar.", 4: "abr.",
        5: "maio", 6: "jun.", 7: "jul.", 8: "ago.",
        9: "set.", 10: "out.", 11: "nov.", 12: "dez."
    }
    hoje = datetime.now()
    return f"{hoje.day} {meses_abnt[hoje.month]} {hoje.year}"


def gerar_citacao_abnt_nbr6023(
    tipo_autor, autores_lista, entidade_nome, titulo,
    tem_organizador, organizador_nome, abreviatura_org,
    edicao, editora, cidade, ano, paginas_input,
    grau_academico, instituicao, area_concentracao, url_acesso
) -> str:
    autoria_str = ""
    if tipo_autor == "Pessoa Física":
        autores_formatados = [formatar_nome_autor_abnt(a) for a in autores_lista if a.strip()]
        if autores_formatados:
            if len(autores_formatados) <= 3:
                autoria_str = "; ".join(autores_formatados)
            else:
                autoria_str = f"{autores_formatados[0]} *et al.*"
        elif tem_organizador and organizador_nome:
            org_fmt = formatar_nome_autor_abnt(organizador_nome)
            autoria_str = f"{org_fmt} ({abreviatura_org})"
    else:
        autoria_str = entidade_nome.strip().upper()

    if autoria_str and not autoria_str.endswith("."):
        autoria_str += "."

    titulo_bold = f"**{titulo.strip()}**." if titulo.strip() else ""

    if grau_academico == "Livro / Código / Obra Geral":
        edicao_str = f"{edicao.strip()} " if edicao.strip() else ""
        editora_str = editora.strip() if editora.strip() else "s. n."
        cidade_str = cidade.strip() if cidade.strip() else "s. l."
        paginas_str = f"{paginas_input.strip()} p." if paginas_input.strip() else ""
        ref = f"{autoria_str} {titulo_bold} {edicao_str}{cidade_str}: {editora_str}, {ano}. {paginas_str}"
    else:
        inst_str = instituicao.strip() if instituicao.strip() else "Instituição não informada"
        cidade_str = cidade.strip() if cidade.strip() else "s. l."
        paginas_str = f"{paginas_input.strip()} f." if paginas_input.strip() else ""
        area_str = f" em {area_concentracao.strip()}" if area_concentracao.strip() else ""
        ref = (
            f"{autoria_str} {titulo_bold} {ano}. {paginas_str} "
            f"{grau_academico}{area_str} – {inst_str}, {cidade_str}, {ano}."
        )

    if url_acesso.strip():
        data_acesso = obter_data_acesso_abnt()
        ref += f" Disponível em: {url_acesso.strip()}. Acesso em: {data_acesso}."

    return ref.strip()


def gerar_docx_referencias_lote(lote_fichas: list) -> io.BytesIO:
    doc = Document()
    doc.add_heading("Referências Bibliográficas (ABNT NBR 6023)", level=1)

    for item in lote_fichas:
        ref_texto = item.get("citacao_abnt", "").strip()
        if not ref_texto:
            continue

        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(12)

        partes = ref_texto.split("**")
        for idx, parte in enumerate(partes):
            run = p.add_run(parte)
            if idx % 2 != 0:
                run.bold = True

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer


# =========================================================================
# 4. AUTENTICAÇÃO & TELA DE LOGIN PROFISSIONAL (/login)
# =========================================================================
from datetime import date, datetime


def _licenca_valida_login(dados_inst: dict) -> bool:
    if not dados_inst.get("ativa", True):
        return False

    valor = dados_inst.get("validade_licenca")
    if not valor:
        return True

    data_str = (
        valor.strftime("%Y-%m-%d")
        if hasattr(valor, "strftime")
        else str(valor).strip()[:10]
    )
    try:
        return datetime.strptime(data_str, "%Y-%m-%d").date() >= date.today()
    except ValueError:
        return True


def atualizar_saldo_usuario(uid: str) -> int:
    if not uid:
        app.storage.user["creditos_ativos"] = 0
        app.storage.user["instituicao_id"] = None
        return 0

    db = inicializar_firebase()
    user_snap = db.collection("usuarios").document(uid).get()
    if not user_snap.exists:
        app.storage.user["creditos_ativos"] = 0
        app.storage.user["instituicao_id"] = None
        return 0

    dados_user = user_snap.to_dict() or {}
    inst_id = dados_user.get("instituicao_id")

    if inst_id:
        inst_snap = db.collection("instituicoes").document(inst_id).get()
        if inst_snap.exists:
            dados_inst = inst_snap.to_dict() or {}
            app.storage.user["instituicao_id"] = inst_id
            app.storage.user["instituicao"] = dados_inst.get(
                "nome", dados_user.get("instituicao", "")
            )

            if _licenca_valida_login(dados_inst):
                saldo_inst = int(dados_inst.get("creditos_ativos", 0))
            else:
                saldo_inst = 0

            app.storage.user["creditos_ativos"] = saldo_inst
            return saldo_inst

        app.storage.user["instituicao_id"] = None

    saldo_ind = int(dados_user.get("creditos", 0))
    app.storage.user["instituicao_id"] = None
    app.storage.user["creditos_ativos"] = saldo_ind
    return saldo_ind

import bcrypt


import bcrypt
from firebase_admin import auth as fb_auth


def salvar_senha_hash_firestore(identificador: str, senha_plana: str) -> str:
    """Gera hash bcrypt, salva em usuarios/{doc_id} com merge=True e retorna o doc_id."""
    if not identificador or not senha_plana:
        return ""

    db = inicializar_firebase()
    senha_hash = bcrypt.hashpw(
        senha_plana.encode("utf-8"), bcrypt.gensalt()
    ).decode("utf-8")

    chave = identificador.strip()
    email_limpo = chave.lower()

    # 1. Tenta localizar pelo campo 'email' na coleção 'usuarios'
    docs = list(
        db.collection("usuarios")
        .where(filter=FieldFilter("email", "==", email_limpo))
        .stream()
    )

    if docs:
        doc_id = docs[0].id
        for d in docs:
            db.collection("usuarios").document(d.id).set(
                {"senha": senha_hash, "email": email_limpo},
                merge=True,
            )
        return doc_id

    # 2. Se não achou por e-mail, tenta pelo ID direto do documento
    doc_ref = db.collection("usuarios").document(chave)
    if doc_ref.get().exists:
        doc_ref.set({"senha": senha_hash}, merge=True)
        return chave

    # 3. Se não existir documento em 'usuarios', usa o UID do Firebase Auth se existir
    doc_id_final = email_limpo
    try:
        user_auth = fb_auth.get_user_by_email(email_limpo)
        if user_auth and user_auth.uid:
            doc_id_final = user_auth.uid
    except Exception:
        pass

    db.collection("usuarios").document(doc_id_final).set(
        {"email": email_limpo, "senha": senha_hash, "creditos": 4},
        merge=True,
    )
    return doc_id_final


import traceback
import bcrypt
from firebase_admin import auth as fb_auth
from google.cloud.firestore_v1.base_query import FieldFilter


def verificar_login_firebase(email: str, senha: str) -> bool:
    email_limpo = (email or "").strip().lower()
    senha_limpa = senha or ""

    if not email_limpo or not senha_limpa:
        ui.notify("Informe e-mail e senha.", type="warning")
        return False

    try:
        db = inicializar_firebase()

        docs = list(
            db.collection("usuarios")
            .where(filter=FieldFilter("email", "==", email_limpo))
            .stream()
        )

        usuario_encontrado = None
        for doc in docs:
            dados = doc.to_dict() or {}
            dados["id"] = doc.id
            usuario_encontrado = dados
            if dados.get("senha"):
                break

        if not usuario_encontrado:
            try:
                user_auth = fb_auth.get_user_by_email(email_limpo)
                if user_auth:
                    doc_id = salvar_senha_hash_firestore(user_auth.uid, senha_limpa)
                    snap = db.collection("usuarios").document(doc_id).get()
                    usuario_encontrado = snap.to_dict() or {}
                    usuario_encontrado["id"] = doc_id
                    usuario_encontrado["email"] = email_limpo
            except Exception:
                pass

        if not usuario_encontrado:
            ui.notify("Acesso negado: E-mail não cadastrado.", type="negative")
            return False

        doc_id = usuario_encontrado.get("id")
        senha_hash_banco = usuario_encontrado.get("senha")

        print(
            "[LOGIN DEBUG]",
            "doc_id=", doc_id,
            "tem_hash=", bool(senha_hash_banco),
            "len_hash=", len(str(senha_hash_banco or "")),
            "prefixo_hash=", str(senha_hash_banco or "")[:4],
            "len_senha=", len(senha_limpa),
        )

        if not senha_hash_banco:
            salvar_senha_hash_firestore(doc_id or email_limpo, senha_limpa)
            senha_valida = True
        else:
            senha_valida = bcrypt.checkpw(
                senha_limpa.encode("utf-8"), senha_hash_banco.encode("utf-8")
            )

        if not senha_valida:
            ui.notify("Acesso negado: Senha incorreta.", type="negative")
            return False

        email_salvo = (usuario_encontrado.get("email") or email_limpo).lower().strip()
        eh_admin = email_salvo == "sabslobeu@gmail.com"

        app.storage.user["logado"] = True
        app.storage.user["email"] = email_salvo
        app.storage.user["usuario_atual"] = email_salvo
        app.storage.user["user_uid"] = doc_id
        app.storage.user["profissao"] = usuario_encontrado.get("profissao", "")
        app.storage.user["instituicao"] = usuario_encontrado.get("instituicao", "")
        app.storage.user["instituicao_id"] = usuario_encontrado.get("instituicao_id")
        app.storage.user["foto_perfil"] = usuario_encontrado.get("foto_perfil", "")
        app.storage.user["is_admin"] = eh_admin

        if "atualizar_saldo_usuario" in globals():
            try:
                atualizar_saldo_usuario(doc_id)
            except Exception:
                pass

        return True

    except Exception as e:
        detalhe = f"{type(e).__name__}: {e}"
        print(f"Erro no login -> {detalhe}")
        traceback.print_exc()
        ui.notify(f"Erro no login: {detalhe}", type="negative")
        return False

def redefinir_senha_usuario_firestore(email: str, nova_senha: str) -> bool:
    """Atualiza o hash bcrypt no campo 'senha' do documento do usuário no Firestore."""
    db = inicializar_firebase()
    email_limpo = (email or "").strip().lower()
    if not email_limpo or not nova_senha:
        return False

    senha_hash = bcrypt.hashpw(
        nova_senha.encode("utf-8"), bcrypt.gensalt()
    ).decode("utf-8")

    docs = list(
        db.collection("usuarios")
        .where(filter=FieldFilter("email", "==", email_limpo))
        .stream()
    )
    if not docs:
        return False

    for d in docs:
        db.collection("usuarios").document(d.id).set(
            {"senha": senha_hash}, merge=True
        )
    return True
redefinir_senha_usuario_firestore("sabslobeu@gmail.com", "sabsadmin")

def realizar_logout(redirecionar: str = "/login"):
    """Limpa os dados de sessão do usuário e redireciona para a tela de login."""
    try:
        app.storage.user["logado"] = False
        app.storage.user["email"] = ""
        app.storage.user["usuario_atual"] = ""
        app.storage.user["user_uid"] = ""
        app.storage.user["is_admin"] = False
        app.storage.user["profissao"] = ""
        app.storage.user["instituicao"] = ""
        app.storage.user["instituicao_id"] = None
        app.storage.user["foto_perfil"] = ""
    except Exception as e:
        print(f"Aviso ao limpar sessão no logout: {e}")

    if redirecionar and "ui" in globals():
        try:
            ui.navigate.to(redirecionar)
        except Exception:
            pass

import bcrypt
import os

@ui.page("/login")
def pagina_login():
    aplicar_tema_bibliokhan()

    if app.storage.user.get("logado", False):
        ui.navigate.to("/")
        return

    # Modal de recuperação de senha
    with ui.dialog() as dialog_senha, ui.card().classes("p-6 max-w-md rounded-2xl border-t-4 border-purple-600"):
        with ui.row().classes("items-center gap-2 mb-2"):
            ui.icon("vpn_key", size="sm").classes("text-purple-600")
            ui.label("Recuperação de Acesso").classes("text-lg font-bold text-slate-800")
        ui.label(
            "Como medida de segurança, a alteração de credenciais é validada diretamente pela administração. "
            "Para redefinir sua senha, entre em contato com o suporte técnico:"
        ).classes("text-sm text-slate-600 leading-relaxed")
        ui.label("bibliokhancontato@gmail.com").classes("text-sm font-bold text-sky-600 mt-2")
        with ui.row().classes("w-full justify-end mt-4"):
            ui.button("Entendi", on_click=dialog_senha.close).props("unelevated color=primary")

    # Container principal Split-Screen
    with ui.row().classes("w-full min-h-screen m-0 p-0 flex flex-wrap lg:flex-nowrap"):

        # COLUNA ESQUERDA: Card/Painel Institucional em Roxo Suave (#7C3AED)
        with ui.column().classes(
            "w-full lg:w-5/12 text-white p-12 justify-between min-h-[400px] lg:min-h-screen shadow-xl"
        ).style("background-color: #7C3AED;"):
            with ui.column().classes("gap-5"):
                if os.path.exists("logo_bibliokhan.png"):
                    with ui.card().classes("p-2 bg-white/95 rounded-2xl shadow-md w-fit mb-2"):
                        ui.image("/static/logo_bibliokhan.png").classes("w-28 rounded-xl")

                ui.label("BiblioKhan").classes("text-4xl font-extrabold tracking-tight text-white")
                ui.label("O ecossistema inteligente para o profissional bibliotecário").classes(
                    "text-lg font-medium text-purple-100"
                )
                ui.separator().classes("bg-white/20 my-2")
                
                # Texto narrativo institucional sobre a BiblioKhan
                ui.label(
                    "O BiblioKhan nasceu para transformar a rotina das bibliotecas através da tecnologia. "
                    "Nossa missão é unir a precisão técnica — como a rigorosa catalogação no padrão AACR2" \
                    " e a conformidade com as normas ABNT — trazendo à agilidade que você precisa no dia a dia, reduzindo o tempo "
                    "gasto em tarefas repetitivas e elevando a qualidade dos serviços de informação."
                ).classes("text-sm text-purple-50 leading-relaxed font-light")

                # Badges tecnológicos
                with ui.row().classes("gap-2 mt-2 flex-wrap"):
                    ui.badge("Padrão AACR2", color="sky-6").classes("px-3 py-1 text-xs font-semibold")
                    ui.badge("Normas ABNT NBR 6023", color="indigo-5").classes("px-3 py-1 text-xs font-semibold")
                    ui.badge("Fichas Automatizadas", color="purple-9").classes("px-3 py-1 text-xs font-semibold")

            # Rodapé institucional com autoria
            with ui.column().classes("gap-1 text-xs text-purple-100 mt-8 lg:mt-0"):
                ui.label("Criado por: Bibliotecária Sabrina Lobeu").classes("text-white font-semibold")
                ui.label("Suporte Institucional: bibliokhancontato@gmail.com").classes("text-purple-200")

        # COLUNA DIREITA: Card de Login / Cadastro centralizado
        with ui.column().classes("w-full lg:w-7/12 items-center justify-center p-6 lg:p-12 min-h-screen bg-[#F8F7FF]"):
            with ui.card().classes(
                "w-full max-w-md p-8 shadow-xl rounded-2xl bg-white border border-purple-200"
            ):
                if os.path.exists("logo_bibliokhan.png"):
                    ui.image("/static/logo_bibliokhan.png").classes("w-20 mx-auto mb-3 lg:hidden rounded-lg")

                with ui.row().classes("items-center gap-2 mb-1"):
                    ui.icon("lock", size="sm").classes("text-purple-600")
                    ui.label("Área do Cliente").classes("text-2xl font-bold text-slate-800")
                ui.label("Acesse sua conta para continuar catalogando.").classes(
                    "text-sm text-slate-500 mb-4"
                )

                # Abas estilizadas
                with ui.tabs ().classes("w-full text-slate-700 border-b border-purple-100") as tabs:
                    aba_entrar = ui.tab("Entrar", icon="login")
                    aba_cadastrar = ui.tab("Criar Conta", icon="person_add")

                with ui.tab_panels(tabs, value=aba_entrar).classes("w-full mt-5 bg-transparent"):

                    # --- PAINEL 1: ENTRAR ---
                    with ui.tab_panel(aba_entrar).classes("p-0 gap-4 flex flex-col"):
                        email_login = ui.input("E-mail de Usuário").props("outlined dense color=primary").classes("w-full")
                        senha_login = ui.input(
                            "Senha de Acesso", password=True, password_toggle_button=True
                        ).props("outlined dense color=primary").classes("w-full")

                        def acao_entrar():
                            if not email_login.value or not senha_login.value:
                                ui.notify("Por favor, preencha o e-mail e a senha.", type="warning")
                                return
                            if verificar_login_firebase(email_login.value, senha_login.value):
                                email_logado = (
                                    app.storage.user.get("email")
                                    or app.storage.user.get("usuario_atual")
                                    or ""
                                ).lower().strip()

                                ui.notify("Bem-vindo ao BiblioKhan!", type="positive")

                                if email_logado == "sabslobeu@gmail.com":
                                    ui.navigate.to("/admin")
                                else:
                                    ui.navigate.to("/")

                        senha_login.on("keydown.enter", acao_entrar)

                        # Botão na cor original do tema (primary)
                        ui.button("Entrar no Sistema", icon="arrow_forward", on_click=acao_entrar).props(
                            "unelevated color=primary"
                        ).classes("w-full py-2.5 font-semibold rounded-xl shadow-md")

                        ui.button(
                            "Esqueceu sua senha ou quer trocar a senha provisória?",
                            on_click=dialog_senha.open
                        ).props("flat dense no-caps size=sm color=secondary").classes("w-full mt-1")

                    # --- PAINEL 2: CRIAR CONTA ---
                    with ui.tab_panel(aba_cadastrar).classes("p-0 gap-4 flex flex-col"):
                        novo_email = ui.input("Novo E-mail").props("outlined dense color=primary").classes("w-full")
                        nova_senha = ui.input(
                            "Escolha uma senha", password=True, password_toggle_button=True
                        ).props("outlined dense color=primary").classes("w-full")

                        def acao_cadastrar():
                            db = inicializar_firebase()
                            email_limpo = (novo_email.value or "").lower().strip()
                            senha_limpa = (nova_senha.value or "").strip()
                            if not email_limpo or not senha_limpa:
                                ui.notify("Preencha e-mail e senha.", type="warning")
                                return
                            try:
                                user_criado = auth.create_user(email=email_limpo, password=senha_limpa)
                                db.collection("usuarios").document(user_criado.uid).set(
                                    {"email": email_limpo, "creditos": 4},
                                    merge=True,
                                )
                                salvar_senha_hash_firestore(user_criado.uid, senha_limpa)
                                ui.notify(
                                    "Conta criada com sucesso! 4 créditos liberados. Faça o login.",
                                    type="positive"
                                )
                                novo_email.value = ""
                                nova_senha.value = ""
                                tabs.set_value(aba_entrar)
                            except Exception as e:
                                erro_str = str(e)
                                if "EMAIL_EXISTS" in erro_str or "already exists" in erro_str:
                                    ui.notify("Este e-mail já está cadastrado. Tente fazer login.", type="warning")
                                else:
                                    ui.notify(f"Erro ao criar conta: {e}", type="negative")

                        nova_senha.on("keydown.enter", acao_cadastrar)

                        # Botão de cadastro na cor original do tema (secondary)
                        ui.button(
                            "Criar Conta (4 Créditos Grátis)", icon="check_circle", on_click=acao_cadastrar
                        ).props("unelevated color=secondary").classes("w-full py-2.5 font-semibold rounded-xl shadow-md")

                        ui.label("Ao criar sua conta, você concorda com os termos institucionais do BiblioKhan.").classes(
                            "text-[11px] text-slate-400 text-center mt-1"
                        )
# =========================================================================
# 5. LAYOUT DA ÁREA LOGADA (BARRA LATERAL BRANCA/LILÁS + CABEÇALHO TECH)
# =========================================================================

def abrir_modal_perfil():
    import base64

    email_user = (
        app.storage.user.get("email")
        or app.storage.user.get("usuario_atual")
        or ""
    ).lower().strip()
    uid_user = app.storage.user.get("user_uid")

    def _buscar_instituicao_ativa(db, inst_texto: str):
        """Busca na coleção 'instituicoes' por codigo_acesso ou nome exato."""
        if not inst_texto:
            return None, None

        # 1. Tenta pelo código de acesso (ex.: BIB-2026)
        docs_cod = (
            db.collection("instituicoes")
            .where("codigo_acesso", "==", inst_texto)
            .where("ativa", "==", True)
            .limit(1)
            .stream()
        )
        doc = next(docs_cod, None)
        if doc:
            return doc.id, doc.to_dict() or {}

        # 2. Se não achou por código, tenta pelo nome da instituição
        docs_nome = (
            db.collection("instituicoes")
            .where("nome", "==", inst_texto)
            .where("ativa", "==", True)
            .limit(1)
            .stream()
        )
        doc = next(docs_nome, None)
        if doc:
            return doc.id, doc.to_dict() or {}

        return None, None

    def _gravar_firestore(prof: str, inst: str, foto: str):
        if "inicializar_firebase" not in globals():
            return {"vinculada": False, "mensagem": ""}

        db = inicializar_firebase()
        inst_id, dados_inst = _buscar_instituicao_ativa(db, inst)

        if inst_id:
            payload = {
                "profissao": prof,
                "instituicao": dados_inst.get("nome", inst),
                "instituicao_id": inst_id,
                "foto_perfil": foto,
            }
            info_retorno = {
                "vinculada": True,
                "instituicao_id": inst_id,
                "instituicao_nome": dados_inst.get("nome", inst),
                "creditos_instituicao": int(dados_inst.get("creditos_ativos", 0)),
                "mensagem": f"Vinculado à {dados_inst.get('nome', inst)}!",
            }
        else:
            # Sem vínculo institucional: mantém texto livre e limpa vínculo anterior
            payload = {
                "profissao": prof,
                "instituicao": inst,
                "instituicao_id": None,
                "foto_perfil": foto,
            }
            info_retorno = {
                "vinculada": False,
                "instituicao_id": None,
                "instituicao_nome": inst,
                "mensagem": "",
            }

        if uid_user:
            db.collection("usuarios").document(uid_user).set(payload, merge=True)
        elif email_user:
            docs = db.collection("usuarios").where("email", "==", email_user).stream()
            for doc in docs:
                db.collection("usuarios").document(doc.id).set(payload, merge=True)
                break

        return info_retorno

    with ui.dialog() as dialog, ui.card().classes("w-full max-w-md p-6 gap-4 rounded-2xl"):
        with ui.row().classes("items-center gap-2"):
            ui.icon("badge", size="sm").classes("text-purple-700")
            ui.label("Personalizar Perfil").classes("text-lg font-bold text-slate-800")

        input_profissao = (
            ui.input(
                "Profissão / Cargo",
                placeholder="Ex.: Bibliotecária, Pesquisador, Professor",
                value=app.storage.user.get("profissao", ""),
            )
            .props("outlined dense")
            .classes("w-full")
        )

        input_instituicao = (
            ui.input(
                "Instituição ou Código da Equipe",
                placeholder="Ex.: BIB-2026 ou Biblioteca Central",
                value=app.storage.user.get("instituicao", ""),
            )
            .props("outlined dense")
            .classes("w-full")
        )

        nova_foto = {"data_url": app.storage.user.get("foto_perfil", "")}

        def ao_enviar_foto(e):
            mime = e.type or "image/png"
            raw_bytes = e.content.read()
            b64 = base64.b64encode(raw_bytes).decode("utf-8")
            data_url = f"data:{mime};base64,{b64}"

            if len(data_url.encode("utf-8")) > 750_000:
                ui.notify(
                    "Imagem muito grande para salvar direto no Firestore. Use uma foto menor (até ~500 KB).",
                    type="warning",
                )
                return

            nova_foto["data_url"] = data_url
            ui.notify("Imagem selecionada! Clique em Salvar para aplicar.", type="info")

        ui.upload(
            label="Foto de perfil (PNG, JPG ou WEBP)",
            auto_upload=True,
            on_upload=ao_enviar_foto,
        ).props("accept=image/* flat bordered").classes("w-full")

        async def salvar_perfil():
            client = ui.context.client
            prof = (input_profissao.value or "").strip()
            inst = (input_instituicao.value or "").strip()
            foto = nova_foto["data_url"]

            app.storage.user["profissao"] = prof
            app.storage.user["instituicao"] = inst
            app.storage.user["foto_perfil"] = foto

            try:
                resultado = await run.io_bound(_gravar_firestore, prof, inst, foto)
                with client:
                    if resultado and resultado.get("vinculada"):
                        app.storage.user["instituicao_id"] = resultado["instituicao_id"]
                        app.storage.user["instituicao"] = resultado["instituicao_nome"]
                        app.storage.user["creditos_ativos"] = resultado["creditos_instituicao"]
                        ui.notify(
                            f"Perfil salvo! {resultado['mensagem']} Saldo da equipe: {resultado['creditos_instituicao']} créditos.",
                            type="positive",
                        )
                    else:
                        app.storage.user["instituicao_id"] = None
                        ui.notify("Perfil atualizado com sucesso!", type="positive")

                    dialog.close()
                    ui.navigate.reload()
            except Exception as exc:
                with client:
                    ui.notify(f"Salvo na sessão; aviso ao gravar no banco: {exc}", type="warning")
                    dialog.close()

        with ui.row().classes("justify-end gap-2 mt-2"):
            ui.button("Cancelar", on_click=dialog.close).props("flat")
            ui.button("Salvar", icon="check", on_click=salvar_perfil).props("unelevated color=primary")

    dialog.open()


def criar_layout_logado(titulo_pagina: str = "BiblioKhan"):
    aplicar_tema_bibliokhan()

    usuario_email = ""
    saldo = 0

    if app.storage.user.get("logado"):
        uid = app.storage.user.get("user_uid")
        saldo = atualizar_saldo_usuario(uid)
        usuario_email = (
            app.storage.user.get("email")
            or app.storage.user.get("usuario_atual")
            or ""
        )

    # Cabeçalho superior em degradê Roxo -> Azul Tech
    with ui.header().classes("bibliokhan-gradient text-white items-center justify-between px-6 py-3 shadow-md"):
        with ui.row().classes("items-center gap-3"):
            ui.button(icon="menu", on_click=lambda: sidebar.toggle()).props("flat round color=white")
            ui.label("BiblioKhan").classes("text-lg font-extrabold tracking-wide")
        ui.label(titulo_pagina).classes("text-sm text-purple-100 hidden sm:block font-medium")

    # Barra lateral em Branco com detalhes em Roxo e Lilás
    with ui.left_drawer(value=True).classes(
        "bg-white border-r border-purple-200 p-5 flex flex-col justify-between shadow-sm"
    ) as sidebar:

        with ui.column().classes("w-full gap-2"):
            if os.path.exists("logo_bibliokhan.png"):
                ui.image("/static/logo_bibliokhan.png").classes("w-32 mx-auto mb-1 rounded-xl")

            ui.separator().classes("bg-purple-100 my-2")

            if not app.storage.user.get("logado"):
                ui.label("Faça login para acessar os recursos.").classes("text-xs text-gray-500")
                ui.button(
                    "Entrar",
                    on_click=lambda: ui.navigate.to("/login"),
                    icon="login",
                ).props("unelevated color=primary").classes("w-full mt-2")

            # Card de Perfil e Créditos Disponíveis
            with ui.card().classes("w-full p-3.5 bg-[#F8F7FF] border border-purple-200 shadow-xs rounded-xl gap-2"):
                foto_perfil = app.storage.user.get("foto_perfil") or ""
                profissao_user = app.storage.user.get("profissao") or ""
                instituicao_user = app.storage.user.get("instituicao") or ""

                with ui.row().classes("w-full items-center justify-between gap-2"):
                    with ui.row().classes("items-center gap-2.5 min-w-0 flex-1"):
                        if foto_perfil:
                            ui.image(foto_perfil).classes(
                                "w-11 h-11 rounded-full object-cover border border-purple-300 shrink-0"
                            )
                        else:
                            inicial = (usuario_email[0].upper() if usuario_email else "U")
                            ui.avatar(
                                inicial,
                                color="purple-700",
                                text_color="white",
                                size="md",
                            ).classes("shrink-0")

                        with ui.column().classes("gap-0.5 min-w-0 flex-1"):
                            ui.label("Perfil Ativo").classes(
                                "text-[10px] font-bold uppercase tracking-wider text-purple-900"
                            )
                            ui.label(usuario_email or "Visitante").classes(
                                "text-xs font-semibold text-slate-800 truncate w-full"
                            )
                            if profissao_user:
                                ui.label(profissao_user).classes(
                                    "text-[11px] text-purple-800 font-medium truncate w-full"
                                )
                            if instituicao_user:
                                ui.label(instituicao_user).classes(
                                    "text-[11px] text-slate-500 truncate w-full"
                                )

                    # Menu dos 3 pontinhos ao lado do perfil
                    with ui.button(icon="more_vert").props("flat round dense color=primary").classes("shrink-0"):
                        with ui.menu():
                            ui.menu_item(
                                "Editar foto e perfil",
                                on_click=abrir_modal_perfil,
                            )

                with ui.row().classes(
                    "w-full items-center justify-between bg-[#B19FFB]/30 border border-[#B19FFB] px-3 py-2 rounded-lg mt-1"
                ):
                    ui.label("💳 Créditos").classes("text-xs font-bold text-purple-950")
                    label_saldo = ui.label(f"{saldo}").classes("text-lg font-extrabold text-purple-800")

            # Espaço reservado para os controles/menus das próximas partes
            container_menu_sidebar = ui.column().classes("w-full gap-2 mt-2")

        # Botão de Sair na base da barra lateral
        with ui.column().classes("w-full pt-4 border-t border-purple-100"):
            ui.button("Sair do Sistema", icon="logout", on_click=realizar_logout).props(
                "outline color=primary"
            ).classes("w-full rounded-xl font-semibold")

    return container_menu_sidebar, label_saldo


# =========================================================================
# 6. ROTA PRINCIPAL (PROTEGIDA POR LOGIN - RECEBERÁ AS PRÓXIMAS PARTES)
# =========================================================================

@ui.page("/")
async def pagina_principal():
    if not app.storage.user.get("logado", False):
        ui.navigate.to("/login")
        return

    await hidratar_perfil_ao_iniciar()

    container_sidebar, label_saldo = criar_layout_logado()

    with ui.column().classes("w-full max-w-7xl mx-auto p-6 gap-6"):
        with ui.card().classes("w-full p-6 bg-white rounded-2xl shadow-sm border border-purple-100 bibliokhan-card-accent"):
            ui.label("Assistente de Catalogação BiblioKhan").classes("text-2xl font-bold text-purple-950")
            ui.label(
                "Estrutura de autenticação e tema oficial configurados com sucesso. "
                "Pronto para receber as abas e o formulário principal."
            ).classes("text-sm text-slate-600")


    import requests
import urllib3

# Suprime avisos de certificado SSL ao consultar a API pública do VCB Senado
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)


# =========================================================================
# 5B. ESTADO DA SESSÃO, API VCB SENADO E EXPORTAÇÃO DE FICHAS (.DOCX)
# =========================================================================

def inicializar_sessao_usuario():
    """Garante que as variáveis de trabalho da sessão existam em app.storage.user."""
    app.storage.user.setdefault("lote_fichas", [])
    app.storage.user.setdefault("assuntos_selecionados", [])
    app.storage.user.setdefault("form_id", 0)
    app.storage.user.setdefault("logado", False)
    app.storage.user.setdefault("creditos_ativos", 0)
    app.storage.user.setdefault("usuario_atual", "")
    app.storage.user.setdefault("user_uid", "")


def buscar_vcb_senado(termo_busca: str) -> list:
    """Consulta a API oficial do Vocabulário Controlado Básico (VCB) do Senado Federal."""
    if not termo_busca or not termo_busca.strip():
        return []

    url_api = "https://adm.senado.leg.br/vcb/vocab/services.php"
    params = {"task": "search", "arg": termo_busca.strip(), "output": "json"}
    try:
        resposta = requests.get(url_api, params=params, timeout=8, verify=False)
        if resposta.status_code == 200:
            dados = resposta.json()
            resultados_formatados = []
            bloco_result = dados.get("result", {})
            if isinstance(bloco_result, dict):
                for chave, item in bloco_result.items():
                    if isinstance(item, dict) and "string" in item:
                        resultados_formatados.append({
                            "termo": item["string"].strip(),
                            "id": f"VCB-{item.get('term_id', chave)}",
                            "note": "Termo oficial homologado pelo Vocabulário Controlado do Senado Federal.",
                        })
            return resultados_formatados
    except Exception:
        return []
    return []


from docx.shared import Pt, Cm
from docx.enum.table import WD_ROW_HEIGHT_RULE

def gerar_docx_lote(lista_fichas: list) -> io.BytesIO:
    """
    Gera um documento Word (.docx) contendo as fichas catalográficas em caixa
    padronizada de 12,5 cm x 7,5 cm (Table Grid, fonte Courier New 10pt),
    uma abaixo da outra na mesma página.
    """
    doc = Document()

    section = doc.sections[0]
    section.left_margin = Pt(72)
    section.right_margin = Pt(72)

    for idx, ficha_texto in enumerate(lista_fichas):
        if idx > 0:
            espaco = doc.add_paragraph()
            espaco.paragraph_format.space_before = Pt(6)
            espaco.paragraph_format.space_after = Pt(6)

        table = doc.add_table(rows=1, cols=1)
        table.style = "Table Grid"
        table.autofit = False
        table.allow_autofit = False

        # Largura exata de 12,5 cm
        table.columns[0].width = Cm(12.5)

        # Altura exata de 7,5 cm
        row = table.rows[0]
        row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
        row.height = Cm(7.5)

        cell = table.cell(0, 0)
        cell.width = Cm(12.5)
        cell._element.clear_content()

        p = cell.add_paragraph()
        run = p.add_run(ficha_texto)
        run.font.name = "Courier New"
        run.font.size = Pt(10)

        p.paragraph_format.left_indent = Pt(10)
        p.paragraph_format.right_indent = Pt(10)
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(10)

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer


# =========================================================================
# 5C. REGRAS BIBLIOTECONÔMICAS: ENTRADA/CORPO, CUTTER-SANBORN E MARC21
# =========================================================================

def formatar_entrada_e_corpo(
    tipo_autor, autores_lista, entidade, titulo,
    tem_organizador, organizador_nome, tipo_org,
    tem_tradutor, tradutor_nome
):
    """Define o ponto de acesso principal (entrada) e a menção de responsabilidade."""
    entrada = ""
    corpo_autores = ""
    entrada_por_titulo = False

    if tem_organizador and tipo_autor == "Pessoa Física" and not any(a.strip() for a in autores_lista):
        entrada_por_titulo = True
        entrada = ""
        corpo_autores = f"{tipo_org} por {organizador_nome.strip()}"
    elif tipo_autor == "Entidade (Órgão/Instituição)":
        entrada = entidade.strip().upper()
        corpo_autores = ""
    else:
        autores = [a.strip() for a in autores_lista if a.strip()]
        qtd = len(autores)

        if qtd == 1:
            partes = autores[0].split()
            entrada = f"{partes[-1].upper()}, {' '.join(partes[:-1])}." if len(partes) > 1 else f"{autores[0].upper()}."
            corpo_autores = autores[0]
        elif 2 <= qtd <= 3:
            partes = autores[0].split()
            entrada = f"{partes[-1].upper()}, {' '.join(partes[:-1])}." if len(partes) > 1 else f"{autores[0].upper()}."
            corpo_autores = ", ".join(autores)
        elif qtd >= 4:
            entrada_por_titulo = True
            entrada = ""
            corpo_autores = f"{autores[0]} [et al.]"

        if tem_organizador and organizador_nome.strip() and qtd < 4:
            corpo_autores += f" ; {tipo_org} por {organizador_nome.strip()}"

    if tem_tradutor and tradutor_nome.strip():
        if corpo_autores:
            corpo_autores += f" ; tradução por {tradutor_nome.strip()}"
        else:
            corpo_autores = f"tradução por {tradutor_nome.strip()}"

    return entrada, corpo_autores, entrada_por_titulo


@lru_cache(maxsize=1)
def _carregar_tabela_cutter() -> pd.DataFrame:
    """Baixa e mantém em cache na memória a tabela Cutter-Sanborn do repositório."""
    url_csv = "https://raw.githubusercontent.com/Biblio-Khan/gerador-ficha-cat/refs/heads/main/cutter.csv"
    df = pd.read_csv(url_csv, sep=",", encoding="utf-8", quotechar='"')
    df.columns = df.columns.str.strip().str.lower()
    col_nome = "name" if "name" in df.columns else df.columns[0]
    col_id = "id" if "id" in df.columns else df.columns[1]
    df["Name_Clean"] = df[col_nome].astype(str).str.strip().str.upper()
    df["Id_Clean"] = df[col_id].astype(str).str.strip().apply(lambda x: x.split(".")[0])
    return df[["Name_Clean", "Id_Clean"]]


def buscar_na_tabela_cutter(texto_para_busca: str, titulo_obra: str) -> str:
    """Calcula a notação de autor (Cutter) a partir do sobrenome/entidade e título da obra."""
    if not texto_para_busca or not titulo_obra:
        return "X000x"

    sub_busca = texto_para_busca.strip().upper()
    try:
        df = _carregar_tabela_cutter()
        match = df[df["Name_Clean"] <= sub_busca].sort_values(by="Name_Clean").tail(1)
        num = match["Id_Clean"].values[0] if not match.empty else "200"
    except Exception:
        num = "200"

    titulo_limpo = titulo_obra.strip().upper()
    artigos = ["O ", "A ", "OS ", "AS ", "UM ", "UMA ", "UNS ", "UMAS "]
    for artigo in artigos:
        if titulo_limpo.startswith(artigo):
            titulo_limpo = titulo_limpo[len(artigo):].strip()
            break

    letra_titulo = titulo_limpo[0].lower() if titulo_limpo else "t"
    return f"{sub_busca[0]}{num}{letra_titulo}"


def calcular_cutter(
    tipo_autor, autores_lista, entidade="", titulo="",
    tem_organizador=False, organizador_nome=""
) -> str:
    """Identifica o elemento principal de entrada para gerar o código Cutter."""
    if tipo_autor == "Entidade (Órgão/Instituição)" and entidade:
        texto_base = entidade
    elif tipo_autor == "Pessoa Física" and autores_lista and any(a.strip() for a in autores_lista):
        autor_principal = [a.strip() for a in autores_lista if a.strip()][0]
        partes = autor_principal.split()
        texto_base = partes[-1] if len(partes) > 1 else autor_principal
    elif tem_organizador or tipo_autor == "Organizador":
        partes_org = organizador_nome.strip().split()
        texto_base = partes_org[-1] if len(partes_org) > 1 else organizador_nome
    else:
        texto_base = "Autor"

    return buscar_na_tabela_cutter(texto_base, titulo)


def gerar_marc21_completo(dados: dict) -> str:
    """Monta a estrutura de campos MARC21 a partir dos metadados catalográficos."""
    marc_lines = [
        "000 00000nam a2200000 i 4500",
        f"100 1#$a{dados.get('entrada', '')}",
        f"245 10$a{dados.get('titulo', '')}",
    ]

    local = dados.get("local_editora", "")
    if local and local != " : ":
        marc_lines.append(f"260 ##$a{local}")

    paginas = dados.get("paginas", "")
    dimensoes = dados.get("dimensoes", "")
    if paginas or dimensoes:
        marc_lines.append(f"300 ##$a{paginas} p. ; {dimensoes} cm.")

    tipo = dados.get("tipo", "")
    if tipo and "Livro" not in tipo:
        inst = dados.get("instituicao", "")
        ano = dados.get("ano", "")
        marc_lines.append(f"502 ##$a{tipo} - {inst}, {ano}.")

    for assunto in dados.get("assuntos", []):
        if assunto:
            marc_lines.append(f"650 #4$a{assunto}")

    if dados.get("area"):
        marc_lines.append(f"650 #4$a{dados.get('area')}")

    return "\n".join(marc_lines)

   

# =========================================================================
# 6. ROTA PRINCIPAL: ABAS, PAINEL DE LOTE E COLUNA ESQUERDA DO FORMULÁRIO
# =========================================================================

@ui.page("/")
def pagina_principal():
    if not app.storage.user.get("logado", False):
        ui.navigate.to("/login")
        return

    inicializar_sessao_usuario()
    container_sidebar, label_saldo = criar_layout_logado()

    with ui.column().classes("w-full max-w-7xl mx-auto p-6 gap-5"):

        # Alerta se o usuário estiver sem créditos
        if app.storage.user.get("creditos_ativos", 0) <= 0:
            with ui.row().classes(
                "w-full items-center gap-3 bg-amber-50 border-l-4 border-amber-500 p-4 rounded-xl text-amber-900 shadow-xs"
            ):
                ui.icon("lock", size="sm").classes("text-amber-600")
                ui.label(
                    "O painel de salvamento está bloqueado. Adquira créditos ou aguarde a restauração para continuar."
                ).classes("text-sm font-medium")

        # Cabeçalho institucional da área de trabalho
        with ui.column().classes("gap-0.5"):
            ui.label("Assistente de Catalogação — BiblioKhan").classes("text-2xl font-extrabold text-purple-950")
            ui.label("Ficha Catalográfica, MARC21 e Referências ABNT.").classes("text-sm text-slate-500")

        # Sistema de Abas (com destaque lilás #B19FFB configurado no tema)
        with ui.tabs().classes(
            "w-full bg-white rounded-t-xl border-b border-purple-200 px-2 pt-1 shadow-xs"
        ) as abas_principais:
            tab_gerador = ui.tab("Gerar Ficha", icon="auto_stories")

        with ui.tab_panels(abas_principais, value=tab_gerador).classes("w-full bg-transparent p-0"):

            # =============================================================
            # ABA 1: GERADOR DE FICHA CATALOGRÁFICA
            # =============================================================
            with ui.tab_panel(tab_gerador).classes("p-0 gap-6 flex flex-col"):

                # --- PAINEL DE LOTE REATIVO ---
                @ui.refreshable
                def renderizar_painel_lote():
                    lote = app.storage.user.get("lote_fichas", [])
                    qtd_fichas = len(lote)

                    with ui.card().classes(
                        "w-full p-5 bg-white rounded-2xl border border-purple-100 shadow-xs"
                    ):
                        with ui.row().classes("w-full items-center justify-between flex-wrap gap-4"):
                            with ui.row().classes("items-center gap-2"):
                                ui.icon("inventory_2", size="sm").classes("text-purple-700")
                                ui.label(f"Lote: {qtd_fichas} Ficha(s)").classes(
                                    "text-lg font-bold text-purple-950"
                                )

                            if qtd_fichas > 0:
                                with ui.row().classes("items-center gap-2 flex-wrap"):
                                    # 1. Fichas Catalográficas (Word)
                                    ui.button(
                                        "Fichas (Word)",
                                        icon="description",
                                        on_click=lambda: ui.download(
                                            gerar_docx_lote([f["texto_ficha"] for f in app.storage.user["lote_fichas"]]).getvalue(),
                                            filename="lote_fichas.docx",
                                        ),
                                    ).props("unelevated color=primary size=sm").classes("rounded-lg font-semibold")

                                    # 2. Referências ABNT (Word)
                                    ui.button(
                                        "Referências ABNT (Word)",
                                        icon="format_quote",
                                        on_click=lambda: ui.download(
                                            gerar_docx_referencias_lote(app.storage.user["lote_fichas"]).getvalue(),
                                            filename="lote_referencias_abnt.docx",
                                        ),
                                    ).props("unelevated color=secondary size=sm").classes("rounded-lg font-semibold")

                                    # 3. MARC 21 (.mrc)
                                    ui.button(
                                        "MARC 21 (.mrc)",
                                        icon="download",
                                        on_click=lambda: ui.download(
                                            "\n\n".join(
                                                [gerar_marc21_completo(f["dados_marc"]) for f in app.storage.user["lote_fichas"]]
                                            ).encode("utf-8"),
                                            filename="lote_juridico.mrc",
                                        ),
                                    ).props("outline color=primary size=sm").classes("rounded-lg font-semibold")

                                    # 4. MARC 21 (.txt)
                                    ui.button(
                                        "MARC 21 (.txt)",
                                        icon="article",
                                        on_click=lambda: ui.download(
                                            "\n\n".join(
                                                [gerar_marc21_completo(f["dados_marc"]) for f in app.storage.user["lote_fichas"]]
                                            ).encode("utf-8"),
                                            filename="lote_juridico.txt",
                                        ),
                                    ).props("outline color=secondary size=sm").classes("rounded-lg font-semibold")

                                    # 5. Limpar Lote
                                    def limpar_lote():
                                        app.storage.user["lote_fichas"] = []
                                        renderizar_painel_lote.refresh()
                                        ui.notify("Lote limpo com sucesso.", type="info")

                                    ui.button(
                                        "Limpar Lote",
                                        icon="delete_outline",
                                        on_click=limpar_lote,
                                    ).props("flat color=negative size=sm").classes("rounded-lg font-semibold")
                            else:
                                ui.badge("O lote está vazio", color="purple-2").props("text-color=purple-9").classes(
                                    "px-3 py-1.5 text-xs font-semibold"
                                )

                renderizar_painel_lote()

                # --- GRID PRINCIPAL DO FORMULÁRIO (2 COLUNAS NO DESKTOP) ---
                with ui.grid(columns="1fr").classes("w-full lg:grid-cols-2 gap-6 items-start"):

                    # =====================================================
                    # COLUNA ESQUERDA: METADADOS, RESPONSABILIDADE E FÍSICA
                    # =====================================================
                    with ui.column().classes("w-full gap-6"):

                        # CARD 1: Metadados & Responsabilidade
                        with ui.card().classes(
                            "w-full p-6 bg-white rounded-2xl border border-purple-100 shadow-xs bibliokhan-card-accent gap-4"
                        ):
                            with ui.row().classes("items-center gap-2"):
                                ui.icon("person_search", size="sm").classes("text-purple-700")
                                ui.label("1. Metadados & Responsabilidade").classes(
                                    "text-lg font-bold text-purple-950"
                                )

                            classificacao = ui.input(
                                "Número de Classificação (CDD ou CDU)", value="340.1"
                            ).props("outlined dense color=primary").classes("w-full")

                            with ui.column().classes("w-full gap-1"):
                                ui.label("Tipo de Autoria Principal").classes("text-xs font-semibold text-slate-600")
                                tipo_autor = ui.radio(
                                    ["Pessoa Física", "Entidade (Órgão/Instituição)"],
                                    value="Pessoa Física",
                                ).props("inline color=primary")

                            # Contêiner dinâmico para Autores ou Entidade
                            autores_inputs = []
                            entidade_nome_ref = {"widget": None}
                            qtd_autores_ref = {"valor": 1}

                            @ui.refreshable
                            def renderizar_campos_autoria():
                                autores_inputs.clear()
                                entidade_nome_ref["widget"] = None

                                if tipo_autor.value == "Pessoa Física":
                                    qtd_input = ui.number(
                                        "Quantidade de autores principais (0 se houver apenas Organizador)",
                                        value=qtd_autores_ref["valor"],
                                        min=0,
                                        max=10,
                                        step=1,
                                    ).props("outlined dense color=primary").classes("w-full")

                                    def ao_mudar_qtd(e):
                                        novo_val = int(e.value) if e.value is not None else 0
                                        novo_val = max(0, min(10, novo_val))
                                        if novo_val != qtd_autores_ref["valor"]:
                                            qtd_autores_ref["valor"] = novo_val
                                            renderizar_campos_autoria.refresh()

                                    qtd_input.on_value_change(ao_mudar_qtd)

                                    for i in range(qtd_autores_ref["valor"]):
                                        inp = ui.input(f"Autor {i+1} (Nome Sobrenome)").props(
                                            "outlined dense color=primary"
                                        ).classes("w-full")
                                        autores_inputs.append(inp)
                                else:
                                    entidade_nome_ref["widget"] = ui.input(
                                        "Nome da Entidade (Ex: Brasil. Supremo Tribunal Federal)"
                                    ).props("outlined dense color=primary").classes("w-full")

                            tipo_autor.on_value_change(lambda _: renderizar_campos_autoria.refresh())
                            renderizar_campos_autoria()

                            titulo = ui.input("Título Principal").props("outlined dense color=primary").classes("w-full")

                            ui.separator().classes("bg-purple-100 my-1")

                            # Sub-grid: Organizador/Coordenador & Tradutor
                            with ui.grid(columns="1fr").classes("w-full sm:grid-cols-2 gap-4"):
                                # Bloco Organizador
                                with ui.column().classes("w-full gap-2"):
                                    tem_organizador = ui.checkbox("Possui Organizador/Coordenador?").props("color=primary")
                                    with ui.column().classes("w-full gap-2").bind_visibility_from(tem_organizador, "value"):
                                        papel = ui.select(
                                            ["Organizador", "Coordenador", "Compilador"],
                                            value="Organizador",
                                            label="Função",
                                        ).props("outlined dense color=primary").classes("w-full")
                                        organizador_nome = ui.input("Nome do Responsável").props(
                                            "outlined dense color=primary"
                                        ).classes("w-full")

                                # Bloco Tradutor
                                with ui.column().classes("w-full gap-2"):
                                    tem_tradutor = ui.checkbox("A obra possui Tradutor?").props("color=primary")
                                    with ui.column().classes("w-full gap-2").bind_visibility_from(tem_tradutor, "value"):
                                        tradutor_nome = ui.input("Nome do Tradutor (Nome Sobrenome)").props(
                                            "outlined dense color=primary"
                                        ).classes("w-full")

                        # CARD 2: Publicação & Descrição Física
                        with ui.card().classes(
                            "w-full p-6 bg-white rounded-2xl border border-purple-100 shadow-xs gap-4"
                        ):
                            with ui.row().classes("items-center gap-2"):
                                ui.icon("menu_book", size="sm").classes("text-sky-600")
                                ui.label("2. Publicação & Descrição Física").classes(
                                    "text-lg font-bold text-purple-950"
                                )

                            with ui.grid(columns="1fr").classes("w-full sm:grid-cols-2 gap-4"):
                                edicao = ui.input(
                                    "Edição e Volume (Ex: 2. ed., 3. ed. rev. e ampl.)", value="1. ed."
                                ).props("outlined dense color=primary").classes("w-full")
                                editora = ui.input("Editora").props("outlined dense color=primary").classes("w-full")
                                cidade = ui.input("Cidade de Publicação", value="Brasília").props(
                                    "outlined dense color=primary"
                                ).classes("w-full")
                                ano = ui.input("Ano de Publicação", value="2026").props(
                                    "outlined dense color=primary"
                                ).classes("w-full")
                                paginas_input = ui.input("Número de Páginas/Folhas", value="180").props(
                                    "outlined dense color=primary"
                                ).classes("w-full")
                                dimensoes_input = ui.input("Dimensões", value="30 cm").props(
                                    "outlined dense color=primary"
                                ).classes("w-full")

                            tem_colecao = ui.checkbox("Esta obra faz parte de uma Coleção / Série?").props("color=primary")
                            with ui.column().classes("w-full").bind_visibility_from(tem_colecao, "value"):
                                colecao_nome = ui.input(
                                    "Nome da Coleção e Volume (Ex: Biblioteca jurídica, v. 12)"
                                ).props("outlined dense color=primary").classes("w-full")

                    # =====================================================
                    # COLUNA DIREITA: RECEBERÁ A PARTE 7 (ASSUNTOS VCB, PREVIEW E BOTÃO GERAR)
                    # =====================================================
                    with ui.column().classes("w-full gap-6"):
                        ui.label("Aguardando a Parte 7 (Assuntos VCB Senado, Notas e Pré-visualização)...").classes(
                            "text-sm text-slate-400 italic"
                        )
            # =================================================
                        # CARD 3 (COLUNA ESQUERDA): TIPO DE DOCUMENTO / ACADÊMICO
                        # =================================================
                        with ui.card().classes(
                            "w-full p-6 bg-white rounded-2xl border border-purple-100 shadow-xs gap-4"
                        ):
                            with ui.row().classes("items-center gap-2"):
                                ui.icon("school", size="sm").classes("text-purple-700")
                                ui.label("3. Tipo de Documento / Trabalho Acadêmico").classes(
                                    "text-lg font-bold text-purple-950"
                                )

                            grau_academico = ui.select(
                                [
                                    "Livro / Código / Obra Geral",
                                    "Tese (Doutorado)",
                                    "Dissertação (Mestrado)",
                                    "Monografia (Especialização)",
                                    "Monografia (Graduação)",
                                ],
                                value="Livro / Código / Obra Geral",
                                label="Tipo de Obra",
                            ).props("outlined dense color=primary").classes("w-full")

                            # Campos acadêmicos (visíveis apenas quando não for Livro / Obra Geral)
                            with ui.column().classes("w-full gap-3").bind_visibility_from(
                                grau_academico, "value", backward=lambda v: v != "Livro / Código / Obra Geral"
                            ):
                                instituicao = ui.input(
                                    "Instituição / Universidade (Ex: Faculdade de Direito da USP)"
                                ).props("outlined dense color=primary").classes("w-full")
                                area_concentracao = ui.input(
                                    "Área de Concentração / Curso (Ex: Direito Civil)"
                                ).props("outlined dense color=primary").classes("w-full")

                            isbn = ui.input("ISBN (Ex: 978-65-0000-00-0)").props(
                                "outlined dense color=primary"
                            ).classes("w-full")

                            with ui.column().classes("w-full gap-1"):
                                ui.label("Suporte da Obra").classes("text-xs font-semibold text-slate-600")
                                suporte = ui.radio(["Impresso", "Digital"], value="Impresso").props(
                                    "inline color=primary"
                                )

                            with ui.column().classes("w-full").bind_visibility_from(
                                suporte, "value", backward=lambda v: v == "Digital"
                            ):
                                url_acesso = ui.input("URL de Acesso / DOI").props(
                                    "outlined dense color=primary"
                                ).classes("w-full")

                    # =====================================================
                    # COLUNA DIREITA: INDEXAÇÃO POR ASSUNTO (VCB SENADO + MANUAL)
                    # =====================================================
                    with ui.column().classes("w-full gap-6"):

                        # CARD 4: Indexação por Assunto
                        with ui.card().classes(
                            "w-full p-6 bg-white rounded-2xl border border-purple-100 shadow-xs bibliokhan-card-accent gap-4"
                        ):
                            with ui.row().classes("items-center gap-2"):
                                ui.icon("sell", size="sm").classes("text-purple-700")
                                ui.label("4. Indexação por Assunto").classes("text-lg font-bold text-purple-950")

                            # --- SUBSEÇÃO A: BUSCA NO VCB DO SENADO FEDERAL ---
                            with ui.column().classes(
                                "w-full p-4 bg-[#F8F7FF] rounded-xl border border-purple-200 gap-3"
                            ):
                                with ui.row().classes("items-center gap-2"):
                                    ui.icon("account_balance", size="xs").classes("text-sky-600")
                                    ui.label("Buscar no VCB do Senado Federal").classes(
                                        "text-sm font-bold text-purple-950"
                                    )

                                with ui.row().classes("w-full items-center gap-2 no-wrap"):
                                    termo_busca = ui.input(
                                        "Digite um termo para pesquisar..."
                                    ).props("outlined dense color=primary bg-color=white").classes("w-full")
                                    btn_pesquisar_vcb = ui.button(
                                        icon="search",
                                        on_click=lambda: pesquisar_vcb_async(),
                                    ).props("unelevated color=secondary").classes("rounded-lg px-3 py-2")

                                spinner_vcb = ui.spinner("dots", size="md", color="primary")
                                spinner_vcb.set_visibility(False)

                                container_resultado_vcb = ui.column().classes("w-full gap-2")

                                async def pesquisar_vcb_async():
                                    termo = (termo_busca.value or "").strip()
                                    container_resultado_vcb.clear()
                                    if not termo:
                                        ui.notify("Digite um termo para pesquisar no Senado.", type="warning")
                                        return

                                    spinner_vcb.set_visibility(True)
                                    btn_pesquisar_vcb.disable()
                                    try:
                                        resultados_vcb = await run.io_bound(buscar_vcb_senado, termo)
                                    finally:
                                        spinner_vcb.set_visibility(False)
                                        btn_pesquisar_vcb.enable()

                                    with container_resultado_vcb:
                                        if resultados_vcb:
                                            ui.label(
                                                f"{len(resultados_vcb)} conceitos localizados no Senado!"
                                            ).classes("text-xs font-semibold text-emerald-700")

                                            lista_opcoes = sorted([item["termo"] for item in resultados_vcb])
                                            termo_selecionado = ui.select(
                                                lista_opcoes,
                                                value=lista_opcoes[0],
                                                label="Selecione o conceito oficial",
                                            ).props("outlined dense color=primary bg-color=white").classes("w-full")

                                            def vincular_vcb():
                                                escolha = termo_selecionado.value
                                                assuntos = app.storage.user.setdefault("assuntos_selecionados", [])
                                                if escolha and escolha not in assuntos:
                                                    assuntos.append(escolha)
                                                    renderizar_assuntos_vinculados.refresh()
                                                    ui.notify(f"Assunto '{escolha}' vinculado!", type="positive")
                                                else:
                                                    ui.notify("Este assunto já está vinculado à ficha.", type="info")

                                            ui.button(
                                                "Vincular Assunto do Senado",
                                                icon="add_circle",
                                                on_click=vincular_vcb,
                                            ).props("unelevated color=primary size=sm").classes(
                                                "w-full rounded-lg font-semibold"
                                            )
                                        else:
                                            ui.label(
                                                "Nenhum termo correspondente retornado pela API do Senado."
                                            ).classes("text-xs font-medium text-amber-700")


                                termo_busca.on("keydown.enter", pesquisar_vcb_async)
                                btn_pesquisar_vcb.on_click(pesquisar_vcb_async)

                            # --- SUBSEÇÃO B: ADICIONAR ASSUNTO MANUALMENTE ---
                            with ui.column().classes("w-full gap-2"):
                                with ui.row().classes("items-center gap-2"):
                                    ui.icon("edit_note", size="xs").classes("text-purple-700")
                                    ui.label("Adicionar Assunto Manualmente").classes(
                                        "text-sm font-bold text-slate-700"
                                    )

                                with ui.row().classes("w-full items-center gap-2 no-wrap"):
                                    assunto_manual = ui.input("Digite um assunto customizado").props(
                                        "outlined dense color=primary"
                                    ).classes("w-full")

                                    def vincular_manual():
                                        termo_limpo = (assunto_manual.value or "").strip()
                                        if not termo_limpo:
                                            ui.notify("Digite um assunto antes de vincular.", type="warning")
                                            return
                                        if termo_limpo not in app.storage.user["assuntos_selecionados"]:
                                            app.storage.user["assuntos_selecionados"].append(termo_limpo)
                                            assunto_manual.value = ""
                                            renderizar_assuntos_vinculados.refresh()
                                            ui.notify(f"Assunto '{termo_limpo}' adicionado!", type="positive")
                                        else:
                                            ui.notify("Este assunto já foi adicionado.", type="info")

                                    ui.button(
                                        "Vincular",
                                        icon="add",
                                        on_click=vincular_manual,
                                    ).props("outline color=primary").classes("rounded-lg font-semibold px-4")

                                assunto_manual.on("keydown.enter", vincular_manual)

                            ui.separator().classes("bg-purple-100 my-1")

                            # --- SUBSEÇÃO C: LISTA REATIVA DE ASSUNTOS VINCULADOS ---
                            @ui.refreshable
                            def renderizar_assuntos_vinculados():
                                assuntos = app.storage.user.get("assuntos_selecionados", [])
                                if assuntos:
                                    with ui.row().classes("w-full items-center justify-between"):
                                        ui.label("Assuntos Vinculados à Ficha:").classes(
                                            "text-xs font-bold uppercase tracking-wider text-purple-900"
                                        )
                                        ui.badge(f"{len(assuntos)}", color="purple-6").classes("text-xs font-bold")

                                    with ui.column().classes("w-full gap-1.5 mt-1"):
                                        for idx, ass in enumerate(assuntos):
                                            with ui.row().classes(
                                                "w-full items-center justify-between bg-purple-50/70 border border-purple-200 px-3 py-1.5 rounded-lg"
                                            ):
                                                ui.label(f"{idx+1}. {ass}").classes(
                                                    "text-sm font-medium text-slate-800"
                                                )

                                                def remover_unico(item_remover=ass):
                                                    if item_remover in app.storage.user["assuntos_selecionados"]:
                                                        app.storage.user["assuntos_selecionados"].remove(item_remover)
                                                        renderizar_assuntos_vinculados.refresh()

                                                ui.button(
                                                    icon="close",
                                                    on_click=remover_unico,
                                                ).props("flat dense round size=xs color=negative").tooltip(
                                                    "Remover apenas este assunto"
                                                )

                                    def limpar_todos_assuntos():
                                        app.storage.user["assuntos_selecionados"] = []
                                        renderizar_assuntos_vinculados.refresh()
                                        ui.notify("Lista de assuntos limpa.", type="info")

                                    ui.button(
                                        "Limpar Todos os Assuntos",
                                        icon="delete_sweep",
                                        on_click=limpar_todos_assuntos,
                                    ).props("flat dense color=negative size=sm").classes("mt-2 self-end")
                                else:
                                    ui.label("Nenhum assunto vinculado à ficha ainda.").classes(
                                        "text-xs text-slate-400 italic"
                                    )

                            renderizar_assuntos_vinculados()

            # =================================================
                        # CARD 5 (COLUNA DIREITA): FECHAMENTO E VISUALIZAÇÃO
                        # =================================================
                        with ui.card().classes(
                            "w-full p-6 bg-white rounded-2xl border border-purple-100 shadow-xs bibliokhan-card-accent gap-4"
                        ):
                            with ui.row().classes("w-full items-center justify-between"):
                                with ui.row().classes("items-center gap-2"):
                                    ui.icon("visibility", size="sm").classes("text-sky-600")
                                    ui.label("5. Fechamento e Visualização da Ficha").classes(
                                        "text-lg font-bold text-purple-950"
                                    )
                                ui.button(
                                    "Atualizar Prévia",
                                    icon="refresh",
                                    on_click=lambda: atualizar_previa_ficha(),
                                ).props("flat dense size=sm color=secondary").classes("font-semibold")

                            def obter_dados_formulario():
                                autores_lista = [inp.value or "" for inp in autores_inputs]
                                entidade_nome = (
                                    entidade_nome_ref["widget"].value
                                    if entidade_nome_ref["widget"] is not None
                                    else ""
                                )
                                papel_val = papel.value if tem_organizador else ""
                                if papel_val == "Organizador":
                                    tipo_org, abreviatura_org = "organizado", "org."
                                elif papel_val == "Coordenador":
                                    tipo_org, abreviatura_org = "coordenado", "coord."
                                elif papel_val == "Compilador":
                                    tipo_org, abreviatura_org = "compilado", "comp."
                                else:
                                    tipo_org, abreviatura_org = "", ""

                                return {
                                    "classificacao": classificacao.value or "",
                                    "tipo_autor": tipo_autor.value,
                                    "autores_lista": autores_lista,
                                    "entidade_nome": entidade_nome,
                                    "titulo": titulo.value or "",
                                    "tem_organizador": tem_organizador.value,
                                    "organizador_nome": organizador_nome.value or "",
                                    "tipo_org": tipo_org,
                                    "abreviatura_org": abreviatura_org,
                                    "tem_tradutor": tem_tradutor.value,
                                    "tradutor_nome": tradutor_nome.value or "",
                                    "edicao": edicao.value or "",
                                    "editora": editora.value or "",
                                    "cidade": cidade.value or "",
                                    "ano": ano.value or "",
                                    "paginas_input": paginas_input.value or "",
                                    "dimensoes_input": dimensoes_input.value or "",
                                    "tem_colecao": tem_colecao.value,
                                    "colecao_nome": colecao_nome.value or "",
                                    "grau_academico": grau_academico.value,
                                    "instituicao": instituicao.value or "",
                                    "area_concentracao": area_concentracao.value or "",
                                    "isbn": isbn.value or "",
                                    "suporte": suporte.value,
                                    "url_acesso": (url_acesso.value or "") if suporte.value == "Digital" else "",
                                    "assuntos": list(app.storage.user.get("assuntos_selecionados", [])),
                                }

                            def montar_texto_ficha(d: dict):
                                entrada_principal, responsabilidade, entrada_por_titulo = formatar_entrada_e_corpo(
                                    tipo_autor=d["tipo_autor"],
                                    autores_lista=d["autores_lista"],
                                    entidade=d["entidade_nome"],
                                    titulo=d["titulo"],
                                    tem_organizador=d["tem_organizador"],
                                    organizador_nome=d["organizador_nome"],
                                    tipo_org=d["tipo_org"],
                                    tem_tradutor=d["tem_tradutor"],
                                    tradutor_nome=d["tradutor_nome"],
                                )

                                cutter = calcular_cutter(
                                    d["tipo_autor"],
                                    d["autores_lista"],
                                    entidade=d["entidade_nome"],
                                    titulo=d["titulo"],
                                    tem_organizador=d["tem_organizador"],
                                    organizador_nome=d["organizador_nome"],
                                )

                                dgm = " [recurso eletrônico]" if d["suporte"] == "Digital" else ""
                                desc_fisica = (
                                    f"1 recurso online ({d['paginas_input']} p.) "
                                    if d["suporte"] == "Digital"
                                    else f"{d['paginas_input']} p"
                                )
                                if d["suporte"] != "Digital" and d["dimensoes_input"].strip():
                                    desc_fisica = f"{desc_fisica} ; {d['dimensoes_input'].strip()}"

                                bloco_colecao = ""
                                if d["tem_colecao"] and d["colecao_nome"].strip():
                                    text_colecao = d["colecao_nome"].strip()
                                    text_colecao = text_colecao[0].upper() + text_colecao[1:]
                                    bloco_colecao = f" ({text_colecao})"

                                nota_trabalho_str = ""
                                if d["grau_academico"] != "Livro / Código / Obra Geral":
                                    inst_str = (
                                        f" – {d['instituicao'].strip()}" if d["instituicao"].strip() else ""
                                    )
                                    area_str = (
                                        f" em {d['area_concentracao'].strip()}"
                                        if d["area_concentracao"].strip()
                                        else ""
                                    )
                                    nota_trabalho_str = (
                                        f"\n            {d['grau_academico']}{area_str}{inst_str}, {d['ano'].strip()}."
                                    )

                                nota_acesso = (
                                    f"\n            Modo de acesso: {d['url_acesso']}"
                                    if d["suporte"] == "Digital" and d["url_acesso"]
                                    else ""
                                )
                                isbn_bloco = f"\n            ISBN {d['isbn']}" if d["isbn"].strip() else ""
                                nota_traducao = (
                                    "\n            Traduzido de obra original."
                                    if d["tem_tradutor"] and d["tradutor_nome"].strip()
                                    else ""
                                )
                                ed_bloco = f"{d['edicao'].strip()} – " if d["edicao"].strip() else ""
                                pub_bloco = f"{d['cidade'].strip()} : {d['editora'].strip()}, {d['ano'].strip()}."

                                string_assuntos = " ".join(
                                    [f"{i+1}. {ass}" for i, ass in enumerate(d["assuntos"])]
                                )
                                rastreabilidade = ""
                                romanos = ["I", "II", "III", "IV", "V"]
                                r_idx = 0

                                if not entrada_por_titulo:
                                    rastreabilidade += f" {romanos[r_idx]}. Título."
                                    r_idx += 1

                                if d["tem_organizador"] and d["organizador_nome"].strip():
                                    partes_org = d["organizador_nome"].strip().split()
                                    nome_invertido_org = (
                                        f"{partes_org[-1].upper()}, {' '.join(partes_org[:-1])}"
                                        if len(partes_org) > 1
                                        else d["organizador_nome"].strip().upper()
                                    )
                                    rastreabilidade += (
                                        f" {romanos[r_idx]}. {nome_invertido_org}, {d['abreviatura_org']}."
                                    )
                                    r_idx += 1

                                if d["tem_tradutor"] and d["tradutor_nome"].strip():
                                    partes_trad = d["tradutor_nome"].strip().split()
                                    nome_invertido_trad = (
                                        f"{partes_trad[-1].upper()}, {' '.join(partes_trad[:-1])}"
                                        if len(partes_trad) > 1
                                        else d["tradutor_nome"].strip().upper()
                                    )
                                    rastreabilidade += f" {romanos[r_idx]}. {nome_invertido_trad}, trad."
                                    r_idx += 1

                                if entrada_por_titulo:
                                    txt = (
                                        f"{d['classificacao']}\n"
                                        f"{cutter}   {d['titulo'].strip()}{dgm} / {responsabilidade}. – {ed_bloco}{pub_bloco}\n"
                                        f"            {desc_fisica}.{bloco_colecao}{nota_trabalho_str}{nota_traducao}{nota_acesso}{isbn_bloco}\n"
                                        f"            \n"
                                        f"            {string_assuntos}{rastreabilidade}"
                                    )
                                else:
                                    txt = (
                                        f"{d['classificacao']}\n"
                                        f"{cutter}   {entrada_principal}\n"
                                        f"            {d['titulo'].strip()}{dgm} / {responsabilidade}. – {ed_bloco}{pub_bloco}\n"
                                        f"            {desc_fisica}.{bloco_colecao}{nota_trabalho_str}{nota_traducao}{nota_acesso}{isbn_bloco}\n"
                                        f"            \n"
                                        f"            {string_assuntos}{rastreabilidade}"
                                    )

                                return txt, entrada_principal

                            # Área de visualização normativa (Courier New)
                            preview_ficha = ui.textarea(
                                label="Visualização Normativa (Fonte Monoespaçada)",
                                value="",
                            ).props("outlined rows=10 color=primary").classes(
                                "w-full ficha-monospace bg-[#F8F7FF]"
                            )

                            def atualizar_previa_ficha():
                                dados_atuais = obter_dados_formulario()
                                texto_gerado, _ = montar_texto_ficha(dados_atuais)
                                preview_ficha.value = texto_gerado

                            # Atualiza a prévia sempre que os principais campos forem alterados
                            for campo_obs in [
                                classificacao, titulo, edicao, editora, cidade, ano,
                                paginas_input, dimensoes_input, isbn, url_acesso,
                                instituicao, area_concentracao, organizador_nome,
                                tradutor_nome, colecao_nome
                            ]:
                                campo_obs.on("blur", lambda _: atualizar_previa_ficha())

                            for seletor_obs in [tipo_autor, grau_academico, suporte, tem_organizador, tem_tradutor, tem_colecao]:
                                seletor_obs.on_value_change(lambda _: atualizar_previa_ficha())

                            atualizar_previa_ficha()

                            spinner_salvar = ui.spinner("dots", size="md", color="primary")
                            spinner_salvar.set_visibility(False)

                            def limpar_formulario_para_proxima():
                                titulo.value = ""
                                for inp in autores_inputs:
                                    inp.value = ""
                                if entidade_nome_ref["widget"] is not None:
                                    entidade_nome_ref["widget"].value = ""
                                organizador_nome.value = ""
                                tradutor_nome.value = ""
                                isbn.value = ""
                                url_acesso.value = ""
                                colecao_nome.value = ""
                                app.storage.user["assuntos_selecionados"] = []
                                renderizar_assuntos_vinculados.refresh()
                                atualizar_previa_ficha()

                            async def concluir_ficha_async():
                                client = ui.context.client

                                if app.storage.user.get("creditos_ativos", 0) <= 0:
                                    with client:
                                        ui.notify("Você não possui créditos suficientes.", type="warning")
                                    return

                                try:
                                    d = obter_dados_formulario()

                                    if (
                                        d["tipo_autor"] == "Pessoa Física"
                                        and not any(a.strip() for a in d["autores_lista"])
                                        and not d["tem_organizador"]
                                    ):
                                        with client:
                                            ui.notify(
                                                "Informe ao menos um autor principal ou marque a opção de Organizador.",
                                                type="negative",
                                            )
                                        return

                                    if not d["titulo"].strip():
                                        with client:
                                            ui.notify("O Título Principal é obrigatório.", type="negative")
                                        return

                                    txt_ficha, entrada_principal = montar_texto_ficha(d)

                                    with client:
                                        preview_ficha.value = txt_ficha
                                        btn_concluir_ficha.disable()
                                        spinner_salvar.set_visibility(True)

                                    uid = app.storage.user.get("user_uid")
                                    email_usuario = app.storage.user.get("usuario_atual", "")

                                    if not uid:
                                        with client:
                                            ui.notify(
                                                "Erro: UID do usuário não foi localizado no sistema.",
                                                type="negative",
                                            )
                                        return

                                    titulo_livro = d["titulo"].strip() or "Não Informado"
                                    lista_assuntos = d["assuntos"]

                                    novo_saldo = await run.io_bound(descontar_credito_usuario, uid)

                                    if novo_saldo is None:
                                        with client:
                                            ui.notify(
                                                "Não foi possível descontar o crédito. Verifique seu saldo ou tente novamente.",
                                                type="negative",
                                            )
                                        return

                                    await run.io_bound(
                                        salvar_historico_firestore,
                                        uid,
                                        email_usuario,
                                        titulo_livro,
                                        lista_assuntos,
                                    )

                                    ficha_completa = {
                                        "texto_ficha": txt_ficha,
                                        "citacao_abnt": gerar_citacao_abnt_nbr6023(
                                            d["tipo_autor"],
                                            d["autores_lista"],
                                            d["entidade_nome"],
                                            d["titulo"],
                                            d["tem_organizador"],
                                            d["organizador_nome"],
                                            d["abreviatura_org"],
                                            d["edicao"],
                                            d["editora"],
                                            d["cidade"],
                                            d["ano"],
                                            d["paginas_input"],
                                            d["grau_academico"],
                                            d["instituicao"],
                                            d["area_concentracao"],
                                            d["url_acesso"],
                                        ),
                                        "dados_marc": {
                                            "entrada": entrada_principal,
                                            "titulo": d["titulo"],
                                            "local_editora": f"{d['cidade'].strip()} : {d['editora'].strip()}",
                                            "tipo": d["grau_academico"],
                                            "instituicao": d["instituicao"].strip(),
                                            "area": d["area_concentracao"].strip(),
                                            "assuntos": lista_assuntos,
                                            "ano": d["ano"].strip(),
                                            "paginas": d["paginas_input"],
                                            "dimensoes": d["dimensoes_input"],
                                        },
                                    }

                                    with client:
                                        lote = app.storage.user.setdefault("lote_fichas", [])
                                        lote.append(ficha_completa)
                                        app.storage.user["creditos_ativos"] = novo_saldo
                                        app.storage.user["form_id"] = app.storage.user.get("form_id", 0) + 1

                                        label_saldo.set_text(str(novo_saldo))
                                        renderizar_painel_lote.refresh()
                                        limpar_formulario_para_proxima()

                                        if novo_saldo <= 0:
                                            btn_concluir_ficha.disable()

                                        ui.notify(
                                            f"Ficha guardada com sucesso! Créditos restantes: {novo_saldo}",
                                            type="positive",
                                        )

                                except Exception as e:
                                    err_msg = traceback.format_exc()
                                    sys.stderr.write(f"\n--- TRACEBACK CONCLUIR FICHA ---\n{err_msg}\n")
                                    sys.stderr.flush()
                                    print(err_msg, flush=True)
                                    with client:
                                        ui.notify(f"Erro ao processar requisição: {e}", type="negative")
                                finally:
                                    with client:
                                        spinner_salvar.set_visibility(False)
                                        if app.storage.user.get("creditos_ativos", 0) > 0:
                                            btn_concluir_ficha.enable()


                            btn_concluir_ficha = (
                                ui.button(
                                    "CONCLUIR FICHA E ENVIAR AO LOTE",
                                    icon="save",
                                    on_click=concluir_ficha_async,
                                )
                                .props("unelevated color=primary")
                                .classes("w-full py-3 text-sm font-bold rounded-xl shadow-md")
                            )

                            if app.storage.user.get("creditos_ativos", 0) <= 0:
                                btn_concluir_ficha.disable()

from firebase_admin import firestore


@ui.page("/admin")
def pagina_admin():
    from datetime import date, datetime, timedelta

    email_sessao = (
        app.storage.user.get("email")
        or app.storage.user.get("usuario_atual")
        or ""
    ).lower().strip()
    email_admin_autorizado = "sabslobeu@gmail.com"

    if not app.storage.user.get("logado", False) or email_sessao != email_admin_autorizado:
        ui.notify("Acesso negado. Esta página é restrita à administração.", type="negative")
        ui.navigate.to("/login")
        return

    with ui.column().classes(
        "w-full max-w-4xl mx-auto p-8 my-10 bg-white shadow-xl rounded-2xl border border-purple-100"
    ):
        with ui.row().classes("items-center gap-3 mb-6"):
            ui.icon("admin_panel_settings", size="md").classes("text-purple-700")
            ui.label("Painel de Gestão de Créditos - BiblioKhan").classes(
                "text-2xl font-bold text-slate-800"
            )

        ui.separator().classes("mb-6")

        # =====================================================================
        # SEÇÃO 1: GERENCIAR SALDO DE USUÁRIO INDIVIDUAL
        # =====================================================================
        ui.label("Gerenciar Saldo de Usuário").classes(
            "text-lg font-semibold text-slate-700 mb-2"
        )
        ui.label(
            "Digite o e-mail cadastrado do cliente para consultar o saldo atual e adicionar créditos."
        ).classes("text-sm text-slate-500 mb-4")

        with ui.column().classes("w-full gap-4"):
            input_email_busca = (
                ui.input("E-mail do Cliente")
                .props("outlined dense color=primary")
                .classes("w-full max-w-md")
            )

            saldo_usuario_label = ui.label("").classes(
                "text-sm font-semibold text-purple-800 bg-purple-50 px-3 py-2 rounded-lg max-w-md hidden"
            )

            input_creditos_add = (
                ui.number("Créditos a Adicionar", value=4, min=1, step=1)
                .props("outlined dense color=primary")
                .classes("w-full max-w-md")
            )

            status_label = ui.label("").classes("text-sm font-medium")

            def _buscar_usuario_por_email(db, email_alvo: str):
                usuarios_ref = (
                    db.collection("usuarios")
                    .where("email", "==", email_alvo)
                    .limit(1)
                    .stream()
                )
                for doc in usuarios_ref:
                    return doc.id, (doc.to_dict() or {})
                return None, None

            def consultar_saldo_usuario(notificar_se_nao_achar: bool = True):
                email_alvo = (input_email_busca.value or "").lower().strip()
                if not email_alvo:
                    saldo_usuario_label.classes(add="hidden")
                    if notificar_se_nao_achar:
                        ui.notify("Digite o e-mail do cliente para consultar.", type="warning")
                    return None, None

                try:
                    db = firestore.client()
                    usuario_id, dados_usuario = _buscar_usuario_por_email(db, email_alvo)

                    if not usuario_id:
                        saldo_usuario_label.text = f"Usuário '{email_alvo}' não encontrado."
                        saldo_usuario_label.classes(remove="hidden")
                        if notificar_se_nao_achar:
                            ui.notify("Usuário não encontrado no Firestore.", type="negative")
                        return None, None

                    saldo_ind = int(dados_usuario.get("creditos", 0))
                    inst_id = dados_usuario.get("instituicao_id")
                    inst_nome = dados_usuario.get("instituicao") or inst_id

                    texto_saldo = f"Saldo individual de {email_alvo}: {saldo_ind} crédito(s)"

                    if inst_id:
                        inst_snap = db.collection("instituicoes").document(inst_id).get()
                        if inst_snap.exists:
                            dados_inst = inst_snap.to_dict() or {}
                            saldo_inst = int(dados_inst.get("creditos_ativos", 0))
                            nome_inst_exib = dados_inst.get("nome", inst_nome)
                            texto_saldo += (
                                f"  |  Equipe ({nome_inst_exib}): {saldo_inst} crédito(s)"
                            )

                    saldo_usuario_label.text = texto_saldo
                    saldo_usuario_label.classes(remove="hidden")
                    return usuario_id, dados_usuario

                except Exception as e:
                    ui.notify(f"Erro ao consultar saldo: {e}", type="negative")
                    return None, None

            input_email_busca.on("keydown.enter", lambda: consultar_saldo_usuario(True))

            def executar_recarrega():
                email_alvo = (input_email_busca.value or "").lower().strip()
                quantidade = int(input_creditos_add.value or 0)

                if not email_alvo:
                    ui.notify("Por favor, digite o e-mail do cliente.", type="warning")
                    return

                if quantidade <= 0:
                    ui.notify("Informe uma quantidade de créditos maior que zero.", type="warning")
                    return

                try:
                    db = firestore.client()
                    usuario_id, dados_usuario = _buscar_usuario_por_email(db, email_alvo)

                    if not usuario_id:
                        ui.notify("Usuário não encontrado no Firestore.", type="negative")
                        status_label.text = f"Erro: O e-mail '{email_alvo}' não foi localizado."
                        status_label.classes("text-red-500")
                        return

                    creditos_atuais = int(dados_usuario.get("creditos", 0))
                    novo_saldo = creditos_atuais + quantidade

                    db.collection("usuarios").document(usuario_id).update({
                        "creditos": novo_saldo
                    })

                    ui.notify(
                        f"Sucesso! {quantidade} créditos adicionados para {email_alvo}.",
                        type="positive",
                    )
                    status_label.text = (
                        f"Sucesso! Saldo anterior: {creditos_atuais} | Novo saldo: {novo_saldo}"
                    )
                    status_label.classes("text-green-600")

                    saldo_usuario_label.text = (
                        f"Saldo individual atual de {email_alvo}: {novo_saldo} crédito(s)"
                    )
                    saldo_usuario_label.classes(remove="hidden")

                    input_email_busca.value = ""

                except Exception as e:
                    ui.notify(f"Erro ao processar recarga: {e}", type="negative")
                    status_label.text = f"Erro técnico: {e}"
                    status_label.classes("text-red-500")

            with ui.row().classes("w-full max-w-md gap-2"):
                ui.button(
                    "Ver Saldo",
                    icon="search",
                    on_click=lambda: consultar_saldo_usuario(True),
                ).props("outline color=primary").classes("py-2.5 rounded-xl")

                ui.button(
                    "Adicionar Créditos",
                    icon="add_card",
                    on_click=executar_recarrega,
                ).props("unelevated color=primary").classes(
                    "flex-1 py-2.5 font-semibold rounded-xl shadow-md"
                )

        ui.separator().classes("my-6")

        # =====================================================================
        # SEÇÃO 2: GERENCIAR INSTITUIÇÕES E EQUIPES (CRÉDITOS COMPARTILHADOS)
        # =====================================================================
        ui.label("Gerenciar Instituições / Equipes").classes(
            "text-lg font-semibold text-slate-700 mb-2"
        )
        ui.label(
            "Consulte o saldo e a validade da equipe pelo código, cadastre uma nova instituição ou adicione créditos."
        ).classes("text-sm text-slate-500 mb-4")

        with ui.column().classes("w-full gap-4"):
            input_inst_nome = (
                ui.input("Nome da Instituição", placeholder="Ex.: Biblioteca Central UFMG")
                .props("outlined dense color=primary")
                .classes("w-full max-w-md")
            )
            input_inst_codigo = (
                ui.input("Código de Acesso da Equipe", placeholder="Ex.: UFMG-2026")
                .props("outlined dense color=primary")
                .classes("w-full max-w-md")
            )

            saldo_instituicao_label = ui.label("").classes(
                "text-sm font-semibold text-indigo-800 bg-indigo-50 px-3 py-2 rounded-lg max-w-md hidden"
            )

            input_inst_creditos = (
                ui.number("Créditos do Pacote / a Adicionar", value=2000, min=0, step=1)
                .props("outlined dense color=primary")
                .classes("w-full max-w-md")
            )

            validade_padrao = (date.today() + timedelta(days=365)).strftime("%Y-%m-%d")
            input_inst_expiracao = (
                ui.input("Validade da Licença", value=validade_padrao)
                .props("type=date outlined dense color=primary")
                .classes("w-full max-w-md")
            )

            check_inst_ativa = ui.checkbox("Licença Institucional Ativa", value=True)

            status_inst_label = ui.label("").classes("text-sm font-medium")

            def _normalizar_data_licenca(valor) -> str:
                if not valor:
                    return ""
                if hasattr(valor, "strftime"):
                    return valor.strftime("%Y-%m-%d")
                return str(valor).strip()[:10]

            def _formatar_status_licenca(ativa_flag: bool, validade_valor) -> str:
                if not ativa_flag:
                    return "Inativa"
                data_str = _normalizar_data_licenca(validade_valor)
                if data_str:
                    try:
                        dt_exp = datetime.strptime(data_str, "%Y-%m-%d").date()
                        if dt_exp < date.today():
                            return f"Expirada em {dt_exp.strftime('%d/%m/%Y')}"
                        return f"Ativa (válida até {dt_exp.strftime('%d/%m/%Y')})"
                    except ValueError:
                        return f"Ativa ({data_str})"
                return "Ativa (sem data limite)"

            def _buscar_instituicao_por_codigo(db, codigo_alvo: str):
                existentes = (
                    db.collection("instituicoes")
                    .where("codigo_acesso", "==", codigo_alvo)
                    .limit(1)
                    .stream()
                )
                for doc in existentes:
                    return doc.id, (doc.to_dict() or {})
                return None, None

            def consultar_saldo_instituicao(notificar_se_nao_achar: bool = True):
                codigo_alvo = (input_inst_codigo.value or "").strip().upper()
                if not codigo_alvo:
                    saldo_instituicao_label.classes(add="hidden")
                    if notificar_se_nao_achar:
                        ui.notify("Digite o código de acesso da instituição.", type="warning")
                    return None, None

                try:
                    db = firestore.client()
                    inst_id, dados_inst = _buscar_instituicao_por_codigo(db, codigo_alvo)

                    if not inst_id:
                        saldo_instituicao_label.text = (
                            f"Nenhuma instituição encontrada com o código '{codigo_alvo}'."
                        )
                        saldo_instituicao_label.classes(remove="hidden")
                        if notificar_se_nao_achar:
                            ui.notify("Código de instituição não encontrado.", type="negative")
                        return None, None

                    nome_inst = dados_inst.get("nome", codigo_alvo)
                    saldo_inst = int(dados_inst.get("creditos_ativos", 0))
                    ativa_flag = bool(dados_inst.get("ativa", True))
                    validade_str = _normalizar_data_licenca(dados_inst.get("validade_licenca"))

                    if not (input_inst_nome.value or "").strip():
                        input_inst_nome.value = nome_inst
                    if validade_str:
                        input_inst_expiracao.value = validade_str
                    check_inst_ativa.value = ativa_flag

                    status_texto = _formatar_status_licenca(ativa_flag, validade_str)
                    saldo_instituicao_label.text = (
                        f"{nome_inst} ({codigo_alvo}): {saldo_inst} crédito(s) | {status_texto}"
                    )
                    saldo_instituicao_label.classes(remove="hidden")
                    return inst_id, dados_inst

                except Exception as e:
                    ui.notify(f"Erro ao consultar instituição: {e}", type="negative")
                    return None, None

            input_inst_codigo.on("keydown.enter", lambda: consultar_saldo_instituicao(True))

            def salvar_ou_recarregar_instituicao():
                nome_inst = (input_inst_nome.value or "").strip()
                codigo_inst = (input_inst_codigo.value or "").strip().upper()
                qtd_creditos = int(input_inst_creditos.value or 0)
                validade_str = (input_inst_expiracao.value or "").strip()
                ativa = bool(check_inst_ativa.value)

                if not codigo_inst:
                    ui.notify("Informe o código de acesso da instituição.", type="warning")
                    return

                if qtd_creditos < 0:
                    ui.notify("A quantidade de créditos não pode ser negativa.", type="warning")
                    return

                try:
                    db = firestore.client()
                    inst_id, dados = _buscar_instituicao_por_codigo(db, codigo_inst)

                    if inst_id:
                        saldo_antigo = int(dados.get("creditos_ativos", 0))
                        novo_saldo = saldo_antigo + qtd_creditos
                        nome_final = nome_inst or dados.get("nome", codigo_inst)
                        validade_final = validade_str or _normalizar_data_licenca(
                            dados.get("validade_licenca")
                        )
                        status_texto = _formatar_status_licenca(ativa, validade_final)

                        db.collection("instituicoes").document(inst_id).update({
                            "nome": nome_final,
                            "creditos_ativos": novo_saldo,
                            "validade_licenca": validade_final,
                            "ativa": ativa,
                        })

                        ui.notify(
                            f"Instituição '{nome_final}' atualizada! Novo saldo: {novo_saldo}.",
                            type="positive",
                        )
                        status_inst_label.text = (
                            f"Atualização concluída ({codigo_inst}): "
                            f"{saldo_antigo} → {novo_saldo} créditos | {status_texto}."
                        )
                        status_inst_label.classes("text-green-600")

                        saldo_instituicao_label.text = (
                            f"{nome_final} ({codigo_inst}): {novo_saldo} crédito(s) | {status_texto}"
                        )
                        saldo_instituicao_label.classes(remove="hidden")
                    else:
                        if not nome_inst:
                            ui.notify(
                                "Para cadastrar uma nova instituição, preencha também o Nome.",
                                type="warning",
                            )
                            return

                        db.collection("instituicoes").add({
                            "nome": nome_inst,
                            "codigo_acesso": codigo_inst,
                            "creditos_ativos": qtd_creditos,
                            "validade_licenca": validade_str,
                            "ativa": ativa,
                        })

                        status_texto = _formatar_status_licenca(ativa, validade_str)
                        ui.notify(
                            f"Instituição '{nome_inst}' criada com {qtd_creditos} créditos!",
                            type="positive",
                        )
                        status_inst_label.text = (
                            f"Nova instituição cadastrada: {nome_inst} | Código: {codigo_inst} | "
                            f"Saldo: {qtd_creditos} | {status_texto}"
                        )
                        status_inst_label.classes("text-green-600")

                        saldo_instituicao_label.text = (
                            f"{nome_inst} ({codigo_inst}): {qtd_creditos} crédito(s) | {status_texto}"
                        )
                        saldo_instituicao_label.classes(remove="hidden")

                    input_inst_nome.value = ""
                    input_inst_codigo.value = ""

                except Exception as e:
                    ui.notify(f"Erro ao salvar instituição: {e}", type="negative")
                    status_inst_label.text = f"Erro técnico: {e}"
                    status_inst_label.classes("text-red-500")

            with ui.row().classes("w-full max-w-md gap-2"):
                ui.button(
                    "Ver Saldo",
                    icon="search",
                    on_click=lambda: consultar_saldo_instituicao(True),
                ).props("outline color=secondary").classes("py-2.5 rounded-xl")

                ui.button(
                    "Salvar / Adicionar Créditos",
                    icon="domain_add",
                    on_click=salvar_ou_recarregar_instituicao,
                ).props("unelevated color=secondary").classes(
                    "flex-1 py-2.5 font-semibold rounded-xl shadow-md"
                )

        ui.separator().classes("my-6")
        ui.button(
            "Voltar ao Sistema",
            icon="arrow_back",
            on_click=lambda: ui.navigate.to("/"),
        ).props("flat color=secondary")

# =========================================================================
# 7. INICIALIZAÇÃO DO SERVIDOR (COMPATÍVEL COM PC LOCAL E RAILWAY)
# =========================================================================

if __name__ in {"__main__", "__mp_main__"}:
    ui.run(
        host="0.0.0.0",
        port=int(os.environ.get("PORT", 8080)),
        title="Gerador de Fichas Catalográficas - VCB Senado",
        favicon="logo_bibliokhan.ico" if os.path.exists("logo_bibliokhan.ico") else None,
        storage_secret=os.environ.get("STORAGE_SECRET", "bibliokhan_secret_key_2026"),
        reload=False,
    )