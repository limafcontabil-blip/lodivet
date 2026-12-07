import hmac
import json
import time
import uuid
from datetime import date

import gspread
import pandas as pd
import streamlit as st
from google.oauth2.service_account import Credentials
from gspread.utils import rowcol_to_a1

# ── Configuração da página ──────────────────────────────────────────────────
st.set_page_config(
    page_title="Lodi Vet",
    page_icon="🐾",
    layout="centered",
    initial_sidebar_state="collapsed",
)

# ── CSS mobile-friendly ─────────────────────────────────────────────────────
st.markdown("""
<style>
    .main > div { padding: 1rem 1rem 2rem 1rem; }
    .stButton > button, .stFormSubmitButton > button {
        width: 100%;
        padding: 0.75rem;
        font-size: 1rem;
        border-radius: 10px;
        font-weight: 600;
    }
    h1 { font-size: 1.5rem !important; }
    h2 { font-size: 1.2rem !important; }
    h3 { font-size: 1rem !important; }
</style>
""", unsafe_allow_html=True)

# ── Hospitais e cidades ─────────────────────────────────────────────────────
NOVO_HOSPITAL = "Outro / Novo hospital"
HOSPITAIS = {
    "Animal Vet": "Valinhos",
    "Baloo": "Vinhedo",
    "Bersan": "Valinhos",
    "Colonia": "Jundiaí",
    "Domicilio": "",
    "Domicilio Carla": "São Paulo",
    "Domicilio Neto": "Jundiaí",
    "Getulio": "Jundiaí",
    "Herminia": "Vinhedo",
    "Karol Rusa": "Louveira",
    "Mariana": "Vinhedo",
    "Todo Pet": "Jundiaí",
    "Um dois Pets": "Jundiaí",
    "Urbanpet": "Valinhos",
    "VitalVet": "Valinhos",
}

TIPOS = ["Comercial", "Domicilio", "Plantão", "Coleta", "Controle"]
SITUACOES = ["Em aberto", "Pago"]
MEIOS_PAGTO = ["PIX", "Crédito", "Débito", "Dinheiro", "Transferência"]
RECEBIDO_OPTS = ["PJ", "PF"]

COLUNAS = [
    "DATA", "HOSPITAL", "CIDADE", "CLIENTE", "PET", "TIPO", "VALOR",
    "SITUAÇÃO", "MEIO PAGTO", "DATA PAGTO", "RECEBIDO", "OBSERVAÇÃO", "ID",
]

SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]
SHEET_ID = "1e4ID8nj9oybS_wMJjFfLeCI8OPme1f-_8dJMX3n-bD0"
ABA = "Página1"

# Campos do formulário que são limpos depois de salvar.
# Data e hospital ficam, porque normalmente se registram vários
# atendimentos seguidos no mesmo dia e na mesma clínica.
CAMPOS_LIMPAR = [
    "f_novo_hospital", "f_nova_cidade", "f_cidade_livre", "f_cliente",
    "f_pet", "f_tipo", "f_valor", "f_situacao", "f_meio", "f_data_pagto",
    "f_recebido", "f_obs",
]


# ── Utilidades ──────────────────────────────────────────────────────────────
def brl(valor: float) -> str:
    return f"R$ {valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def para_numero(v) -> float:
    """Aceita 150, 150.5, '150', '1.234,56', 'R$ 1.234,56'."""
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace("R$", "").replace(" ", "")
    if not s:
        return 0.0
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def para_data(v):
    """Aceita data real da planilha (número de série) ou texto dd/mm/aaaa."""
    if v is None or v == "":
        return pd.NaT
    if isinstance(v, (int, float)):
        return pd.Timestamp("1899-12-30") + pd.to_timedelta(float(v), unit="D")
    return pd.to_datetime(str(v).strip(), dayfirst=True, errors="coerce")


def novo_id() -> str:
    # Começa com letras para o Sheets nunca interpretar como número.
    return f"AT-{uuid.uuid4().hex[:8]}"


def mostrar_aviso():
    aviso = st.session_state.pop("aviso", None)
    if not aviso:
        return
    tipo, msg = aviso
    if tipo == "ok":
        st.success(msg)
        st.toast(msg, icon="✅")
    elif tipo == "alerta":
        st.warning(msg)
    else:
        st.error(msg)


# ── Senha de acesso ─────────────────────────────────────────────────────────
def checar_senha():
    """Só pede senha se APP_SENHA estiver configurada nos secrets."""
    senha_correta = st.secrets.get("APP_SENHA")
    if not senha_correta or st.session_state.get("autenticado"):
        return
    st.markdown("## 🐾 Lodi Vet")
    senha = st.text_input("Senha", type="password")
    if st.button("Entrar"):
        if hmac.compare_digest(senha, str(senha_correta)):
            st.session_state.autenticado = True
            st.rerun()
        else:
            st.error("Senha incorreta.")
    st.stop()


checar_senha()


# ── Conexão Google Sheets ───────────────────────────────────────────────────
@st.cache_resource
def get_ws():
    """Conecta uma vez só e reaproveita a aba (economiza chamadas ao Google)."""
    creds_dict = json.loads(st.secrets["GOOGLE_CREDENTIALS"])
    creds = Credentials.from_service_account_info(creds_dict, scopes=SCOPES)
    return gspread.authorize(creds).open_by_key(SHEET_ID).worksheet(ABA)


def ler_planilha():
    """Lê tudo numa chamada só: números sem formatação e datas como série."""
    valores = get_ws().get_all_values(
        value_render_option="UNFORMATTED_VALUE",
        date_time_render_option="SERIAL_NUMBER",
    )
    if not valores:
        return [], []
    cabecalho = [str(h).strip() for h in valores[0]]
    n = len(cabecalho)
    linhas = [list(l[:n]) + [""] * (n - len(l)) for l in valores[1:]]
    return cabecalho, linhas


@st.cache_data(ttl=300, show_spinner="Carregando dados...")
def carregar_dados() -> pd.DataFrame:
    ws = get_ws()
    cabecalho, linhas = ler_planilha()

    if not cabecalho:
        ws.update(range_name="A1", values=[COLUNAS])
        cabecalho, linhas = list(COLUNAS), []

    # Garante a coluna ID e preenche IDs que estiverem faltando
    if "ID" not in cabecalho:
        ws.update(range_name=rowcol_to_a1(1, len(cabecalho) + 1), values=[["ID"]])
        cabecalho.append("ID")
        linhas = [l + [""] for l in linhas]
    col_id = cabecalho.index("ID")

    novos = []
    for i, linha in enumerate(linhas):
        tem_conteudo = any(str(c).strip() for c in linha)
        if tem_conteudo and not str(linha[col_id]).strip():
            linha[col_id] = novo_id()
            novos.append({"range": rowcol_to_a1(i + 2, col_id + 1), "values": [[linha[col_id]]]})
    if novos:
        ws.batch_update(novos, value_input_option="RAW")

    df = pd.DataFrame(linhas, columns=cabecalho)
    df = df[df.apply(lambda r: any(str(c).strip() for c in r), axis=1)]
    for c in COLUNAS:
        if c not in df.columns:
            df[c] = ""

    for c in ["HOSPITAL", "CIDADE", "CLIENTE", "PET", "TIPO", "SITUAÇÃO",
              "MEIO PAGTO", "RECEBIDO", "OBSERVAÇÃO", "ID"]:
        df[c] = df[c].astype(str).str.strip()
    df["VALOR"] = df["VALOR"].map(para_numero)
    df["DATA"] = pd.to_datetime(df["DATA"].map(para_data), errors="coerce")
    df["DATA PAGTO"] = pd.to_datetime(df["DATA PAGTO"].map(para_data), errors="coerce")
    return df.reset_index(drop=True)


def salvar_linha(dados: dict):
    ws = get_ws()
    cabecalho = [str(h).strip() for h in ws.row_values(1)]
    linha = [dados.get(h, "") for h in cabecalho]
    ws.append_row(linha, value_input_option="USER_ENTERED", table_range="A1")
    carregar_dados.clear()


def registrar_pagamentos(ids: list, meio: str, data_pagto: date, recebido: str):
    """Dá baixa pelos IDs, relendo a planilha na hora (não depende da posição
    das linhas). Grava tudo numa única chamada. Ignora o que já estiver pago."""
    ws = get_ws()
    cabecalho, linhas = ler_planilha()
    campos = ["ID", "SITUAÇÃO", "MEIO PAGTO", "DATA PAGTO", "RECEBIDO"]
    faltando = [c for c in campos if c not in cabecalho]
    if faltando:
        raise RuntimeError(f"Coluna(s) não encontrada(s) na planilha: {', '.join(faltando)}")
    col = {c: cabecalho.index(c) for c in campos}

    posicao = {}
    for num_linha, linha in enumerate(linhas, start=2):
        posicao[str(linha[col["ID"]]).strip()] = (num_linha, str(linha[col["SITUAÇÃO"]]).strip())

    data_str = data_pagto.strftime("%d/%m/%Y")
    novos_valores = {"SITUAÇÃO": "Pago", "MEIO PAGTO": meio,
                     "DATA PAGTO": data_str, "RECEBIDO": recebido}
    atualizacoes, feitos, ignorados = [], 0, 0
    for id_ in ids:
        if id_ not in posicao or posicao[id_][1] == "Pago":
            ignorados += 1
            continue
        num_linha = posicao[id_][0]
        for campo, valor in novos_valores.items():
            atualizacoes.append({"range": rowcol_to_a1(num_linha, col[campo] + 1),
                                 "values": [[valor]]})
        feitos += 1

    if atualizacoes:
        ws.batch_update(atualizacoes, value_input_option="USER_ENTERED")
    carregar_dados.clear()
    return feitos, ignorados


def get_hospitais_atuais(df: pd.DataFrame) -> dict:
    base = dict(HOSPITAIS)
    for h in df["HOSPITAL"].unique():
        if h and h not in base:
            base[h] = ""
    ordenado = dict(sorted(base.items(), key=lambda kv: kv[0].lower()))
    ordenado[NOVO_HOSPITAL] = None
    return ordenado


# ── Ações (rodam no clique, antes da tela ser redesenhada) ─────────────────
def ir_para(pagina: str):
    st.session_state.pagina = pagina


def atualizar_dados():
    carregar_dados.clear()


def salvar_atendimento(hospitais_map: dict):
    ss = st.session_state
    hosp_sel = ss.get("f_hospital")
    if hosp_sel == NOVO_HOSPITAL:
        hospital = ss.get("f_novo_hospital", "").strip()
        cidade = ss.get("f_nova_cidade", "").strip()
    else:
        hospital = hosp_sel or ""
        cidade = hospitais_map.get(hosp_sel) or ss.get("f_cidade_livre", "").strip()

    cliente = ss.get("f_cliente", "").strip()
    pet = ss.get("f_pet", "").strip()
    tipo = ss.get("f_tipo", TIPOS[0])
    valor = float(ss.get("f_valor", 0.0))
    situacao = ss.get("f_situacao", "Em aberto")
    data_at = ss.get("f_data", date.today())

    if not hospital:
        ss["aviso"] = ("erro", "Informe o hospital.")
        return
    if not pet:
        ss["aviso"] = ("erro", "Informe o nome do pet.")
        return

    # Proteção contra clique duplo
    assinatura = (data_at, hospital, cliente, pet, tipo, valor)
    ultimo = ss.get("ultimo_salvo")
    if ultimo and ultimo[0] == assinatura and time.time() - ultimo[1] < 20:
        ss["aviso"] = ("alerta", "Esse atendimento acabou de ser salvo. O clique repetido foi ignorado.")
        return

    pago = situacao == "Pago"
    dados = {
        "DATA": data_at.strftime("%d/%m/%Y"),
        "HOSPITAL": hospital,
        "CIDADE": cidade,
        "CLIENTE": cliente,
        "PET": pet,
        "TIPO": tipo,
        "VALOR": valor,
        "SITUAÇÃO": situacao,
        "MEIO PAGTO": ss.get("f_meio", MEIOS_PAGTO[0]) if pago else "",
        "DATA PAGTO": ss.get("f_data_pagto", date.today()).strftime("%d/%m/%Y") if pago else "",
        "RECEBIDO": ss.get("f_recebido", RECEBIDO_OPTS[0]) if pago else "",
        "OBSERVAÇÃO": ss.get("f_obs", "").strip(),
        "ID": novo_id(),
    }
    try:
        salvar_linha(dados)
    except Exception as e:
        ss["aviso"] = ("erro", f"Não consegui salvar na planilha: {e}")
        return

    ss["ultimo_salvo"] = (assinatura, time.time())
    for campo in CAMPOS_LIMPAR:
        ss.pop(campo, None)
    if hosp_sel == NOVO_HOSPITAL:
        ss["f_hospital"] = hospital  # já deixa o novo hospital selecionado
    msg = f"Atendimento de {pet} registrado!"
    if valor == 0:
        msg += " (atenção: valor zerado)"
    ss["aviso"] = ("ok", msg)


# ── Navegação ───────────────────────────────────────────────────────────────
if "pagina" not in st.session_state:
    st.session_state.pagina = "registrar"

pag = st.session_state.pagina
col1, col2, col3 = st.columns(3)
col1.button("➕ Registrar", on_click=ir_para, args=("registrar",),
            type="primary" if pag == "registrar" else "secondary")
col2.button("💰 Pagamentos", on_click=ir_para, args=("pagamentos",),
            type="primary" if pag == "pagamentos" else "secondary")
col3.button("📊 Relatório", on_click=ir_para, args=("relatorio",),
            type="primary" if pag == "relatorio" else "secondary")

st.divider()

# ══════════════════════════════════════════════════════════════════════════════
# PÁGINA 1 — REGISTRAR ATENDIMENTO
# ══════════════════════════════════════════════════════════════════════════════
if pag == "registrar":
    st.markdown("## 🐾 Novo Atendimento")

    df = carregar_dados()
    hospitais_map = get_hospitais_atuais(df)
    lista_hospitais = list(hospitais_map.keys())
    if st.session_state.get("f_hospital") not in lista_hospitais:
        st.session_state.pop("f_hospital", None)

    st.date_input("📅 Data do Atendimento", value=date.today(), key="f_data", format="DD/MM/YYYY")
    hospital_sel = st.selectbox("🏥 Hospital", lista_hospitais, key="f_hospital")

    if hospital_sel == NOVO_HOSPITAL:
        st.text_input("Nome do novo hospital", key="f_novo_hospital")
        st.text_input("Cidade do novo hospital", key="f_nova_cidade")
    else:
        cidade_auto = hospitais_map.get(hospital_sel, "")
        if cidade_auto:
            st.text_input("📍 Cidade", value=cidade_auto, disabled=True)
        else:
            st.text_input("📍 Cidade", key="f_cidade_livre")

    st.text_input("👤 Cliente", key="f_cliente")
    st.text_input("🐶 Pet", key="f_pet")
    st.selectbox("🔬 Tipo de Atendimento", TIPOS, key="f_tipo")
    st.number_input("💵 Valor (R$)", min_value=0.0, step=10.0, format="%.2f", key="f_valor")
    situacao = st.selectbox("📋 Situação", SITUACOES, key="f_situacao")

    if situacao == "Pago":
        st.selectbox("💳 Meio de Pagamento", MEIOS_PAGTO, key="f_meio")
        st.date_input("📅 Data do Pagamento", value=date.today(), key="f_data_pagto", format="DD/MM/YYYY")
        st.selectbox("🧾 Recebido em", RECEBIDO_OPTS, key="f_recebido")

    st.text_input("📝 Observação (opcional)", key="f_obs")

    st.button("✅ Salvar Atendimento", type="primary",
              on_click=salvar_atendimento, args=(hospitais_map,))
    mostrar_aviso()

# ══════════════════════════════════════════════════════════════════════════════
# PÁGINA 2 — REGISTRAR PAGAMENTOS
# ══════════════════════════════════════════════════════════════════════════════
elif pag == "pagamentos":
    st.markdown("## 💰 Registrar Pagamentos")
    mostrar_aviso()

    df = carregar_dados()
    em_aberto = df[df["SITUAÇÃO"] == "Em aberto"]

    if em_aberto.empty:
        st.success("🎉 Nenhum atendimento em aberto!")
    else:
        resumo = em_aberto.groupby("HOSPITAL")["VALOR"].agg(["count", "sum"])
        resumo = resumo.sort_index(key=lambda s: s.str.lower())
        total_aberto = em_aberto["VALOR"].sum()

        def rotulo(op):
            if op == "Todas":
                return f"Todas as clínicas: {len(em_aberto)} em aberto · {brl(total_aberto)}"
            qtd, soma = resumo.loc[op]
            return f"{op}: {int(qtd)} em aberto · {brl(soma)}"

        clinica = st.selectbox("🏥 Clínica", ["Todas"] + resumo.index.tolist(), format_func=rotulo)
        lista = em_aberto if clinica == "Todas" else em_aberto[em_aberto["HOSPITAL"] == clinica]
        lista = lista.sort_values("DATA")

        marcar_todos = st.toggle("Selecionar todos", key=f"todos_{clinica}")

        tabela = pd.DataFrame({
            "Pagar": marcar_todos,
            "Data": lista["DATA"].values,
            "Hospital": lista["HOSPITAL"].values,
            "Pet": lista["PET"].values,
            "Cliente": lista["CLIENTE"].values,
            "Tipo": lista["TIPO"].values,
            "Valor": lista["VALOR"].values,
        }, index=lista["ID"].values)
        if clinica != "Todas":
            tabela = tabela.drop(columns="Hospital")

        versao = st.session_state.get("versao_baixa", 0)
        editado = st.data_editor(
            tabela,
            key=f"editor_{clinica}_{marcar_todos}_{versao}",
            hide_index=True,
            disabled=[c for c in tabela.columns if c != "Pagar"],
            column_config={
                "Pagar": st.column_config.CheckboxColumn("✔", width="small"),
                "Data": st.column_config.DateColumn("Data", format="DD/MM/YYYY"),
                "Valor": st.column_config.NumberColumn("Valor", format="R$ %.2f"),
            },
        )

        selecionados = editado[editado["Pagar"]]
        if selecionados.empty:
            st.caption("Marque os atendimentos que foram pagos (ou use “Selecionar todos”).")
        else:
            st.markdown(f"**{len(selecionados)} selecionado(s) · {brl(selecionados['Valor'].sum())}**")
            with st.form("form_baixa"):
                meio = st.selectbox("💳 Meio de Pagamento", MEIOS_PAGTO)
                data_p = st.date_input("📅 Data do Pagamento", value=date.today(), format="DD/MM/YYYY")
                rec = st.selectbox("🧾 Recebido em", RECEBIDO_OPTS)
                confirmar = st.form_submit_button(
                    f"✅ Dar baixa em {len(selecionados)} atendimento(s)", type="primary")

            if confirmar:
                try:
                    feitos, ignorados = registrar_pagamentos(list(selecionados.index), meio, data_p, rec)
                    msg = f"{feitos} pagamento(s) registrado(s)."
                    if ignorados:
                        msg += f" {ignorados} já estavam pagos ou não foram encontrados e ficaram como estavam."
                    st.session_state["aviso"] = ("ok", msg)
                except Exception as e:
                    st.session_state["aviso"] = ("erro", f"Não consegui registrar: {e}")
                st.session_state["versao_baixa"] = versao + 1
                st.rerun()

    st.button("🔄 Atualizar dados da planilha", on_click=atualizar_dados)

# ══════════════════════════════════════════════════════════════════════════════
# PÁGINA 3 — RELATÓRIO
# ══════════════════════════════════════════════════════════════════════════════
elif pag == "relatorio":
    st.markdown("## 📊 Relatório")

    df = carregar_dados()

    if df.empty:
        st.info("Nenhum dado ainda.")
    else:
        col1, col2 = st.columns(2)
        with col1:
            meses = sorted(df["DATA"].dropna().dt.to_period("M").unique(), reverse=True)
            opcoes_mes = ["Todos"] + [m.strftime("%m/%Y") for m in meses]
            mes_sel = st.selectbox("Mês do atendimento", opcoes_mes)
        with col2:
            hospitais_lista = ["Todos"] + sorted(
                [h for h in df["HOSPITAL"].unique() if h], key=str.lower)
            hosp_sel = st.selectbox("Hospital", hospitais_lista)

        df_h = df if hosp_sel == "Todos" else df[df["HOSPITAL"] == hosp_sel]
        df_f = df_h
        if mes_sel != "Todos":
            df_f = df_f[df_f["DATA"].dt.strftime("%m/%Y") == mes_sel]

        total = df_f["VALOR"].sum()
        recebido_val = df_f.loc[df_f["SITUAÇÃO"] == "Pago", "VALOR"].sum()
        aberto_val = df_f.loc[df_f["SITUAÇÃO"] == "Em aberto", "VALOR"].sum()

        c1, c2, c3 = st.columns(3)
        c1.metric("Total", brl(total))
        c2.metric("Recebido", brl(recebido_val))
        c3.metric("Em aberto", brl(aberto_val))

        st.divider()

        st.markdown("**Por Hospital**")
        por_hospital = (df_f.groupby("HOSPITAL")["VALOR"].sum()
                        .sort_values(ascending=False).reset_index())
        por_hospital["VALOR"] = por_hospital["VALOR"].map(brl)
        st.dataframe(por_hospital.rename(columns={"HOSPITAL": "Hospital", "VALOR": "Total"}),
                     hide_index=True)

        st.divider()

        # Visão por caixa: o que entrou em cada mês, separado em PJ e PF
        st.markdown("**Recebido por mês do pagamento (PJ × PF)**")
        pagos = df_h[(df_h["SITUAÇÃO"] == "Pago") & df_h["DATA PAGTO"].notna()].copy()
        if pagos.empty:
            st.caption("Nenhum pagamento com data registrada.")
        else:
            pagos["Mês"] = pagos["DATA PAGTO"].dt.to_period("M")
            pagos["RECEBIDO"] = pagos["RECEBIDO"].replace("", "Não informado")
            caixa = pagos.pivot_table(index="Mês", columns="RECEBIDO", values="VALOR",
                                      aggfunc="sum", fill_value=0)
            caixa["Total"] = caixa.sum(axis=1)
            caixa = caixa.sort_index(ascending=False)
            caixa.index = caixa.index.strftime("%m/%Y")
            st.dataframe(caixa.map(brl))
            st.caption("Esta tabela usa a data do pagamento e não segue o filtro de mês acima.")

        st.divider()

        st.markdown("**Atendimentos**")
        colunas_exibir = ["DATA", "HOSPITAL", "CLIENTE", "PET", "TIPO", "VALOR", "SITUAÇÃO"]
        st.dataframe(
            df_f[colunas_exibir].sort_values("DATA", ascending=False),
            hide_index=True,
            column_config={
                "DATA": st.column_config.DateColumn("Data", format="DD/MM/YYYY"),
                "VALOR": st.column_config.NumberColumn("Valor", format="R$ %.2f"),
            },
        )

    st.button("🔄 Atualizar dados da planilha", on_click=atualizar_dados)