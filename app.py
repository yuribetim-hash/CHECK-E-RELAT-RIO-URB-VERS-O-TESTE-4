import streamlit as st
import os
import json
from docxtpl import DocxTemplate, RichText
from io import BytesIO
from datetime import datetime

# -------------------------
# LOGIN
# -------------------------
usuarios = {
    "admin": "1234",
    "analista": "abcd"
}

def tela_login():
    st.title("Login do Sistema")

    user = st.text_input("Usuário", key="login_user")
    senha = st.text_input("Senha", type="password", key="login_senha")

    if st.button("Entrar", key="btn_login"):
        if user in usuarios and usuarios[user] == senha:
            st.session_state["logado"] = True
            st.session_state["usuario"] = user
            st.rerun()
        else:
            st.error("Usuário ou senha inválidos")

if "logado" not in st.session_state:
    st.session_state["logado"] = False

if not st.session_state["logado"]:
    tela_login()
    st.stop()

st.sidebar.write(f"👤 {st.session_state['usuario']}")
if st.sidebar.button("Sair", key="btn_sair"):
    st.session_state["logado"] = False
    st.session_state.pop("dados_antigos", None)
    st.rerun()

# -------------------------
# HISTÓRICO
# -------------------------
def get_pasta_protocolo(protocolo):
    protocolo_limpo = protocolo.replace("/", "-").strip()
    return os.path.join("dados", protocolo_limpo)

def listar_analises(protocolo):
    pasta = get_pasta_protocolo(protocolo)
    if not os.path.exists(pasta):
        return []

    arquivos = os.listdir(pasta)
    analises = [f for f in arquivos if f.startswith("AN") and f.endswith(".json")]

    def chave_ordem(nome):
        try:
            return int(nome.replace("AN", "").replace(".json", ""))
        except ValueError:
            return 999999

    analises.sort(key=chave_ordem)
    return analises

def carregar_ultima_analise(protocolo):
    analises = listar_analises(protocolo)
    if not analises:
        return None

    caminho = os.path.join(get_pasta_protocolo(protocolo), analises[-1])
    with open(caminho, "r", encoding="utf-8") as f:
        return json.load(f)

def sugerir_proxima_analise(protocolo):
    analises = listar_analises(protocolo)
    if not analises:
        return "0"

    ultima = analises[-1]
    try:
        numero = int(ultima.replace("AN", "").replace(".json", ""))
        return str(numero + 1)
    except ValueError:
        return "0"

def salvar_historico(dados, respostas, observacoes, conclusao, analista, n_analise, arquivo_docx):
    pasta = get_pasta_protocolo(dados["protocolo"])
    os.makedirs(pasta, exist_ok=True)

    base = f"AN{n_analise}"

    registro = {
        "protocolo": dados["protocolo"],
        "n_analise": n_analise,
        "data": datetime.now().strftime("%d/%m/%Y"),
        "analista": analista,
        "dados": dados,
        "respostas": respostas,
        "observacoes": observacoes,
        "conclusao": conclusao
    }

    with open(os.path.join(pasta, f"{base}.json"), "w", encoding="utf-8") as f:
        json.dump(registro, f, indent=4, ensure_ascii=False)

    with open(os.path.join(pasta, f"{base}.docx"), "wb") as f:
        f.write(arquivo_docx.getvalue())

# -------------------------
# CARREGAR PERGUNTAS
# -------------------------
def carregar_perguntas_txt(caminho):
    if not os.path.exists(caminho):
        st.error("Arquivo perguntas.txt não encontrado")
        st.stop()

    perguntas = []
    bloco = {}

    with open(caminho, "r", encoding="utf-8") as f:
        linhas = f.readlines()

    for numero_linha, linha in enumerate(linhas, start=1):
        linha = linha.strip()

        if not linha:
            if bloco:
                bloco["_linha_origem"] = numero_linha
                perguntas.append(bloco)
                bloco = {}
            continue

        if linha.startswith("GRUPO:"):
            bloco["grupo"] = linha.replace("GRUPO:", "").strip()

        elif linha.startswith("ID:"):
            bloco["id"] = linha.replace("ID:", "").strip()

        elif linha.startswith("PERGUNTA:"):
            bloco["pergunta"] = linha.replace("PERGUNTA:", "").strip()

        elif linha.startswith("OPCOES:"):
            bloco["opcoes"] = [op.strip() for op in linha.replace("OPCOES:", "").strip().split(";")]

        elif linha.startswith("REGRA_"):
            chave, valor = linha.split(":", 1)
            resposta = chave.replace("REGRA_", "").strip()
            bloco.setdefault("regras", {})[resposta] = {"texto": valor.strip()}

    if bloco:
        bloco["_linha_origem"] = len(linhas)
        perguntas.append(bloco)

    return perguntas

def validar_ids_perguntas(perguntas):
    ids = [p.get("id", "").strip() for p in perguntas if p.get("id", "").strip()]
    ids_repetidos = sorted({i for i in ids if ids.count(i) > 1})
    return ids_repetidos

perguntas = carregar_perguntas_txt("perguntas.txt")
ids_repetidos = validar_ids_perguntas(perguntas)

if ids_repetidos:
    st.error("Há IDs repetidos no arquivo perguntas.txt: " + ", ".join(ids_repetidos))
    st.stop()

# -------------------------
# FUNÇÕES
# -------------------------
def definir_conclusao(respostas):
    for p in perguntas:
        if respostas.get(p["id"]) in p.get("regras", {}):
            return "DESFAVORÁVEL"
    return "FAVORÁVEL"

def gerar_docx(dados, respostas, observacoes, conclusao, analista, matricula, setor, n_analise):
    if not os.path.exists("modelo_parecer.docx"):
        st.error("Template modelo_parecer.docx não encontrado")
        st.stop()

    doc = DocxTemplate("modelo_parecer.docx")

    grupos = {}
    for p in perguntas:
        pid = p["id"]
        resp = respostas.get(pid)

        if resp in p.get("regras", {}):
            grupo = p["grupo"]
            texto = p["regras"][resp]["texto"]
            obs = observacoes.get(pid, "")

            if obs.strip():
                texto += f"\nObservação: {obs}"

            grupos.setdefault(grupo, []).append(texto)

    rt = RichText()
    contador = 1

    if grupos:
        for grupo, itens in grupos.items():
            rt.add(grupo.upper(), bold=True)
            rt.add("\n\n")

            for item in itens:
                rt.add(f"{contador}. {item}")
                rt.add("\n\n")
                contador += 1
    else:
        rt.add("Não foram identificadas inconformidades.")

    context = {
        "protocolo": dados["protocolo"],
        "tipo": dados["tipo"],
        "interessado": dados["interessado"],
        "n_lotes": dados["n_lotes"],
        "inconformidades": rt,
        "conclusao": conclusao,
        "data": f"Data: {datetime.now().strftime('%d/%m/%Y')}",
        "analista": f"Analista: {analista}",
        "matricula": matricula,
        "setor": setor,
        "n_analise": n_analise
    }

    doc.render(context)

    buffer = BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

# -------------------------
# INTERFACE
# -------------------------
st.title("Sistema de Parecer Urbanístico")

protocolo = st.text_input("N° Protocolo", key="protocolo")

dados_antigos = None

if protocolo:
    ultima = carregar_ultima_analise(protocolo)
    if ultima:
        st.info(f"Última análise encontrada: AN{ultima['n_analise']}")
        if st.button("▶️ Continuar análise", key="btn_continuar"):
            st.session_state["dados_antigos"] = ultima
            st.rerun()
    else:
        st.session_state.pop("dados_antigos", None)

dados_antigos = st.session_state.get("dados_antigos")

st.header("Dados do Empreendimento")

opcoes_tipo = ["Loteamento", "Condomínio fechado de lotes"]
tipo_padrao = opcoes_tipo[0]

if dados_antigos and dados_antigos["dados"].get("tipo") in opcoes_tipo:
    tipo_padrao = dados_antigos["dados"]["tipo"]

tipo = st.selectbox(
    "Tipo do Empreendimento",
    opcoes_tipo,
    index=opcoes_tipo.index(tipo_padrao),
    key="tipo"
)

interessado = st.text_input(
    "Requerente",
    value=dados_antigos["dados"].get("interessado", "") if dados_antigos else "",
    key="interessado"
)

n_lotes = st.number_input(
    "Número de Lotes",
    min_value=1,
    value=int(dados_antigos["dados"].get("n_lotes", 1)) if dados_antigos else 1,
    key="n_lotes"
)

st.header("Dados do Analista")

analista = st.text_input("Nome do Analista", key="analista")
matricula = st.text_input("Matrícula", key="matricula")
setor = st.text_input("Setor", key="setor")

n_analise_sugerida = sugerir_proxima_analise(protocolo) if protocolo else "0"
valor_n_analise = dados_antigos["n_analise"] if dados_antigos else n_analise_sugerida

n_analise = st.text_input(
    "Nº da Análise",
    value=valor_n_analise,
    key="n_analise"
)

st.header("Análise")

respostas = {}
observacoes = {}

grupos_ui = {}
for idx, p in enumerate(perguntas):
    grupos_ui.setdefault(p["grupo"], []).append((idx, p))

for grupo, lista in grupos_ui.items():
    st.subheader(grupo)

    for idx, p in lista:
        pid = p["id"]
        valor_padrao = dados_antigos["respostas"].get(pid) if dados_antigos else None
        obs_padrao = dados_antigos["observacoes"].get(pid, "") if dados_antigos else ""

        chave_base = f"{idx}_{grupo}_{pid}"

        respostas[pid] = st.selectbox(
            p["pergunta"],
            p["opcoes"],
            index=p["opcoes"].index(valor_padrao) if valor_padrao in p["opcoes"] else 0,
            key=f"resp_{chave_base}"
        )

        observacoes[pid] = st.text_area(
            "Observação",
            value=obs_padrao,
            key=f"obs_{chave_base}"
        )

if dados_antigos:
    st.subheader("Alterações em relação à análise anterior")
    houve_alteracao = False

    for pid in respostas:
        resposta_antiga = dados_antigos["respostas"].get(pid)
        resposta_atual = respostas[pid]

        observacao_antiga = dados_antigos["observacoes"].get(pid, "").strip()
        observacao_atual = observacoes[pid].strip()

        if resposta_antiga != resposta_atual or observacao_antiga != observacao_atual:
            houve_alteracao = True
            st.warning(
                f"{pid}: resposta '{resposta_antiga}' → '{resposta_atual}' | "
                f"observação '{observacao_antiga}' → '{observacao_atual}'"
            )

    if not houve_alteracao:
        st.success("Nenhuma alteração identificada em relação à última análise carregada.")

if st.button("Gerar Parecer", key="btn_gerar"):
    if not protocolo.strip():
        st.error("Informe o número do protocolo.")
        st.stop()

    if not n_analise.strip():
        st.error("Informe o número da análise.")
        st.stop()

    dados = {
        "protocolo": protocolo,
        "tipo": tipo,
        "interessado": interessado,
        "n_lotes": n_lotes
    }

    conclusao = definir_conclusao(respostas)

    arquivo = gerar_docx(
        dados=dados,
        respostas=respostas,
        observacoes=observacoes,
        conclusao=conclusao,
        analista=analista,
        matricula=matricula,
        setor=setor,
        n_analise=n_analise
    )

    salvar_historico(
        dados=dados,
        respostas=respostas,
        observacoes=observacoes,
        conclusao=conclusao,
        analista=analista,
        n_analise=n_analise,
        arquivo_docx=arquivo
    )

    protocolo_limpo = protocolo.replace("/", "-") if protocolo else "sem_protocolo"
    data_arquivo = datetime.now().strftime("%d-%m-%Y")
    analise_str = f"AN{n_analise}" if n_analise else "AN0"
    nome_arquivo = f"PU_{protocolo_limpo}_{data_arquivo}_{analise_str}.docx"

    st.success("Parecer gerado e histórico salvo com sucesso.")

    st.download_button(
        label="📄 Baixar Parecer (.docx)",
        data=arquivo,
        file_name=nome_arquivo,
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        key="btn_baixar"
    )