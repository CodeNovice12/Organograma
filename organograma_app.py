# -*- coding: utf-8 -*-
"""
Organograma Interativo Genérico
================================
Lê qualquer planilha Excel que siga o "contrato de dados":

  Colunas OBRIGATÓRIAS:
    ID          -> identificador único do colaborador
    Nome        -> nome do colaborador
    Cargo       -> cargo/posição
    ID_Gestor   -> ID do gestor direto (vazio = topo da hierarquia)

  Colunas OPCIONAIS (ativam recursos extras se existirem):
    Departamento          -> ativa cores automáticas por área
    Email                 -> exibido no painel de detalhes
    Localidade             -> exibido no painel de detalhes
    Data_Admissao          -> ativa cálculo de "tempo de casa"
    ID_Gestor_Secundario   -> ativa exibição de dupla subordinação (linha pontilhada)

Nenhum nome de coluna, regra de negócio ou dado específico de empresa está
fixo no código: tudo é derivado da planilha carregada.
"""

import base64
import io
import os
from datetime import date, datetime

import dash
from dash import dcc, html, Input, Output, State, callback_context, no_update
import dash_cytoscape as cyto
import pandas as pd

cyto.load_extra_layouts()

# ----------------------------------------------------------------------
# Configuração do "contrato de dados"
# ----------------------------------------------------------------------
COLUNAS_OBRIGATORIAS = ["ID", "Nome", "Cargo", "ID_Gestor"]
COLUNAS_OPCIONAIS = ["Departamento", "Email", "Localidade", "Data_Admissao", "ID_Gestor_Secundario"]

PASTA_DO_SCRIPT = os.path.dirname(os.path.abspath(__file__))
CAMINHO_PADRAO = os.path.join(PASTA_DO_SCRIPT, "organograma_modelo_80_colaboradores.xlsx")

# Paleta qualitativa para departamentos (cicla se houver mais departamentos que cores)
PALETA_DEPARTAMENTOS = [
    "#4C78A8", "#F58518", "#54A24B", "#E45756", "#72B7B2",
    "#EECA3B", "#B279A2", "#FF9DA6", "#9D755D", "#BAB0AC",
]
COR_PADRAO_SEM_DEPTO = "#8A8A8A"


# ----------------------------------------------------------------------
# Carregamento e validação de dados
# ----------------------------------------------------------------------
def carregar_dataframe_de_bytes(conteudo_b64, nome_arquivo):
    """Decodifica um arquivo vindo do dcc.Upload e retorna um DataFrame."""
    _, dados_codificados = conteudo_b64.split(",", 1)
    decodificado = base64.b64decode(dados_codificados)
    if nome_arquivo.lower().endswith(".csv"):
        df = pd.read_csv(io.StringIO(decodificado.decode("utf-8")))
    else:
        df = pd.read_excel(io.BytesIO(decodificado))
    return df


def validar_e_normalizar(df):
    """Confere colunas obrigatórias e normaliza tipos. Levanta ValueError se faltar algo."""
    faltando = [c for c in COLUNAS_OBRIGATORIAS if c not in df.columns]
    if faltando:
        raise ValueError(
            "Colunas obrigatórias ausentes: " + ", ".join(faltando)
            + ". O arquivo precisa conter: " + ", ".join(COLUNAS_OBRIGATORIAS)
        )

    def normalizar_id(valor):
        """Evita que IDs numéricos virem '1.0' por causa de NaN na coluna (comum em Excel)."""
        if pd.isna(valor) or str(valor).strip() in ("", "nan", "None"):
            return ""
        texto = str(valor).strip()
        if texto.endswith(".0"):
            parte_inteira = texto[:-2]
            if parte_inteira.lstrip("-").isdigit():
                return parte_inteira
        return texto

    df = df.copy()
    df["ID"] = df["ID"].apply(normalizar_id)
    df["ID_Gestor"] = df["ID_Gestor"].apply(normalizar_id)
    df["Nome"] = df["Nome"].fillna("").astype(str).str.strip()
    df["Cargo"] = df["Cargo"].fillna("").astype(str).str.strip()

    for col in COLUNAS_OPCIONAIS:
        if col not in df.columns:
            df[col] = ""
        else:
            df[col] = df[col].fillna("").astype(str).str.strip()

    # Remove duplicidade de ID (mantém a primeira ocorrência)
    df = df.drop_duplicates(subset="ID", keep="first").reset_index(drop=True)

    # IDs de gestor que não existem na base viram "" (evita quebrar a árvore)
    ids_validos = set(df["ID"])
    df.loc[~df["ID_Gestor"].isin(ids_validos) & (df["ID_Gestor"] != ""), "ID_Gestor"] = ""

    # Gestor secundário (dupla subordinação): mesma normalização de ID + validações extras
    df["ID_Gestor_Secundario"] = df["ID_Gestor_Secundario"].apply(normalizar_id)
    df.loc[~df["ID_Gestor_Secundario"].isin(ids_validos) & (df["ID_Gestor_Secundario"] != ""), "ID_Gestor_Secundario"] = ""
    # Não faz sentido "duplo gestor" ser o próprio ID ou repetir o gestor primário
    mesma_pessoa = df["ID_Gestor_Secundario"] == df["ID"]
    mesmo_gestor = df["ID_Gestor_Secundario"] == df["ID_Gestor"]
    df.loc[mesma_pessoa | mesmo_gestor, "ID_Gestor_Secundario"] = ""

    return df


def dataframe_vazio():
    """DataFrame só com as colunas do contrato de dados, sem nenhuma linha."""
    colunas = COLUNAS_OBRIGATORIAS + COLUNAS_OPCIONAIS
    return pd.DataFrame(columns=colunas)


def carregar_dataframe_inicial():
    if not os.path.exists(CAMINHO_PADRAO):
        return dataframe_vazio()
    try:
        df = pd.read_excel(CAMINHO_PADRAO)
        return validar_e_normalizar(df)
    except Exception:
        return dataframe_vazio()


# ----------------------------------------------------------------------
# Estruturas auxiliares derivadas do DataFrame
# ----------------------------------------------------------------------
def construir_indices(df):
    """Retorna (registros_por_id, filhos_por_id, raizes, filhos_secundarios_por_id)."""
    registros = {row["ID"]: row.to_dict() for _, row in df.iterrows()}
    filhos = {id_: [] for id_ in registros}
    filhos_secundarios = {id_: [] for id_ in registros}
    raizes = []
    for id_, reg in registros.items():
        gestor = reg["ID_Gestor"]
        if gestor and gestor in registros:
            filhos[gestor].append(id_)
        else:
            raizes.append(id_)

        gestor_secundario = reg.get("ID_Gestor_Secundario", "")
        if gestor_secundario and gestor_secundario in registros:
            filhos_secundarios[gestor_secundario].append(id_)

    return registros, filhos, raizes, filhos_secundarios


def contar_subordinados_totais(id_, filhos, cache=None):
    if cache is None:
        cache = {}
    if id_ in cache:
        return cache[id_]
    total = 0
    for filho_id in filhos.get(id_, []):
        total += 1 + contar_subordinados_totais(filho_id, filhos, cache)
    cache[id_] = total
    return total


def calcular_nivel(id_, registros):
    """Distância até a raiz (0 = topo)."""
    nivel = 0
    atual = id_
    visitados = set()
    while True:
        reg = registros.get(atual)
        if reg is None:
            break
        gestor = reg["ID_Gestor"]
        if not gestor or gestor in visitados:
            break
        visitados.add(atual)
        nivel += 1
        atual = gestor
    return nivel


def caminho_ate_raiz(id_, registros):
    """Lista de IDs da raiz até o nó (inclusive), para montar o breadcrumb."""
    caminho = [id_]
    atual = id_
    visitados = set()
    while True:
        reg = registros.get(atual)
        if reg is None:
            break
        gestor = reg["ID_Gestor"]
        if not gestor or gestor in visitados:
            break
        visitados.add(atual)
        caminho.append(gestor)
        atual = gestor
    return list(reversed(caminho))


def tempo_de_casa(data_admissao_str):
    if not data_admissao_str:
        return None
    try:
        d = pd.to_datetime(data_admissao_str).date()
    except Exception:
        return None
    dias = (date.today() - d).days
    anos = dias // 365
    meses = (dias % 365) // 30
    if anos <= 0:
        return f"{meses} mês(es)"
    return f"{anos} ano(s) e {meses} mês(es)"


def montar_paleta(departamentos):
    deptos_unicos = sorted({d for d in departamentos if d})
    mapa = {}
    for i, depto in enumerate(deptos_unicos):
        mapa[depto] = PALETA_DEPARTAMENTOS[i % len(PALETA_DEPARTAMENTOS)]
    return mapa


def slug(texto):
    """Vira um nome de classe CSS seguro a partir de um texto qualquer."""
    if not texto:
        return "sem-departamento"
    return (
        texto.lower()
        .replace(" ", "-")
        .replace("ã", "a").replace("á", "a").replace("â", "a")
        .replace("é", "e").replace("ê", "e")
        .replace("í", "i")
        .replace("ó", "o").replace("ô", "o").replace("õ", "o")
        .replace("ú", "u").replace("ç", "c")
        .replace("/", "-")
    )


# ----------------------------------------------------------------------
# Construção dos elementos do Cytoscape
# ----------------------------------------------------------------------
def montar_label(reg):
    nome = reg.get("Nome", "")
    cargo = reg.get("Cargo", "")
    return f"{nome}\n{cargo}" if cargo else nome


def montar_node(id_cy, reg, filhos, eh_duplicado=False):
    """id_cy é o ID usado no Cytoscape (pode ser um ID sintético para nó duplicado).
    reg['ID'] é sempre o ID real do colaborador, usado pra lógica de negócio."""
    id_real = reg["ID"]
    n_diretos = len(filhos.get(id_real, []))
    label = montar_label(reg)
    if eh_duplicado:
        label += "\n(dupla subordinação)"
    return {
        "data": {
            "id": id_cy,
            "id_real": id_real,
            "label": label,
            "Nome": reg.get("Nome", ""),
            "Cargo": reg.get("Cargo", ""),
            "Departamento": reg.get("Departamento", ""),
            "Email": reg.get("Email", ""),
            "Localidade": reg.get("Localidade", ""),
            "Data_Admissao": reg.get("Data_Admissao", ""),
            "n_diretos": n_diretos,
        },
        "classes": slug(reg.get("Departamento", "")) + (" duplicado" if eh_duplicado else ""),
    }


def id_no_duplicado(id_real, id_gestor_secundario):
    return f"{id_real}__dup__{id_gestor_secundario}"


def adicionar_duplicatas(nodes, edges, ids_visiveis, registros, filhos_secundarios):
    """Para cada nó visível que é gestor secundário de alguém, adiciona um nó
    'sombra' (linha pontilhada) representando a dupla subordinação."""
    for gestor_id in list(ids_visiveis):
        for emp_id in filhos_secundarios.get(gestor_id, []):
            reg_emp = registros.get(emp_id)
            if reg_emp is None:
                continue
            dup_id = id_no_duplicado(emp_id, gestor_id)
            nodes.append(montar_node(dup_id, reg_emp, {}, eh_duplicado=True))
            edges.append({"data": {"source": gestor_id, "target": dup_id}, "classes": "dotted"})


def elementos_modo_foco(registros, filhos, no_atual, filhos_secundarios=None):
    """Mostra o líder atual + seus subordinados diretos (drill-down)."""
    filhos_secundarios = filhos_secundarios or {}
    if no_atual not in registros:
        return []
    nodes = [montar_node(no_atual, registros[no_atual], filhos)]
    edges = []
    ids_visiveis = [no_atual]
    for filho_id in filhos.get(no_atual, []):
        nodes.append(montar_node(filho_id, registros[filho_id], filhos))
        edges.append({"data": {"source": no_atual, "target": filho_id}})
        ids_visiveis.append(filho_id)

    adicionar_duplicatas(nodes, edges, ids_visiveis, registros, filhos_secundarios)
    return nodes + edges


def elementos_arvore_completa(registros, filhos, raizes, colapsados, filhos_secundarios=None):
    """Mostra a árvore inteira, ocultando descendentes de nós colapsados."""
    filhos_secundarios = filhos_secundarios or {}
    nodes = []
    edges = []
    visitados = set()

    def visitar(id_):
        if id_ in visitados:
            return
        visitados.add(id_)
        reg = registros.get(id_)
        if reg is None:
            return
        nodes.append(montar_node(id_, reg, filhos))
        if id_ in colapsados:
            return
        for filho_id in filhos.get(id_, []):
            edges.append({"data": {"source": id_, "target": filho_id}})
            visitar(filho_id)

    for raiz_id in raizes:
        visitar(raiz_id)

    adicionar_duplicatas(nodes, edges, visitados, registros, filhos_secundarios)
    return nodes + edges


# ----------------------------------------------------------------------
# App
# ----------------------------------------------------------------------
app = dash.Dash(__name__)
app.title = "Organograma Interativo Genérico"

df_inicial = carregar_dataframe_inicial()

ESTILO_BASE_NO = {
    "shape": "round-rectangle",
    "label": "data(label)",
    "color": "#1a1a1a",
    "text-valign": "center",
    "text-halign": "center",
    "font-size": "11px",
    "text-wrap": "wrap",
    "text-max-width": "150px",
    "width": "170px",
    "height": "56px",
    "border-width": 2,
    "border-color": "#333333",
    "background-color": "#ffffff",
}


def montar_stylesheet(mapa_cores):
    stylesheet = [
        {"selector": "node", "style": ESTILO_BASE_NO},
        {
            "selector": "edge",
            "style": {
                "curve-style": "taxi",
                "taxi-direction": "vertical",
                "taxi-turn": "25",
                "target-arrow-shape": "triangle",
                "target-arrow-color": "#555555",
                "line-color": "#999999",
                "width": 2,
            },
        },
        {
            "selector": "node:selected",
            "style": {"border-width": 4, "border-color": "#1F4E78"},
        },
        {
            # Nó "sombra" que representa uma dupla subordinação
            "selector": ".duplicado",
            "style": {
                "border-style": "dashed",
                "background-opacity": 0.12,
                "font-style": "italic",
                "font-size": "9px",
            },
        },
        {
            # Aresta pontilhada ligando o gestor secundário ao nó sombra
            "selector": "edge.dotted",
            "style": {
                "line-style": "dashed",
                "line-color": "#999999",
                "target-arrow-shape": "none",
                "curve-style": "unbundled-bezier",
                "control-point-distances": "20",
                "control-point-weights": "0.5",
                "width": 1.5,
            },
        },
    ]
    for depto, cor in mapa_cores.items():
        stylesheet.append(
            {"selector": f".{slug(depto)}", "style": {"background-color": cor, "background-opacity": 0.25}}
        )
    return stylesheet


def montar_opcoes_busca(registros):
    opcoes = [
        {"label": f"{reg['Nome']} — {reg['Cargo']}", "value": id_}
        for id_, reg in sorted(registros.items(), key=lambda kv: kv[1]["Nome"])
    ]
    return opcoes


def montar_breadcrumb(caminho, registros):
    itens = []
    for i, id_ in enumerate(caminho):
        nome = registros.get(id_, {}).get("Nome", id_)
        itens.append(
            html.Span(
                nome,
                id={"type": "breadcrumb-item", "index": id_},
                n_clicks=0,
                style={
                    "cursor": "pointer",
                    "color": "#1F4E78",
                    "textDecoration": "underline",
                    "marginRight": "4px",
                },
            )
        )
        if i < len(caminho) - 1:
            itens.append(html.Span(" › ", style={"marginRight": "4px", "color": "#666"}))
    return itens


def montar_painel_vazio():
    return html.Div(
        "Clique em um colaborador para ver os detalhes.",
        style={"color": "#777", "fontStyle": "italic"},
    )


def montar_mensagem_sem_dados():
    return html.Div(
        "Nenhum dado carregado ainda. Use o botão \"📂 Carregar Excel/CSV\" acima "
        "para subir uma planilha com as colunas: "
        + ", ".join(COLUNAS_OBRIGATORIAS) + " (obrigatórias) e, opcionalmente, "
        + ", ".join(COLUNAS_OPCIONAIS) + ".",
        style={"color": "#555", "fontStyle": "italic", "padding": "24px", "textAlign": "center"},
    )


def montar_painel_detalhe(id_, registros, filhos):
    reg = registros.get(id_)
    if reg is None:
        return montar_painel_vazio()

    n_diretos = len(filhos.get(id_, []))
    n_totais = contar_subordinados_totais(id_, filhos)
    nivel = calcular_nivel(id_, registros)
    tempo = tempo_de_casa(reg.get("Data_Admissao", ""))

    linhas = [
        html.H4(reg.get("Nome", ""), style={"marginBottom": "2px"}),
        html.Div(reg.get("Cargo", ""), style={"color": "#555", "marginBottom": "10px"}),
    ]

    def linha(rotulo, valor):
        if not valor:
            return None
        return html.Div(
            [html.Strong(f"{rotulo}: "), html.Span(str(valor))],
            style={"marginBottom": "4px", "fontSize": "13px"},
        )

    nome_gestor_primario = registros.get(reg.get("ID_Gestor", ""), {}).get("Nome", "")
    nome_gestor_secundario = registros.get(reg.get("ID_Gestor_Secundario", ""), {}).get("Nome", "")

    for rotulo, valor in [
        ("Departamento", reg.get("Departamento", "")),
        ("Email", reg.get("Email", "")),
        ("Localidade", reg.get("Localidade", "")),
        ("Gestor direto", nome_gestor_primario),
        ("Gestor secundário (dupla subordinação)", nome_gestor_secundario),
        ("Tempo de casa", tempo),
        ("Nível hierárquico", f"N-{nivel} (a partir do topo)"),
        ("Subordinados diretos", n_diretos),
        ("Subordinados totais (equipe completa)", n_totais),
    ]:
        item = linha(rotulo, valor)
        if item is not None:
            linhas.append(item)

    return html.Div(linhas)


mapa_cores_inicial = montar_paleta(df_inicial["Departamento"])
registros_iniciais, filhos_iniciais, raizes_iniciais, filhos_secundarios_iniciais = construir_indices(df_inicial)
no_inicial = raizes_iniciais[0] if raizes_iniciais else None

app.layout = html.Div(
    style={"fontFamily": "Arial, sans-serif", "padding": "16px"},
    children=[
        html.H2("Organograma Interativo Genérico"),

        # Armazenamento de estado
        dcc.Store(id="dados-colaboradores", data=df_inicial.to_dict("records")),
        dcc.Store(id="no-atual", data=no_inicial),
        dcc.Store(id="nos-colapsados", data=[]),
        dcc.Store(id="no-selecionado", data=no_inicial),

        # Barra superior: upload + modo de visualização + busca
        html.Div(
            style={"display": "flex", "gap": "20px", "alignItems": "center", "flexWrap": "wrap", "marginBottom": "12px"},
            children=[
                dcc.Upload(
                    id="upload-excel",
                    children=html.Button("📂 Carregar Excel/CSV"),
                    multiple=False,
                ),
                dcc.RadioItems(
                    id="modo-visualizacao",
                    options=[
                        {"label": " Foco (drill-down)", "value": "foco"},
                        {"label": " Árvore completa", "value": "completa"},
                    ],
                    value="foco",
                    inline=True,
                    style={"display": "flex", "gap": "16px"},
                ),
                dcc.Dropdown(
                    id="busca-colaborador",
                    options=montar_opcoes_busca(registros_iniciais),
                    placeholder="Buscar colaborador por nome...",
                    style={"width": "320px"},
                ),
                html.Button("Expandir Tudo", id="botao-expandir-tudo", n_clicks=0),
                html.Button("Colapsar Tudo", id="botao-colapsar-tudo", n_clicks=0),
            ],
        ),

        html.Div(id="mensagem-erro", style={"color": "#B00020", "marginBottom": "8px", "fontWeight": "bold"}),

        # Breadcrumb (só relevante no modo foco)
        html.Div(id="breadcrumb", style={"marginBottom": "8px", "fontSize": "14px"}),

        html.Div(
            style={"display": "flex", "gap": "16px"},
            children=[
                html.Div(
                    style={"flex": "3", "border": "1px solid #ddd", "borderRadius": "8px", "position": "relative"},
                    children=[
                        html.Div(
                            id="mensagem-sem-dados",
                            children=montar_mensagem_sem_dados() if raizes_iniciais == [] else "",
                            style={"display": "block" if not raizes_iniciais else "none"},
                        ),
                        cyto.Cytoscape(
                            id="cytoscape-org",
                            layout={"name": "dagre", "rankDir": "TB", "nodeSep": 30, "rankSep": 60},
                            style={"width": "100%", "height": "620px"},
                            elements=elementos_modo_foco(registros_iniciais, filhos_iniciais, no_inicial, filhos_secundarios_iniciais),
                            stylesheet=montar_stylesheet(mapa_cores_inicial),
                        ),
                    ],
                ),
                html.Div(
                    id="painel-detalhe",
                    style={
                        "flex": "1",
                        "border": "1px solid #ddd",
                        "borderRadius": "8px",
                        "padding": "16px",
                        "minWidth": "260px",
                        "height": "620px",
                        "overflowY": "auto",
                    },
                    children=[montar_painel_detalhe(no_inicial, registros_iniciais, filhos_iniciais)],
                ),
            ],
        ),
    ],
)


# ----------------------------------------------------------------------
# Callback: upload de arquivo -> atualiza dados-colaboradores
# ----------------------------------------------------------------------
@app.callback(
    Output("dados-colaboradores", "data"),
    Output("mensagem-erro", "children"),
    Output("no-atual", "data", allow_duplicate=True),
    Output("nos-colapsados", "data", allow_duplicate=True),
    Input("upload-excel", "contents"),
    State("upload-excel", "filename"),
    prevent_initial_call=True,
)
def ao_subir_arquivo(conteudo, nome_arquivo):
    if conteudo is None:
        return no_update, no_update, no_update, no_update
    try:
        df = carregar_dataframe_de_bytes(conteudo, nome_arquivo)
        df = validar_e_normalizar(df)
    except Exception as e:
        return no_update, f"Erro ao carregar arquivo: {e}", no_update, no_update

    registros, filhos, raizes, _ = construir_indices(df)
    novo_no_inicial = raizes[0] if raizes else None
    return df.to_dict("records"), "", novo_no_inicial, []


# ----------------------------------------------------------------------
# Callback: busca -> define nó atual/selecionado
# ----------------------------------------------------------------------
@app.callback(
    Output("no-atual", "data", allow_duplicate=True),
    Output("no-selecionado", "data", allow_duplicate=True),
    Input("busca-colaborador", "value"),
    prevent_initial_call=True,
)
def ao_buscar(id_selecionado):
    if not id_selecionado:
        return no_update, no_update
    return id_selecionado, id_selecionado


# ----------------------------------------------------------------------
# Callback: clique em nó / botão voltar / breadcrumb -> navegação (modo foco)
#           clique em nó no modo completo -> colapsa/expande subárvore
# ----------------------------------------------------------------------
@app.callback(
    Output("no-atual", "data"),
    Output("nos-colapsados", "data"),
    Output("no-selecionado", "data"),
    Input("cytoscape-org", "tapNodeData"),
    Input({"type": "breadcrumb-item", "index": dash.ALL}, "n_clicks"),
    State("modo-visualizacao", "value"),
    State("dados-colaboradores", "data"),
    State("no-atual", "data"),
    State("nos-colapsados", "data"),
    prevent_initial_call=True,
)
def ao_interagir_com_grafo(tap_node, breadcrumb_clicks, modo, dados, no_atual, colapsados):
    gatilho = callback_context.triggered_id
    df = pd.DataFrame(dados)
    registros, filhos, raizes, _ = construir_indices(df)
    colapsados = list(colapsados or [])

    # Clique em item do breadcrumb
    if isinstance(gatilho, dict) and gatilho.get("type") == "breadcrumb-item":
        id_alvo = gatilho["index"]
        return id_alvo, colapsados, id_alvo

    # Clique em nó do grafo (usa id_real: nós duplicados apontam pro colaborador de verdade)
    if gatilho == "cytoscape-org" and tap_node:
        id_no = tap_node.get("id_real", tap_node["id"])
        if modo == "foco":
            return id_no, colapsados, id_no
        else:  # árvore completa: alterna colapso
            if id_no in colapsados:
                colapsados.remove(id_no)
            else:
                colapsados.append(id_no)
            return no_atual, colapsados, id_no

    return no_update, no_update, no_update


# ----------------------------------------------------------------------
# Callback: expandir/colapsar tudo
# ----------------------------------------------------------------------
@app.callback(
    Output("nos-colapsados", "data", allow_duplicate=True),
    Input("botao-expandir-tudo", "n_clicks"),
    Input("botao-colapsar-tudo", "n_clicks"),
    State("dados-colaboradores", "data"),
    prevent_initial_call=True,
)
def ao_expandir_ou_colapsar_tudo(n_expandir, n_colapsar, dados):
    gatilho = callback_context.triggered_id
    if gatilho == "botao-expandir-tudo":
        return []
    if gatilho == "botao-colapsar-tudo":
        df = pd.DataFrame(dados)
        registros, filhos, raizes, _ = construir_indices(df)
        # Colapsa todo mundo que tem filhos (exceto folhas, que não têm o que colapsar)
        return [id_ for id_, lista in filhos.items() if lista]
    return no_update


# ----------------------------------------------------------------------
# Callback principal de renderização: elementos do grafo + stylesheet + breadcrumb + painel
# ----------------------------------------------------------------------
@app.callback(
    Output("cytoscape-org", "elements"),
    Output("cytoscape-org", "stylesheet"),
    Output("cytoscape-org", "layout"),
    Output("breadcrumb", "children"),
    Output("painel-detalhe", "children"),
    Output("busca-colaborador", "options"),
    Output("mensagem-sem-dados", "children"),
    Output("mensagem-sem-dados", "style"),
    Input("dados-colaboradores", "data"),
    Input("modo-visualizacao", "value"),
    Input("no-atual", "data"),
    Input("nos-colapsados", "data"),
    Input("no-selecionado", "data"),
)
def renderizar(dados, modo, no_atual, colapsados, no_selecionado):
    df = pd.DataFrame(dados)
    registros, filhos, raizes, filhos_secundarios = construir_indices(df)
    mapa_cores = montar_paleta(df["Departamento"]) if "Departamento" in df.columns else {}
    stylesheet = montar_stylesheet(mapa_cores)
    opcoes_busca = montar_opcoes_busca(registros)

    if not raizes:
        return (
            [], stylesheet, {"name": "dagre", "rankDir": "TB"}, [], montar_painel_vazio(), opcoes_busca,
            montar_mensagem_sem_dados(), {"display": "block"},
        )

    if no_atual not in registros:
        no_atual = raizes[0]

    if modo == "foco":
        elementos = elementos_modo_foco(registros, filhos, no_atual, filhos_secundarios)
        caminho = caminho_ate_raiz(no_atual, registros)
        breadcrumb = montar_breadcrumb(caminho, registros)
    else:
        elementos = elementos_arvore_completa(registros, filhos, raizes, colapsados or [], filhos_secundarios)
        breadcrumb = []

    layout = {"name": "dagre", "rankDir": "TB", "nodeSep": 30, "rankSep": 60, "animate": True}

    painel = montar_painel_detalhe(no_selecionado or no_atual, registros, filhos)

    return elementos, stylesheet, layout, breadcrumb, painel, opcoes_busca, "", {"display": "none"}


if __name__ == "__main__":
    app.run(debug=True)
