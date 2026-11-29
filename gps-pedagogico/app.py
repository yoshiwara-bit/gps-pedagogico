import streamlit as st
import pandas as pd
import numpy as np
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from pypdf import PdfReader
import smtplib
from email.message import EmailMessage
from datetime import datetime, date
import calendar
from io import BytesIO
import urllib.parse
import urllib.request
import unicodedata
import os
import pathlib
import re
import json
import hashlib
import hmac
import holidays
from icalendar import Calendar as ICalCalendar


# Logos enviados pelo usuário: renderização proporcional e discreta.
LOGOS_GPS = {
    "Tarefa SP":"tarefa_sp.png", "Leia SP":"leia_sp.png",
    "Redação Paulista":"redacao_paulista.png", "Matific Anos Iniciais":"matific_anos_iniciais.png",
    "Elefante Letrado":"elefante_letrado.png", "Khan Academy":"khan_academy.png",
    "Speak":"speak.png", "Open English":"open_english.png", "Alura":"alura.png",
    "Robótica":"robotica.png", "Aluno Presente":"aluno_presente.png",
    "SARESP":"saresp.png", "SAEB":"saeb.png", "Avaliação Diagnóstica":"avaliacao_diagnostica.png",
    "ENEM":"enem.png", "Provão Paulista Seriado":"provao_paulista.png",
    "Prova Paulista 1º B":"prova_paulista_1b.png",
    "Prova Paulista 2º B":"prova_paulista_2b.png",
    "Prova Paulista 3º B":"prova_paulista_3b.png",
}
def gps_logo(nome, largura=116):
    arquivo = pathlib.Path(__file__).resolve().parent / "logos_plataformas" / LOGOS_GPS.get(nome, "")
    if arquivo.is_file():
        st.image(str(arquivo), width=largura)

# ==============================================================================
# FAROL SARESP OFICIAL — classificação externa, nunca calculada por acertos
# ==============================================================================
FAROL_CORES = {
    "VERMELHO": ("🔴", "Muita atenção", "A escola avançou bem abaixo do esperado para seu ponto de partida."),
    "AMARELO": ("🟡", "Atenção", "A escola avançou abaixo do esperado para seu ponto de partida."),
    "VERDE": ("🟢", "Bom resultado", "A escola avançou acima do esperado para seu ponto de partida."),
    "AZUL": ("🔵", "Ótimo resultado", "A escola avançou bem acima do esperado para seu ponto de partida."),
}
FAROL_ACOES = {
    "VERMELHO": ["Diagnóstico das aprendizagens e identificação das habilidades mais frágeis.", "Planejamento de recuperação intensiva com metas e intervenções pedagógicas.", "Acompanhamento próximo da URE, direção, coordenação e professores.", "Monitoramento dos resultados e replanejamento das ações."],
    "AMARELO": ["Revisar habilidades não consolidadas e ajustar o planejamento.", "Definir metas de curto prazo por turma e componente.", "Apoio pontual da URE e acompanhamento das intervenções."],
    "VERDE": ["Identificar e sustentar as práticas que deram certo.", "Registrar evidências e acompanhar a consolidação das aprendizagens.", "Compartilhar práticas com outras escolas."],
    "AZUL": ["Sistematizar práticas exitosas.", "Socializar estratégias e apoiar a formação entre pares.", "Manter o acompanhamento dos resultados."],
}

@st.cache_data(ttl=300, show_spinner=False)
def gps_carregar_farol_oficial():
    """CSV publicado pela SEDUC: codigo_seduc,farol_saresp[,periodo,etapa,fonte].
    Nunca deduz cor de frequência, nota, média ou percentual de acertos.
    """
    arq = pathlib.Path(__file__).resolve().parent / "GPS_farol_saresp_oficial.csv"
    if not arq.exists():
        return pd.DataFrame(columns=["codigo_seduc", "farol_saresp"])
    try:
        df = pd.read_csv(arq, sep=None, engine="python", dtype=str, encoding="utf-8-sig").fillna("")
        df.columns = [normalizar_texto(c).lower().replace(" ", "_") for c in df.columns]
        aliases = {"codigo_escola":"codigo_seduc", "cd_escola":"codigo_seduc", "cor":"farol_saresp", "farol":"farol_saresp", "classificacao":"farol_saresp"}
        df = df.rename(columns={k:v for k,v in aliases.items() if k in df.columns and v not in df.columns})
        if not {"codigo_seduc", "farol_saresp"}.issubset(df.columns):
            return pd.DataFrame(columns=["codigo_seduc", "farol_saresp"])
        df["codigo_seduc"] = df["codigo_seduc"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
        df["farol_saresp"] = df["farol_saresp"].map(normalizar_texto)
        df = df[df["farol_saresp"].isin(FAROL_CORES)]
        # Se há mais de uma etapa e nenhuma classificação consolidada, não escolher arbitrariamente.
        if "etapa" in df.columns:
            consol = df["etapa"].map(lambda x: "CONSOLID" in normalizar_texto(x))
            codigos_consol = set(df.loc[consol, "codigo_seduc"])
            df = df[consol | ~df["codigo_seduc"].isin(codigos_consol)]
        df = df.drop_duplicates("codigo_seduc", keep=False)
        return df
    except (OSError, ValueError, pd.errors.ParserError):
        return pd.DataFrame(columns=["codigo_seduc", "farol_saresp"])


@st.cache_data(ttl=300, show_spinner=False)
def gps_prova_paulista_local(nivel="escolas"):
    arq = pathlib.Path(__file__).resolve().parent / f"GPS_prova_paulista_2026_3b_{nivel}.csv"
    if not arq.exists():
        return pd.DataFrame()
    try:
        df = pd.read_csv(arq, dtype={"codigo_seduc":str}, encoding="utf-8-sig")
        df["codigo_seduc"] = df["codigo_seduc"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
        return df
    except (OSError, ValueError, pd.errors.ParserError):
        return pd.DataFrame()

def gps_exibir_pp_escola(codigo):
    base = gps_prova_paulista_local()
    if base.empty:
        st.info("Prova Paulista: CSV do 3º bimestre de 2026 ainda não publicado.")
        return
    dados = base[base["codigo_seduc"] == str(codigo).strip()]
    if dados.empty:
        st.info("Prova Paulista: não há resultados oficiais vinculados ao código SEDUC desta escola.")
        return
    r = dados.iloc[0]
    st.markdown("#### Prova Paulista — 3º bimestre de 2026")
    c1,c2,c3=st.columns(3)
    for col,rotulo,campo in [(c1,"Acertos gerais","acertos_pct"),(c2,"Participação","participacao_pct"),(c3,"Total de alunos","total_alunos")]:
        v=pd.to_numeric(r.get(campo),errors="coerce")
        col.metric(rotulo, (f"{v:.1f}%" if campo.endswith("_pct") else f"{v:.0f}") if pd.notna(v) else "—")
    disciplinas = {"mat_pct":"Matemática","port_pct":"Língua Portuguesa","ing_pct":"Inglês","hist_pct":"História","geo_pct":"Geografia","cie_pct":"Ciências","filo_pct":"Filosofia","soc_pct":"Sociologia","bio_pct":"Biologia","fis_pct":"Física","qui_pct":"Química"}
    linhas=[{"Componente":rot,"Acertos (%)":r.get(campo)} for campo,rot in disciplinas.items() if campo in r.index and pd.notna(r.get(campo))]
    if linhas: gps_tabela_pp(pd.DataFrame(linhas))
    turmas=gps_prova_paulista_local("turmas")
    if not turmas.empty:
        sub=turmas[turmas["codigo_seduc"]==str(codigo).strip()]
        if not sub.empty:
            st.markdown("##### Resultados por turma")
            gps_tabela_pp(sub.drop(columns=["escola"], errors="ignore"))
    st.caption("Fonte: planilhas oficiais enviadas — Prova Paulista, 3º bimestre/2026. Valores em percentual de acertos; não representam níveis de proficiência SARESP.")

def gps_cor_farol(codigo):
    base = gps_carregar_farol_oficial()
    if base.empty:
        return None
    achado = base.loc[base["codigo_seduc"] == str(codigo).strip(), "farol_saresp"]
    return str(achado.iloc[0]) if not achado.empty else None

def gps_painel_farol_escola(codigo):
    from html import escape
    cor = gps_cor_farol(codigo)
    if not cor:
        st.info("Farol SARESP: classificação oficial não encontrada. Confira o arquivo GPS_farol_saresp_oficial.csv na mesma pasta do app.py e o código SEDUC.")
        return
    emoji, titulo, descricao = FAROL_CORES[cor]
    fundo = {"VERMELHO":"#fff0f0", "AMARELO":"#fff7e5", "VERDE":"#eaf7ed", "AZUL":"#eaf3ff"}[cor]
    tinta = {"VERMELHO":"#ad1820", "AMARELO":"#996100", "VERDE":"#126b38", "AZUL":"#165ba0"}[cor]
    prioridade = " — ATENÇÃO PRIORITÁRIA" if cor == "VERMELHO" else ""
    st.markdown(f'<div style="border:1px solid {tinta};border-radius:12px;padding:14px;background:{fundo};color:{tinta};margin:8px 0 14px"><b>{emoji} FAROL SARESP — {cor}{prioridade}</b><div style="font-size:18px;font-weight:800;margin:5px 0">{titulo}!</div><div>{escape(descricao)}</div></div>', unsafe_allow_html=True)
    st.markdown("**Ações necessárias**")
    for acao in FAROL_ACOES[cor]:
        st.markdown("• " + acao)
    responsaveis = ("URE + direção + coordenação pedagógica + professores das turmas avaliadas" if cor == "VERMELHO" else "Direção + coordenação pedagógica, com apoio da URE conforme necessidade")
    st.caption("Responsáveis: " + responsaveis)
    if cor == "VERMELHO":
        st.warning("⚠️ Atenção prioritária para o PEC e o CEC: acompanhar os encaminhamentos e registrar evidências das intervenções.")


@st.cache_data(ttl=300, show_spinner=False)
def gps_saresp_2025_local():
    caminho = pathlib.Path(__file__).resolve().parent / "GPS_saresp_2025_resultados.csv"
    if not caminho.exists():
        return pd.DataFrame()
    try:
        df = pd.read_csv(caminho, dtype={"codigo_seduc": str}, encoding="utf-8-sig")
        obrigatorias = {"codigo_seduc", "escola", "ano_referencia", "componente", "etapa", "nota"}
        if not obrigatorias.issubset(df.columns):
            return pd.DataFrame()
        df["codigo_seduc"] = df["codigo_seduc"].str.strip()
        df["nota"] = pd.to_numeric(df["nota"], errors="coerce")
        return df.dropna(subset=["nota"])
    except (OSError, ValueError, pd.errors.ParserError):
        return pd.DataFrame()

def gps_exibir_saresp_2025(codigo):
    dados = gps_saresp_2025_local()
    if dados.empty:
        st.info("SARESP 2025: adicione GPS_saresp_2025_resultados.csv ao lado do app.py.")
        return
    escola = dados[dados["codigo_seduc"] == str(codigo).strip()].copy()
    if escola.empty:
        st.info("SARESP 2025: escola não localizada com segurança pelo código SEDUC.")
        return
    st.caption("Fonte: SARESP 2025.xlsx · Notas por componente e ano/série. Não equivalem ao Farol SARESP 2026.")
    if escola.duplicated(["componente", "etapa"]).any():
        st.warning("Há registros repetidos por componente e etapa; exibidos sem consolidação automática.")
        gps_tabela_visual(escola[["componente", "etapa", "nota"]].rename(columns={"componente":"Componente", "etapa":"Ano/série", "nota":"Nota"}), notas=("Nota",))
    else:
        quadro = escola.pivot(index="componente", columns="etapa", values="nota").reset_index().rename(columns={"componente":"Componente"})
        gps_tabela_visual(quadro, notas=tuple(c for c in quadro.columns if c != "Componente"))

# --- CONFIGURAÇÃO DA PÁGINA ---
st.set_page_config(page_title="GPS — Guia Pedagógico Semanal", page_icon="🧭", layout="wide")

# ==============================================================================
# CONFIGURAÇÕES DA URE DE MIRACATU
# ==============================================================================
ID_PLANILHA_GOOGLE = "1v0SdvumxgFhoAH7W1gTJJ_TH50kKB2qa9QaB5ZQMHsU"
ID_AGENDA_SEDUC = "1wUt_4qcLgtQhlD6dZM4Ndae8aE0RLHYS-if84-F1zY8"
GID_AGENDA_SEDUC_EEC = "1592431035"
ID_PASTA_DRIVE_GPS = "1FlLFdnhzUZJeR6ujwN4LP8jldIsMSg8m"
URL_PASTA_DRIVE_GPS = f"https://drive.google.com/drive/folders/{ID_PASTA_DRIVE_GPS}?usp=sharing"

# Fontes documentais: IDs informados pela URE. Não alterar o Drive original.
PASTAS_FONTES_GPS = {
    "01 - Cadastro das Escolas": "1ACYYFNq7igDwWWm-wfG-OGb7qtTwxmWO",
    "02 - Avaliações": "10zb-l_xNYiCmVlgUjpNpGSHmvXfv_-dJ",
    "03 - Frequência Escolar": "1LbYPCLoFMTxqho5dgF0-c_TF-x_XowN9",
    "04 - Plataformas Digitais": "1SfLLugy9Ncxtit-oasqgiYUy7c6yX-h7",
}

@st.cache_data(ttl=300, show_spinner=False)
def inventariar_fonte_drive(folder_id, api_key):
    """Lista metadados recursivos, sem baixar PDFs nem classificar visitas.

    Uma chave de API só permite listar pastas acessíveis a ela; 403/404 são
    reportados explicitamente para não parecer que uma pasta está vazia.
    """
    if not api_key or "COLE_AQUI" in api_key:
        return [], "Chave de API não configurada."
    arquivos = []
    visitados = set()
    def visitar(fid, caminho, profundidade):
        if profundidade > 8 or fid in visitados:
            return
        visitados.add(fid)
        token = None
        while True:
            params = {"q": f"'{fid}' in parents and trashed = false",
                      "fields": "nextPageToken,files(id,name,mimeType,modifiedTime)",
                      "pageSize": "1000", "key": api_key}
            if token:
                params["pageToken"] = token
            url = "https://www.googleapis.com/drive/v3/files?" + urllib.parse.urlencode(params)
            try:
                with urllib.request.urlopen(url, timeout=15) as response:
                    dados = json.loads(response.read().decode("utf-8"))
            except Exception as exc:
                raise RuntimeError(f"Não foi possível listar {caminho or 'pasta principal'}: {exc}") from exc
            for item in dados.get("files", []):
                nome = item.get("name", "")
                if item.get("mimeType") == "application/vnd.google-apps.folder":
                    visitar(item["id"], f"{caminho}/{nome}".strip("/"), profundidade+1)
                else:
                    arquivos.append({"Pasta": caminho or "(raiz)", "Arquivo": nome,
                                     "Tipo": item.get("mimeType", ""),
                                     "Atualização": item.get("modifiedTime", "")})
            token = dados.get("nextPageToken")
            if not token:
                break
    try:
        visitar(folder_id, "", 0)
        return arquivos, None
    except Exception as exc:
        return arquivos, str(exc)


GOOGLE_DRIVE_API_KEY = st.secrets.get("GOOGLE_DRIVE_API_KEY", "COLE_AQUI_SUA_CHAVE_AIza...")
URL_GOOGLE_AGENDA_CEC = "COLE_AQUI_SEU_ENDERECO_SECRETO_ICAL.ics"
EMAIL_DISPARADOR = "seu.email.sistema@gmail.com"
SENHA_APP_GMAIL = "COLE_AQUI_AS_16_LETRAS_DO_GMAIL"
EMAIL_DIRIGENTE = "mir@educacao.sp.gov.br"
EMAIL_CEC = "mir.eec@educacao.sp.gov.br"

ESCOLAS_URE_MIRACATU = [
    "EE Alice Rodrigues Motta Professora",
    "EE Armando Goncalves Professor",
    "EE Bairro Do Engano",
    "EE Bairro Jaire",
    "EE Bairro Nova Itariri",
    "EE Bairro Pe Da Serra",
    "EE Bigua",
    "EE Clay Presgrave Do Amaral Engenheiro",
    "EE Clodonil Cardoso",
    "EE Dinora Rocha Professora",
    "EE Domingos Bauer Leite Poeta",
    "EE Elvira Silva Professora",
    "EE Itariri",
    "EE Jeremias Junior Coronel",
    "EE Joao Adorno Vassao",
    "EE Jofre Manoel Prefeito",
    "EE Jose Ermirio De Moraes Senador",
    "EE Jose Muniz Teixeira",
    "EE Judith Sant Ana Diegues Professora",
    "EE Maria Jose Morais De Carvalho Professora",
    "EE Oswaldo Florencio Professor",
    "EE Otaviano Soares Albuquerque",
    "EE Pedro Barros",
    "EE Raposo Tavares",
    "EE Santa Rita De Cassia",
    "EE Sebastiana Muniz Paiva",
    "EE Sylas Baltazar De Araujo Professor",
    "EE Tres Barras",
    "EE Ushisuke Miadaira",
    "EE Veiga Junior Professor"
]

DIAS_SEMANA_PT = {
    0: "SEGUNDA-FEIRA",
    1: "TERCA-FEIRA",
    2: "QUARTA-FEIRA",
    3: "QUINTA-FEIRA",
    4: "SEXTA-FEIRA",
    5: "SABADO",
    6: "DOMINGO"
}

DIAS_SEMANA_LABEL = {
    0: "Segunda-feira",
    1: "Terça-feira",
    2: "Quarta-feira",
    3: "Quinta-feira",
    4: "Sexta-feira",
    5: "Sábado",
    6: "Domingo"
}

def normalizar_texto(txt):
    if pd.isna(txt):
        return ""
    s = unicodedata.normalize("NFKD", str(txt)).encode("ASCII", "ignore").decode("ASCII")
    return s.strip().upper()

def mapear_pasta_chave(pasta_bruta):
    p = normalizar_texto(pasta_bruta)
    if "CONVIVA" in p:
        return "CONVIVA"
    if "MULTIPLICA" in p:
        return "MULTIPLICA"
    if "QUALIDADE" in p:
        return "QUALIDADE DA AULA"
    if "DESENVOLVIMENTO CURRICULAR" in p:
        return "DESENVOLVIMENTO CURRICULAR"
    if "RECOMPOSICAO" in p:
        return "RECOMPOSICAO"
    if "EDUCACAO ESPECIAL" in p:
        return "EDUCACAO ESPECIAL"
    if p in ["CEC", "AT"]:
        return p
    return p

# ==============================================================================
# MAPA DE ATUAÇÃO POR PASTA / ÁREA (COMPONENTES + PLATAFORMAS DIGITAIS)
# ==============================================================================
MAPA_ATUACAO_COMPONENTES_PLATAFORMAS = {
    "CIENCIAS DA NATUREZA": {
        "componentes": ["CIENCIAS", "BIOLOGIA", "FISICA", "QUIMICA", "INVESTIGACAO CIENTIFICA", "PRATICAS EXPERIMENTAIS"],
        "plataformas": ["ALURA", "PLATAFORMA DE CIENCIAS"]
    },
    "CIENCIAS HUMANAS": {
        "componentes": ["HISTORIA", "GEOGRAFIA", "SOCIOLOGIA", "FILOSOFIA", "ESTUDOS ORIENTADOS", "GEOPOLITICA"],
        "plataformas": ["PLATAFORMA HUMANAS"]
    },
    "MATEMATICA": {
        "componentes": ["MATEMATICA", "FUNDAMENTOS DE MATEMATICA", "EDUCACAO FINANCEIRA", "PENSAMENTO COMPUTACIONAL", "MATEMATICA BASICA"],
        "plataformas": ["KHAN ACADEMY", "MATIFIC", "ALURA"]
    },
    "LINGUA PORTUGUESA": {
        "componentes": ["LINGUA PORTUGUESA", "REDACAO E LEITURA", "FUNDAMENTOS DE LINGUA PORTUGUESA", "PRODUCAO DE TEXTO", "ORATORIA", "LEITURA"],
        "plataformas": ["LEIA SP", "REDACAO PAULISTA"]
    },
    "LINGUAGENS": {
        "componentes": ["LINGUA INGLESA", "INGLES", "EDUCACAO FISICA", "ARTE", "LINGUA ESTRANGEIRA"],
        "plataformas": ["SPEAK", "OPEN ENGLISH", "LEIA SP"]
    },
    "RECOMPOSICAO": {
        "componentes": ["LINGUA PORTUGUESA", "MATEMATICA", "REDACAO E LEITURA", "FUNDAMENTOS DE LINGUA PORTUGUESA", "FUNDAMENTOS DE MATEMATICA"],
        "plataformas": ["KHAN ACADEMY", "MATIFIC", "LEIA SP", "REDACAO PAULISTA"]
    }
}

def extrair_regras_config_pastas_sheets(df_pastas_raw, pasta_pec, componente_pec):
    """Lê na aba Config_Pastas do Sheets eventuais componentes e plataformas vinculados à subpasta do PEC."""
    if df_pastas_raw is None or df_pastas_raw.empty:
        return [], []
    p_norm = normalizar_texto(pasta_pec)
    c_norm = normalizar_texto(componente_pec)
    tokens_pec = [t.strip() for t in re.split(r"[,;/|-]", c_norm) if t.strip() and t.strip() not in ["TODOS", "GERAL"]]

    comps_sheets, plats_sheets = [], []
    todas_plats_conhecidas = ["KHAN ACADEMY", "MATIFIC", "SPEAK", "OPEN ENGLISH", "LEIA SP", "REDACAO PAULISTA", "ALURA", "PLATAFORMA DE CIENCIAS", "PLATAFORMA HUMANAS"]
    todos_comps_conhecidos = [c for v in MAPA_ATUACAO_COMPONENTES_PLATAFORMAS.values() for c in v["componentes"]]

    for _, row in df_pastas_raw.iterrows():
        linha_txt = normalizar_texto(" ".join([str(v) for v in row.values if pd.notna(v)]))
        if not linha_txt:
            continue
        match_pasta = (p_norm in linha_txt) or any(tok in linha_txt for tok in tokens_pec)
        if match_pasta and (not tokens_pec or any(tok in linha_txt for tok in tokens_pec)):
            for c_k in todos_comps_conhecidos:
                if c_k in linha_txt and c_k not in comps_sheets:
                    comps_sheets.append(c_k)
            for pl_k in todas_plats_conhecidas:
                if pl_k in linha_txt and pl_k not in plats_sheets:
                    plats_sheets.append(pl_k)
    return comps_sheets, plats_sheets

def obter_regras_atuacao_pec(pasta_pec, componente_pec, df_pastas_raw=None):
    p_norm = normalizar_texto(pasta_pec)
    c_norm = normalizar_texto(componente_pec)

    # CEC e AT têm visão global de todos os componentes e plataformas
    if p_norm in ["CEC", "AT"]:
        return None

    # Qualidade da Aula (QA): acompanha integralmente suas escolas atribuídas no Sheets,
    # com acesso a TODAS as plataformas digitais e componentes dessas escolas.
    if p_norm == "QUALIDADE DA AULA":
        return {"componentes": None, "plataformas": None}

    if p_norm == "RECOMPOSICAO":
        return MAPA_ATUACAO_COMPONENTES_PLATAFORMAS["RECOMPOSICAO"]

    # Desenvolvimento Curricular (e demais pastas específicas): filtra conforme pasta/componente do Sheets
    if c_norm in ["", "TODOS"]:
        return None

    tokens_comp = [t.strip() for t in re.split(r"[,;/|-]", c_norm) if t.strip()]
    comps_encontrados = list(dict.fromkeys(tokens_comp))
    plats_encontradas = []

    for chave_area, regras in MAPA_ATUACAO_COMPONENTES_PLATAFORMAS.items():
        if chave_area in c_norm or chave_area in p_norm or any(tok in chave_area or chave_area in tok for tok in tokens_comp):
            comps_encontrados.extend(regras["componentes"])
            plats_encontradas.extend(regras["plataformas"])
        elif any(comp in tok or tok in comp for tok in tokens_comp for comp in regras["componentes"]):
            comps_encontrados.extend(regras["componentes"])
            plats_encontradas.extend(regras["plataformas"])

    # Complementa com vínculos explícitos da aba Config_Pastas do Google Sheets
    comps_sh, plats_sh = extrair_regras_config_pastas_sheets(df_pastas_raw, pasta_pec, componente_pec)
    comps_encontrados.extend(comps_sh)
    plats_encontradas.extend(plats_sh)

    comps_unicos = list(dict.fromkeys([c for c in comps_encontrados if c]))
    plats_unicas = list(dict.fromkeys([p for p in plats_encontradas if p]))

    return {
        "componentes": comps_unicos if comps_unicos else [c_norm],
        "plataformas": plats_unicas
    }

def filtrar_indicadores_por_pec(df_ind, pasta_pec, componente_pec, escolas_pec=None, df_pastas_raw=None):
    if df_ind is None or df_ind.empty:
        return pd.DataFrame()
    df_f = df_ind.copy()
    p_norm = normalizar_texto(pasta_pec)

    # Qualidade da Aula: restringe ESTRITAMENTE às escolas de acompanhamento atribuídas ao PEC no Sheets
    if p_norm == "QUALIDADE DA AULA":
        esc_norm = [normalizar_texto(e) for e in (escolas_pec or []) if str(e).strip()]
        if not esc_norm:
            return pd.DataFrame(columns=df_f.columns)
        df_f = df_f[df_f["Escola"].apply(lambda x: any(e in normalizar_texto(x) or normalizar_texto(x) in e for e in esc_norm))]
    elif escolas_pec and "Escola" in df_f.columns:
        esc_norm = [normalizar_texto(e) for e in escolas_pec if str(e).strip()]
        if esc_norm:
            df_f = df_f[df_f["Escola"].apply(lambda x: any(e in normalizar_texto(x) or normalizar_texto(x) in e for e in esc_norm))]

    regras = obter_regras_atuacao_pec(pasta_pec, componente_pec, df_pastas_raw=df_pastas_raw)
    if regras is None:
        return df_f

    comps_alvo = regras.get("componentes")
    plats_alvo = regras.get("plataformas")

    def linha_pertence(row):
        tipo_reg = normalizar_texto(row.get("Tipo_Indicador", "AVALIACAO"))
        if tipo_reg == "FREQUENCIA":
            return True
        if tipo_reg == "PLATAFORMA":
            # Se plats_alvo for None (caso de Qualidade da Aula), libera TODAS as plataformas
            if plats_alvo is None:
                return True
            if not plats_alvo:
                return False
            plat = normalizar_texto(row.get("Subcategoria", "")) + " " + normalizar_texto(row.get("Plataforma_Critica", ""))
            return any(p in plat for p in plats_alvo)
        # Avaliações
        if comps_alvo is None:
            return True
        comp = normalizar_texto(row.get("Componente", ""))
        if comp in ["", "TODOS", "GERAL"]:
            return True
        return any(c in comp or comp in c for c in comps_alvo)

    return df_f[df_f.apply(linha_pertence, axis=1)].copy()

# ==============================================================================
# CONTROLE DE PRAZO: 2º DIA ÚTIL DO MÊS (PLANO DE TRABALHO)
# ==============================================================================
def obter_segundo_dia_util(ano, mes):
    feriados_sp = holidays.country_holidays("BR", subdiv="SP", years=[ano])
    dias_uteis = 0
    dia = 1
    while True:
        dt = date(ano, mes, dia)
        if dt.weekday() < 5 and dt not in feriados_sp:
            dias_uteis += 1
            if dias_uteis == 2:
                return dt
        dia += 1

def gps_formatar_datas_exibicao(tabela):
    """Formata datas somente na exibição; preserva os valores originais para cálculos."""
    exibicao = tabela.copy()
    for coluna in exibicao.columns:
        nome = str(coluna).strip().lower()
        if nome not in ("data", "data prevista", "data da visita", "data de visita", "data visita", "data envio", "data de envio", "data_ visita", "data_visita", "data_envio", "início", "fim") and not nome.startswith("data "):
            continue
        def converter(valor):
            if pd.isna(valor) or str(valor).strip() in ("", "-", "NaT", "None"):
                return "" if pd.isna(valor) else str(valor)
            if isinstance(valor, (pd.Timestamp, datetime, date)):
                return valor.strftime("%d/%m/%Y")
            texto = str(valor).strip()
            try:
                if len(texto) >= 10 and texto[4] == "-" and texto[7] == "-":
                    dt = pd.to_datetime(texto, errors="coerce")
                else:
                    dt = pd.to_datetime(texto, dayfirst=True, errors="coerce")
                return dt.strftime("%d/%m/%Y") if pd.notna(dt) else texto
            except (ValueError, TypeError, OverflowError):
                return texto
        exibicao[coluna] = exibicao[coluna].map(converter)
    return exibicao

def verificar_status_prazo_data(dt_envio, ano, mes):
    limite = obter_segundo_dia_util(ano, mes)
    if dt_envio is None:
        hoje = date.today()
        if hoje > limite:
            return f"ATRASADO (Prazo 2º dia útil: {limite.strftime('%d/%m/%Y')})"
        return f"AGUARDANDO ENVIO (Prazo até {limite.strftime('%d/%m/%Y')})"
    if dt_envio <= limite:
        return f"NO PRAZO (Enviado em {dt_envio.strftime('%d/%m/%Y')} | Limite: {limite.strftime('%d/%m/%Y')})"
    return f"FORA DO PRAZO (Enviado em {dt_envio.strftime('%d/%m/%Y')} | Limite: {limite.strftime('%d/%m/%Y')})"

# ==============================================================================
# CONVERSÃO DE PERCENTUAL + DETECÇÃO DE PROVA / PERÍODO / NÍVEL
# ==============================================================================
def converter_para_percentual(val):
    if pd.isna(val):
        return None
    s = str(val).replace("%", "").replace(",", ".").strip()
    if not s or s.lower() in ["nan", "none", "-", ""]:
        return None
    try:
        num = float(s)
        if 0.0 <= num <= 1.0001:
            return round(num * 100.0, 1)
        return round(num, 1)
    except Exception:
        return None

def formatar_pct_str(num):
    if num is None or pd.isna(num):
        return "-"
    return f"{num:.1f}%"

def classificar_farol_nivel(pct):
    if pct is None or pd.isna(pct):
        return "Sem Dado"
    if pct <= 40.0:
        return "🔴 Vermelho (Crítico / Abaixo do Básico)"
    elif pct <= 60.0:
        return "🟡 Amarelo (Atenção / Básico)"
    elif pct <= 80.0:
        return "🟢 Verde (Adequado)"
    else:
        return "🔵 Azul (Avançado)"

def identificar_nome_subpasta_especifica(caminho_pasta, tipo_categoria):
    """Extrai dinamicamente o nome da subpasta dentro de Avaliações, Plataformas ou Frequência no Drive."""
    if not caminho_pasta:
        return None
    partes = [p.strip() for p in caminho_pasta.split("/") if p.strip()]
    ignorar = {
        "INDICADORES", "DADOS", "PLANILHAS", "BASE", "URE MIRACATU", "GPS",
        "1 BIMESTRE", "2 BIMESTRE", "3 BIMESTRE", "1º BIMESTRE", "2º BIMESTRE", "3º BIMESTRE"
    }
    for idx, p in enumerate(partes):
        pn = normalizar_texto(p)
        if tipo_categoria == "AVALIACAO" and any(k in pn for k in ["AVALIAC", "PROVA"]):
            for sub_p in partes[idx + 1:]:
                sn = normalizar_texto(sub_p)
                if sn not in ignorar and not re.match(r"^[1-4]\s*[º°O]?\s*BIM", sn) and not any(normalizar_texto(e).replace("EE ", "") in sn for e in ESCOLAS_URE_MIRACATU):
                    return sub_p.strip()
        elif tipo_categoria == "PLATAFORMA" and "PLATAFORMA" in pn:
            for sub_p in partes[idx + 1:]:
                sn = normalizar_texto(sub_p)
                if sn not in ignorar and not re.match(r"^[1-4]\s*[º°O]?\s*BIM", sn) and not any(normalizar_texto(e).replace("EE ", "") in sn for e in ESCOLAS_URE_MIRACATU):
                    return sub_p.strip()
        elif tipo_categoria == "FREQUENCIA" and "FREQUENCIA" in pn:
            for sub_p in partes[idx + 1:]:
                sn = normalizar_texto(sub_p)
                if sn not in ignorar and not any(normalizar_texto(e).replace("EE ", "") in sn for e in ESCOLAS_URE_MIRACATU):
                    return sub_p.strip()
    return None

def detectar_classificacao_arquivo(nome_arquivo, caminho_pasta=""):
    ref = normalizar_texto(f"{caminho_pasta} {nome_arquivo}")
    ref_pasta = normalizar_texto(caminho_pasta)

    if "FREQUENCIA" in ref_pasta or "FREQUENCIA" in ref:
        tipo = "FREQUENCIA"
    elif "PLATAFORMA" in ref_pasta or any(k in ref for k in ["PLATAFORMA", "KHAN", "MATIFIC", "SPEAK", "OPEN ENGLISH", "LEIA SP", "REDACAO", "ALURA"]):
        tipo = "PLATAFORMA"
    else:
        tipo = "AVALIACAO"

    subpasta_dir = identificar_nome_subpasta_especifica(caminho_pasta, tipo)

    if tipo == "PLATAFORMA":
        if "KHAN" in ref:
            sub = "Khan Academy"
        elif "MATIFIC" in ref:
            sub = "Matific"
        elif "SPEAK" in ref:
            sub = "Speak"
        elif "OPEN" in ref:
            sub = "Open English"
        elif "LEIA" in ref:
            sub = "Leia SP"
        elif "REDACAO" in ref:
            sub = "Redação Paulista"
        elif "ALURA" in ref:
            sub = "Alura"
        elif subpasta_dir:
            sub = subpasta_dir
        else:
            sub = "Outras Plataformas"
    elif tipo == "FREQUENCIA":
        sub = subpasta_dir if subpasta_dir else "Frequência Escolar"
    else:
        if "PAULISTA" in ref or re.search(r"\bPP\b", ref):
            sub = "Prova Paulista"
        elif "SARESP" in ref:
            sub = "SARESP"
        elif "SAEB" in ref:
            sub = "SAEB"
        elif "ENEM" in ref:
            sub = "ENEM"
        elif "DIAGNOSTICA" in ref or "ENTRADA" in ref:
            sub = "Avaliação Diagnóstica"
        elif subpasta_dir:
            sub = subpasta_dir
        else:
            sub = "Outras Avaliações"

    # Prova Paulista possui apenas 1º, 2º e 3º Bimestres (não existe 4º Bimestre)
    max_bim = 3 if sub == "Prova Paulista" else 4
    m_bim = re.search(r"([1-4])\s*[º°O]?\s*(?:BIM|B\b)", ref)
    m_ano = re.search(r"\b(202[3-9])\b", ref)
    m_sem = re.search(r"SEM(?:ANA)?\s*([0-9]{1,2})", ref)
    if m_bim and int(m_bim.group(1)) <= max_bim:
        periodo = f"{m_bim.group(1)}º Bimestre" + (f" ({m_ano.group(1)})" if m_ano else "")
    elif m_ano:
        periodo = f"Ano {m_ano.group(1)}"
    elif m_sem:
        periodo = f"Semana {m_sem.group(1)}"
    elif subpasta_dir and tipo == "FREQUENCIA":
        periodo = subpasta_dir
    else:
        periodo = "Geral / Período Atual"

    escola_pasta = None
    for esc in ESCOLAS_URE_MIRACATU:
        if normalizar_texto(esc) in ref or normalizar_texto(esc).replace("EE ", "") in ref:
            escola_pasta = esc
            break

    return tipo, sub, periodo, escola_pasta

MAPA_SIGLAS_BI = {
    "MAT": "Matematica",
    "PORT": "Lingua Portuguesa",
    "ING": "Lingua Inglesa",
    "HIST": "Historia",
    "GEO": "Geografia",
    "CIE": "Ciencias",
    "FILO": "Filosofia",
    "SOC": "Sociologia",
    "BIO": "Biologia",
    "FIS": "Fisica",
    "QUI": "Quimica",
    "FIN": "Educacao Financeira",
    "RED": "Redacao e Leitura",
    "EDF": "Educacao Fisica",
    "ART": "Arte",
    "TEC": "Tecnologia"
}

def limpar_nome_escola_bi(nome_bruto):
    s = str(nome_bruto).strip()
    if " - " in s and s.split(" - ")[-1].strip().isdigit():
        s = " - ".join(s.split(" - ")[:-1]).strip()
    s_title = s.title()
    return s_title if s_title.upper().startswith("EE ") else f"EE {s_title}"

def corresponder_escola_oficial(nome_bruto):
    norm_b = normalizar_texto(limpar_nome_escola_bi(nome_bruto)).replace("EE ", "")
    for esc in ESCOLAS_URE_MIRACATU:
        norm_o = normalizar_texto(esc).replace("EE ", "")
        if norm_b == norm_o or norm_b in norm_o or norm_o in norm_b:
            return esc
    return limpar_nome_escola_bi(nome_bruto)

# ==============================================================================
# TRADUTOR DE PLANILHA DE ATPC POR ESCOLA (DIA DA SEMANA + HORÁRIO + ÁREA)
# ==============================================================================
def formatar_valor_hora_atpc(val):
    if val is None or pd.isna(val):
        return ""
    if hasattr(val, "strftime"):
        return val.strftime("%H:%M")
    s = str(val).strip()
    s = re.sub(r"(\d{1,2}:\d{2}):\d{2}", r"\1", s)
    return s

def detectar_dias_semana_texto(texto_norm):
    dias = []
    if "SEG" in texto_norm or "2A" in texto_norm:
        dias.append(0)
    if "TER" in texto_norm or "3A" in texto_norm:
        dias.append(1)
    if "QUA" in texto_norm or "4A" in texto_norm:
        dias.append(2)
    if "QUI" in texto_norm or "5A" in texto_norm:
        dias.append(3)
    if "SEX" in texto_norm or "6A" in texto_norm:
        dias.append(4)
    if "SAB" in texto_norm:
        dias.append(5)
    return dias

def padronizar_planilha_atpc(df_raw):
    """
    Lê planilhas de ATPC do Google Drive ou Google Sheets contendo Escola, Dia da Semana, Horário e Área/Componente.
    Suporta tanto formato em linhas (Escola | Dia | Horário | Área) quanto formato matriz (Escola | Segunda | Terça | ...).
    Retorna DataFrame padronizado com: Escola, Dia_Semana_Num (0=Seg..6=Dom), Dia_Semana_Str, Horario, Area_Componente.
    """
    if df_raw is None or df_raw.empty:
        return pd.DataFrame()

    cols_norm = {normalizar_texto(c): c for c in df_raw.columns}
    # Evita confundir planilhas de proficiência BI ou frequência com planilhas de ATPC
    if any(k in MAPA_SIGLAS_BI for k in cols_norm):
        return pd.DataFrame()
    if any(any(x in k for x in ["PROFICIENCIA", "ACERTO", "FREQUENCIA", "ENGAJAMENTO"]) for k in cols_norm):
        return pd.DataFrame()

    col_esc = next((v for k, v in cols_norm.items() if any(x in k for x in ["ESCOLA", "UNIDADE", "UE"])), None)
    if not col_esc:
        return pd.DataFrame()

    col_dia = next((v for k, v in cols_norm.items() if any(x in k for x in ["DIA", "SEMANA", "ATPC"]) and not detectar_dias_semana_texto(k)), None)
    col_hor = next((v for k, v in cols_norm.items() if any(x in k for x in ["HORA", "HORARIO", "TURNO", "PERIODO"])), None)
    col_ini = next((v for k, v in cols_norm.items() if "INICIO" in k), None)
    col_fim = next((v for k, v in cols_norm.items() if "TERMINO" in k or "FIM" in k), None)
    col_area = next((v for k, v in cols_norm.items() if any(x in k for x in ["AREA", "COMPONENTE", "DISCIPLINA", "SEGMENTO"])), None)

    # Verifica se existe formato matriz onde os cabeçalhos das colunas são os dias da semana (Segunda, Terça, Quarta, Quinta, Sexta)
    cols_dias_matriz = {}
    for k, v in cols_norm.items():
        if v == col_esc:
            continue
        dias_col = detectar_dias_semana_texto(k)
        if len(dias_col) == 1:
            cols_dias_matriz[v] = dias_col[0]

    registros = []

    if col_dia:
        for _, row in df_raw.iterrows():
            esc_raw = str(row[col_esc]).strip() if pd.notna(row[col_esc]) else ""
            dia_raw = normalizar_texto(row[col_dia]) if pd.notna(row[col_dia]) else ""
            if not esc_raw or not dia_raw or esc_raw.lower() in ["nan", "none", "total"]:
                continue

            escola_of = corresponder_escola_oficial(esc_raw)

            if col_ini and col_fim and pd.notna(row[col_ini]) and pd.notna(row[col_fim]):
                h_i = formatar_valor_hora_atpc(row[col_ini])
                h_f = formatar_valor_hora_atpc(row[col_fim])
                horario_str = f"{h_i} às {h_f}" if h_i and h_f else "Horário ATPC"
            elif col_hor and pd.notna(row[col_hor]):
                horario_str = formatar_valor_hora_atpc(row[col_hor]) or "Horário ATPC"
            else:
                horario_str = "Horário ATPC"

            area_str = str(row[col_area]).strip() if col_area and pd.notna(row[col_area]) and str(row[col_area]).strip().lower() not in ["nan", "none", ""] else "Geral / Todas as Áreas"

            for d_num in detectar_dias_semana_texto(dia_raw):
                registros.append({
                    "Escola": escola_of,
                    "Dia_Semana_Num": d_num,
                    "Dia_Semana_Str": DIAS_SEMANA_LABEL[d_num],
                    "Horario": horario_str,
                    "Area_Componente": area_str
                })
    elif cols_dias_matriz:
        for _, row in df_raw.iterrows():
            esc_raw = str(row[col_esc]).strip() if pd.notna(row[col_esc]) else ""
            if not esc_raw or esc_raw.lower() in ["nan", "none", "total"]:
                continue
            escola_of = corresponder_escola_oficial(esc_raw)
            area_base = str(row[col_area]).strip() if col_area and pd.notna(row[col_area]) and str(row[col_area]).strip().lower() not in ["nan", "none", ""] else "Geral / Todas as Áreas"
            for col_orig, d_num in cols_dias_matriz.items():
                val_cel = formatar_valor_hora_atpc(row[col_orig])
                if not val_cel or val_cel.lower() in ["nan", "none", "-", "nao", "não"]:
                    continue
                registros.append({
                    "Escola": escola_of,
                    "Dia_Semana_Num": d_num,
                    "Dia_Semana_Str": DIAS_SEMANA_LABEL[d_num],
                    "Horario": val_cel,
                    "Area_Componente": area_base
                })

    return pd.DataFrame(registros).drop_duplicates() if registros else pd.DataFrame()

def obter_atpcs_escola(df_atpc, escola_alvo, area_pec="Todos"):
    if df_atpc is None or df_atpc.empty or not escola_alvo:
        return pd.DataFrame()
    esc_norm = normalizar_texto(escola_alvo)
    sub = df_atpc[df_atpc["Escola"].apply(lambda x: esc_norm in normalizar_texto(x) or normalizar_texto(x) in esc_norm)].copy()
    if sub.empty:
        return sub
    # Se houver filtro de área e existirem linhas específicas, prioriza as da área ou Gerais
    if area_pec and normalizar_texto(area_pec) not in ["", "TODOS", "CEC", "AT"]:
        a_norm = normalizar_texto(area_pec)
        match_area = sub[sub["Area_Componente"].apply(lambda x: a_norm in normalizar_texto(x) or normalizar_texto(x) in a_norm or "GERAL" in normalizar_texto(x) or "TODAS" in normalizar_texto(x))]
        if not match_area.empty:
            return match_area
    return sub

def sugerir_datas_atpc_no_mes(ano, mes, df_atpc_escola, dias_bloqueados_set=None):
    """Retorna lista de dicionários com datas do mês em que ocorre ATPC na escola selecionada (excluindo feriados/bloqueios)."""
    if df_atpc_escola is None or df_atpc_escola.empty:
        return []
    feriados_sp = holidays.country_holidays("BR", subdiv="SP", years=[ano])
    dias_bloqueados_set = dias_bloqueados_set or set()
    _, num_dias = calendar.monthrange(ano, mes)

    sugestoes = []
    for dia in range(1, num_dias + 1):
        dt = date(ano, mes, dia)
        if dt in feriados_sp or dt in FERIADOS_EEC or dt in dias_bloqueados_set:
            continue
        matches = df_atpc_escola[df_atpc_escola["Dia_Semana_Num"] == dt.weekday()]
        for _, m in matches.iterrows():
            sugestoes.append({
                "data": dt,
                "data_str": dt.strftime("%d/%m/%Y"),
                "dia_semana": m["Dia_Semana_Str"],
                "horario": m["Horario"],
                "area": m["Area_Componente"]
            })
    return sugestoes

# ==============================================================================
# TRADUTOR INTELIGENTE DE PLANILHAS DE INDICADORES (ESCOLA -> TURMA -> ESTUDANTE)
# ==============================================================================
def padronizar_planilha_bruta(df_raw, nome_arquivo="", pasta_origem=""):
    if df_raw is None or df_raw.empty:
        return pd.DataFrame()

    tipo_ind, subcategoria, periodo_ref, escola_detectada_path = detectar_classificacao_arquivo(nome_arquivo, pasta_origem)
    cols_norm = {normalizar_texto(c): c for c in df_raw.columns}
    siglas_presentes = [c_orig for c_n, c_orig in cols_norm.items() if c_n in MAPA_SIGLAS_BI]

    escola_rodape = None
    turma_rodape = None
    for val in df_raw.iloc[:, 0].dropna().astype(str):
        if "FILTROS APLICADOS" in normalizar_texto(val):
            if "NM_ESCOLA" in val:
                trecho = val.split("NM_ESCOLA")[1]
                for sep in [" é ", " = "]:
                    if sep in trecho:
                        escola_rodape = corresponder_escola_oficial(trecho.split(sep)[1].split("CD_DIRETORIA")[0].split("NM_TURMA")[0].strip())
                        break
            if "NM_TURMA" in val:
                trecho_t = val.split("NM_TURMA")[1]
                for sep in [" é ", " = "]:
                    if sep in trecho_t:
                        turma_rodape = trecho_t.split(sep)[1].split("NM_ESCOLA")[0].split("CD_DIRETORIA")[0].strip()
                        break

    escola_padrao = escola_rodape or escola_detectada_path or "Geral URE Miracatu"
    col_prof = next((c_orig for c_n, c_orig in cols_norm.items() if any(k in c_n for k in ["PROFESSOR", "DOCENTE"])), None)
    col_recomp = next((c_orig for c_n, c_orig in cols_norm.items() if "RECOMPOSICAO" in c_n), None)
    col_per_row = next((c_orig for c_n, c_orig in cols_norm.items() if any(k in c_n for k in ["BIMESTRE", "PERIODO", "EDICAO"])), None)
    col_sub_row = next((c_orig for c_n, c_orig in cols_norm.items() if any(k in c_n for k in ["AVALIACAO", "PROVA", "PLATAFORMA", "INDICADOR"])), None)

    if siglas_presentes:
        col_escola = next((c_orig for c_n, c_orig in cols_norm.items() if "EXPORT ESCOLA" in c_n or c_n == "ESCOLA" or c_n == "NM_ESCOLA"), None)
        col_turma = next((c_orig for c_n, c_orig in cols_norm.items() if "EXPORT TURMA" in c_n or c_n == "TURMA" or c_n == "NM_TURMA"), None)
        col_aluno = next((c_orig for c_n, c_orig in cols_norm.items() if any(k in c_n for k in ["ALUNO", "ESTUDANTE", "NOME", "RA"]) and "TOTAL" not in c_n and "PROFESSOR" not in c_n), None)
        col_part = next((c_orig for c_n, c_orig in cols_norm.items() if "PARTICIPACAO" in c_n or "FREQ" in c_n), None)
        col_total_al = next((c_orig for c_n, c_orig in cols_norm.items() if "TOTAL ALUNO" in c_n or "ESTUDANTE" == c_n), None)

        registros = []
        for _, row in df_raw.iterrows():
            valores_linha_str = " ".join([str(v) for v in row.values if pd.notna(v)])
            if not valores_linha_str.strip() or "Filtros aplicados" in valores_linha_str:
                continue

            val_esc = str(row[col_escola]).strip() if col_escola and pd.notna(row[col_escola]) else ""
            val_tur = str(row[col_turma]).strip() if col_turma and pd.notna(row[col_turma]) else ""
            val_alu = str(row[col_aluno]).strip() if col_aluno and pd.notna(row[col_aluno]) else ""
            val_prof = str(row[col_prof]).strip() if col_prof and pd.notna(row[col_prof]) else ""
            val_rec = normalizar_texto(row[col_recomp]) in ["SIM", "TRUE", "1", "S", "X"] if col_recomp else False

            if any(x.lower() in ["total", "none", "nan"] for x in [val_esc, val_tur, val_alu] if x):
                continue

            if col_aluno and val_alu:
                nivel_gran = "ESTUDANTE"
                escola_row = corresponder_escola_oficial(val_esc) if val_esc else escola_padrao
                turma_row = val_tur if val_tur else (turma_rodape or "Turma Geral")
                estudante_row = val_alu
            elif col_turma and val_tur:
                nivel_gran = "TURMA"
                escola_row = corresponder_escola_oficial(val_esc) if val_esc else escola_padrao
                turma_row = val_tur
                qtd_al = str(row[col_total_al]).strip() if col_total_al and pd.notna(row[col_total_al]) else "-"
                estudante_row = f"Consolidado Turma ({qtd_al} alunos)"
            elif col_escola and val_esc:
                nivel_gran = "ESCOLA"
                escola_row = corresponder_escola_oficial(val_esc)
                turma_row = "Consolidado da Escola"
                estudante_row = "Consolidado Escola"
            else:
                continue

            part_pct = converter_para_percentual(row[col_part]) if col_part else None

            for col_sigla in siglas_presentes:
                acerto_pct = converter_para_percentual(row[col_sigla])
                if acerto_pct is None:
                    continue
                comp_nome = MAPA_SIGLAS_BI[normalizar_texto(col_sigla)]
                registros.append({
                    "Tipo_Indicador": tipo_ind,
                    "Subcategoria": (str(row[col_sub_row]).strip() if col_sub_row and pd.notna(row[col_sub_row]) and str(row[col_sub_row]).strip() else subcategoria),
                    "Periodo": (str(row[col_per_row]).strip() if col_per_row and pd.notna(row[col_per_row]) and str(row[col_per_row]).strip() else periodo_ref),
                    "Nivel_Granularidade": nivel_gran,
                    "Escola": escola_row,
                    "Turma": turma_row,
                    "Estudante": estudante_row,
                    "Professor": val_prof,
                    "Recomposicao": val_rec,
                    "Componente": comp_nome,
                    "Proficiencia_Pct": acerto_pct,
                    "Participacao_Pct": part_pct,
                    "Nivel": classificar_farol_nivel(acerto_pct)
                })
        return pd.DataFrame(registros)

    col_esc = next((c_orig for c_n, c_orig in cols_norm.items() if any(k in c_n for k in ["ESCOLA", "UNIDADE", "UE"])), None)
    col_tur = next((c_orig for c_n, c_orig in cols_norm.items() if any(k in c_n for k in ["TURMA", "SERIE", "ANO"])), None)
    col_alu = next((c_orig for c_n, c_orig in cols_norm.items() if any(k in c_n for k in ["ALUNO", "ESTUDANTE", "DISCENTE", "NOME"]) and "TOTAL" not in c_n and "PROFESSOR" not in c_n), None)
    col_comp = next((c_orig for c_n, c_orig in cols_norm.items() if any(k in c_n for k in ["COMPONENTE", "DISCIPLINA", "AREA"])), None)
    col_val = next((c_orig for c_n, c_orig in cols_norm.items() if any(k in c_n for k in ["FREQ", "USO", "ENGAJAMENTO", "TAXA", "ACERTO", "MEDIA", "NOTA", "PERCENTUAL", "PROFICIENCIA", "CONCLUSAO", "ATIVIDADE"])), None)

    registros_b = []
    for _, row in df_raw.iterrows():
        valores_linha_str = " ".join([str(v) for v in row.values if pd.notna(v)])
        if not valores_linha_str.strip() or "Filtros aplicados" in valores_linha_str:
            continue

        val_esc = str(row[col_esc]).strip() if col_esc and pd.notna(row[col_esc]) else ""
        val_tur = str(row[col_tur]).strip() if col_tur and pd.notna(row[col_tur]) else ""
        val_alu = str(row[col_alu]).strip() if col_alu and pd.notna(row[col_alu]) else ""
        val_prof = str(row[col_prof]).strip() if col_prof and pd.notna(row[col_prof]) else ""
        val_rec = normalizar_texto(row[col_recomp]) in ["SIM", "TRUE", "1", "S", "X"] if col_recomp else False

        if any(x.lower() in ["total", "none", "nan"] for x in [val_esc, val_tur, val_alu] if x):
            continue

        if col_alu and val_alu:
            nivel_gran = "ESTUDANTE"
            escola_row = corresponder_escola_oficial(val_esc) if val_esc else escola_padrao
            turma_row = val_tur if val_tur else (turma_rodape or "Turma Geral")
            estudante_row = val_alu
        elif col_tur and val_tur:
            nivel_gran = "TURMA"
            escola_row = corresponder_escola_oficial(val_esc) if val_esc else escola_padrao
            turma_row = val_tur
            estudante_row = "Consolidado Turma"
        elif col_esc and val_esc:
            nivel_gran = "ESCOLA"
            escola_row = corresponder_escola_oficial(val_esc)
            turma_row = "Consolidado da Escola"
            estudante_row = "Consolidado Escola"
        else:
            continue

        val_pct = converter_para_percentual(row[col_val]) if col_val else None
        if val_pct is None:
            continue

        comp_row = str(row[col_comp]).strip() if col_comp and pd.notna(row[col_comp]) else ("Frequência" if tipo_ind == "FREQUENCIA" else subcategoria)
        registros_b.append({
            "Tipo_Indicador": tipo_ind,
            "Subcategoria": (str(row[col_sub_row]).strip() if col_sub_row and pd.notna(row[col_sub_row]) and str(row[col_sub_row]).strip() else subcategoria),
            "Periodo": (str(row[col_per_row]).strip() if col_per_row and pd.notna(row[col_per_row]) and str(row[col_per_row]).strip() else periodo_ref),
            "Nivel_Granularidade": nivel_gran,
            "Escola": escola_row,
            "Turma": turma_row,
            "Estudante": estudante_row,
            "Professor": val_prof,
            "Recomposicao": val_rec,
            "Componente": comp_row,
            "Proficiencia_Pct": val_pct,
            "Participacao_Pct": val_pct if tipo_ind == "FREQUENCIA" else None,
            "Nivel": classificar_farol_nivel(val_pct)
        })

    return pd.DataFrame(registros_b)

# ==============================================================================
# DETECÇÃO AUTOMÁTICA DA PROVA PAULISTA MAIS ATUAL DO PERÍODO (1º A 3º BIMESTRE)
# ==============================================================================
def obter_max_bimestre_prova_paulista_por_mes(mes_ref):
    """Prova Paulista ocorre até o 3º Bimestre (não existe 4º Bimestre)."""
    if mes_ref is None:
        return 3
    m = int(mes_ref)
    if m <= 5:
        return 1
    elif m <= 8:
        return 2
    else:
        return 3

def obter_edicao_mais_atual_prova_paulista(df_ind, ano_ref=None, mes_ref=None):
    """
    Identifica automaticamente a edição mais atual da Prova Paulista disponível
    para o período em que o plano ou a pesquisa está sendo realizado (1º, 2º ou 3º Bimestre).
    Retorna (bimestre_num, rotulo_edicao).
    """
    max_bim_periodo = obter_max_bimestre_prova_paulista_por_mes(mes_ref)
    if df_ind is None or df_ind.empty:
        return max_bim_periodo, f"{max_bim_periodo}º Bimestre"

    df_pp = df_ind[df_ind["Subcategoria"].apply(lambda x: "PAULISTA" in normalizar_texto(x))].copy()
    if df_pp.empty:
        return max_bim_periodo, f"{max_bim_periodo}º Bimestre"

    candidatos = []
    for per_val in df_pp["Periodo"].dropna().unique():
        p_norm = normalizar_texto(per_val)
        m_b = re.search(r"([1-3])\s*[º°O]?\s*BIM", p_norm)
        m_a = re.search(r"\b(202[3-9])\b", p_norm)
        b_num = int(m_b.group(1)) if m_b else 0
        a_num = int(m_a.group(1)) if m_a else (int(ano_ref) if ano_ref else date.today().year)
        if b_num in [1, 2, 3]:
            candidatos.append((a_num, b_num, str(per_val).strip()))

    if not candidatos:
        return max_bim_periodo, f"{max_bim_periodo}º Bimestre"

    if ano_ref:
        cands_ano = [c for c in candidatos if c[0] == int(ano_ref)]
        if cands_ano:
            candidatos = cands_ano

    cands_validos = [c for c in candidatos if c[1] <= max_bim_periodo]
    escolhido = max(cands_validos, key=lambda x: (x[0], x[1])) if cands_validos else max(candidatos, key=lambda x: (x[0], x[1]))
    return escolhido[1], escolhido[2]

def filtrar_prova_paulista_mais_atual(df_ind, ano_ref=None, mes_ref=None):
    if df_ind is None or df_ind.empty:
        return pd.DataFrame(), "3º Bimestre"
    df_pp = df_ind[df_ind["Subcategoria"].apply(lambda x: "PAULISTA" in normalizar_texto(x))].copy()
    if df_pp.empty:
        _, rot = obter_edicao_mais_atual_prova_paulista(df_ind, ano_ref, mes_ref)
        return df_pp, rot

    bim_alvo, rot_alvo = obter_edicao_mais_atual_prova_paulista(df_ind, ano_ref, mes_ref)
    df_pp_bim = df_pp[df_pp["Periodo"].apply(lambda x: bool(re.search(rf"\b{bim_alvo}\s*[º°O]?\s*BIM", normalizar_texto(x))))]
    if not df_pp_bim.empty:
        if ano_ref:
            df_pp_ano = df_pp_bim[df_pp_bim["Periodo"].astype(str).str.contains(str(ano_ref), na=False)]
            if not df_pp_ano.empty:
                return df_pp_ano, rot_alvo
        return df_pp_bim, rot_alvo
    return df_pp, rot_alvo

# ==============================================================================
# MOTOR DE PRIORIZAÇÃO PÓS-FILTRO POR INDICADOR
# ==============================================================================
def construir_opcoes_criterio_prioridade(df_ind, ano_ref=None, mes_ref=None):
    _, rot_pp_atual = obter_edicao_mais_atual_prova_paulista(df_ind, ano_ref=ano_ref, mes_ref=mes_ref)
    opcoes = {
        "TODOS": "Todos os Indicadores (Análise Multi-Indicador Consolidada)",
        "PP_ATUAL": f"Prova Paulista — Edição Atual ({rot_pp_atual})",
        "FREQUENCIA": "Frequência Escolar",
        "PLATAFORMA": "Plataformas Digitais (Todas)"
    }
    if df_ind is not None and not df_ind.empty:
        # Adiciona dinamicamente outras avaliações encontradas nas subpastas (SARESP, SAEB, ENEM, Diagnóstica, etc.)
        avals_presentes = sorted([
            s for s in df_ind[df_ind["Tipo_Indicador"] == "AVALIACAO"]["Subcategoria"].dropna().unique().tolist()
            if "PAULISTA" not in normalizar_texto(s) and s != "Outras Avaliações"
        ])
        for av_nome in avals_presentes:
            opcoes[f"AVAL::{av_nome}"] = f"Avaliação — {av_nome}"

        # Adiciona dinamicamente todas as plataformas encontradas nas subpastas
        plats_presentes = sorted([
            s for s in df_ind[df_ind["Tipo_Indicador"] == "PLATAFORMA"]["Subcategoria"].dropna().unique().tolist()
            if s != "Outras Plataformas"
        ])
        for pl_nome in plats_presentes:
            opcoes[f"PLAT::{pl_nome}"] = f"Plataforma — {pl_nome}"
    return opcoes

def filtrar_base_por_criterio_prioridade(df_ind, criterio_chave, ano_ref=None, mes_ref=None):
    if df_ind is None or df_ind.empty:
        return pd.DataFrame()
    df_b = df_ind.copy()

    if criterio_chave == "TODOS":
        return df_b
    elif criterio_chave == "PP_ATUAL":
        df_pp_atual, _ = filtrar_prova_paulista_mais_atual(df_b, ano_ref=ano_ref, mes_ref=mes_ref)
        return df_pp_atual
    elif criterio_chave == "FREQUENCIA":
        return df_b[df_b["Tipo_Indicador"] == "FREQUENCIA"]
    elif criterio_chave == "PLATAFORMA":
        return df_b[df_b["Tipo_Indicador"] == "PLATAFORMA"]
    elif criterio_chave.startswith("AVAL::"):
        nome_av = normalizar_texto(criterio_chave.split("::", 1)[1])
        return df_b[(df_b["Tipo_Indicador"] == "AVALIACAO") & (df_b["Subcategoria"].apply(lambda x: nome_av in normalizar_texto(x)))]
    elif criterio_chave.startswith("PLAT::"):
        nome_plat = normalizar_texto(criterio_chave.split("::", 1)[1])
        return df_b[(df_b["Tipo_Indicador"] == "PLATAFORMA") & (df_b["Subcategoria"].apply(lambda x: nome_plat in normalizar_texto(x)))]
    return df_b

def calcular_metricas_por_escola_pos_filtro(df_filtrado, criterio_chave, nome_crit_label=""):
    if df_filtrado is None or df_filtrado.empty:
        return pd.DataFrame(columns=["Escola", "Indicador_Medio_Pct", "Indice_Criticidade_Pct", "Detalhe_Indicador", "Farol"])

    df_esc = df_filtrado[df_filtrado["Nivel_Granularidade"] == "ESCOLA"]
    if df_esc.empty:
        df_esc = df_filtrado

    if criterio_chave == "TODOS":
        linhas_multi = []
        for esc, grp_e in df_esc.groupby("Escola"):
            partes_resumo = []
            medias_dim = []
            for tipo_d, rot_d in [("AVALIACAO", "Avaliações"), ("PLATAFORMA", "Plataformas"), ("FREQUENCIA", "Frequência")]:
                sub_d = grp_e[grp_e["Tipo_Indicador"] == tipo_d]
                if not sub_d.empty:
                    m_d = round(sub_d["Proficiencia_Pct"].mean(), 1)
                    medias_dim.append(m_d)
                    partes_resumo.append(f"{rot_d}: {m_d:.1f}%")
            if medias_dim:
                media_composta = round(float(np.mean(medias_dim)), 1)
                linhas_multi.append({
                    "Escola": esc,
                    "Indicador_Medio_Pct": media_composta,
                    "Indice_Criticidade_Pct": round(100.0 - media_composta, 1),
                    "Detalhe_Indicador": " | ".join(partes_resumo),
                    "Farol": classificar_farol_nivel(media_composta)
                })
        return pd.DataFrame(linhas_multi)

    grp = df_esc.groupby("Escola", as_index=False).agg(
        Indicador_Medio_Pct=("Proficiencia_Pct", "mean")
    )
    grp["Indicador_Medio_Pct"] = grp["Indicador_Medio_Pct"].round(1)
    grp["Indice_Criticidade_Pct"] = (100.0 - grp["Indicador_Medio_Pct"]).round(1)
    rot_uso = nome_crit_label or criterio_chave.replace("PLAT::", "Plataforma: ").replace("AVAL::", "Avaliação: ")
    grp["Detalhe_Indicador"] = grp["Indicador_Medio_Pct"].apply(lambda v: f"{rot_uso}: {v:.1f}%")
    grp["Farol"] = grp["Indicador_Medio_Pct"].apply(classificar_farol_nivel)
    return grp

def obter_ranking_escolas_prioritarias(
    df_ind,
    pasta_pec,
    escolas_delimitadas,
    criterio_chave="TODOS",
    df_recomp_sheets=None,
    ano_ref=None,
    mes_ref=None,
    nome_crit_label="",
    componente_filtro="Todos os Componentes"
):
    # Recomposição com lista pré-estabelecida quando o filtro geral "TODOS" está ativo
    if pasta_pec == "RECOMPOSICAO" and criterio_chave == "TODOS" and componente_filtro == "Todos os Componentes" and df_recomp_sheets is not None and not df_recomp_sheets.empty:
        cols_r = {normalizar_texto(c): c for c in df_recomp_sheets.columns}
        col_esc_r = next((v for k, v in cols_r.items() if "ESCOLA" in k or "UNIDADE" in k), None)
        if col_esc_r:
            df_r_clean = df_recomp_sheets.dropna(subset=[col_esc_r]).copy()
            df_r_clean["Escola_Oficial"] = df_r_clean[col_esc_r].apply(corresponder_escola_oficial)
            contagem = df_r_clean.groupby("Escola_Oficial").size().reset_index(name="Qtd_Estudantes_Recomposicao")
            contagem = contagem.sort_values(by="Qtd_Estudantes_Recomposicao", ascending=False).head(30).reset_index(drop=True)
            contagem.insert(0, "Prioridade", [f"{i+1}º" for i in range(len(contagem))])
            contagem["Detalhe_Indicador"] = contagem["Qtd_Estudantes_Recomposicao"].apply(lambda q: f"{q} estudantes em Recomposição")
            contagem["Farol"] = "Lista Prioritária Recomposição"
            return contagem.rename(columns={"Escola_Oficial": "Escola"})

    df_filtrado = filtrar_base_por_criterio_prioridade(df_ind, criterio_chave, ano_ref=ano_ref, mes_ref=mes_ref)

    if componente_filtro and componente_filtro != "Todos os Componentes" and not df_filtrado.empty:
        comp_f_norm = normalizar_texto(componente_filtro)
        df_filtrado = df_filtrado[
            df_filtrado["Componente"].apply(
                lambda x: normalizar_texto(x) == comp_f_norm or comp_f_norm in normalizar_texto(x)
            )
        ]

    rot_base = nome_crit_label or criterio_chave
    rot_label = (
        f"{rot_base} — {componente_filtro}"
        if (componente_filtro and componente_filtro != "Todos os Componentes")
        else rot_base
    )

    df_metricas = calcular_metricas_por_escola_pos_filtro(
        df_filtrado, criterio_chave, nome_crit_label=rot_label
    )

    # PEC Qualidade da Aula: restringe ESTRITAMENTE às suas escolas de acompanhamento conforme o Sheets
    if pasta_pec == "QUALIDADE DA AULA":
        esc_oficiais = [corresponder_escola_oficial(e) for e in (escolas_delimitadas or []) if str(e).strip()]
        if not esc_oficiais:
            return pd.DataFrame(columns=["Prioridade", "Escola", "Indicador_Medio_Pct", "Indice_Criticidade_Pct", "Detalhe_Indicador", "Farol"])
        rows_q = []
        for esc in esc_oficiais:
            media_val = np.nan
            det_val = f"Sem dado em {rot_label}"
            farol_val = "Sem Dado no Filtro"
            if not df_metricas.empty:
                sub_e = df_metricas[df_metricas["Escola"].apply(lambda x: normalizar_texto(esc) in normalizar_texto(x) or normalizar_texto(x) in normalizar_texto(esc))]
                if not sub_e.empty:
                    media_val = sub_e.iloc[0]["Indicador_Medio_Pct"]
                    det_val = sub_e.iloc[0]["Detalhe_Indicador"]
                    farol_val = sub_e.iloc[0]["Farol"]
            rows_q.append({
                "Escola": esc,
                "Indicador_Medio_Pct": media_val,
                "Indice_Criticidade_Pct": (100.0 - media_val) if pd.notna(media_val) else -1.0,
                "Detalhe_Indicador": det_val,
                "Farol": farol_val
            })
        df_q = pd.DataFrame(rows_q)
        df_q = df_q.sort_values(by=["Indice_Criticidade_Pct", "Escola"], ascending=[False, True]).reset_index(drop=True)
        df_q.insert(0, "Prioridade", [f"{i+1}º" for i in range(len(df_q))])
        return df_q

    # Demais pastas (ou CEC/AT): ranqueia as 30 escolas da URE pós-filtro
    if not df_metricas.empty:
        grp = df_metricas.copy()
        escolas_presentes_norm = {normalizar_texto(e) for e in grp["Escola"]}
        faltantes = [
            {
                "Escola": esc,
                "Indicador_Medio_Pct": np.nan,
                "Indice_Criticidade_Pct": -1.0,
                "Detalhe_Indicador": f"Sem dado em {rot_label}",
                "Farol": "Sem Dado no Filtro"
            }
            for esc in ESCOLAS_URE_MIRACATU
            if normalizar_texto(esc) not in escolas_presentes_norm
        ]
        if faltantes:
            grp = pd.concat([grp, pd.DataFrame(faltantes)], ignore_index=True)

        grp = grp.sort_values(by=["Indice_Criticidade_Pct", "Escola"], ascending=[False, True]).head(30).reset_index(drop=True)
        grp.insert(0, "Prioridade", [f"{i+1}º" for i in range(len(grp))])
        return grp

    return pd.DataFrame({
        "Prioridade": [f"{i+1}º" for i in range(len(ESCOLAS_URE_MIRACATU[:30]))],
        "Escola": ESCOLAS_URE_MIRACATU[:30],
        "Indicador_Medio_Pct": [np.nan] * len(ESCOLAS_URE_MIRACATU[:30]),
        "Indice_Criticidade_Pct": [-1.0] * len(ESCOLAS_URE_MIRACATU[:30]),
        "Detalhe_Indicador": [f"Aguardando planilhas de {rot_label} no Drive"] * len(ESCOLAS_URE_MIRACATU[:30]),
        "Farol": ["Sem Dado no Filtro"] * len(ESCOLAS_URE_MIRACATU[:30])
    })

# ==============================================================================
# CONSTRUTOR DO PLANNER MENSAL VISUAL (ESTILO GOOGLE AGENDA - MÊS INTEIRO)
# ==============================================================================
def parsear_data_flexivel(texto_data, ano_padrao=None, mes_padrao=None):
    if not texto_data or pd.isna(texto_data):
        return None
    s = str(texto_data).strip()
    m1 = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", s)
    if m1:
        try:
            return date(int(m1.group(3)), int(m1.group(2)), int(m1.group(1)))
        except Exception:
            return None
    m2 = re.search(r"(\d{4})-(\d{2})-(\d{2})", s)
    if m2:
        try:
            return date(int(m2.group(1)), int(m2.group(2)), int(m2.group(3)))
        except Exception:
            return None
    m3 = re.search(r"(\d{1,2})/(\d{1,2})", s)
    if m3 and ano_padrao:
        try:
            return date(int(ano_padrao), int(m3.group(2)), int(m3.group(1)))
        except Exception:
            return None
    return None

def coletar_eventos_mes_planner(ano, mes, df_bloqueios, df_agenda_seduc, eventos_gcal, cronograma_pec, pasta_pec=""):
    """
    Reúne automaticamente para o mês inteiro:
    - Feriados oficiais SP (vermelho)
    - Convocações / Bloqueios URE (laranja/amarelo)
    - Lives e Agenda SEDUC / EEC (roxo/azul)
    - Compromissos Google Agenda CEC (amarelo/dourado)
    - Visitas / Ações agendadas pelo PEC no formulário (verde)
    """
    eventos_por_dia = {}

    def add_ev(dt, tipo, horario, titulo, detalhe=""):
        if not dt or dt.year != ano or dt.month != mes:
            return
        eventos_por_dia.setdefault(dt.day, []).append({
            "tipo": tipo,
            "horario": horario,
            "titulo": titulo,
            "detalhe": detalhe
        })

    # 1. Feriados Oficiais SP (texto sucinto no Planner)
    feriados_sp = holidays.country_holidays("BR", subdiv="SP", years=[ano])
    for d_fer, nome_fer in list(feriados_sp.items()) + list(FERIADOS_EEC.items()):
        if d_fer.year == ano and d_fer.month == mes:
            nome_curto = str(nome_fer).replace("Dia Nacional de Zumbi e da ", "").replace("Dia de ", "").strip()
            add_ev(d_fer, "FERIADO", "", nome_curto if d_fer in FERIADOS_EEC else f"FERIADO {nome_curto}")

    # 2. Bloqueios / Convocações URE (aba Bloqueios_Agenda)
    if df_bloqueios is not None and not df_bloqueios.empty:
        cols_b = {normalizar_texto(c): c for c in df_bloqueios.columns}
        c_data = next((v for k, v in cols_b.items() if "DATA" in k or "DIA" in k), None)
        c_hora = next((v for k, v in cols_b.items() if "HORA" in k or "TURNO" in k), None)
        c_tit = next((v for k, v in cols_b.items() if any(x in k for x in ["EVENTO", "CONVOCACAO", "MOTIVO", "DESCRICAO", "TITULO", "PAUTA"])), None)
        if c_data:
            for _, row in df_bloqueios.iterrows():
                dt_b = parsear_data_flexivel(row[c_data], ano, mes)
                if dt_b:
                    h_b = str(row[c_hora]).strip() if c_hora and pd.notna(row[c_hora]) else "Integral / URE"
                    t_b = str(row[c_tit]).strip() if c_tit and pd.notna(row[c_tit]) else "Convocação / Bloqueio URE"
                    add_ev(dt_b, "CONVOCACAO", h_b, f"📢 {t_b}")

    # 3. Agenda SEDUC / EEC e Lives (planilha SEDUC)
    if df_agenda_seduc is not None and not df_agenda_seduc.empty:
        cols_s = {normalizar_texto(c): c for c in df_agenda_seduc.columns}
        c_data_s = next((v for k, v in cols_s.items() if "DATA" in k or "DIA" in k), None)
        c_hora_s = next((v for k, v in cols_s.items() if "HORA" in k or "HORARIO" in k), None)
        c_tit_s = next((v for k, v in cols_s.items() if any(x in k for x in ["PAUTA", "ASSUNTO", "EVENTO", "LIVE", "ACAO", "DESCRICAO", "TEMA"])), None)
        c_pub_s = next((v for k, v in cols_s.items() if any(x in k for x in ["PASTA", "PUBLICO", "AREA"])), None)
        if c_data_s:
            for _, row in df_agenda_seduc.iterrows():
                dt_s = parsear_data_flexivel(row[c_data_s], ano, mes)
                if dt_s:
                    h_s = str(row[c_hora_s]).strip() if c_hora_s and pd.notna(row[c_hora_s]) else "Horário SEDUC"
                    t_s = str(row[c_tit_s]).strip() if c_tit_s and pd.notna(row[c_tit_s]) else "Agenda SEDUC / Live"
                    pub_s = str(row[c_pub_s]).strip() if c_pub_s and pd.notna(row[c_pub_s]) else ""
                    icone = "📺" if "LIVE" in normalizar_texto(t_s) or "CMSP" in normalizar_texto(t_s) else "🏛️"
                    add_ev(dt_s, "SEDUC_LIVE", h_s, f"{icone} {t_s}", pub_s)

    # 4. Google Agenda CEC (iCal)
    for ev in (eventos_gcal or []):
        if ev.get("ano") == ano and ev.get("mes") == mes:
            dt_g = date(ano, mes, int(ev["dia"]))
            res_g = str(ev.get("resumo", "Compromisso URE")).strip()
            if "FERIADO" in normalizar_texto(res_g) or "CONSCIENCIA NEGRA" in normalizar_texto(res_g) or "PROCLAMACAO DA REPUBLICA" in normalizar_texto(res_g):
                nome_f_g = re.sub(r"(?i)^feriado\s*:\s*", "", res_g).replace("Dia Nacional de Zumbi e da ", "").replace("Dia de ", "").strip()
                add_ev(dt_g, "FERIADO", "", f"FERIADO {nome_f_g}")
            else:
                add_ev(dt_g, "GCAL", ev.get("horario", ""), f"📅 {res_g}", ev.get("local", ""))

    # 5. Visitas e Atividades lançadas pelo PEC (atualização imediata no planner!)
    for idx_item, item in enumerate(cronograma_pec or []):
        dt_p = parsear_data_flexivel(item.get("data_iso") or item.get("dia", ""), ano, mes)
        if dt_p:
            loc_p = item.get("local", "Escola")
            if normalizar_texto(loc_p) == "URE MIRACATU":
                add_ev(dt_p, "URE_INTERNO", "", "🏢 URE Miracatu", "")
            else:
                add_ev(dt_p, "VISITA_PEC", "", f"🏫 {loc_p}", "")

    return eventos_por_dia

def renderizar_html_planner_mensal(ano, mes, eventos_por_dia):
    """Renderiza uma grade mensal completa (Domingo a Sábado) inspirada no Google Agenda."""
    cal = calendar.Calendar(firstweekday=6)  # Começa no Domingo (DOM, SEG, TER, QUA, QUI, SEX, SÁB)
    semanas = cal.monthdayscalendar(ano, mes)
    nomes_meses = [
        "", "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
        "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"
    ]

    estilos_badge = {
        "FERIADO": "background:#FFEBEE; color:#B71C1C; border-left:3px solid #D32F2F;",
        "CONVOCACAO": "background:#FFF3E0; color:#E65100; border-left:3px solid #F57C00;",
        "SEDUC_LIVE": "background:#EDE7F6; color:#4527A0; border-left:3px solid #5E35B1;",
        "GCAL": "background:#FFF8E1; color:#F57F17; border-left:3px solid #FBC02D;",
        "VISITA_PEC": "background:#E8F5E9; color:#1B5E20; border-left:3px solid #2E7D32;",
        "URE_INTERNO": "background:#F9A825; color:#212121; font-weight:600; border-left:3px solid #E65100;"
    }

    html = f"""
    <div style="font-family: 'Segoe UI', Arial, sans-serif; border: 1px solid #dadce0; border-radius: 8px; overflow: hidden; background: #fff;">
        <div style="background: #f8f9fa; padding: 10px 14px; border-bottom: 1px solid #dadce0; display: flex; justify-content: space-between; align-items: center;">
            <span style="font-size: 16px; font-weight: 600; color: #202124;">🗓️ {nomes_meses[mes]} de {ano}</span>
            <span style="font-size: 11px; color: #5f6368;">
                <span style="background:#FFEBEE;color:#B71C1C;padding:2px 5px;border-radius:3px;">🚩 Feriado</span>
                <span style="background:#FFF3E0;color:#E65100;padding:2px 5px;border-radius:3px;">📢 Convocação</span>
                <span style="background:#EDE7F6;color:#4527A0;padding:2px 5px;border-radius:3px;">📺 Live/SEDUC</span>
                <span style="background:#E8F5E9;color:#1B5E20;padding:2px 5px;border-radius:3px;">🏫 Visita PEC</span>
                <span style="background:#F9A825;color:#212121;font-weight:600;padding:2px 5px;border-radius:3px;">🏢 URE Miracatu</span>
            </span>
        </div>
        <table style="width: 100%; border-collapse: collapse; table-layout: fixed;">
            <thead>
                <tr style="background: #f1f3f4; color: #5f6368; font-size: 11px; text-align: center;">
                    <th style="padding: 6px; border: 1px solid #e0e0e0;">DOM.</th>
                    <th style="padding: 6px; border: 1px solid #e0e0e0;">SEG.</th>
                    <th style="padding: 6px; border: 1px solid #e0e0e0;">TER.</th>
                    <th style="padding: 6px; border: 1px solid #e0e0e0;">QUA.</th>
                    <th style="padding: 6px; border: 1px solid #e0e0e0;">QUI.</th>
                    <th style="padding: 6px; border: 1px solid #e0e0e0;">SEX.</th>
                    <th style="padding: 6px; border: 1px solid #e0e0e0;">SÁB.</th>
                </tr>
            </thead>
            <tbody>
    """

    hoje = date.today()
    for sem in semanas:
        html += "<tr>"
        for idx_col, dia_num in enumerate(sem):
            if dia_num == 0:
                html += '<td style="height: 98px; background: #fafafa; border: 1px solid #e0e0e0;"></td>'
            else:
                eh_hoje = (hoje.year == ano and hoje.month == mes and hoje.day == dia_num)
                bg_cel = "#f1f3f4" if idx_col in [0, 6] else "#ffffff"
                badge_dia = (
                    f'<span style="background:#1a73e8;color:#fff;border-radius:50%;padding:1px 6px;font-weight:bold;">{dia_num}</span>'
                    if eh_hoje else f'<span style="font-weight:600;color:#3c4043;">{dia_num}</span>'
                )
                evs = eventos_por_dia.get(dia_num, [])
                evs_html = ""
                for ev in evs:
                    st_b = estilos_badge.get(ev["tipo"], "background:#E3F2FD;color:#0D47A1;")
                    hora_txt = f"<b>{ev['horario']}</b> — " if ev["horario"] else ""
                    tit_txt = ev["titulo"]
                    det_txt = f" ({ev['detalhe']})" if ev.get("detalhe") else ""
                    evs_html += f'<div style="{st_b} font-size: 10px; line-height: 1.25; padding: 2px 4px; margin-top: 2px; border-radius: 3px; word-wrap: break-word;">{hora_txt}{tit_txt}{det_txt}</div>'

                html += f'<td style="height: 98px; vertical-align: top; padding: 4px; background: {bg_cel}; border: 1px solid #e0e0e0;">{badge_dia}{evs_html}</td>'
        html += "</tr>"

    html += "</tbody></table></div>"
    return "\n".join(linha.lstrip() for linha in html.splitlines() if linha.strip())

# ==============================================================================
# ESTILIZAÇÃO VISUAL DO FAROL (CORES POR PROFICIÊNCIA / FREQUÊNCIA / USO)
# ==============================================================================
def cor_farol_percentual(valor, tipo="AVALIACAO"):
    """Critérios aprovados: avaliação 40/60/90; frequência 85/90.
    Usa o valor original, sem arredondamento prévio.
    """
    try:
        numero = float(str(valor).replace("%", "").replace(",", ".").strip())
        if not 0 <= numero <= 100:
            return ""
    except (TypeError, ValueError):
        return ""
    if tipo == "FREQUENCIA":
        return ("background-color: #FFCDD2; color: #B71C1C; font-weight: bold;" if numero < 85 else
                "background-color: #FFF0A8; color: #735700; font-weight: bold;" if numero < 90 else
                "background-color: #BCE8C5; color: #075E23; font-weight: bold;")
    return ("background-color: #FFCDD2; color: #B71C1C; font-weight: bold;" if numero <= 40 else
            "background-color: #FFF9C4; color: #7B6100; font-weight: bold;" if numero <= 60 else
            "background-color: #C8E6C9; color: #1B5E20; font-weight: bold;" if numero < 90 else
            "background-color: #BBDEFB; color: #0D47A1; font-weight: bold;")

def gps_tabela_visual(quadro, tipo="NEUTRO", percentuais=(), inteiros=(), notas=(), compactar_turma=False):
    """Renderização GPS 2.1, exclusivamente de apresentação."""
    from html import escape
    quadro = quadro.copy()
    if quadro.empty:
        st.caption("Sem registros disponíveis.")
        return
    css = """<style>.gps21-wrap{overflow-x:auto;margin:6px 0 14px}.gps21-wrap table.gps21{width:100%;border:0!important;border-collapse:collapse!important;font-size:13px;line-height:1.35;background:transparent!important}.gps21-wrap table.gps21 th,.gps21-wrap table.gps21 td{border:0!important;border-bottom:1px solid #e1e7df!important;padding:8px 10px!important;background:transparent!important;vertical-align:middle!important}.gps21-wrap table.gps21 th{font-size:11px;font-weight:600;color:#68766a;white-space:nowrap}.gps21-wrap table.gps21 tr:last-child td{border-bottom:0!important}.gps21-pill{display:inline-block;min-width:65px;padding:5px 8px;border-radius:5px;font-weight:600;white-space:nowrap}</style>"""
    partes = [css, '<div class="gps21-wrap"><table class="gps21"><thead><tr>']
    numericas = set(percentuais) | set(inteiros) | set(notas)
    for c in quadro.columns:
        alinhamento = 'center' if c in numericas else 'left'
        partes.append(f'<th style="text-align:{alinhamento}">{escape(str(c))}</th>')
    partes.append('</tr></thead><tbody>')
    for _, linha in quadro.iterrows():
        partes.append('<tr>')
        for c in quadro.columns:
            v = linha[c]
            texto = '—' if pd.isna(v) else str(v)
            alinhamento = 'center' if c in numericas else 'left'
            estilo = ''
            if c in numericas:
                n = pd.to_numeric(str(v).replace('%','').replace(',','.'), errors='coerce')
                valido = pd.notna(n) and np.isfinite(n)
                if c in percentuais:
                    valido = valido and 0 <= n <= 100
                    texto = f'{n:.1f}%'.replace('.', ',') if valido else '—'
                    if not valido: estilo = 'background:#eeeeee;color:#666666;'
                    elif tipo == 'FREQUENCIA':
                        estilo = 'background:#f7dadd;color:#a12832;' if n < 85 else 'background:#f9edbd;color:#80621c;' if n < 90 else 'background:#dceee0;color:#356c46;'
                    elif tipo == 'PP' and c not in ('Participação (%)',):
                        estilo = 'background:#f7dadd;color:#a12832;' if n <= 40 else 'background:#f9edbd;color:#80621c;' if n <= 60 else 'background:#dceee0;color:#356c46;' if n <= 80 else 'background:#dce9fa;color:#28558c;'
                elif c in inteiros:
                    texto = str(int(n)) if valido and n >= 0 and float(n).is_integer() else '—'
                else:
                    texto = f'{n:.1f}'.replace('.', ',') if valido else '—'
            elif compactar_turma and c == 'Turma' and texto != '—':
                m = re.match(r'^\s*(\d{1,2})\s*[º°oªa]?\s*(?:ANO|SÉRIE|SERIE)?\s*[-–]?\s*([A-Z])\b', texto, re.I)
                if m: texto = f'{m.group(1)}º {m.group(2).upper()}'
            conteudo = escape(texto)
            if estilo: conteudo = f'<span class="gps21-pill" style="{estilo}">{conteudo}</span>'
            partes.append(f'<td style="text-align:{alinhamento}">{conteudo}</td>')
        partes.append('</tr>')
    partes.append('</tbody></table></div>')
    st.markdown(''.join(partes), unsafe_allow_html=True)


def gps_tabela_frequencia(quadro):
    gps_tabela_visual(quadro, tipo="FREQUENCIA", percentuais=("Frequência (%)",), inteiros=("Matrículas ativas", "Alunos"), compactar_turma=True)


def gps_tabela_pp(quadro):
    nomes = {"escola":"Escola", "turma":"Turma", "total_alunos":"Alunos", "participacao_pct":"Participação (%)", "acertos_pct":"Acertos (%)", "port_pct":"Língua Portuguesa", "mat_pct":"Matemática", "ing_pct":"Inglês", "hist_pct":"História", "geo_pct":"Geografia", "cie_pct":"Ciências", "filo_pct":"Filosofia", "soc_pct":"Sociologia", "bio_pct":"Biologia", "fis_pct":"Física", "qui_pct":"Química"}
    quadro = quadro.drop(columns=["codigo_seduc", "ano", "bimestre"], errors="ignore")
    percentuais = [nomes.get(c,c) for c in quadro.columns if str(c).endswith("_pct") or c == "Acertos (%)"]
    gps_tabela_visual(quadro.rename(columns=nomes), tipo="PP", percentuais=percentuais, inteiros=("Alunos",), compactar_turma=True)


def estilo_celula_farol(val):
    return cor_farol_percentual(val, "AVALIACAO")

def renderizar_tabela_hierarquica(df_sub, titulo_secao, rotulo_metrica="Média (%)"):
    if df_sub.empty:
        st.info(f"Nenhum dado carregado para **{titulo_secao}**. Deposite as planilhas na pasta correspondente no Google Drive.")
        return

    frequencia = "Frequência" in titulo_secao or "Frequência" in rotulo_metrica
    if frequencia:
        st.caption("Farol da frequência: 🟠 <85% | 🟡 85% a <90% | 🟢 ≥90%")
    else:
        st.caption("Farol da Prova Paulista: 🔴 ≤40% | 🟡 >40% a 60% | 🟢 >60% a <90% | 🔵 ≥90%")
    ordenar = st.radio("Ordenação", ["Alfabética (A–Z)", "Farol ↓", "Farol ↑"], horizontal=True,
                      key=f"ord_gps_{titulo_secao}")
    estilo_atual = (lambda v: cor_farol_percentual(v, "FREQUENCIA" if frequencia else "AVALIACAO"))

    st.markdown(f"#### 🏫 Visão Geral por Escola — {titulo_secao}")
    df_esc_base = df_sub[df_sub["Nivel_Granularidade"] == "ESCOLA"]
    if df_esc_base.empty:
        df_esc_base = df_sub

    piv_esc = df_esc_base.pivot_table(
        index="Escola",
        columns="Componente",
        values="Proficiencia_Pct",
        aggfunc="mean"
    ).round(1)
    piv_esc[rotulo_metrica] = piv_esc.mean(axis=1).round(1)
    cols_ord = [rotulo_metrica] + [c for c in piv_esc.columns if c != rotulo_metrica]
    piv_esc = piv_esc[cols_ord].reset_index()
    piv_esc = (piv_esc.sort_values("Escola") if ordenar.startswith("Alfabética") else
               piv_esc.sort_values(rotulo_metrica, ascending=(ordenar == "Farol ↑"), na_position="last"))

    cols_num_esc = [c for c in piv_esc.columns if c != "Escola"]
    styler_esc = piv_esc.style.map(estilo_atual, subset=cols_num_esc).format({c: "{:.1f}%" for c in cols_num_esc}, na_rep="-")
    st.dataframe(styler_esc, use_container_width=True, hide_index=True)

    escolas_disp = piv_esc["Escola"].dropna().tolist()
    escola_escolhida = st.selectbox(f"🔍 Entrar na Escola (ver Turmas e Estudantes):", ["Selecione uma escola..."] + escolas_disp, key=f"sel_esc_{titulo_secao}")

    if escola_escolhida != "Selecione uma escola...":
        df_da_escola = df_sub[df_sub["Escola"] == escola_escolhida]
        st.markdown(f"#### 📋 Geral por Turma — {escola_escolhida}")

        df_turma_base = df_da_escola[df_da_escola["Nivel_Granularidade"].isin(["TURMA", "ESTUDANTE"])]
        if not df_turma_base.empty:
            piv_tur = df_turma_base.pivot_table(
                index="Turma",
                columns="Componente",
                values="Proficiencia_Pct",
                aggfunc="mean"
            ).round(1)
            piv_tur[rotulo_metrica] = piv_tur.mean(axis=1).round(1)
            cols_ord_t = [rotulo_metrica] + [c for c in piv_tur.columns if c != rotulo_metrica]
            piv_tur = piv_tur[cols_ord_t].reset_index()
            piv_tur = (piv_tur.sort_values("Turma") if ordenar.startswith("Alfabética") else
                       piv_tur.sort_values(rotulo_metrica, ascending=(ordenar == "Farol ↑"), na_position="last"))

            cols_num_tur = [c for c in piv_tur.columns if c != "Turma"]
            styler_tur = piv_tur.style.map(estilo_atual, subset=cols_num_tur).format({c: "{:.1f}%" for c in cols_num_tur}, na_rep="-")
            st.dataframe(styler_tur, use_container_width=True, hide_index=True)

            turmas_disp = [t for t in piv_tur["Turma"].dropna().tolist() if "Consolidado" not in t]
            if turmas_disp:
                turma_escolhida = st.selectbox(f"🎓 Entrar na Turma (Visão Estudante por Estudante):", ["Selecione uma turma..."] + turmas_disp, key=f"sel_tur_{titulo_secao}_{escola_escolhida}")
                if turma_escolhida != "Selecione uma turma...":
                    df_alunos = df_da_escola[(df_da_escola["Turma"] == turma_escolhida) & (df_da_escola["Nivel_Granularidade"] == "ESTUDANTE")]
                    st.markdown(f"#### 🧑‍🎓 Visão Estudante por Estudante — {turma_escolhida}")
                    if not df_alunos.empty:
                        piv_alu = df_alunos.pivot_table(
                            index="Estudante",
                            columns="Componente",
                            values="Proficiencia_Pct",
                            aggfunc="mean"
                        ).round(1)
                        piv_alu[rotulo_metrica] = piv_alu.mean(axis=1).round(1)
                        cols_ord_a = [rotulo_metrica] + [c for c in piv_alu.columns if c != rotulo_metrica]
                        piv_alu = piv_alu[cols_ord_a].sort_values(by=rotulo_metrica, ascending=True).reset_index()

                        cols_num_alu = [c for c in piv_alu.columns if c != "Estudante"]
                        styler_alu = piv_alu.style.map(estilo_celula_farol, subset=cols_num_alu).format({c: "{:.1f}%" for c in cols_num_alu}, na_rep="-")
                        st.dataframe(styler_alu, use_container_width=True, hide_index=True)
                    else:
                        st.info("Para esta turma só foi carregada a planilha consolidada por turma. Suba a planilha nominal de estudantes da turma no Drive para abrir a visão estudante por estudante.")
        else:
            st.info("Para esta escola só foi carregada a planilha consolidada geral da escola. Suba as planilhas por turma/estudante na pasta desta escola no Drive.")

# ==============================================================================
# CARREGAMENTO DE PLANILHAS GOOGLE E DRIVE
# ==============================================================================
@st.cache_data(ttl=60)
def carregar_aba(nome_aba):
    try:
        url = f"https://docs.google.com/spreadsheets/d/{ID_PLANILHA_GOOGLE}/gviz/tq?tqx=out:csv&sheet={nome_aba}"
        return pd.read_csv(url, dtype=str)
    except Exception:
        return pd.DataFrame()

@st.cache_data(ttl=300)
def carregar_agenda_seduc_eec():
    try:
        url = f"https://docs.google.com/spreadsheets/d/{ID_AGENDA_SEDUC}/export?format=csv&gid={GID_AGENDA_SEDUC_EEC}"
        return pd.read_csv(url, dtype=str)
    except Exception:
        return pd.DataFrame()

@st.cache_data(ttl=300)
def carregar_eventos_gcal(url_ics):
    if not url_ics or "COLE_AQUI" in url_ics:
        return []
    try:
        req = urllib.request.urlopen(url_ics, timeout=10)
        cal = ICalCalendar.from_ical(req.read())
        lista_ev = []
        for comp in cal.walk():
            if comp.name == "VEVENT":
                dtstart = comp.get("dtstart").dt
                dtend = comp.get("dtend").dt if comp.get("dtend") else dtstart
                resumo = str(comp.get("summary", "Compromisso URE / Indicadores"))
                local = str(comp.get("location", "Sede URE Miracatu"))
                desc = str(comp.get("description", ""))
                hora_str = f"{dtstart.strftime('%H:%M')} às {dtend.strftime('%H:%M')}" if hasattr(dtstart, "hour") else "Dia Integral"
                lista_ev.append({
                    "ano": dtstart.year, "mes": dtstart.month, "dia": dtstart.day,
                    "data_str": dtstart.strftime("%d/%m/%Y"), "horario": hora_str,
                    "resumo": resumo, "local": local, "descricao": desc
                })
        return lista_ev
    except Exception:
        return []

@st.cache_data(ttl=180)
def sincronizar_pasta_drive_completo(folder_id, api_key):
    credenciais_privadas = st.secrets.get("gcp_service_account", None)
    if (not api_key or "COLE_AQUI" in api_key) and not credenciais_privadas:
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), 0

    dfs_ind, dfs_curs, dfs_atpc_drv = [], [], []
    registros_planos, registros_termos = [], []
    qtd_arquivos = 0

    def varrer_pasta(fid, caminho_pasta=""):
        nonlocal qtd_arquivos
        q = urllib.parse.quote(f"'{fid}' in parents and trashed = false")
        url_api = f"https://www.googleapis.com/drive/v3/files?q={q}&fields=files(id,name,mimeType,modifiedTime)&key={api_key}"
        try:
            if credenciais_privadas:
                from google.oauth2 import service_account
                from google.auth.transport.requests import AuthorizedSession
                creds = service_account.Credentials.from_service_account_info(
                    dict(credenciais_privadas), scopes=["https://www.googleapis.com/auth/drive.readonly"])
                sessao = AuthorizedSession(creds)
                resposta = sessao.get("https://www.googleapis.com/drive/v3/files", params={
                    "q": f"'{fid}' in parents and trashed = false", "fields": "nextPageToken,files(id,name,mimeType,modifiedTime)", "pageSize": 1000}, timeout=20)
                resposta.raise_for_status()
                dados = resposta.json()
            else:
                resp = urllib.request.urlopen(url_api, timeout=15)
                dados = json.loads(resp.read().decode("utf-8"))
        except Exception as exc:
            st.warning(f"Drive: sem acesso à pasta {caminho_pasta or 'principal'} ({exc}).")
            return

        for f in dados.get("files", []):
            f_id, f_name, f_mime = f["id"], f["name"], f["mimeType"]
            mod_time_str = f.get("modifiedTime", "")
            dt_mod = None
            if mod_time_str:
                try:
                    dt_mod = datetime.fromisoformat(mod_time_str.replace("Z", "+00:00")).date()
                except Exception:
                    pass

            if f_mime == "application/vnd.google-apps.folder":
                varrer_pasta(f_id, f"{caminho_pasta}/{f_name}")
            else:
                try:
                    if f_mime == "application/vnd.google-apps.spreadsheet":
                        dl_url = f"https://docs.google.com/spreadsheets/d/{f_id}/export?format=xlsx"
                    elif f_mime == "application/vnd.google-apps.document":
                        dl_url = f"https://docs.google.com/document/d/{f_id}/export?format=docx"
                    else:
                        dl_url = f"https://www.googleapis.com/drive/v3/files/{f_id}?alt=media&key={api_key}"

                    if credenciais_privadas:
                        if f_mime == "application/vnd.google-apps.spreadsheet":
                            dl_url = f"https://www.googleapis.com/drive/v3/files/{f_id}/export?mimeType=application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        elif f_mime == "application/vnd.google-apps.document":
                            dl_url = f"https://www.googleapis.com/drive/v3/files/{f_id}/export?mimeType=application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                        else:
                            dl_url = f"https://www.googleapis.com/drive/v3/files/{f_id}?alt=media"
                        resposta_arq = sessao.get(dl_url, timeout=25)
                        resposta_arq.raise_for_status()
                        arq_bytes = BytesIO(resposta_arq.content)
                    else:
                        arq_bytes = BytesIO(urllib.request.urlopen(dl_url, timeout=20).read())
                    n_low = f_name.lower()

                    if n_low.endswith(".pdf") or f_mime == "application/pdf":
                        leitor = PdfReader(arq_bytes)
                        texto_pdf = "\n".join([p.extract_text() or "" for p in leitor.pages])
                        # Somente termos de visita são contabilizados como acompanhamento.
                        # Relatórios SARESP/SAEB, fichas e outros PDFs não são termos.
                        caminho_norm = normalizar_texto(caminho_pasta)
                        nome_norm = normalizar_texto(f_name)
                        texto_norm = normalizar_texto(texto_pdf[:5000])
                        pasta_termo = any(m in caminho_norm for m in ("TERMOS_DE_VISITA", "TERMOS DE VISITA", "PASTA_PEC_"))
                        documento_termo = any(m in nome_norm or m in texto_norm for m in ("TERMO DE VISITA", "TERMO DE ACOMPANHAMENTO", "TERMO_DE_VISITA", "ACOMPANHAMENTO PEDAGOGICO"))
                        if not (pasta_termo and documento_termo):
                            continue
                        pec_nome = os.path.basename(caminho_pasta).replace("Pasta_PEC_", "").strip() or "PEC"
                        escola_enc = next((e for e in ESCOLAS_URE_MIRACATU if normalizar_texto(e) in normalizar_texto(texto_pdf) or normalizar_texto(e) in normalizar_texto(f_name)), "Escola não identificada no PDF")
                        m_data = re.search(r"(\d{2}/\d{2}/\d{4})", texto_pdf)
                        data_vis = m_data.group(1) if m_data else (dt_mod.strftime("%d/%m/%Y") if dt_mod else "-")
                        registros_termos.append({
                            "PEC": pec_nome,
                            "Escola": escola_enc,
                            "Data_Visita": data_vis,
                            "Arquivo_Termo_PDF": f_name
                        })
                        qtd_arquivos += 1

                    elif (n_low.endswith(".docx") or f_mime == "application/vnd.google-apps.document") and not n_low.startswith("00_modelo"):
                        doc_p = Document(arq_bytes)
                        texto_doc = "\n".join([p.text for p in doc_p.paragraphs])
                        for t in doc_p.tables:
                            for r in t.rows:
                                texto_doc += "\n" + " | ".join([c.text.strip() for c in r.cells])

                        pec_nome = os.path.basename(caminho_pasta).replace("Pasta_PEC_", "").strip()
                        if not pec_nome or "plano" in pec_nome.lower():
                            pec_nome = f_name.replace(".docx", "").replace("GPS_", "").strip()

                        escolas_citadas = [e for e in ESCOLAS_URE_MIRACATU if normalizar_texto(e) in normalizar_texto(texto_doc)]
                        if not escolas_citadas:
                            escolas_citadas = ["Plano Geral / Sem escola específica"]

                        hoje = date.today()
                        status_pz = verificar_status_prazo_data(dt_mod, hoje.year, hoje.month)
                        for esc_c in escolas_citadas:
                            registros_planos.append({
                                "PEC": pec_nome,
                                "Escola": esc_c,
                                "Data_Envio": dt_mod.strftime("%d/%m/%Y") if dt_mod else "-",
                                "Status_Prazo_2DiaUtil": status_pz,
                                "Arquivo_Plano": f_name
                            })
                        qtd_arquivos += 1

                    elif n_low.endswith(".csv"):
                        df_l = pd.read_csv(arq_bytes)
                        df_a = padronizar_planilha_atpc(df_l)
                        if not df_a.empty:
                            dfs_atpc_drv.append(df_a)
                            qtd_arquivos += 1
                        else:
                            df_p = padronizar_planilha_bruta(df_l, f_name, caminho_pasta)
                            if not df_p.empty:
                                (dfs_curs if "multiplica" in n_low or "cursista" in n_low else dfs_ind).append(df_p)
                                qtd_arquivos += 1
                    elif n_low.endswith(".xlsx") or "spreadsheet" in f_mime:
                        abas_excel = pd.read_excel(arq_bytes, sheet_name=None)
                        contou_arq = False
                        for nome_aba_xls, df_l in abas_excel.items():
                            if df_l is None or df_l.empty:
                                continue
                            df_a = padronizar_planilha_atpc(df_l)
                            if not df_a.empty:
                                dfs_atpc_drv.append(df_a)
                                contou_arq = True
                            else:
                                df_p = padronizar_planilha_bruta(df_l, f"{f_name} - {nome_aba_xls}", caminho_pasta)
                                if not df_p.empty:
                                    (dfs_curs if "multiplica" in n_low or "cursista" in n_low or "multiplica" in nome_aba_xls.lower() else dfs_ind).append(df_p)
                                    contou_arq = True
                        if contou_arq:
                            qtd_arquivos += 1
                except Exception:
                    pass

    varrer_pasta(folder_id, "")
    df_ind_final = pd.concat(dfs_ind, ignore_index=True) if dfs_ind else pd.DataFrame()
    df_curs_final = pd.concat(dfs_curs, ignore_index=True) if dfs_curs else pd.DataFrame()
    df_atpc_final = pd.concat(dfs_atpc_drv, ignore_index=True).drop_duplicates() if dfs_atpc_drv else pd.DataFrame()
    df_planos_final = pd.DataFrame(registros_planos).drop_duplicates() if registros_planos else pd.DataFrame()
    df_termos_final = pd.DataFrame(registros_termos).drop_duplicates() if registros_termos else pd.DataFrame()
    return df_ind_final, df_curs_final, df_atpc_final, df_planos_final, df_termos_final, qtd_arquivos

df_usuarios = carregar_aba("Usuarios")
df_pastas_raw = carregar_aba("Config_Pastas")
if df_pastas_raw.empty:
    df_pastas_raw = carregar_aba("Confing_Pastas")
df_eventos = carregar_aba("Calendario_Eventos")
df_bloqueios = carregar_aba("Bloqueios_Agenda")
df_agenda_seduc = carregar_agenda_seduc_eec()

# Abas para ATPC, Atribuição Docente e Recomposição
df_atpc_sheets_raw = carregar_aba("ATPC_Escolas")
if df_atpc_sheets_raw.empty:
    df_atpc_sheets_raw = carregar_aba("Horarios_ATPC")
if df_atpc_sheets_raw.empty:
    df_atpc_sheets_raw = carregar_aba("ATPC")
df_atpc_sheets = padronizar_planilha_atpc(df_atpc_sheets_raw)

df_atribuicao_docentes = carregar_aba("Atribuicao_Docentes")
if df_atribuicao_docentes.empty:
    df_atribuicao_docentes = carregar_aba("Professores_Componentes")

df_recomposicao_sheets = carregar_aba("Recomposicao_Alunos")
if df_recomposicao_sheets.empty:
    df_recomposicao_sheets = carregar_aba("Alunos_Recomposicao")

def consolidar_pastas(df_p):
    padrao = pd.DataFrame([
        {"Pasta_Chave": "CONVIVA", "Resolucao": "RESOLUÇÃO SEDUC Nº 1, DE 6 DE JANEIRO DE 2026", "Foco_Pedagogico": "§ 5° - Convivência e Proteção Escolar (Conviva SP)."},
        {"Pasta_Chave": "QUALIDADE DA AULA", "Resolucao": "RESOLUÇÃO SEDUC Nº 1, DE 6 DE JANEIRO DE 2026", "Foco_Pedagogico": "§ 1° - Qualidade da Aula e formação CGP/CGPG."},
        {"Pasta_Chave": "DESENVOLVIMENTO CURRICULAR", "Resolucao": "RESOLUÇÃO SEDUC Nº 1, DE 6 DE JANEIRO DE 2026", "Foco_Pedagogico": "§ 3° - Desenvolvimento Curricular, materiais e avaliações."},
        {"Pasta_Chave": "MULTIPLICA", "Resolucao": "RESOLUÇÃO SEDUC Nº 1, DE 6 DE JANEIRO DE 2026", "Foco_Pedagogico": "§ 2° - Programa Multiplica SP (Resolução SEDUC Nº 90/2025)."},
        {"Pasta_Chave": "EDUCACAO ESPECIAL", "Resolucao": "RESOLUÇÃO SEDUC Nº 1, DE 6 DE JANEIRO DE 2026", "Foco_Pedagogico": "§ 4° - Educação Especial (EC, PAEE, PEI)."},
        {"Pasta_Chave": "RECOMPOSICAO", "Resolucao": "RESOLUÇÃO SEDUC Nº 1, DE 6 DE JANEIRO DE 2026", "Foco_Pedagogico": "§ 6° - Recomposição das Aprendizagens."},
    ])
    if df_p.empty or len(df_p.columns) < 3:
        return padrao
    try:
        df_c = df_p.iloc[:, :3].copy()
        df_c.columns = ["Pasta", "Resolucao", "Foco_Pedagogico"]
        df_c["Pasta"] = df_c["Pasta"].ffill()
        df_c["Resolucao"] = df_c["Resolucao"].ffill()
        df_c = df_c.dropna(subset=["Pasta", "Foco_Pedagogico"])
        if df_c.empty:
            return padrao
        agrupado = df_c.groupby(["Pasta", "Resolucao"], as_index=False).agg({"Foco_Pedagogico": lambda x: "\n".join(x.astype(str))})
        agrupado["Pasta_Chave"] = agrupado["Pasta"].apply(mapear_pasta_chave)
        return agrupado
    except Exception:
        return padrao

df_pastas = consolidar_pastas(df_pastas_raw)

COMANDOS_CURTOS_ATIVIDADES = [
    "Apoio Presencial",
    "Alinhamento com o/a Coordenador(a)",
    "Alinhamento 1x1",
    "Alinhamento de Equipe",
    "Organização de Formação Presencial",
    "Formação em Serviço (CGP/CGPG)",
    "Observação de Aula",
    "Participação em ATPC",
    "Live / Webconferência",
    "Análise de Indicadores",
    "Busca Ativa / Frequência",
    "Acompanhamento de Plataformas",
    "Devolutiva Formativa",
    "Reunião com Gestão Escolar",
    "Atendimento Educação Especial (AEE/PEI)",
    "Acompanhamento Multiplica SP",
    "Sistematização / Relatório"
]

TAREFAS_POR_PASTA = {
    "QUALIDADE DA AULA": [
        "Apoio Presencial",
        "Alinhamento com o/a Coordenador(a)",
        "Formação em Serviço (CGP/CGPG)",
        "Observação de Aula",
        "Participação em ATPC",
        "Devolutiva Formativa",
        "Análise de Indicadores"
    ],
    "DESENVOLVIMENTO CURRICULAR": [
        "Apoio Presencial",
        "Alinhamento com o/a Coordenador(a)",
        "Participação em ATPC",
        "Acompanhamento de Plataformas",
        "Análise de Indicadores",
        "Organização de Formação Presencial",
        "Live / Webconferência"
    ],
    "CONVIVA": [
        "Apoio Presencial",
        "Busca Ativa / Frequência",
        "Reunião com Gestão Escolar",
        "Alinhamento com o/a Coordenador(a)",
        "Acompanhamento Placon / Conviva",
        "Análise de Indicadores"
    ],
    "MULTIPLICA": [
        "Apoio Presencial",
        "Acompanhamento Multiplica SP",
        "Alinhamento com o/a Coordenador(a)",
        "Live / Webconferência",
        "Organização de Formação Presencial",
        "Análise de Indicadores"
    ],
    "EDUCACAO ESPECIAL": [
        "Apoio Presencial",
        "Atendimento Educação Especial (AEE/PEI)",
        "Alinhamento com o/a Coordenador(a)",
        "Participação em ATPC",
        "Reunião com Gestão Escolar",
        "Sistematização / Relatório"
    ],
    "RECOMPOSICAO": [
        "Apoio Presencial",
        "Análise de Indicadores",
        "Acompanhamento de Plataformas",
        "Alinhamento com o/a Coordenador(a)",
        "Participação em ATPC",
        "Devolutiva Formativa"
    ],
    "CEC": [
        "Alinhamento de Equipe",
        "Alinhamento 1x1",
        "Alinhamento com o/a Coordenador(a)",
        "Análise de Indicadores",
        "Organização de Formação Presencial",
        "Live / Webconferência",
        "Sistematização / Relatório"
    ],
    "AT": [
        "Alinhamento de Equipe",
        "Análise de Indicadores",
        "Organização de Formação Presencial",
        "Live / Webconferência",
        "Sistematização / Relatório"
    ]
}

# ==============================================================================
# GERADOR DE PLANO DE TRABALHO EM WORD COM CABEÇALHO OFICIAL DA URE MIRACATU
# ==============================================================================
def renderizar_preview_plano_html(nome_pec, email_pec, pasta_pec, comp_pec, escola_sel, semana_str, cronograma_dias, obs_texto, df_prioridades_pec=None):
    cron_ordenado = sorted(cronograma_dias, key=lambda x: x.get("data_iso", "9999-99-99"))
    linhas_cron = ""
    if cron_ordenado:
        for item in cron_ordenado:
            linhas_cron += f"""
            <tr>
                <td style="border:1px solid #ccc;padding:6px;">{item.get('dia', '')}</td>
                <td style="border:1px solid #ccc;padding:6px;"><b>{item.get('local', '')}</b></td>
                <td style="border:1px solid #ccc;padding:6px;">{item.get('acao', '')}</td>
                <td style="border:1px solid #ccc;padding:6px;">{item.get('publico', '')}</td>
            </tr>
            """
    else:
        linhas_cron = '<tr><td colspan="4" style="border:1px solid #ccc;padding:8px;text-align:center;color:#666;">Nenhuma visita ou ação adicionada ainda.</td></tr>'

    secao_ind = ""
    if df_prioridades_pec is not None and not df_prioridades_pec.empty:
        linhas_ind = ""
        for _, r_i in df_prioridades_pec.head(15).iterrows():
            linhas_ind += f"""
            <tr>
                <td style="border:1px solid #ccc;padding:5px;">{r_i.get('Escola', '-')}</td>
                <td style="border:1px solid #ccc;padding:5px;">{r_i.get('Subcategoria', '-')} ({r_i.get('Periodo', '-')})</td>
                <td style="border:1px solid #ccc;padding:5px;">{r_i.get('Turma', '-')} | {r_i.get('Estudante', '-')}</td>
                <td style="border:1px solid #ccc;padding:5px;">{r_i.get('Componente', '-')}</td>
                <td style="border:1px solid #ccc;padding:5px;">{formatar_pct_str(r_i.get('Proficiencia_Pct'))} - {r_i.get('Nivel', '-')}</td>
            </tr>
            """
        secao_ind = f"""
        <h4 style="color:#1a365d;margin-top:16px;margin-bottom:6px;">2. Indicadores Prioritários da Sua Pasta de Atuação</h4>
        <table style="width:100%;border-collapse:collapse;font-size:12px;">
            <thead>
                <tr style="background:#f1f5f9;">
                    <th style="border:1px solid #ccc;padding:6px;text-align:left;">Escola</th>
                    <th style="border:1px solid #ccc;padding:6px;text-align:left;">Subcategoria / Período</th>
                    <th style="border:1px solid #ccc;padding:6px;text-align:left;">Turma / Estudante</th>
                    <th style="border:1px solid #ccc;padding:6px;text-align:left;">Componente</th>
                    <th style="border:1px solid #ccc;padding:6px;text-align:left;">Resultado / Farol</th>
                </tr>
            </thead>
            <tbody>{linhas_ind}</tbody>
        </table>
        """

    secao_obs = ""
    if obs_texto and obs_texto.strip():
        obs_fmt = obs_texto.strip().replace("\n", "<br>")
        secao_obs = f"""
        <h4 style="color:#1a365d;margin-top:16px;margin-bottom:6px;">3. Pautas Formativas, Diagnóstico e Devolutivas</h4>
        <div style="border:1px solid #e2e8f0;background:#f8fafc;padding:10px;border-radius:4px;font-size:13px;">{obs_fmt}</div>
        """

    html_final = f"""
    <div style="background:#ffffff;border:1px solid #cbd5e1;border-radius:8px;padding:24px;box-shadow:0 2px 8px rgba(0,0,0,0.06);font-family:'Segoe UI',Arial,sans-serif;color:#1e293b;">
        <div style="text-align:center;border-bottom:2px solid #1e3a8a;padding-bottom:10px;margin-bottom:16px;">
            <div style="font-size:13px;font-weight:bold;">SECRETARIA DA EDUCAÇÃO DO ESTADO DE SÃO PAULO</div>
            <div style="font-size:12px;font-weight:bold;">UNIDADE REGIONAL DE ENSINO DE MIRACATU — EQUIPE DE ESPECIALISTAS EM CURRÍCULO (EEC)</div>
            <div style="font-size:11px;color:#475569;">PLANO DE TRABALHO / GUIA PEDAGÓGICO — ENTREGA ATÉ O 2º DIA ÚTIL DO MÊS</div>
        </div>
        <h3 style="text-align:center;color:#0f172a;margin:10px 0 16px 0;">PLANO DE TRABALHO — ACOMPANHAMENTO PEDAGÓGICO (GPS)</h3>
        <div style="font-size:13px;line-height:1.6;margin-bottom:14px;">
            <b>Especialista / PEC Responsável:</b> {nome_pec} ({email_pec})<br>
            <b>Pasta / Área de Atuação:</b> {pasta_pec} — <b>Componente:</b> {comp_pec}<br>
            <b>Unidade Escolar Prioritária Principal:</b> {escola_sel}<br>
            <b>Período / Mês de Referência:</b> {semana_str}
        </div>
        <h4 style="color:#1a365d;margin-bottom:6px;">1. Cronograma Mensal de Visitas, ATPCs e Ações Planejadas</h4>
        <table style="width:100%;border-collapse:collapse;font-size:12.5px;">
            <thead>
                <tr style="background:#f1f5f9;">
                    <th style="border:1px solid #ccc;padding:6px;text-align:left;">Data / Dia / Horário</th>
                    <th style="border:1px solid #ccc;padding:6px;text-align:left;">Escola / Local</th>
                    <th style="border:1px solid #ccc;padding:6px;text-align:left;">Ação Pedagógica (Resolução SEDUC 01/2026)</th>
                    <th style="border:1px solid #ccc;padding:6px;text-align:left;">Público-Alvo / ATPC / Encaminhamento</th>
                </tr>
            </thead>
            <tbody>{linhas_cron}</tbody>
        </table>
        {secao_ind}
        {secao_obs}
        <div style="margin-top:32px;display:flex;justify-content:space-around;text-align:center;font-size:12px;">
            <div>_________________________________________<br><b>PEC: {nome_pec}</b></div>
            <div>_________________________________________<br><b>CEC — Coordenador de Equipe Curricular</b></div>
        </div>
    </div>
    """
    return "\n".join(linha.lstrip() for linha in html_final.splitlines() if linha.strip())

def gerar_docx_plano(nome_pec, email_pec, pasta_pec, comp_pec, escola_sel, semana_str, cronograma_dias, obs_texto, df_prioridades_pec=None):
    doc = Document()

    header = doc.sections[0].header
    p_cab = header.paragraphs[0]
    p_cab.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = p_cab.add_run("SECRETARIA DA EDUCAÇÃO DO ESTADO DE SÃO PAULO\n")
    r1.bold = True
    r1.font.size = Pt(10)
    r2 = p_cab.add_run("UNIDADE REGIONAL DE ENSINO DE MIRACATU — EQUIPE DE ESPECIALISTAS EM CURRÍCULO (EEC)\n")
    r2.bold = True
    r2.font.size = Pt(9.5)
    r3 = p_cab.add_run("PLANO DE TRABALHO / GUIA PEDAGÓGICO — ENTREGA ATÉ O 2º DIA ÚTIL DO MÊS")
    r3.font.size = Pt(8.5)
    r3.font.color.rgb = RGBColor(90, 90, 90)

    titulo = doc.add_heading("PLANO DE TRABALHO — ACOMPANHAMENTO PEDAGÓGICO (GPS)", level=1)
    titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER

    p_info = doc.add_paragraph()
    p_info.add_run("Especialista / PEC Responsável: ").bold = True
    p_info.add_run(f"{nome_pec} ({email_pec})\n")
    p_info.add_run("Pasta / Área de Atuação: ").bold = True
    p_info.add_run(f"{pasta_pec} — Componente: {comp_pec}\n")
    p_info.add_run("Unidade Escolar Prioritária Principal: ").bold = True
    p_info.add_run(f"{escola_sel}\n")
    p_info.add_run("Período / Mês de Referência: ").bold = True
    p_info.add_run(f"{semana_str}\n")

    doc.add_heading("1. Cronograma Mensal de Visitas, ATPCs e Ações Planejadas", level=2)
    tabela = doc.add_table(rows=1, cols=4)
    tabela.style = "Table Grid"
    hdr = tabela.rows[0].cells
    hdr[0].text = "Data / Dia / Horário"
    hdr[1].text = "Escola / Local"
    hdr[2].text = "Ação Pedagógica (Resolução SEDUC 01/2026)"
    hdr[3].text = "Público-Alvo / ATPC / Encaminhamento"

    cron_ordenado = sorted(cronograma_dias, key=lambda x: x.get("data_iso", "9999-99-99"))
    for item in cron_ordenado:
        row_cells = tabela.add_row().cells
        row_cells[0].text = item.get("dia", "")
        row_cells[1].text = item.get("local", "")
        row_cells[2].text = item.get("acao", "")
        row_cells[3].text = item.get("publico", "")

    if df_prioridades_pec is not None and not df_prioridades_pec.empty:
        doc.add_heading("2. Indicadores Prioritários da Sua Pasta de Atuação (Avaliações, Frequência e Plataformas)", level=2)
        t_ind = doc.add_table(rows=1, cols=5)
        t_ind.style = "Table Grid"
        for idx, col_n in enumerate(["Escola", "Subcategoria / Período", "Turma / Estudante", "Componente", "Resultado / Farol"]):
            t_ind.rows[0].cells[idx].text = col_n
        for _, r_i in df_prioridades_pec.head(15).iterrows():
            rc = t_ind.add_row().cells
            rc[0].text = str(r_i.get("Escola", "-"))
            rc[1].text = f"{r_i.get('Subcategoria', '-')} ({r_i.get('Periodo', '-')})"
            rc[2].text = f"{r_i.get('Turma', '-')} | {r_i.get('Estudante', '-')}"
            rc[3].text = str(r_i.get("Componente", "-"))
            rc[4].text = f"{formatar_pct_str(r_i.get('Proficiencia_Pct'))} - {r_i.get('Nivel', '-')}"

    if obs_texto.strip():
        doc.add_heading("3. Pautas Formativas, Diagnóstico e Devolutivas", level=2)
        doc.add_paragraph(obs_texto.strip())

    doc.add_paragraph("\n")
    p_ass = doc.add_paragraph()
    p_ass.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ass.add_run("_________________________________________          _________________________________________\n")
    p_ass.add_run(f"PEC: {nome_pec}                                    CEC — Coordenador de Equipe Curricular")

    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf

def enviar_email_gps(destinatarios, assunto, corpo_texto, anexo_bytes, nome_anexo):
    if "COLE_AQUI" in SENHA_APP_GMAIL or "seu.email" in EMAIL_DISPARADOR:
        return False, "Configure EMAIL_DISPARADOR e SENHA_APP_GMAIL no código ou Secrets para habilitar o envio automático."
    try:
        msg = EmailMessage()
        msg["Subject"] = assunto
        msg["From"] = EMAIL_DISPARADOR
        msg["To"] = ", ".join(destinatarios)
        msg.set_content(corpo_texto)
        msg.add_attachment(
            anexo_bytes.getvalue(),
            maintype="application",
            subtype="vnd.openxmlformats-officedocument.wordprocessingml.document",
            filename=nome_anexo
        )
        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as smtp:
            smtp.login(EMAIL_DISPARADOR, SENHA_APP_GMAIL)
            smtp.send_message(msg)
        return True, "Plano enviado com sucesso!"
    except Exception as e:
        return False, f"Falha no envio do e-mail: {e}"

# ==============================================================================
# AUTENTICAÇÃO E SESSÃO
# ==============================================================================
if "autenticado" not in st.session_state:
    st.session_state["autenticado"] = False
    st.session_state["usuario_nome"] = ""
    st.session_state["usuario_email"] = ""
    st.session_state["usuario_pasta"] = "QUALIDADE DA AULA"
    st.session_state["usuario_componente"] = "Todos"
    st.session_state["usuario_escolas"] = []
    st.session_state["cronograma_semana"] = []

# Acesso temporário exclusivo para desenvolvimento; remover após configurar OAuth.
# Credenciais ficam somente em Streamlit Secrets, nunca em planilhas públicas.
EMAIL_UNICO_GPS = str(st.secrets.get("GPS_ADMIN_EMAIL", "")).strip().lower()
HASH_UNICO_GPS = str(st.secrets.get("GPS_ADMIN_PASSWORD_HASH", "")).strip()


def validar_hash_gps(senha, registro):
    """Valida PBKDF2-SHA256 com comparação em tempo constante."""
    try:
        algoritmo, iteracoes, salt_hex, hash_hex = str(registro).strip().split("$")
        if algoritmo != "pbkdf2_sha256" or not 600000 <= int(iteracoes) <= 2000000:
            return False
        calculado = hashlib.pbkdf2_hmac(
            "sha256", senha.encode("utf-8"), bytes.fromhex(salt_hex), int(iteracoes)
        )
        return hmac.compare_digest(calculado, bytes.fromhex(hash_hex))
    except (ValueError, TypeError, OverflowError):
        return False


if not st.session_state["autenticado"]:
    st.title("🧭 GPS — Guia Pedagógico Semanal")
    st.subheader("Unidade Regional de Ensino de Miracatu — SEDUC-SP")
    st.markdown("---")
    col_esq, col_centro, col_dir = st.columns([1, 2, 1])
    with col_centro:
        with st.form("form_login_gps"):
            st.markdown("### Acesso temporário — Coordenação")
            email_in = st.text_input("E-mail institucional")
            senha_in = st.text_input("Senha provisória do GPS", type="password")
            entrar = st.form_submit_button("Entrar no Sistema GPS", use_container_width=True)

        if entrar:
            email_normalizado = email_in.strip().lower()
            if not EMAIL_UNICO_GPS or not HASH_UNICO_GPS:
                st.error("Autenticação não configurada. Verifique os Secrets do aplicativo.")
            elif (email_normalizado != EMAIL_UNICO_GPS or not senha_in
                  or not validar_hash_gps(senha_in, HASH_UNICO_GPS)):
                st.error("Acesso não autorizado ou credenciais inválidas.")
            else:
                # Perfil fixo de coordenação: não depende da aba Usuarios.
                st.session_state["autenticado"] = True
                st.session_state["usuario_nome"] = "Coordenação"
                st.session_state["usuario_email"] = EMAIL_UNICO_GPS
                st.session_state["usuario_pasta"] = "CEC"
                st.session_state["usuario_componente"] = "Todos"
                st.session_state["usuario_escolas"] = []
                st.rerun()
    st.stop()

# ==============================================================================
# CARREGAMENTO GLOBAL DOS DADOS DO DRIVE
# ==============================================================================
pasta_atual = st.session_state["usuario_pasta"]
comp_atual = st.session_state["usuario_componente"]
escolas_usuario = st.session_state["usuario_escolas"]
eh_cec_ou_at = pasta_atual in ["CEC", "AT"]
eh_pec_qualidade = pasta_atual == "QUALIDADE DA AULA"
eh_recomposicao = pasta_atual == "RECOMPOSICAO"

df_ind_global, df_curs_global, df_atpc_drive, df_planos_drive, df_termos_drive, qtd_arqs_drive = (
    sincronizar_pasta_drive_completo(ID_PASTA_DRIVE_GPS, GOOGLE_DRIVE_API_KEY)
    if ("COLE_AQUI" not in GOOGLE_DRIVE_API_KEY or st.secrets.get("gcp_service_account", None)) else (pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), 0)
)

# Frequência local: disponibiliza os dados oficiais também nas telas de indicadores,
# independentemente da autenticação do Google Drive.
@st.cache_data(ttl=300, show_spinner=False)
def gps_frequencia_local():
    raiz = pathlib.Path(__file__).resolve().parent
    arq_freq = raiz / "GPS_frequencia_escolas_2026.csv"
    arq_cad = raiz / "GPS_cadastro_40_unidades.csv"
    if not arq_freq.exists() or not arq_cad.exists():
        return pd.DataFrame()
    try:
        freq = pd.read_csv(arq_freq, dtype={"codigo_seduc": str}, encoding="utf-8-sig")
        cad = pd.read_csv(arq_cad, dtype={"codigo_seduc": str}, encoding="utf-8-sig")
        freq["codigo_seduc"] = freq["codigo_seduc"].astype(str).str.strip()
        cad["codigo_seduc"] = cad["codigo_seduc"].astype(str).str.strip()
        dados = freq.merge(cad[["codigo_seduc", "escola"]].drop_duplicates("codigo_seduc"), on="codigo_seduc", how="inner")
        dados["frequencia_pct"] = pd.to_numeric(dados["frequencia_pct"], errors="coerce")
        dados = dados[dados["frequencia_pct"].between(0, 100)].drop_duplicates("codigo_seduc", keep="last")
        return pd.DataFrame({
            "Tipo_Indicador": "FREQUENCIA", "Subcategoria": "Frequência Escolar",
            "Periodo": dados["periodo"].fillna("Período não confirmado").values if "periodo" in dados else "Período não confirmado (arquivo local)", "Nivel_Granularidade": "ESCOLA",
            "Escola": dados["escola"].values, "Turma": "Consolidado da Escola",
            "Estudante": "Consolidado Escola", "Professor": "", "Recomposicao": "",
            "Componente": "Frequência", "Proficiencia_Pct": dados["frequencia_pct"].values,
            "Participacao_Pct": float("nan"), "Nivel": "",
        })
    except (OSError, ValueError, KeyError, pd.errors.ParserError) as exc:
        st.warning(f"Não foi possível carregar a frequência local: {exc}")
        return pd.DataFrame()

@st.cache_data(ttl=300, show_spinner=False)
def gps_frequencia_turmas_local():
    raiz = pathlib.Path(__file__).resolve().parent
    arquivo = raiz / "GPS_frequencia_turmas_2026.csv"
    cadastro = raiz / "GPS_cadastro_40_unidades.csv"
    if not arquivo.exists() or not cadastro.exists():
        return pd.DataFrame()
    try:
        turmas = pd.read_csv(arquivo, dtype={"codigo_seduc": str, "id_turma": str}, encoding="utf-8-sig")
        cad = pd.read_csv(cadastro, dtype={"codigo_seduc": str}, encoding="utf-8-sig")
        turmas = turmas.merge(cad[["codigo_seduc", "escola"]].drop_duplicates("codigo_seduc"), on="codigo_seduc", how="inner")
        return pd.DataFrame({
            "Tipo_Indicador": "FREQUENCIA", "Subcategoria": "Frequência Escolar",
            "Periodo": turmas["periodo"].values, "Nivel_Granularidade": "TURMA",
            "Escola": turmas["escola"].values, "Turma": turmas["turma"].values,
            "Estudante": "", "Professor": "", "Recomposicao": "",
            "Componente": "Frequência", "Proficiencia_Pct": turmas["frequencia_pct"].values,
            "Participacao_Pct": float("nan"), "Nivel": "",
        })
    except (OSError, ValueError, KeyError, pd.errors.ParserError):
        return pd.DataFrame()

freq_local_gps = gps_frequencia_local()
if not freq_local_gps.empty:
    if df_ind_global.empty:
        df_ind_global = freq_local_gps
    else:
        # O Drive tem precedência se trouxer frequência real; evita duplicidade.
        codigos_existentes = set()
        drive_freq = df_ind_global[df_ind_global["Tipo_Indicador"] == "FREQUENCIA"]
        nomes_drive = set(drive_freq["Escola"].astype(str).map(normalizar_texto))
        locais_novos = freq_local_gps[~freq_local_gps["Escola"].astype(str).map(normalizar_texto).isin(nomes_drive)]
        if not locais_novos.empty:
            df_ind_global = pd.concat([df_ind_global, locais_novos], ignore_index=True)

# Consolida base de ATPC (Sheets + Drive + Upload na sessão)
dfs_atpc_lista = [d for d in [df_atpc_sheets, df_atpc_drive] if not d.empty]
df_atpc_global = pd.concat(dfs_atpc_lista, ignore_index=True).drop_duplicates() if dfs_atpc_lista else pd.DataFrame()

freq_turmas_gps = gps_frequencia_turmas_local()
if not freq_turmas_gps.empty:
    df_ind_global = pd.concat([df_ind_global, freq_turmas_gps], ignore_index=True)

df_ind_usuario = (
    df_ind_global if eh_cec_ou_at
    else filtrar_indicadores_por_pec(
        df_ind_global,
        pasta_atual,
        comp_atual,
        escolas_usuario if eh_pec_qualidade else None,
        df_pastas_raw=df_pastas_raw
    )
)

# ==============================================================================
# BARRA LATERAL E PAINEL PRINCIPAL
# ==============================================================================
with st.sidebar:
    st.markdown("## 🧭 GPS — URE Miracatu")
    st.write(f"**Especialista:** {st.session_state['usuario_nome']}")
    st.write(f"**Pasta:** {pasta_atual}")
    st.write(f"**Área / Componente:** {comp_atual}")

    hoje = date.today()
    limite_2du = obter_segundo_dia_util(hoje.year, hoje.month)
    st.info(f"📅 **Prazo Plano de Trabalho:** até o 2º dia útil ({limite_2du.strftime('%d/%m/%Y')})")

    st.markdown("---")
    st.markdown("### Navegação")
    # Menu hierárquico: botões com callbacks, sem expanders aninhados.
    grupos_gps = {
        "Gestão Territorial": {"Mapa e unidades": ["Visão Regional", "Ficha da Escola", "Cadastro das Unidades"], "Deslocamentos": ["Rotas e Distâncias", "Cobertura Territorial"]},
        "Planejamento": {"Plano de Trabalho": ["Plano de Trabalho PEC", "Planner Mensal"], "Agenda e Calendário": None},
        "Avaliações": {"Avaliações externas": ["SARESP", "SAEB", "ENEM e Simulados"], "Avaliações da rede": ["Prova Paulista", "Avaliação Diagnóstica"]},
        "Frequência Escolar": {"Monitoramento": ["Geral URE", "Escolas", "Turmas"]},
        "Plataformas Digitais": {"Indicadores por plataforma": ["Tarefa SP", "Leia SP", "Redação Paulista", "Matific Anos Finais", "Khan Academy", "Speak", "Open English", "Elefante Letrado", "Matific Anos Iniciais", "Alura", "Robótica", "Programação"]},
        "Diretrizes": {"Diretrizes das Pastas": None},
    }
    if eh_cec_ou_at:
        grupos_gps["Gestão CEC"] = {"Monitoramento": ["Painel Exclusivo CEC", "Acompanhamentos", "Relatórios"]}
        grupos_gps["Gestão do Sistema"] = {"Armazenamento": ["Administração — Fontes de Dados"]}
    if pasta_atual == "CEC":
        grupos_gps["Gestão do Sistema"]["Integrações"] = ["Testes de conexão"]
    destinos_permitidos = {item for grupo in grupos_gps.values() for sub, folhas in grupo.items() for item in (folhas or [sub])}
    if st.session_state.get("gps_destino") not in destinos_permitidos:
        st.session_state["gps_destino"] = "Visão Regional"
    st.session_state.setdefault("gps_menu_grupo", None)
    st.session_state.setdefault("gps_menu_sub", None)

    def gps_abrir_grupo(grupo):
        st.session_state["gps_menu_grupo"] = None if st.session_state["gps_menu_grupo"] == grupo else grupo
        st.session_state["gps_menu_sub"] = None

    def gps_abrir_sub(sub):
        st.session_state["gps_menu_sub"] = None if st.session_state["gps_menu_sub"] == sub else sub

    def gps_escolher_destino(item):
        st.session_state["gps_destino"] = item

    st.markdown("""<style>
    [data-testid="stSidebar"] [data-testid="stVerticalBlock"]:has(> [class*="st-key-gpsnav_"]) {row-gap:0!important;gap:0!important;}
    [data-testid="stSidebar"] [data-testid="stElementContainer"]:has([class*="st-key-gpsnav_"]) {margin:0!important;}
    [data-testid="stSidebar"] [class*="st-key-gpsnav_"] button {display:flex!important;align-items:center!important;justify-content:flex-start!important;text-align:left!important;width:100%!important;min-height:42px;border-radius:0!important;margin:0!important;box-shadow:none!important;border:0!important;border-bottom:1px solid #dce5d7!important;padding:9px 12px!important;gap:8px!important;}
    [data-testid="stSidebar"] [class*="st-key-gpsnav_"] button p {font-size:14px!important;text-align:left!important;line-height:1.3!important;}
    [data-testid="stSidebar"] [class*="st-key-gpsnav_g_"] button {background:#387324!important;color:#fff!important;min-height:50px;font-weight:700!important;}
    [data-testid="stSidebar"] [class*="st-key-gpsnav_g_"] button p {color:#fff!important;font-weight:700!important;}
    [data-testid="stSidebar"] [class*="st-key-gpsnav_s_"] button {background:#f0f3ed!important;color:#30452a!important;padding-left:13px!important;}
    [data-testid="stSidebar"] [class*="st-key-gpsnav_s_"] button[kind="primary"] {background:#c3deb5!important;}
    [data-testid="stSidebar"] [class*="st-key-gpsnav_s_"][class*="_direct"] button[kind="primary"] {border-left:4px solid #387324!important;}
    [data-testid="stSidebar"] [class*="st-key-gpsnav_l_"] button {background:#fff!important;color:#344638!important;border-left:4px solid #c3deb5!important;padding-left:24px!important;}
    [data-testid="stSidebar"] [class*="st-key-gpsnav_l_"] button[kind="primary"] {background:#eaf2e5!important;border-left-color:#387324!important;}
    [data-testid="stSidebar"] [class*="st-key-gpsnav_"][class*="_closed"] button::after,
    [data-testid="stSidebar"] [class*="st-key-gpsnav_"][class*="_open"] button::after {content:'';display:block;width:8px;height:8px;border-right:2px solid currentColor;border-bottom:2px solid currentColor;transform:rotate(-45deg);margin-left:auto;margin-right:5px;flex-shrink:0;}
    [data-testid="stSidebar"] [class*="st-key-gpsnav_"][class*="_open"] button::after {transform:rotate(45deg);}
    [data-testid="stSidebar"] [class*="st-key-gpsnav_"] button:hover {filter:brightness(.96);}
    [data-testid="stSidebar"] [class*="st-key-gpsnav_"] button:focus-visible {outline:2px solid #82977e!important;outline-offset:-3px!important;}
    [data-testid="stSidebar"] .st-key-gpsnav_stack, [data-testid="stSidebar"] .st-key-gpsnav_stack [data-testid="stVerticalBlock"], [data-testid="stSidebar"] .st-key-gpsnav_stack [data-testid="stVerticalBlockBorderWrapper"] {gap:0!important;row-gap:0!important;margin:0!important;padding:0!important;}
    [data-testid="stSidebar"] .st-key-gpsnav_stack [data-testid="stElementContainer"], [data-testid="stSidebar"] .st-key-gpsnav_stack [data-testid="stButton"] {margin:0!important;padding:0!important;min-height:0!important;}
    [data-testid="stSidebar"] .st-key-gpsnav_stack {border-radius:5px 5px 0 0;overflow:hidden;}
    [data-testid="stSidebar"] .st-key-gpsnav_stack button {justify-content:flex-start!important;align-items:center!important;text-align:left!important;min-height:0!important;height:44px!important;padding:0 12px!important;}
    [data-testid="stSidebar"] .st-key-gpsnav_stack button > div, [data-testid="stSidebar"] .st-key-gpsnav_stack button [data-testid="stMarkdownContainer"] {flex:1 1 auto!important;width:auto!important;min-width:0!important;display:block!important;text-align:left!important;justify-content:flex-start!important;}
    [data-testid="stSidebar"] .st-key-gpsnav_stack button p {margin:0!important;text-align:left!important;font-size:14px!important;}
    [data-testid="stSidebar"] .st-key-gpsnav_stack [class*="st-key-gpsnav_g_"] button {height:50px!important;}
    [data-testid="stSidebar"] .st-key-gpsnav_stack [class*="st-key-gpsnav_s_"] button {height:49px!important;}
    [data-testid="stSidebar"] .st-key-gpsnav_stack [class*="st-key-gpsnav_s_"][class*="_open"] button {background:#c3deb5!important;}
    [data-testid="stSidebar"] .st-key-gpsnav_stack [class*="st-key-gpsnav_l_"] button {height:41px!important;padding-left:24px!important;}
    [data-testid="stSidebar"] .st-key-gpsnav_stack [class*="st-key-gpsnav_l_"] button p {font-size:13px!important;}
    </style>""", unsafe_allow_html=True)
    with st.container(key="gpsnav_stack"):
        for i, (grupo, subgrupos) in enumerate(grupos_gps.items()):
            aberto = st.session_state["gps_menu_grupo"] == grupo
            with st.container(key=f"gpsnav_g_{i}_{'open' if aberto else 'closed'}"):
                st.button(grupo, key=f"gps_g_{i}", use_container_width=True, on_click=gps_abrir_grupo, args=(grupo,))
            if aberto:
                for j, (sub, folhas) in enumerate(subgrupos.items()):
                    expandido = st.session_state["gps_menu_sub"] == sub
                    with st.container(key=f"gpsnav_s_{i}_{j}_{('open' if expandido else 'closed') if folhas else 'direct'}"):
                        st.button(sub, key=f"gps_s_{i}_{j}", use_container_width=True, type="primary" if (expandido if folhas else st.session_state["gps_destino"] == sub) else "secondary", on_click=gps_abrir_sub if folhas else gps_escolher_destino, args=(sub,))
                    if folhas and expandido:
                        for k, item in enumerate(folhas):
                            with st.container(key=f"gpsnav_l_{i}_{j}_{k}"):
                                st.button(item, key=f"gps_l_{i}_{j}_{k}", use_container_width=True, type="primary" if st.session_state["gps_destino"] == item else "secondary", on_click=gps_escolher_destino, args=(item,))
    destino_gps = st.session_state["gps_destino"]
    territoriais = [item for folhas in grupos_gps["Gestão Territorial"].values() for item in folhas]
    pagina_gps = ("🗺️ Mapa Territorial" if destino_gps in territoriais else
                  "📁 Fontes de Dados" if destino_gps == "Administração — Fontes de Dados" else
                  "📋 Planejamento e Indicadores")
    st.markdown("---")
    if st.button("🚪 Sair / Trocar Usuário", use_container_width=True):
        st.session_state["autenticado"] = False
        st.rerun()

# ==============================================================================
# MAPA TERRITORIAL — HOME (cadastro validado por código SEDUC)
# ==============================================================================
# Mapa: geometrias oficiais consultadas ao IBGE; seleção por clique e ficha da unidade.
@st.cache_data(ttl=86400, show_spinner=False)
def gps_limites_ibge():
    """Retorna GeoJSON somente dos seis municípios; falha explícita sem polígonos fictícios."""
    nomes = {"MIRACATU", "IGUAPE", "ITARIRI", "JUQUIA", "PEDRO DE TOLEDO", "ILHA COMPRIDA"}
    try:
        url = "https://servicodados.ibge.gov.br/api/v1/localidades/estados/35/municipios"
        with urllib.request.urlopen(url, timeout=12) as resp:
            municipios_ibge = json.load(resp)
        codigos = {normalizar_texto(x["nome"]): str(x["id"]) for x in municipios_ibge}
        features = []
        for nome in sorted(nomes):
            codigo = codigos.get(nome)
            if not codigo:
                raise ValueError(f"Município não localizado no IBGE: {nome}")
            url_geo = f"https://servicodados.ibge.gov.br/api/v3/malhas/municipios/{codigo}?formato=application/vnd.geo+json&qualidade=minima"
            with urllib.request.urlopen(url_geo, timeout=15) as resp:
                geometria = json.load(resp)
            if geometria.get("type") == "FeatureCollection":
                geo = geometria["features"][0]["geometry"]
            elif geometria.get("type") == "Feature":
                geo = geometria["geometry"]
            else:
                geo = geometria
            if not geo or geo.get("type") not in ("Polygon", "MultiPolygon"):
                raise ValueError(f"Geometria inválida: {nome}")
            features.append({"type":"Feature", "geometry":geo, "properties":{"municipio":nome}})
        return {"type":"FeatureCollection", "features":features}, None
    except Exception as exc:
        return None, str(exc)


def gps_centroide_rotulo_municipio(geometria):
    """Centroide ponderado dos anéis externos, para rotulagem visual (não geodésica)."""
    poligonos = ([geometria["coordinates"]] if geometria["type"] == "Polygon"
                 else geometria["coordinates"])
    partes = []
    for poligono in poligonos:
        anel = poligono[0]
        area_dupla = cx = cy = 0.0
        for i in range(len(anel) - 1):
            x0, y0 = anel[i]
            x1, y1 = anel[i + 1]
            cruz = x0 * y1 - x1 * y0
            area_dupla += cruz
            cx += (x0 + x1) * cruz
            cy += (y0 + y1) * cruz
        if abs(area_dupla) > 1e-12:
            partes.append((abs(area_dupla), cx / (3 * area_dupla), cy / (3 * area_dupla)))
    if not partes:
        raise ValueError("Geometria sem área para posicionar o nome do município")
    total = sum(parte[0] for parte in partes)
    return (sum(a * x for a, x, y in partes) / total,
            sum(a * y for a, x, y in partes) / total)


def gps_identificar_escola(texto, cadastro):
    """Correspondência conservadora; códigos SEDUC prevalecem sobre nomes."""
    texto = str(texto or "")
    for _, escola in cadastro.iterrows():
        codigo = str(escola["codigo_seduc"])
        if re.search(r"(?<!\d)" + re.escape(codigo) + r"(?!\d)", texto):
            return codigo
    texto_norm = normalizar_texto(texto)
    # Ignore generic prefix and titles; compare distinctive school name tokens.
    texto_norm = re.sub(r"\b(ESCOLA|ESTADUAL|EE|PROFESSORA?|PREFEITO|ENGENHEIRO|DE|DA|DO|DOS|DAS)\b", " ", texto_norm)
    texto_norm = " ".join(texto_norm.split())
    achados = []
    for _, escola in cadastro.iterrows():
        nome = normalizar_texto(str(escola["escola"]))
        nome = re.sub(r"\b(ESCOLA|ESTADUAL|EE|PROFESSORA?|PREFEITO|ENGENHEIRO|DE|DA|DO|DOS|DAS)\b", " ", nome)
        nome = " ".join(nome.split())
        if len(nome) >= 6 and (nome in texto_norm or texto_norm in nome and len(texto_norm) >= 9):
            achados.append(str(escola["codigo_seduc"]))
    return achados[0] if len(achados) == 1 else None


# Ultimate Pro: distância rodoviária via OSRM; falha não é substituída por quilometragem fictícia.
@st.cache_data(ttl=86400, show_spinner=False)
def gps_distancia_rota(pontos):
    """Retorna km e minutos por percurso rodoviário; None se serviço indisponível."""
    if len(pontos) < 2:
        return 0.0, 0.0
    coords = ";".join(f"{float(lon):.6f},{float(lat):.6f}" for lat, lon in pontos)
    url = f"https://router.project-osrm.org/route/v1/driving/{coords}?overview=false&steps=false"
    try:
        with urllib.request.urlopen(urllib.request.Request(url, headers={"User-Agent":"GPS-URE-Miracatu/1.0"}), timeout=8) as response:
            data = json.load(response)
        if data.get("code") == "Ok" and data.get("routes"):
            rota = data["routes"][0]
            return round(rota["distance"] / 1000, 1), round(rota["duration"] / 60)
    except Exception:
        pass
    return None, None


def gps_distancia_direta(p1, p2):
    from math import radians, sin, cos, asin, sqrt
    a, b = p1; c, d = p2
    dl = radians(c-a); dn = radians(d-b)
    h = sin(dl/2)**2 + cos(radians(a))*cos(radians(c))*sin(dn/2)**2
    return round(12742 * asin(sqrt(h)), 1)


def gps_resumo_quilometragem(agenda, cadastro, sede=(-24.285437,-47.458814)):
    """Cada PEC/dia: URE -> escolas na ordem do horário quando informado -> URE."""
    cols = ["PEC", "Data", "Escolas", "Visitas previstas", "Km rodoviários", "Minutos estimados", "Situação da rota"]
    if agenda.empty:
        return pd.DataFrame(columns=cols)
    coords = {str(r["codigo_seduc"]):(float(r["latitude"]),float(r["longitude"])) for _,r in cadastro.iterrows()}
    saida=[]
    for (pec, dia), grupo in agenda.groupby(["PEC", "Data"]):
        grupo = grupo.sort_values("Horário", kind="stable")
        codigos = list(dict.fromkeys(str(x) for x in grupo["codigo_seduc"] if str(x) in coords))
        if not codigos:
            continue
        pontos = [sede] + [coords[c] for c in codigos] + [sede]
        km, minutos = gps_distancia_rota(tuple(pontos))
        saida.append({"PEC":pec,"Data":dia,"Escolas":len(codigos),"Visitas previstas":len(grupo),
                      "Km rodoviários":km,"Minutos estimados":minutos,
                      "Situação da rota":"Calculada (estimativa)" if km is not None else "Rota indisponível"})
    return pd.DataFrame(saida,columns=cols)


def gps_carregar_agenda_consolidada(cadastro):
    """Agenda normalizada, auditável, opcional; nunca confunde plano de ação com visita datada."""
    from pathlib import Path
    arq = Path(__file__).resolve().parent / "GPS_agenda_pecs_novembro_2026_COMPLETA.csv"
    cols = ["codigo_seduc", "PEC", "Pasta", "Data", "Atividade", "Fonte", "Situação", "Objetivo", "Horário"]
    if not arq.exists():
        st.warning("Agenda de visitas não encontrada: envie GPS_agenda_pecs_novembro_2026_COMPLETA.csv para a mesma pasta do app.py no GitHub. Sem esse arquivo, o mapa não consegue mostrar visitas programadas que não estejam nos planos já importados.")
        return pd.DataFrame(columns=cols)
    try:
        base = pd.read_csv(arq, dtype=str, keep_default_na=False, encoding="utf-8-sig")
        obrig = {"PEC", "Data", "Escola", "Atividade", "Objetivo", "Fonte"}
        if not obrig.issubset(base.columns):
            st.warning("Agenda consolidada incompleta: faltam colunas " + ", ".join(sorted(obrig-set(base.columns))))
            return pd.DataFrame(columns=cols)
        saida = []
        ignorados = []
        for indice, r in base.iterrows():
            data = pd.to_datetime(str(r["Data"]), format="%d/%m/%Y", errors="coerce")
            codigo = str(r.get("codigo_seduc", "")).strip()
            if codigo not in set(cadastro["codigo_seduc"].astype(str)):
                codigo = gps_identificar_escola(r["Escola"], cadastro)
            if pd.isna(data) or not codigo:
                ignorados.append({"linha_csv": indice + 2, "PEC": r.get("PEC", ""),
                                  "Escola": r.get("Escola", ""), "Data": r.get("Data", ""),
                                  "Motivo": "Data inválida" if pd.isna(data) else "Escola não identificada com segurança"})
                continue
            saida.append({"codigo_seduc": codigo, "PEC": r["PEC"], "Pasta": r.get("Pasta", "Não informada"),
                "Data": data.date(), "Atividade": r["Atividade"], "Fonte": r["Fonte"],
                "Situação": "Programada", "Objetivo": r["Objetivo"], "Horário": r.get("Horário", "Não informado")})
        if ignorados:
            st.warning(f"Agenda: {len(ignorados)} registro(s) não foram reconhecidos. Confira as linhas abaixo.")
            with st.expander("Ver registros rejeitados da agenda"):
                st.dataframe(pd.DataFrame(ignorados), hide_index=True, use_container_width=True)
        return pd.DataFrame(saida, columns=cols)
    except Exception as exc:
        st.warning(f"Não foi possível ler a agenda consolidada: {exc}")
        return pd.DataFrame(columns=cols)


def gps_agenda_planos(df_planos, cadastro):
    """Exibe somente informações comprovadas; resumo sem data não vira visita de hoje."""
    if df_planos is None or df_planos.empty:
        return pd.DataFrame(columns=["codigo_seduc", "PEC", "Pasta", "Data", "Atividade", "Fonte", "Situação", "Objetivo", "Horário"])
    registros = []
    for _, r in df_planos.iterrows():
        data_txt = str(r.get("Data_Visita", r.get("Data_Prevista", r.get("Data", ""))))
        data_dt = pd.to_datetime(data_txt, dayfirst=True, errors="coerce")
        if pd.isna(data_dt):
            continue  # Data_Envio não é data da visita.
        codigo = gps_identificar_escola(str(r.get("Escola", "")), cadastro)
        if not codigo:
            continue
        registros.append({"codigo_seduc":codigo, "PEC":str(r.get("PEC", "Não informado")),
                          "Pasta":str(r.get("Pasta", r.get("Área", "Não informada"))),
                          "Data":data_dt.date(),
                          "Atividade":str(r.get("Atividade", r.get("Objetivo", "Não detalhada no plano"))),
                          "Fonte":str(r.get("Arquivo_Plano", "Plano de Trabalho")),
                          "Situação":"Programada",
                          "Objetivo":str(r.get("Objetivo", r.get("Foco", "Não informado"))),
                          "Horário":str(r.get("Horário", r.get("Horario", "Não informado")))})
    return pd.DataFrame(registros, columns=["codigo_seduc", "PEC", "Pasta", "Data", "Atividade", "Fonte", "Situação", "Objetivo", "Horário"])


def gps_total_anual_termos(codigo_seduc, ano, termos, cadastro):
    """Conta visitas comprovadas por termo, sem confundir planejamento e execução."""
    if termos is None or termos.empty or not {"PEC", "Escola", "Data_Visita"}.issubset(termos.columns):
        return 0
    chaves = set()
    for _, termo in termos.iterrows():
        dia = gps_data_segura(termo.get("Data_Visita"))
        pec = gps_chave_pec(termo.get("PEC", ""))
        if dia is None or dia.year != ano or not pec:
            continue
        codigo = gps_identificar_escola(str(termo.get("Escola", "")), cadastro)
        if str(codigo) == str(codigo_seduc):
            chaves.add((str(codigo), pec, dia))
    return len(chaves)


@st.cache_data(ttl=300, show_spinner=False)
def gps_cadastro_gestores():
    """Cadastro extraído das fichas gerenciais SEDUC; não confunde códigos de escolas."""
    arquivo = pathlib.Path(__file__).resolve().parent / "GPS_cadastro_40_unidades_ENRIQUECIDO.csv"
    if not arquivo.is_file():
        return pd.DataFrame()
    try:
        df = pd.read_csv(arquivo, dtype=str, encoding="utf-8-sig").fillna("")
        df.columns = [str(c).strip() for c in df.columns]
        if "codigo_seduc" not in df.columns:
            return pd.DataFrame()
        df["codigo_seduc"] = df["codigo_seduc"].str.strip().str.replace(r"\.0$", "", regex=True)
        return df[df["codigo_seduc"].ne("")].drop_duplicates("codigo_seduc", keep="last")
    except (OSError, ValueError, pd.errors.ParserError):
        return pd.DataFrame()


def gps_gestores_escola(codigo):
    base = gps_cadastro_gestores()
    if base.empty:
        return None
    linhas = base.loc[base["codigo_seduc"] == str(codigo).strip()]
    return linhas.iloc[0] if not linhas.empty else None


def gps_ficha_escola(registro, agenda, termos, data_referencia=None, cadastro=None):
    """V11 Plus: painel da escola com menu lateral e cartões temáticos.

    Não cria indicadores não recebidos e não confunde plano com execução.
    """
    from html import escape as _esc
    escola = str(registro.get("escola", "Escola"))
    codigo = str(registro.get("codigo_seduc", ""))
    data_referencia = data_referencia or date.today()
    mes, ano = data_referencia.month, data_referencia.year
    st.markdown("""<style>
    .gps11-title{font-size:1.45rem;font-weight:800;color:#17313d;margin-bottom:4px}
    .gps11-card{padding:18px 17px;border-radius:17px;border:1px solid rgba(24,45,56,.08);min-height:145px}
    .gps11-card .gps11-label{font-size:.88rem;font-weight:700;letter-spacing:.01em}
    .gps11-card .gps11-number{font-size:2rem;font-weight:800;margin:12px 0 2px}
    .gps11-card .gps11-note{font-size:.8rem;opacity:.8}
    .gps11-blue{background:#e8f3fc;color:#174d78}
    .gps11-purple{background:#f0eafb;color:#57328a}
    .gps11-orange{background:#fff1e3;color:#8b4a0c}
    .gps11-green{background:#e6f4ee;color:#126344}
    .gps11-teal{background:#e5f5f4;color:#125f67}
    .gps11-red{background:#fcebed;color:#9d3441}
    </style>""", unsafe_allow_html=True)
    st.markdown(f'<div class="gps11-title">🏫 {_esc(escola)}</div>', unsafe_allow_html=True)
    st.caption(f'{registro.get("municipio", "")} · Código SEDUC {codigo} · {registro.get("tipo", "")}')
    if agenda is None or agenda.empty or "codigo_seduc" not in agenda:
        itens = pd.DataFrame()
    else:
        itens = agenda[agenda["codigo_seduc"].astype(str) == codigo].copy()
    if not itens.empty:
        datas = pd.to_datetime(itens["Data"], errors="coerce")
        itens_mes = itens[(datas.dt.month == mes) & (datas.dt.year == ano)].copy()
        itens_dia = itens[datas.dt.date == data_referencia].copy()
    else:
        itens_mes, itens_dia = pd.DataFrame(), pd.DataFrame()
    st.caption(f'Consulta de {mes:02d}/{ano} · {len(itens_mes)} visita(s) programada(s) nos dados carregados · {len(itens_dia)} na data selecionada')
    gps_painel_farol_escola(codigo)
    lateral, conteudo = st.columns([1, 3], gap="large")
    secoes = {
        "🏫 Identificação": ["Dados da unidade", "Equipe gestora", "Matrículas e turmas"],
        "👥 Frequência Escolar": ["Frequência geral", "Frequência por turma", "Turmas prioritárias"],
        "📊 Avaliações": ["Raio-X Pedagógico", "Prova Paulista", "SARESP", "SAEB", "Avaliação Diagnóstica", "ENEM e Simulados"],
        "💻 Plataformas Digitais": ["Visão geral", "Tarefa SP", "Leia SP", "Redação Paulista", "Matific", "Khan Academy", "Speak / Open English", "Alura e Tecnologia"],
        "📅 Acompanhamentos": ["Visitas acumuladas no ano", "Visitas do dia", "Visitas do mês", "Termos de Visita", "Justificativas", "Pendências documentais"],
    }
    with lateral:
        st.markdown("**Navegação da escola**")
        grupo = st.radio("Área", list(secoes), key="gps11_area", label_visibility="collapsed")
        subitem = st.radio("Subitem", secoes[grupo], key=f"gps11_sub_{grupo}", label_visibility="collapsed")
    # Indicadores escolares vinculados ao código SEDUC, sem depender do Drive.
    # A base consolidada não fornece nomes ou quantitativos de turmas.
    @st.cache_data(ttl=300, show_spinner=False)
    def _gps_ficha_dados_locais():
        caminho = pathlib.Path(__file__).resolve().parent / "GPS_frequencia_escolas_2026.csv"
        if not caminho.is_file():
            return pd.DataFrame()
        try:
            base = pd.read_csv(caminho, dtype={"codigo_seduc": str}, encoding="utf-8-sig")
            if "codigo_seduc" not in base.columns:
                return pd.DataFrame()
            base["codigo_seduc"] = base["codigo_seduc"].str.strip()
            return base.drop_duplicates("codigo_seduc", keep="last")
        except (OSError, ValueError, pd.errors.ParserError):
            return pd.DataFrame()
    _base_ficha = _gps_ficha_dados_locais()
    _linha_ficha = (_base_ficha[_base_ficha["codigo_seduc"] == codigo]
                   if not _base_ficha.empty else pd.DataFrame())
    _dados_ficha = _linha_ficha.iloc[0] if not _linha_ficha.empty else None
    def _numero_ficha(coluna):
        if _dados_ficha is None or coluna not in _dados_ficha.index:
            return None
        valor = pd.to_numeric(_dados_ficha[coluna], errors="coerce")
        return float(valor) if pd.notna(valor) else None
    _frequencia_ficha = _numero_ficha("frequencia_pct")
    _matriculas_ficha = _numero_ficha("matriculas_ativas")
    with conteudo:
        st.subheader(subitem)
        def cartao(titulo, valor, detalhe, cor):
            st.markdown(f'<div class="gps11-card gps11-{cor}"><div class="gps11-label">{_esc(titulo)}</div>'
                        f'<div class="gps11-number">{_esc(str(valor))}</div><div class="gps11-note">{_esc(detalhe)}</div></div>',
                        unsafe_allow_html=True)
        if subitem == "Raio-X Pedagógico":
            a,b = st.columns(2)
            with a: cartao("👥 Frequência geral", f"{_frequencia_ficha:.1f}%".replace(".", ",") if _frequencia_ficha is not None else "—", "Base de frequência escolar 2026" if _frequencia_ficha is not None else "Sem dados validados", "blue")
            with b:
                _pp = gps_prova_paulista_local()
                _pp_linha = _pp[_pp["codigo_seduc"] == codigo] if not _pp.empty else pd.DataFrame()
                _pp_valor = pd.to_numeric(_pp_linha.iloc[0].get("acertos_pct"), errors="coerce") if not _pp_linha.empty else float("nan")
                cartao("📊 Prova Paulista", f"{_pp_valor:.1f}%".replace(".", ",") if pd.notna(_pp_valor) else "—", "3º bimestre de 2026 · acertos gerais" if pd.notna(_pp_valor) else "Sem dados validados", "purple")
            a,b = st.columns(2)
            with a: cartao("📖 Abaixo do Básico · Português", "—", "Quantidade e percentual não disponíveis", "orange")
            with b: cartao("🔢 Abaixo do Básico · Matemática", "—", "Quantidade e percentual não disponíveis", "green")
            st.caption("Aguardando dados oficiais. Não é possível inferir níveis de proficiência a partir do percentual de acertos.")
        elif subitem == "Prova Paulista":
            gps_exibir_pp_escola(codigo)
        elif subitem == "Visitas acumuladas no ano":
            # Apenas termos com PEC, escola e data identificáveis; nunca planos ou justificativas.
            categorias = ["Qualidade da Aula", "Desenvolvimento Curricular", "Multiplica",
                          "Educação Especial", "Conviva", "Recomposição"]
            def _categoria_pasta(valor):
                texto = normalizar_texto(str(valor or ""))
                if "QUALIDADE" in texto: return "Qualidade da Aula"
                if "DESENVOLVIMENTO" in texto or texto == "DC": return "Desenvolvimento Curricular"
                if "MULTIPLICA" in texto: return "Multiplica"
                if "EDUCACAO ESPECIAL" in texto: return "Educação Especial"
                if "CONVIVA" in texto: return "Conviva"
                if "RECOMPOS" in texto or texto == "REC": return "Recomposição"
                return None
            # Mapeamento de PEC para pasta proveniente do planejamento cadastrado.
            # PECs com pastas conflitantes ou desconhecidas não são classificados por suposição.
            mapa_pastas = {}
            if agenda is not None and not agenda.empty and {"PEC", "Pasta"}.issubset(agenda.columns):
                for _, item in agenda[["PEC", "Pasta"]].dropna().iterrows():
                    chave = gps_chave_pec(str(item["PEC"]))
                    categoria = _categoria_pasta(item["Pasta"])
                    if categoria:
                        mapa_pastas.setdefault(chave, set()).add(categoria)
            linhas = []
            nao_classificados = 0
            if termos is not None and not termos.empty and {"PEC", "Escola", "Data_Visita"}.issubset(termos.columns):
                for _, termo in termos.iterrows():
                    data_termo = gps_data_segura(termo.get("Data_Visita"))
                    if not data_termo or data_termo.year != ano:
                        continue
                    escola_termo = str(termo.get("Escola", "")).strip()
                    pec_termo = str(termo.get("PEC", "")).strip()
                    if not pec_termo or not escola_termo:
                        continue
                    # Exige correspondência inequívoca da unidade no cadastro.
                    cod_termo = gps_identificar_escola(escola_termo, cadastro)
                    if str(cod_termo) != codigo:
                        continue
                    pasta_exp = _categoria_pasta(termo.get("Pasta", ""))
                    pastas_pec = mapa_pastas.get(gps_chave_pec(pec_termo), set())
                    pasta = pasta_exp or (next(iter(pastas_pec)) if len(pastas_pec) == 1 else None)
                    if not pasta:
                        nao_classificados += 1
                        continue
                    linhas.append({"Pasta": pasta, "PEC": pec_termo,
                                  "Data": data_termo, "Escola": codigo})
            contagens = {p: 0 for p in categorias}
            if linhas:
                df_acum = pd.DataFrame(linhas).drop_duplicates(["Pasta", "PEC", "Data", "Escola"])
                contagens.update(df_acum.groupby("Pasta").size().to_dict())
            st.caption(f"Ano de {ano} · Visitas documentadas por Termo de Acompanhamento")
            st.metric("Total de visitas documentadas", sum(contagens.values()))
            st.dataframe(pd.DataFrame({"Pasta": categorias,
                                       "Visitas acumuladas": [contagens[p] for p in categorias]}),
                         hide_index=True, use_container_width=True)
            if linhas:
                st.bar_chart(pd.DataFrame({"Pasta": categorias,
                                           "Visitas": [contagens[p] for p in categorias]}).set_index("Pasta"))
            else:
                st.info("Nenhuma visita documentada e classificada por pasta neste ano, nos termos disponíveis.")
            if nao_classificados:
                st.warning(f"{nao_classificados} registro(s) de termo da escola sem pasta identificada com segurança; não incluídos nos totais por pasta.")
            st.caption("Atualização progressiva conforme os termos são carregados. Planejamentos e justificativas não contam como visitas realizadas.")
        elif subitem in ("Visitas do dia", "Visitas do mês"):
            dados = itens_dia if subitem == "Visitas do dia" else itens_mes
            a,b = st.columns(2)
            with a: cartao("📅 Visitas previstas", len(dados), "Conforme os planos efetivamente carregados", "teal")
            with b: cartao("📊 Visitas acumuladas no ano", gps_total_anual_termos(codigo, ano, termos, cadastro),
                           "Visitas comprovadas por termos no ano", "blue")
            if dados.empty:
                st.info("Nenhuma visita localizada nos documentos carregados para este período. Isso não comprova ausência de planejamento ou visita.")
            else:
                campos = [c for c in ("Data", "PEC", "Horário", "Atividade", "Objetivo", "Situação", "Fonte") if c in dados]
                st.dataframe(gps_formatar_datas_exibicao(dados[campos].sort_values("Data")), hide_index=True, use_container_width=True)
        elif subitem == "Equipe gestora":
            gestores = gps_gestores_escola(codigo)
            if gestores is None:
                st.info("Equipe gestora não localizada no cadastro enriquecido para este código SEDUC. Confira o código cadastral e a fonte.")
            else:
                for titulo, campo in (("Direção escolar", "diretor"),
                                      ("Vice-direção", "vice_diretores"),
                                      ("Coordenação pedagógica", "coordenadores_pedagogicos")):
                    nomes = [n.strip() for n in str(gestores.get(campo, "")).split(";") if n.strip()]
                    st.markdown(f"**{titulo}**")
                    if nomes:
                        for nome in nomes:
                            st.write("• " + nome)
                    else:
                        st.caption("Não informado na ficha gerencial consultada.")
                st.divider()
                contato = str(gestores.get("telefone", "")).strip()
                email = str(gestores.get("email_gestor", "")).strip()
                if contato:
                    st.markdown("**Telefone:** [" + contato + "](tel:+55" + re.sub(r"\D", "", contato) + ")")
                if email:
                    st.markdown("**E-mail institucional:** [" + email + "](mailto:" + email + ")")
                fonte = str(gestores.get("fonte_pdf", "")).strip()
                consulta = str(gestores.get("data_consulta_pdf", "")).strip()
                st.caption("Fonte: " + (fonte or "Cadastro enriquecido das escolas") + (" · Consulta: " + consulta if consulta else ""))
        elif subitem == "Dados da unidade":
            # Cadastro enriquecido extraído das fichas gerenciais oficiais.
            # A vinculação é exclusivamente pelo código SEDUC.
            import urllib.parse
            detalhes = gps_gestores_escola(codigo)

            def dado_cadastral(campo, alternativa=""):
                valor = detalhes.get(campo, "") if detalhes is not None else ""
                valor = str(valor).strip() if pd.notna(valor) else ""
                if valor.lower() in ("nan", "none", "null"):
                    valor = ""
                return valor or alternativa

            def linha_dado(rotulo, valor):
                if valor:
                    st.markdown(f"**{rotulo}:** {valor}")

            logradouro = dado_cadastral("logradouro_pdf", str(registro.get("logradouro", "")).strip())
            numero = dado_cadastral("numero_pdf", str(registro.get("numero", "")).strip())
            bairro = dado_cadastral("bairro")
            municipio = dado_cadastral("municipio_pdf", str(registro.get("municipio", "")).strip())
            endereco = ", ".join(v for v in (logradouro, numero, bairro, municipio) if v)
            linha_dado("Endereço", endereco)
            cep = re.sub(r"\D", "", dado_cadastral("cep"))
            if len(cep) == 8:
                cep = f"{cep[:5]}-{cep[5:]}"
            linha_dado("CEP", cep)
            linha_dado("Zona", dado_cadastral("zona").capitalize())
            linha_dado("Distrito", dado_cadastral("distrito", municipio))
            linha_dado("Bairro", bairro)

            telefone = dado_cadastral("telefone")
            digitos = re.sub(r"\D", "", telefone)
            if telefone:
                if len(digitos) in (10, 11):
                    st.markdown(f"**Telefone:** [{telefone}](tel:+55{digitos})")
                else:
                    linha_dado("Telefone", telefone)
            for rotulo, campo in (("E-mail gestor", "email_gestor"), ("E-mail pedagógico", "email_pedagogico")):
                email = dado_cadastral(campo)
                if email and re.fullmatch(r"[^\s@]+@[^\s@]+\.[^\s@]+", email):
                    st.markdown(f"**{rotulo}:** [{email}](mailto:{urllib.parse.quote(email, safe='@.')})")
                elif email:
                    linha_dado(rotulo, email)

            lat, lon = registro.get("latitude"), registro.get("longitude")
            if pd.notna(lat) and pd.notna(lon):
                st.link_button("📍 Ver rota no Google Maps", f"https://www.google.com/maps/dir/?api=1&destination={lat},{lon}")
            if detalhes is not None:
                fonte = dado_cadastral("fonte_pdf", "Ficha gerencial SEDUC")
                consulta = dado_cadastral("data_consulta_pdf")
                st.caption(f"Fonte: {fonte}" + (f" · Consulta: {consulta}" if consulta else ""))
            else:
                st.caption("Dados complementares não localizados para este código SEDUC no cadastro enriquecido.")
        elif subitem == "Termos de Visita":
            if termos is None or termos.empty or "Escola" not in termos:
                st.info("Nenhum Termo de Visita validado disponível nesta fonte.")
            else:
                nome = normalizar_texto(escola)
                correspondentes = termos[termos["Escola"].astype(str).map(lambda x: normalizar_texto(x) == nome)]
                if correspondentes.empty:
                    st.info("Nenhum termo associado com segurança a esta escola. Isso não comprova que a visita não ocorreu.")
                else:
                    st.dataframe(correspondentes, hide_index=True, use_container_width=True)
        elif subitem == "Pendências documentais":
            cartao("📄 Conferência documental", "—", "Aguardando cruzamento validado de Plano × Termo × Justificativa", "red")
            st.caption("Ausência de termo não comprova não realização; ausência de justificativa exige conferência.")
        elif subitem == "Justificativas":
            st.info("As justificativas serão exibidas após importação e vinculação segura por PEC, escola e data.")
        elif grupo == "👥 Frequência Escolar":
            gps_logo("Aluno Presente", largura=110)
            st.markdown("**Período de referência**")
            _periodo_freq = st.radio(
                "Consultar frequência por", ["Semana", "Mês", "Acumulado do ano"],
                horizontal=True, key="gps_ficha_frequencia_periodo"
            )
            _raiz_freq = pathlib.Path(__file__).resolve().parent
            @st.cache_data(ttl=300, show_spinner=False)
            def _gps_ler_turmas_frequencia():
                p = pathlib.Path(__file__).resolve().parent / "GPS_frequencia_turmas_2026.csv"
                if not p.is_file():
                    return pd.DataFrame()
                d = pd.read_csv(p, dtype={"codigo_seduc": str, "id_turma": str}, encoding="utf-8-sig")
                d["frequencia_pct"] = pd.to_numeric(d["frequencia_pct"], errors="coerce")
                return d
            _freq_t = _gps_ler_turmas_frequencia()
            _cod = str(codigo).strip()
            if not _freq_t.empty:
                _freq_t = _freq_t[_freq_t["codigo_seduc"].str.strip() == _cod].copy()
            _periodos_reais = sorted(_freq_t["periodo"].dropna().astype(str).unique().tolist()) if not _freq_t.empty else []
            if _periodo_freq == "Semana" and _periodos_reais:
                _periodo_escolhido = st.selectbox("Semana disponível", _periodos_reais,
                                                   index=len(_periodos_reais)-1, key="gps_ficha_semana_turma")
                _freq_t = _freq_t[_freq_t["periodo"].astype(str) == _periodo_escolhido]
                st.caption("Frequência por turma · " + _periodo_escolhido)
            elif _periodo_freq != "Semana":
                st.info("A base de turmas disponível é semanal. Não há série mensal ou acumulada validada para este filtro.")
                _freq_t = pd.DataFrame()
            elif not _periodos_reais:
                st.info("Arquivo de frequência por turma não disponível para esta escola.")
            st.caption("Farol: abaixo de 85% · 85% a menos de 90% · 90% ou mais. Cinza: sem dado válido.")
            if subitem == "Frequência geral":
                if _periodo_freq == "Semana" and _periodos_reais:
                    st.info("Consolidado oficial da escola não vinculado a esta semana na base local. Consulte os resultados por turma.")
                elif _periodo_freq == "Semana" and _frequencia_ficha is not None:
                    st.caption("Consolidado local — período não confirmado")
                    gps_tabela_frequencia(pd.DataFrame({"Frequência (%)": [_frequencia_ficha]}))
            elif not _freq_t.empty:
                quadro = _freq_t[[c for c in ["turma", "frequencia_pct", "matriculas_ativas"] if c in _freq_t]].sort_values("frequencia_pct", na_position="last").rename(columns={"turma":"Turma", "frequencia_pct":"Frequência (%)", "matriculas_ativas":"Matrículas ativas"})
                if subitem == "Frequência por turma":
                    gps_tabela_frequencia(quadro)
                else:
                    validos = quadro[quadro["Frequência (%)"].between(0, 100)]
                    c1,c2 = st.columns(2)
                    with c1:
                        st.markdown("**3 menores frequências**")
                        gps_tabela_frequencia(validos.head(3).rename(columns={"Matrículas ativas":"Alunos"}))
                    with c2:
                        st.markdown("**3 maiores frequências**")
                        gps_tabela_frequencia(validos.tail(3).iloc[::-1].rename(columns={"Matrículas ativas":"Alunos"}))
            else:
                st.info("Sem frequência por turma para o período selecionado.")
        elif grupo == "📊 Avaliações":
            _logos_av = {"SARESP":"SARESP", "SAEB":"SAEB", "Avaliação Diagnóstica":"Avaliação Diagnóstica", "ENEM e Simulados":"ENEM", "Prova Paulista":"Prova Paulista 3º B"}
            if subitem in _logos_av: gps_logo(_logos_av[subitem], largura=125)
            if subitem == "SARESP":
                gps_exibir_saresp_2025(codigo)
            elif subitem == "Prova Paulista":
                gps_exibir_pp_escola(codigo)
            else:
                cartao("📊 " + subitem, "—", "Sem dados oficiais sincronizados", "purple")
        elif grupo == "💻 Plataformas Digitais":
            plataformas = ["Tarefa SP", "Leia SP", "Redação Paulista", "Matific Anos Iniciais", "Elefante Letrado", "Khan Academy", "Speak", "Open English", "Alura", "Robótica"]
            logos = {"Tarefa SP":"tarefa_sp.png", "Leia SP":"leia_sp.png", "Redação Paulista":"redacao_paulista.png", "Matific":"matific.png", "Khan Academy":"khan_academy.png", "Speak / Open English":"speak_open_english.png", "Alura e Tecnologia":"alura.png"}
            @st.cache_data(ttl=300, show_spinner=False)
            def _gps_plataformas_csv():
                p = pathlib.Path(__file__).resolve().parent / "GPS_plataformas_escolas_2026.csv"
                if not p.exists(): return pd.DataFrame()
                try:
                    d = pd.read_csv(p, dtype={"codigo_seduc":str,"turma":str}, encoding="utf-8-sig")
                    if not {"codigo_seduc","plataforma","periodo"}.issubset(d.columns): return pd.DataFrame()
                    d["codigo_seduc"] = d["codigo_seduc"].astype(str).str.strip()
                    return d
                except (OSError, ValueError, pd.errors.ParserError): return pd.DataFrame()
            base = _gps_plataformas_csv()
            nivel = st.radio("Abrangência", ["URE", "Escola", "Turma"], horizontal=True,
                             index=1, key="gps_plataformas_nivel")
            dados = base.copy()
            if nivel in ("Escola", "Turma") and not dados.empty:
                dados = dados[dados["codigo_seduc"] == str(codigo).strip()].copy()
            if nivel == "Turma":
                if dados.empty or "turma" not in dados.columns or not dados["turma"].notna().any():
                    st.info("Não há resultados oficiais por turma nesta base.")
                    dados = pd.DataFrame()
                else:
                    turma_opcoes = sorted(dados["turma"].dropna().astype(str).unique())
                    turma_atual = st.selectbox("Turma", turma_opcoes, key="gps_plataformas_turma")
                    dados = dados[dados["turma"].astype(str) == turma_atual]
            if not dados.empty:
                periodos = sorted(dados["periodo"].dropna().astype(str).unique())
                if periodos:
                    periodo_plat = st.selectbox("Período", periodos, index=len(periodos)-1,
                                               key="gps_plataformas_periodo")
                    dados = dados[dados["periodo"].astype(str) == periodo_plat]
            # Plataformas de Anos Iniciais: apenas Elvira, Clay e Raposo.
            _ai_plataformas = {"Matific Anos Iniciais", "Elefante Letrado"}
            _nome_escola_gps = str(nome_escola if "nome_escola" in locals() else escola).upper()
            _ai_elegivel = any(x in _nome_escola_gps for x in ("ELVIRA", "CLAY", "RAPOSO"))
            if nivel != "URE" and not _ai_elegivel:
                plataformas = [p for p in plataformas if p not in _ai_plataformas]
                if not dados.empty:
                    dados = dados[~dados["plataforma"].isin(_ai_plataformas)]
            st.caption("Dados oficiais por plataforma · valores ausentes não equivalem a zero")
            if nivel == "URE":
                st.caption("Matific Anos Iniciais e Elefante Letrado: abrangência restrita às escolas Elvira, Clay e Raposo.")
            if subitem == "Visão geral":
                st.subheader("Plataformas digitais — " + nivel)
                for i in range(0,len(plataformas),2):
                    colunas = st.columns(2)
                    for col,nome in zip(colunas,plataformas[i:i+2]):
                        with col:
                            gps_logo(nome, largura=108)
                            st.markdown("**"+nome+"**")
                            rec = dados[dados["plataforma"].astype(str).str.casefold()==nome.casefold()] if not dados.empty else pd.DataFrame()
                            if rec.empty:
                                st.caption("Aguardando dados oficiais")
                            else:
                                # Não calcular média de percentuais sem denominador oficial.
                                for campo,rotulo in [("acessos","Acessos"),("participacao_pct","Participação (%)"),("atividades_realizadas","Atividades realizadas"),("desempenho_pct","Desempenho (%)")]:
                                    if campo not in rec: continue
                                    valores = pd.to_numeric(rec[campo],errors="coerce").dropna()
                                    if valores.empty: continue
                                    if nivel == "URE" and len(rec)>1:
                                        if campo in ("acessos","atividades_realizadas"):
                                            st.write(f"{rotulo}: **{valores.sum():g}** (soma dos registros)")
                                        else: st.caption(f"{rotulo}: consultar por escola; consolidação exige ponderação oficial")
                                    else: st.write(f"{rotulo}: **{valores.iloc[-1]:g}**")
                if base.empty: st.info("Adicione o CSV de resultados oficiais para preencher o painel.")
            else:
                rec = dados[dados["plataforma"].astype(str).str.casefold()==subitem.casefold()] if not dados.empty else pd.DataFrame()
                if rec.empty: cartao("💻 " + subitem,"—","Aguardando dados oficiais", "teal")
                else:
                    quadro_plat = rec.drop(columns=["codigo_seduc"], errors="ignore")
                    gps_tabela_visual(quadro_plat, percentuais=tuple(c for c in quadro_plat if str(c).endswith("_pct")), inteiros=("acessos", "atividades_realizadas"))
        elif subitem == "Matrículas e turmas":
            if _matriculas_ficha is not None:
                cartao("🏫 Matrículas ativas", f"{int(_matriculas_ficha):,}".replace(",", "."), "Base consolidada de frequência escolar 2026", "blue")
            else:
                cartao("🏫 Matrículas ativas", "—", "Sem dados de matrícula para esta escola", "blue")
            # Detalhamento oficial por turma, quando disponibilizado no repositório.
            @st.cache_data(ttl=300, show_spinner=False)
            def _gps_matriculas_por_turma():
                arquivo = pathlib.Path(__file__).resolve().parent / "GPS_matriculas_turmas_2026.csv"
                if not arquivo.is_file():
                    return pd.DataFrame()
                try:
                    base = pd.read_csv(arquivo, dtype={"codigo_seduc": str}, encoding="utf-8-sig")
                    campos = {"codigo_seduc", "turma", "segmento", "matriculas_ativas"}
                    if not campos.issubset(base.columns):
                        return pd.DataFrame()
                    base["codigo_seduc"] = base["codigo_seduc"].str.strip()
                    base["matriculas_ativas"] = pd.to_numeric(base["matriculas_ativas"], errors="coerce")
                    return base.dropna(subset=["matriculas_ativas"])
                except (OSError, ValueError, pd.errors.ParserError):
                    return pd.DataFrame()
            _turmas_escola = _gps_matriculas_por_turma()
            if not _turmas_escola.empty:
                _turmas_escola = _turmas_escola[_turmas_escola["codigo_seduc"] == str(codigo).strip()].copy()
            if _turmas_escola.empty:
                st.info("Detalhamento por segmento e turma ainda não disponível para esta escola.")
            else:
                _segmentos = _turmas_escola.groupby("segmento")["matriculas_ativas"].sum()
                c1, c2 = st.columns(2)
                with c1:
                    cartao("📘 Ensino Fundamental", int(_segmentos.get("Ensino Fundamental", 0)), "Matrículas nas turmas identificadas", "teal")
                with c2:
                    cartao("📗 Ensino Médio", int(_segmentos.get("Ensino Médio", 0)), "Matrículas nas turmas identificadas", "green")
                if _segmentos.get("Não classificado", 0):
                    st.caption(f"Outras turmas sem segmento identificado: {int(_segmentos['Não classificado'])} matrículas.")
                _soma = int(_turmas_escola["matriculas_ativas"].sum())
                if _matriculas_ficha is not None and _soma != int(_matriculas_ficha):
                    st.caption(f"Atenção: soma das turmas ({_soma}) diferente do consolidado ({int(_matriculas_ficha)}). Fontes ou datas de referência podem diferir.")
                st.markdown("**Matrículas por turma**")
                _tabela = _turmas_escola[["segmento", "turma", "matriculas_ativas"]].copy()
                _tabela.columns = ["Segmento", "Turma", "Matrículas ativas"]
                st.dataframe(_tabela.sort_values(["Segmento", "Turma"]), hide_index=True, use_container_width=True)
        else:
            cartao("🏫 " + subitem, "—", "Informações aguardando fonte oficial específica", "blue")

FERIADOS_EEC = {date(2026, 11, 30): "Feriado Municipal – Aniversário de Miracatu"}
PERIODOS_CEC = [(date(2026, 11, 16), date(2026, 11, 29)),
                (date(2026, 11, 30), date(2026, 12, 11))]

def gps_dia_util_eec(dia):
    return dia.weekday() < 5 and dia not in holidays.country_holidays("BR", subdiv="SP", years=[dia.year]) and dia not in FERIADOS_EEC

def gps_fim_quinzena(data_visita):
    for inicio, fim in PERIODOS_CEC:
        if inicio <= data_visita <= fim:
            return fim
    return None  # Não inventar quinzenas institucionais futuras.

def gps_data_segura(valor):
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    txt = str(valor or "").strip()
    if not txt or txt.lower() in ("nan", "nat", "none", "-"):
        return None
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(txt[:10], fmt).date()
        except ValueError:
            pass
    return None

def gps_chave_pec(valor):
    return re.sub(r"[^A-Z0-9]", "", normalizar_texto(valor))

def gps_chave_escola(valor):
    return re.sub(r"[^A-Z0-9]", "", normalizar_texto(valor).removeprefix("EE "))

def gps_conciliar_documentos(agenda, termos, justificativas=None, hoje=None):
    """Conciliação por PEC, escola e DATA; nunca confunde ausência de termo com falta à visita.

    Justificativas estruturadas: PEC, Escola, Data_Prevista, Situacao,
    Motivo, Nova_Data, Nova_Escola (as duas últimas opcionais).
    """
    hoje = hoje or date.today()
    justificativas = justificativas if justificativas is not None else pd.DataFrame()
    agenda = agenda if agenda is not None else pd.DataFrame()
    termos = termos if termos is not None else pd.DataFrame()
    colunas = ["PEC", "Escola", "Data prevista", "Situação", "Alerta", "Motivo / observação", "Termo", "Justificativa", "Fim do período"]
    if agenda.empty or not {"PEC", "Escola", "Data"}.issubset(agenda.columns):
        return pd.DataFrame(columns=colunas)
    indice_termos = {}
    for _, t in termos.iterrows():
        dia = gps_data_segura(t.get("Data_Visita"))
        if dia and t.get("PEC") and t.get("Escola"):
            chave = (gps_chave_pec(t["PEC"]), gps_chave_escola(t["Escola"]), dia)
            indice_termos.setdefault(chave, []).append(str(t.get("Arquivo_Termo_PDF", "Termo registrado")))
    indice_just = {}
    if not justificativas.empty:
        for _, j in justificativas.iterrows():
            dia = gps_data_segura(j.get("Data_Prevista"))
            if dia and j.get("PEC") and j.get("Escola"):
                chave = (gps_chave_pec(j["PEC"]), gps_chave_escola(j["Escola"]), dia)
                indice_just.setdefault(chave, []).append(j)
    saida, chaves_agenda, termos_usados = [], set(), set()
    for _, a in agenda.iterrows():
        dia = gps_data_segura(a.get("Data"))
        if not dia:
            continue
        pec, escola = str(a.get("PEC", "")), str(a.get("Escola", ""))
        if not pec.strip() or not escola.strip():
            continue
        chave = (gps_chave_pec(pec), gps_chave_escola(escola), dia)
        if chave in chaves_agenda:
            continue
        chaves_agenda.add(chave)
        fim = gps_fim_quinzena(dia)
        docs = indice_termos.get(chave, [])
        justs = indice_just.get(chave, [])
        justificativa = justs[0] if justs else None
        motivo = str(justificativa.get("Motivo", "")).strip() if justificativa is not None else ""
        situacao = normalizar_texto(justificativa.get("Situacao", "")) if justificativa is not None else ""
        termo_nome = "; ".join(docs)
        justificativa_txt = situacao if justificativa is not None else "Não localizada"
        if dia in FERIADOS_EEC:
            status, alerta, obs = "Programação em feriado institucional", "🔴 Verificar planejamento", "30/11: nenhum PEC em exercício; revisar agendamento"
        elif docs:
            termos_usados.add(chave)
            if "NAO REALIZ" in situacao or "CANCEL" in situacao:
                status, alerta, obs = "Documentos contraditórios", "🔴 Divergência", "Termo e justificativa de não realização para mesma visita"
            else:
                status, alerta, obs = "Termo localizado", "🟢 Regular", "Visita documentada por termo correspondente"
        elif "NAO REALIZ" in situacao or "CANCEL" in situacao:
            if motivo:
                status, alerta, obs = "Não realizada — justificada", "🟢 Justificativa registrada", motivo
            else:
                status, alerta, obs = "Não realizada — motivo ausente", "🔴 Justificativa incompleta", "Informar por que a visita não ocorreu"
        elif "ALTER" in situacao or "REMAR" in situacao or "REAGEND" in situacao:
            nova_data = gps_data_segura(justificativa.get("Nova_Data"))
            nova_escola = str(justificativa.get("Nova_Escola", "")).strip() or escola
            nova_chave = (gps_chave_pec(pec), gps_chave_escola(nova_escola), nova_data)
            docs_novos = indice_termos.get(nova_chave, []) if nova_data else []
            if not motivo or not nova_data:
                status, alerta, obs = "Alteração incompleta", "🔴 Justificativa incompleta", "Informar motivo e nova data"
            elif docs_novos:
                termos_usados.add(nova_chave)
                termo_nome = "; ".join(docs_novos)
                status, alerta, obs = "Alteração documentada", "🟢 Regular", motivo
            elif nova_data > hoje:
                status, alerta, obs = "Alteração justificada — futura", "⚪ Aguardando visita", motivo
            else:
                status, alerta, obs = "Alteração justificada — termo não localizado", "🟡 Verificar execução / termo", motivo
        elif dia > hoje:
            status, alerta, obs = "Visita programada", "⚪ Aguardando data", "Ainda não há evidência de realização"
        elif fim and hoje > fim:
            status, alerta, obs = "Execução não esclarecida", "🔴 Pendência documental / esclarecimento", "Sem termo e sem justificativa correspondente; não concluir que a visita não ocorreu"
        elif (hoje - dia).days >= 7:
            status, alerta, obs = "Execução não esclarecida", "🟡 Verificar termo / execução", "Sem termo e sem justificativa correspondente"
        else:
            status, alerta, obs = "Execução não esclarecida", "⚪ Aguardando conferência", "Sem termo; realização ainda não confirmada"
        saida.append({"PEC": pec, "Escola": escola, "Data prevista": dia.strftime("%d/%m/%Y"),
                      "Situação": status, "Alerta": alerta, "Motivo / observação": obs,
                      "Termo": termo_nome or "Não localizado", "Justificativa": justificativa_txt,
                      "Fim do período": fim.strftime("%d/%m/%Y") if fim else "Período não definido"})
    # Termos não associados a uma visita prevista exigem explicação de alteração do plano.
    for chave, docs in indice_termos.items():
        if chave in termos_usados or chave in chaves_agenda:
            continue
        pec, escola, dia = chave
        saida.append({"PEC": pec, "Escola": escola, "Data prevista": dia.strftime("%d/%m/%Y"),
                      "Situação": "Termo sem previsão correspondente", "Alerta": "🟡 Verificar alteração do plano",
                      "Motivo / observação": "Conferir justificativa de inclusão ou mudança da programação",
                      "Termo": "; ".join(docs), "Justificativa": "Verificar", "Fim do período": "—"})
    return pd.DataFrame(saida, columns=colunas)

def gps_alertas_termos(agenda, termos, hoje=None):
    """Compatibilidade com o painel V8; retorna todas as situações auditáveis."""
    return gps_conciliar_documentos(agenda, termos, hoje=hoje)


if pagina_gps == "🗺️ Mapa Territorial":
    import pathlib
    import pydeck as pdk
    from urllib.parse import quote as gps_url_quote
    st.title("🗺️ Mapa Territorial — URE Miracatu")
    caminho_csv = pathlib.Path(__file__).resolve().parent / "GPS_cadastro_40_unidades.csv"
    if not caminho_csv.exists():
        st.error("Arquivo GPS_cadastro_40_unidades.csv não encontrado junto ao app.py.")
        st.stop()
    cadastro = pd.read_csv(caminho_csv, dtype={"codigo_seduc":str}).fillna("")
    for campo in ("latitude", "longitude"):
        cadastro[campo] = pd.to_numeric(cadastro[campo], errors="coerce")
    cadastro = cadastro.dropna(subset=["latitude", "longitude"]).drop_duplicates("codigo_seduc").copy()
    cores = {"MIRACATU":[15,107,125], "IGUAPE":[138,70,166], "ITARIRI":[208,106,44],
             "JUQUIA":[38,135,75], "PEDRO DE TOLEDO":[191,66,100], "ILHA COMPRIDA":[42,99,189]}
    cadastro["municipio_norm"] = cadastro["municipio"].map(lambda x: normalizar_texto(str(x)))
    cadastro["cor"] = cadastro["municipio_norm"].map(lambda x: cores.get(x,[90,90,90]) + [240])
    cadastro["endereco"] = cadastro["logradouro"].astype(str) + ", " + cadastro["numero"].astype(str)
    agenda_drive = gps_agenda_planos(df_planos_drive, cadastro)
    agenda_csv = gps_carregar_agenda_consolidada(cadastro)
    agenda = pd.concat([agenda_drive, agenda_csv], ignore_index=True).drop_duplicates(
        subset=["codigo_seduc", "PEC", "Data", "Atividade"], keep="last")

    # FICHA INDIVIDUAL: acesso independente pelo menu, sem depender do mapa.
    # Reutiliza o painel pedagógico completo e os mesmos dados do clique no pino.
    if destino_gps == "Ficha da Escola":
        st.title("🏫 Ficha Individual da Escola")
        _lista_fichas = cadastro.sort_values(["municipio", "escola"]).copy()
        _rotulos_fichas = {
            str(r["codigo_seduc"]): f'{r["escola"]} · {r["municipio"]} · SEDUC {r["codigo_seduc"]}'
            for _, r in _lista_fichas.iterrows()
        }
        _opcoes_fichas = list(_rotulos_fichas)
        _selecionada_anterior = str(st.session_state.get("gps_escola_selecionada", ""))
        _indice_ficha = _opcoes_fichas.index(_selecionada_anterior) if _selecionada_anterior in _opcoes_fichas else 0
        _codigo_ficha_menu = st.selectbox(
            "Selecione a unidade escolar", _opcoes_fichas,
            index=_indice_ficha, format_func=lambda x: _rotulos_fichas[x],
            key="gps_ficha_seletor_independente")
        if _codigo_ficha_menu:
            st.session_state["gps_escola_selecionada"] = _codigo_ficha_menu
            _linha_ficha_menu = cadastro.loc[cadastro["codigo_seduc"].astype(str) == _codigo_ficha_menu]
            if not _linha_ficha_menu.empty:
                if st.button("← Voltar ao mapa territorial", key="gps_voltar_mapa_menu"):
                    st.session_state["gps_destino"] = "Visão Regional"
                    st.session_state.pop("gps_escola_detalhe_direto", None)
                    st.session_state["gps_versao_mapa"] = st.session_state.get("gps_versao_mapa", 0) + 1
                    st.rerun()
                gps_ficha_escola(_linha_ficha_menu.iloc[0], agenda, df_termos_drive,
                                 st.session_state.get("gps_data_ultima_selecao", date.today()),
                                 cadastro=cadastro)
        st.stop()

    # Navegação direta: um clique no pino abre a ficha como tela principal,
    # dispensando rolar a página abaixo do mapa.
    _gps_ficha_aberta = str(st.session_state.get("gps_escola_detalhe_direto", ""))
    if _gps_ficha_aberta:
        _gps_registro = cadastro[cadastro["codigo_seduc"].astype(str) == _gps_ficha_aberta]
        if not _gps_registro.empty:
            if st.button("← Voltar ao mapa territorial", key="gps_voltar_mapa_ficha"):
                st.session_state.pop("gps_escola_detalhe_direto", None)
                st.session_state.pop("gps_escola_selecionada", None)
                # A seleção anterior do pydeck persiste no Streamlit. Gerar uma
                # nova chave limpa o evento, evitando reabrir a mesma escola.
                st.session_state["gps_versao_mapa"] = st.session_state.get("gps_versao_mapa", 0) + 1
                st.session_state.pop("gps_mapa_escola_ficha", None)
                st.session_state["gps_destino"] = "Visão Regional"
                st.rerun()
            st.caption("Ficha da escola selecionada no mapa")
            _gps_data_ficha = st.session_state.get("gps_data_ultima_selecao", date.today())
            gps_ficha_escola(_gps_registro.iloc[0], agenda, df_termos_drive,
                             _gps_data_ficha, cadastro=cadastro)
            st.stop()
        st.session_state.pop("gps_escola_detalhe_direto", None)

    _farol_ure = gps_carregar_farol_oficial()
    if not _farol_ure.empty:
        _codigos_ure = set(cadastro["codigo_seduc"].astype(str))
        _farol_ure = _farol_ure[_farol_ure["codigo_seduc"].isin(_codigos_ure)]
        st.markdown("#### Farol SARESP — distribuição das escolas da URE")
        _cols_farol = st.columns(4)
        for _col, _cor in zip(_cols_farol, ["VERMELHO", "AMARELO", "VERDE", "AZUL"]):
            with _col:
                st.metric(FAROL_CORES[_cor][0] + " " + _cor.title(), int((_farol_ure["farol_saresp"] == _cor).sum()))
        st.caption("A URE não recebe cor única. Classificações lidas do arquivo oficial, por código SEDUC; escolas sem dado não são classificadas.")
    st.caption("Localização **prevista**, não rastreamento físico. Histórico documentado por termos e alterações justificadas quando disponíveis. Atualize as fontes para recalcular.")
    hoje_mapa = date.today()
    # O calendário e a justificativa são fontes auditáveis; ausência de termo não significa ausência da visita.
    justificativas_mapa = pd.DataFrame()
    from pathlib import Path as _GPSPath
    arquivo_just_mapa = _GPSPath(__file__).resolve().parent / "GPS_justificativas_validadas.csv"
    if arquivo_just_mapa.exists():
        try:
            justificativas_mapa = pd.read_csv(arquivo_just_mapa, dtype=str, keep_default_na=False, encoding="utf-8-sig")
            if not {"PEC","Escola","Data_Prevista","Situacao","Motivo"}.issubset(justificativas_mapa.columns):
                st.warning("Justificativas estruturadas: colunas obrigatórias ausentes. Arquivo ignorado.")
                justificativas_mapa = pd.DataFrame()
        except Exception as exc:
            st.warning(f"Não foi possível carregar justificativas validadas: {exc}")
    # Termos com data validada podem corrigir retrospectivamente a cobertura; nunca alterar o plano original.
    registros_termos = []
    if df_termos_drive is not None and not df_termos_drive.empty:
        for _, tr in df_termos_drive.iterrows():
            data_t = pd.to_datetime(str(tr.get("Data_Visita", "")), dayfirst=True, errors="coerce")
            cod_t = gps_identificar_escola(str(tr.get("Escola", "")), cadastro)
            if pd.notna(data_t) and cod_t and str(tr.get("PEC", "")).strip():
                registros_termos.append({"codigo_seduc":cod_t,"PEC":str(tr["PEC"]),"Data":data_t.date(),
                    "Atividade":"Acompanhamento documentado","Objetivo":"Consultar termo original",
                    "Horário":"Não informado","Pasta":"Não informada","Fonte":str(tr.get("Arquivo_Termo_PDF", "Termo")),
                    "Situação":"Documentada"})
    termos_mapa = pd.DataFrame(registros_termos)
    # Consolidação mensal: somente termos vinculados comprovam visitas executadas.
    # Justificativas válidas encerram pendências, mas não somam visitas não realizadas.
    def gps_consolidacao_mensal(ano, mes):
        previstos = agenda[agenda["Data"].apply(lambda d: isinstance(d, date) and d.year == ano and d.month == mes)].copy()
        documentos = termos_mapa[termos_mapa["Data"].apply(lambda d: isinstance(d, date) and d.year == ano and d.month == mes)].copy() if not termos_mapa.empty else termos_mapa.copy()
        if previstos.empty:
            return False, documentos.iloc[0:0].copy(), 0, 0, "Sem programação mensal validada para conciliar."
        previstos["_chave"] = previstos.apply(lambda r: (gps_chave_pec(r["PEC"]), str(r["codigo_seduc"]), r["Data"]), axis=1)
        chaves_previstas = set(previstos["_chave"])
        chaves_termos = set()
        if not documentos.empty:
            documentos["_chave"] = documentos.apply(lambda r: (gps_chave_pec(r["PEC"]), str(r["codigo_seduc"]), r["Data"]), axis=1)
            chaves_termos = set(documentos["_chave"])
        chaves_justificadas = set()
        if not justificativas_mapa.empty:
            for _, j in justificativas_mapa.iterrows():
                dia = gps_data_segura(j.get("Data_Prevista"))
                if not dia or dia.year != ano or dia.month != mes or not str(j.get("Motivo", "")).strip():
                    continue
                situacao = normalizar_texto(j.get("Situacao", ""))
                # Remanejamento só encerra a pendência se houver termo da nova visita.
                if any(x in situacao for x in ("NAO REALIZ", "CANCEL")):
                    codigo = gps_identificar_escola(str(j.get("Escola", "")), cadastro)
                    if codigo:
                        chaves_justificadas.add((gps_chave_pec(j.get("PEC", "")), str(codigo), dia))
                elif any(x in situacao for x in ("ALTER", "REMAR", "REAGEND")):
                    nova_data = gps_data_segura(j.get("Nova_Data"))
                    nova_escola = str(j.get("Nova_Escola", "")).strip() or str(j.get("Escola", ""))
                    codigo_novo = gps_identificar_escola(nova_escola, cadastro)
                    codigo_original = gps_identificar_escola(str(j.get("Escola", "")), cadastro)
                    if nova_data and codigo_novo and codigo_original and (gps_chave_pec(j.get("PEC", "")), str(codigo_novo), nova_data) in chaves_termos:
                        chaves_justificadas.add((gps_chave_pec(j.get("PEC", "")), str(codigo_original), dia))
        pendentes = chaves_previstas - chaves_termos - chaves_justificadas
        # Termos sem correspondência com a programação não são consolidados automaticamente.
        confirmados = documentos[documentos["_chave"].isin(chaves_previstas)].drop_duplicates("_chave") if not documentos.empty else documentos.copy()
        completo = not pendentes and not (chaves_termos - chaves_previstas)
        motivo = "Consolidação documental concluída." if completo else "Existem registros sem termo ou justificativa válida, ou termos sem previsão correspondente."
        return completo, confirmados, len(chaves_previstas), len(pendentes), motivo

    col_data, col_pec = st.columns([1, 2])
    data_ref = col_data.date_input("Data de referência", value=hoje_mapa, key="gps_mapa_data_ref")
    pecs_mapa = sorted(set(agenda.get("PEC", pd.Series(dtype=str)).dropna().astype(str).tolist()) |
                       set(termos_mapa.get("PEC", pd.Series(dtype=str)).dropna().astype(str).tolist()))
    pec_mapa = col_pec.selectbox("PEC", ["Todos"] + pecs_mapa, key="gps_mapa_pec")
    st.markdown("#### 📊 Consolidação mensal de visitas")
    mes_grafico = st.selectbox("Mês para o mapa de calor e os gráficos", options=list(range(1, 13)),
                              index=data_ref.month - 1, format_func=lambda m: f"{m:02d}/{data_ref.year}",
                              key="gps_mes_graficos")
    consolidado, visitas_confirmadas_mes, total_previstas_mes, pendencias_mes, motivo_mes = gps_consolidacao_mensal(data_ref.year, mes_grafico)
    # Atualização progressiva: cada termo vinculado ao planejamento já alimenta
    # os gráficos e o mapa de calor, mesmo com outras visitas pendentes.
    base_graficos = visitas_confirmadas_mes.copy()
    if not base_graficos.empty:
        st.success(f"{mes_grafico:02d}/{data_ref.year}: {len(base_graficos)} visita(s) documentada(s) até o momento.")
        if pendencias_mes:
            st.caption(f"Consolidação parcial: {pendencias_mes} de {total_previstas_mes} visitas programadas ainda aguardam termo ou justificativa conclusiva.")
    else:
        st.info(f"Ainda não há termos vinculados à programação de {mes_grafico:02d}/{data_ref.year}. Os gráficos e o mapa de calor serão preenchidos conforme os termos forem registrados.")
    if not base_graficos.empty:
        # Atualiza progressivamente, sem aguardar o fechamento do mês.
        if pec_mapa != "Todos":
            base_graficos = base_graficos[base_graficos["PEC"] == pec_mapa]
        if not base_graficos.empty:
            base_graficos["Escola"] = base_graficos["codigo_seduc"].map(cadastro.set_index("codigo_seduc")["escola"].to_dict())
            base_graficos["Município"] = base_graficos["codigo_seduc"].map(cadastro.set_index("codigo_seduc")["municipio"].to_dict())
            g1, g2 = st.columns(2)
            with g1:
                st.markdown("**Visitas documentadas por PEC**")
                st.bar_chart(base_graficos.groupby("PEC").size().rename("Visitas"))
                st.markdown("**Visitas documentadas por município**")
                st.bar_chart(base_graficos.groupby("Município").size().rename("Visitas"))
            with g2:
                st.markdown("**Visitas documentadas por escola**")
                st.bar_chart(base_graficos.groupby("Escola").size().rename("Visitas"))
            st.caption("Somente termos de visita vinculados ao plano. Justificativas de não realização encerram pendências, mas não são contadas como visitas.")
        else:
            st.info("Nenhuma visita documentada corresponde ao PEC selecionado neste mês.")
    # Status documental por visita: a agenda nunca comprova realização.
    def _gps_status_visita(pec, escola, dia):
        chave = (gps_chave_pec(pec), str(escola), dia)
        documentos = set()
        if not termos_mapa.empty:
            documentos = set((gps_chave_pec(r["PEC"]), str(r["codigo_seduc"]), r["Data"])
                             for _, r in termos_mapa.iterrows())
        justificada = None
        if not justificativas_mapa.empty:
            for _, j in justificativas_mapa.iterrows():
                jd = gps_data_segura(j.get("Data_Prevista"))
                jc = gps_identificar_escola(str(j.get("Escola", "")), cadastro)
                if (gps_chave_pec(j.get("PEC", "")), str(jc), jd) != chave:
                    continue
                situacao = normalizar_texto(j.get("Situacao", ""))
                motivo = str(j.get("Motivo", "")).strip()
                if motivo and any(x in situacao for x in ("NAO REALIZ", "CANCEL")):
                    justificada = motivo
                    break
        if chave in documentos and justificada:
            return "Divergência documental", justificada
        if chave in documentos:
            return "Realizada", "Termo localizado"
        if justificada:
            return "Não realizada — justificada", justificada
        if dia > date.today():
            return "Agendada", "Data futura"
        return "Prevista — aguardando termo", "Execução não comprovada"

    # Ficha mensal por PEC: preserva cancelamentos e distingue agendadas,
    # pendentes, realizadas e justificadas. Nunca transforma plano em termo.
    if not agenda.empty and {"PEC", "Data", "codigo_seduc", "Escola"}.issubset(agenda.columns):
        registros_status = []
        for _, visita in agenda.iterrows():
            dia = gps_data_segura(visita.get("Data"))
            if not dia:
                continue
            status, motivo = _gps_status_visita(visita.get("PEC", ""), visita.get("codigo_seduc", ""), dia)
            registros_status.append({"PEC": str(visita.get("PEC", "")),
                                     "Escola": str(visita.get("Escola", "")),
                                     "Data": dia, "Mês": dia.strftime("%m/%Y"),
                                     "Status": status, "Motivo": motivo})
        gps_status_mensal = pd.DataFrame(registros_status)
        if not gps_status_mensal.empty:
            gps_status_mensal = gps_status_mensal.drop_duplicates(subset=["PEC", "Escola", "Data"])
            with st.expander("📋 Ficha mensal dos PECs — visitas e cancelamentos", expanded=False):
                op_pec = sorted(gps_status_mensal["PEC"].dropna().unique().tolist())
                op_mes = sorted(gps_status_mensal["Mês"].dropna().unique().tolist(),
                                key=lambda x: (int(x[3:]), int(x[:2])), reverse=True)
                c_pec, c_mes = st.columns(2)
                with c_pec:
                    pec_ficha = st.selectbox("PEC", op_pec, key="gps_status_pec")
                with c_mes:
                    mes_ficha = st.selectbox("Mês de referência", op_mes, key="gps_status_mes")
                ficha = gps_status_mensal[(gps_status_mensal["PEC"] == pec_ficha) &
                                          (gps_status_mensal["Mês"] == mes_ficha)].copy()
                total = len(ficha)
                realizadas = int((ficha["Status"] == "Realizada").sum())
                canceladas = int((ficha["Status"] == "Não realizada — justificada").sum())
                pendentes = int(ficha["Status"].str.startswith("Prevista").sum())
                agendadas = int((ficha["Status"] == "Agendada").sum())
                a,b,c,d,e = st.columns(5)
                a.metric("Programadas", total)
                b.metric("Realizadas", realizadas)
                c.metric("Agendadas", agendadas)
                d.metric("Pendentes", pendentes)
                e.metric("Não realizadas", canceladas)
                ficha["Data"] = ficha["Data"].map(lambda x: x.strftime("%d/%m/%Y"))
                st.dataframe(ficha[["Data", "Escola", "Status", "Motivo"]],
                             use_container_width=True, hide_index=True)
                st.download_button("Baixar ficha mensal (CSV)",
                                   ficha.to_csv(index=False, sep=";").encode("utf-8-sig"),
                                   file_name=f"gps_visitas_{mes_ficha.replace('/', '-')}.csv",
                                   mime="text/csv", key="gps_baixar_status_mensal")

    # Calendário único: programação visível em qualquer data; documentação contabilizada à parte.
    modo_tempo = "Passado" if data_ref < hoje_mapa else ("Presente" if data_ref == hoje_mapa else "Futuro")
    agenda_dia = agenda[agenda["Data"] == data_ref].copy() if not agenda.empty else agenda.copy()
    termos_dia = termos_mapa[termos_mapa["Data"] == data_ref].copy() if not termos_mapa.empty else termos_mapa.copy()
    # Exibir toda a programação, inclusive datas passadas. O termo confirma
    # a documentação, não é requisito para que uma visita prevista apareça.
    visitas_periodo = agenda_dia.copy()
    if modo_tempo == "Passado":
        st.caption("Data passada: programação original preservada; a ausência de termo não comprova não realização. Confira a situação documental na ficha.")
        if not termos_dia.empty:
            chaves_previstas = set(zip(visitas_periodo.get("codigo_seduc", pd.Series(dtype=str)).astype(str),
                                       visitas_periodo.get("PEC", pd.Series(dtype=str)).astype(str)))
            adicionais = termos_dia[[ (str(r["codigo_seduc"]),str(r["PEC"])) not in chaves_previstas for _,r in termos_dia.iterrows() ]]
            if not adicionais.empty:
                visitas_periodo = pd.concat([visitas_periodo, adicionais], ignore_index=True)
    if data_ref in FERIADOS_EEC:
        if not agenda_dia.empty:
            st.warning("30/11/2026: feriado institucional para toda a EEC. Existem registros planejados para essa data; verifique o remanejamento.")
        visitas_periodo = visitas_periodo.iloc[0:0].copy()
    if pec_mapa != "Todos" and not visitas_periodo.empty:
        visitas_periodo = visitas_periodo[visitas_periodo["PEC"]==pec_mapa]
    resumo = {}
    if not visitas_periodo.empty:
        for cod, g in visitas_periodo.groupby("codigo_seduc"):
            resumo[str(cod)] = " | ".join(f"{r['PEC']} — {r['Data'].strftime('%d/%m/%Y')} — {r['Atividade']} — {r['Objetivo']} — {r['Horário']}" for _,r in g.iterrows())
    # Frequência oficial por código SEDUC: CSV exportado da planilha MIRACATU.
    # Atualizar o CSV no GitHub substitui os percentuais sem alterar o código.
    caminho_frequencia = pathlib.Path(__file__).resolve().parent / "GPS_frequencia_escolas_2026.csv"
    cadastro["frequencia_pct"] = float("nan")
    if caminho_frequencia.exists():
        try:
            freq = pd.read_csv(caminho_frequencia, dtype={"codigo_seduc": str})
            if {"codigo_seduc", "frequencia_pct"}.issubset(freq.columns):
                freq = freq.drop_duplicates("codigo_seduc", keep="last")
                valores = pd.to_numeric(freq.set_index("codigo_seduc")["frequencia_pct"], errors="coerce")
                cadastro["frequencia_pct"] = cadastro["codigo_seduc"].astype(str).map(valores)
            else:
                st.warning("CSV de frequência sem as colunas obrigatórias: codigo_seduc, frequencia_pct.")
        except Exception as exc:
            st.warning(f"Não foi possível carregar a frequência oficial: {exc}")
    cadastro["agenda_hoje"] = cadastro["codigo_seduc"].astype(str).map(lambda x: resumo.get(x,"Nenhum registro correspondente"))
    contagens = visitas_periodo.groupby("codigo_seduc").size().to_dict() if not visitas_periodo.empty else {}
    cadastro["intensidade"] = cadastro["codigo_seduc"].map(lambda c: int(contagens.get(c,0)))
    c1,c2,c3 = st.columns(3)
    c1.metric("Unidades georreferenciadas",len(cadastro))
    c2.metric("Escolas no período",sum(v>0 for v in contagens.values()))
    # Indicador documental: nunca usar a agenda como prova de visita realizada.
    # A programação continua visível no mapa, mas só termos efetivamente carregados
    # e identificados contam no indicador de visitas com termo.
    termos_indicador = termos_dia.copy()
    if pec_mapa != "Todos" and not termos_indicador.empty:
        termos_indicador = termos_indicador[
            termos_indicador["PEC"].astype(str).map(gps_chave_pec) == gps_chave_pec(pec_mapa)
        ]
    if data_ref in FERIADOS_EEC:
        termos_indicador = termos_indicador.iloc[0:0].copy()
    c3.metric("Visitas com termo", len(termos_indicador))
    if modo_tempo != "Passado" and agenda.empty:
        st.error("Nenhuma visita programada foi carregada. Confira o arquivo CSV da agenda e a importação dos Planos de Trabalho. Zero neste painel significa ausência de dados válidos, não ausência de visitas.")
    elif modo_tempo != "Passado" and visitas_periodo.empty:
        st.info("Há agenda carregada, mas nenhuma visita corresponde à data e aos filtros selecionados. Confira o dia de referência, o PEC e a abrangência dos dados importados.")
    f1,f2,f3 = st.columns([1,2,1])
    municipios = sorted(cadastro["municipio"].unique())
    municipio = f1.selectbox("Município",["Todos"]+municipios,key="gps_municipio_mapa")
    busca = f2.text_input("Buscar escola ou código SEDUC",key="gps_busca_mapa")
    modo = f3.selectbox("Visualização",["Mapa de calor", "Territorial", "Visitas no período"],key="gps_modo_mapa")
    filtrado = cadastro.copy()
    if municipio != "Todos":
        filtrado = filtrado[filtrado["municipio"] == municipio]
    if busca.strip():
        filtrado = filtrado[filtrado["escola"].str.contains(busca,case=False,regex=False) | filtrado["codigo_seduc"].str.contains(busca,regex=False)]
    if filtrado.empty:
        st.info("Nenhuma unidade encontrada.")
        st.stop()
    if modo == "Mapa de calor":
        # Mapa cumulativo dos termos já recebidos; visitas pendentes não são contadas.
        contagens_mes = base_graficos.groupby("codigo_seduc").size().to_dict() if not base_graficos.empty else {}
        filtrado["intensidade"] = filtrado["codigo_seduc"].map(lambda c: int(contagens_mes.get(c, 0)))
    if modo == "Visitas no período":
        filtrado["cor"] = filtrado["intensidade"].apply(lambda n: [22,163,74,245] if n else [150,150,150,180])
    if modo == "Mapa de calor":
        max_cont = max(1, int(filtrado["intensidade"].max()))
        filtrado["cor"] = filtrado["intensidade"].apply(lambda n: [190,40,45,240] if n>=max_cont and n>0 else ([240,130,35,225] if n>0 else [175,180,185,120]))
    # Marcadores tipo pino, conforme referência visual fornecida: cada escola
    # recebe a cor do seu município, sem alteração das coordenadas cadastrais.
    # SVG incorporado como data URI: não depende de arquivo extra no GitHub.
    def gps_icone_escola(cor_rgb):
        r, g, b = [int(v) for v in cor_rgb[:3]]
        preenchimento = f"#{r:02x}{g:02x}{b:02x}"
        svg = ("<svg xmlns='http://www.w3.org/2000/svg' width='64' height='84' viewBox='0 0 64 84'>"
               "<path d='M32 3C15 3 3 16 3 33c0 22 29 47 29 47s29-25 29-47C61 16 49 3 32 3Z' "
               f"fill='{preenchimento}' stroke='#14232d' stroke-width='3.5'/>"
               "<circle cx='32' cy='32' r='13' fill='#ffffff' stroke='#14232d' stroke-width='1.5'/>"
               "</svg>")
        return {"url": "data:image/svg+xml;charset=utf-8," + gps_url_quote(svg, safe=''),
                "width": 64, "height": 84, "anchorX": 32, "anchorY": 80}
    icones_municipios = {nome: gps_icone_escola(rgb) for nome, rgb in cores.items()}
    icone_padrao = gps_icone_escola([85, 85, 85])
    filtrado["icone"] = filtrado["municipio_norm"].map(
        lambda nome: icones_municipios.get(nome, icone_padrao))
    filtrado["quantidade_visitas"] = filtrado["intensidade"]
    geojson, erro_ibge = gps_limites_ibge()
    camadas = []
    if geojson:
        feats = []
        for f in geojson["features"]:
            m = f["properties"]["municipio"]
            f["properties"]["fill"] = cores.get(m,[100,100,100]) + [55]
            f["properties"]["line"] = cores.get(m,[100,100,100]) + [220]
            feats.append(f)
        camadas.append(pdk.Layer("GeoJsonLayer",data={"type":"FeatureCollection","features":feats},
                                 filled=True,stroked=True,get_fill_color="properties.fill",get_line_color="properties.line",
                                 line_width_min_pixels=2,pickable=False))
        # Os nomes ficam acima dos polígonos, com fonte grande e fundo branco.
        # O rótulo de Pedro de Toledo é criado a partir do próprio polígono do IBGE.
        rotulos_municipios = []
        for feicao in feats:
            try:
                lon, lat = gps_centroide_rotulo_municipio(feicao["geometry"])
                nome = feicao["properties"]["municipio"].replace("JUQUIA", "JUQUIÁ")
                rotulos_municipios.append({"longitude": lon, "latitude": lat, "nome": nome})
            except (ValueError, KeyError, TypeError, ZeroDivisionError):
                continue
        # O TextLayer será inserido depois dos pontos das escolas para garantir legibilidade.
    else:
        st.caption("Limites oficiais do IBGE temporariamente indisponíveis. Os pontos cadastrados continuam visíveis.")
        with st.expander("Detalhes da consulta ao IBGE"):
            st.code(str(erro_ibge))
    # A intensidade continua visível como halo atrás do pino, mas nunca substitui
    # a cor municipal do georreferenciamento da escola.
    if modo == "Mapa de calor":
        camadas.append(pdk.Layer("ScatterplotLayer", data=filtrado,
                                 get_position="[longitude,latitude]", get_fill_color="cor",
                                 get_radius="600 + intensidade * 180", radius_min_pixels=9,
                                 radius_max_pixels=29, stroked=False, pickable=False,
                                 id="intensidade_escolas"))
    if geojson and rotulos_municipios:
        # Ícones SVG transparentes garantem rótulos visíveis no deck.gl/Streamlit.
        # Mantidos abaixo dos marcadores, sem interceptar cliques.
        def _gps_icone_nome_municipio(nome):
            from html import escape as _escape_xml
            texto = _escape_xml(str(nome).upper())
            svg = ('<svg xmlns="http://www.w3.org/2000/svg" width="180" height="28" viewBox="0 0 180 28">'
                   '<text x="90" y="19" text-anchor="middle" '
                   'font-family="Arial,Helvetica,sans-serif" font-size="14" '
                   'font-weight="900" fill="#000000">' + texto + '</text></svg>')
            return {"url": "data:image/svg+xml;charset=utf-8," + gps_url_quote(svg, safe=''),
                    "width": 180, "height": 28, "anchorX": 90, "anchorY": 14}
        for rotulo in rotulos_municipios:
            rotulo["icone_nome"] = _gps_icone_nome_municipio(rotulo["nome"])
        camadas.append(pdk.Layer(
            "IconLayer", data=rotulos_municipios,
            get_position="[longitude, latitude]", get_icon="icone_nome",
            get_size=22, size_scale=1, size_min_pixels=18,
            size_max_pixels=24, billboard=True, pickable=False,
            id="nomes_municipios"
        ))
    camadas.append(pdk.Layer("IconLayer", data=filtrado,
                             get_position="[longitude,latitude]", get_icon="icone",
                             get_size=18.5, size_scale=1, size_min_pixels=14,
                             size_max_pixels=24, billboard=True, pickable=True,
                             id="escolas"))
    # Sede: marcador distinto somente após coordenadas cadastradas em Secrets.
    sede_lat = st.secrets.get("GPS_SEDE_URE_LATITUDE", -24.285437)
    sede_lon = st.secrets.get("GPS_SEDE_URE_LONGITUDE", -47.458814)
    if sede_lat is not None and sede_lon is not None:
        try:
            sede = pd.DataFrame([{"latitude":float(sede_lat),"longitude":float(sede_lon),"escola":"SEDE URE MIRACATU", "municipio":"Sede regional", "codigo_seduc":"URE", "agenda_hoje":"Sede administrativa", "conteudo_popup": ("<b>UNIDADE REGIONAL DE ENSINO DE MIRACATU</b><br/>Município: Miracatu/SP<br/>Telefone: (13) 3847-7050<br/>E-mail: <a href=\"mailto:mir@educacao.sp.gov.br\" style=\"color:#ffffff;text-decoration:underline\">mir@educacao.sp.gov.br</a>")}])
            # A sede mantém o tamanho original dos pinos das escolas (37 px),
            # mas usa dourado exclusivo, não utilizado por nenhum município.
            sede["icone"] = [gps_icone_escola([245, 184, 39])]
            camadas.append(pdk.Layer("IconLayer", data=sede,
                                     get_position="[longitude,latitude]", get_icon="icone",
                                     get_size=37, size_scale=1, size_min_pixels=28,
                                     size_max_pixels=48, billboard=True, pickable=True,
                                     id="sede_ure"))
        except (TypeError,ValueError):
            st.warning("Coordenadas da sede da URE inválidas em Secrets.")
    # Cartão original: HTML estático no template do tooltip; somente valores são
    # interpolados pelo deck.gl. Nunca colocar HTML dentro de um campo de dados,
    # pois o Streamlit pode mostrá-lo como texto literal.
    from html import escape as _gps_escape
    from concurrent.futures import ThreadPoolExecutor

    def _gps_pct(valor):
        try:
            if pd.isna(valor):
                return "—"
            return f"{float(valor):.1f}%".replace(".", ",")
        except (TypeError, ValueError):
            return "—"

    # Consulta rodoviária real, com cache de 24 horas; sem fallback em linha reta.
    # Execução paralela evita esperas sequenciais para todas as escolas.
    @st.cache_data(ttl=86400, show_spinner=False)
    def _gps_km_ure_escola(lat, lon, sede_lat, sede_lon):
        km, _ = gps_distancia_rota(((sede_lat, sede_lon), (lat, lon)))
        return km

    sede_origem = (float(sede_lat), float(sede_lon)) if sede_lat is not None and sede_lon is not None else (-24.285437, -47.458814)
    coords_escolas = [(float(r["latitude"]), float(r["longitude"])) for _, r in filtrado.iterrows()]
    def _gps_consulta_km(ponto):
        return _gps_km_ure_escola(ponto[0], ponto[1], sede_origem[0], sede_origem[1])
    with ThreadPoolExecutor(max_workers=10) as pool:
        kms_escolas = list(pool.map(_gps_consulta_km, coords_escolas))
    filtrado["gps_distancia"] = [f"{km:.1f} km (via rodovia)".replace(".", ",") if km is not None
                                 else "Distância rodoviária indisponível" for km in kms_escolas]
    filtrado["gps_nome"] = filtrado["escola"].map(lambda x: _gps_escape(str(x)))
    filtrado["gps_municipio"] = filtrado["municipio"].map(lambda x: _gps_escape(str(x)))
    filtrado["gps_seduc"] = filtrado["codigo_seduc"].map(lambda x: _gps_escape(str(x)))
    # Metas oficiais de Bonificação por Resultados 2026–2027, por código SEDUC.
    metas_path = pathlib.Path(__file__).resolve().parent / "GPS_metas_bonificacao_2026_2027.csv"
    metas_por_codigo = {}
    if metas_path.exists():
        try:
            metas_df = pd.read_csv(metas_path, sep=",", dtype=str, keep_default_na=False, encoding="utf-8-sig")
            metas_por_codigo = metas_df.set_index("codigo_seduc").to_dict("index")
        except Exception as exc:
            st.warning(f"Não foi possível carregar as metas oficiais: {exc}")
    filtrado["gps_meta_ouro"] = filtrado["codigo_seduc"].astype(str).map(
        lambda c: _gps_escape(metas_por_codigo.get(c, {}).get("meta_ouro", "—") or "—"))
    filtrado["gps_meta_ifa"] = filtrado["codigo_seduc"].astype(str).map(
        lambda c: _gps_escape(metas_por_codigo.get(c, {}).get("ifa", "—") or "—"))
    # Visita contabilizada no dia agendado, ainda que o termo esteja pendente.
    # Justificativa formal de não realização retira apenas a visita correspondente.
    contagem_visitas_cartao = {}
    if data_ref <= date.today() and not visitas_periodo.empty:
        for _, visita in visitas_periodo.iterrows():
            cod = str(visita.get("codigo_seduc", ""))
            dia_visita = gps_data_segura(visita.get("Data"))
            if dia_visita is None or dia_visita > date.today():
                continue
            situacao, _ = _gps_status_visita(visita.get("PEC", ""), cod, dia_visita)
            if situacao == "Não realizada — justificada":
                continue
            chave = (gps_chave_pec(visita.get("PEC", "")), cod, dia_visita)
            contagem_visitas_cartao.setdefault(cod, set()).add(chave)
    filtrado["gps_visitas"] = filtrado["codigo_seduc"].astype(str).map(
        lambda c: str(len(contagem_visitas_cartao.get(c, set()))))
    filtrado["gps_data"] = data_ref.strftime("%d/%m/%Y")
    filtrado["gps_frequencia"] = filtrado["frequencia_pct"].map(_gps_pct)
    filtrado["gps_farol"] = filtrado["codigo_seduc"].astype(str).map(
        lambda c: gps_cor_farol(c) or "SEM DADO")
    # O tooltip do pydeck NÃO interpreta HTML passado em campos dinâmicos.
    # Exibir apenas texto nos campos e deixar a formatação no HTML estático.
    filtrado["gps_aviso_farol"] = filtrado["gps_farol"].map(lambda cor:
        "🔴 FAROL SARESP · VERMELHO — ATENÇÃO PRIORITÁRIA" if cor == "VERMELHO" else
        "🟡 FAROL SARESP · AMARELO" if cor == "AMARELO" else
        "🟢 FAROL SARESP · VERDE" if cor == "VERDE" else
        "🔵 FAROL SARESP · AZUL" if cor == "AZUL" else
        "Farol SARESP: classificação oficial não disponível")
    pp_gps = gps_prova_paulista_local()
    pp_map = {} if pp_gps.empty else dict(zip(pp_gps["codigo_seduc"],pp_gps["acertos_pct"]))
    filtrado["gps_prova"] = filtrado["codigo_seduc"].astype(str).map(lambda c: f"{float(pp_map[c]):.1f}%".replace(".", ",") if c in pp_map and pd.notna(pp_map[c]) else "—")
    filtrado["gps_lp"] = "—"
    filtrado["gps_mat"] = "—"
    # Um status por escola/data no cartão; em visitas múltiplas mostra
    # os estados distintos, sem ocultar justificativas de cancelamento.
    status_por_escola = {}
    if not agenda_dia.empty:
        for _, r in agenda_dia.iterrows():
            cod = str(r.get("codigo_seduc", ""))
            status, _ = _gps_status_visita(r.get("PEC", ""), cod, data_ref)
            status_por_escola.setdefault(cod, set()).add(status)
    filtrado["gps_status"] = filtrado["codigo_seduc"].astype(str).map(
        lambda cod: " / ".join(sorted(status_por_escola.get(cod, []))) or "Sem visita agendada")
    filtrado["gps_estilo_visita"] = ""
    filtrado["gps_contato_ure"] = ""
    filtrado["gps_contato_display"] = "none"
    filtrado["gps_visitas_display"] = "flex"
    filtrado["gps_pec"] = "Não informado"
    filtrado["gps_atividade"] = "Nenhuma visita registrada na data"
    filtrado["gps_objetivo"] = "—"
    if not visitas_periodo.empty:
        visitas_por_escola = {}
        for codigo, grupo in visitas_periodo.groupby("codigo_seduc"):
            nomes = list(dict.fromkeys(str(x).strip() for x in grupo["PEC"] if str(x).strip()))
            atividades = list(dict.fromkeys(str(x).strip() for x in grupo["Atividade"] if str(x).strip()))
            objetivos = list(dict.fromkeys(str(x).strip() for x in grupo["Objetivo"] if str(x).strip()))
            visitas_por_escola[str(codigo)] = (
                "; ".join(nomes) or "Não informado",
                "; ".join(atividades) or "Não informado",
                "; ".join(objetivos) or "Não informado",
            )
        for idx, r in filtrado.iterrows():
            campos = visitas_por_escola.get(str(r["codigo_seduc"]))
            if campos:
                filtrado.at[idx, "gps_pec"] = _gps_escape(campos[0])
                filtrado.at[idx, "gps_atividade"] = _gps_escape(campos[1])
                filtrado.at[idx, "gps_objetivo"] = _gps_escape(campos[2])

    # Tooltip horizontal compacto: todo o conteúdo visível ao passar o mouse.
    # Descrições extensas ficam completas na ficha escolar (clique no pino).
    def _gps_resumo_tooltip(valor, limite=110):
        valor = str(valor or "").strip()
        return _gps_escape(valor[:limite - 1] + "…" if len(valor) > limite else valor)

    filtrado["gps_pec"] = filtrado["gps_pec"].map(lambda x: _gps_resumo_tooltip(x, 70))
    filtrado["gps_atividade"] = filtrado["gps_atividade"].map(lambda x: _gps_resumo_tooltip(x, 105))
    filtrado["gps_objetivo"] = filtrado["gps_objetivo"].map(lambda x: _gps_resumo_tooltip(x, 105))

    tooltip_html = """
    <div style="width:min(430px,calc(100vw - 46px));font-family:Arial,sans-serif;color:#fff;box-sizing:border-box;line-height:1.25;">
      <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:6px;margin-bottom:5px;">
        <div style="flex:1;min-width:0;">
          <div style="font-size:16px;font-weight:800;line-height:1.12;margin:0 0 3px;">{gps_nome}</div>
          <div style="font-size:11px;color:#e1eef3;">{gps_municipio} · SEDUC {gps_seduc}</div>
        </div>
        <div style="flex:0 0 auto;background:#31505c;border-radius:5px;padding:4px 6px;text-align:right;white-space:nowrap;">
          <div style="font-size:10px;font-weight:800;color:#fff;">🎯 METAS SARESP</div>
          <div style="font-size:11px;color:#fff;"><b>Ouro:</b> {gps_meta_ouro} &nbsp; <b>IFA:</b> {gps_meta_ifa}</div>
        </div>
      </div>
      <div style="font-size:11px;font-weight:700;color:#d5eaf0;margin:4px 0 7px;">{gps_aviso_farol}</div>
      <div style="display:flex;gap:9px;align-items:flex-start;">
        <div style="flex:1 1 48%;min-width:0;font-size:12px;overflow-wrap:anywhere;">
          <div style="display:{gps_contato_display};font-size:11px;line-height:1.45;margin-bottom:5px;">
            <div>Telefone: <a href="tel:+551338477050" style="color:#fff;text-decoration:underline;">(13) 3847-7050</a></div>
            <div>E-mail:</div>
            <div><a href="mailto:mir@educacao.sp.gov.br" style="color:#fff;text-decoration:underline;">mir@educacao.sp.gov.br</a></div>
          </div>
          <div style="display:{gps_visitas_display};justify-content:space-between;gap:4px;align-items:center;margin-bottom:4px;">
            <b>Visitas: {gps_visitas}</b>
            <span style="background:#36505d;border-radius:9px;padding:2px 4px;font-size:10px;white-space:nowrap;">{gps_data}</span>
          </div>
          <div style="display:{gps_visitas_display};margin-bottom:3px;"><b>Status:</b> {gps_status}</div>
          <div style="display:{gps_visitas_display};margin-bottom:3px;"><b>PEC:</b> {gps_pec}</div>
          <div style="display:{gps_visitas_display};margin-bottom:3px;"><b>Atividade:</b> {gps_atividade}</div>
          <div style="display:{gps_visitas_display};"><b>Objetivo:</b> {gps_objetivo}</div>
        </div>
        <div style="flex:1 1 52%;min-width:0;">
          <div style="font-size:12px;font-weight:800;margin-bottom:4px;">Raio-X Pedagógico</div>
          <div style="display:grid;grid-template-columns:1fr 1fr;gap:4px;">
            <div style="background:#dceffb;color:#174c73;padding:5px 4px;border-radius:5px;min-width:0;">
              <div style="font-size:10px;font-weight:700;">Frequência</div><div style="font-size:15px;font-weight:800;">{gps_frequencia}</div>
            </div>
            <div style="background:#ede5fa;color:#60378f;padding:5px 4px;border-radius:5px;min-width:0;">
              <div style="font-size:10px;font-weight:700;">Prova Paulista</div><div style="font-size:15px;font-weight:800;">{gps_prova}</div>
            </div>
            <div style="background:#fff0df;color:#88480f;padding:5px 4px;border-radius:5px;min-width:0;">
              <div style="font-size:10px;font-weight:700;">Português</div><div style="font-size:15px;font-weight:800;">{gps_lp}</div><div style="font-size:9px;">Abaixo do Básico</div>
            </div>
            <div style="background:#dff3e9;color:#126443;padding:5px 4px;border-radius:5px;min-width:0;">
              <div style="font-size:10px;font-weight:700;">Matemática</div><div style="font-size:15px;font-weight:800;">{gps_mat}</div><div style="font-size:9px;">Abaixo do Básico</div>
            </div>
          </div>
        </div>
      </div>
      <div style="border-top:1px solid #44606b;margin:6px 0 4px;"></div>
      <div style="font-size:11px;color:#e1eef3;"><b>Distância rodoviária da URE:</b> {gps_distancia}</div>
    </div>"""
    # A sede tem dados próprios; placeholders comuns são preenchidos para que
    # a passagem do mouse nunca mostre nomes de campos ou HTML literal.
    if "sede" in locals() and not sede.empty:
        sede["gps_meta_ouro"] = _gps_escape(metas_por_codigo.get("URE", {}).get("meta_ouro", "—") or "—")
        sede["gps_meta_ifa"] = _gps_escape(metas_por_codigo.get("URE", {}).get("ifa", "—") or "—")
        sede["gps_estilo_visita"] = "display:none;"
        sede["gps_aviso_farol"] = ""
        sede["gps_contato_ure"] = ""
        sede["gps_contato_display"] = "block"
        sede["gps_visitas_display"] = "none"
        sede["gps_nome"] = "UNIDADE REGIONAL DE ENSINO DE MIRACATU"
        sede["gps_municipio"] = "Miracatu/SP"
        sede["gps_seduc"] = "URE"
        sede["gps_visitas"] = "—"
        sede["gps_data"] = data_ref.strftime("%d/%m/%Y")
        sede["gps_status"] = "Sede administrativa"
        sede["gps_pec"] = "Sede administrativa"
        sede["gps_atividade"] = "Telefone: (13) 3847-7050"
        sede["gps_objetivo"] = "E-mail: mir@educacao.sp.gov.br"
        # Consolidação regional por matrícula/alunos, sem inventar dados.
        # A média da PP é estimada a partir dos percentuais por escola;
        # não substitui a taxa oficial calculada por avaliação.
        freq_base_path = pathlib.Path(__file__).resolve().parent / "GPS_frequencia_escolas_2026.csv"
        sede["gps_frequencia"] = "—"
        if freq_base_path.exists():
            try:
                _fr = pd.read_csv(freq_base_path, encoding="utf-8-sig", dtype={"codigo_seduc": str})
                _fr["frequencia_pct"] = pd.to_numeric(_fr["frequencia_pct"], errors="coerce")
                _fr["matriculas_ativas"] = pd.to_numeric(_fr["matriculas_ativas"], errors="coerce")
                _fr = _fr[_fr["frequencia_pct"].between(0, 100) & (_fr["matriculas_ativas"] > 0)]
                if not _fr.empty:
                    sede["gps_frequencia"] = _gps_pct((_fr["frequencia_pct"] * _fr["matriculas_ativas"]).sum() / _fr["matriculas_ativas"].sum())
            except (OSError, ValueError, KeyError, pd.errors.ParserError):
                pass
        sede["gps_prova"] = "—"
        if not pp_gps.empty and {"acertos_pct", "total_alunos"}.issubset(pp_gps.columns):
            _pp = pp_gps.copy()
            _pp["acertos_pct"] = pd.to_numeric(_pp["acertos_pct"], errors="coerce")
            _pp["total_alunos"] = pd.to_numeric(_pp["total_alunos"], errors="coerce")
            _pp = _pp[_pp["acertos_pct"].between(0, 100) & (_pp["total_alunos"] > 0)]
            if not _pp.empty:
                sede["gps_prova"] = _gps_pct((_pp["acertos_pct"] * _pp["total_alunos"]).sum() / _pp["total_alunos"].sum())
        sede["gps_lp"] = "—"
        sede["gps_mat"] = "—"
        sede["gps_distancia"] = "0 km (sede)"
    camadas = [camada for camada in camadas if getattr(camada, "id", None) not in ("escolas", "sede_ure")]
    camadas.append(pdk.Layer("IconLayer", data=filtrado,
                             get_position="[longitude,latitude]", get_icon="icone",
                             get_size=18.5, size_scale=1, size_min_pixels=14,
                             size_max_pixels=24, billboard=True, pickable=True, auto_highlight=True, id="escolas"))
    if "sede" in locals() and not sede.empty:
        camadas.append(pdk.Layer("IconLayer", data=sede,
                                 get_position="[longitude,latitude]", get_icon="icone",
                                 get_size=37, size_scale=1, size_min_pixels=28,
                                 size_max_pixels=48, billboard=True, pickable=True, auto_highlight=True, id="sede_ure"))
    tooltip = {"html":tooltip_html,
               "style":{"backgroundColor":"#17313d","color":"white","fontSize":"13px",
                        "maxWidth":"min(446px, calc(100vw - 30px))","borderRadius":"10px","padding":"7px",
                        "overflow":"visible",
                        "boxSizing":"border-box"}}
    vista = pdk.ViewState(latitude=float(filtrado.latitude.mean()),longitude=float(filtrado.longitude.mean()),zoom=9 if municipio=="Todos" else 11)
    evento = st.pydeck_chart(pdk.Deck(layers=camadas,initial_view_state=vista,tooltip=tooltip,map_style=None),
                             use_container_width=True,on_select="rerun",selection_mode="single-object",key=f"gps_mapa_selecao_{st.session_state.get('gps_versao_mapa', 0)}")
    selecionado = None
    try:
        selecoes = evento.selection.objects.get("escolas",[])
        if selecoes:
            selecionado = str(selecoes[0].get("codigo_seduc",""))
    except (AttributeError,TypeError,KeyError,IndexError):
        pass
    # Alternativa acessível ao clique: seleção explícita por escola, confiável
    # em navegadores que não propagam eventos de IconLayer ao Streamlit.
    opcoes_escolas = {str(r["codigo_seduc"]): f'{r["escola"]} — {r["municipio"]} (SEDUC {r["codigo_seduc"]})'
                      for _,r in filtrado.sort_values("escola").iterrows()}
    codigos_opcoes = [""] + list(opcoes_escolas)
    codigo_escolhido = st.selectbox(
        "🏫 Abrir ficha da escola (alternativa ao clique no pino)",
        options=codigos_opcoes,
        format_func=lambda c: opcoes_escolas.get(c, "Selecione uma escola"),
        key="gps_mapa_escola_ficha")
    if codigo_escolhido:
        selecionado = codigo_escolhido
    # A seleção do IconLayer dispara rerun; na nova execução, a ficha substitui
    # a visualização do mapa. O mesmo vale para a seleção acessível por lista.
    if selecionado and selecionado in set(cadastro["codigo_seduc"].astype(str)):
        st.session_state["gps_escola_detalhe_direto"] = selecionado
        st.session_state["gps_data_ultima_selecao"] = data_ref
        st.rerun()
    st.subheader(f"📅 Visitas e atividades — {data_ref.strftime('%d/%m/%Y')}")
    if visitas_periodo.empty:
        st.info("Nenhuma visita encontrada para esta data nos documentos atualmente carregados. Isso não comprova ausência de atividade.")
    else:
        linhas_visitas = visitas_periodo.copy()
        if municipio != "Todos":
            codigos_municipio = set(filtrado["codigo_seduc"].astype(str))
            linhas_visitas = linhas_visitas[linhas_visitas["codigo_seduc"].astype(str).isin(codigos_municipio)]
        if busca.strip():
            codigos_busca = set(filtrado["codigo_seduc"].astype(str))
            linhas_visitas = linhas_visitas[linhas_visitas["codigo_seduc"].astype(str).isin(codigos_busca)]
        nomes_escolas = cadastro.set_index("codigo_seduc")["escola"].to_dict()
        linhas_visitas.insert(0, "Escola", linhas_visitas["codigo_seduc"].astype(str).map(nomes_escolas))
        campos_visitas = [c for c in ["Escola","PEC","Data","Atividade","Objetivo","Situação","Fonte"] if c in linhas_visitas.columns]
        st.dataframe(gps_formatar_datas_exibicao(linhas_visitas[campos_visitas]), use_container_width=True, hide_index=True)
        st.caption("Fonte: programação disponível e termos identificados. Dados incompletos não devem ser interpretados como ausência de visita.")
    if selecionado and selecionado in set(cadastro["codigo_seduc"].astype(str)):
        st.session_state["gps_escola_selecionada"] = selecionado
    codigo_ficha = st.session_state.get("gps_escola_selecionada")
    # A ficha é exibida em tela própria, não duplicada abaixo do mapa.
    with st.expander("📋 Conferência histórica: Plano × Termo × Justificativa", expanded=False):
        if agenda.empty:
            st.info("Nenhuma programação datada disponível para conferência.")
        else:
            agenda_aud = agenda.copy()
            agenda_aud["Escola"] = agenda_aud["codigo_seduc"].map(cadastro.set_index("codigo_seduc")["escola"].to_dict())
            conf = gps_conciliar_documentos(agenda_aud, df_termos_drive, justificativas_mapa)
            if pec_mapa != "Todos" and not conf.empty:
                conf = conf[conf["PEC"].map(gps_chave_pec)==gps_chave_pec(pec_mapa)]
            st.dataframe(gps_formatar_datas_exibicao(conf), use_container_width=True, hide_index=True)
            st.caption("Termos e justificativas podem corrigir o status do passado sem apagar o plano original. Justificativas automáticas requerem GPS_justificativas_validadas.csv ou integração documental validada.")
    if destino_gps == "Cadastro das Unidades":
        if st.button("🏫 Abrir ficha pedagógica completa", key="gps_cadastro_abrir_ficha"):
            st.session_state["gps_destino"] = "Ficha da Escola"
            st.rerun()
        st.dataframe(filtrado[["codigo_seduc","escola","municipio","tipo","endereco"]],hide_index=True,use_container_width=True)
    if selecionado and selecionado in set(cadastro["codigo_seduc"]):
        st.session_state["gps_escola_selecionada"] = selecionado
    if destino_gps != "Cadastro das Unidades":
        st.caption("Passe o mouse para ver os registros do período; clique no marcador para abrir a ficha. Mapa passado = termos documentados; presente/futuro = programação, sem rastreamento físico.")
    codigo_atual = st.session_state.get("gps_escola_selecionada")
    # Ficha da data selecionada já exibida imediatamente abaixo do mapa.
    if destino_gps in ("Rotas e Distâncias", "Cobertura Territorial"):
        st.subheader("🚗 Quilometragem dos PECs")
        st.caption("Cálculo automático de percurso rodoviário estimado. Planejado: Plano de Trabalho; documentado: Termos de Acompanhamento identificados. Não representa rastreamento real.")
        from datetime import timedelta as _gps_timedelta
        inicio_semana = data_ref - _gps_timedelta(days=data_ref.weekday())
        inicio_mes = data_ref.replace(day=1)
        periodos_km = {
            "Dia": (data_ref, data_ref),
            "Semana": (inicio_semana, inicio_semana + _gps_timedelta(days=6)),
            "Mês": (inicio_mes, (inicio_mes.replace(day=28) + _gps_timedelta(days=4)).replace(day=1) - _gps_timedelta(days=1)),
        }
        agenda_km = agenda.copy()
        termos_km = termos_mapa.copy()
        if pec_mapa != "Todos":
            agenda_km = agenda_km[agenda_km["PEC"].map(gps_chave_pec) == gps_chave_pec(pec_mapa)]
            if not termos_km.empty:
                termos_km = termos_km[termos_km["PEC"].map(gps_chave_pec) == gps_chave_pec(pec_mapa)]

        # Distâncias entre sede e escola: independentes de programação ou documentação.
        st.markdown("**Distância da URE até cada escola**")
        escolas_km = filtrado.copy()
        if not escolas_km.empty:
            escolas_km = escolas_km.sort_values("escola")
            linhas_escolas_km = []
            for _, escola_km in escolas_km.iterrows():
                km_ida, _ = gps_distancia_rota(((-24.285437, -47.458814), (float(escola_km["latitude"]), float(escola_km["longitude"]))))
                linhas_escolas_km.append({"Escola": escola_km["escola"], "Município": escola_km["municipio"], "Km URE → escola": km_ida})
            tabela_escolas_km = pd.DataFrame(linhas_escolas_km)
            st.dataframe(tabela_escolas_km, hide_index=True, use_container_width=True)
            if tabela_escolas_km["Km URE → escola"].isna().any():
                st.caption("Algumas distâncias rodoviárias estão indisponíveis; não foram substituídas por estimativas em linha reta.")

        for nome_periodo, (inicio_km, fim_km) in periodos_km.items():
            st.markdown(f"**{nome_periodo} — {inicio_km.strftime('%d/%m/%Y')} a {fim_km.strftime('%d/%m/%Y')}**")
            planejadas_km = agenda_km[agenda_km["Data"].apply(lambda d: isinstance(d, date) and inicio_km <= d <= fim_km)] if not agenda_km.empty else agenda_km
            documentadas_km = termos_km[termos_km["Data"].apply(lambda d: isinstance(d, date) and inicio_km <= d <= fim_km)] if not termos_km.empty else termos_km
            # Os termos são a única fonte da quilometragem documentada.
            previsto_km = gps_resumo_quilometragem(planejadas_km, cadastro)
            realizado_km = gps_resumo_quilometragem(documentadas_km, cadastro)
            def _gps_agregar_km(df, coluna):
                if df.empty:
                    return pd.DataFrame(columns=["PEC", coluna])
                return df.groupby("PEC", as_index=False)["Km rodoviários"].sum(min_count=1).rename(columns={"Km rodoviários": coluna})
            resumo_previsto = _gps_agregar_km(previsto_km, "Km planejados")
            resumo_documentado = _gps_agregar_km(realizado_km, "Km documentados")
            resumo_periodo = pd.merge(resumo_previsto, resumo_documentado, on="PEC", how="outer")
            if resumo_periodo.empty:
                st.info("Nenhum deslocamento planejado ou documentado neste período.")
            else:
                st.dataframe(resumo_periodo.sort_values("PEC"), hide_index=True, use_container_width=True)
                if resumo_periodo[["Km planejados", "Km documentados"]].isna().any().any():
                    st.caption("Células vazias indicam ausência de registros ou rota indisponível; não equivalem a zero quilômetro.")
        st.caption("A quilometragem documentada é uma estimativa do trajeto URE → escolas com termo → URE, não uma medição de deslocamento efetivo. Termos novos passam a integrar os cálculos quando forem carregados pelo GPS.")
    st.stop()

if destino_gps == "Testes de conexão":
    if pasta_atual != "CEC":
        st.error("Acesso restrito ao CEC.")
        st.stop()
    st.title("Gestão do Sistema — Integrações")
    st.caption("Ambiente experimental. Nenhum indicador real será publicado por estes testes.")
    if st.button("Testar conexão LAB", key="gps_teste_hibrido_lab"):
        try:
            from gps_integracao import consultar_visitas_lab, limpar_cache_lab
            limpar_cache_lab()
            resultado_lab = consultar_visitas_lab()
            st.success("Conexão com a base fictícia LAB confirmada.")
            st.caption(f"Consulta externa: {resultado_lab['tempo_externo']:.3f} s")
        except Exception:
            st.error("Não foi possível consultar a base experimental.")
    if st.button("Testar conexão da frequência V7.3", key="gps_teste_freq_v73"):
        try:
            from gps_integracao import testar_conexao_frequencia
            with st.spinner("Validando comunicação e bloqueio de publicação..."):
                resultado = testar_conexao_frequencia()
            testes = resultado.get("testes", [])
            for teste in testes:
                (st.success if teste.get("aprovado") else st.error)(teste.get("teste", "Teste") + (": APROVADO" if teste.get("aprovado") else ": FALHOU"))
            if resultado.get("status") == "OK" and len(testes) == 3 and all(t.get("aprovado") for t in testes):
                st.success("3/3 testes externos aprovados. Publicação bloqueada.")
                st.caption(f"Tempo total: {resultado.get('tempo_segundos', 0)} s")
            else:
                st.error("Conexão ou bloqueio não confirmado. Mantenha a publicação desativada.")
        except Exception:
            st.error("Não foi possível executar o teste externo.")
    st.stop()

if pagina_gps == "📁 Fontes de Dados":
    st.title("📁 Fontes de Dados — GPS URE Miracatu")
    st.caption("Inventário de arquivos nas pastas do Drive. A listagem não importa nem consolida resultados automaticamente.")
    if st.button("Sincronizar Planilhas & Drive", key="gps_sync_legado"):
        st.cache_data.clear()
        st.rerun()
    fonte = st.selectbox("Fonte", list(PASTAS_FONTES_GPS), key="gps_fonte_drive")
    pasta_id = PASTAS_FONTES_GPS[fonte]
    st.link_button("Abrir pasta no Google Drive", f"https://drive.google.com/drive/folders/{pasta_id}")
    with st.spinner("Verificando acesso e arquivos..."):
        itens, erro = inventariar_fonte_drive(pasta_id, GOOGLE_DRIVE_API_KEY)
    if erro:
        st.error("Acesso ou leitura não confirmado: " + erro)
        st.info("O acesso a outras pastas do Drive não garante acesso a esta. Não torne os arquivos públicos; uma autorização privada poderá ser necessária.")
    if itens:
        inventario = pd.DataFrame(itens)
        st.metric("Arquivos encontrados", len(inventario))
        st.dataframe(inventario, use_container_width=True, hide_index=True)
        st.download_button("Baixar inventário CSV", inventario.to_csv(index=False).encode("utf-8-sig"),
                           file_name="gps_inventario_drive.csv", mime="text/csv")
    elif not erro:
        st.info("Nenhum arquivo encontrado nesta pasta ou nas subpastas acessíveis.")
    st.info("Este inventário é diagnóstico administrativo, não representa resultados pedagógicos consolidados.")
    st.stop()

st.title("🧭 GPS — Guia Pedagógico Semanal")
st.caption("Planejamento Mensal Integrado, Indicadores Hierárquicos e Acompanhamento — URE de Miracatu")

lista_abas = [
    "📋 Plano de Trabalho & Planner Mensal",
    "📝 Avaliações",
    "💻 Plataformas Digitais",
    "🏫 Frequência Escolar",
    "📅 Agenda SEDUC, CEC & Feriados",
    "📚 Diretrizes das Pastas (Res. SEDUC 01/2026)"
]
if eh_cec_ou_at:
    lista_abas.insert(4, "🛡️ Painel Exclusivo CEC (Confronto & Fechamento)")

# A navegação lateral substitui as abas horizontais.
# A escolha de cada subitem mostra apenas o módulo correspondente.

# --- ABA 1: PLANO DE TRABALHO & PLANNER MENSAL LADO A LADO ---
if destino_gps in ("Plano de Trabalho PEC", "Planner Mensal"):
    st.subheader("Elaboração do Plano de Trabalho (Modelo Oficial URE Miracatu)")
    st.caption("Submeta o arquivo gerado na pasta do Google Drive até o 2º dia útil do mês. Após cada visita, deposite o Termo de Visita em PDF na sua pasta do Drive.")

    # 1. Seletor do Mês e Ano do Planejamento (ATPCs e Prova Paulista mais atual são identificadas automaticamente)
    c_top1, c_top2 = st.columns(2)
    with c_top1:
        mes_plano = st.selectbox(
            "Mês do Plano:",
            list(range(1, 13)),
            index=datetime.now().month - 1,
            format_func=lambda m: ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"][m - 1],
            key="mes_planner_top"
        )
    with c_top2:
        ano_plano = st.number_input("Ano do Plano:", min_value=2025, max_value=2030, value=datetime.now().year, key="ano_planner_top")

    # Monta dinamicamente as opções de indicadores já detectando a Prova Paulista mais atual do período
    opcoes_criterio_dict = construir_opcoes_criterio_prioridade(df_ind_usuario, ano_ref=ano_plano, mes_ref=mes_plano)

    st.markdown("---")

    # ==========================================================================
    # TELA DIVIDIDA EM DOIS: ESQUERDA = PLANNER MENSAL | DIREITA = LANÇAMENTO
    # ==========================================================================
    col_planner, col_lancamento = st.columns([1.35, 1.0], gap="large")

    # --- LADO DIREITO: FILTRO DE PRIORIDADE + LANÇAMENTO + SUGESTÃO AUTOMÁTICA DE ATPC DO DRIVE ---
    with col_lancamento:
        st.markdown("### ✍️ Lançar Visita / Ação no Plano")

        criterio_prio_sel = st.selectbox(
            "🎯 Filtrar Escolas Prioritárias pelo Indicador:",
            options=list(opcoes_criterio_dict.keys()),
            format_func=lambda k: opcoes_criterio_dict[k],
            key="filtro_criterio_prioridade_live",
            help="Selecione o indicador (Prova Paulista 3º Bimestre, SARESP, Frequência, Plataforma ou Todos) para listar abaixo as escolas prioritárias pós-filtro."
        )

        # Base filtrada pelo indicador para listar dinamicamente os componentes disponíveis
        df_base_indicador = filtrar_base_por_criterio_prioridade(
            df_ind_usuario,
            criterio_prio_sel,
            ano_ref=ano_plano,
            mes_ref=mes_plano
        )

        componentes_disp = ["Todos os Componentes"]
        if not df_base_indicador.empty and "Componente" in df_base_indicador.columns:
            comps_unicos = sorted([
                str(c).strip()
                for c in df_base_indicador["Componente"].dropna().unique().tolist()
                if str(c).strip() and str(c).strip().lower() not in ["nan", "none", "frequência", "frequencia"]
            ])
            componentes_disp.extend(comps_unicos)

        comp_filtro_sel = st.selectbox(
            "📚 Filtrar por Componente Curricular (recalcula prioridade):",
            options=componentes_disp,
            key="filtro_componente_prioridade_live",
            help="Filtre por componente específico (ex.: Matemática, Língua Portuguesa) para recalcular o ranking das escolas e liberar o filtro por turma."
        )

        # Calcula o ranking pós-filtro conforme Indicador + Componente escolhidos
        df_ranking_prio = obter_ranking_escolas_prioritarias(
            df_ind_usuario,
            pasta_atual,
            escolas_usuario,
            criterio_chave=criterio_prio_sel,
            df_recomp_sheets=df_recomposicao_sheets,
            ano_ref=ano_plano,
            mes_ref=mes_plano,
            nome_crit_label=opcoes_criterio_dict.get(criterio_prio_sel, ""),
            componente_filtro=comp_filtro_sel
        )

        # Monta lista pós-filtro com rótulos ricos mostrando posição de prioridade e índice do indicador
        mapa_rotulo_para_escola = {}
        opcoes_locais_rotulos = []
        if not df_ranking_prio.empty:
            for _, r_p in df_ranking_prio.iterrows():
                esc_nome = str(r_p["Escola"]).strip()
                prio_txt = str(r_p.get("Prioridade", "")).strip()
                pct_val = r_p.get("Indicador_Medio_Pct", np.nan)
                farol_txt = str(r_p.get("Farol", ""))
                icone_f = "🔴" if "Vermelho" in farol_txt else ("🟡" if "Amarelo" in farol_txt else ("🟢" if "Verde" in farol_txt else ("🔵" if "Azul" in farol_txt else "⚪")))
                if pd.notna(pct_val):
                    rotulo = f"{prio_txt} Prioritária | {esc_nome} ({pct_val:.1f}% {icone_f})"
                elif "Qtd_Estudantes_Recomposicao" in r_p and pd.notna(r_p["Qtd_Estudantes_Recomposicao"]):
                    rotulo = f"{prio_txt} Prioritária | {esc_nome} ({int(r_p['Qtd_Estudantes_Recomposicao'])} est. Recomposição)"
                else:
                    rotulo = f"{prio_txt} | {esc_nome}"
                opcoes_locais_rotulos.append(rotulo)
                mapa_rotulo_para_escola[rotulo] = esc_nome
        else:
            lista_esc_fb = escolas_usuario if (eh_pec_qualidade or escolas_usuario) else ESCOLAS_URE_MIRACATU
            for esc_nome in lista_esc_fb:
                opcoes_locais_rotulos.append(esc_nome)
                mapa_rotulo_para_escola[esc_nome] = esc_nome

        for local_extra in ["URE Miracatu", "Reunião Virtual / EFAPE / SEDUC"]:
            opcoes_locais_rotulos.append(local_extra)
            mapa_rotulo_para_escola[local_extra] = local_extra

        busca_inicio = st.text_input(
            "🔎 Identificar escola pelo início (opcional):",
            placeholder="Digite o início do nome para localizar na lista pós-filtro...",
            key="busca_inicio_escola"
        )

        indice_sugerido = 0
        if busca_inicio.strip():
            termo_norm = normalizar_texto(busca_inicio).replace("EE ", "")
            match_inicio = next(
                (i for i, rot in enumerate(opcoes_locais_rotulos)
                 if normalizar_texto(mapa_rotulo_para_escola[rot]).replace("EE ", "").startswith(termo_norm)
                 or normalizar_texto(mapa_rotulo_para_escola[rot]).startswith(normalizar_texto(busca_inicio))),
                None
            )
            if match_inicio is None:
                match_inicio = next(
                    (i for i, rot in enumerate(opcoes_locais_rotulos) if termo_norm in normalizar_texto(mapa_rotulo_para_escola[rot])),
                    0
                )
            indice_sugerido = match_inicio

        rotulo_escolhido = st.selectbox(
            "1. Escola Prioritária (Pós-Filtro) ou Local Selecionado:",
            opcoes_locais_rotulos,
            index=indice_sugerido,
            key="esc_lancamento_live"
        )
        escola_sel_form = mapa_rotulo_para_escola[rotulo_escolhido]

        # Exibe o diagnóstico pós-filtro da escola selecionada (Indicador + Componente)
        if not df_ranking_prio.empty and escola_sel_form in df_ranking_prio["Escola"].values:
            linha_diag = df_ranking_prio[df_ranking_prio["Escola"] == escola_sel_form].iloc[0]
            rot_comp_diag = f" | {comp_filtro_sel}" if comp_filtro_sel != "Todos os Componentes" else ""
            st.caption(
                f"📊 **Diagnóstico Pós-Filtro ({opcoes_criterio_dict[criterio_prio_sel]}{rot_comp_diag}):** "
                f"{linha_diag.get('Prioridade', '')} lugar — {linha_diag.get('Detalhe_Indicador', '')}"
            )

        # Filtro em cascata por Turma da Escola selecionada (ranqueada por criticidade)
        turma_sel_form = "Todas as Turmas"
        df_base_comp_turma = df_base_indicador.copy()
        if comp_filtro_sel != "Todos os Componentes" and not df_base_comp_turma.empty:
            comp_f_norm = normalizar_texto(comp_filtro_sel)
            df_base_comp_turma = df_base_comp_turma[
                df_base_comp_turma["Componente"].apply(
                    lambda x: normalizar_texto(x) == comp_f_norm or comp_f_norm in normalizar_texto(x)
                )
            ]

        if not df_base_comp_turma.empty and escola_sel_form not in ["URE Miracatu", "Reunião Virtual / EFAPE / SEDUC"]:
            esc_norm_sel = normalizar_texto(escola_sel_form)
            df_esc_turmas = df_base_comp_turma[
                (df_base_comp_turma["Escola"].apply(lambda x: esc_norm_sel in normalizar_texto(x) or normalizar_texto(x) in esc_norm_sel))
                & (df_base_comp_turma["Nivel_Granularidade"].isin(["TURMA", "ESTUDANTE"]))
                & (~df_base_comp_turma["Turma"].astype(str).str.contains("Consolidado", case=False, na=False))
            ].copy()

            if not df_esc_turmas.empty:
                df_nivel_tur = df_esc_turmas[df_esc_turmas["Nivel_Granularidade"] == "TURMA"]
                base_agg_tur = df_nivel_tur if not df_nivel_tur.empty else df_esc_turmas

                df_rank_turmas = (
                    base_agg_tur.groupby("Turma", as_index=False)
                    .agg(Media_Pct=("Proficiencia_Pct", "mean"))
                    .sort_values(by=["Media_Pct", "Turma"], ascending=[True, True])
                    .reset_index(drop=True)
                )
                df_rank_turmas["Media_Pct"] = df_rank_turmas["Media_Pct"].round(1)

                mapa_rotulo_turma = {"Todas as Turmas (Atuação Geral na Escola)": "Todas as Turmas"}
                opcoes_turmas_rotulos = ["Todas as Turmas (Atuação Geral na Escola)"]

                for idx_t, r_t in df_rank_turmas.iterrows():
                    t_nome = str(r_t["Turma"]).strip()
                    t_pct = r_t["Media_Pct"]
                    t_farol = classificar_farol_nivel(t_pct)
                    t_ico = "🔴" if "Vermelho" in t_farol else ("🟡" if "Amarelo" in t_farol else ("🟢" if "Verde" in t_farol else "🔵"))
                    rot_t = f"{idx_t + 1}º Prioritária | {t_nome} ({t_pct:.1f}% {t_ico})"
                    opcoes_turmas_rotulos.append(rot_t)
                    mapa_rotulo_turma[rot_t] = t_nome

                rot_turma_escolhida = st.selectbox(
                    "🎓 Filtrar por Turma da Escola (Pós-Filtro):",
                    options=opcoes_turmas_rotulos,
                    key=f"turma_lancamento_live_{escola_sel_form}_{comp_filtro_sel}"
                )
                turma_sel_form = mapa_rotulo_turma[rot_turma_escolhida]

                if turma_sel_form != "Todas as Turmas":
                    df_det_turma = df_esc_turmas[df_esc_turmas["Turma"] == turma_sel_form]
                    media_t = round(df_det_turma["Proficiencia_Pct"].mean(), 1)
                    farol_t = classificar_farol_nivel(media_t)
                    profs_t = [
                        p for p in df_det_turma["Professor"].dropna().unique().tolist()
                        if str(p).strip() and str(p).strip().lower() not in ["nan", "none", "-"]
                    ] if "Professor" in df_det_turma.columns else []
                    alunos_crit = df_det_turma[
                        (df_det_turma["Nivel_Granularidade"] == "ESTUDANTE") & (df_det_turma["Proficiencia_Pct"] <= 40.0)
                    ]["Estudante"].nunique()

                    detalhes_t_txt = [f"📊 **Foco na Turma {turma_sel_form}:** {media_t:.1f}% ({farol_t})"]
                    if profs_t:
                        detalhes_t_txt.append(f"👩‍🏫 **Docente:** {', '.join(profs_t)}")
                    if alunos_crit > 0:
                        detalhes_t_txt.append(f"🚨 **{alunos_crit} estudante(s)** em nível crítico (≤ 40%)")
                    st.caption(" | ".join(detalhes_t_txt))
            elif escola_sel_form in ESCOLAS_URE_MIRACATU:
                st.caption("ℹ️ Nenhuma planilha detalhada por turma localizada no Drive para esta escola/componente.")

        # Identificação automática dos dias e horários de ATPC (priorizando o componente filtrado, se houver)
        area_busca_atpc = comp_filtro_sel if comp_filtro_sel != "Todos os Componentes" else comp_atual
        atpcs_da_escola = obter_atpcs_escola(df_atpc_global, escola_sel_form, area_busca_atpc)
        sugestoes_atpc = []
        if not atpcs_da_escola.empty:
            resumo_atpc = " | ".join([f"**{r['Dia_Semana_Str']}** ({r['Horario']} — {r['Area_Componente']})" for _, r in atpcs_da_escola.iterrows()])
            st.info(f"🕒 **ATPC identificada no Drive para esta Escola:** {resumo_atpc}")
            sugestoes_atpc = sugerir_datas_atpc_no_mes(ano_plano, mes_plano, atpcs_da_escola)
        elif escola_sel_form in ESCOLAS_URE_MIRACATU:
            st.caption("ℹ️ Nenhum horário de ATPC localizado para esta escola nas planilhas do Google Drive.")

        # Sugestão automática imediata de data e horário da ATPC identificada no Drive
        data_sugerida_dt = None
        hora_ini_default = datetime.strptime("08:00", "%H:%M").time()
        hora_fim_default = datetime.strptime("12:00", "%H:%M").time()
        incluir_atpc_auto = False

        if sugestoes_atpc:
            opcoes_sug = [
                f"✨ Sugestão ATPC (Drive): {s['data_str']} ({s['dia_semana']}) — {s['horario']} [{s['area']}]"
                for s in sugestoes_atpc
            ] + ["Escolher outra data manualmente no calendário abaixo..."]
            escolha_sug = st.selectbox("💡 Data & Horário de ATPC Sugeridos Automaticamente:", opcoes_sug, index=0, key="sug_atpc_sel")
            if escolha_sug != "Escolher outra data manualmente no calendário abaixo...":
                idx_s = opcoes_sug.index(escolha_sug)
                data_sugerida_dt = sugestoes_atpc[idx_s]["data"]
                incluir_atpc_auto = True
                m_horas = re.findall(r"(\d{1,2}:\d{2})", str(sugestoes_atpc[idx_s]["horario"]))
                if len(m_horas) >= 2:
                    try:
                        hora_ini_default = datetime.strptime(m_horas[0], "%H:%M").time()
                        hora_fim_default = datetime.strptime(m_horas[1], "%H:%M").time()
                    except Exception:
                        pass

        # Calcula data padrão dentro do mês/ano selecionado
        _, max_dia_mes = calendar.monthrange(ano_plano, mes_plano)
        dia_default = min(datetime.now().day, max_dia_mes)
        data_default = data_sugerida_dt if data_sugerida_dt else date(ano_plano, mes_plano, dia_default)

        with st.form("form_add_atividade_split", clear_on_submit=False):
            data_visita = st.date_input(
                "2. Data (clique para abrir o calendário):",
                value=data_default,
                min_value=date(ano_plano, mes_plano, 1),
                max_value=date(ano_plano, mes_plano, max_dia_mes),
                format="DD/MM/YYYY"
            )

            c_h1, c_h2 = st.columns(2)
            with c_h1:
                hora_inicio = st.time_input("3. Horário Início (clicável):", value=hora_ini_default, step=900)
            with c_h2:
                hora_fim = st.time_input("4. Horário Término (clicável):", value=hora_fim_default, step=900)

            opcoes_atividades = list(dict.fromkeys(TAREFAS_POR_PASTA.get(pasta_atual, []) + COMANDOS_CURTOS_ATIVIDADES))
            default_atividades = ["Participação em ATPC", "Apoio Presencial"] if incluir_atpc_auto else [opcoes_atividades[0]]
            atividades_selecionadas = st.multiselect(
                "5. Atividades (clique para selecionar uma ou várias):",
                options=opcoes_atividades,
                default=default_atividades,
                placeholder="Selecione as atividades que irá realizar..."
            )

            info_adicional = st.text_input(
                "6. Informação Adicional (opcional — vai apenas para o Plano de Trabalho):",
                value="",
                placeholder="Digite alguma informação extra se precisar (ex.: pauta, turma, público)..."
            )

            add_btn = st.form_submit_button("➕ Adicionar ao Planner e ao Plano de Trabalho", use_container_width=True)

            if add_btn:
                if not atividades_selecionadas and not info_adicional.strip():
                    st.warning("Selecione pelo menos uma atividade ou preencha uma informação adicional.")
                else:
                    dia_sem_nome = DIAS_SEMANA_LABEL[data_visita.weekday()]
                    horario_visita = f"{hora_inicio.strftime('%H:%M')} às {hora_fim.strftime('%H:%M')}"
                    acao_combinada = " • ".join(atividades_selecionadas) if atividades_selecionadas else "Atividade Específica"

                    partes_foco = []
                    if comp_filtro_sel != "Todos os Componentes":
                        partes_foco.append(f"Componente: {comp_filtro_sel}")
                    if turma_sel_form != "Todas as Turmas":
                        partes_foco.append(f"Turma: {turma_sel_form}")
                    if info_adicional.strip():
                        partes_foco.append(info_adicional.strip())

                    detalhe_plano = " | ".join(partes_foco) if partes_foco else "Conforme diretrizes da pasta"
                    st.session_state["cronograma_semana"].append({
                        "data_iso": data_visita.isoformat(),
                        "dia": f"{data_visita.strftime('%d/%m/%Y')} ({dia_sem_nome}) — {horario_visita}",
                        "horario": horario_visita,
                        "local": escola_sel_form,
                        "acao": acao_combinada,
                        "publico": detalhe_plano,
                        "componente": comp_filtro_sel,
                        "turma": turma_sel_form,
                        "inclui_atpc": ("Participação em ATPC" in atividades_selecionadas)
                    })
                    st.rerun()

        # Lista compacta das visitas lançadas com botão individual de remoção
        if st.session_state["cronograma_semana"]:
            st.markdown("#### 📌 Visitas / Ações Agendadas no Mês")
            for idx_it, it in enumerate(st.session_state["cronograma_semana"]):
                c_it1, c_it2 = st.columns([5, 1])
                with c_it1:
                    st.markdown(f"**{it['dia']}** — `{it['local']}`<br><small>{it['acao']} | {it['publico']}</small>", unsafe_allow_html=True)
                with c_it2:
                    if st.button("🗑️", key=f"del_item_{idx_it}", help="Remover agendamento"):
                        st.session_state["cronograma_semana"].pop(idx_it)
                        st.rerun()
            if st.button("🧹 Limpar Todos os Agendamentos", use_container_width=True):
                st.session_state["cronograma_semana"] = []
                st.rerun()

        # Tabela diagnóstica completa pós-filtro recolhível logo abaixo ou consultável
        titulo_exp_prio = f"{opcoes_criterio_dict[criterio_prio_sel]} | {comp_filtro_sel}" if comp_filtro_sel != "Todos os Componentes" else opcoes_criterio_dict[criterio_prio_sel]
        with st.expander(f"📊 Ver Ranking Completo Pós-Filtro ({titulo_exp_prio})", expanded=False):
            cols_show = [c for c in df_ranking_prio.columns if c != "Indice_Criticidade_Pct"]
            styler_prio = df_ranking_prio[cols_show].style
            if "Indicador_Medio_Pct" in cols_show:
                styler_prio = styler_prio.map(estilo_celula_farol, subset=["Indicador_Medio_Pct"]).format({"Indicador_Medio_Pct": "{:.1f}%"}, na_rep="-")
            st.dataframe(styler_prio, use_container_width=True, hide_index=True)

    # --- LADO ESQUERDO: PLANNER MENSAL COMPLETO ATUALIZADO EM TEMPO REAL ---
    with col_planner:
        st.markdown("### 🗓️ Planner Mensal Integrado (Tempo Real)")
        eventos_gcal = carregar_eventos_gcal(URL_GOOGLE_AGENDA_CEC)
        eventos_mes = coletar_eventos_mes_planner(
            ano_plano,
            mes_plano,
            df_bloqueios,
            df_agenda_seduc,
            eventos_gcal,
            st.session_state["cronograma_semana"],
            pasta_atual
        )
        html_cal = renderizar_html_planner_mensal(ano_plano, mes_plano, eventos_mes)
        st.markdown(html_cal, unsafe_allow_html=True)

    st.markdown("---")
    obs_texto = st.text_area("Pautas Formativas, Diagnóstico de Indicadores e Encaminhamentos:", height=100)

    df_prio_word = pd.DataFrame()
    if not df_ind_usuario.empty:
        df_prio_word = df_ind_usuario[df_ind_usuario["Proficiencia_Pct"] <= 60.0].copy()
        if comp_filtro_sel != "Todos os Componentes":
            df_sub_c = df_prio_word[df_prio_word["Componente"].apply(lambda x: normalizar_texto(comp_filtro_sel) in normalizar_texto(x))]
            if not df_sub_c.empty:
                df_prio_word = df_sub_c
        if turma_sel_form != "Todas as Turmas":
            df_sub_t = df_prio_word[df_prio_word["Turma"] == turma_sel_form]
            if not df_sub_t.empty:
                df_prio_word = df_sub_t

    mes_ref_str = f"{mes_plano:02d}/{ano_plano}"
    escola_principal_doc = st.session_state["cronograma_semana"][0]["local"] if st.session_state["cronograma_semana"] else escola_sel_form

    docx_buf = gerar_docx_plano(
        st.session_state["usuario_nome"],
        st.session_state["usuario_email"],
        pasta_atual,
        comp_atual,
        escola_principal_doc,
        mes_ref_str,
        st.session_state["cronograma_semana"],
        obs_texto,
        df_prio_word
    )
    nome_arq_docx = f"Plano_Trabalho_URE_{st.session_state['usuario_nome'].replace(' ', '_')}_{ano_plano}{mes_plano:02d}.docx"

    with st.expander("👁️ Pré-Visualizar Plano de Trabalho Completo (Antes de Baixar ou Enviar)", expanded=True):
        html_preview = renderizar_preview_plano_html(
            st.session_state["usuario_nome"],
            st.session_state["usuario_email"],
            pasta_atual,
            comp_atual,
            escola_principal_doc,
            mes_ref_str,
            st.session_state["cronograma_semana"],
            obs_texto,
            df_prio_word
        )
        st.markdown(html_preview, unsafe_allow_html=True)

    col_dl, col_em, col_drv_link = st.columns(3)
    with col_dl:
        st.download_button(
            label="⬇️ Baixar Plano de Trabalho (.docx com Cabeçalho URE)",
            data=docx_buf,
            file_name=nome_arq_docx,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True
        )
    with col_em:
        if st.button("📧 Enviar Plano por E-mail ao CEC / Dirigente", use_container_width=True):
            ok, msg_envio = enviar_email_gps(
                [EMAIL_CEC, EMAIL_DIRIGENTE],
                f"[GPS URE Miracatu] Plano de Trabalho — {st.session_state['usuario_nome']} ({pasta_atual})",
                f"Segue em anexo o Plano de Trabalho de {st.session_state['usuario_nome']} ({pasta_atual} - {comp_atual}) referente a {mes_ref_str}.",
                docx_buf,
                nome_arq_docx
            )
            if ok:
                st.success(msg_envio)
            else:
                st.warning(msg_envio)
    with col_drv_link:
        st.link_button("📂 Abrir Pasta do Drive para Depositar Plano / Termos", URL_PASTA_DRIVE_GPS, use_container_width=True)

    if not eh_cec_ou_at and (not df_planos_drive.empty or not df_termos_drive.empty):
        st.markdown("---")
        st.markdown("#### 🔔 Meu Acompanhamento Mensal (Plano de Trabalho x Termos de Visita no Drive)")
        nome_u_norm = normalizar_texto(st.session_state["usuario_nome"])
        meus_planos = df_planos_drive[df_planos_drive["PEC"].apply(lambda x: nome_u_norm in normalizar_texto(x) or normalizar_texto(x) in nome_u_norm)] if not df_planos_drive.empty else pd.DataFrame()
        meus_termos = df_termos_drive[df_termos_drive["PEC"].apply(lambda x: nome_u_norm in normalizar_texto(x) or normalizar_texto(x) in nome_u_norm)] if not df_termos_drive.empty else pd.DataFrame()

        if not meus_planos.empty:
            st.dataframe(meus_planos, use_container_width=True)
            escolas_plan = set(meus_planos["Escola"].tolist())
            escolas_vis = set(meus_termos["Escola"].tolist()) if not meus_termos.empty else set()
            pendentes = [e for e in escolas_plan - escolas_vis if "Geral" not in e]
            if pendentes:
                st.warning(f"⚠️ **Atenção:** Você planejou visita e ainda não depositou o Termo de Visita (PDF) no Drive para: **{', '.join(pendentes)}**. Caso não ocorra até o fim do mês, registre a justificativa.")
            else:
                st.success("✅ Todas as escolas previstas no seu Plano de Trabalho possuem Termo de Visita registrado no Drive.")

def gps_filtrar_tipo_escola(df_indicadores, chave_filtro):
    """Aplica filtro cadastral às escolas dos indicadores, sem alterar os dados originais.

    A classificação vem exclusivamente do cadastro de unidades (tipo == EE).
    Registros sem correspondência segura permanecem em Todas, nunca em Regulares.
    """
    opcao = st.radio(
        "Tipo de escola:", ["Todas", "Regulares"], horizontal=True,
        key=chave_filtro,
    )
    if opcao == "Todas" or df_indicadores is None or df_indicadores.empty:
        return df_indicadores
    if "Escola" not in df_indicadores.columns:
        st.warning("Os indicadores não possuem a coluna Escola para aplicar o filtro.")
        return df_indicadores.iloc[0:0].copy()

    import pathlib
    caminho = pathlib.Path(__file__).resolve().parent / "GPS_cadastro_40_unidades.csv"
    if not caminho.exists():
        st.warning("Cadastro de unidades não encontrado: não é possível identificar as escolas regulares.")
        return df_indicadores.iloc[0:0].copy()
    try:
        cadastro_tipo = pd.read_csv(caminho, dtype=str, encoding="utf-8-sig").fillna("")
        if not {"escola", "tipo"}.issubset(cadastro_tipo.columns):
            raise ValueError("colunas escola e tipo ausentes")
        nomes_regulares = {
            normalizar_texto(nome) for nome in
            cadastro_tipo.loc[cadastro_tipo["tipo"].map(normalizar_texto) == "EE", "escola"]
        }
        # Aceita apenas equivalências exatas, com prefixos institucionais opcionais.
        # Não utiliza correspondência parcial, que poderia incluir CEL, CEEJA ou EEI.
        def eh_regular(nome):
            chave = normalizar_texto(nome)
            if chave in nomes_regulares:
                return True
            for prefixo in ("EE ", "E.E. ", "ESCOLA ESTADUAL "):
                if chave.startswith(prefixo) and chave[len(prefixo):] in nomes_regulares:
                    return True
            return False
        return df_indicadores.loc[df_indicadores["Escola"].map(eh_regular)].copy()
    except Exception as exc:
        st.warning(f"Não foi possível aplicar o filtro de escolas regulares: {exc}")
        return df_indicadores.iloc[0:0].copy()


def exibir_banner_perfil_indicadores():
    if eh_cec_ou_at:
        st.caption(f"📂 {qtd_arqs_drive} arquivo(s) sincronizado(s) do Google Drive — Visão Global da URE Miracatu." + (" Frequência escolar também disponível na base local." if not freq_local_gps.empty else ""))
    elif eh_pec_qualidade:
        if escolas_usuario:
            st.info(f"🏫 **Carteira Qualidade da Aula (Google Sheets):** {', '.join(escolas_usuario)} — Exibindo exclusivamente suas escolas de acompanhamento com **todas as plataformas digitais** disponíveis.")
        else:
            st.warning("⚠️ Nenhuma escola de acompanhamento foi localizada para o seu e-mail na aba `Usuarios` do Google Sheets. Verifique o cadastro da sua carteira de escolas.")
    else:
        regras_info = obter_regras_atuacao_pec(pasta_atual, comp_atual, df_pastas_raw=df_pastas_raw)
        if regras_info:
            comps_txt = ", ".join(regras_info["componentes"]) if regras_info.get("componentes") else "Todos"
            plats_txt = ", ".join(regras_info["plataformas"]) if regras_info.get("plataformas") else "Nenhuma específica"
            st.info(f"🎯 **Filtro específico da sua pasta ({pasta_atual} — {comp_atual}):** Componentes `{comps_txt}` | Plataformas `{plats_txt}`.")

def gps_ordem_frequencia(dados, coluna_nome):
    escolha = st.selectbox("Ordenar resultados:",
        ["Menor frequência primeiro", "Maior frequência primeiro", "Alfabética A–Z", "Alfabética Z–A"],
        key=f"gps_ordem_{coluna_nome}")
    dados = dados.copy()
    dados["Proficiencia_Pct"] = pd.to_numeric(dados["Proficiencia_Pct"], errors="coerce")
    if escolha.startswith("Menor"):
        return dados.sort_values(["Proficiencia_Pct", coluna_nome], ascending=[True, True], na_position="last")
    if escolha.startswith("Maior"):
        return dados.sort_values(["Proficiencia_Pct", coluna_nome], ascending=[False, True], na_position="last")
    return dados.sort_values(coluna_nome, ascending=escolha.endswith("A–Z"))


def gps_rankings_frequencia(dados, nome_coluna):
    if dados.empty or nome_coluna not in dados or "Proficiencia_Pct" not in dados:
        return
    quadro = dados[[nome_coluna, "Proficiencia_Pct"]].copy()
    quadro["Proficiencia_Pct"] = pd.to_numeric(quadro["Proficiencia_Pct"], errors="coerce")
    quadro = quadro.dropna(subset=[nome_coluna, "Proficiencia_Pct"])
    quadro = quadro.drop_duplicates()
    quadro = quadro[~quadro.duplicated(nome_coluna, keep=False)]
    if quadro.empty:
        return
    esquerda, direita = st.columns(2)
    for container, menor in [(esquerda, True), (direita, False)]:
        with container:
            st.markdown("**🚨 Top 3 — Menores frequências**" if menor else "**🏆 Top 3 — Maiores frequências**")
            top = quadro.sort_values(["Proficiencia_Pct", nome_coluna], ascending=[menor, True]).head(3)
            for i, (_, linha) in enumerate(top.iterrows(), 1):
                valor = float(linha["Proficiencia_Pct"])
                farol = "🔴" if valor < 85 else "🟡" if valor < 90 else "🟢"
                st.markdown(f"{i}º {farol} **{linha[nome_coluna]}** — **{valor:.1f}%**".replace(".", ",") if False else f"{i}º {farol} **{linha[nome_coluna]}** — **{valor:.1f}%**")

def gps_quadro_frequencia(dados, incluir_turma=False):
    if dados.empty:
        return
    campos = (["Turma"] if incluir_turma else ["Escola"]) + ["Periodo", "Proficiencia_Pct"]
    quadro = dados[[c for c in campos if c in dados.columns]].rename(columns={"Periodo":"Período", "Proficiencia_Pct":"Frequência (%)"})
    gps_tabela_frequencia(quadro)


def gps_linhas_turmas(por_escola):
    if por_escola.empty or "Turma" not in por_escola:
        return pd.DataFrame()
    nivel = por_escola.get("Nivel_Granularidade", pd.Series("", index=por_escola.index))
    turma_valida = por_escola["Turma"].fillna("").astype(str).map(normalizar_texto)
    return por_escola[nivel.isin(["TURMA", "ESTUDANTE"]) &
        ~turma_valida.isin(["", "CONSOLIDADO", "GERAL", "NAN", "CONSOLIDADO DA ESCOLA"])].copy()


def gps_tres_visoes(df, identificador, titulo, metrica="Indicador (%)", cadastro_fallback=False):
    """Três níveis de consulta, sem atribuir dados de escola a turmas inexistentes."""
    if identificador == "frequencia" and st.session_state.get("gps_ultima_secao_frequencia") != destino_gps:
        st.session_state[f"gps_visao_{identificador}"] = {"Geral URE": "Geral URE", "Escolas": "Escola", "Turmas": "Turmas"}.get(destino_gps, "Geral URE")
        st.session_state["gps_ultima_secao_frequencia"] = destino_gps
    visao = st.radio("Visualização:", ["Geral URE", "Escola", "Turmas"],
                     horizontal=True, key=f"gps_visao_{identificador}")
    base = df.copy() if df is not None else pd.DataFrame()
    if visao == "Geral URE":
        if identificador == "frequencia" and "Nivel_Granularidade" in base:
            nivel_escola = base[base["Nivel_Granularidade"].eq("ESCOLA")]
            base = nivel_escola
        st.markdown(f"#### Geral da URE — {titulo}")
        if base.empty:
            st.info("Ainda não há resultados disponíveis para esta seleção.")
            return
        if identificador == "frequencia":
            base = base.drop_duplicates(subset=["Escola", "Periodo", "Proficiencia_Pct"])
            conflitos = base.duplicated(["Escola", "Periodo"], keep=False)
            if conflitos.any():
                st.warning("Escolas com versões conflitantes foram excluídas deste resumo até validação.")
                base = base[~conflitos]
        valores = pd.to_numeric(base.get("Proficiencia_Pct", pd.Series(dtype=float)), errors="coerce")
        escolas_validas = base.get("Escola", pd.Series(dtype=str)).dropna().astype(str).nunique()
        st.metric("Escolas com dados", escolas_validas)
        if valores.notna().any():
            # Média de escolas, não média ponderada por estudantes.
            medias = base.assign(_valor=valores).groupby("Escola", dropna=True)["_valor"].mean()
            if not medias.empty:
                st.metric("Média das escolas com dados", f"{medias.mean():.1f}%")
                st.caption("Média simples das escolas com dados; não representa média ponderada por matrículas.")
        if "Escola" in base:
            quadro = base.assign(_valor=valores).groupby("Escola", as_index=False)["_valor"].mean()
            quadro.columns = ["Escola", "Proficiencia_Pct"]
            if identificador == "frequencia":
                gps_rankings_frequencia(quadro, "Escola")
                quadro = gps_ordem_frequencia(quadro, "Escola")
                gps_tabela_frequencia(quadro.rename(columns={"Proficiencia_Pct": "Frequência (%)"}))
            else:
                st.dataframe(quadro.rename(columns={"Proficiencia_Pct": metrica}).sort_values("Escola"), hide_index=True, use_container_width=True)
        return

    escolas = sorted(base["Escola"].dropna().astype(str).unique().tolist()) if not base.empty and "Escola" in base else []
    if cadastro_fallback and not escolas:
        try:
            cadastro = pd.read_csv(Path(__file__).resolve().parent / "GPS_cadastro_40_unidades.csv", dtype=str, encoding="utf-8-sig").fillna("")
            if st.session_state.get(f"gps_tipo_escola_{identificador}") == "Regulares":
                cadastro = cadastro[cadastro["tipo"].map(normalizar_texto) == "EE"]
            escolas = sorted(cadastro["escola"].loc[lambda x: x.str.strip() != ""].unique().tolist())
            if not eh_cec_ou_at and escolas_usuario:
                carteira = {normalizar_texto(e) for e in escolas_usuario}
                escolas = [e for e in escolas if normalizar_texto(e) in carteira]
        except (OSError, ValueError, KeyError, pd.errors.ParserError):
            pass
    escola = st.selectbox("Selecione a escola:", ["Selecione uma escola..."] + escolas,
                          key=f"gps_escola_visao_{identificador}")
    if escola == "Selecione uma escola...":
        return
    por_escola = base[base["Escola"].astype(str) == escola].copy() if not base.empty else pd.DataFrame()
    if visao == "Escola":
        st.markdown(f"#### {titulo} — {escola}")
        if por_escola.empty:
            st.info("Não há resultados disponíveis para esta escola.")
        elif identificador == "frequencia":
            st.markdown("**Frequência consolidada da escola**")
            consolidados = por_escola[por_escola.get("Nivel_Granularidade", pd.Series("", index=por_escola.index)).eq("ESCOLA")]
            if not consolidados.empty:
                gps_quadro_frequencia(consolidados)
            detalhados_escola = gps_linhas_turmas(por_escola)
            st.markdown("**Frequência de todas as turmas**")
            if detalhados_escola.empty:
                st.info("A base atual contém apenas a frequência consolidada da escola. Para mostrar todas as turmas, é necessário importar a frequência por turma; o consolidado não será replicado artificialmente.")
            else:
                gps_rankings_frequencia(detalhados_escola, "Turma")
                gps_quadro_frequencia(gps_ordem_frequencia(detalhados_escola, "Turma"), incluir_turma=True)
        else:
            colunas = [c for c in ["Escola", "Periodo", "Componente", "Proficiencia_Pct", "Participacao_Pct", "Nivel"] if c in por_escola]
            st.dataframe(por_escola[colunas], hide_index=True, use_container_width=True)
        return
    turmas = []
    if not por_escola.empty and "Turma" in por_escola:
        detalhados = gps_linhas_turmas(por_escola)
        turmas = sorted(detalhados["Turma"].dropna().astype(str).unique().tolist())
    turma = st.selectbox("Selecione a turma:", ["Todas as turmas"] + turmas,
                         key=f"gps_turma_visao_{identificador}_{escola}")
    if not turmas:
        st.info("Ainda não há resultados por turma para esta escola. Os dados gerais da escola não são atribuídos às turmas.")
        return
    detalhados = detalhados[detalhados["Turma"].astype(str) == turma] if turma != "Todas as turmas" else detalhados
    if identificador == "frequencia":
        gps_rankings_frequencia(detalhados, "Turma")
        gps_quadro_frequencia(gps_ordem_frequencia(detalhados, "Turma"), incluir_turma=True)
    else:
        colunas = [c for c in ["Escola", "Turma", "Periodo", "Componente", "Proficiencia_Pct", "Participacao_Pct", "Nivel"] if c in detalhados]
        st.dataframe(detalhados[colunas], hide_index=True, use_container_width=True)

# --- ABA 2: AVALIAÇÕES (COM SUBPASTAS DINÂMICAS E PROVA PAULISTA MAIS ATUAL) ---
if destino_gps in ("SARESP", "Prova Paulista", "SAEB", "Avaliação Diagnóstica", "ENEM e Simulados"):
    if destino_gps == "Prova Paulista":
        _pp_regional = gps_prova_paulista_local()
        if not _pp_regional.empty:
            st.markdown("### Prova Paulista — 3º bimestre de 2026 · URE Miracatu")
            _pp_visao = st.radio("Visualização da Prova Paulista", ["Geral URE", "Escola", "Turmas"], horizontal=True, key="gps_pp_visao_local")
            if _pp_visao == "Geral URE":
                gps_tabela_pp(_pp_regional[[c for c in ["escola", "total_alunos", "participacao_pct", "acertos_pct", "port_pct", "mat_pct"] if c in _pp_regional]])
            else:
                _pp_escolas = dict(zip(_pp_regional["codigo_seduc"], _pp_regional["escola"]))
                _pp_codigo = st.selectbox("Escola", list(_pp_escolas), format_func=lambda c: _pp_escolas[c], key="gps_pp_escola_local")
                if _pp_visao == "Escola":
                    gps_exibir_pp_escola(_pp_codigo)
                else:
                    _pp_turmas = gps_prova_paulista_local("turmas")
                    _pp_turmas = _pp_turmas[_pp_turmas["codigo_seduc"] == _pp_codigo] if not _pp_turmas.empty else pd.DataFrame()
                    if _pp_turmas.empty: st.info("Sem dados de turmas vinculados a esta escola.")
                    else: gps_tabela_pp(_pp_turmas.drop(columns=["escola"], errors="ignore"))
        else:
            st.info("Prova Paulista: publique os arquivos CSV no GitHub para visualizar os resultados.")

    st.subheader(f"📝 Avaliações — {pasta_atual} ({comp_atual})")
    exibir_banner_perfil_indicadores()

    df_av = df_ind_usuario[df_ind_usuario["Tipo_Indicador"] == "AVALIACAO"] if not df_ind_usuario.empty else pd.DataFrame()

    df_av = gps_filtrar_tipo_escola(df_av, "gps_tipo_escola_avaliacoes")

    # Descobre dinamicamente todas as subpastas/avaliações presentes no Drive (garantindo Prova Paulista primeiro)
    subs_av_drive = sorted([s for s in df_av["Subcategoria"].dropna().unique().tolist() if s != "Outras Avaliações"]) if not df_av.empty else []
    opcoes_avaliacoes = ["Prova Paulista"] + [s for s in subs_av_drive if s != "Prova Paulista"]
    for padrao_av in ["SARESP", "SAEB", "ENEM", "Avaliação Diagnóstica"]:
        if padrao_av not in opcoes_avaliacoes:
            opcoes_avaliacoes.append(padrao_av)
    if len(opcoes_avaliacoes) > 1:
        opcoes_avaliacoes.append("Todas as Avaliações")

    c_av1, c_av2 = st.columns(2)
    with c_av1:
        tipo_prova = st.selectbox(
            "Selecione a Avaliação / Subpasta:",
            opcoes_avaliacoes,
            key="sel_subpasta_avaliacao"
        )

    df_av_filt = df_av.copy()
    with c_av2:
        if tipo_prova == "Prova Paulista":
            _, rot_pp_pesquisa = obter_edicao_mais_atual_prova_paulista(df_av_filt)
            # Sem 4º Bimestre; padrão sempre na edição mais atual disponível
            bims_pp_disp = [f"Edição Mais Atual ({rot_pp_pesquisa})"]
            if not df_av_filt.empty:
                df_pp_only = df_av_filt[df_av_filt["Subcategoria"] == "Prova Paulista"]
                for b_n in [3, 2, 1]:
                    if any(re.search(rf"\b{b_n}\s*[º°O]?\s*BIM", normalizar_texto(p)) for p in df_pp_only["Periodo"].dropna().unique()):
                        bims_pp_disp.append(f"{b_n}º Bimestre")
            periodo_filtro = st.selectbox("Edição / Bimestre (Prova Paulista):", bims_pp_disp, key="sel_bim_pp_pesquisa")
        elif tipo_prova != "Todas as Avaliações":
            anos_disp = sorted(df_av_filt[df_av_filt["Subcategoria"] == tipo_prova]["Periodo"].dropna().unique().tolist()) if not df_av_filt.empty else []
            periodo_filtro = st.selectbox(f"Ano / Edição ({tipo_prova}):", ["Todos os Anos / Edições"] + anos_disp, key="sel_per_outra_av")
        else:
            periodo_filtro = "Todas as Edições"
            st.caption("Consolidando todas as avaliações disponíveis nas subpastas.")

    if not df_av_filt.empty:
        if tipo_prova == "Prova Paulista":
            if periodo_filtro.startswith("Edição Mais Atual"):
                df_av_filt, rot_pp_usada = filtrar_prova_paulista_mais_atual(df_av_filt)
                st.caption(f"✨ Analisando automaticamente a edição mais atual da Prova Paulista: **{rot_pp_usada}**.")
            else:
                df_av_filt = df_av_filt[
                    (df_av_filt["Subcategoria"] == "Prova Paulista") &
                    (df_av_filt["Periodo"].str.contains(periodo_filtro, case=False, na=False))
                ]
        elif tipo_prova != "Todas as Avaliações":
            df_av_filt = df_av_filt[df_av_filt["Subcategoria"] == tipo_prova]
            if not periodo_filtro.startswith("Todos"):
                df_av_filt = df_av_filt[df_av_filt["Periodo"].str.contains(periodo_filtro, case=False, na=False)]

    gps_tres_visoes(df_av_filt, "avaliacoes", f"{tipo_prova} — {periodo_filtro}", "Proficiência média (%)")

# --- ABA 3: PLATAFORMAS DIGITAIS (ESCOLA → TURMA) ---
if destino_gps in ("Tarefa SP", "Leia SP", "Redação Paulista", "Matific Anos Finais", "Khan Academy", "Speak", "Open English", "Elefante Letrado", "Matific Anos Iniciais", "Alura", "Robótica", "Programação"):
    st.subheader(f"💻 {destino_gps} — {pasta_atual} ({comp_atual})")
    exibir_banner_perfil_indicadores()

    df_pl = df_ind_usuario[df_ind_usuario["Tipo_Indicador"] == "PLATAFORMA"].copy() if not df_ind_usuario.empty else pd.DataFrame()
    df_pl = gps_filtrar_tipo_escola(df_pl, "gps_tipo_escola_plataformas")

    # O menu lateral já define a plataforma. Não repetir essa escolha no painel.
    # Mantém compatibilidade com nomes de subpastas usados nas planilhas.
    equivalencias_plataforma = {
        "Matific Anos Finais": ["Matific Anos Finais", "Matific"],
        "Matific Anos Iniciais": ["Matific Anos Iniciais", "Matific"],
    }
    nomes_plataforma = equivalencias_plataforma.get(destino_gps, [destino_gps])
    if not df_pl.empty:
        df_pl = df_pl[df_pl["Subcategoria"].fillna("").map(normalizar_texto).isin(
            {normalizar_texto(nome) for nome in nomes_plataforma}
        )].copy()

    gps_tres_visoes(df_pl, "plataformas", destino_gps, "Resultado médio (%)", cadastro_fallback=True)

# --- ABA 4: FREQUÊNCIA ESCOLAR (COM SUBPASTAS / PERÍODOS DINÂMICOS) ---
if destino_gps in ("Geral URE", "Escolas", "Turmas"):
    st.subheader(f"🏫 Frequência Escolar — {pasta_atual}")
    exibir_banner_perfil_indicadores()

    df_fr = df_ind_usuario[df_ind_usuario["Tipo_Indicador"] == "FREQUENCIA"] if not df_ind_usuario.empty else pd.DataFrame()
    df_fr = gps_filtrar_tipo_escola(df_fr, "gps_tipo_escola_frequencia")
    periodo_tipo = st.radio("Período de análise:", ["Semana", "Mês", "Acumulado do ano"], horizontal=True, key="gps_periodo_tipo")
    if periodo_tipo == "Mês":
        st.info("Frequência mensal indisponível: são necessárias bases com dados suficientes para consolidar o mês. Nenhuma média semanal será inventada.")
        df_fr = df_fr.iloc[0:0].copy()
    elif periodo_tipo == "Semana":
        df_fr = df_fr[df_fr["Periodo"].fillna("").str.contains("Semana|08 a 14/11/2026", case=False, regex=True)].copy()
    else:
        df_fr = df_fr[df_fr["Periodo"].fillna("").str.contains("Consolidado 2026|Acumulado", case=False, regex=True)].copy()
    subs_fr_drive = sorted(df_fr["Periodo"].dropna().unique().tolist()) if not df_fr.empty else []
    per_fr_sel = st.selectbox("Período de referência:", subs_fr_drive or ["Sem período validado"], index=len(subs_fr_drive)-1 if subs_fr_drive else 0, key="sel_subpasta_frequencia")

    df_fr_filt = df_fr.copy()
    if not df_fr_filt.empty:
        df_fr_filt = df_fr_filt[df_fr_filt["Periodo"] == per_fr_sel]

    gps_tres_visoes(df_fr_filt, "frequencia", f"Frequência Escolar ({per_fr_sel})", "Frequência média (%)")

# ==============================================================================
# ALERTAS CEC — TERMO DE VISITA: 7 DIAS (AMARELO), FIM DA QUINZENA (VERMELHO)
# ==============================================================================
# V9 — Calendário institucional e conciliação documental
# Configurações institucionais definidas antes da renderização do mapa.

# --- ABA EXCLUSIVA DO CEC / AT: CONFRONTO & FECHAMENTO MENSAL ---
idx_proxima_aba = 4
if eh_cec_ou_at:
    if destino_gps in ("Painel Exclusivo CEC", "Acompanhamentos", "Relatórios"):
        st.subheader("🛡️ Painel Exclusivo CEC — Controle de Prazos (2º Dia Útil), Confronto & Justificativas")
        st.caption("Visão global de todos os PECs, confrontando Planos de Trabalho enviados até o 2º dia útil x Termos de Visita depositados no Google Drive.")

        st.markdown("#### 🚦 Conciliação: Plano de Trabalho × Termo × Justificativa")
        st.caption("Ausência de termo não comprova ausência da visita. Justificativas explicam não realização e mudanças do plano. O cruzamento exige PEC, escola e data correspondentes.")
        st.info("Períodos institucionais configurados: 16–29/11/2026 e 30/11–11/12/2026. Em 30/11 não há expediente para nenhum PEC (feriado da sede em Miracatu).")
        st.markdown("**Justificativas estruturadas** — importe um CSV para conferir motivos e remanejamentos. O conteúdo deve ser conferido com o documento original.")
        arq_just = st.file_uploader("Justificativas mensais (CSV)", type=["csv"], key="gps_just_v9")
        justificativas_cec = pd.DataFrame()
        if arq_just is not None:
            try:
                justificativas_cec = pd.read_csv(arq_just, dtype=str, keep_default_na=False, sep=None, engine="python")
                col_obrig = {"PEC", "Escola", "Data_Prevista", "Situacao", "Motivo"}
                if not col_obrig.issubset(justificativas_cec.columns):
                    st.error("CSV de justificativas: faltam " + ", ".join(sorted(col_obrig - set(justificativas_cec.columns))))
                    justificativas_cec = pd.DataFrame()
            except Exception as exc:
                st.error(f"Não foi possível ler justificativas: {exc}")
        from pathlib import Path
        arquivo_agenda_alertas = Path(__file__).resolve().parent / "GPS_agenda_pecs_novembro_2026_COMPLETA.csv"
        agenda_cec = pd.DataFrame()
        if arquivo_agenda_alertas.exists():
            try:
                agenda_cec = pd.read_csv(arquivo_agenda_alertas, dtype=str, keep_default_na=False)
            except Exception as exc:
                st.warning(f"Erro ao ler agenda consolidada: {exc}")
        if agenda_cec.empty and not df_planos_drive.empty and "Data_Visita" in df_planos_drive.columns:
            agenda_cec = df_planos_drive.rename(columns={"Data_Visita": "Data"})
        if agenda_cec.empty:
            st.warning("Não há agenda datada para o cruzamento. Os resumos de planos sem data de visita não comprovam a programação diária.")
        else:
            confronto_v9 = gps_conciliar_documentos(agenda_cec, df_termos_drive, justificativas_cec)
            if confronto_v9.empty:
                st.info("Nenhum registro com PEC, escola e data válidos para conciliar.")
            else:
                filtro_pec_v9 = st.selectbox("PEC — conformidade documental", ["Todos"] + sorted(confronto_v9["PEC"].dropna().unique().tolist()), key="filtro_pec_v9")
                exibicao_v9 = confronto_v9 if filtro_pec_v9 == "Todos" else confronto_v9[confronto_v9["PEC"] == filtro_pec_v9]
                a, b, c = st.columns(3)
                a.metric("Registros confrontados", len(exibicao_v9))
                b.metric("Pendências / divergências", int(exibicao_v9["Alerta"].str.contains("🔴|🟡", regex=True).sum()))
                c.metric("Regulares / justificados", int(exibicao_v9["Alerta"].str.contains("🟢", regex=False).sum()))
                st.dataframe(gps_formatar_datas_exibicao(exibicao_v9), hide_index=True, use_container_width=True)
                st.download_button("⬇️ Baixar conciliação V9 (CSV)", exibicao_v9.to_csv(index=False).encode("utf-8-sig"), "GPS_conciliacao_documental_v9.csv", "text/csv")
        st.caption("Limitação atual: a leitura automática de justificativas Word/PDF do Drive ainda não está validada; CSV estruturado é uma entrada de conferência, não substitui o documento assinado.")

        c_cec1, c_cec2 = st.columns(2)
        with c_cec1:
            st.markdown("#### 1. Planos de Trabalho Enviados (Auditoria do 2º Dia Útil)")
            if not df_planos_drive.empty:
                st.dataframe(gps_formatar_datas_exibicao(df_planos_drive), use_container_width=True)
            else:
                st.info("Nenhum Plano de Trabalho (.docx) localizado no Google Drive até o momento.")

        with c_cec2:
            st.markdown("#### 2. Termos de Visita Depositados no Drive (PDF)")
            if not df_termos_drive.empty:
                st.dataframe(gps_formatar_datas_exibicao(df_termos_drive), use_container_width=True)
            else:
                st.info("Nenhum Termo de Visita (.pdf) localizado no Google Drive até o momento.")

        st.markdown("#### 3. Fechamento mensal")
        st.caption("Utilize a conciliação V9 acima. Não se classifica visita como não cumprida somente pela ausência do termo. Planos sem datas de visita devem ser detalhados antes do confronto.")
    idx_proxima_aba = 5

# --- ABA AGENDA SEDUC, CEC & FERIADOS ---
if destino_gps == "Agenda e Calendário":
    st.subheader("Agenda Integrada — SEDUC/EEC, Google Agenda e Bloqueios")

    col_m, col_a = st.columns(2)
    with col_m:
        mes_sel = st.selectbox("Mês:", list(range(1, 13)), index=datetime.now().month - 1)
    with col_a:
        ano_sel = st.number_input("Ano:", min_value=2025, max_value=2030, value=datetime.now().year)

    feriados_sp = holidays.country_holidays("BR", subdiv="SP", years=[ano_sel])
    feriados_mes = [{"Data": d.strftime("%d/%m/%Y"), "Feriado / Ponto Facultativo": nome} for d, nome in sorted(feriados_sp.items()) if d.month == mes_sel]
    feriados_mes.extend({"Data": d.strftime("%d/%m/%Y"), "Feriado / Ponto Facultativo": nome} for d, nome in FERIADOS_EEC.items() if d.year == ano_sel and d.month == mes_sel)
    if feriados_mes:
        st.markdown("**Feriados Oficiais (SP) no Mês:**")
        st.dataframe(pd.DataFrame(feriados_mes), use_container_width=True)

    if not df_bloqueios.empty:
        st.markdown("**Bloqueios de Agenda / Convocações URE:**")
        st.dataframe(df_bloqueios, use_container_width=True)

    eventos_gcal = carregar_eventos_gcal(URL_GOOGLE_AGENDA_CEC)
    eventos_gcal_mes = [e for e in eventos_gcal if e["ano"] == ano_sel and e["mes"] == mes_sel]
    if eventos_gcal_mes:
        st.markdown("**Compromissos Google Agenda CEC:**")
        st.dataframe(pd.DataFrame(eventos_gcal_mes)[["data_str", "horario", "resumo", "local"]], use_container_width=True)

    st.markdown("**Agenda SEDUC / EEC:**")
    if df_agenda_seduc.empty:
        st.info("Nenhum registro carregado da planilha da Agenda SEDUC.")
    else:
        st.dataframe(gps_formatar_datas_exibicao(df_agenda_seduc), use_container_width=True)

# --- ABA DIRETRIZES DAS PASTAS ---
if destino_gps == "Diretrizes das Pastas":
    st.subheader("Base Legal e Foco Pedagógico por Pasta (Resolução SEDUC Nº 01/2026)")
    st.dataframe(df_pastas, use_container_width=True)
