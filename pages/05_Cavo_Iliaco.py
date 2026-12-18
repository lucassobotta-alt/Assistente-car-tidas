# pages/05_Cavo_Iliaco.py
"""
Página: Duplex Scan do Compartimento Cavo-Ilíaco
Síndromes compressivas (May-Turner, Quebra-nozes), trombose venosa
(aguda x pós-trombótica) e insuficiência venosa pélvica.

Lógica 100% por regras (sem API). As funções de cálculo ficam
separadas da interface para facilitar testes.
"""

import streamlit as st
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from io import BytesIO

# ---------------------------------------------------------------------
# Limiares (ajuste aqui se quiser adotar outros critérios)
# ---------------------------------------------------------------------
MT_PVR = 2.5            # razão de velocidades pico (compressão / pré) — Labropoulos
MT_RED_DIAM = 50.0      # % redução de diâmetro
NC_RAZAO_DIAM = 5.0     # VRE hilar / VRE aortomesentérica (Kim)
NC_RAZAO_VEL = 5.0      # PSV aortomesentérica / PSV hilar (alguns usam 4,7)
NC_ANGULO = 35.0        # ângulo aortomesentérico (graus) — literatura 35–41°
NC_DIST = 8.0           # distância aorta–AMS (mm), critério acessório
PEL_VOE = 6.0           # diâmetro da veia ovariana esquerda (mm)
PEL_PARAUT = 5.0        # diâmetro das veias parauterinas (mm)

SEGMENTOS = [
    ("vci", "veia cava inferior infrarrenal"),
    ("vic_d", "veia ilíaca comum direita"),
    ("vic_e", "veia ilíaca comum esquerda"),
    ("vie_d", "veia ilíaca externa direita"),
    ("vie_e", "veia ilíaca externa esquerda"),
    ("vfc_d", "veia femoral comum direita"),
    ("vfc_e", "veia femoral comum esquerda"),
]

STATUS = [
    "Pérvia, sem alterações",
    "Trombose aguda/subaguda",
    "Alterações pós-trombóticas",
    "Não caracterizada",
]

OCLUSAO = ["Oclusiva", "Parcialmente oclusiva"]


# ---------------------------------------------------------------------
# Cálculos
# ---------------------------------------------------------------------
def pct_reducao(d_estenose, d_ref):
    if not d_estenose or not d_ref or d_ref <= 0:
        return None
    return max(0.0, (1 - d_estenose / d_ref) * 100)


def razao(a, b):
    if not a or not b or b <= 0:
        return None
    return a / b


def fmt(x, casas=1):
    return f"{x:.{casas}f}".replace(".", ",")


def avaliar_may_turner(d):
    """Retorna (nivel, achados_texto). nivel: 'significativa' | 'sugestiva' | 'ausente' | None"""
    if not d["avaliar"]:
        return None, ""
    red = pct_reducao(d["diam_comp"], d["diam_pre"])
    pvr = razao(d["psv_comp"], d["psv_pre"])
    indiretos = [txt for chave, txt in [
        ("vfc_mono", "fluxo contínuo/monofásico, sem fasicidade respiratória, na veia femoral comum esquerda"),
        ("valsalva", "resposta atenuada à manobra de Valsalva à esquerda"),
        ("vii_reversa", "fluxo reverso na veia ilíaca interna esquerda (drenagem para a pelve e o lado contralateral)"),
        ("transpubicas", "colaterais transpúbicas"),
        ("lombares", "colaterais lombares ascendentes/pré-sacrais"),
        ("dilat_pre", "dilatação do segmento venoso pré-compressão"),
    ] if d.get(chave)]

    partes = []
    if d["diam_comp"] and d["diam_pre"]:
        partes.append(
            f"calibre de {fmt(d['diam_comp'])} mm no ponto de cruzamento com a artéria ilíaca comum direita "
            f"e de {fmt(d['diam_pre'])} mm no segmento pré-compressão"
            + (f" (redução estimada de {fmt(red, 0)}%)" if red is not None else "")
        )
    if d["psv_comp"] and d["psv_pre"]:
        partes.append(
            f"velocidade de pico de {fmt(d['psv_comp'])} cm/s no ponto de compressão e de {fmt(d['psv_pre'])} cm/s "
            f"no segmento pré-compressão (razão de {fmt(pvr, 2)})"
        )
    if d["aliasing"]:
        partes.append("aceleração focal do fluxo com aliasing ao mapeamento colorido")

    criterio_direto = (pvr is not None and pvr >= MT_PVR) or (red is not None and red >= MT_RED_DIAM)

    if criterio_direto:
        nivel = "significativa"
    elif len(indiretos) >= 2 or (d["aliasing"] and indiretos):
        nivel = "sugestiva"
    else:
        nivel = "ausente"

    if nivel == "ausente" and not partes:
        texto = ("A veia ilíaca comum esquerda apresenta calibre preservado no cruzamento com a artéria ilíaca "
                 "comum direita, sem aceleração focal do fluxo.")
    else:
        texto = "Na veia ilíaca comum esquerda observa-se " + "; ".join(partes) + "." if partes else \
                "Veia ilíaca comum esquerda sem medidas diretas adequadas no ponto de cruzamento arterial."
    if indiretos:
        texto += " Sinais indiretos: " + "; ".join(indiretos) + "."
    return nivel, texto


def avaliar_quebra_nozes(d):
    if not d["avaliar"]:
        return None, ""
    rd = razao(d["diam_hilar"], d["diam_am"])
    rv = razao(d["psv_am"], d["psv_hilar"])
    posicao = d["posicao"]
    retro = d["retroaortica"]
    local = ("entre a aorta e a coluna vertebral (trajeto retroaórtico)" if retro
             else "no segmento aortomesentérico")

    partes = []
    if d["diam_hilar"] and d["diam_am"]:
        partes.append(f"diâmetro de {fmt(d['diam_hilar'])} mm no segmento hilar e de {fmt(d['diam_am'])} mm "
                      f"{local} (razão de {fmt(rd)})")
    if d["psv_hilar"] and d["psv_am"]:
        partes.append(f"velocidade de pico de {fmt(d['psv_am'])} cm/s {local} e de {fmt(d['psv_hilar'])} cm/s "
                      f"no segmento hilar (razão de {fmt(rv)})")
    if not retro and d["angulo"]:
        partes.append(f"ângulo aortomesentérico de {fmt(d['angulo'], 0)}°")
    if not retro and d["dist"]:
        partes.append(f"distância aorta–artéria mesentérica superior de {fmt(d['dist'])} mm")

    indiretos = [txt for chave, txt in [
        ("gonadal_refluxo", "refluxo na veia gonadal esquerda"),
        ("colaterais", "colaterais venosas perirrenais/lombares/hemiázigos"),
    ] if d.get(chave)]

    n_diretos = sum([
        rd is not None and rd > NC_RAZAO_DIAM,
        rv is not None and rv > NC_RAZAO_VEL,
    ])
    acessorio = (not retro) and ((d["angulo"] and d["angulo"] < NC_ANGULO) or (d["dist"] and d["dist"] < NC_DIST))

    if n_diretos == 2:
        nivel = "significativa"
    elif n_diretos == 1 and (acessorio or indiretos):
        nivel = "sugestiva"
    elif n_diretos == 1:
        nivel = "limítrofe"
    else:
        nivel = "ausente"

    if partes:
        texto = f"Veia renal esquerda (avaliação em {posicao}): " + "; ".join(partes) + "."
    else:
        texto = "Veia renal esquerda pérvia, com calibre e fluxo preservados no segmento aortomesentérico."
    if indiretos:
        texto += " Sinais associados: " + "; ".join(indiretos) + "."
    return nivel, texto


def avaliar_pelve(d):
    if not d["avaliar"]:
        return None, "", []
    partes, achados = [], []
    if d["voe_diam"]:
        txt = f"veia ovariana esquerda com calibre de {fmt(d['voe_diam'])} mm"
        if d["voe_refluxo"]:
            txt += ", com fluxo retrógrado"
            achados.append("refluxo_voe")
        partes.append(txt)
    elif d["voe_refluxo"]:
        partes.append("veia ovariana esquerda com fluxo retrógrado")
        achados.append("refluxo_voe")
    if d["paraut_diam"]:
        partes.append(f"veias parauterinas tortuosas com calibre máximo de {fmt(d['paraut_diam'])} mm"
                      + (", com refluxo à manobra de Valsalva" if d["paraut_refluxo"] else ""))
    if d["cruzamento"]:
        partes.append("veias de comunicação cruzando a linha média")
    pontos = d["pontos"]
    if pontos:
        partes.append("pontos de fuga pélvicos com refluxo: " + ", ".join(pontos))

    dilatado = (d["voe_diam"] and d["voe_diam"] >= PEL_VOE) or (d["paraut_diam"] and d["paraut_diam"] >= PEL_PARAUT)
    refluxo = d["voe_refluxo"] or d["paraut_refluxo"]
    if dilatado and refluxo:
        achados.append("ivp")
    elif dilatado:
        achados.append("ectasia")
    if pontos:
        achados.append("pontos")

    texto = ("Avaliação pélvica: " + "; ".join(partes) + ".") if partes else \
        "Veias pélvicas de calibre habitual, sem refluxo caracterizado."
    return True, texto, achados


def texto_segmento(nome, s):
    st_ = s["status"]
    if st_ == STATUS[0]:
        return None
    if st_ == STATUS[3]:
        return f"A {nome} não foi adequadamente caracterizada" + (f" ({s['motivo']})" if s.get("motivo") else "") + "."
    if st_ == STATUS[1]:
        t = (f"A {nome} encontra-se distendida, com material ecogênico hipoecoico em seu interior, "
             f"{'sem fluxo ao estudo Doppler' if s['oclusao'] == OCLUSAO[0] else 'com fluxo residual periférico'}")
        if s.get("flutuante"):
            t += " e extremidade proximal flutuante"
        return t + ", compatível com trombose venosa aguda/subaguda " + \
            ("oclusiva." if s["oclusao"] == OCLUSAO[0] else "parcialmente oclusiva.")
    if st_ == STATUS[2]:
        t = f"A {nome} apresenta "
        t += ("calibre reduzido, espessamento parietal ecogênico e traves/sinéquias intraluminais"
              if s["oclusao"] != OCLUSAO[0] else
              "calibre reduzido, preenchida por material ecogênico, sem fluxo detectável")
        t += (", com recanalização parcial" if s["oclusao"] != OCLUSAO[0] else "")
        return t + ", compatível com alterações pós-trombóticas" + \
            (" (oclusão crônica)." if s["oclusao"] == OCLUSAO[0] else ".")
    return None


def montar_laudo(segs, mt, nc, pel, obs):
    relatorio, conclusao = [], []

    # Técnica
    tecnica = ("Exame realizado com transdutor convexo multifrequencial, em modo B, com mapeamento "
               "de fluxo em cores e análise espectral (Doppler pulsado), em decúbito dorsal"
               + (" e ortostatismo/semissentado" if nc["avaliar"] and nc["posicao"] != "decúbito dorsal" else "")
               + ", com manobras respiratórias e de Valsalva.")

    # Segmentos
    alterados = [(n, texto_segmento(n, segs[k]), segs[k]) for k, n in SEGMENTOS]
    textos_alt = [t for _, t, _ in alterados if t]
    normais = [n for n, t, s in alterados if t is None and s["fasicidade"] != "Contínuo/monofásico"]
    alteracao_fluxo = bool(mt.get("avaliar") and (mt.get("vfc_mono") or mt.get("valsalva")))
    sufixo = (", sem sinais de trombose, com paredes regulares e preenchimento completo ao mapeamento colorido"
              + ("" if alteracao_fluxo else ", com fluxo espontâneo e fásico com a respiração") + ".")
    if normais:
        if len(normais) == len(SEGMENTOS):
            relatorio.append("Veia cava inferior infrarrenal, veias ilíacas comuns e externas e veias femorais "
                             "comuns bilateralmente pérvias" + sufixo)
        else:
            relatorio.append(
                ("Demais segmentos avaliados" if textos_alt else "Segmentos avaliados")
                + " (" + ", ".join(normais) + ") pérvios" + sufixo)
    relatorio.extend(textos_alt)

    # Fluxo nas femorais comuns (assimetria)
    for k in ("vfc_d", "vfc_e"):
        if segs[k]["fasicidade"] == "Contínuo/monofásico" and segs[k]["status"] == STATUS[0]:
            nome = dict(SEGMENTOS)[k]
            relatorio.append(f"A {nome} encontra-se pérvia, porém com fluxo contínuo, sem fasicidade "
                             f"respiratória, sugerindo obstrução ao retorno venoso a montante.")

    # Trombose — conclusões
    agudos = [n for n, t, s in alterados if s["status"] == STATUS[1]]
    cronicos = [n for n, t, s in alterados if s["status"] == STATUS[2]]
    if agudos:
        oc = all(segs[k]["oclusao"] == OCLUSAO[0] for k, n in SEGMENTOS if n in agudos)
        conclusao.append("Trombose venosa aguda/subaguda " + ("oclusiva" if oc else "") +
                         (" " if oc else "") + "acometendo: " + ", ".join(agudos) + ".")
    if cronicos:
        conclusao.append("Alterações pós-trombóticas (obstrução venosa crônica) em: " + ", ".join(cronicos) + ".")

    # May-Turner
    nivel_mt, txt_mt = avaliar_may_turner(mt)
    vic_e = segs["vic_e"]
    if nivel_mt and vic_e["status"] in (STATUS[1], STATUS[2]) and vic_e["oclusao"] == OCLUSAO[0]:
        conclusao.append("Avaliação da compressão extrínseca da veia ilíaca comum esquerda prejudicada pela "
                         "oclusão do segmento. Recomenda-se reavaliação após recanalização ou estudo "
                         "complementar (angio-TC/angio-RM venosa ou IVUS).")
        nivel_mt = None
    elif nivel_mt:
        relatorio.append(txt_mt)
        vic_e_cronica = segs["vic_e"]["status"] == STATUS[2]
        if nivel_mt == "significativa":
            c = ("Compressão extrínseca hemodinamicamente significativa da veia ilíaca comum esquerda pela "
                 "artéria ilíaca comum direita, achado compatível com o fenômeno de May-Turner (Cockett). "
                 "O diagnóstico de síndrome depende de correlação clínica.")
            if vic_e_cronica:
                c += (" Coexistem alterações pós-trombóticas no segmento: o gradiente pode refletir estenose "
                      "pós-trombótica, compressão extrínseca ou ambas, distinção limitada ao método "
                      "(IVUS é o padrão de referência).")
            if any(n in agudos for n in ("veia ilíaca comum esquerda", "veia ilíaca externa esquerda",
                                         "veia femoral comum esquerda")):
                c += " Compressão associada a trombose iliofemoral esquerda, padrão sugestivo de síndrome de May-Turner."
            conclusao.append(c)
        elif nivel_mt == "sugestiva":
            conclusao.append("Sinais indiretos de obstrução ao retorno venoso ilíaco esquerdo, sem critério direto "
                             "de compressão significativa ao método. Considerar complementação com angio-TC/angio-RM "
                             "venosa ou ultrassonografia intravascular (IVUS), conforme contexto clínico.")
        else:
            conclusao.append("Ausência de sinais de compressão hemodinamicamente significativa da veia ilíaca "
                             "comum esquerda ao método.")

    # Quebra-nozes
    nivel_nc, txt_nc = avaliar_quebra_nozes(nc)
    if nivel_nc:
        relatorio.append(txt_nc)
        tipo = "posterior (veia renal esquerda retroaórtica)" if nc["retroaortica"] else "anterior"
        if nivel_nc == "significativa":
            conclusao.append(f"Achados compatíveis com compressão da veia renal esquerda (fenômeno de quebra-nozes "
                             f"{tipo}), com critérios ecográficos de repercussão hemodinâmica. O diagnóstico de "
                             f"síndrome depende de correlação clínica.")
        elif nivel_nc == "sugestiva":
            conclusao.append(f"Sinais sugestivos de compressão da veia renal esquerda (quebra-nozes {tipo}), "
                             f"preenchendo parcialmente os critérios ecográficos. Correlacionar clinicamente e, "
                             f"se indicado, complementar com angio-TC/angio-RM.")
        elif nivel_nc == "limítrofe":
            conclusao.append("Achado isolado limítrofe na veia renal esquerda, sem conjunto de critérios para "
                             "compressão significativa.")
        else:
            conclusao.append("Ausência de sinais de compressão significativa da veia renal esquerda.")

    # Pelve
    pel_ok, txt_pel, achados = avaliar_pelve(pel)
    if pel_ok:
        relatorio.append(txt_pel)
        sem_obstrucao = (nivel_mt in (None, "ausente")) and (nivel_nc in (None, "ausente", "limítrofe"))
        if "ivp" in achados:
            c = "Varizes pélvicas com refluxo, compatíveis com insuficiência venosa pélvica"
            if sem_obstrucao and (nivel_mt or nivel_nc):
                c += ", sem sinais de componente obstrutivo associado ao método (padrão de refluxo primário)"
            conclusao.append(c + ".")
        elif "ectasia" in achados:
            conclusao.append("Ectasia de veias pélvicas sem refluxo caracterizado (achado de baixa especificidade).")
        if "pontos" in achados:
            conclusao.append("Pontos de fuga pélvicos com refluxo (" + ", ".join(pel["pontos"]) +
                             "), podendo contribuir para varizes de origem pélvica nos membros inferiores.")

    if obs.strip():
        relatorio.append(obs.strip())

    if not conclusao:
        conclusao.append("Estudo do compartimento cavo-ilíaco dentro dos limites da normalidade.")

    return tecnica, relatorio, conclusao


def laudo_texto(tecnica, relatorio, conclusao):
    linhas = ["ULTRASSONOGRAFIA COM DOPPLER DO COMPARTIMENTO CAVO-ILÍACO", "",
              "TÉCNICA:", tecnica, "", "RELATÓRIO:"]
    linhas += relatorio
    linhas += ["", "CONCLUSÃO:"]
    linhas += [f"- {c}" for c in conclusao]
    return "\n".join(linhas)


# ---------------------------------------------------------------------
# Interface (padrão das demais páginas do app)
# ---------------------------------------------------------------------
UFS = ["AC", "AL", "AP", "AM", "BA", "CE", "DF", "ES", "GO", "MA", "MT", "MS", "MG", "PA", "PB",
       "PR", "PE", "PI", "RJ", "RN", "RS", "RO", "RR", "SC", "SP", "SE", "TO"]

st.title("🩸 Assistente de Laudos: Duplex Scan do Compartimento Cavo-Ilíaco")

# --- SIDEBAR ---
with st.sidebar:
    st.markdown("## ⚙️ Painel de Controle")

    st.markdown("### 📚 Referências Científicas")
    st.markdown(
        "📄 Labropoulos N et al. Duplex criteria for iliac vein stenosis (J Vasc Surg, 2007)<br>"
        "📄 Kim SH et al. Nutcracker syndrome: Doppler US diagnosis (Radiology, 1996)<br>"
        "📄 Meissner MH et al. SVP classification of pelvic venous disorders (J Vasc Surg VL, 2021)",
        unsafe_allow_html=True
    )

    st.markdown("---")
    st.markdown("### 📝 Formatação Externa (.docx)")
    fonte_doc = st.selectbox("Família da Fonte:", ["Arial", "Calibri", "Times New Roman"], key="ci_fonte")
    tamanho_fonte = st.slider("Tamanho do Texto (pt):", 10, 14, 11, key="ci_tam")
    espacamento_linhas = st.slider("Espaçamento entre Linhas:", 1.0, 1.5, 1.15, step=0.05, key="ci_esp")
    quebrar_pagina_diag = st.toggle("Separar Impressão em Nova Página", value=False, key="ci_qpd")
    modo_saida = st.radio("Modo de saída:", ["Somente DOCX", "Somente Visualização", "Visualização + DOCX"],
                          index=2, key="ci_saida")

    st.markdown("---")
    st.markdown("### ✍️ Identidade & Assinatura")
    nome_clinica = st.text_input("Cabeçalho / Nome da Clínica:",
                                 placeholder="Ex: Instituto de Diagnóstico Vascular", key="ci_clinica")
    nome_medico = st.text_input("Nome do Médico:", "Lucas Santos Guimarães", key="ci_medico")
    _c1, _c2 = st.columns([2, 1])
    with _c1:
        crm_medico = st.text_input("CRM:", "4061", key="ci_crm")
    with _c2:
        crm_uf = st.selectbox("UF", UFS, index=25, key="ci_uf")
    rqe_medico = st.text_input("RQE:", "", key="ci_rqe")
    incluir_assinatura = st.toggle("Incluir assinatura / carimbo no laudo", value=False, key="ci_assin")
    incluir_cabecalho = st.toggle("Incluir cabeçalho institucional no laudo", value=False, key="ci_cabecalho")

    st.markdown("---")
    _CI_SIDEBAR_KEYS = {
        "ci_fonte", "ci_tam", "ci_esp", "ci_qpd", "ci_saida", "ci_clinica", "ci_medico", "ci_crm",
        "ci_uf", "ci_rqe", "ci_assin", "ci_cabecalho", "ci_rodape_tog", "ci_rodape_url",
    }
    if st.button("🔄 Resetar Todos os Parâmetros", use_container_width=True, type="secondary"):
        for _k in [k for k in st.session_state if k.startswith("ci_") and k not in _CI_SIDEBAR_KEYS]:
            del st.session_state[_k]
        st.toast("🔄 Todos os dados clínicos foram limpos!")
        st.rerun()

    st.markdown("---")
    st.markdown("### 🔗 Rodapé do Documento")
    incluir_rodape_link = st.toggle("Incluir nota de rodapé com link do sistema", value=False, key="ci_rodape_tog")
    rodape_url = ""
    if incluir_rodape_link:
        rodape_url = st.text_input("URL do sistema:", placeholder="Ex: https://seu-app.streamlit.app",
                                   key="ci_rodape_url")

# --- CABEÇALHO INSTITUCIONAL (opcional) ---
cab_nome = cab_solicitante = cab_convenio = cab_idade = cab_dn = cab_data_exame = ""
if incluir_cabecalho:
    st.markdown("### 🏥 Cabeçalho do Laudo")
    _cb1, _cb2 = st.columns(2)
    with _cb1:
        cab_nome = st.text_input("NOME:", key="ci_cab_nome")
        cab_solicitante = st.text_input("Solicitante: Dr.", key="ci_cab_sol")
        cab_convenio = st.text_input("Convênio:", key="ci_cab_conv")
    with _cb2:
        cab_idade = st.text_input("Idade (anos):", key="ci_cab_idade")
        cab_dn = st.text_input("DN:", key="ci_cab_dn")
        cab_data_exame = st.text_input("Data do exame:", key="ci_cab_data")
    st.markdown("---")

nome_paciente = st.text_input("Nome do Paciente:", "", key="ci_paciente")
st.markdown("---")

# =========================================================
# 1. SEGMENTOS VENOSOS
# =========================================================
st.markdown("### 1. Segmentos Venosos")
segs = {}
_cols = st.columns(2)
for _i, (k, nome) in enumerate(SEGMENTOS):
    with _cols[_i % 2].expander(nome.capitalize(), expanded=False):
        s = {"status": st.selectbox("Status", STATUS, key=f"ci_{k}_st")}
        s["oclusao"] = OCLUSAO[0]
        if s["status"] in (STATUS[1], STATUS[2]):
            s["oclusao"] = st.radio("Grau", OCLUSAO, key=f"ci_{k}_oc", horizontal=True)
        if s["status"] == STATUS[1]:
            s["flutuante"] = st.checkbox("Extremidade flutuante", key=f"ci_{k}_fl")
        if s["status"] == STATUS[3]:
            s["motivo"] = st.text_input("Motivo", "interposição gasosa", key=f"ci_{k}_mot")
        s["fasicidade"] = "Fásico"
        if k.startswith("vfc"):
            s["fasicidade"] = st.radio("Fluxo", ["Fásico", "Contínuo/monofásico"], key=f"ci_{k}_fas",
                                       horizontal=True)
        segs[k] = s
st.markdown("---")

# =========================================================
# 2. MAY-TURNER
# =========================================================
st.markdown("### 2. Compressão Ilíaca (May-Turner / Cockett)")
mt = {"avaliar": st.toggle("Avaliar compressão da veia ilíaca comum esquerda", value=True, key="ci_mt_on")}
if mt["avaliar"]:
    c1, c2 = st.columns(2)
    mt["diam_comp"] = c1.number_input("Diâmetro no cruzamento (mm)", 0.0, 30.0, 0.0, 0.1, key="ci_mt_diam_comp")
    mt["diam_pre"] = c2.number_input("Diâmetro pré-compressão (mm)", 0.0, 30.0, 0.0, 0.1, key="ci_mt_diam_pre")
    mt["psv_comp"] = c1.number_input("VPS no cruzamento (cm/s)", 0.0, 300.0, 0.0, 1.0, key="ci_mt_psv_comp")
    mt["psv_pre"] = c2.number_input("VPS pré-compressão (cm/s)", 0.0, 300.0, 0.0, 1.0, key="ci_mt_psv_pre")
    _red = pct_reducao(mt["diam_comp"], mt["diam_pre"])
    _pvr = razao(mt["psv_comp"], mt["psv_pre"])
    m1, m2 = st.columns(2)
    m1.metric("Redução de diâmetro", f"{fmt(_red, 0)}%" if _red is not None else "—",
              delta=None if _red is None else ("≥ 50%" if _red >= MT_RED_DIAM else "< 50%"), delta_color="off")
    m2.metric("Razão de velocidades", fmt(_pvr, 2) if _pvr is not None else "—",
              delta=None if _pvr is None else ("≥ 2,5" if _pvr >= MT_PVR else "< 2,5"), delta_color="off")
    mt["aliasing"] = st.checkbox("Aliasing focal ao mapeamento colorido", key="ci_mt_aliasing")
    st.caption("Sinais indiretos")
    for _ch, _rot in [("vfc_mono", "VFC E contínua/monofásica"), ("valsalva", "Valsalva atenuada à E"),
                      ("vii_reversa", "Fluxo reverso na VII E"), ("transpubicas", "Colaterais transpúbicas"),
                      ("lombares", "Colaterais lombares/pré-sacrais"), ("dilat_pre", "Dilatação pré-compressão")]:
        mt[_ch] = st.checkbox(_rot, key=f"ci_mt_{_ch}")
st.markdown("---")

# =========================================================
# 3. QUEBRA-NOZES
# =========================================================
st.markdown("### 3. Veia Renal Esquerda (Quebra-Nozes)")
nc = {"avaliar": st.toggle("Avaliar veia renal esquerda", value=False, key="ci_nc_on")}
if nc["avaliar"]:
    nc["retroaortica"] = st.checkbox("VRE retroaórtica (quebra-nozes posterior)", key="ci_nc_retro")
    nc["posicao"] = st.selectbox("Posição da medida", ["decúbito dorsal", "ortostatismo", "semissentado"],
                                 key="ci_nc_posicao")
    c1, c2 = st.columns(2)
    nc["diam_hilar"] = c1.number_input("Diâmetro hilar (mm)", 0.0, 30.0, 0.0, 0.1, key="ci_nc_diam_hilar")
    nc["diam_am"] = c2.number_input("Diâmetro no ponto de compressão (mm)", 0.0, 30.0, 0.0, 0.1, key="ci_nc_diam_am")
    nc["psv_hilar"] = c1.number_input("VPS hilar (cm/s)", 0.0, 400.0, 0.0, 1.0, key="ci_nc_psv_hilar")
    nc["psv_am"] = c2.number_input("VPS no ponto de compressão (cm/s)", 0.0, 400.0, 0.0, 1.0, key="ci_nc_psv_am")
    nc["angulo"] = nc["dist"] = 0.0
    if not nc["retroaortica"]:
        nc["angulo"] = c1.number_input("Ângulo aortomesentérico (°)", 0.0, 120.0, 0.0, 1.0, key="ci_nc_angulo")
        nc["dist"] = c2.number_input("Distância aorta–AMS (mm)", 0.0, 40.0, 0.0, 0.1, key="ci_nc_dist")
    _rd = razao(nc["diam_hilar"], nc["diam_am"])
    _rv = razao(nc["psv_am"], nc["psv_hilar"])
    m1, m2 = st.columns(2)
    m1.metric("Razão de diâmetros", fmt(_rd) if _rd else "—",
              delta=None if _rd is None else ("> 5" if _rd > NC_RAZAO_DIAM else "≤ 5"), delta_color="off")
    m2.metric("Razão de velocidades", fmt(_rv) if _rv else "—",
              delta=None if _rv is None else ("> 5" if _rv > NC_RAZAO_VEL else "≤ 5"), delta_color="off")
    nc["gonadal_refluxo"] = st.checkbox("Refluxo na veia gonadal E", key="ci_nc_gonadal")
    nc["colaterais"] = st.checkbox("Colaterais perirrenais/lombares", key="ci_nc_colat")
st.markdown("---")

# =========================================================
# 4. VEIAS PÉLVICAS
# =========================================================
st.markdown("### 4. Veias Pélvicas")
pel = {"avaliar": st.toggle("Avaliar veias pélvicas", value=False, key="ci_pel_on")}
if pel["avaliar"]:
    c1, c2 = st.columns(2)
    pel["voe_diam"] = c1.number_input("Veia ovariana E (mm)", 0.0, 20.0, 0.0, 0.1, key="ci_pel_voe_diam")
    pel["voe_refluxo"] = c1.checkbox("Refluxo na veia ovariana E", key="ci_pel_voe_ref")
    pel["paraut_diam"] = c2.number_input("Parauterinas — maior calibre (mm)", 0.0, 20.0, 0.0, 0.1,
                                         key="ci_pel_paraut_diam")
    pel["paraut_refluxo"] = c2.checkbox("Refluxo parauterino à Valsalva", key="ci_pel_paraut_ref")
    pel["cruzamento"] = st.checkbox("Veias cruzando a linha média", key="ci_pel_cruz")
    pel["pontos"] = st.multiselect("Pontos de fuga com refluxo", ["perineal", "inguinal", "obturatório", "glúteo"],
                                   key="ci_pel_pontos")
st.markdown("---")

obs = st.text_area("Observações adicionais (entram no relatório):", "", key="ci_obs")

with st.expander("📐 Critérios utilizados"):
    st.markdown(f"""
- **May-Turner**: razão de VPS ≥ {fmt(MT_PVR)} ou redução de diâmetro ≥ {fmt(MT_RED_DIAM, 0)}% → significativa;
  ≥ 2 sinais indiretos sem critério direto → sugestiva (indicar angio-TC/RM ou IVUS).
- **Quebra-nozes**: razão de diâmetros > {fmt(NC_RAZAO_DIAM, 0)} **e** razão de VPS > {fmt(NC_RAZAO_VEL, 0)} → significativa;
  um critério + acessório (ângulo < {fmt(NC_ANGULO, 0)}°, distância < {fmt(NC_DIST, 0)} mm, refluxo gonadal, colaterais) → sugestiva.
- **Pelve**: VOE ≥ {fmt(PEL_VOE, 0)} mm ou parauterinas ≥ {fmt(PEL_PARAUT, 0)} mm **com refluxo** → insuficiência venosa pélvica.
- **Trombose aguda × pós-trombótica**: veia distendida e hipoecoica × veia retraída, parede espessada, traves e recanalização.
- Colaterais desenvolvidas podem reduzir o gradiente e subestimar a compressão; o decúbito subestima o quebra-nozes.
""")

# =========================================================
# 5. GERAÇÃO DO LAUDO
# =========================================================
def construir_laudo_cavo_iliaco():
    tecnica, relatorio, conclusao = montar_laudo(segs, mt, nc, pel, obs)
    doc = Document()
    doc.styles['Normal'].font.name = fonte_doc
    doc.styles['Normal'].font.size = Pt(tamanho_fonte)

    def add_p(text, bold_pre=None, align=WD_ALIGN_PARAGRAPH.LEFT,
              space_before=0, space_after=4, bullet=False, italic=False):
        p = doc.add_paragraph(style='List Bullet' if bullet else 'Normal')
        p.alignment = align
        p.paragraph_format.line_spacing = espacamento_linhas
        p.paragraph_format.space_before = Pt(space_before)
        p.paragraph_format.space_after = Pt(space_after)
        if bold_pre:
            r_p = p.add_run(bold_pre)
            r_p.bold = True
        r = p.add_run(text)
        if italic:
            r.italic = True

    if incluir_cabecalho:
        _cab_esq = [f"NOME: {cab_nome}", f"Solicitante: Dr. {cab_solicitante}", f"Convênio: {cab_convenio}"]
        _cab_dir = [f"Idade: {cab_idade} anos", f"DN: {cab_dn}", f"Data do exame: {cab_data_exame}"]
        tbl = doc.add_table(rows=3, cols=2)
        try:
            tbl.style = 'Table Grid'
        except KeyError:
            pass
        for i, (esq, dir_) in enumerate(zip(_cab_esq, _cab_dir)):
            tbl.cell(i, 0).text = esq
            tbl.cell(i, 1).text = dir_
            for col in (0, 1):
                for run in tbl.cell(i, col).paragraphs[0].runs:
                    run.font.name = fonte_doc
                    run.font.size = Pt(tamanho_fonte)
        doc.add_paragraph().paragraph_format.space_after = Pt(8)

    if nome_clinica.strip():
        p_cl = doc.add_paragraph()
        p_cl.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_cl = p_cl.add_run(nome_clinica.upper())
        r_cl.bold = True
        r_cl.font.name = fonte_doc
        r_cl.font.size = Pt(tamanho_fonte + 2)
        doc.add_paragraph().paragraph_format.space_after = Pt(8)

    add_p("DO COMPARTIMENTO CAVO-ILÍACO", bold_pre="DUPLEX SCAN ", space_after=12)
    if nome_paciente.strip():
        add_p(f" {nome_paciente}", bold_pre="Paciente:")
    add_p("TÉCNICA", space_before=12, space_after=6)
    add_p(tecnica, space_after=12)

    add_p("RELATÓRIO", space_before=6, space_after=8)
    for linha in relatorio:
        add_p(linha)

    if quebrar_pagina_diag:
        doc.add_page_break()
    add_p("⸻", space_after=12)
    add_p("IMPRESSÃO DIAGNÓSTICA", space_after=6)
    for c in conclusao:
        add_p(c, bullet=True)

    if incluir_assinatura and (nome_medico or crm_medico):
        doc.add_paragraph().paragraph_format.space_before = Pt(25)
        p_assin = doc.add_paragraph()
        p_assin.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_assin.paragraph_format.line_spacing = espacamento_linhas
        if nome_medico:
            r = p_assin.add_run(f"{nome_medico}\n")
            r.bold = True
        if crm_medico:
            p_assin.add_run(f"CRM-{crm_uf} {crm_medico}\n")
        if rqe_medico.strip():
            p_assin.add_run(f"RQE {rqe_medico}")

    if incluir_rodape_link and rodape_url.strip():
        p_rod = doc.add_paragraph()
        p_rod.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_rod.paragraph_format.space_before = Pt(30)
        r_rod = p_rod.add_run(f"Laudo gerado com suporte do sistema: {rodape_url.strip()}")
        r_rod.italic = True
        r_rod.font.size = Pt(max(tamanho_fonte - 2, 8))

    return doc, laudo_texto(tecnica, relatorio, conclusao)


if st.button("🚀 Gerar Laudo Cavo-Ilíaco", use_container_width=True):
    doc, texto_viz = construir_laudo_cavo_iliaco()
    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    st.success("Laudo gerado com sucesso!")
    if modo_saida in ["Somente Visualização", "Visualização + DOCX"]:
        st.markdown("## 👁️ Visualização do Laudo")
        st.text_area("Laudo Gerado", value=texto_viz, height=600)
    if modo_saida in ["Somente DOCX", "Visualização + DOCX"]:
        st.download_button(
            "📥 Baixar Laudo Cavo-Ilíaco (.docx)",
            buf,
            "Laudo_Cavo_Iliaco.docx",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True
        )
