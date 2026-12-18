# venoso.py
import streamlit as st
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from io import BytesIO
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import lipedema as lip  # noqa: E402

# Limiares clínicos centralizados — ajuste aqui se a referência mudar
LIMIARES = {
    "telangiectasia_mm": 1.0,
    "variz_mm": 3.0,
    "perfurante_patologica_mm": 3.5,
    "refluxo_profundo_s": 1.0,    # VFC e Poplítea
    "refluxo_safena_s": 0.5,
    "refluxo_perfurante_s": 0.5,
    "refluxo_profundo_distal_s": 0.5,  # demais veias profundas
}

_AUSENCIA_TVP = "Ausência de trombose venosa profunda."


def _num(valor):
    """Converte texto de medida ('4,2' ou '4.2') em float; retorna None se vazio ou inválido."""
    try:
        return float(str(valor).strip().replace(",", "."))
    except (TypeError, ValueError):
        return None


def verificar_medidas_minimas(m_nome, dm):
    """Pendências de medidas mínimas segundo o Consenso SBACV-SP/CBR 2019 (seções 6.5.2, 6.5.5 e 8.1):
    JSF + 1 medida da VSM na coxa + 1 na perna; JSP + 2 medidas da VSP na perna; distância JSP–prega poplítea; e o calibre das varizes em relação a 3 mm (CEAP C2 / protocolo Hapvida)."""
    pend = []

    def _checa(rotulo, valor):
        v = str(valor).strip()
        if not v:
            pend.append(f"{rotulo} — não preenchido")
        elif _num(v) is None:
            pend.append(f"{rotulo} — valor não numérico ('{v}')")

    vm = dm.get("vsm_mapeamento", {})
    if "Pérvia" in vm.get("status_geral", ""):
        _checa("JSF (mm)", dm.get("jsf_mm", ""))
        if not any(str(dm.get(k, "")).strip() for k in ("vsm_prox_coxa", "vsm_med_coxa", "vsm_dist_coxa")):
            pend.append("VSM na coxa — nenhuma medida")
        if not any(str(dm.get(k, "")).strip() for k in ("vsm_prox_perna", "vsm_med_perna", "vsm_dist_perna")):
            pend.append("VSM na perna — nenhuma medida")

    vsp = dm.get("vsp_dados_input", {})
    if "Ausente" not in vsp.get("status_geral", ""):
        if vsp.get("jsp_status") != "Ausente":
            _checa("JSP (mm)", dm.get("jsp_mm", ""))
            if vsp.get("jsp_prega_pos") != "ao nível" and not str(vsp.get("jsp_prega_cm", "")).strip():
                pend.append("Distância JSP – prega poplítea — não preenchida")
        _n_perna = sum(1 for k in ("vsp_med_perna_diam", "vsp_inf_perna_diam") if str(dm.get(k, "")).strip())
        if _n_perna < 2:
            pend.append(f"VSP na perna — {_n_perna} de 2 medidas")

    vd = dm.get("varic_dados", {})
    if not vd.get("sem_varizes"):
        _checa("Calibre das varizes (mm)", vd.get("calibre_max_mm", ""))

    return [f"{m_nome}: {p}" for p in pend]

def _campos_face_regiao_lado(m_nome, key_prefix, face_options=None):
    face_options = face_options or ["medial", "lateral", "anterior", "posterior"]
    fc1, fc2, fc3 = st.columns(3)
    with fc1:
        face = st.selectbox("Face:", face_options, key=f"{key_prefix}_face_{m_nome}")
    with fc2:
        regiao = st.selectbox("Região:", ["coxa", "perna"], key=f"{key_prefix}_reg_{m_nome}")
    with fc3:
        lado = st.selectbox("Lado:", ["direita", "esquerda"], key=f"{key_prefix}_lado_{m_nome}")
    return face, regiao, lado


# --- NÍVEIS ANATÔMICOS E CONTRAÇÕES ("no/na", "do/da") ---
_NIVEIS_VSM = [
    "terço proximal da coxa", "terço médio da coxa", "terço distal da coxa", "região do joelho",
    "terço proximal da perna", "terço médio da perna", "terço distal da perna",
]


def _em(loc):
    return ("na " if loc.startswith(("região", "fossa", "face")) else "no ") + loc


def _de(loc):
    return ("da " if loc.startswith(("região", "fossa", "face")) else "do ") + loc


def _trecho(ini, fim):
    """'no terço distal da coxa' ou 'do terço distal da coxa ao terço proximal da perna'."""
    if not fim or ini == fim:
        return _em(ini)
    return f"{_de(ini)} {'à' if fim.startswith(('região', 'fossa', 'face')) else 'ao'} {fim}"


def _fmt_s(v):
    return str(v).strip().replace(".", ",")


# --- VARIZES EXTRASSAFÊNICAS ESPECIAIS (refluxo não safênico) ---
_VAREXT_CIATICA = "Veias satélites do nervo ciático"
_VAREXT_PERSISTENTE = "Veia ciática persistente"
_VAREXT_DODD = "Veia da fossa poplítea (Dodd)"
_VAREXT_ACESS_VSP = "Veia acessória superficial da VSP"
_VAREXT_GANGLIONAR = "Rede venosa ganglionar inguinal"
_VAREXT_ESPECIAIS = [_VAREXT_CIATICA, _VAREXT_PERSISTENTE, _VAREXT_DODD, _VAREXT_ACESS_VSP, _VAREXT_GANGLIONAR]

_CIATICA_CRANIAL = [
    "Termina na coxa / prega glútea, sem refluxo cranial",
    "Estende-se à região glútea / infrapiriforme (Valsalva positiva)",
    "Não avaliada até a região glútea",
]


def _texto_varext_especial(tipo, d):
    """Retorna (texto do relatório, conclusão) para os tipos de refluxo não safênico especiais."""
    cal = _fmt_s(d.get("calibre_mm", ""))
    ref = _fmt_s(d.get("refluxo_s", ""))
    cal_txt = f", com calibre de até {cal} mm" if cal else ""
    ref_txt = (" e" if cal else ", com") + (f" refluxo de {ref} s às manobras provocativas" if ref else " refluxo às manobras provocativas")
    desague = d.get("desague", "").strip()
    vsp_comp = " A veia safena parva apresenta-se competente." if d.get("vsp_competente") else ""

    if tipo == _VAREXT_CIATICA:
        txt = (f"Na face posterior da coxa, identificam-se veias satélites do nervo ciático, de trajeto tortuoso, "
               f"dispostas em plexo ao redor do nervo{cal_txt}{ref_txt}.")
        cran = d.get("cranial", "")
        if cran.startswith("Estende-se"):
            txt += (" O refluxo estende-se cranialmente até a região glútea (topografia infrapiriforme), com "
                    "acentuação à manobra de Valsalva, sugerindo alimentação pelo território da veia glútea inferior.")
        elif cran.startswith("Termina"):
            txt += " Não se demonstra extensão cranial do refluxo além da prega glútea."
        elif cran.startswith("Não avaliada"):
            txt += " A extensão cranial do refluxo não foi avaliada até a região glútea."
        con = d.get("conexoes", [])
        if con:
            txt += f" Em direção distal, comunicam-se com {', '.join(con[:-1]) + ' e ' + con[-1] if len(con) > 1 else con[0]}."
        else:
            txt += " Não se demonstra conexão distal com o sistema poplíteo ou com os eixos safenos."
        if desague:
            txt += f" Alimentam varizes {_de(desague) if desague.startswith('face') else 'em ' + desague}."
        txt += vsp_comp
        concl = "Refluxo em veias satélites do nervo ciático"
        if desague:
            concl += f", alimentando varizes {_de(desague) if desague.startswith('face') else 'em ' + desague}"
        if cran.startswith("Estende-se"):
            concl += ", com provável alimentação pélvica pelo território da veia glútea inferior"
        return txt, concl + "."

    if tipo == _VAREXT_PERSISTENTE:
        txt = (f"Identifica-se veia ciática persistente, de trajeto axial e retilíneo acompanhando o nervo ciático na "
               f"face posterior da coxa{cal_txt.replace('até ', '')}, em continuidade distal com a veia poplítea e "
               f"proximal com a veia glútea inferior")
        txt += f", apresentando refluxo de {ref} s." if ref else ", sem refluxo às manobras provocativas."
        cal_vf = _fmt_s(d.get("vf_calibre_mm", ""))
        if d.get("vf_hipoplasica"):
            txt += (f" A veia femoral apresenta-se hipoplásica{f' (calibre de {cal_vf} mm)' if cal_vf else ''}, "
                    f"cabendo à veia ciática persistente a drenagem venosa profunda principal do membro.")
        else:
            txt += " A veia femoral apresenta calibre e fluxo preservados."
        concl = "Veia ciática persistente"
        if ref:
            concl += " com refluxo"
        if d.get("vf_hipoplasica"):
            concl += ", associada a hipoplasia da veia femoral"
        concl += " (variante anatômica com implicação no planejamento terapêutico e no risco tromboembólico)."
        return txt, concl

    if tipo == _VAREXT_DODD:
        pos = d.get("posicao", "posterolateral")
        cm = _fmt_s(d.get("juncao_cm", ""))
        jpos = d.get("juncao_pos", "acima")
        if jpos == "ao nível" or not cm:
            jtxt = "situada ao nível da prega poplítea" if jpos == "ao nível" else ""
        else:
            jtxt = f"situada a {cm} cm {jpos} da prega poplítea"
        txt = (f"Identifica-se veia da fossa poplítea (veia de Dodd), de trajeto subcutâneo {pos} e paralelo à veia "
               f"safena parva{cal_txt.replace('até ', '')}, desembocando na veia poplítea por junção própria, "
               f"independente da junção safenopoplítea{', ' + jtxt if jtxt else ''}. Apresenta refluxo"
               f"{f' de {ref} s' if ref else ''} às manobras provocativas")
        txt += f", drenando para varizes {_de(desague) if desague.startswith('face') else 'em ' + desague}." if desague else "."
        txt += vsp_comp
        concl = "Refluxo na veia da fossa poplítea (veia de Dodd), com junção poplítea própria"
        if desague:
            concl += f", alimentando varizes {_de(desague) if desague.startswith('face') else 'em ' + desague}"
        if d.get("vsp_competente"):
            concl += "; veia safena parva competente"
        return txt, concl + "."

    if tipo == _VAREXT_ACESS_VSP:
        pos = d.get("posicao", "posterolateral")
        nivel = d.get("nivel_conexao", "terço proximal da perna")
        txt = (f"Identifica-se veia acessória superficial da veia safena parva, de trajeto extrafascial {pos} e "
               f"paralelo ao tronco safeno{cal_txt.replace('até ', '')}{ref_txt}, conectando-se à veia safena parva "
               f"{_em(nivel)}")
        txt += f" e drenando para varizes {_de(desague) if desague.startswith('face') else 'em ' + desague}." if desague else "."
        concl = "Refluxo em veia acessória superficial da veia safena parva"
        if desague:
            concl += f", alimentando varizes {_de(desague) if desague.startswith('face') else 'em ' + desague}"
        return txt, concl + "."

    if tipo == _VAREXT_GANGLIONAR:
        dest = d.get("destino", "veia safena magna")
        nivel = d.get("nivel", "terço proximal da coxa")
        txt = (f"Na região inguinal, identifica-se rede venosa ganglionar dilatada e tortuosa, em relação com "
               f"linfonodo inguinal superficial{cal_txt}")
        if d.get("perfurante_intranodal"):
            txt += ", conectada à veia femoral por perfurante intranodal"
        txt += f", com refluxo que se transmite à {dest} {_em(nivel)}, abaixo de junção safenofemoral competente."
        if d.get("pelvico_negativo"):
            txt += " Não foram identificados pontos de escape pélvicos nas topografias inguinal e perineal."
        concl = f"Refluxo da {dest} alimentado por rede venosa ganglionar inguinal, com junção safenofemoral competente."
        return txt, concl

    return "", ""


# --- EXTENSÃO CRANIAL DA VSP / VEIA DE GIACOMINI ---
# Nomenclatura UIP: "extensão cranial da VSP"; chama-se veia de Giacomini quando se comunica com a VSM
# (geralmente pela veia circunflexa posterior da coxa).
_GIAC_TERM = {
    "VSM (veia de Giacomini)": "vsm",
    "Perfurante da face posterior da coxa": "perf",
    "Veias glúteas (região glútea)": "glutea",
    "Tributárias subcutâneas (sem terminação definida)": "trib",
}
_GIAC_FONTES = [
    "veia safena magna (refluxo descendente pela veia de Giacomini)",
    "veias glúteas / território pélvico",
    "perfurante da face posterior da coxa",
    "tributárias da face posterior da coxa",
    "veias satélites do nervo ciático",
]
_GIAC_NIVEIS_COXA = ["terço distal da coxa", "terço médio da coxa", "terço proximal da coxa"]
_GIAC_NIVEIS_VSP = ["fossa poplítea", "terço proximal da perna", "terço médio da perna",
                    "terço distal da perna", "região maleolar lateral"]


def _texto_giacomini(g, jsp_ausente):
    """Retorna (texto, conclusão) da extensão cranial da VSP / veia de Giacomini."""
    term = _GIAC_TERM.get(g.get("terminacao", ""), "trib")
    nivel = g.get("nivel", "terço médio da coxa")
    cal = _fmt_s(g.get("calibre_mm", ""))
    cal_txt = f", com calibre de {cal} mm" if cal else ""
    nome = "veia de Giacomini" if term == "vsm" else "extensão cranial da veia safena parva"

    if jsp_ausente:
        txt = (f"Junção safenopoplítea anatomicamente ausente, com continuação cranial da veia safena parva "
               f"pela face posterior da coxa{cal_txt}")
    else:
        txt = (f"Além da junção safenopoplítea, a veia safena parva emite extensão cranial que ascende "
               f"pela face posterior da coxa{cal_txt}")
    txt += {
        "vsm": f", comunicando-se com a veia safena magna {_em(nivel)} por meio da veia circunflexa posterior "
               f"da coxa, configurando veia de Giacomini.",
        "perf": f", terminando em veia perfurante da face posterior da coxa {_em(nivel)}.",
        "glutea": ", estendendo-se até a região glútea, com comunicação com as veias glúteas.",
        "trib": f", terminando em tributárias subcutâneas da face posterior da coxa {_em(nivel)}.",
    }[term]

    if not g.get("refluxo"):
        txt += " Apresenta fluxo anterógrado, sem refluxo às manobras provocativas."
        concl = ("Veia de Giacomini (extensão cranial da veia safena parva comunicante com a veia safena magna), "
                 "pérvia e competente." if term == "vsm" else "")
        return txt, concl

    ref = _fmt_s(g.get("refluxo_s", ""))
    fonte = g.get("fonte", _GIAC_FONTES[0])
    fonte_txt = "a partir da veia safena magna" if fonte.startswith("veia safena magna") else f"alimentado por {fonte}"
    txt += f" Apresenta refluxo descendente{f' de {ref} s' if ref else ''}, {fonte_txt}"
    if g.get("destino") == "Tronco da VSP":
        ate = g.get("vsp_ate", "terço médio da perna")
        txt += f", que se transmite ao tronco da veia safena parva até {'a ' if ate.startswith(('região', 'fossa')) else 'o '}{ate}."
        dest_concl = ", com transmissão ao tronco da veia safena parva"
    else:
        txt += (", que drena para tributárias varicosas da face posterior da coxa e da perna, "
                "permanecendo a veia safena parva competente.")
        dest_concl = ", alimentando tributárias varicosas da face posterior (veia safena parva competente)"
    concl = f"Refluxo descendente na {nome}, {fonte_txt}{dest_concl}."
    return txt, concl


def _texto_hipoplasia_vsm(h):
    """Texto e conclusão da hipoplasia/aplasia segmentar da VSM com derivação para canal extrafascial."""
    trecho = _trecho(h.get("ini", ""), h.get("fim", ""))
    aplasia = h.get("tipo") == "Aplasia"
    cal = _fmt_s(h.get("calibre_mm", ""))
    canal = h.get("canal", "veia tributária extrafascial")
    cal_canal = _fmt_s(h.get("canal_calibre_mm", ""))
    canal_ref = h.get("canal_refluxo", True)
    fluxo = "refluxo" if canal_ref else "fluxo"

    if aplasia:
        txt = f"A veia safena magna apresenta aplasia segmentar {trecho}, com compartimento safeno desabitado."
    else:
        estado = ("permanecendo competente" if h.get("seg_competente", True)
                  else "apresentando refluxo") + " no interior do compartimento safeno"
        txt = (f"A veia safena magna apresenta hipoplasia segmentar {trecho}"
               f"{f', com calibre de {cal} mm' if cal else ''}, {estado}.")
    canal_txt = f"{canal}, de trajeto subcutâneo (fora do compartimento safeno)"
    if cal_canal:
        canal_txt += f" e calibre de {cal_canal} mm"
    txt += f" Nesse segmento, o {fluxo} é derivado para {canal_txt}"
    if h.get("destino") == "Retorna ao compartimento safeno":
        txt += f", que retorna ao compartimento safeno {_em(h.get('retorno', ''))}"
        if h.get("padrao_s"):
            txt += ", configurando padrão tipo \"s\" (Caggiati e Ricci)"
        txt += "."
    else:
        dest = h.get("desague", "").strip()
        txt += (f", que drena para varizes {_de(dest) if dest.startswith('face') else 'em ' + dest}" if dest else "")
        txt += ", sem reconexão com o tronco safeno."

    concl = (f"{'Aplasia' if aplasia else 'Hipoplasia'} segmentar da veia safena magna ({trecho.split(' ', 1)[1]}), "
             f"com derivação do {fluxo} para {canal} extrafascial.").replace("extrafascial extrafascial", "extrafascial")
    return txt, concl

# --- CONFIGURAÇÃO DA PÁGINA ---
st.title("🌀 Assistente de Laudos: Duplex Scan Venoso de MMII")

# --- SIDEBAR: CONFIGURAÇÕES E DADOS DO MÉDICO ---
with st.sidebar:
    st.markdown("## ⚙️ Painel de Controle Avançado")

    st.markdown("### 📚 Referências Científicas")
    st.markdown(
        "📄 <a href='https://www.ejves.com/article/S1078-5884(21)00979-5/fulltext' target='_blank'>"
        "ESVS 2022 Clinical Practice Guidelines – Chronic Venous Disease</a><br>"
        "📄 <a href='https://www.minervamedica.it/en/journals/international-angiology/article.php?cod=R34Y2023N01A0045' target='_blank'>"
        "The First Latin American Consensus on Superficial and Perforating Venous Mapping</a><br>"
        "📄 <a href='https://cbr.org.br/wp-content/uploads/2020/05/Consenso-para-a-Sociedade-Bras.-de-Angiologia-e-Cirurgia-Vascular_2020.pdf' target='_blank'>"
        "Consenso Brasileiro de Angiologia e Cirurgia Vascular – SBACV 2020</a>",
        unsafe_allow_html=True
    )

    st.markdown("---")
    st.markdown("### 📝 Formatação Externa (.docx)")
    fonte_doc = st.selectbox("Família da Fonte:", ["Arial", "Calibri", "Times New Roman"])
    tamanho_fonte = st.slider("Tamanho do Texto (pt):", 10, 14, 11)
    espacamento_linhas = st.slider("Espaçamento entre Linhas:", 1.0, 1.5, 1.15, step=0.05)
    quebrar_pagina_diag = st.toggle("Separar Impressão Diagnóstica em Nova Página", value=False)
    modo_saida = st.radio(
        "Modo de saída do laudo:",
        ["Somente DOCX", "Somente Visualização", "Visualização + DOCX"],
        index=2
    )

    st.markdown("---")
    st.markdown("### ✍️ Identidade & Assinatura")
    nome_clinica = st.text_input("Cabeçalho / Nome da Clínica:", placeholder="Ex: Instituto de Diagnóstico Vascular")
    nome_medico = st.text_input("Nome do Médico:", "Lucas Santos Guimarães")
    colcrm1, colcrm2 = st.columns([2, 1])
    with colcrm1:
        crm_medico = st.text_input("CRM:", "4061")
    with colcrm2:
        crm_uf = st.selectbox("UF", ["AC","AL","AP","AM","BA","CE","DF","ES","GO","MA","MT","MS","MG","PA","PB","PR","PE","PI","RJ","RN","RS","RO","RR","SC","SP","SE","TO"], index=25)
    rqe_medico = st.text_input("RQE:", "")
    incluir_assinatura = st.toggle("Incluir assinatura / carimbo no laudo", value=False)
    incluir_obs_pelvica = st.toggle("Incluir observação de complementação de imagem pélvica", value=False)
    incluir_cabecalho = st.toggle("Incluir cabeçalho institucional no laudo", value=False)

    st.markdown("---")
    if st.button("🔄 Resetar Todos os Parâmetros", use_container_width=True, type="secondary"):
        for _k in list(st.session_state.keys()):
            del st.session_state[_k]
        st.toast("🔄 Todos os dados clínicos foram limpos!")
        st.rerun()

    st.markdown("---")
    st.markdown("### 🔗 Rodapé do Documento")
    incluir_rodape_link = st.toggle("Incluir nota de rodapé com link do sistema", value=False)
    rodape_url = ""
    if incluir_rodape_link:
        rodape_url = st.text_input("URL do sistema:", placeholder="Ex: https://seu-app.streamlit.app")

# --- CABEÇALHO INSTITUCIONAL (opcional) ---
cab_nome = ""
cab_solicitante = ""
cab_convenio = ""
cab_idade = ""
cab_dn = ""
cab_data_exame = ""

if incluir_cabecalho:
    st.markdown("### 🏥 Cabeçalho do Laudo")
    _cb1, _cb2 = st.columns(2)
    with _cb1:
        cab_nome = st.text_input("NOME:", key="cab_nome")
        cab_solicitante = st.text_input("Solicitante: Dr.", key="cab_solicitante")
        cab_convenio = st.text_input("Convênio:", key="cab_convenio")
    with _cb2:
        cab_idade = st.text_input("Idade (anos):", key="cab_idade")
        cab_dn = st.text_input("DN:", key="cab_dn")
        cab_data_exame = st.text_input("Data do exame:", key="cab_data_exame")
    st.markdown("---")

# --- IDENTIFICAÇÃO DO PACIENTE ---
nome_paciente = st.text_input("Nome do Paciente:", "")
formato_exame = st.selectbox("Tipo de Exame:", ["Unilateral", "Bilateral (Laudos Separados)", "Bilateral (Laudo Único)"])

membros_para_processar = [st.selectbox("Selecione o Lado Avaliado:", ["DIREITO", "ESQUERDO"])] if formato_exame == "Unilateral" else ["DIREITO", "ESQUERDO"]

modo_laudo = st.radio("Modelo de Laudo:", ["Mapeamento Venoso", "Rastreio de TVP"], horizontal=True)

tvp_pre_op = False
if modo_laudo == "Rastreio de TVP":
    tvp_pre_op = st.toggle("Avaliação pré-operatória?", key="tvp_pre_op_global")

st.markdown("---")

# Inicialização do estado de sessão para estruturas dinâmicas
if "lista_perfurantes" not in st.session_state:
    st.session_state["lista_perfurantes"] = {}
if "segmentos_vsm_reg" not in st.session_state:
    st.session_state["segmentos_vsm_reg"] = {}
if "vsp_reg" not in st.session_state:
    st.session_state["vsp_reg"] = {}
if "tvp_dados_reg" not in st.session_state:
    st.session_state["tvp_dados_reg"] = {}
if "jsf_backup" not in st.session_state:
    st.session_state["jsf_backup"] = {}
if "segmentos_vsp_reg" not in st.session_state:
    st.session_state["segmentos_vsp_reg"] = {}
if "lista_varext_reg" not in st.session_state:
    st.session_state["lista_varext_reg"] = {}
if "lista_reticulares_reg" not in st.session_state:
    st.session_state["lista_reticulares_reg"] = {}

dados_membros = {}

if len(membros_para_processar) > 1:
    abas = st.tabs(["🔴 Membro Inferior Direito (MID)", "🔵 Membro Inferior Esquerdo (MIE)"])
else:
    abas = [st.container()]

for idx, m_nome in enumerate(membros_para_processar):
    if m_nome not in st.session_state["lista_perfurantes"]:
        st.session_state["lista_perfurantes"][m_nome] = []
    if m_nome not in st.session_state["segmentos_vsm_reg"]:
        st.session_state["segmentos_vsm_reg"][m_nome] = []
    if m_nome not in st.session_state["vsp_reg"]:
        st.session_state["vsp_reg"][m_nome] = []
    if m_nome not in st.session_state["segmentos_vsp_reg"]:
        st.session_state["segmentos_vsp_reg"][m_nome] = []
    if m_nome not in st.session_state["lista_varext_reg"]:
        st.session_state["lista_varext_reg"][m_nome] = []
    if m_nome not in st.session_state["lista_reticulares_reg"]:
        st.session_state["lista_reticulares_reg"][m_nome] = []

    with abas[idx]:
        st.markdown(f"### 📋 Parâmetros Clínicos - Membro {m_nome}")

        if modo_laudo == "Rastreio de TVP":
            if m_nome not in st.session_state["tvp_dados_reg"]:
                st.session_state["tvp_dados_reg"][m_nome] = {}

            _VEIAS_TVP = [
                {
                    "chave": "femoral_comum",
                    "display": "Veia Femoral Comum",
                    "laudo": "veia femoral comum",
                    "normal_txt": "pérvia, completamente compressível, apresentando paredes finas e exibindo fluxo fásico habitual, sem sinais de refluxo às manobras provocativas.",
                },
                {
                    "chave": "femoral",
                    "display": "Veia Femoral (Superficial)",
                    "laudo": "veia femoral",
                    "normal_txt": "pérvia, completamente compressível, apresentando paredes finas e exibindo fluxo fásico habitual, sem sinais de refluxo às manobras provocativas.",
                },
                {
                    "chave": "femoral_profunda",
                    "display": "Veia Femoral Profunda",
                    "laudo": "veia femoral profunda",
                    "normal_txt": "pérvia, sem falhas de enchimento.",
                },
                {
                    "chave": "poplitea",
                    "display": "Veia Poplítea",
                    "laudo": "veia poplítea",
                    "normal_txt": "pérvia, completamente compressível, apresentando paredes finas e exibindo fluxo fásico habitual, sem sinais de refluxo às manobras provocativas.",
                },
                {
                    "chave": "gastrocnemias_solear",
                    "display": "Veias Gastrocnêmias e Soleares",
                    "laudo": "veias gastrocnêmias e soleares",
                    "normal_txt": "pérvias e completamente compressíveis.",
                },
                {
                    "chave": "tibiais_fibular",
                    "display": "Veias Tibiais Posteriores, Anteriores e Fibular",
                    "laudo": "veias tibiais posteriores, tibiais anteriores e fibular",
                    "normal_txt": "pérvias e compressíveis.",
                },
            ]

            tvp_dados_membro = {}
            st.markdown("#### Avaliação das Veias Profundas")

            for _veia in _VEIAS_TVP:
                _chave = _veia["chave"]
                st.markdown(f"**{_veia['display']}**")
                _status_veia = st.radio(
                    "Status:",
                    ["Normal", "Trombose aguda", "Trombose crônica"],
                    horizontal=True,
                    key=f"tvp_{_chave}_{m_nome}",
                )
                _veia_dados = {"status": _status_veia}

                if _status_veia == "Trombose crônica":
                    _subtipo = st.radio(
                        "Subtipo de trombose crônica:",
                        ["Trabéculas / Trombo em organização", "Trombo aderido às paredes", "Recanalização completa"],
                        horizontal=True,
                        key=f"tvp_{_chave}_sub_{m_nome}",
                    )
                    _veia_dados["subtipo"] = _subtipo

                if _status_veia != "Normal":
                    _refluxo = st.toggle(
                        "Refluxo significativo neste segmento?",
                        key=f"tvp_{_chave}_ref_{m_nome}",
                    )
                    _veia_dados["refluxo"] = _refluxo

                tvp_dados_membro[_chave] = _veia_dados
                st.markdown("---")

            # --- Varredura superficial ---
            tvp_varredura_sup = st.toggle("Incluir varredura superficial?", key=f"tvp_var_sup_{m_nome}")
            tvp_sup_dados = None
            if tvp_varredura_sup:
                _sup_status = st.radio(
                    "Sistema venoso superficial:",
                    ["Pérvio (sem alterações)", "Sinais de tromboflebite superficial"],
                    horizontal=True,
                    key=f"tvp_sup_status_{m_nome}"
                )
                tvp_sup_dados = {"status": _sup_status}
                if _sup_status == "Sinais de tromboflebite superficial":
                    _SUP_SEGS_VSM = [
                        "Terço proximal da coxa", "Terço médio da coxa", "Terço distal da coxa",
                        "Terço proximal da perna", "Terço médio da perna", "Terço distal da perna",
                    ]
                    _SUP_SEGS_VSP = [
                        "Coxa", "Terço proximal da perna", "Terço médio da perna", "Terço distal da perna",
                    ]
                    _veias_afetadas = st.multiselect(
                        "Veia(s) acometida(s):",
                        ["Veia safena magna (VSM)", "Veia safena parva (VSP)", "Veia tributária não safênica"],
                        key=f"tvp_sup_veias_{m_nome}"
                    )
                    tvp_sup_dados["veias_afetadas"] = _veias_afetadas
                    if "Veia safena magna (VSM)" in _veias_afetadas:
                        tvp_sup_dados["vsm_segs"] = st.multiselect(
                            "Segmentos da VSM acometidos:", _SUP_SEGS_VSM,
                            key=f"tvp_sup_vsm_segs_{m_nome}"
                        )
                    if "Veia safena parva (VSP)" in _veias_afetadas:
                        tvp_sup_dados["vsp_segs"] = st.multiselect(
                            "Segmentos da VSP acometidos:", _SUP_SEGS_VSP,
                            key=f"tvp_sup_vsp_segs_{m_nome}"
                        )
                    if "Veia tributária não safênica" in _veias_afetadas:
                        tvp_sup_dados["tributaria_loc"] = st.text_input(
                            "Localização da tributária acometida:", key=f"tvp_sup_trib_loc_{m_nome}"
                        )

            dados_membros[m_nome] = {
                "modo": "tvp", "tvp": tvp_dados_membro, "veias_meta": _VEIAS_TVP,
                "tvp_pre_op": tvp_pre_op, "tvp_sup": tvp_sup_dados,
            }

        else:  # modo_laudo == "Mapeamento Venoso"
        
            # 1. SISTEMA VENOSO PROFUNDO (SVP)
            st.markdown("#### 1. Sistema Venoso Profundo (SVP)")
            svp_status = st.radio(f"Status do SVP ({m_nome}):", ["Normal", "Anormal"], horizontal=True, key=f"svp_stat_{m_nome}")
            svp_res = {"status": svp_status}
            _VEIAS_SVP = [
                "Veia Femoral Comum (VFC)", "Veia Femoral (VF)", "Veia Femoral Profunda (VFP)",
                "Veia Poplítea (V POP)", "Veias Gastrocnêmias", "Veias Soleares",
                "Veias Tibiais Posteriores (VTP)", "Veias Fibulares",
            ]
            if svp_status == "Anormal":
                svp_res["tipo"] = st.selectbox("Tipo de Alteração:", ["Refluxo", "Trombose Venosa Profunda (TVP)"], key=f"svp_tipo_{m_nome}")
                svp_res["veias"] = st.multiselect(
                    "Veias Acometidas (pérvias, com refluxo):" if svp_res["tipo"] == "Refluxo" else "Veias Trombosadas:",
                    _VEIAS_SVP, key=f"svp_veias_{m_nome}"
                )
                if svp_res["tipo"] == "Refluxo":
                    _vfc_pop = {"Veia Femoral Comum (VFC)", "Veia Poplítea (V POP)"}
                    _sel = set(svp_res["veias"])
                    _has_1s = bool(_sel & _vfc_pop)
                    _has_05s = bool(_sel - _vfc_pop)
                    _partes = []
                    if _has_1s: _partes.append("VFC / Poplítea → limiar > **1,0 s**")
                    if _has_05s: _partes.append("demais veias profundas → limiar > **0,5 s**")
                    if _partes:
                        st.caption("ℹ️ Limiares de refluxo: " + " · ".join(_partes))
        
            st.markdown("---")
        
            # 2. SISTEMA VENOSO SUPERFICIAL (SVS) - VEIA SAFENA MAGNA (VSM)
            st.markdown("#### 2. Sistema Venoso Superficial (SVS)")
            st.markdown("##### 2.1 Veia Safena Magna (VSM)")
        
            vsm_status_geral = st.selectbox("Status Geral da VSM:", ["Pérvia / Presente", "Ausente (Safenectomia Total)", "Ausente (Safenectomia Segmentar)"], key=f"vsm_status_geral_{m_nome}")
            vsm_dados_mapeamento = {"status_geral": vsm_status_geral}
        
            if vsm_status_geral == "Pérvia / Presente":
                st.markdown("**Avaliação da Junção Safenofemoral (JSF):**")

                # Restore JSF widget state from backup if Streamlit cleared it on tab switch
                _jsf_bk = st.session_state["jsf_backup"].get(m_nome, {})
                for _bk_key, _bk_val in _jsf_bk.items():
                    if _bk_key not in st.session_state:
                        st.session_state[_bk_key] = _bk_val

                jsf_status = st.radio("Status da JSF:", ["Competente", "Incompetente"], horizontal=True, key=f"jsf_status_{m_nome}")
                vsm_dados_mapeamento["jsf_status"] = jsf_status
            
                jsf_detalhes_input = {}
            
                if jsf_status == "Incompetente":
                    jsf_valvulas = st.selectbox(
                        "Padrão de Incompetência Valvar da JSF:", 
                        ["Válvulas Terminal e Pré-terminal incompetentes", "Apenas a Válvula Pré-terminal incompetente", "Apenas a Válvula Terminal incompetente"], 
                        key=f"jsf_valvulas_{m_nome}"
                    )
                    vsm_dados_mapeamento["jsf_valvulas"] = jsf_valvulas
                
                    st.markdown("<div style='background-color: #f0f7ff; padding: 12px; border-left: 4px solid #0056b3; border-radius: 4px; margin-top: 10px; margin-bottom: 10px;'><strong>📐 Extensão e Deságue do Refluxo Juncional</strong></div>", unsafe_allow_html=True)
                
                    if "Terminal e Pré-terminal" in jsf_valvulas:
                        c1, c2, c3 = st.columns(3)
                        with c1: jsf_detalhes_input["extensao_refluxo"] = st.selectbox("O refluxo estende-se até:", ["toda sua extensão", "o terço proximal da coxa", "o terço médio da coxa", "o terço distal da coxa", "a altura do joelho", "o terço proximal da perna", "o terço médio da perna", "o terço distal da perna"], key=f"jsf_ext_{m_nome}")
                        with c2: jsf_detalhes_input["desague_tipo"] = st.selectbox("Drenagem / Deságue para:", ["tributárias epifasciais varicosas", "veia perfurante incompetente", "veia comunicante", "veias colaterais de face medial"], key=f"jsf_des_tipo_{m_nome}")
                        with c3: jsf_detalhes_input["ponto_ref_dist"] = st.selectbox("Ponto de Referência do Deságue:", ["Interlinha do Joelho", "Junção Safenofemoral (JSF)", "Face Plantar"], key=f"jsf_ref_dist_{m_nome}")
                    
                        c4, c5 = st.columns(2)
                        with c4:
                            if jsf_detalhes_input["ponto_ref_dist"] == "Interlinha do Joelho":
                                jsf_detalhes_input["posicao_joelho_dist"] = st.radio("Posição em relação ao joelho:", ["acima", "abaixo"], horizontal=True, key=f"jsf_pos_joelho_{m_nome}")
                            else: jsf_detalhes_input["posicao_joelho_dist"] = ""
                        with c5: jsf_detalhes_input["dist_fim"] = st.text_input("Distância do ponto de referência (cm):", "0" if jsf_detalhes_input["ponto_ref_dist"]=="Interlinha do Joelho" else "15", key=f"jsf_dist_fim_{m_nome}")

                    elif "Apenas a Válvula Pré-terminal" in jsf_valvulas:
                        c1, c2, c3 = st.columns(3)
                        with c1: jsf_detalhes_input["cm_ponto_j"] = st.text_input("Incompetente até cerca de (cm) da JSF/Ponto J:", "10", key=f"jsf_det_j_{m_nome}")
                        with c2: jsf_detalhes_input["tipo_drenagem"] = st.selectbox("Drenagem para:", ["tributárias epifasciais varicosas", "veia perfurante incompetente", "veia comunicante"], key=f"jsf_det_dren_{m_nome}")
                        with c3: jsf_detalhes_input["terco_coxa"] = st.selectbox("Em qual terço anatômico:", ["terço proximal da coxa", "terço médio da coxa", "terço distal da coxa"], key=f"jsf_det_terco_{m_nome}")
                
                    elif "Apenas a Válvula Terminal" in jsf_valvulas:
                        jsf_detalhes_input["destino_terminal"] = st.selectbox(
                            "Destino do refluxo da Válvula Terminal:",
                            ["Fluxo para tributárias não safênicas (Mantém VSM competente)", "Escape para a Veia Safena Acessória Anterior (VSAA)"],
                            key=f"jsf_dest_term_{m_nome}"
                        )
                        if "Acessória Anterior" in jsf_detalhes_input["destino_terminal"]:
                            c1, c2 = st.columns(2)
                            with c1: jsf_detalhes_input["vsaa_desague"] = st.text_input("Deságue da VSAA em veias epifasciais da face:", "anterolateral da coxa", key=f"jsf_vsaa_des_{m_nome}")
                            with c2: jsf_detalhes_input["vsaa_extensao"] = st.text_input("Extensão dos trajetos varicosos até a face:", "lateral do joelho", key=f"jsf_vsaa_ext_{m_nome}")
                        else:
                            jsf_detalhes_input["tributarias_tipo"] = st.text_input("Fluindo para tributárias não safênicas na:", "coxa", key=f"jsf_det_term_trib_{m_nome}")

                    vsm_dados_mapeamento["jsf_detalhes_input"] = jsf_detalhes_input

                # Save all JSF-related widget values to backup for tab-switch persistence
                _jsf_bk_keys = [
                    f"jsf_status_{m_nome}", f"jsf_valvulas_{m_nome}",
                    f"jsf_ext_{m_nome}", f"jsf_des_tipo_{m_nome}", f"jsf_ref_dist_{m_nome}",
                    f"jsf_pos_joelho_{m_nome}", f"jsf_dist_fim_{m_nome}",
                    f"jsf_det_j_{m_nome}", f"jsf_det_dren_{m_nome}", f"jsf_det_terco_{m_nome}",
                    f"jsf_dest_term_{m_nome}", f"jsf_vsaa_des_{m_nome}", f"jsf_vsaa_ext_{m_nome}",
                    f"jsf_det_term_trib_{m_nome}",
                    # VSP/JSP keys included here so tab-switch restores them too
                    f"vsp_status_geral_{m_nome}", f"jsp_status_{m_nome}",
                    f"vsp_des_tipo_{m_nome}", f"vsp_des_loc_{m_nome}",
                    f"incluir_seg_vsp_{m_nome}", f"seg_vsp_origem_{m_nome}",
                    f"seg_vsp_prox_ref_{m_nome}", f"seg_vsp_prox_pos_{m_nome}", f"seg_vsp_prox_cm_{m_nome}",
                    f"seg_vsp_desague_{m_nome}", f"seg_vsp_dist_ref_{m_nome}",
                    f"seg_vsp_dist_pos_{m_nome}", f"seg_vsp_dist_cm_{m_nome}",
                ]
                st.session_state["jsf_backup"][m_nome] = {
                    k: st.session_state[k] for k in _jsf_bk_keys if k in st.session_state
                }

                incluir_segmento = st.toggle("Incluir Segmento Incompetente", key=f"incluir_seg_{m_nome}")

                seg_sel = []
                seg_origem = "Insuficiência valvar isolada"
                seg_desague = "Tributária epifascial varicosa"
                seg_prox_ref = "Junção Safenofemoral (JSF)"
                seg_prox_pos = ""
                seg_prox_cm = "0"
                seg_dist_ref = "Interlinha do Joelho"
                seg_dist_pos = "abaixo"
                seg_dist_cm = "15"

                if incluir_segmento:
                    # Linha 1: Origem
                    seg_origem = st.selectbox(
                        "Origem do refluxo (escape proximal):",
                        ["Insuficiência valvar isolada", "Tributárias pélvicas", "Varizes ganglionares",
                         "Tributária epifascial incompetente", "Veia de Giacomini incompetente",
                         "Veia perfurante incompetente"],
                        key=f"seg_origem_{m_nome}"
                    )

                    # Linha 2: Início — Referência e Distância
                    _refs = ["Junção Safenofemoral (JSF)", "Interlinha do Joelho", "Face Plantar"]
                    c_prox1, c_prox2, c_prox3 = st.columns(3)
                    with c_prox1:
                        seg_prox_ref = st.selectbox("Início — Referência:", _refs, key=f"seg_prox_ref_{m_nome}")
                    with c_prox2:
                        if seg_prox_ref == "Interlinha do Joelho":
                            seg_prox_pos = st.radio("Posição:", ["acima", "abaixo"], horizontal=True, key=f"seg_prox_pos_{m_nome}")
                        else:
                            seg_prox_pos = ""
                            st.empty()
                    with c_prox3:
                        seg_prox_cm = st.text_input("Distância (cm):", "0", key=f"seg_prox_cm_{m_nome}")

                    # Linha 3: Ponto distal
                    seg_desague = st.selectbox(
                        "Ponto distal (deságue do refluxo):",
                        ["Tributária epifascial varicosa", "Tributária varicosa troncular",
                         "Veia perfurante de drenagem", "Região maleolar", "Ponto J"],
                        key=f"seg_desague_{m_nome}"
                    )

                    # Linha 4: Fim — Referência e Distância (oculto se região maleolar ou Ponto J)
                    if seg_desague not in ("Região maleolar", "Ponto J"):
                        c_dist1, c_dist2, c_dist3 = st.columns(3)
                        with c_dist1:
                            seg_dist_ref = st.selectbox("Fim — Referência:", _refs, key=f"seg_dist_ref_{m_nome}")
                        with c_dist2:
                            if seg_dist_ref == "Interlinha do Joelho":
                                seg_dist_pos = st.radio("Posição:", ["acima", "abaixo"], horizontal=True, key=f"seg_dist_pos_{m_nome}")
                            else:
                                seg_dist_pos = ""
                                st.empty()
                        with c_dist3:
                            seg_dist_cm = st.text_input("Distância (cm):", "15", key=f"seg_dist_cm_{m_nome}")
                    else:
                        seg_dist_ref = ""
                        seg_dist_pos = ""
                        seg_dist_cm = ""

                    if st.button("💾 Registrar Segmento", key=f"reg_seg_vsm_{m_nome}"):
                        st.session_state["segmentos_vsm_reg"][m_nome].append({
                            "segmentos": seg_sel,
                            "origem": seg_origem, "desague": seg_desague,
                            "prox_ref": seg_prox_ref, "prox_pos": seg_prox_pos, "prox_cm": seg_prox_cm,
                            "dist_ref": seg_dist_ref, "dist_pos": seg_dist_pos, "dist_cm": seg_dist_cm,
                        })
                        st.rerun()

                if st.session_state["segmentos_vsm_reg"][m_nome]:
                    for i, reg in enumerate(st.session_state["segmentos_vsm_reg"][m_nome]):
                        def _fmt_ref(ref, pos, cm):
                            if ref == "Interlinha do Joelho":
                                return f"{cm} cm {pos} da interlinha do joelho"
                            return f"{cm} cm da {ref}"
                        segs_label = ", ".join(reg["segmentos"]) if reg["segmentos"] else "insuficiência valvar"
                        desc = (f"`{i+1:02d}` **{segs_label}** | origem: {reg.get('origem','')} | deságue: {reg.get('desague','')} — "
                                f"de {_fmt_ref(reg['prox_ref'], reg['prox_pos'], reg['prox_cm'])} "
                                f"até {_fmt_ref(reg['dist_ref'], reg['dist_pos'], reg['dist_cm'])}")
                        st.markdown(desc)
                    if st.button("❌ Limpar Segmentos Registrados", key=f"clear_seg_vsm_{m_nome}"):
                        st.session_state["segmentos_vsm_reg"][m_nome] = []
                        st.rerun()

                vsm_dados_mapeamento["tronco_refluxo"] = bool(st.session_state["segmentos_vsm_reg"][m_nome])
                vsm_dados_mapeamento["segmentos_lista"] = st.session_state["segmentos_vsm_reg"][m_nome]

                # Hipoplasia / aplasia segmentar da VSM (nomenclatura UIP: a VSM é a veia intracompartimental;
                # a veia que corre fora do compartimento é uma tributária/acessória, não a safena "saindo" dele)
                vsm_dados_mapeamento["hipoplasia"] = None
                if st.toggle("Hipoplasia / aplasia segmentar da VSM", key=f"hipo_vsm_{m_nome}"):
                    st.caption("A VSM é definida pela posição no compartimento safeno. Descreva o segmento "
                               "hipoplásico/aplásico e o canal extrafascial que assume o fluxo — não 'safena saindo do compartimento'.")
                    _h = {}
                    hc1, hc2, hc3 = st.columns(3)
                    with hc1: _h["tipo"] = st.radio("Tipo:", ["Hipoplasia", "Aplasia"], horizontal=True, key=f"hipo_tipo_{m_nome}")
                    with hc2: _h["ini"] = st.selectbox("Início do segmento:", _NIVEIS_VSM, index=2, key=f"hipo_ini_{m_nome}")
                    with hc3: _h["fim"] = st.selectbox("Fim do segmento:", _NIVEIS_VSM, index=4, key=f"hipo_fim_{m_nome}")
                    if _h["tipo"] == "Hipoplasia":
                        hc4, hc5 = st.columns(2)
                        with hc4: _h["calibre_mm"] = st.text_input("Calibre da VSM no segmento (mm):", "", key=f"hipo_cal_{m_nome}")
                        with hc5: _h["seg_competente"] = st.radio("VSM no segmento:", ["Competente", "Com refluxo"], horizontal=True, key=f"hipo_comp_{m_nome}") == "Competente"
                    hc6, hc7, hc8 = st.columns(3)
                    with hc6: _h["canal"] = st.selectbox("Canal extrafascial:", ["veia tributária extrafascial", "veia safena acessória paralela"], key=f"hipo_canal_{m_nome}")
                    with hc7: _h["canal_calibre_mm"] = st.text_input("Calibre do canal (mm):", "", key=f"hipo_canal_cal_{m_nome}")
                    with hc8: _h["canal_refluxo"] = st.radio("Canal com refluxo?", ["Sim", "Não"], horizontal=True, key=f"hipo_canal_ref_{m_nome}") == "Sim"
                    _h["destino"] = st.radio("Destino do canal:", ["Retorna ao compartimento safeno", "Drena para varizes"], horizontal=True, key=f"hipo_dest_{m_nome}")
                    if _h["destino"] == "Retorna ao compartimento safeno":
                        hc9, hc10 = st.columns(2)
                        with hc9: _h["retorno"] = st.selectbox("Retorna no:", _NIVEIS_VSM, index=4, key=f"hipo_ret_{m_nome}")
                        with hc10: _h["padrao_s"] = st.checkbox("Citar padrão tipo \"s\" (Caggiati e Ricci)", key=f"hipo_s_{m_nome}")
                    else:
                        _h["desague"] = st.text_input("Varizes em:", "face medial da perna", key=f"hipo_des_{m_nome}")
                    vsm_dados_mapeamento["hipoplasia"] = _h

            # Mensurações da Veia Safena Magna
            if "Pérvia" in vsm_status_geral:
                st.markdown("**Mensurações da Veia Safena Magna (Diâmetros em mm):**")
                st.caption("Mínimo do consenso: JSF + 1 medida na coxa + 1 na perna, com ou sem refluxo. "
                           "No refluxo segmentar com dilatação, medir também o segmento doente (proximal e distal). "
                           "Medida AP no plano axial, incluindo a parede, no tronco — nunca em ponto de escoamento "
                           "de variz ou seio valvar incompetente.")
                cm1, cm2, cm3, cm4 = st.columns(4)
                with cm1: jsf_mm = st.text_input("Junção safenofemoral (mm):", "", key=f"jsf_mm_{m_nome}")
                with cm2: vsm_prox_coxa = st.text_input("Terço proximal da coxa (mm):", "", key=f"prox_c_{m_nome}")
                with cm3: vsm_med_coxa = st.text_input("Terço médio da coxa (mm):", "", key=f"med_c_{m_nome}")
                with cm4: vsm_dist_coxa = st.text_input("Terço distal da coxa (joelho) (mm):", "", key=f"dist_c_{m_nome}")
                cm5, cm6, cm7 = st.columns(3)
                with cm5: vsm_prox_perna = st.text_input("Terço proximal da perna (mm):", "", key=f"prox_p_{m_nome}")
                with cm6: vsm_med_perna = st.text_input("Terço médio da perna (mm):", "", key=f"med_p_{m_nome}")
                with cm7: vsm_dist_perna = st.text_input("Terço distal da perna (mm):", "", key=f"dist_p_{m_nome}")
                # Alertas de diâmetro da VSM (ESVS 2022)
                _alertas_vsm = []
                try:
                    if float(jsf_mm) > 8.0:
                        _alertas_vsm.append(f"JSF: {jsf_mm} mm > 8,0 mm — dilatação acentuada da junção safenofemoral")
                except ValueError: pass
                for _lbl, _val in [("Terço proximal da coxa", vsm_prox_coxa), ("Terço médio da coxa", vsm_med_coxa),
                                    ("Terço distal da coxa", vsm_dist_coxa), ("Terço proximal da perna", vsm_prox_perna),
                                    ("Terço médio da perna", vsm_med_perna), ("Terço distal da perna", vsm_dist_perna)]:
                    try:
                        if float(_val) > 6.0:
                            _alertas_vsm.append(f"{_lbl}: {_val} mm > 6,0 mm — tronco dilatado (limiar ESVS 2022 para indicação terapêutica)")
                    except ValueError: pass
                if _alertas_vsm:
                    st.warning("⚠️ **Diâmetros fora do limiar de referência (ESVS 2022):**\n\n" + "\n\n".join(f"• {a}" for a in _alertas_vsm))
            else: jsf_mm = vsm_prox_coxa = vsm_med_coxa = vsm_dist_coxa = vsm_prox_perna = vsm_med_perna = vsm_dist_perna = ""

            st.markdown("---")

            # 2.2 VEIA SAFENA PARVA (VSP)
            st.markdown("##### 2.2 Veia Safena Parva (VSP)")

            vsp_status_geral = st.selectbox(
                "Status Geral da VSP:",
                ["Pérvia / Presente", "Ausente (Safenectomia Total)", "Ausente (Safenectomia Segmentar)"],
                key=f"vsp_status_geral_{m_nome}"
            )
            vsp_dados_form = {"status_geral": vsp_status_geral}

            if vsp_status_geral == "Pérvia / Presente":
                st.markdown("**Avaliação da Junção Safenopoplítea (JSP):**")
                jsp_status = st.radio("Status da JSP:", ["Competente", "Incompetente", "Ausente"], horizontal=True, key=f"jsp_status_{m_nome}")
                vsp_dados_form["jsp_status"] = jsp_status

                # Extensão cranial da VSP / veia de Giacomini
                vsp_dados_form["giacomini"] = None
                if jsp_status == "Ausente":
                    st.markdown("**Extensão cranial da VSP / veia de Giacomini:**")
                if jsp_status == "Ausente" or st.toggle("Extensão cranial da VSP / veia de Giacomini",
                                                         key=f"giac_tog_{m_nome}"):
                    st.caption("Chame de veia de Giacomini só quando a extensão cranial se comunica com a VSM. "
                               "Refluxo na extensão é sempre descendente: identifique de onde vem e para onde vai.")
                    _g = {}
                    gc1, gc2, gc3 = st.columns(3)
                    with gc1: _g["terminacao"] = st.selectbox("Terminação cranial:", list(_GIAC_TERM), key=f"giac_term_{m_nome}")
                    with gc2:
                        if _GIAC_TERM[_g["terminacao"]] != "glutea":
                            _g["nivel"] = st.selectbox("Nível:", _GIAC_NIVEIS_COXA, index=1, key=f"giac_niv_{m_nome}")
                    with gc3: _g["calibre_mm"] = st.text_input("Calibre (mm):", "", key=f"giac_cal_{m_nome}")
                    _g["refluxo"] = st.radio("Fluxo:", ["Anterógrado (competente)", "Refluxo descendente"], horizontal=True,
                                             key=f"giac_flx_{m_nome}") == "Refluxo descendente"
                    if _g["refluxo"]:
                        gc4, gc5 = st.columns([2, 1])
                        with gc4: _g["fonte"] = st.selectbox("Fonte do refluxo:", _GIAC_FONTES, key=f"giac_fonte_{m_nome}")
                        with gc5: _g["refluxo_s"] = st.text_input("Duração do refluxo (s):", "", key=f"giac_ref_s_{m_nome}")
                        gc6, gc7 = st.columns(2)
                        with gc6: _g["destino"] = st.radio("Refluxo segue para:", ["Tronco da VSP", "Tributárias (VSP competente)"],
                                                           horizontal=True, key=f"giac_dest_{m_nome}")
                        with gc7:
                            if _g["destino"] == "Tronco da VSP":
                                _g["vsp_ate"] = st.selectbox("Na VSP, até:", _GIAC_NIVEIS_VSP, index=2, key=f"giac_ate_{m_nome}")
                        if _g["fonte"].startswith("veia safena magna"):
                            st.info("Fonte na VSM: registre também, na seção 2.1, o segmento incompetente da VSM até a "
                                    "comunicação com a Giacomini (origem: 'Veia de Giacomini incompetente' não se aplica aqui).")
                        if _g["fonte"].startswith("veias glúteas"):
                            st.info("Fonte glútea/pélvica: considere ativar a observação de complementação pélvica na barra lateral.")
                    vsp_dados_form["giacomini"] = _g

                if jsp_status == "Incompetente":
                    cvsp_1, cvsp_2 = st.columns(2)
                    with cvsp_1:
                        vsp_dados_form["desague_tipo"] = st.selectbox(
                            "Drenagem do refluxo da VSP para:",
                            ["tributárias epifasciais varicosas", "veia perfurante incompetente", "veia comunicante", "malha reticular maleolar"],
                            key=f"vsp_des_tipo_{m_nome}"
                        )
                    with cvsp_2:
                        vsp_dados_form["localizacao_desague"] = st.selectbox(
                            "Região do deságue:",
                            ["terço proximal da perna", "terço médio da perna", "terço distal da perna", "região maleolar lateral", "região maleolar medial"],
                            key=f"vsp_des_loc_{m_nome}"
                        )

                incluir_seg_vsp = st.toggle("Incluir Segmento Incompetente da VSP", key=f"incluir_seg_vsp_{m_nome}")

                _refs_vsp = ["Prega poplítea", "Face plantar"]

                if incluir_seg_vsp:
                    seg_vsp_origem = st.selectbox(
                        "Origem do refluxo (escape proximal):",
                        ["Insuficiência valvar isolada",
                         "Tributárias posteromediais alimentadas pela veia safena magna",
                         "Tributárias de face posterior alimentadas por varizes ciáticas",
                         "Veia de Giacomini incompetente", "Veia perfurante incompetente"],
                        key=f"seg_vsp_origem_{m_nome}"
                    )
                    c_vp1, c_vp2, c_vp3 = st.columns(3)
                    with c_vp1:
                        seg_vsp_prox_ref = st.selectbox("Início — Referência:", _refs_vsp, key=f"seg_vsp_prox_ref_{m_nome}")
                    with c_vp2:
                        if seg_vsp_prox_ref == "Prega poplítea":
                            seg_vsp_prox_pos = st.radio("Posição:", ["acima", "abaixo"], horizontal=True, key=f"seg_vsp_prox_pos_{m_nome}")
                        else:
                            seg_vsp_prox_pos = ""
                            st.empty()
                    with c_vp3:
                        seg_vsp_prox_cm = st.text_input("Distância (cm):", "", key=f"seg_vsp_prox_cm_{m_nome}")

                    seg_vsp_desague = st.selectbox(
                        "Ponto distal (deságue do refluxo):",
                        ["Tributária epifascial varicosa", "Veia perfurante de drenagem", "Região maleolar lateral", "Região maleolar medial"],
                        key=f"seg_vsp_desague_{m_nome}"
                    )

                    if "maleolar" not in seg_vsp_desague.lower():
                        c_vd1, c_vd2, c_vd3 = st.columns(3)
                        with c_vd1:
                            seg_vsp_dist_ref = st.selectbox("Fim — Referência:", _refs_vsp, key=f"seg_vsp_dist_ref_{m_nome}")
                        with c_vd2:
                            if seg_vsp_dist_ref == "Prega poplítea":
                                seg_vsp_dist_pos = st.radio("Posição:", ["acima", "abaixo"], horizontal=True, key=f"seg_vsp_dist_pos_{m_nome}")
                            else:
                                seg_vsp_dist_pos = ""
                                st.empty()
                        with c_vd3:
                            seg_vsp_dist_cm = st.text_input("Distância (cm):", "", key=f"seg_vsp_dist_cm_{m_nome}")
                    else:
                        seg_vsp_dist_ref = seg_vsp_dist_pos = seg_vsp_dist_cm = ""

                    if st.button("💾 Registrar Segmento VSP", key=f"reg_seg_vsp_{m_nome}"):
                        st.session_state["segmentos_vsp_reg"][m_nome].append({
                            "origem": seg_vsp_origem, "desague": seg_vsp_desague,
                            "prox_ref": seg_vsp_prox_ref, "prox_pos": seg_vsp_prox_pos, "prox_cm": seg_vsp_prox_cm,
                            "dist_ref": seg_vsp_dist_ref, "dist_pos": seg_vsp_dist_pos, "dist_cm": seg_vsp_dist_cm,
                        })
                        st.rerun()

                if st.session_state["segmentos_vsp_reg"][m_nome]:
                    st.markdown("**Segmentos VSP registrados:**")
                    for i, _r in enumerate(st.session_state["segmentos_vsp_reg"][m_nome]):
                        def _fmr_vsp(ref, pos, cm):
                            cm_v = str(cm).strip()
                            if ref == "Prega poplítea":
                                if not cm_v or cm_v == "0":
                                    return "nível da prega poplítea"
                                pos_txt = f" {pos}" if pos else ""
                                return f"{cm_v} cm{pos_txt} da prega poplítea"
                            return f"{cm_v} cm da {ref.lower()}" if cm_v else ref.lower()
                        _ini = _fmr_vsp(_r["prox_ref"], _r["prox_pos"], _r["prox_cm"])
                        _fim_str = f" até {_fmr_vsp(_r['dist_ref'], _r['dist_pos'], _r['dist_cm'])}" if _r.get("dist_ref") else ""
                        st.markdown(f"`{i+1:02d}` {_r.get('origem','')} → {_r.get('desague','')} — de {_ini}{_fim_str}")
                    if st.button("❌ Limpar Segmentos VSP", key=f"clear_seg_vsp_{m_nome}"):
                        st.session_state["segmentos_vsp_reg"][m_nome] = []
                        st.rerun()

                vsp_dados_form["tronco_refluxo"] = bool(st.session_state["segmentos_vsp_reg"][m_nome])
                vsp_dados_form["segmentos_lista"] = list(st.session_state["segmentos_vsp_reg"][m_nome])

            if "Ausente" not in vsp_status_geral:
                st.markdown("**Mensurações da Veia Safena Parva (Diâmetros em mm):**")
                st.caption("Mínimo do consenso: JSP + 2 medidas na perna + distância da JSP à prega poplítea.")
                cp1, cp2, cp3, cp4 = st.columns(4)
                label_jsp_dinamico = "Extensão de coxa (mm):" if vsp_dados_form.get("jsp_status") == "Ausente" else "Junção safenopoplítea (mm):"
                with cp1: vsp_dados_form["jsp_mm"] = st.text_input(label_jsp_dinamico, "", key=f"jsp_mm_{m_nome}")
                with cp2: vsp_dados_form["vsp_crossa"] = st.text_input("Crossa da safena parva (mm):", "", key=f"crossa_{m_nome}")
                with cp3: vsp_dados_form["vsp_med_perna_diam"] = st.text_input("Terço médio da perna (mm):", "", key=f"med_per_{m_nome}")
                with cp4: vsp_dados_form["vsp_inf_perna_diam"] = st.text_input("Terço inferior da perna (mm):", "", key=f"inf_per_{m_nome}")
                if vsp_dados_form.get("jsp_status") != "Ausente":
                    cpd1, cpd2 = st.columns(2)
                    with cpd1:
                        vsp_dados_form["jsp_prega_cm"] = st.text_input(
                            "Distância JSP – prega poplítea (cm):", "", key=f"jsp_prega_cm_{m_nome}",
                            help="Exigido pelo Consenso SBACV-SP/CBR 2019 (seções 6.5.5 e 8.1)."
                        )
                    with cpd2:
                        vsp_dados_form["jsp_prega_pos"] = st.radio(
                            "JSP em relação à prega:", ["acima", "abaixo", "ao nível"],
                            horizontal=True, key=f"jsp_prega_pos_{m_nome}"
                        )

            vsp_dados_input = vsp_dados_form
            jsp_mm = vsp_dados_form.get("jsp_mm", "")
            vsp_crossa = vsp_dados_form.get("vsp_crossa", "")
            vsp_med_perna_diam = vsp_dados_form.get("vsp_med_perna_diam", "")
            vsp_inf_perna_diam = vsp_dados_form.get("vsp_inf_perna_diam", "")

            st.markdown("---")

            # --- 2.3 VEIAS PERFURANTES INCOMPETENTES ISOLADAS ---
            st.markdown("#### 2.3 Veias Perfurantes Incompetentes (Mapeamento Separado)")
            possui_perfurantes = st.checkbox("Identifica veias perfurantes incompetentes neste membro?", value=False, key=f"has_perf_{m_nome}")
            perfurantes_coletadas = []
        
            if possui_perfurantes:
                st.markdown("**Nova Perfurante — Parâmetros Anatômicos:**")
                cp_1, cp_2, cp_3, cp_4, cp_5 = st.columns(5)
                perf_nova = {}
                with cp_1: perf_nova["regiao"] = st.selectbox("Região Anatômica:", ["Coxa", "Perna"], key=f"perf_reg_{m_nome}_new")
                with cp_2: perf_nova["face"] = st.selectbox("Face:", ["Medial", "Lateral", "Anterior", "Posterior", "Anterolateral", "Posterointerna"], key=f"perf_face_{m_nome}_new")
                with cp_3: perf_nova["ref_ponto"] = st.selectbox("Referência:", ["Interlinha do Joelho", "Face Plantar"], key=f"perf_ref_{m_nome}_new")
                with cp_4: perf_nova["altura_cm"] = st.text_input("Distância (cm):", "12", key=f"perf_alt_{m_nome}_new")
                with cp_5: perf_nova["diametro_mm"] = st.text_input("Diâmetro na fáscia (mm):", "3.5", key=f"perf_diam_{m_nome}_new")
                if perf_nova["ref_ponto"] == "Interlinha do Joelho":
                    perf_nova["posicao_joelho"] = st.radio("Posição em relação ao joelho:", ["Acima", "Abaixo"], horizontal=True, key=f"perf_pos_j_{m_nome}_new")
                else:
                    perf_nova["posicao_joelho"] = ""
                # Fluxo e contexto clínico
                _cpf1, _cpf2 = st.columns(2)
                with _cpf1:
                    perf_nova["fluxo_dir"] = st.radio(
                        "Direção do fluxo:", ["Para fora (outward)", "Bidirecional"],
                        horizontal=True, key=f"perf_dir_{m_nome}_new"
                    )
                with _cpf2:
                    perf_nova["fluxo_dur_s"] = st.text_input("Duração do refluxo (s):", "0.5", key=f"perf_dur_{m_nome}_new")
                perf_nova["c5c6"] = st.checkbox(
                    "Localizada sob úlcera ativa ou cicatrizada (contexto C5/C6)?",
                    key=f"perf_c5c6_{m_nome}_new"
                )
                perf_nova["tronculares"] = st.checkbox(
                    "Associada a veias tronculares varicosas?",
                    key=f"perf_tronc_{m_nome}_new"
                )
                # Classificação automática
                try:
                    _dur_val  = float(perf_nova["fluxo_dur_s"].replace(",", "."))
                    _diam_val = float(perf_nova["diametro_mm"].replace(",", "."))
                except ValueError:
                    _dur_val = 0.0; _diam_val = 0.0
                _outward = perf_nova["fluxo_dir"] == "Para fora (outward)"
                if not _outward:
                    perf_nova["class_perf"] = "fluxo bidirecional"
                    st.info("⚠️ Fluxo bidirecional — não classificada como incompetente isolada")
                elif (_outward and _dur_val >= LIMIARES["refluxo_perfurante_s"]
                      and _diam_val >= LIMIARES["perfurante_patologica_mm"]
                      and perf_nova["c5c6"]):
                    perf_nova["class_perf"] = "patológica"
                    st.error("🔴 PATOLÓGICA — todas as condições ESVS 2022 presentes")
                else:
                    perf_nova["class_perf"] = "incompetente"
                    conds_falt = []
                    if not (_dur_val >= LIMIARES["refluxo_perfurante_s"]): conds_falt.append(f"duração < {LIMIARES['refluxo_perfurante_s']} s")
                    if not (_diam_val >= LIMIARES["perfurante_patologica_mm"]): conds_falt.append(f"calibre < {LIMIARES['perfurante_patologica_mm']} mm")
                    if not perf_nova["c5c6"]: conds_falt.append("sem contexto C5/C6")
                    st.warning(f"⚠️ Incompetente (não patológica: {'; '.join(conds_falt)})")

                if st.button("💾 Registrar Achado", key=f"reg_perf_{m_nome}"):
                    st.session_state["lista_perfurantes"][m_nome].append(perf_nova)
                    st.rerun()

                if st.session_state["lista_perfurantes"][m_nome]:
                    st.markdown("**Perfurantes registradas:**")
                    for i, reg in enumerate(st.session_state["lista_perfurantes"][m_nome]):
                        _ref_r = reg["ref_ponto"]
                        _pos_r = reg["posicao_joelho"]
                        _alt_r = reg["altura_cm"]
                        if "Interlinha" in _ref_r:
                            _loc_txt = f"a {_alt_r} cm {_pos_r.lower()} da interlinha do joelho"
                        else:
                            _loc_txt = f"a {_alt_r} cm da face plantar"
                        st.markdown(f"`{i+1:02d}` **{reg['regiao']} / face {reg['face']}** — Ø {reg['diametro_mm']} mm | {_loc_txt}")
                    if st.button("❌ Limpar Todas as Perfurantes", key=f"clear_perf_{m_nome}"):
                        st.session_state["lista_perfurantes"][m_nome] = []
                        st.rerun()

                perfurantes_coletadas = list(st.session_state["lista_perfurantes"][m_nome])
                        
            # --- 2.4 MAPEAMENTO DE VARIZES SUPERFICIAIS ---
            st.markdown("---")
            st.markdown("#### 2.4 Mapeamento de Varizes Superficiais")
            possui_varicosidades = st.toggle("Descrever varizes superficiais?", key=f"has_varic_{m_nome}")
            varic_dados = {"possui": possui_varicosidades}
            varizes_extrassaf_dados = {"lista": []}
            reticulares_coletadas = []
            _varext_saved = st.session_state["lista_varext_reg"][m_nome]

            if possui_varicosidades:
                opt1_reticulares = st.checkbox(
                    "1 — Mapeamento de malhas reticulares / telangiectasias",
                    key=f"var_opt1_{m_nome}"
                )
                opt2_extrassaf = st.checkbox(
                    "2 — Varizes tronculares extrassafênicas",
                    key=f"var_opt2_{m_nome}"
                )

                # ===========================================================
                # ITEM 1 — MAPEAMENTO DE MALHAS RETICULARES / TELANGIECTASIAS
                # ===========================================================
                if opt1_reticulares:
                    st.markdown("---")
                    st.markdown("**1 — Malhas Reticulares / Telangiectasias**")

                    _RET_MODELOS = [
                        "Malha reticular isolada",
                        "Veias reticulares com telangiectasias associadas",
                        "Malha reticular associada a veia nutridora",
                        "Sistema venoso lateral subdérmico (Albanese)",
                        "Malha reticular com conexão a perfurante",
                        "Malha reticular com conexão a eixo safeno / tributária safena",
                    ]
                    ret_modelo = st.selectbox("Modelo do achado:", _RET_MODELOS, key=f"ret_modelo_{m_nome}")
                    ret_texto = ""
                    ret_conclusao = ""

                    if ret_modelo == "Malha reticular isolada":
                        face, regiao, lado = _campos_face_regiao_lado(m_nome, "ret_t1", ["medial", "lateral", "posterior"])
                        rc1, rc2 = st.columns(2)
                        with rc1: cal_min = st.text_input("Calibre mínimo (mm):", "1.5", key=f"ret_t1_cmin_{m_nome}")
                        with rc2: cal_max = st.text_input("Calibre máximo (mm):", "2.8", key=f"ret_t1_cmax_{m_nome}")
                        refluxo = st.radio("Refluxo à manobra de compressão distal:", ["ausente", "presente"], horizontal=True, key=f"ret_t1_ref_{m_nome}")
                        ret_texto = (
                            f"Identifica-se rede venosa reticular subdérmica na face {face} da {regiao} {lado}, "
                            f"constituída por veias de trajeto tortuoso e calibre entre {cal_min} e {cal_max} mm, "
                            f"dispostas em plano subdérmico, com fluxo espontâneo lentificado e refluxo {refluxo} "
                            f"à manobra de compressão distal. A rede reticular subdérmica não apresenta conexão "
                            f"demonstrável com os eixos safenos nem com veias perfurantes insuficientes, sendo os "
                            f"eixos safeno magno e safeno parvo continentes em toda a extensão avaliada, com "
                            f"junções safeno-femoral e safeno-poplítea competentes."
                        )
                        ret_conclusao = (
                            f"Ectasias venosas subdérmicas (veias reticulares) na face {face} da {regiao} {lado}, "
                            f"sem insuficiência dos eixos safenos ou de veias perfurantes associada."
                        )

                    elif ret_modelo == "Veias reticulares com telangiectasias associadas":
                        face, regiao, lado = _campos_face_regiao_lado(m_nome, "ret_t2")
                        rc1, rc2 = st.columns(2)
                        with rc1: cal_min = st.text_input("Calibre mínimo (mm):", "1.0", key=f"ret_t2_cmin_{m_nome}")
                        with rc2: cal_max = st.text_input("Calibre máximo (mm):", "2.5", key=f"ret_t2_cmax_{m_nome}")
                        ret_texto = (
                            f"Na face {face} da {regiao} {lado}, observa-se rede reticular subdérmica com veias "
                            f"de calibre de {cal_min} a {cal_max} mm em continuidade com aglomerados de "
                            f"telangiectasias, configurando padrão de veias reticulares nutridoras das ectasias "
                            f"cutâneas adjacentes."
                        )
                        ret_conclusao = f"Veias reticulares com veia nutridora identificada na face {face} da {regiao} {lado}."

                    elif ret_modelo == "Malha reticular associada a veia nutridora":
                        face, regiao, lado = _campos_face_regiao_lado(m_nome, "ret_t3")
                        calibre = st.text_input("Calibre da veia nutridora (mm):", "2.0", key=f"ret_t3_cal_{m_nome}")
                        ret_texto = (
                            f"Identifica-se veia nutridora de calibre {calibre} mm na face {face} da {regiao} {lado}, "
                            f"com refluxo à manobra de compressão distal, em continuidade com rede reticular "
                            f"subdérmica e alimentando o aglomerado telangiectásico local, sem conexão demonstrável "
                            f"com os eixos safenos."
                        )
                        ret_conclusao = f"Veias reticulares com veia nutridora identificada na face {face} da {regiao} {lado}."

                    elif ret_modelo == "Sistema venoso lateral subdérmico (Albanese)":
                        alc1, alc2 = st.columns(2)
                        with alc1: regiao = st.selectbox("Região:", ["coxa", "perna"], key=f"ret_t4_reg_{m_nome}")
                        with alc2: lado = st.selectbox("Lado:", ["direita", "esquerda"], key=f"ret_t4_lado_{m_nome}")
                        cal_max = st.text_input("Calibre máximo da rede (mm):", "3.0", key=f"ret_t4_cmax_{m_nome}")
                        alc3, alc4 = st.columns(2)
                        with alc3: perf_id = st.text_input("Identificação da perfurante:", "perfurante lateral de coxa", key=f"ret_t4_perfid_{m_nome}")
                        with alc4: perf_cal = st.text_input("Calibre da perfurante (mm):", "3.0", key=f"ret_t4_perfcal_{m_nome}")
                        alc5, alc6 = st.columns(2)
                        with alc5: dist_cm = st.text_input("Distância (cm):", "10", key=f"ret_t4_dist_{m_nome}")
                        with alc6: referencia = st.text_input("Ponto de referência:", "trocânter maior", key=f"ret_t4_refp_{m_nome}")
                        continuidade = st.checkbox("Rede em continuidade com varizes tronculares?", key=f"ret_t4_cont_{m_nome}")
                        face_cont = ""
                        if continuidade:
                            face_cont = st.selectbox("Face da continuidade (perna):", ["lateral", "posterior", "posterolateral"], key=f"ret_t4_facecont_{m_nome}")
                        ret_texto = (
                            f"Na face lateral da {regiao} {lado}, observa-se rede reticular subdérmica proeminente, "
                            f"de calibre até {cal_max} mm, com refluxo às manobras provocativas, compatível com "
                            f"sistema venoso lateral subdérmico, em continuidade com perfurante {perf_id} de calibre "
                            f"{perf_cal} mm localizada a {dist_cm} cm do {referencia}."
                        )
                        if continuidade:
                            ret_texto += (
                                f" A rede acima descrita exibe continuidade com varizes tronculares na face "
                                f"{face_cont} de perna."
                            )
                        ret_conclusao = (
                            f"Varicosidades subdérmicas laterais (sistema venoso lateral subdérmico de Albanese) "
                            f"na {regiao} {lado}."
                        )

                    elif ret_modelo == "Malha reticular com conexão a perfurante":
                        face, regiao, lado = _campos_face_regiao_lado(m_nome, "ret_t5")
                        p1, p2 = st.columns(2)
                        with p1: perf_cal = st.text_input("Calibre da perfurante (mm):", "3.0", key=f"ret_t5_perfcal_{m_nome}")
                        with p2: dist_cm = st.text_input("Distância (cm):", "10", key=f"ret_t5_dist_{m_nome}")
                        p3, p4 = st.columns(2)
                        with p3:
                            referencia = st.selectbox("Referência de distância:", ["planta do pé", "interlinha articular do joelho"], key=f"ret_t5_refp_{m_nome}")
                        with p4:
                            direcao = st.radio("Direção do fluxo:", ["centrípeta", "centrífuga"], horizontal=True, key=f"ret_t5_dir_{m_nome}")
                        refluxo_s = st.text_input("Duração do refluxo (s):", "0.5", key=f"ret_t5_refs_{m_nome}")
                        ret_texto = (
                            f"Rede reticular subdérmica apresentando comunicação com veia perfurante de calibre "
                            f"{perf_cal} mm, localizada na face {face} da {regiao} {lado}, a {dist_cm} cm da "
                            f"{referencia}, com fluxo de direção {direcao} e refluxo de {refluxo_s} segundos à "
                            f"manobra de compressão."
                        )
                        ret_conclusao = f"Veias reticulares associadas a veia perfurante identificada na face {face} da {regiao} {lado}."

                    elif ret_modelo == "Malha reticular com conexão a eixo safeno / tributária safena":
                        face, regiao, lado = _campos_face_regiao_lado(m_nome, "ret_t6")
                        tributaria = st.selectbox(
                            "Tributária de origem:",
                            ["safena magna", "safena parva", "acessória anterior da coxa"],
                            key=f"ret_t6_trib_{m_nome}"
                        )
                        s1, s2 = st.columns(2)
                        with s1: calibre = st.text_input("Calibre da tributária (mm):", "3.0", key=f"ret_t6_cal_{m_nome}")
                        with s2: refluxo_s = st.text_input("Duração do refluxo (s):", "0.5", key=f"ret_t6_refs_{m_nome}")
                        _trib_desc = "safena acessória anterior da coxa" if tributaria == "acessória anterior da coxa" else f"safena {tributaria.split(' ')[-1]}"
                        ret_texto = (
                            f"A rede reticular subdérmica encontra-se em continuidade com tributária da veia "
                            f"{_trib_desc}, esta apresentando calibre de {calibre} mm e refluxo de {refluxo_s} "
                            f"segundos, caracterizando origem axial para as ectasias subdérmicas descritas."
                        )
                        _territorio = "da veia safena parva" if tributaria == "safena parva" else "da veia safena magna"
                        ret_conclusao = (
                            f"Veias reticulares na face {face} da {regiao} {lado} secundárias a refluxo do "
                            f"território {_territorio}, cuja correção deve preceder o tratamento das ectasias "
                            f"subdérmicas."
                        )

                    if st.button("💾 Registrar Achado", key=f"reg_ret_{m_nome}"):
                        st.session_state["lista_reticulares_reg"][m_nome].append({
                            "modelo": ret_modelo, "texto": ret_texto, "conclusao": ret_conclusao
                        })
                        st.rerun()

                    if st.session_state["lista_reticulares_reg"][m_nome]:
                        st.markdown("**Achados registrados:**")
                        for _ri, _rreg in enumerate(st.session_state["lista_reticulares_reg"][m_nome]):
                            _rc1, _rc2 = st.columns([6, 1])
                            with _rc1:
                                st.markdown(f"`{_ri+1:02d}` **{_rreg['modelo']}**")
                            with _rc2:
                                if st.button("❌", key=f"rem_ret_{m_nome}_{_ri}"):
                                    st.session_state["lista_reticulares_reg"][m_nome].pop(_ri)
                                    st.rerun()
                        if st.button("❌ Limpar Todos os Achados", key=f"clear_ret_{m_nome}"):
                            st.session_state["lista_reticulares_reg"][m_nome] = []
                            st.rerun()

                    reticulares_coletadas = list(st.session_state["lista_reticulares_reg"][m_nome])

                # ===========================================================
                # ITEM 2 — VARIZES TRONCULARES EXTRASSAFÊNICAS
                # ===========================================================
                if opt2_extrassaf:
                    st.markdown("---")
                    st.markdown("**2 — Varizes Tronculares Extrassafênicas**")

                    if _varext_saved:
                        st.markdown(f"**{len(_varext_saved)} registro(s) de varizes extrassafênicas:**")
                        for _vei, _veitem in enumerate(_varext_saved):
                            _vec1, _vec2 = st.columns([6, 1])
                            with _vec1:
                                _ve_tipo_lbl = _veitem.get("tipo", _veitem.get("origem", "?"))
                                _ve_lbl = _ve_tipo_lbl
                                if _veitem.get("localizacao"):
                                    _ve_lbl += f" — {_veitem['localizacao']}"
                                if _veitem.get("trib_cm"):
                                    _pos = f" {_veitem['trib_pos']}" if _veitem.get("trib_pos") else ""
                                    _ve_lbl += f" ({_veitem['trib_cm']} cm{_pos} da {_veitem.get('trib_ref','')})"
                                if _veitem.get("pelvico_ponto"):
                                    _ve_lbl += f" [{_veitem['pelvico_ponto']}]"
                                st.markdown(f"• {_ve_lbl}")
                            with _vec2:
                                if st.button("❌", key=f"rem_varext_{m_nome}_{_vei}"):
                                    st.session_state["lista_varext_reg"][m_nome].pop(_vei)
                                    st.rerun()

                    st.markdown("<sub style='color: #444;'>Adicionar nova entrada:</sub>", unsafe_allow_html=True)
                    _varext_tipo = st.selectbox(
                        "Tipo:",
                        ["Tributária incompetente", "Escape pélvico"] + _VAREXT_ESPECIAIS,
                        key=f"varext_tipo_{m_nome}"
                    )
                    _varext_loc = ""
                    _varext_trib_ref = ""
                    _varext_trib_pos = ""
                    _varext_trib_cm = ""
                    _varext_pelvico_ponto = ""
                    _varext_pelvico_dados = {}
                    _varext_dados = {}

                    if _varext_tipo in _VAREXT_ESPECIAIS:
                        _ve1, _ve2 = st.columns(2)
                        with _ve1:
                            _varext_dados["calibre_mm"] = st.text_input("Calibre máximo (mm):", "", key=f"varext_esp_cal_{m_nome}")
                        with _ve2:
                            _varext_dados["refluxo_s"] = st.text_input("Duração do refluxo (s):", "", key=f"varext_esp_ref_{m_nome}")

                    if _varext_tipo == _VAREXT_CIATICA:
                        st.caption("Plexo tortuoso ao redor do nervo, entre os isquiotibiais. Se for tronco único, calibroso e "
                                   "retilíneo (sobretudo com veia femoral hipoplásica), use 'Veia ciática persistente'.")
                        _varext_dados["cranial"] = st.selectbox("Extensão cranial do refluxo:", _CIATICA_CRANIAL, key=f"varext_cia_cran_{m_nome}")
                        _varext_dados["conexoes"] = st.multiselect(
                            "Conexões distais:",
                            ["a veia poplítea", "a veia safena parva (ou sua extensão cranial)", "a veia de Giacomini",
                             "perfurante da face posterior da coxa", "a veia da fossa poplítea (Dodd)"],
                            key=f"varext_cia_con_{m_nome}"
                        )
                        _varext_dados["desague"] = st.text_input("Alimenta varizes na:", "face posterior da perna", key=f"varext_cia_des_{m_nome}")
                        _varext_dados["vsp_competente"] = st.checkbox("Reforçar no texto: VSP competente", value=False, key=f"varext_cia_vsp_{m_nome}")
                        _varext_dados["pelvico"] = _varext_dados["cranial"].startswith("Estende-se")

                    elif _varext_tipo == _VAREXT_PERSISTENTE:
                        _vp1, _vp2 = st.columns(2)
                        with _vp1:
                            _varext_dados["vf_hipoplasica"] = st.checkbox("Veia femoral hipoplásica", key=f"varext_psv_vf_{m_nome}")
                        with _vp2:
                            if _varext_dados["vf_hipoplasica"]:
                                _varext_dados["vf_calibre_mm"] = st.text_input("Calibre da veia femoral (mm):", "", key=f"varext_psv_vfcal_{m_nome}")

                    elif _varext_tipo == _VAREXT_DODD:
                        st.caption("Veia subcutânea paralela à VSP, com junção PRÓPRIA na veia poplítea (independente da JSP).")
                        _vd1, _vd2, _vd3 = st.columns(3)
                        with _vd1:
                            _varext_dados["posicao"] = st.selectbox("Trajeto em relação à VSP:", ["posterolateral", "posteromedial", "posterior"], key=f"varext_dodd_pos_{m_nome}")
                        with _vd2:
                            _varext_dados["juncao_pos"] = st.radio("Junção em relação à prega:", ["acima", "abaixo", "ao nível"], horizontal=True, key=f"varext_dodd_jpos_{m_nome}")
                        with _vd3:
                            _varext_dados["juncao_cm"] = st.text_input("Distância da prega (cm):", "", key=f"varext_dodd_jcm_{m_nome}")
                        _varext_dados["desague"] = st.text_input("Alimenta varizes na:", "face posterolateral da perna", key=f"varext_dodd_des_{m_nome}")
                        _varext_dados["vsp_competente"] = st.checkbox("Reforçar no texto: VSP competente", value=False, key=f"varext_dodd_vsp_{m_nome}")

                    elif _varext_tipo == _VAREXT_ACESS_VSP:
                        st.caption("Extrafascial, paralela à VSP, SEM junção poplítea própria — conecta-se ao tronco da VSP.")
                        _va1, _va2 = st.columns(2)
                        with _va1:
                            _varext_dados["posicao"] = st.selectbox("Trajeto em relação à VSP:", ["posterolateral", "posteromedial", "lateral"], key=f"varext_avsp_pos_{m_nome}")
                        with _va2:
                            _varext_dados["nivel_conexao"] = st.selectbox(
                                "Conecta-se à VSP no:",
                                ["fossa poplítea", "terço proximal da perna", "terço médio da perna", "terço distal da perna"],
                                index=1, key=f"varext_avsp_niv_{m_nome}"
                            )
                        _varext_dados["desague"] = st.text_input("Alimenta varizes na:", "face posterolateral da perna", key=f"varext_avsp_des_{m_nome}")

                    elif _varext_tipo == _VAREXT_GANGLIONAR:
                        _vg1, _vg2 = st.columns(2)
                        with _vg1:
                            _varext_dados["destino"] = st.selectbox("Refluxo transmitido à:", ["veia safena magna", "veia safena acessória anterior"], key=f"varext_gang_dest_{m_nome}")
                        with _vg2:
                            _varext_dados["nivel"] = st.selectbox("No:", ["terço proximal da coxa", "terço médio da coxa"], key=f"varext_gang_niv_{m_nome}")
                        _varext_dados["perfurante_intranodal"] = st.checkbox("Perfurante intranodal para a veia femoral identificada", value=True, key=f"varext_gang_perf_{m_nome}")
                        _varext_dados["pelvico_negativo"] = st.checkbox("Pontos pélvicos inguinal e perineal pesquisados e negativos", key=f"varext_gang_pelv_{m_nome}")

                    if _varext_tipo == "Tributária incompetente":
                        _varext_loc = st.text_input("Localização das varizes:", "", key=f"varext_loc_{m_nome}")
                        _vt1, _vt2, _vt3 = st.columns(3)
                        with _vt1:
                            _varext_trib_ref = st.selectbox(
                                "Referência de altura:",
                                ["Prega inguinal", "Interlinha do joelho", "Face plantar"],
                                key=f"varext_trib_ref_{m_nome}"
                            )
                        with _vt2:
                            if _varext_trib_ref == "Interlinha do joelho":
                                _varext_trib_pos = st.radio("Posição:", ["acima", "abaixo"], horizontal=True, key=f"varext_trib_pos_{m_nome}")
                            else:
                                _varext_trib_pos = ""
                                st.empty()
                        with _vt3:
                            _varext_trib_cm = st.text_input("Distância (cm):", "", key=f"varext_trib_cm_{m_nome}")

                    elif _varext_tipo == "Escape pélvico":
                        _varext_pelvico_ponto = st.selectbox(
                            "Ponto de escape:",
                            [
                                "Ponto P — perineal",
                                "Ponto I — inguinal",
                                "Ponto O — obturador",
                                "Ponto G superior — glúteo supra-piriforme",
                                "Ponto G inferior — glúteo infra-piriforme",
                                "Inguinal — masculino (pampiniforme)",
                                "Perineal — masculino (escrotal posterior)",
                                "Negativa (sem pontos de escape pélvicos identificados)",
                            ],
                            key=f"varext_pelvico_ponto_{m_nome}"
                        )
                        if "Ponto I" in _varext_pelvico_ponto:
                            _varext_pelvico_dados["drenagem_i"] = st.radio(
                                "Drena para:",
                                ["veia safena magna", "veia pudenda externa superficial"],
                                horizontal=True, key=f"varext_pi_dren_{m_nome}"
                            )
                        elif "Ponto G inferior" in _varext_pelvico_ponto:
                            _varext_pelvico_dados["drenagem_g_inf"] = st.radio(
                                "Alimenta varizes do território da:",
                                ["veia safena parva", "poplíteo"],
                                horizontal=True, key=f"varext_gi_dren_{m_nome}"
                            )

                    if st.button("💾 Salvar Varizes Extrassafênicas", key=f"save_varext_{m_nome}"):
                        st.session_state["lista_varext_reg"][m_nome].append({
                            "tipo": _varext_tipo,
                            "localizacao": _varext_loc,
                            "trib_ref": _varext_trib_ref,
                            "trib_pos": _varext_trib_pos,
                            "trib_cm": _varext_trib_cm,
                            "pelvico_ponto": _varext_pelvico_ponto,
                            "pelvico_dados": _varext_pelvico_dados,
                            "dados": _varext_dados,
                        })
                        st.rerun()

                    varizes_extrassaf_dados = {"lista": _varext_saved}

                varic_dados["opt1_reticulares"] = opt1_reticulares
                varic_dados["opt2_extrassaf"] = opt2_extrassaf
                varic_dados["reticulares_lista"] = reticulares_coletadas

            # Calibre das varizes em relação ao limiar de 3 mm (CEAP C2 / protocolo Hapvida)
            st.markdown("**Calibre das veias varicosas (limiar de "
                        f"{LIMIARES['variz_mm']:g} mm):**".replace(".", ","))
            _lbl_cal_var = "Maior calibre das veias varicosas (mm)"
            varic_dados["calibre_max_mm"] = st.text_input(
                _lbl_cal_var, "", key=f"var_calibre_max_{m_nome}",
                help="Obrigatório. Se não houver veias varicosas, marque a opção abaixo. Gera no laudo a frase de calibre "
                     "superior/inferior a 3 mm."
            )
            varic_dados["sem_varizes"] = st.checkbox(
                "Ausência de veias varicosas neste membro", key=f"var_ausentes_{m_nome}"
            )

            st.markdown("---")

            # 2.5 TROMBOFLEBITE SUPERFICIAL
            st.markdown("#### 2.5 Tromboflebite Superficial")
            incluir_tromboflebite = st.toggle("Identificada tromboflebite superficial?", key=f"tromboflebite_tog_{m_nome}")
            tromboflebite_dados = None
            if incluir_tromboflebite:
                _TF_SEGS_VSM = [
                    "Terço proximal da coxa", "Terço médio da coxa", "Terço distal da coxa",
                    "Terço proximal da perna", "Terço médio da perna", "Terço distal da perna",
                ]
                _TF_SEGS_VSP = [
                    "Coxa", "Terço proximal da perna", "Terço médio da perna", "Terço distal da perna",
                ]
                _tf_veias = st.multiselect(
                    "Veia(s) acometida(s):",
                    ["Veia safena magna (VSM)", "Veia safena parva (VSP)", "Veia tributária não safênica", "Veia varicosa"],
                    key=f"tf_veias_{m_nome}"
                )
                tromboflebite_dados = {"veias_afetadas": _tf_veias}
                if "Veia safena magna (VSM)" in _tf_veias:
                    tromboflebite_dados["vsm_segs"] = st.multiselect(
                        "Segmentos da VSM acometidos:", _TF_SEGS_VSM, key=f"tf_vsm_segs_{m_nome}"
                    )
                if "Veia safena parva (VSP)" in _tf_veias:
                    tromboflebite_dados["vsp_segs"] = st.multiselect(
                        "Segmentos da VSP acometidos:", _TF_SEGS_VSP, key=f"tf_vsp_segs_{m_nome}"
                    )
                if "Veia tributária não safênica" in _tf_veias:
                    tromboflebite_dados["tributaria_loc"] = st.text_input(
                        "Localização da tributária acometida:", key=f"tf_trib_loc_{m_nome}"
                    )
                if "Veia varicosa" in _tf_veias:
                    tromboflebite_dados["varicosa_loc"] = st.text_input(
                        "Localização da veia varicosa acometida:", key=f"tf_varicosa_loc_{m_nome}"
                    )

            st.markdown("---")

            # 3. ACHADOS EXTRAS
            st.markdown("#### 3. Achados Extras")
            st.markdown("**Patologias de Tecidos Adjacentes:**")
            achados_multiplos = st.multiselect(
                "Selecione os achados adicionais observados:",
                ["Cisto de Baker na fossa poplítea", "Edema intersticial subcutâneo"],
                default=[],
                key=f"achados_adi_multi_{m_nome}"
            )

            cisto_medidas = {}
            if "Cisto de Baker na fossa poplítea" in achados_multiplos:
                st.markdown("<sub style='color: #444;'>Dimensões do Cisto de Baker:</sub>", unsafe_allow_html=True)
                cc1, cc2, cc3 = st.columns(3)
                with cc1: cisto_medidas["comp"] = st.text_input("Eixo Long (mm):", "35", key=f"cb_c_{m_nome}")
                with cc2: cisto_medidas["larg"] = st.text_input("Eixo Transv (mm):", "18", key=f"cb_l_{m_nome}")
                with cc3: cisto_medidas["esp"] = st.text_input("Espessura (mm):", "12", key=f"cb_e_{m_nome}")

            dados_membros[m_nome] = {
                "svp": svp_res, "vsm_mapeamento": vsm_dados_mapeamento,
                "jsf_mm": jsf_mm, "vsm_prox_coxa": vsm_prox_coxa, "vsm_med_coxa": vsm_med_coxa, "vsm_dist_coxa": vsm_dist_coxa,
                "vsm_prox_perna": vsm_prox_perna, "vsm_med_perna": vsm_med_perna, "vsm_dist_perna": vsm_dist_perna,
                "vsp_dados_input": vsp_dados_input, "jsp_mm": jsp_mm, "vsp_crossa": vsp_crossa, "vsp_med_perna_diam": vsp_med_perna_diam, "vsp_inf_perna_diam": vsp_inf_perna_diam,
                "achados_adi_multi": achados_multiplos, "cisto_medidas": cisto_medidas,
                "perfurantes_lista": perfurantes_coletadas if possui_perfurantes else [],
                "varic_dados": varic_dados,
                "varizes_extrassaf_dados": varizes_extrassaf_dados,
                "tromboflebite_dados": tromboflebite_dados,
            }

st.markdown("---")

# --- AVALIAÇÃO DE LIPEDEMA (opcional, somente no mapeamento venoso) ---
dados_lipedema = None
if modo_laudo == "Mapeamento Venoso":
    dados_lipedema = lip.render_ui(membros_para_processar)
    st.markdown("---")

# --- FUNÇÃO DE CARTOGRAFIA VENOSA ---
def gerar_cartografia_venosa(m_nome, dados_m, paciente):
    import matplotlib.pyplot as plt
    import matplotlib.patches as mpatches
    from matplotlib.lines import Line2D
    import numpy as np

    KNEE_H = 38
    JSF_H  = 80
    JSP_H  = 37
    TOTAL_H = 90

    EXTENT_MAP = {
        "toda sua extensão":       0,
        "terço proximal da coxa":  66,
        "terço médio da coxa":     55,
        "terço distal da coxa":    44,
        "altura do joelho":        KNEE_H,
        "terço proximal da perna": 28,
        "terço médio da perna":    18,
        "terço distal da perna":   8,
    }

    def texto_para_altura(txt):
        for chave, h in EXTENT_MAP.items():
            if chave in txt.lower():
                return h
        return 0

    def calc_altura(ref, pos, cm_str):
        try:
            cm = float(str(cm_str).replace(",", ".").strip() or "0")
        except (ValueError, TypeError):
            cm = 0.0
        ref = str(ref)
        pos = str(pos).lower()
        if "Plantar" in ref:
            return cm
        if "JSF" in ref or "Safenofemoral" in ref:
            return JSF_H - cm
        if "Joelho" in ref:
            return (KNEE_H + cm) if "acima" in pos else (KNEE_H - cm)
        return cm

    # ---- silhueta ----
    SIL_Y  = np.array([0,  6,  16,  26,  38,  50,  62,  73,  82])
    SIL_XR = np.array([2.0, 2.3, 2.7, 2.9, 2.3, 3.1, 3.5, 3.3, 2.6])
    SIL_XL = np.array([-2.0,-2.3,-2.6,-2.8,-2.2,-2.7,-3.1,-2.9,-2.3])

    def draw_silhueta(ax):
        xs_f = np.concatenate([SIL_XR, SIL_XL[::-1]])
        ys_f = np.concatenate([SIL_Y, SIL_Y[::-1]])
        ax.fill(xs_f, ys_f, color='#EFD9C6', alpha=0.55, zorder=1)
        ax.plot(SIL_XR, SIL_Y, color='#C49A7A', lw=1.5, zorder=2)
        ax.plot(SIL_XL, SIL_Y, color='#C49A7A', lw=1.5, zorder=2)
        # pé
        ax.fill([-2.0, 2.0, 3.2, -0.5], [0, 0, -3, -3],
                color='#EFD9C6', alpha=0.55, zorder=1)
        ax.plot([-2.0, -0.5, 3.2, 2.0], [0, -3, -3, 0],
                color='#C49A7A', lw=1.5, zorder=2)

    # ---- figura ----
    fig, (ax_med, ax_post) = plt.subplots(1, 2, figsize=(11, 15))
    fig.patch.set_facecolor('#F8F9FA')

    for ax in (ax_med, ax_post):
        ax.set_facecolor('#F8F9FA')
        ax.set_xlim(-7, 7)
        ax.set_ylim(-6, TOTAL_H + 6)
        ax.set_aspect('equal', adjustable='box')
        ax.axis('off')
        draw_silhueta(ax)
        # linha do joelho
        ax.plot([-3.5, 3.5], [KNEE_H, KNEE_H], color='#AAAAAA',
                lw=0.9, ls='--', zorder=3, alpha=0.8)
        ax.text(4.1, KNEE_H, "Joelho", fontsize=7, va='center', color='#888888')
        # régua
        for h in range(0, 85, 10):
            ax.plot([-6.1, -5.7], [h, h], color='#CCCCCC', lw=0.7, zorder=3)
            ax.text(-6.5, h, f"{h}", fontsize=5.5, va='center',
                    ha='right', color='#AAAAAA')
        ax.text(-6.5, -4, "cm", fontsize=5.5, ha='right', color='#AAAAAA')

    # ---- VSM ----
    VSM_X = -0.8
    vsm = dados_m["vsm_mapeamento"]
    vsm_status_geral = vsm.get("status_geral", "")

    if "Ausente" in vsm_status_geral:
        ax_med.plot([VSM_X, VSM_X], [0, JSF_H], color='#BBBBBB',
                    lw=3, ls=':', zorder=5, alpha=0.7)
        ax_med.text(VSM_X + 0.3, 40, "VSM\nAusente", fontsize=8,
                    va='center', color='#AAAAAA', style='italic')
    else:
        jsf_incomp = vsm.get("jsf_status", "") == "Incompetente"
        valvulas   = vsm.get("jsf_valvulas", "")
        det        = vsm.get("jsf_detalhes_input", {})

        regioes_incomp = []

        if jsf_incomp:
            if "Terminal e Pré-terminal" in valvulas:
                y_base = texto_para_altura(det.get("extensao_refluxo", "toda sua extensão"))
                regioes_incomp.append((JSF_H, y_base))
            elif "Apenas a Válvula Pré-terminal" in valvulas:
                try:
                    cm_j = float(str(det.get("cm_ponto_j","10") or "10").replace(",","."))
                except ValueError:
                    cm_j = 10.0
                regioes_incomp.append((JSF_H, JSF_H - cm_j))
            elif "Apenas a Válvula Terminal" in valvulas:
                if "Acessória Anterior" not in det.get("destino_terminal",""):
                    regioes_incomp.append((JSF_H, JSF_H - 4))

        for seg in vsm.get("segmentos_lista", []):
            yt = calc_altura(seg.get("prox_ref",""), seg.get("prox_pos",""), seg.get("prox_cm","0"))
            yb = calc_altura(seg.get("dist_ref",""), seg.get("dist_pos",""), seg.get("dist_cm","0"))
            if seg.get("desague") == "Região maleolar":
                yb = 0
            regioes_incomp.append((max(yt, yb), min(yt, yb)))

        def is_incomp(y):
            return any(yb <= y <= yt for yt, yb in regioes_incomp)

        ys_vsm = np.linspace(0, JSF_H, 400)
        prev_y    = ys_vsm[0]
        prev_incomp = is_incomp(prev_y)
        for cur_y in ys_vsm[1:]:
            cur_incomp = is_incomp(cur_y)
            if cur_incomp != prev_incomp:
                cor = '#C0392B' if prev_incomp else '#1565C0'
                ax_med.plot([VSM_X, VSM_X], [prev_y, cur_y],
                            color=cor, lw=4, solid_capstyle='round', zorder=5)
                prev_y = cur_y
                prev_incomp = cur_incomp
        cor = '#C0392B' if prev_incomp else '#1565C0'
        ax_med.plot([VSM_X, VSM_X], [prev_y, JSF_H],
                    color=cor, lw=4, solid_capstyle='round', zorder=5)

        # setas de refluxo
        for yt, yb in regioes_incomp:
            if yt - yb > 6:
                mid = (yt + yb) / 2
                ax_med.annotate('', xy=(VSM_X + 0.7, mid - 5),
                                xytext=(VSM_X + 0.7, mid + 5),
                                arrowprops=dict(arrowstyle='->', color='#C0392B',
                                                lw=1.5, mutation_scale=13))

        # rótulo VSM
        ax_med.text(VSM_X - 0.35, 45, "VSM", fontsize=8.5, ha='right',
                    va='center', color='#1A1A2E', fontweight='bold', rotation=90)

        # junção JSF
        jsf_cor = '#C0392B' if jsf_incomp else '#1565C0'
        ax_med.scatter([VSM_X], [JSF_H], s=160, color=jsf_cor,
                       marker='D', zorder=10, edgecolors='white', linewidths=0.8)
        ax_med.text(VSM_X + 0.4, JSF_H,
                    f"JSF ({'INC' if jsf_incomp else 'COMP'})",
                    fontsize=7.5, va='center', color=jsf_cor, fontweight='bold')

        # diâmetros VSM
        DIAM_VSM = [
            (JSF_H,        dados_m.get("jsf_mm",""),        8.0),
            (66,           dados_m.get("vsm_prox_coxa",""), 6.0),
            (55,           dados_m.get("vsm_med_coxa",""),  6.0),
            (44,           dados_m.get("vsm_dist_coxa",""), 6.0),
            (KNEE_H - 10,  dados_m.get("vsm_prox_perna",""),6.0),
            (KNEE_H - 20,  dados_m.get("vsm_med_perna",""), 6.0),
            (KNEE_H - 30,  dados_m.get("vsm_dist_perna",""),6.0),
        ]
        for y_d, val, limiar in DIAM_VSM:
            if val and str(val).strip():
                try:
                    cor_d = '#922B21' if float(str(val).replace(",",".")) > limiar else '#2C3E50'
                    ax_med.plot([VSM_X - 0.3, VSM_X + 0.3], [y_d, y_d],
                                color=cor_d, lw=1.3, zorder=6)
                    ax_med.text(VSM_X - 0.45, y_d, f"{val}mm",
                                fontsize=6, ha='right', va='center', color=cor_d)
                except ValueError:
                    pass

    # ---- VSP ----
    VSP_X = 0.0
    vsp_d    = dados_m["vsp_dados_input"]
    vsp_temp = vsp_d.get("template", "")

    if "Ausente" in vsp_temp:
        ax_post.plot([VSP_X, VSP_X], [0, JSP_H], color='#BBBBBB',
                     lw=3, ls=':', zorder=5, alpha=0.7)
        ax_post.text(VSP_X + 0.4, JSP_H / 2, "VSP\nAusente", fontsize=8,
                     va='center', color='#AAAAAA', style='italic')
    else:
        vsp_incomp = "JSP Incompetente" in vsp_temp
        _giac_c    = vsp_d.get("giacomini")
        giacomini  = "extensão cranial" in vsp_temp or bool(_giac_c)
        jsp_cor    = '#C0392B' if vsp_incomp else '#1565C0'

        # extensão cranial / Giacomini
        if giacomini:
            ax_post.plot([VSP_X, VSP_X], [JSP_H, JSP_H + 17],
                         color='#C0392B' if (_giac_c or {}).get("refluxo") else '#8E44AD',
                         lw=2.5, ls='--', zorder=5)
            ax_post.text(VSP_X + 0.4, JSP_H + 8, "Giacomini",
                         fontsize=7, va='center', color='#8E44AD')

        ax_post.plot([VSP_X, VSP_X], [0, JSP_H],
                     color=jsp_cor, lw=4, solid_capstyle='round', zorder=5)
        ax_post.scatter([VSP_X], [JSP_H], s=160, color=jsp_cor,
                        marker='D', zorder=10, edgecolors='white', linewidths=0.8)
        ax_post.text(VSP_X + 0.4, JSP_H,
                     f"JSP ({'INC' if vsp_incomp else 'COMP'})",
                     fontsize=7.5, va='center', color=jsp_cor, fontweight='bold')

        if vsp_incomp:
            ax_post.annotate('', xy=(VSP_X + 0.7, 10),
                             xytext=(VSP_X + 0.7, 22),
                             arrowprops=dict(arrowstyle='->', color='#C0392B',
                                             lw=1.5, mutation_scale=13))

        ax_post.text(VSP_X - 0.35, 18, "VSP", fontsize=8.5, ha='right',
                     va='center', color='#1A1A2E', fontweight='bold', rotation=90)

        DIAM_VSP = [
            (JSP_H,        dados_m.get("jsp_mm","")          ),
            (JSP_H - 5,    dados_m.get("vsp_crossa","")      ),
            (KNEE_H - 20,  dados_m.get("vsp_med_perna_diam","")),
        ]
        for y_d, val in DIAM_VSP:
            if val and str(val).strip():
                ax_post.plot([VSP_X - 0.3, VSP_X + 0.3], [y_d, y_d],
                             color='#2C3E50', lw=1.3, zorder=6)
                ax_post.text(VSP_X - 0.45, y_d, f"{val}mm",
                             fontsize=6, ha='right', va='center', color='#2C3E50')

    # ---- perfurantes ----
    COR_PF = '#E67E22'
    for perf in dados_m.get("perfurantes_lista", []):
        y_pf = calc_altura(
            perf.get("ref_ponto","Face Plantar"),
            perf.get("posicao_joelho","Abaixo").lower(),
            perf.get("altura_cm","0")
        )
        y_pf = max(2.0, min(float(y_pf), JSF_H - 2))
        ax_med.plot([-2.5, VSM_X], [y_pf, y_pf], color=COR_PF, lw=2, zorder=7)
        ax_med.scatter([VSM_X], [y_pf], s=70, color=COR_PF, marker='o',
                       zorder=8, edgecolors='white', linewidths=0.8)
        diam_pf = perf.get("diametro_mm","")
        face_pf = perf.get("face","PF")
        lbl_pf  = (face_pf[:3] if face_pf else "PF")
        try:
            if diam_pf:
                lbl_pf += f" {diam_pf}mm"
                if float(str(diam_pf).replace(",",".")) > 3.5:
                    lbl_pf += " ⚠"
        except ValueError:
            pass
        ax_med.text(-2.7, y_pf, lbl_pf, fontsize=6.5,
                    ha='right', va='center', color=COR_PF)

    # ---- SVP badge ----
    svp = dados_m.get("svp", {})
    if svp.get("status") == "Anormal":
        tipo_svp  = svp.get("tipo","Alteração")
        veias_svp = svp.get("veias",[])
        txt_svp   = f"SVP: {tipo_svp}"
        if veias_svp:
            txt_svp += "\n" + "\n".join(f"• {v}" for v in veias_svp[:3])
        for ax in (ax_med, ax_post):
            ax.text(0, JSF_H + 5.5, txt_svp, fontsize=6.5, ha='center',
                    va='bottom', color='#7B241C', fontweight='bold',
                    bbox=dict(boxstyle='round,pad=0.4', facecolor='#FADBD8',
                              edgecolor='#E74C3C', alpha=0.9, lw=1.5), zorder=15)

    # ---- escape pélvico (novo formato) ----
    _ved_cart = dados_m.get("varizes_extrassaf_dados", {})
    _tem_pelvico_cart = any(
        _vi.get("tipo") == "Escape pélvico" and "Negativa" not in _vi.get("pelvico_ponto", "")
        for _vi in _ved_cart.get("lista", [])
    )
    if _tem_pelvico_cart:
        ax_med.text(0, JSF_H + 0.5, "Escape Pélvico", fontsize=7, ha='center',
                    color='#566573',
                    bbox=dict(boxstyle='round,pad=0.3', facecolor='#EBF5FB',
                              edgecolor='#566573', alpha=0.8, lw=1))

    # ---- varicosidades (badge) ----
    vd = dados_m.get("varic_dados", {})
    if vd.get("possui"):
        tipos_var = []
        if vd.get("reticulares_lista"):     tipos_var.append(f"Malhas reticulares ({len(vd['reticulares_lista'])})")
        if vd.get("opt2_extrassaf"):        tipos_var.append("Varizes extrassafênicas")
        if tipos_var:
            ax_med.text(-5.5, 6, "Varicosidades:\n" + ", ".join(tipos_var),
                        fontsize=6, ha='left', va='bottom', color='#784212',
                        bbox=dict(boxstyle='round,pad=0.4', facecolor='#FEF9E7',
                                  edgecolor='#D4AC0D', alpha=0.9, lw=1))

    # ---- títulos e legenda ----
    ax_med.set_title("Vista Medial\nVeia Safena Magna (VSM)",
                     fontsize=10, fontweight='bold', color='#1A1A2E', pad=12)
    ax_post.set_title("Vista Posterior\nVeia Safena Parva (VSP)",
                      fontsize=10, fontweight='bold', color='#1A1A2E', pad=12)

    legenda = [
        Line2D([0],[0], color='#1565C0', lw=3.5,  label='Veia competente'),
        Line2D([0],[0], color='#C0392B', lw=3.5,  label='Refluxo / incompetência'),
        Line2D([0],[0], color='#BBBBBB', lw=2.5, ls=':', label='Ausente'),
        Line2D([0],[0], color='#8E44AD', lw=2.5, ls='--', label='Veia de Giacomini'),
        Line2D([0],[0], color='#E67E22', lw=2,
               marker='o', markersize=6, label='Perfurante incompetente'),
        mpatches.Patch(color='#1565C0', label='Junção competente (◆)'),
        mpatches.Patch(color='#C0392B', label='Junção incompetente (◆)'),
    ]
    fig.legend(handles=legenda, loc='lower center', ncol=4,
               fontsize=7.5, framealpha=0.95, edgecolor='#CCCCCC',
               bbox_to_anchor=(0.5, 0.005))

    fig.suptitle(
        f"CARTOGRAFIA VENOSA — MEMBRO INFERIOR {m_nome}\nPaciente: {paciente}",
        fontsize=12, fontweight='bold', color='#1A1A2E', y=0.995
    )
    plt.tight_layout(rect=[0, 0.07, 1, 0.975])
    return fig



# --- FUNÇÃO DE LAUDO DE RASTREIO DE TVP ---
def construir_laudo_tvp(membros_lista, dados_m_dict):
    doc = Document()
    doc.styles['Normal'].font.name = fonte_doc
    doc.styles['Normal'].font.size = Pt(tamanho_fonte)

    def add_p(text, bold_pre=None, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=0, space_after=4, bullet=False, italic=False):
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
        _cab_esq = [
            f"NOME: {cab_nome}",
            f"Solicitante: Dr. {cab_solicitante}",
            f"Convênio: {cab_convenio}",
        ]
        _cab_dir = [
            f"Idade: {cab_idade} anos",
            f"DN: {cab_dn}",
            f"Data do exame: {cab_data_exame}",
        ]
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

    if formato_exame == "Bilateral (Laudo Único)":
        add_p("DOS MEMBROS INFERIORES", bold_pre='DUPLEX SCAN VENOSO — RASTREIO DE TVP ', space_after=12)
    else:
        add_p(f"DO MEMBRO INFERIOR {membros_lista[0]}", bold_pre='DUPLEX SCAN VENOSO — RASTREIO DE TVP ', space_after=12)

    if nome_paciente.strip():
        add_p(f" {nome_paciente}", bold_pre="Paciente:")
    add_p("TÉCNICA", space_before=12, space_after=6)
    add_p("Exame realizado com o paciente em ortostase, utilizando transdutor linear de alta frequência, com avaliação compressiva segmentar, mapeamento de fluxo em cores e análise espectral Doppler pulsado, sem limitações técnicas.", space_after=12)

    if any(dados_m_dict[m].get("tvp_pre_op") for m in membros_lista):
        add_p(
            "Exame solicitado como avaliação venosa pré-operatória em paciente assintomático. "
            "O método permite avaliar o estado do sistema venoso no momento da realização do exame, "
            "não sendo capaz de excluir a possibilidade de desenvolvimento de trombose venosa em momento "
            "posterior, inclusive no período perioperatório.",
            space_before=6, space_after=10, italic=True
        )

    conclusoes_lista_tvp = []

    _TEXTO_ALTERADO = {
        "Trombose aguda": "não compressível e pouco deformável, com obstrução do fluxo a custa de material hipoecóico intraluminal sugestivo de trombo.",
        "Trabéculas / Trombo em organização": "parcialmente compressível e deformável, apresentando traves ecogênicas intraluminais compatíveis com trombo em organização.",
        "Trombo aderido às paredes": "parcialmente compressível e deformável, apresentando material hipoecóico intraluminal (trombo) aderido às suas paredes.",
        "Recanalização completa": "de calibre reduzido e paredes espessadas, sugerindo alterações sequelares relacionadas a trombose prévia, completamente recanalizada.",
    }

    _IMPRESSAO_ALTERADO = {
        "Trombose aguda": "Sinais de trombose venosa profunda de aspecto recente na {veia}.",
        "Trabéculas / Trombo em organização": "Sinais de trombose venosa profunda antiga, com trombo em organização na {veia}.",
        "Trombo aderido às paredes": "Sinais de trombose venosa profunda parcialmente recanalizada na {veia}.",
        "Recanalização completa": "Sequela de TVP prévia recanalizada na {veia}.",
    }

    for m_nome in membros_lista:
        dm = dados_m_dict[m_nome]
        add_p("⸻", space_after=12)

        if formato_exame == "Bilateral (Laudo Único)":
            add_p(f"RELATÓRIO TÉCNICO – MEMBRO INFERIOR {m_nome}", space_after=12)
        else:
            add_p("RELATÓRIO", space_after=12)

        add_p("SISTEMA VENOSO PROFUNDO", space_after=6)

        tvp = dm.get("tvp", {})
        veias_meta = dm.get("veias_meta", [])
        tem_alteracao = False

        for veia_info in veias_meta:
            chave = veia_info["chave"]
            nome_laudo = veia_info["laudo"]
            normal_txt = veia_info["normal_txt"]
            dados_veia = tvp.get(chave, {"status": "Normal"})
            status = dados_veia.get("status", "Normal")

            nome_cap = nome_laudo[0].upper() + nome_laudo[1:]

            if status == "Normal":
                add_p(f"{nome_cap}: {normal_txt}")
            elif status == "Trombose aguda":
                add_p(f"{nome_cap}: {_TEXTO_ALTERADO['Trombose aguda']}")
                conclusoes_lista_tvp.append((m_nome, _IMPRESSAO_ALTERADO["Trombose aguda"].format(veia=nome_laudo)))
                tem_alteracao = True
                if dados_veia.get("refluxo"):
                    add_p("Observa-se refluxo significativo neste segmento após as manobras provocativas.")
                    conclusoes_lista_tvp.append((m_nome, f"Refluxo no segmento acometido ({nome_laudo}), possivelmente relacionado a disfunção valvar secundária à TVP."))
            elif status == "Trombose crônica":
                subtipo = dados_veia.get("subtipo", "Trabéculas / Trombo em organização")
                add_p(f"{nome_cap}: {_TEXTO_ALTERADO[subtipo]}")
                conclusoes_lista_tvp.append((m_nome, _IMPRESSAO_ALTERADO[subtipo].format(veia=nome_laudo)))
                tem_alteracao = True
                if dados_veia.get("refluxo"):
                    add_p("Observa-se refluxo significativo neste segmento após as manobras provocativas.")
                    conclusoes_lista_tvp.append((m_nome, f"Refluxo no segmento acometido ({nome_laudo}), possivelmente relacionado a disfunção valvar secundária à TVP."))

        # Sistema venoso superficial (varredura opcional)
        _tvp_sup = dm.get("tvp_sup")
        if _tvp_sup is not None:
            add_p("SISTEMA VENOSO SUPERFICIAL", space_before=10, space_after=4)
            if _tvp_sup.get("status") == "Pérvio (sem alterações)":
                add_p("Sistema venoso superficial pérvio, sem sinais de tromboflebite ao método.")
            else:
                _sv_veias = _tvp_sup.get("veias_afetadas", [])
                if "Veia safena magna (VSM)" in _sv_veias:
                    _sv_segs_vsm = _tvp_sup.get("vsm_segs", [])
                    if _sv_segs_vsm:
                        _sv_segs_txt = ", ".join(s.lower() for s in _sv_segs_vsm)
                        add_p(
                            f"Identificados sinais de tromboflebite superficial no tronco da veia safena magna "
                            f"nos seguintes segmentos: {_sv_segs_txt}. Observa-se espessamento parietal com "
                            "material hipoecóico intraluminal e dor à compressão seletiva nos segmentos afetados."
                        )
                        conclusoes_lista_tvp.append((m_nome, f"Sinais de tromboflebite superficial na veia safena magna ({_sv_segs_txt})."))
                if "Veia safena parva (VSP)" in _sv_veias:
                    _sv_segs_vsp = _tvp_sup.get("vsp_segs", [])
                    if _sv_segs_vsp:
                        _sv_segs_txt_vsp = ", ".join(s.lower() for s in _sv_segs_vsp)
                        add_p(
                            f"Identificados sinais de tromboflebite superficial no tronco da veia safena parva "
                            f"nos seguintes segmentos: {_sv_segs_txt_vsp}. Observa-se espessamento parietal com "
                            "material hipoecóico intraluminal e dor à compressão seletiva nos segmentos afetados."
                        )
                        conclusoes_lista_tvp.append((m_nome, f"Sinais de tromboflebite superficial na veia safena parva ({_sv_segs_txt_vsp})."))
                if "Veia tributária não safênica" in _sv_veias:
                    _sv_trib = _tvp_sup.get("tributaria_loc", "")
                    _sv_trib_txt = f" em {_sv_trib}" if _sv_trib else ""
                    add_p(
                        f"Identificados sinais de tromboflebite superficial em veia tributária não safênica{_sv_trib_txt}. "
                        "Observa-se espessamento parietal com material hipoecóico intraluminal e dor à compressão seletiva no segmento afetado."
                    )
                    conclusoes_lista_tvp.append((m_nome, f"Sinais de tromboflebite superficial em veia tributária não safênica{_sv_trib_txt}."))

    # IMPRESSÃO DIAGNÓSTICA
    if quebrar_pagina_diag:
        doc.add_page_break()
    add_p("⸻", space_after=12)
    add_p("IMPRESSÃO DIAGNÓSTICA", space_after=6)

    if not conclusoes_lista_tvp:
        add_p("Ausência de trombose venosa profunda no momento.", bullet=True)
    else:
        vistas = set()
        for m_origem, c_txt in conclusoes_lista_tvp:
            chave_unica = (m_origem, c_txt)
            if chave_unica not in vistas:
                vistas.add(chave_unica)
                prefixo = f"[{m_origem}] " if formato_exame == "Bilateral (Laudo Único)" else ""
                add_p(f"{prefixo}{c_txt}", bullet=True)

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
        r_rod = p_rod.add_run(f"Laudo gerado com suporte do sistema de mapeamento venoso: {rodape_url.strip()}")
        r_rod.italic = True
        r_rod.font.size = Pt(max(tamanho_fonte - 2, 8))

    return doc

# --- FUNÇÃO DE MONTAGEM E CONSTRUÇÃO DO DOCUMENTO WORD ---
def construir_laudo_word(membros_lista, dados_m_dict):
    doc = Document()
    doc.styles['Normal'].font.name = fonte_doc
    doc.styles['Normal'].font.size = Pt(tamanho_fonte)
    
    def add_p(text, bold_pre=None, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=0, space_after=4, bullet=False, italic=False):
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
        _cab_esq = [
            f"NOME: {cab_nome}",
            f"Solicitante: Dr. {cab_solicitante}",
            f"Convênio: {cab_convenio}",
        ]
        _cab_dir = [
            f"Idade: {cab_idade} anos",
            f"DN: {cab_dn}",
            f"Data do exame: {cab_data_exame}",
        ]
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

    if formato_exame == "Bilateral (Laudo Único)":
        add_p("DOS MEMBROS INFERIORES", bold_pre='DUPLEX SCAN VENOSO ', space_after=12)
    else:
        add_p(f"DO MEMBRO INFERIOR {membros_lista[0]}", bold_pre='DUPLEX SCAN VENOSO ', space_after=12)

    if nome_paciente.strip():
        add_p(f" {nome_paciente}", bold_pre="Paciente:")
    add_p("TÉCNICA", space_before=12, space_after=6)
    add_p("Exame realizado com o paciente em ortostase, utilizando transdutor linear de alta frequência, com avaliação compressiva segmentar, mapeamento de fluxo em cores e análise espectral Doppler pulsado, sem limitações técnicas.", space_after=12)
    if dados_lipedema:
        add_p(lip.tecnica(dados_lipedema), space_after=12)
    
    conclusoes_lista = []
    _OBS_PELVICA = (
        "Sugere-se complementação com ultrassonografia transvaginal ou transabdominal "
        "dirigida ao território utero-ovariano / angiotomografia ou angiorressonância de "
        "pelve e abdome para caracterização do nível de refluxo e exclusão de causa obstrutiva "
        "(síndrome de May-Thurner, compressão da veia renal esquerda), cuja definição tem "
        "implicação terapêutica direta."
    )

    for m_nome in membros_lista:
        dm = dados_m_dict[m_nome]
        add_p("⸻", space_after=12)
        
        if formato_exame == "Bilateral (Laudo Único)":
            add_p(f"RELATÓRIO TÉCNICO – MEMBRO INFERIOR {m_nome}", space_after=12)
        else: add_p("RELATÓRIO", space_after=12)
            
        # 1. SVP
        add_p("SISTEMA VENOSO PROFUNDO", space_after=6)
        if dm["svp"]["status"] == "Normal":
            add_p("As veias femoral comum, femoral, poplítea, tibiais posteriores e fibulares apresentam-se pérvias, compressíveis, com fluxo fásico com a respiração e competentes, sem sinais de refluxo patológico ou trombose.")
            conclusoes_lista.append((m_nome, _AUSENCIA_TVP))
        else:
            _svp_tipo = dm["svp"].get("tipo", "Alteração")
            _svp_veias = dm["svp"].get("veias", [])
            _veias_str = ", ".join(_svp_veias) if _svp_veias else "veias não especificadas"
            if _svp_tipo == "Refluxo":
                _VFC_POP = {"Veia Femoral Comum (VFC)", "Veia Poplítea (V POP)"}
                _sel = set(_svp_veias)
                _vv_1s  = sorted(_sel & _VFC_POP)
                _vv_05s = sorted(_sel - _VFC_POP)
                _partes_txt = []
                if _vv_1s:  _partes_txt.append(f"{', '.join(_vv_1s)} (refluxo > {LIMIARES['refluxo_profundo_s']} s)")
                if _vv_05s: _partes_txt.append(f"{', '.join(_vv_05s)} (refluxo > {LIMIARES['refluxo_profundo_distal_s']} s)")
                add_p(
                    f"Identificado refluxo venoso profundo patológico em: {'; '.join(_partes_txt)}. "
                    f"As veias acometidas encontram-se pérvias com fluxo retrógrado patológico ao teste de compressão-descompressão.",
                    space_before=4
                )
                conclusoes_lista.append((m_nome, f"Refluxo venoso profundo em {_veias_str}."))
            else:
                add_p(f"Sinais de trombose venosa profunda (TVP) nas seguintes veias: {_veias_str}.")
                conclusoes_lista.append((m_nome, f"Sinais de TVP em {_veias_str}."))

        # 2. SVS - VEIA SAFENA MAGNA (VSM)
        add_p("SISTEMA VENOSO SUPERFICIAL", space_before=12, space_after=6)
        vm = dm["vsm_mapeamento"]
        
        if "Ausente" in vm["status_geral"]:
            add_p(f"Veia safena magna ausente ({vm['status_geral']}).")
        else:
            if vm["jsf_status"] == "Competente":
                add_p("A junção safenofemoral apresenta-se competente, sem evidências de refluxo valvar patológico.")
                if not vm.get("tronco_refluxo", False) and not vm.get("hipoplasia"):
                    add_p("A veia safena magna apresenta-se pérvia e competente, sem sinais de refluxo ao longo de seu trajeto.")
            else:
                v_padrao = vm["jsf_valvulas"]
                det = vm.get("jsf_detalhes_input", {})
                
                if "Terminal e Pré-terminal" in v_padrao:
                    ref_dist = det.get("ponto_ref_dist", "Interlinha do Joelho")
                    dist_d = det.get("dist_fim", "0")
                    pos_joelho_dist = det.get("posicao_joelho_dist", "")
                    termo_dist = f"a {dist_d} cm {pos_joelho_dist.lower()} da interlinha do joelho" if "Interlinha" in ref_dist and dist_d != "0" else "na altura da interlinha do joelho" if "Interlinha" in ref_dist else f"a {dist_d} cm de distância da {ref_dist}"
                    extensao_txt = det.get("extensao_refluxo", "toda sua extensão")
                    
                    add_p(f"Refluxo originado de incompetência das válvulas pré-terminal e terminal da junção safenofemoral, com escape para a veia safena magna, que segue incompetente até {extensao_txt}. O refluxo apresenta deságue para {det.get('desague_tipo','tributárias epifasciais varicosas')} localizado {termo_dist}.")
                    if extensao_txt != "toda sua extensão":
                        add_p("O restante do trajeto da veia safena magna segue competente.")
                        conclusoes_lista.append((m_nome, "Insuficiência segmentar da veia safena magna com escape do refluxo a partir de junção safenofemoral incompetente."))
                    else:
                        conclusoes_lista.append((m_nome, "Insuficiência da veia safena magna por incompetência da junção safenofemoral."))
                
                elif "Apenas a Válvula Pré-terminal" in v_padrao:
                    add_p(f"Refluxo originado de incompetência da válvula pré-terminal da junção safenofemoral, com escape de refluxo proveniente de tributária para o segmento proximal da veia safena magna que segue incompetente até cerca de {det.get('cm_ponto_j','__')} cm da junção/ponto J, onde ocorre drenagem para {det.get('tipo_drenagem','tributárias epifasciais varicosas')} formando complexos varicosos na face medial da coxa em {det.get('terco_coxa','terço médio')}.")
                    conclusoes_lista.append((m_nome, "Insuficiência proximal da veia safena magna por incompetência da junção safenofemoral, associada a varizes calibrosas mediais na coxa."))
                
                elif "Apenas a Válvula Terminal" in v_padrao:
                    dest_term = det.get("destino_terminal", "")
                    if "Acessória Anterior" in dest_term:
                        add_p(f"Refluxo originado de incompetência da válvula terminal da junção safenofemoral com escape para o segmento proximal da veia safena acessória anterior e deságue em veias epifasciais varicosas na face {det.get('vsaa_desague','anterolateral da coxa')}. Há extensão dos trajetos varicosos até a face {det.get('vsaa_extensao','lateral do joelho')}. A veia safena magna segue competente.")
                        conclusoes_lista.append((m_nome, "Varizes anterolaterais na coxa originárias da veia safena acessória anterior por insuficiência da válvula terminal da JSF."))
                    else:
                        add_p(f"Refluxo originado de incompetência da válvula terminal da junção safenofemoral fluindo para tributárias não safênicas na {det.get('tributarias_tipo','coxa')}. A veia safena magna segue pérvia e competente com calibre preservado.")
                        conclusoes_lista.append((m_nome, "Varizes proximais na coxa, originárias da junção safenofemoral incompetente por falha da válvula terminal."))

            if vm["tronco_refluxo"] and vm.get("segmentos_lista"):
                def _fmt_ref_doc(ref, pos, cm):
                    if ref == "Interlinha do Joelho":
                        return f"{cm} cm {pos} da interlinha do joelho"
                    return f"{cm} cm da {ref}"
                for reg in vm["segmentos_lista"]:
                    origem = reg.get("origem", "")
                    desague = reg.get("desague", "")
                    origem_txt = f" com escape originado de {origem.lower()}" if origem and origem != "Insuficiência valvar isolada" else ""
                    if desague == "Região maleolar":
                        desague_txt = ", estendendo-se até a região maleolar"
                    elif desague:
                        desague_txt = f", com deságue para {desague.lower()}"
                    else:
                        desague_txt = ""
                    inicio = _fmt_ref_doc(reg["prox_ref"], reg["prox_pos"], reg["prox_cm"])
                    tem_fim = reg.get("dist_ref") and desague != "Região maleolar"
                    fim = _fmt_ref_doc(reg["dist_ref"], reg["dist_pos"], reg["dist_cm"]) if tem_fim else None
                    extensao_txt = f"com extensão de {inicio} até {fim}" if fim else f"a partir de {inicio}"
                    if reg["segmentos"]:
                        segs_txt = ", ".join(reg["segmentos"])
                        add_p(f"Identificado(s) segmento(s) incompetente(s) no tronco da veia safena magna ({segs_txt}){origem_txt}, {extensao_txt}{desague_txt}.")
                        for terco_m in reg["segmentos"]:
                            conclusoes_lista.append((m_nome, f"Insuficiência segmentar do tronco da VSM ({terco_m})."))
                    else:
                        add_p(f"Insuficiência valvar do tronco da veia safena magna{origem_txt}, {extensao_txt}{desague_txt}.")
                        if vm.get("jsf_status") == "Incompetente":
                            conclusoes_lista.append((m_nome, "Insuficiência segmentar da veia safena magna com escape do refluxo a partir de junção safenofemoral incompetente."))
                        else:
                            conclusoes_lista.append((m_nome, "Insuficiência segmentar da veia safena magna."))
                add_p("O restante do trajeto da veia safena magna segue competente.")

            if vm.get("hipoplasia"):
                _h_txt, _h_concl = _texto_hipoplasia_vsm(vm["hipoplasia"])
                add_p(_h_txt)
                conclusoes_lista.append((m_nome, _h_concl))

        # Impressão das Medidas da VSM
        if "Pérvia" in vm.get("status_geral", ""):
            medidas_vsm = [("Junção safenofemoral:", dm['jsf_mm']), ("Terço proximal da coxa:", dm['vsm_prox_coxa']), ("Terço médio da coxa:", dm['vsm_med_coxa']), ("Terço distal da coxa (joelho):", dm['vsm_dist_coxa']), ("Terço proximal da perna:", dm['vsm_prox_perna']), ("Terço médio da perna:", dm['vsm_med_perna']), ("Terço distal da perna:", dm['vsm_dist_perna'])]
            medidas_vsm_ativas = [(lbl, val) for lbl, val in medidas_vsm if str(val).strip()]
            if medidas_vsm_ativas:
                add_p("Medidas da veia safena magna:", space_before=6, space_after=4)
                for lbl, val in medidas_vsm_ativas: add_p(f" {val} mm", bold_pre=lbl, bullet=True)

        # 2.2 VEIA SAFENA PARVA (VSP)
        vsp_d = dm["vsp_dados_input"]
        vsp_status_rel = vsp_d.get("status_geral", "")

        if "Ausente (Safenectomia Total)" in vsp_status_rel:
            add_p("Veia safena parva ausente (safenectomia total prévia).")
        elif "Ausente (Safenectomia Segmentar)" in vsp_status_rel:
            add_p("Veia safena parva com ausência cirúrgica segmentar (safenectomia parcial prévia).")
        else:
            # Pérvia / Presente
            jsp_st = vsp_d.get("jsp_status", "Competente")
            _giac = vsp_d.get("giacomini")
            _giac_reflui_vsp = bool(_giac and _giac.get("refluxo") and _giac.get("destino") == "Tronco da VSP")
            if "Giacomini" in jsp_st or jsp_st == "Ausente":
                if _giac:
                    _g_txt, _g_concl = _texto_giacomini(_giac, jsp_ausente=True)
                    add_p(_g_txt)
                    if _g_concl:
                        conclusoes_lista.append((m_nome, _g_concl))
                else:
                    add_p("Junção safenopoplítea anatomicamente ausente. Observa-se extensão cranial da veia safena parva cursando no plano fascial posterior da coxa.")
                if not vsp_d.get("tronco_refluxo", False) and not _giac_reflui_vsp:
                    add_p("A veia safena parva segue pérvia e competente por toda sua extensão.")
            elif jsp_st == "Competente":
                add_p("A junção safenopoplítea apresenta-se competente, sem evidências de refluxo valvar patológico.")
                if not vsp_d.get("tronco_refluxo", False) and not _giac_reflui_vsp:
                    add_p("A veia safena parva apresenta-se pérvia e competente, sem sinais de refluxo ao longo de seu trajeto.")
            else:
                des_vsp = vsp_d.get("desague_tipo", "tributárias epifasciais varicosas")
                loc_vsp = vsp_d.get("localizacao_desague", "terço médio da perna")
                add_p(f"Junção safenopoplítea (JSP) incompetente, gerando refluxo valvar patológico na veia safena parva. O refluxo apresenta deságue para {des_vsp} na altura do/da {loc_vsp}.")
                conclusoes_lista.append((m_nome, "Insuficiência da junção safenopoplítea com refluxo na veia safena parva."))

            if _giac and not ("Giacomini" in jsp_st or jsp_st == "Ausente"):
                _g_txt, _g_concl = _texto_giacomini(_giac, jsp_ausente=False)
                add_p(_g_txt)
                if _g_concl:
                    conclusoes_lista.append((m_nome, _g_concl))

            if vsp_d.get("tronco_refluxo") and vsp_d.get("segmentos_lista"):
                def _fmt_ref_vsp_doc(ref, pos, cm):
                    cm_v = str(cm).strip()
                    if ref == "Prega poplítea":
                        if not cm_v or cm_v == "0":
                            return ("nivel", "nível da prega poplítea")
                        pos_txt = f" {pos}" if pos else ""
                        return ("dist", f"{cm_v} cm{pos_txt} da prega poplítea")
                    return ("dist", f"{cm_v} cm da {ref.lower()}" if cm_v else ref.lower())
                for reg_vsp in vsp_d["segmentos_lista"]:
                    _orig_vsp = reg_vsp.get("origem", "")
                    _des_vsp = reg_vsp.get("desague", "")
                    _orig_txt = f" com escape originado de {_orig_vsp.lower()}" if _orig_vsp and _orig_vsp != "Insuficiência valvar isolada" else ""
                    _ini_tipo, _ini_vsp = _fmt_ref_vsp_doc(reg_vsp["prox_ref"], reg_vsp["prox_pos"], reg_vsp["prox_cm"])
                    _desde = "desde o" if _ini_tipo == "nivel" else "de"
                    if _des_vsp and "maleolar" in _des_vsp.lower():
                        _ext_vsp = f"a partir de {_ini_vsp}, estendendo-se até a {_des_vsp.lower()}"
                    elif reg_vsp.get("dist_ref"):
                        _, _fim_vsp = _fmt_ref_vsp_doc(reg_vsp["dist_ref"], reg_vsp["dist_pos"], reg_vsp["dist_cm"])
                        _ext_vsp = f"{_desde} {_ini_vsp} até {_fim_vsp}"
                    else:
                        _ext_vsp = f"a partir de {_ini_vsp}"
                    add_p(f"Identificado segmento incompetente no tronco da veia safena parva{_orig_txt}, com extensão {_ext_vsp}, com deságue para {_des_vsp.lower() if _des_vsp else 'tributárias epifasciais'}.")
                    if vsp_d.get("jsp_status") == "Incompetente":
                        conclusoes_lista.append((m_nome, "Insuficiência segmentar da veia safena parva com escape do refluxo a partir de junção safenopoplítea incompetente."))
                    else:
                        conclusoes_lista.append((m_nome, "Insuficiência segmentar da veia safena parva."))
                add_p("O restante do trajeto da veia safena parva segue competente.")

        # Impressão das Medidas da VSP
        if "Ausente" not in vsp_status_rel:
            _lbl_jsp = "Extensão de coxa:" if vsp_d.get("jsp_status") == "Ausente" else "Junção safenopoplítea:"
            medidas_vsp = [
                (_lbl_jsp, dm['jsp_mm']),
                ("Crossa da safena parva:", dm['vsp_crossa']),
                ("Terço médio da perna:", dm['vsp_med_perna_diam']),
                ("Terço inferior da perna:", dm.get('vsp_inf_perna_diam', ''))
            ]
            medidas_vsp_ativas = [(lbl, val) for lbl, val in medidas_vsp if str(val).strip()]
            if medidas_vsp_ativas:
                add_p("Medidas da veia safena parva:", space_before=4, space_after=4)
                for lbl, val in medidas_vsp_ativas: add_p(f" {val} mm", bold_pre=lbl, bullet=True)

            # Distância da JSP à prega poplítea (Consenso SBACV-SP/CBR)
            _jsp_cm = str(vsp_d.get("jsp_prega_cm", "")).strip()
            _jsp_pos = vsp_d.get("jsp_prega_pos", "acima")
            if vsp_d.get("jsp_status") != "Ausente":
                if _jsp_pos == "ao nível":
                    add_p("Junção safenopoplítea situada ao nível da prega poplítea.", space_before=4)
                elif _jsp_cm:
                    add_p(f"Junção safenopoplítea situada a {_jsp_cm} cm {_jsp_pos} da prega poplítea.", space_before=4)

        # 2.3 VEIAS PERFURANTES INCOMPETENTES
        if dm["perfurantes_lista"]:
            for p_dados in dm["perfurantes_lista"]:
                r_reg = p_dados["regiao"]
                r_face = p_dados["face"]
                r_ref = p_dados["ref_ponto"]
                r_alt = p_dados["altura_cm"]
                r_pos = p_dados["posicao_joelho"]
                r_class = p_dados.get("class_perf", "incompetente")
                r_diam = p_dados.get("diametro_mm", "")
                r_dur = p_dados.get("fluxo_dur_s", "")
                r_dir = p_dados.get("fluxo_dir", "Para fora (outward)")

                if "Interlinha" in r_ref:
                    txt_ref_perf = f"{r_pos.lower()} da interlinha do joelho"
                else:
                    txt_ref_perf = "da face plantar"

                txt_diam = f", com diâmetro de {r_diam} mm no nível da fáscia" if r_diam else ""
                if r_dir == "Bidirecional":
                    txt_fluxo = ", exibindo fluxo bidirecional transfascial"
                else:
                    txt_fluxo = f", com fluxo de saída de duração de {r_dur} s" if r_dur else ""
                txt_tronc = ", associada a veias tronculares varicosas" if p_dados.get("tronculares") else ""

                add_p(
                    f"Identificada veia perfurante {r_class} na {r_reg.lower()}, face {r_face.lower()}"
                    f"{txt_diam}, situada a {r_alt} cm {txt_ref_perf}{txt_fluxo}{txt_tronc}.",
                    bullet=True
                )
                if r_class == "patológica":
                    conclusoes_lista.append((m_nome, f"Veia perfurante patológica (ESVS 2022) na {r_reg.lower()} (face {r_face.lower()})."))
                elif r_class == "fluxo bidirecional":
                    conclusoes_lista.append((m_nome, f"Veia perfurante com fluxo bidirecional na {r_reg.lower()} (face {r_face.lower()})."))
                else:
                    conclusoes_lista.append((m_nome, f"Insuficiência de veia perfurante na {r_reg.lower()} (face {r_face.lower()})."))

        # 2.4 MAPEAMENTO DE VARIZES SUPERFICIAIS
        vd = dm["varic_dados"]
        if vd.get("possui", False):
            # Item 1 — Malhas reticulares / telangiectasias
            for _ret_ach in vd.get("reticulares_lista", []):
                add_p(_ret_ach.get("texto", ""), space_before=6)
                if _ret_ach.get("conclusao"):
                    conclusoes_lista.append((m_nome, _ret_ach["conclusao"]))

        # Calibre das varizes vs. limiar de 3 mm (CEAP C2 / protocolo Hapvida)
        _lim_var = LIMIARES["variz_mm"]
        _lim_var_txt = f"{_lim_var:g}".replace(".", ",")
        _cal_var_raw = str(vd.get("calibre_max_mm", "")).strip()
        _cal_var = _num(_cal_var_raw)
        if _cal_var is not None:
            _comp = "superior" if _cal_var > _lim_var else ("igual" if _cal_var == _lim_var else "inferior")
            add_p(f"As veias varicosas descritas apresentam calibre máximo de {_cal_var_raw} mm, "
                  f"{_comp} a {_lim_var_txt} mm.", space_before=6)
        elif vd.get("sem_varizes"):
            add_p(f"Não se caracterizam veias varicosas (calibre igual ou superior a {_lim_var_txt} mm) neste membro.",
                  space_before=6)

        # 2.5 VARIZES EXTRASSAFÊNICAS (item 2 do mapeamento de varizes superficiais)
        _CONCLUSAO_PELVICA = "Varizes do membro inferior com alimentação de origem pélvica. Junções safeno-femoral e safeno-poplítea continentes."
        ved = dm.get("varizes_extrassaf_dados", {})
        for _veitem in ved.get("lista", []):
            _ve_loc  = _veitem.get("localizacao", "")
            _ve_tipo = _veitem.get("tipo", _veitem.get("origem", "Tributária incompetente"))

            if _ve_tipo == "Tributária incompetente":
                _trib_ref = _veitem.get("trib_ref", "")
                _trib_pos = _veitem.get("trib_pos", "")
                _trib_cm  = _veitem.get("trib_cm", "")
                if _trib_cm and _trib_ref:
                    if "joelho" in _trib_ref.lower() or "Joelho" in _trib_ref:
                        _pos_txt = f" {_trib_pos}" if _trib_pos else ""
                        _altura_txt = f", localizada a {_trib_cm} cm{_pos_txt} da interlinha do joelho"
                    elif "inguinal" in _trib_ref.lower() or "Prega" in _trib_ref:
                        _altura_txt = f", localizada a {_trib_cm} cm da prega inguinal"
                    elif "plantar" in _trib_ref.lower() or "Face" in _trib_ref:
                        _altura_txt = f", localizada a {_trib_cm} cm da face plantar"
                    else:
                        _altura_txt = f", localizada a {_trib_cm} cm da {_trib_ref.lower()}"
                else:
                    _altura_txt = ""
                _loc_txt = f" em {_ve_loc}" if _ve_loc else ""
                add_p(f"Identificam-se varizes extrassafênicas{_loc_txt}, com ponto de escape hemodinâmico em tributária incompetente{_altura_txt}.", space_before=6)
                conclusoes_lista.append((m_nome, f"Varizes extrassafênicas{_loc_txt} por tributária incompetente."))

            elif _ve_tipo == "Escape pélvico":
                _ponto = _veitem.get("pelvico_ponto", "")
                _pd    = _veitem.get("pelvico_dados", {})

                if "Ponto P" in _ponto:
                    add_p(
                        "Na junção vulvoperineal posterior, identifica-se veia de trajeto ascendente, "
                        "apresentando refluxo sustentado em continuidade com o território pudendo interno "
                        "e drenando para a face posteromedial da raiz da coxa, onde alimenta veia safena "
                        "acessória posterior da coxa / tributárias da veia safena magna, caracterizando "
                        "ponto de escape perineal (ponto P).",
                        space_before=6
                    )
                    conclusoes_lista.append((m_nome, _CONCLUSAO_PELVICA))

                elif "Ponto I" in _ponto:
                    _dren_i = _pd.get("drenagem_i", "veia safena magna")
                    add_p(
                        "Na topografia do anel inguinal superficial, observa-se veia de trajeto oblíquo "
                        f"acompanhando o canal inguinal, com refluxo à manobra de Valsalva, drenando para "
                        f"{_dren_i}, compatível com ponto de escape inguinal (ponto I). A junção "
                        "safeno-femoral apresenta-se continente, sem refluxo às manobras provocativas, "
                        "afastando origem juncional para as varizes descritas.",
                        space_before=6
                    )
                    conclusoes_lista.append((m_nome, _CONCLUSAO_PELVICA))

                elif "Ponto O" in _ponto:
                    add_p(
                        "Na borda superolateral do forame obturado, imediatamente caudal ao ramo superior "
                        "do púbis, identifica-se veia obturatória dilatada, com refluxo à manobra de Valsalva, "
                        "alimentando as varizes da face medial da coxa, configurando ponto de escape "
                        "obturador (ponto O).",
                        space_before=6
                    )
                    conclusoes_lista.append((m_nome, _CONCLUSAO_PELVICA))

                elif "Ponto G superior" in _ponto:
                    add_p(
                        "Na topografia do forame supra-piriforme, observa-se veia glútea superior dilatada, "
                        "com refluxo à manobra de Valsalva, drenando para veias subcutâneas da região glútea "
                        "e da face posterior da coxa, caracterizando ponto de escape glúteo superior (ponto G superior).",
                        space_before=6
                    )
                    conclusoes_lista.append((m_nome, _CONCLUSAO_PELVICA))

                elif "Ponto G inferior" in _ponto:
                    _dren_gi = _pd.get("drenagem_g_inf", "veia safena parva")
                    add_p(
                        "Na topografia do forame infra-piriforme, identifica-se veia glútea inferior dilatada, "
                        "com refluxo à manobra de Valsalva, drenando para as veias satélites do nervo isquiático "
                        "e para perfurantes da face posterior da coxa, com alimentação de varizes do território "
                        f"da {_dren_gi}, compatível com ponto de escape glúteo inferior (ponto G inferior). "
                        "A junção safeno-poplítea encontra-se continente.",
                        space_before=6
                    )
                    conclusoes_lista.append((m_nome, _CONCLUSAO_PELVICA))

                elif "masculino" in _ponto.lower() and "inguinal" in _ponto.lower():
                    add_p(
                        "No canal inguinal, identifica-se plexo pampiniforme com veias dilatadas e com "
                        "refluxo à manobra de Valsalva, em continuidade com tributárias subcutâneas da "
                        "raiz da coxa, caracterizando ponto de escape inguinal de origem pampiniforme.",
                        space_before=6
                    )
                    conclusoes_lista.append((m_nome, _CONCLUSAO_PELVICA))

                elif "masculino" in _ponto.lower() and "perineal" in _ponto.lower():
                    add_p(
                        "Na região perineal, veia escrotal posterior dilatada com refluxo à manobra de "
                        "Valsalva, drenando para a face posteromedial da raiz da coxa — ponto de escape perineal.",
                        space_before=6
                    )
                    conclusoes_lista.append((m_nome, _CONCLUSAO_PELVICA))

                elif "Negativa" in _ponto:
                    add_p(
                        "Não foram identificados pontos de escape pélvicos nas topografias perineal, "
                        "inguinal, obturadora e glútea.",
                        space_before=6
                    )

            elif _ve_tipo in _VAREXT_ESPECIAIS:
                _esp_txt, _esp_concl = _texto_varext_especial(_ve_tipo, _veitem.get("dados", {}))
                if _esp_txt:
                    add_p(_esp_txt, space_before=6)
                    conclusoes_lista.append((m_nome, _esp_concl))

            # backward compat — old "Refluxo de origem ciática" / "Refluxo pélvico" entries
            elif _ve_tipo == "Refluxo de origem ciática":
                _subtipo = _veitem.get("ciatica_subtipo", "")
                if _subtipo == "Veia ciática persistente":
                    add_p("Veia ciática persistente, com trajeto acompanhando o nervo ciático na face posterior da coxa e com deságue para veias varicosas na face posterior da perna.", space_before=6)
                else:
                    add_p("Redes varicosas acompanhando o trajeto do nervo ciático na face posterior da coxa, notando-se contiguidade com varizes na face posterolateral de perna.", space_before=6)
                conclusoes_lista.append((m_nome, "Varizes de face posterior com refluxo originado em veias profundas no compartimento ciático da coxa."))
            elif _ve_tipo == "Refluxo pélvico":
                _pontos_old = _veitem.get("pelvico_pontos", [])
                for _pt_old in _pontos_old:
                    add_p(f"Refluxo pélvico identificado em {_pt_old}.", space_before=6)
                if _pontos_old:
                    conclusoes_lista.append((m_nome, f"Varizes extrassafênicas por refluxo pélvico ({', '.join(_pontos_old)})."))

        # 2.5 TROMBOFLEBITE SUPERFICIAL (Mapeamento)
        _tf = dm.get("tromboflebite_dados")
        if _tf is not None:
            add_p("TROMBOFLEBITE SUPERFICIAL", space_before=10, space_after=4)
            _tf_veias = _tf.get("veias_afetadas", [])
            if not _tf_veias:
                add_p("Identificado quadro de tromboflebite superficial, sem especificação de segmento.")
            else:
                if "Veia safena magna (VSM)" in _tf_veias:
                    _tf_segs_vsm = _tf.get("vsm_segs", [])
                    if _tf_segs_vsm:
                        _tf_segs_txt = ", ".join(s.lower() for s in _tf_segs_vsm)
                        add_p(
                            f"Identificados sinais de tromboflebite superficial no tronco da veia safena magna "
                            f"nos seguintes segmentos: {_tf_segs_txt}. Observa-se espessamento parietal com "
                            "material hipoecóico intraluminal e dor à compressão seletiva nos segmentos afetados.",
                            space_before=6
                        )
                        conclusoes_lista.append((m_nome, f"Sinais de tromboflebite superficial na veia safena magna ({_tf_segs_txt})."))
                if "Veia safena parva (VSP)" in _tf_veias:
                    _tf_segs_vsp = _tf.get("vsp_segs", [])
                    if _tf_segs_vsp:
                        _tf_segs_txt_vsp = ", ".join(s.lower() for s in _tf_segs_vsp)
                        add_p(
                            f"Identificados sinais de tromboflebite superficial no tronco da veia safena parva "
                            f"nos seguintes segmentos: {_tf_segs_txt_vsp}. Observa-se espessamento parietal com "
                            "material hipoecóico intraluminal e dor à compressão seletiva nos segmentos afetados.",
                            space_before=6
                        )
                        conclusoes_lista.append((m_nome, f"Sinais de tromboflebite superficial na veia safena parva ({_tf_segs_txt_vsp})."))
                if "Veia tributária não safênica" in _tf_veias:
                    _tf_trib = _tf.get("tributaria_loc", "")
                    _tf_trib_txt = f" em {_tf_trib}" if _tf_trib else ""
                    add_p(
                        f"Identificados sinais de tromboflebite superficial em veia tributária não safênica{_tf_trib_txt}. "
                        "Observa-se espessamento parietal com material hipoecóico intraluminal e dor à compressão seletiva no segmento afetado.",
                        space_before=6
                    )
                    conclusoes_lista.append((m_nome, f"Sinais de tromboflebite superficial em veia tributária não safênica{_tf_trib_txt}."))
                if "Veia varicosa" in _tf_veias:
                    _tf_varicosa = _tf.get("varicosa_loc", "")
                    _tf_varicosa_txt = f" em {_tf_varicosa}" if _tf_varicosa else ""
                    add_p(
                        f"Identificados sinais de tromboflebite superficial em veia varicosa{_tf_varicosa_txt}. "
                        "Observa-se espessamento e endurecimento da parede vascular, com material hipoecóico "
                        "intraluminal e dor à compressão seletiva no segmento afetado.",
                        space_before=6
                    )
                    conclusoes_lista.append((m_nome, f"Sinais de tromboflebite superficial em veia varicosa{_tf_varicosa_txt}."))

        # 3. ACHADOS ADICIONAIS (Cisto Baker / Edema)
        if dm["achados_adi_multi"]:
            add_p("ACHADOS ADICIONAIS / ESTRUTURAS ADJACENTES", space_before=10, space_after=4)
            for achado in dm["achados_adi_multi"]:
                if "Cisto de Baker" in achado:
                    cm = dm.get("cisto_medidas", {})
                    txt_cisto = f"Identificado Cisto de Baker na fossa poplítea medindo {cm.get('comp','__')} x {cm.get('larg','__')} x {cm.get('esp','__')} mm (Eixo Longitudinal x Transversal x Espessura)."
                    add_p(txt_cisto, bullet=True)
                    conclusoes_lista.append((m_nome, "Cisto de Baker na fossa poplítea."))
                if "Edema intersticial" in achado:
                    add_p("Sinais ultrassonográficos compatíveis com edema intersticial / infiltração líquida no tecido subcutâneo.", bullet=True)
                    conclusoes_lista.append((m_nome, "Edema intersticial subcutâneo no membro avaliado."))

    # AVALIAÇÃO DO TECIDO SUBCUTÂNEO (LIPEDEMA)
    if dados_lipedema:
        add_p("⸻", space_after=12)
        add_p("AVALIAÇÃO DO TECIDO SUBCUTÂNEO — INVESTIGAÇÃO DE LIPEDEMA", space_after=6)
        add_p("Espessura do conjunto dermo-hipodérmico (valores de referência: Amato et al., 2021; "
              "↑ = acima da referência):", space_after=4)
        _linhas_lip = lip.tabela(dados_lipedema, membros_lista)
        _tbl_lip = doc.add_table(rows=len(_linhas_lip), cols=len(_linhas_lip[0]))
        try:
            _tbl_lip.style = 'Table Grid'
        except KeyError:
            pass
        for _i, _linha in enumerate(_linhas_lip):
            for _j, _cel in enumerate(_linha):
                _tbl_lip.cell(_i, _j).text = _cel
                for _run in _tbl_lip.cell(_i, _j).paragraphs[0].runs:
                    _run.font.name = fonte_doc
                    _run.font.size = Pt(max(tamanho_fonte - 1, 8))
                    _run.bold = _i == 0
        doc.add_paragraph().paragraph_format.space_after = Pt(4)
        for _l in lip.relatorio(dados_lipedema):
            add_p(_l)

    # IMPRESSÃO DIAGNÓSTICA (CONCLUSÃO)
    if quebrar_pagina_diag:
        doc.add_page_break()
    add_p("⸻", space_after=12)
    add_p("IMPRESSÃO DIAGNÓSTICA", space_after=6)
    vistas = set()
    conclusoes_unicas = []
    for m_origem, c_txt in conclusoes_lista:
        chave = (m_origem, c_txt)
        if chave not in vistas:
            vistas.add(chave)
            conclusoes_unicas.append(chave)
    _bilateral = formato_exame == "Bilateral (Laudo Único)"

    # Sistema venoso profundo sem alterações: "Ausência de trombose venosa profunda." (primeira linha)
    _membros_sem_tvp = [m for m, c in conclusoes_unicas if c == _AUSENCIA_TVP]
    _outras = [(m, c) for m, c in conclusoes_unicas if c != _AUSENCIA_TVP]
    if _bilateral and len(_membros_sem_tvp) == len(membros_lista) > 1:
        add_p("Ausência de trombose venosa profunda bilateralmente.", bullet=True)
    else:
        for m_origem in _membros_sem_tvp:
            prefixo = f"[{m_origem}] " if _bilateral else ""
            add_p(f"{prefixo}{_AUSENCIA_TVP}", bullet=True)

    if not _outras:
        add_p("Veias safenas magna e parva competentes, sem evidências de refluxo hemodinamicamente significativo.", bullet=True)
    else:
        for m_origem, conclusao_txt in _outras:
            prefixo = f"[{m_origem}] " if _bilateral else ""
            add_p(f"{prefixo}{conclusao_txt}", bullet=True)

    if dados_lipedema:
        for _c in lip.conclusoes(dados_lipedema, membros_lista):
            add_p(_c, bullet=True)

    if incluir_obs_pelvica:
        _tem_escape_pelvico = any(
            (_vi.get("tipo") == "Escape pélvico" and "Negativa" not in _vi.get("pelvico_ponto", ""))
            or _vi.get("dados", {}).get("pelvico")
            for dm_obs in dados_m_dict.values()
            for _vi in dm_obs.get("varizes_extrassaf_dados", {}).get("lista", [])
        ) or any(
            str(((dm_obs.get("vsp_dados_input") or {}).get("giacomini") or {}).get("fonte", "")).startswith("veias glúteas")
            and ((dm_obs.get("vsp_dados_input") or {}).get("giacomini") or {}).get("refluxo")
            for dm_obs in dados_m_dict.values()
        )
        if _tem_escape_pelvico:
            add_p(_OBS_PELVICA, space_before=8, italic=True)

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
        r_rod = p_rod.add_run(f"Laudo gerado com suporte do sistema de mapeamento venoso: {rodape_url.strip()}")
        r_rod.italic = True
        r_rod.font.size = Pt(max(tamanho_fonte - 2, 8))

    return doc

# --- PROCESSAMENTO DO BOTÃO DE GERAR LAUDO ---
def _exibir_doc(doc, buf, nome_arquivo, label_download):
    st.success("Laudo gerado com sucesso!")
    if modo_saida in ["Somente Visualização", "Visualização + DOCX"]:
        from docx.oxml.ns import qn as _qn
        linhas_viz = []
        for bloco in doc.element.body:
            tag = bloco.tag.split('}')[-1]
            if tag == 'p':
                txt = "".join(n.text or "" for n in bloco.iter() if n.tag.endswith('}t'))
                if txt.strip():
                    linhas_viz.append(txt)
            elif tag == 'tbl':
                for tr in bloco.findall('.//' + _qn('w:tr')):
                    celulas = []
                    for tc in tr.findall(_qn('w:tc')):
                        txt_c = "".join(n.text or "" for n in tc.iter() if n.tag.endswith('}t'))
                        if txt_c.strip():
                            celulas.append(txt_c.strip())
                    if celulas:
                        linhas_viz.append("   |   ".join(celulas))
        texto_viz = "\n".join(linhas_viz)
        st.markdown("## 👁️ Visualização do Laudo")
        st.text_area("Laudo Gerado", value=texto_viz, height=600)
    if modo_saida in ["Somente DOCX", "Visualização + DOCX"]:
        st.download_button(label_download, buf, nome_arquivo,
                           "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                           use_container_width=True)

# --- CHECAGEM DAS MEDIDAS MÍNIMAS (Consenso SBACV-SP/CBR) ---
_pendencias = []
if modo_laudo == "Mapeamento Venoso":
    for _m in membros_para_processar:
        if _m in dados_membros:
            _pendencias += verificar_medidas_minimas(_m, dados_membros[_m])

_liberar_laudo = True
if _pendencias:
    st.warning("⚠️ **Medidas mínimas pendentes** (Consenso SBACV-SP/CBR):\n\n"
               + "\n\n".join(f"• {p}" for p in _pendencias))
    _liberar_laudo = st.checkbox(
        "Gerar mesmo assim (ex.: veia não caracterizada ou medida inviável)",
        key="ignorar_pendencias_medidas"
    )

col_btn1, col_btn2 = st.columns(2)

_lbl_btn_laudo = "🔍 Gerar Laudo de Rastreio de TVP" if modo_laudo == "Rastreio de TVP" else "🚀 Gerar Laudo Venoso Completo"
with col_btn1:
    gerar_laudo_btn = st.button(_lbl_btn_laudo, use_container_width=True, disabled=not _liberar_laudo)

with col_btn2:
    gerar_cart_btn = st.button("🗺️ Gerar Cartografia Venosa", use_container_width=True, type="secondary",
                               disabled=(modo_laudo == "Rastreio de TVP"))

if gerar_laudo_btn:
    if modo_laudo == "Rastreio de TVP":
        if formato_exame == "Bilateral (Laudos Separados)":
            for m_nome in ["DIREITO", "ESQUERDO"]:
                doc_sep = construir_laudo_tvp([m_nome], dados_membros)
                buf = BytesIO()
                doc_sep.save(buf)
                buf.seek(0)
                _exibir_doc(doc_sep, buf, f"Laudo_TVP_MMII_{m_nome}.docx",
                            f"📥 Baixar Laudo TVP Membro {m_nome} (.docx)")
        else:
            doc_tvp = construir_laudo_tvp(membros_para_processar, dados_membros)
            buf = BytesIO()
            doc_tvp.save(buf)
            buf.seek(0)
            _exibir_doc(doc_tvp, buf, "Laudo_TVP_MMII.docx", "📥 Baixar Laudo Rastreio TVP (.docx)")
    else:
        if formato_exame == "Bilateral (Laudos Separados)":
            for m_nome in ["DIREITO", "ESQUERDO"]:
                doc_sep = construir_laudo_word([m_nome], dados_membros)
                buf = BytesIO()
                doc_sep.save(buf)
                buf.seek(0)
                _exibir_doc(doc_sep, buf, f"Laudo_Venoso_MMII_{m_nome}.docx",
                            f"📥 Baixar Laudo Membro {m_nome} (.docx)")
        else:
            doc_unico = construir_laudo_word(membros_para_processar, dados_membros)
            buf = BytesIO()
            doc_unico.save(buf)
            buf.seek(0)
            _exibir_doc(doc_unico, buf, "Laudo_Venoso_MMII.docx", "📥 Baixar Laudo Venoso (.docx)")

if gerar_cart_btn:
    import matplotlib.pyplot as plt
    for m_nome in membros_para_processar:
        if m_nome not in dados_membros:
            st.warning(f"Dados do membro {m_nome} não encontrados.")
            continue
        with st.spinner(f"Gerando cartografia do membro {m_nome}..."):
            fig = gerar_cartografia_venosa(m_nome, dados_membros[m_nome], nome_paciente)
            buf_img = BytesIO()
            fig.savefig(buf_img, format='png', dpi=150, bbox_inches='tight',
                        facecolor=fig.get_facecolor())
            buf_img.seek(0)
            plt.close(fig)
        st.markdown(f"### 🗺️ Cartografia Venosa — Membro {m_nome}")
        st.image(buf_img, use_container_width=True)
        buf_img.seek(0)
        st.download_button(
            label=f"📥 Baixar Cartografia {m_nome} (.png)",
            data=buf_img,
            file_name=f"Cartografia_Venosa_MII_{m_nome}.png",
            mime="image/png",
            key=f"dl_cart_{m_nome}",
            use_container_width=True
        )