import re
import streamlit as st
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from io import BytesIO

# Inicialização segura do estado da sessão
if 'lista_placas' not in st.session_state:
    st.session_state.lista_placas = []
if 'lesoes_incipientes' not in st.session_state:
    st.session_state.lesoes_incipientes = []
if 'calcificacoes_isoladas' not in st.session_state:
    st.session_state.calcificacoes_isoladas = []
if 'lesoes_nao_ateromatosas' not in st.session_state:
    st.session_state.lesoes_nao_ateromatosas = []

# Aplicar sync de velocidade de tortuosidade antes de renderizar widgets
if '_sync_vps' in st.session_state:
    for _k, _v in st.session_state['_sync_vps'].items():
        st.session_state[_k] = _v
    del st.session_state['_sync_vps']

# --- FUNÇÃO AUXILIAR PARA ESTIMAR PLAQUE-RADS ---
def retirar_prefixo_numerico(opcao_texto):
    if ". " in opcao_texto:
        return opcao_texto.split(". ", 1)[1]
    return opcao_texto

def estimar_plaque_rads(espessura_mm, superficie, tem_trombo=False):
    """Carotid Plaque-RADS (Saba et al., JACC Cardiovasc Imaging 2024;17:62-75), categorias principais:
    1 = sem placa; 2 = placa < 3 mm sem achados complicados; 3 = placa >= 3 mm sem achados complicados;
    4 = placa complicada (ulceração/ruptura da capa fibrosa, trombo intraluminal, hemorragia intraplaca).
    A ecogenicidade (tipo da placa) não define a categoria. Subcategorias não são atribuídas automaticamente."""
    if superficie == "Ulcerada" or tem_trombo:
        return "Classificação: Plaque-RADS 4"
    if espessura_mm >= 3.0:
        return "Classificação: Plaque-RADS 3"
    return "Classificação: Plaque-RADS 2"

def desc_placa(p, comp):
    """Descrição da placa conforme morfologia (ASE 2020 / DIC-CBR-SBACV 2023):
    focal (protrusa) = espessamento focal que protrui para a luz;
    difusa = espessamento parietal aterosclerótico difuso >= 1,5 mm (excêntrico ou concêntrico)."""
    if p.get("morfologia") == "Difusa":
        extras = [(p.get("distribuicao") or "excêntrica").lower()]
        if p.get("extensao_mm"):
            extras.append(f"extensão longitudinal de {p['extensao_mm']} mm")
        return f"placa de ateroma difusa {comp} ({', '.join(extras)}), medindo {p['espessura']} mm de espessura máxima"
    return f"placa de ateroma focal {comp} medindo {p['espessura']} mm de espessura"


def classificar_estenose_acc(p):
    """Estenose da artéria carótida comum (Recomendação DIC/CBR/SBACV 2023, seção 5.6):
    os critérios de velocidade da ACI NÃO se aplicam à ACC. Para estenose > 50%, usa-se a razão
    VPS no ponto da estenose / VPS pré-estenótica > 2; a redução luminal é avaliada pelo modo B
    e pelo Doppler colorido/power (corte transversal).
    Retorna (status, frase) ou (None, None) se não houver dados."""
    vps_pre = p.get("acc_vps_pre") or 0
    vps_est = p.get("acc_vps_est") or 0
    red_b = p.get("acc_reducao_b") or 0
    if vps_pre > 0 and vps_est > 0:
        razao = round(vps_est / vps_pre, 2)
        r_txt = f"{razao:g}".replace(".", ",")
        det = (f"razão de {r_txt} entre a VPS no ponto de estenose, de {vps_est:g} cm/s, "
               f"e a VPS pré-estenótica, de {vps_pre:g} cm/s").replace(".", ",")
        if red_b:
            det += f", com redução luminal estimada de {red_b:g}% ao modo B/Doppler colorido"
        if razao > 2.0:
            return "Estenose ≥ 50%", f", determinando estenose superior a 50% ({det}; critério da Recomendação DIC/CBR/SBACV 2023)."
        return "Estenose < 50%", f", determinando estenose inferior a 50% ({det}; critério da Recomendação DIC/CBR/SBACV 2023)."
    if red_b:
        st_ = "Estenose ≥ 50%" if red_b >= 50 else "Estenose < 50%"
        cmp_ = "superior" if red_b >= 50 else "inferior"
        return st_, (f", determinando redução luminal estimada de {red_b:g}% ao modo B/Doppler colorido "
                     f"(estenose {cmp_} a 50%).")
    return None, None


def _hemo_placa_acc(p):
    _, frase = classificar_estenose_acc(p)
    return frase or ", sem repercussão hemodinâmica, denotando redução luminal inferior a 50%."


def texto_ostial_acc(sinais, lado_txt):
    """Frase para suspeita de lesão ostial/proximal da ACC por sinais indiretos (origem não insonável)."""
    mapa = {
        "Onda amortecida (tardus-parvus)": "onda de padrão amortecido, do tipo tardus-parvus",
        "Velocidades reduzidas em relação ao lado contralateral": "velocidades reduzidas em relação ao lado contralateral",
        "Turbulência no segmento cervical proximal": "turbulência no segmento cervical proximal",
    }
    itens = [mapa[x] for x in sinais if x in mapa]
    if not itens:
        return ""
    lista = itens[0] if len(itens) == 1 else ", ".join(itens[:-1]) + " e " + itens[-1]
    return (f" Observam-se sinais indiretos de possível lesão estenótica ostial/proximal da artéria carótida comum "
            f"{lado_txt} ({lista}), em segmento não acessível à insonação direta. Sugere-se complementação "
            f"com angiotomografia ou angiorressonância.")


# --- CLASSIFICADORES HEMODINÂMICOS (Recomendação DIC/CBR/SBACV 2023 e SRU 2003) ---
# Regra comum: o VPS da ACI é o critério primário e define a faixa de estenose.
# VDF da ACI e relação VPS ACI/ACC são critérios de apoio: refinam a faixa
# (50-59 vs 60-69; 70-79 vs 80-89), mas não mudam o grau sozinhos.
# Discordâncias entre critérios geram alerta para o examinador (alertas_hemo).
CRITERIO_DIC = "Recomendação DIC/CBR/SBACV 2023"
CRITERIO_SRU = "Consenso SRU 2003"


def _rel_aci_acc(vps_aci, vcc):
    """Relação VPS ACI/ACC; None se a VPS da ACC não foi informada (evita divisão por ~zero)."""
    if not vcc or vcc <= 0:
        return None
    return round(vps_aci / vcc, 2)


def _fmt_num(v):
    return f"{v:g}".replace(".", ",")


def obter_texto_hemo_continuo(estado, vps_aci, vcc, tem_placa=False, diretriz=CRITERIO_DIC,
                              incluir_vel=True, vdf_aci=0.0):
    if estado == "Oclusão":
        return "Oclusão", "determinando oclusão completa do vaso, caracterizada por ausência total de fluxo ao estudo Doppler pulsado e mapeamento a cores."
    elif estado == "Suboclusão":
        return "Suboclusão", "determinando suboclusão do vaso, caracterizada por estreitamento luminal severo com padrão de fluxo filiforme ('trickle flow') ao estudo Doppler."

    relacao = _rel_aci_acc(vps_aci, vcc)
    tem_vdf = bool(vdf_aci and vdf_aci > 0)

    partes = []
    if incluir_vel:
        partes.append(f"VPS na artéria carótida interna de {_fmt_num(vps_aci)} cm/s")
        if tem_vdf:
            partes.append(f"VDF de {_fmt_num(vdf_aci)} cm/s")
        if relacao is not None:
            partes.append(f"relação artéria carótida interna / artéria carótida comum de {_fmt_num(relacao)}")
    det = (", caracterizada por " + (", ".join(partes[:-1]) + " e " + partes[-1] if len(partes) > 1 else partes[0])) if partes else ""

    if diretriz == CRITERIO_DIC:
        fonte = "pelos critérios da Recomendação DIC/CBR/SBACV 2023"
        if vps_aci < 140:
            if tem_placa:
                return "Estenose < 50%", f"determinando estenose leve (<50% {fonte}){det}."
            return "Normal", "com fluxo bifásico anterógrado de baixa resistência, caracterizado por diástole sustentada e velocidades dentro da normalidade, compatível com irrigação de leito encefálico de baixa impedância. Não há sinais de estenose hemodinamicamente significativa."
        if vps_aci > 400:
            return "Estenose > 90%", f"determinando estenose acentuada (>90% {fonte}){det}."
        if vps_aci > 230:
            if tem_vdf and vdf_aci > 140:
                return "Estenose de 80-89%", f"determinando estenose acentuada (80-89% {fonte}){det}."
            if tem_vdf:
                return "Estenose de 70-79%", f"determinando estenose hemodinamicamente significativa (70-79% {fonte}){det}."
            return "Estenose de 70-89%", f"determinando estenose hemodinamicamente significativa (70-89% {fonte}){det}."
        # VPS 140-230: faixa 50-69%; VDF 70-100 ou relação 3,2-4,0 indicam 60-69%
        apoio_60 = (tem_vdf and vdf_aci >= 70) or (relacao is not None and relacao >= 3.2)
        if apoio_60:
            return "Estenose de 60-69%", f"determinando estenose moderada (60-69% {fonte}){det}."
        return "Estenose de 50-59%", f"determinando estenose moderada (50-59% {fonte}){det}."

    # Consenso SRU 2003 (Grant et al., Radiology 2003) — graduação pelo método NASCET
    fonte = "pelos critérios do Consenso SRU 2003"
    if vps_aci < 125:
        if tem_placa:
            return "Estenose < 50%", f"determinando estenose leve (<50% {fonte}){det}."
        return "Normal", "apresentando padrão de velocidades normais ao estudo Doppler, sem critérios para estenose hemodinamicamente significativa."
    if vps_aci > 230:
        return "Estenose ≥ 70%", f"determinando estenose severa (≥70% {fonte}){det}."
    return "Estenose de 50-69%", f"determinando estenose moderada (50-69% {fonte}){det}."


def alertas_hemo(lado, estado, vps_aci, vcc, vdf_aci, diretriz=CRITERIO_DIC):
    """Alertas de consistência para o examinador (não entram no laudo)."""
    if estado != "Pérvia (Calcular por Velocidade)" or not vps_aci:
        return []
    al = []
    limiar_50 = 140 if diretriz == CRITERIO_DIC else 125
    relacao = _rel_aci_acc(vps_aci, vcc)
    if relacao is None and vps_aci >= limiar_50:
        al.append(f"{lado}: VPS da ACC não informada — relação ACI/ACC não calculada.")
    if vps_aci <= 230:
        if relacao is not None and relacao > 4.0:
            al.append(f"{lado}: relação ACI/ACC de {_fmt_num(relacao)} (>4,0) com VPS ≤230 cm/s — critérios discordantes; "
                      "o grau foi definido pelo VPS. Considere VPS baixa na ACC (débito, lesão proximal).")
        if vdf_aci and vdf_aci > 100:
            al.append(f"{lado}: VDF de {_fmt_num(vdf_aci)} cm/s (>100) com VPS ≤230 cm/s — critérios discordantes; "
                      "o grau foi definido pelo VPS.")
    if vps_aci < limiar_50 and ((relacao is not None and relacao >= 2.0) or (vdf_aci and vdf_aci >= 40)):
        al.append(f"{lado}: VPS <{limiar_50} cm/s com relação ou VDF elevadas — critérios discordantes; "
                  "o grau foi definido pelo VPS.")
    if 230 < vps_aci <= 400 and relacao is not None and relacao > 5.0:
        al.append(f"{lado}: relação ACI/ACC >5,0 sugere estenose >90%, mas VPS ≤400 cm/s — o grau foi definido pelo VPS.")
    return al

def texto_tortuosidade_report(na):
    seg = na['segmento']
    vaso = na['vaso'].lower()
    lado = na['lado'].lower()
    if na['hemo'] and na.get('vps_tort', 0) > 0:
        hemo_text = f"com alteração hemodinâmica caracterizada por aumento expressivo na velocidade de pico sistólico em até {na['vps_tort']:.0f} cm/s no ponto da maior curvatura"
    else:
        hemo_text = "sem alteração hemodinâmica"
    subtipo = na['subtipo']
    if subtipo == "Acotovelamento (Kinking)":
        return f"Tortuosidade de trajeto com acotovelamento (<i>Kinking</i>) no segmento cervical {seg} da {vaso} {lado}, {hemo_text}."
    elif subtipo == "Looping":
        return f"Tortuosidade de trajeto sem acotovelamento, configurando <i>loop</i>, no segmento cervical {seg} da {vaso} {lado}, {hemo_text}."
    else:
        return f"Tortuosidade de trajeto configurando <i>coil</i> no segmento cervical {seg} da {vaso} {lado}, {hemo_text}."

def impressao_tortuosidade_text(na):
    seg = na['segmento']
    vaso = na['vaso'].lower()
    lado = na['lado'].lower()
    hemo_imp = "com alteração hemodinâmica" if na['hemo'] else "sem alteração hemodinâmica"
    subtipo = na['subtipo']
    if subtipo == "Acotovelamento (Kinking)":
        return f"– Acotovelamento (Kinking) no segmento cervical {seg} da {vaso} {lado}, {hemo_imp}."
    elif subtipo == "Looping":
        return f"– Looping no segmento cervical {seg} da {vaso} {lado}, {hemo_imp}."
    else:
        return f"– Coil no segmento cervical {seg} da {vaso} {lado}, {hemo_imp}."

def avaliar_vertebral(espectro, vps_vert):
    if espectro == "Normal (Fluxo Anterógrado)":
        if vps_vert >= 100:
            return "Estenose de Vertebral (>50%)", f"Artéria vertebral apresentando fluxo anterógrado com acentuada elevação focal de velocidades (VPS de {vps_vert} cm/s) e turbulência local, compatível com estenose segmentar superior a 50%."
        else:
            return "Normal", "Artéria vertebral pérvia, com fluxo anterógrado de baixa resistência e diástole sustentada, compatível com adequada perfusão vertebrobasilar."
    elif espectro == "Hipoplasia": 
        return "Hipoplasia de Vertebral", f"Artéria vertebral apresentando fluxo anterógrado de baixa resistência, porém exibindo calibre reduzido e velocidades proporcionalmente baixas (VPS de {vps_vert} cm/s), compatível com variante anatomofuncional (hipoplasia)."
    elif espectro == "Roubo Latente": 
        return "Sinal de Roubo Latente da Subclávia", "Artéria vertebral apresentando fluxo anterógrado, porém com morfologia de onda alterada devido a uma desaceleração mesosistólica abrupta, sugerindo alteração hemodinâmica inicial por estenose da artéria subclávia proximal ipsilateral."
    elif espectro == "Roubo Parcial (Fluxo Alternante)": 
        return "Sinal de Roubo Parcial da Subclávia", "Artéria vertebral apresentando padrão de fluxo alternante, caracterizado por vetor sistólico retrógrado e vetor diastólico anterógrado, indicando inversão parcial do fluxo por estenose acentuada da artéria subclávia proximal ipsilateral."
    elif espectro == "Roubo Total (Fluxo Retrógrado)": 
        return "Sinal de Roubo Total da Subclávia", "Artéria vertebral apresentando inversão completa e contínua do seu vetor de fluxo, confirmando o fenômeno de roubo de subclávia secundário a oclusão da artéria subclávia proximal ipsilateral."
    return "Alterada", f"Artéria vertebral com alterações inespecíficas do padrão de fluxo. VPS: {vps_vert} cm/s."

# --- CONFIGURAÇÃO DA INTERFACE STREAMLIT ---
st.title("⚕️ Assistente de Laudos: Duplex Scan Arterial Carotídeo")

# ==========================================
#       PAINEL DE CONTROLE LATERAL
# ==========================================
with st.sidebar:
    st.markdown("## ⚙️ Painel de Controle Avançado")
    
    # 1. Parâmetros Científicos / Diretrizes
    st.markdown("### 📚 Critérios Científicos")
    diretriz_selecionada = st.selectbox(
        "Critério de graduação da estenose da ACI:", [CRITERIO_DIC, CRITERIO_SRU], index=0,
        help="DIC/CBR/SBACV 2023: faixas de 10% (50-59, 60-69, 70-79, 80-89, >90%). "
             "SRU 2003: <50%, 50-69%, ≥70%. Em ambos, o VPS da ACI define o grau; VDF e relação ACI/ACC são critérios de apoio."
    )
    st.markdown(
        "**Diretrizes de referência:**<br>"
        "📄 <a href='https://abccardiol.org/article/atualizacao-da-recomendacao-para-avaliacao-da-doenca-das-arterias-carotidas-e-vertebrais-pela-ultrassonografia-vascular-dic-cbr-sbacv-2023/' target='_blank'>"
        "Ultrassonografia Carotídea e Vertebral – DIC/CBR/SBACV 2023</a><br>"
        "📄 <a href='https://abccardiol.org/wp-content/uploads/articles_xml/0066-782X-abc-122-09-e20250640/0066-782X-abc-122-09-e20250640.x66747.pdf' target='_blank'>"
        "Diretriz Brasileira de Dislipidemias e Prevenção da Aterosclerose 2025</a><br>"
        "📄 <a href='https://www.jacc.org/doi/10.1016/j.jcmg.2023.09.005' target='_blank'>"
        "Carotid Plaque-RADS – JACC 2023</a>",
        unsafe_allow_html=True
    )
    ano_dislipidemia = st.selectbox("Ano da Diretriz de Dislipidemia:", ["2025", "2023"], index=0)
    
    st.markdown("---")
    
    # 2. Configurações de Formatação Visual do Documento
    st.markdown("### 📝 Formatação Externa (.docx)")
    fonte_doc = st.selectbox("Família da Fonte:", ["Arial", "Calibri", "Times New Roman"], index=0)
    tamanho_fonte = st.slider("Tamanho do Texto (pt):", 10, 14, 11, step=1)
    espacamento_linhas = st.slider("Espaçamento entre Linhas:", 1.0, 1.5, 1.15, step=0.05)
    quebrar_pagina_diag = st.toggle("Separar Impressão Diagnóstica em Nova Página", value=False)

    modo_saida = st.radio(
        "Modo de saída do laudo:",
        ["Somente DOCX", "Somente Visualização", "Visualização + DOCX"],
        index=2
    )
    
    st.markdown("---")
    
    # 3. Identidade Visual e Assinatura Automatizada
    st.markdown("### ✍️ Identidade & Assinatura")
    nome_clinica = st.text_input("Cabeçalho / Nome da Clínica:", placeholder="Ex: Instituto de Diagnóstico por Imagem")
    nome_medico = st.text_input("Nome do Médico:", "")
    colcrm1, colcrm2 = st.columns([2,1])
    with colcrm1:
        crm_medico = st.text_input("CRM:")
    with colcrm2:
        crm_uf = st.selectbox("UF CRM", ["AC","AL","AP","AM","BA","CE","DF","ES","GO","MA","MT","MS","MG","PA","PB","PR","PE","PI","RJ","RN","RS","RO","RR","SC","SP","SE","TO"], index=25)
    rqe_medico = st.text_input("RQE:")
    incluir_assinatura = st.toggle("Incluir assinatura / carimbo no laudo", value=False)
    incluir_observacoes = st.toggle("Incluir observações complementares", value=True)
    incluir_velocidades = st.toggle("Incluir velocidades (VPS / relação ACI-ACC) no laudo", value=True)
    incluir_cabecalho = st.toggle("Incluir cabeçalho institucional no laudo", value=False)

    st.markdown("---")
    
    if st.button("🔄 Resetar Todos os Parâmetros", use_container_width=True, type="secondary"):
        st.session_state.lista_placas = []
        st.session_state.lesoes_incipientes = []
        st.session_state.calcificacoes_isoladas = []
        st.session_state.lesoes_nao_ateromatosas = []
        # Redefine todos os widgets hemodinâmicos para seus valores padrão
        st.session_state.w_nome = ""
        st.session_state.w_tecnica = "1. Exame sem limitações técnicas"
        st.session_state.w_cmi_dir = 0.4
        st.session_state.w_estado_aci_dir = "Pérvia (Calcular por Velocidade)"
        st.session_state.w_vps_aci_dir = 0.0
        st.session_state.w_vcc_dir = 0.0
        st.session_state.w_vdf_aci_dir = 0.0
        st.session_state.w_ace_dir = "Com padrão espectral de alta resistência, compatível com perfusão de leitos musculares extracranianos."
        st.session_state.w_espectro_vert_dir = "Normal (Fluxo Anterógrado)"
        st.session_state.w_vps_vert_dir = 0.0
        st.session_state.w_ostial_acc_dir = []
        st.session_state.w_cmi_esq = 0.4
        st.session_state.w_estado_aci_esq = "Pérvia (Calcular por Velocidade)"
        st.session_state.w_vps_aci_esq = 0.0
        st.session_state.w_vcc_esq = 0.0
        st.session_state.w_vdf_aci_esq = 0.0
        st.session_state.w_ace_esq = "Com padrão espectral de alta resistência, compatível com perfusão de leitos musculares extracranianos."
        st.session_state.w_espectro_vert_esq = "Normal (Fluxo Anterógrado)"
        st.session_state.w_vps_vert_esq = 0.0
        st.session_state.w_ostial_acc_esq = []
        st.toast("🔄 Todos os dados clínicos foram limpos!")
        st.rerun()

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
        cab_nome = st.text_input("NOME:", key="car_cab_nome")
        cab_solicitante = st.text_input("Solicitante: Dr.", key="car_cab_sol")
        cab_convenio = st.text_input("Convênio:", key="car_cab_conv")
    with _cb2:
        cab_idade = st.text_input("Idade (anos):", key="car_cab_idade")
        cab_dn = st.text_input("DN:", key="car_cab_dn")
        cab_data_exame = st.text_input("Data do exame:", key="car_cab_data")
    st.markdown("---")

# Opções técnicas fixas
opcoes_tecnicas = {
    "1. Exame sem limitações técnicas": "Exame realizado em decúbito dorsal, utilizando transdutor linear de alta frequência, com avaliação bidimensional, mapeamento de fluxo a cores e Doppler pulsado, sem limitações técnicas.",
    "2. Exame com limitação por condições anatômicas desfavoráveis": "Exame realizado em decúbito dorsal, utilizando transdutor linear de alta frequência, com avaliação bidimensional, mapeamento de fluxo a cores e Doppler pulsado. Devido a condições anatômicas desfavoráveis para insonação dos vasos cervicais, foi necessária avaliação complementar com transdutor convexo, o que pode reduzir a sensibilidade para identificação de placas ateroscleróticas de pequenas dimensões.",
    "3. Exame realizado à beira do leito (UTI)": "Exame realizado à beira do leito em unidade de terapia intensiva, utilizando transdutor linear de alta frequência, com limitações técnicas inerentes às condições do exame.",
    "4. Exame à beira do leito (UTI) com curativos cervicais": "Exame realizado à beira do leito em unidade de terapia intensiva, utilizando transdutor linear de alta frequência, com limitações técnicas inerentes às condições do exame e à presença de curativos cervicais sobre acessos jugulares."
}

col_id1, col_id2 = st.columns([2, 2])
with col_id1:
    nome = st.text_input("Nome do Paciente", "", key="w_nome")
with col_id2:
    opcao_selecionada = st.selectbox("Condições Técnicas do Exame:", list(opcoes_tecnicas.keys()), key="w_tecnica")
    texto_tecnica_final = opcoes_tecnicas[opcao_selecionada]

st.markdown("---")
st.markdown("### 📊 Parâmetros Hemodinâmicos")
col_hemo_dir, col_hemo_esq = st.columns(2)

with col_hemo_dir:
    st.header("LADO DIREITO")
    cmi_dir = st.number_input("CMI Artéria Carótida Comum Direita (mm)", min_value=0.0, max_value=5.0, value=0.4, step=0.1, key="w_cmi_dir")
    estado_aci_dir = st.selectbox("Estado da Artéria Carótida Interna Direita", ["Pérvia (Calcular por Velocidade)", "Suboclusão", "Oclusão"], key="w_estado_aci_dir")
    vps_aci_dir = st.number_input("VPS Artéria Carótida Interna Direita (cm/s)", min_value=0.0, value=0.0, step=5.0, key="w_vps_aci_dir")
    vdf_aci_dir = st.number_input("VDF Artéria Carótida Interna Direita (cm/s)", min_value=0.0, value=0.0, step=5.0, key="w_vdf_aci_dir",
                                  help="Critério de apoio. Opcional; necessário para distinguir 70-79% de 80-89%.")
    vcc_dir = st.number_input("VPS Artéria Carótida Comum Direita (cm/s)", min_value=0.0, value=0.0, step=5.0, key="w_vcc_dir",
                                 help="Necessária para a relação ACI/ACC. Medir na ACC distal, 2–3 cm abaixo da bifurcação.")
    ace_dir = st.selectbox("Artéria Carótida Externa Direita", ["Com padrão espectral de alta resistência, compatível com perfusão de leitos musculares extracranianos.", "Alterada / Estenose hemodinâmica"], key="w_ace_dir")
    espectro_vert_dir = st.selectbox("Espectro Artéria Vertebral Direita", ["Normal (Fluxo Anterógrado)", "Hipoplasia", "Roubo Latente", "Roubo Parcial (Fluxo Alternante)", "Roubo Total (Fluxo Retrógrado)"], key="w_espectro_vert_dir")
    vps_vert_dir = st.number_input("VPS Artéria Vertebral Direita (cm/s)", min_value=0.0, value=0.0, step=5.0, key="w_vps_vert_dir")
    ostial_acc_dir = st.multiselect(
        "Sinais indiretos de lesão ostial/proximal da ACC direita (origem não insonável):",
        ["Onda amortecida (tardus-parvus)", "Velocidades reduzidas em relação ao lado contralateral", "Turbulência no segmento cervical proximal"], key="w_ostial_acc_dir",
        help="A origem da ACC (sobretudo a esquerda, que nasce do arco aórtico) costuma não ser acessível ao ultrassom. "
             "Marque os sinais observados no segmento cervical; o laudo sugere angiotomografia ou angiorressonância."
    )

with col_hemo_esq:
    st.header("LADO ESQUERDO")
    cmi_esq = st.number_input("CMI Artéria Carótida Comum Esquerda (mm)", min_value=0.0, max_value=5.0, value=0.4, step=0.1, key="w_cmi_esq")
    estado_aci_esq = st.selectbox("Estado da Artéria Carótida Interna Esquerda", ["Pérvia (Calcular por Velocidade)", "Suboclusão", "Oclusão"], key="w_estado_aci_esq")
    vps_aci_esq = st.number_input("VPS Artéria Carótida Interna Esquerda (cm/s)", min_value=0.0, value=0.0, step=5.0, key="w_vps_aci_esq")
    vdf_aci_esq = st.number_input("VDF Artéria Carótida Interna Esquerda (cm/s)", min_value=0.0, value=0.0, step=5.0, key="w_vdf_aci_esq",
                                  help="Critério de apoio. Opcional; necessário para distinguir 70-79% de 80-89%.")
    vcc_esq = st.number_input("VPS Artéria Carótida Comum Esquerda (cm/s)", min_value=0.0, value=0.0, step=5.0, key="w_vcc_esq",
                                 help="Necessária para a relação ACI/ACC. Medir na ACC distal, 2–3 cm abaixo da bifurcação.")
    ace_esq = st.selectbox("Artéria Carótida Externa Esquerda", ["Com padrão espectral de alta resistência, compatível com perfusão de leitos musculares extracranianos.", "Alterada / Estenose hemodinâmica"], key="w_ace_esq")
    espectro_vert_esq = st.selectbox("Espectro Artéria Vertebral Esquerda", ["Normal (Fluxo Anterógrado)", "Hipoplasia", "Roubo Latente", "Roubo Parcial (Fluxo Alternante)", "Roubo Total (Fluxo Retrógrado)"], key="w_espectro_vert_esq")
    vps_vert_esq = st.number_input("VPS Artéria Vertebral Esquerda (cm/s)", min_value=0.0, value=0.0, step=5.0, key="w_vps_vert_esq")
    ostial_acc_esq = st.multiselect(
        "Sinais indiretos de lesão ostial/proximal da ACC esquerda (origem não insonável):",
        ["Onda amortecida (tardus-parvus)", "Velocidades reduzidas em relação ao lado contralateral", "Turbulência no segmento cervical proximal"], key="w_ostial_acc_esq",
        help="A origem da ACC (sobretudo a esquerda, que nasce do arco aórtico) costuma não ser acessível ao ultrassom. "
             "Marque os sinais observados no segmento cervical; o laudo sugere angiotomografia ou angiorressonância."
    )

st.markdown("---")

with st.expander("2. Lesões Não Ateromatosas (Tortuosidades e Vasculite)"):
    categoria_na = st.radio("Tipo de lesão:", ["Tortuosidade", "Vasculite"], horizontal=True, key="cat_na")

    if categoria_na == "Tortuosidade":
        col_t1, col_t2, col_t3 = st.columns(3)
        with col_t1:
            subtipo_tort = st.selectbox("Tipo de tortuosidade:", ["Acotovelamento (Kinking)", "Looping", "Coil"], key="subtipo_tort")
            lado_tort = st.selectbox("Lado:", ["Direito", "Esquerdo", "Bilateral"], key="lado_tort")
        with col_t2:
            vaso_tort = st.selectbox("Artéria:", ["Artéria carótida interna", "Artéria carótida comum"], key="vaso_tort")
            segmento_tort = st.selectbox("Segmento cervical:", ["proximal", "médio", "distal"], key="seg_tort")
        with col_t3:
            hemo_tort = st.toggle("Há alteração hemodinâmica?", value=False, key="hemo_tort")
            vps_tort = 0.0
            if hemo_tort:
                vps_tort = st.number_input("VPS no ponto de maior curvatura (cm/s):", min_value=0.0, value=0.0, step=5.0, key="vps_tort_val")

        if st.button("💾 Registrar Tortuosidade"):
            lados_add = ["Direito", "Esquerdo"] if lado_tort == "Bilateral" else [lado_tort]
            for ld in lados_add:
                item_na = {"categoria": "tortuosidade", "subtipo": subtipo_tort, "vaso": vaso_tort, "lado": ld, "segmento": segmento_tort, "hemo": hemo_tort, "vps_tort": vps_tort}
                if item_na not in st.session_state.lesoes_nao_ateromatosas:
                    st.session_state.lesoes_nao_ateromatosas.append(item_na)
                if hemo_tort and vps_tort > 0:
                    suffix_ld = "dir" if ld == "Direito" else "esq"
                    if '_sync_vps' not in st.session_state:
                        st.session_state['_sync_vps'] = {}
                    if "interna" in vaso_tort.lower():
                        st.session_state['_sync_vps'][f"w_vps_aci_{suffix_ld}"] = vps_tort
                    elif "comum" in vaso_tort.lower():
                        st.session_state['_sync_vps'][f"w_vcc_{suffix_ld}"] = vps_tort
            st.toast("✅ Tortuosidade registrada com sucesso!")
            st.rerun()

    else:
        col_v1, col_v2, col_v3 = st.columns(3)
        with col_v1:
            vaso_na = st.selectbox("Vaso:", ["Artéria carótida interna", "Artéria carótida comum", "Bulbo carotídeo", "Artéria vertebral"], key="vaso_vasc")
            lado_na = st.selectbox("Lado:", ["Direito", "Esquerdo", "Bilateral"], key="lado_vasc")
        with col_v2:
            tipo_na = st.selectbox("Tipo de vasculite:", [
                "Vasculite / Arterite (Espessamento parietal concêntrico e homogêneo - Sinal do Halo)",
                "Vasculite / Arterite (Espessamento difuso irregular de padrão inflamatório)"
            ], key="tipo_vasc")
        with col_v3:
            mensuracao_na = st.number_input("Espessura parietal (mm):", min_value=0.0, max_value=10.0, value=2.1, step=0.1, key="med_vasc")
            hemo_na = st.toggle("Alteração hemodinâmica local?", value=False, key="hemo_vasc")

        if st.button("💾 Registrar Vasculite"):
            lados_add = ["Direito", "Esquerdo"] if lado_na == "Bilateral" else [lado_na]
            for ld in lados_add:
                item_na = {"categoria": "vasculite", "vaso": vaso_na, "lado": ld, "tipo": tipo_na, "medida": mensuracao_na, "hemo": hemo_na}
                if item_na not in st.session_state.lesoes_nao_ateromatosas:
                    st.session_state.lesoes_nao_ateromatosas.append(item_na)
            st.toast("✅ Vasculite registrada com sucesso!")

    if st.session_state.lesoes_nao_ateromatosas:
        for idx, na in enumerate(st.session_state.lesoes_nao_ateromatosas):
            if na.get('categoria') == 'tortuosidade':
                hemo_lbl = f"com hemo ({na.get('vps_tort', 0):.0f} cm/s)" if na['hemo'] else "sem alteração hemo"
                st.write(f"• `{idx+1:02d}` **{na['vaso']} {na['lado']}**: {na['subtipo']} — {na['segmento']} — {hemo_lbl}")
            else:
                suf_h = "com repercussão" if na.get('hemo') else "sem repercussão"
                st.write(f"• `{idx+1:02d}` **{na.get('vaso','')} {na.get('lado','')}**: {na.get('tipo','')} ({na.get('medida','')} mm) — {suf_h}")
        if st.button("❌ Limpar Lista Não Ateromatosa"):
            st.session_state.lesoes_nao_ateromatosas = []
            st.rerun()

st.markdown("---")

with st.expander("3. Lesões Estruturais Incipientes (Alterações Precoces ≤ 1.5 mm)"):
    col_inc1, col_inc2, col_inc3 = st.columns(3)
    with col_inc1:
        vaso_inc = st.selectbox("Vaso (Incipiente):", [
            "Artéria carótida comum direita", "Bulbo carotídeo direito", "Artéria carótida interna direita",
            "Artéria carótida comum esquerda", "Bulbo carotídeo esquerdo", "Artéria carótida interna esquerda"
        ], key="vaso_inc")
    with col_inc2:
        local_inc = st.selectbox("Localização / Segmento (Incipiente):", ["terço proximal", "terço médio", "terço distal", "segmento total"], key="local_inc")
    with col_inc3:
        espessura_inc = st.number_input("Espessura Máxima (mm) [Max: 1.5mm]:", min_value=0.5, max_value=1.5, value=1.2, step=0.1)

    if st.button("💾 Registrar Lesão Incipiente"):
        nova_incipiente = {"vaso": vaso_inc, "localizacao": local_inc, "espessura": espessura_inc}
        if nova_incipiente not in st.session_state.lesoes_incipientes:
            st.session_state.lesoes_incipientes.append(nova_incipiente)
        st.toast("✅ Lesão estrutural incipiente registrada!")

    if st.session_state.lesoes_incipientes:
        for idx, inc in enumerate(st.session_state.lesoes_incipientes):
            st.write(f"• `{idx+1:02d}` **{inc['vaso']}** ({inc['localizacao']}) — Espessura: {inc['espessura']} mm.")
        if st.button("❌ Limpar Lista Incipientes"):
            st.session_state.lesoes_incipientes = []
            st.rerun()

st.markdown("---")

with st.expander("4. Mapeamento de Placas Ateroscleróticas (Focais ou Difusas ≥ 1.5 mm)"):
    c_vaso, c_loc = st.columns(2)
    with c_vaso:
        vaso_selecionado = st.selectbox("Selecione a Artéria:", [
            "Artéria carótida comum direita", "Bulbo carotídeo direito", "Bifurcação carotídea direita", "Artéria carótida interna direita",
            "Artéria carótida comum esquerda", "Bulbo carotídeo esquerdo", "Bifurcação carotídea esquerda", "Artéria carótida interna esquerda"
        ], key="vaso_placa")
    with c_loc:
        localizacao_selecionada = st.selectbox("Localização / Segmento:", ["terço proximal", "terço médio", "terço distal", "segmento total/bifurcação"], key="local_placa")

    culpada_hemo = st.toggle("Esta lesão determina estenose significativa?", value=False, key="culpada_placa")

    acc_vps_pre, acc_vps_est, acc_reducao_b = 0.0, 0.0, 0.0
    if "carótida comum" in vaso_selecionado.lower():
        st.caption("Estenose da carótida comum (DIC/CBR/SBACV 2023): os critérios de velocidade da ACI não se aplicam. "
                   "Estenose > 50% quando a VPS no ponto de estenose for mais que o dobro da VPS pré-estenótica. "
                   "Deixe em branco se a placa não reduz a luz.")
        c_acc1, c_acc2, c_acc3 = st.columns(3)
        with c_acc1:
            acc_vps_pre = st.number_input("VPS pré-estenótica (cm/s):", min_value=0.0, value=0.0, step=5.0, key="acc_vps_pre")
        with c_acc2:
            acc_vps_est = st.number_input("VPS no ponto de estenose (cm/s):", min_value=0.0, value=0.0, step=5.0, key="acc_vps_est")
        with c_acc3:
            acc_reducao_b = st.number_input("Redução luminal modo B/cor (%) — opcional:", min_value=0.0, max_value=99.0,
                                            value=0.0, step=5.0, key="acc_red_b")

    c_morf1, c_morf2, c_morf3 = st.columns(3)
    with c_morf1:
        morfologia = st.radio(
            "Morfologia da placa:", ["Focal", "Difusa"], horizontal=True, key="morf_placa",
            help="ASE 2020: focal (protrusa) = espessamento focal aterosclerótico que protrui para a luz; "
                 "difusa = espessamento parietal aterosclerótico difuso com espessura ≥ 1,5 mm em qualquer segmento."
        )
    distribuicao, extensao_mm = None, ""
    if morfologia == "Difusa":
        with c_morf2:
            distribuicao = st.radio("Distribuição:", ["Excêntrica", "Concêntrica"], horizontal=True, key="distr_placa")
        with c_morf3:
            extensao_mm = st.text_input("Extensão longitudinal (mm) — opcional:", "", key="ext_placa")

    c1, c2, c3 = st.columns(3)
    with c1:
        composicao = st.selectbox("Composição / Tipo da Placa (ecogenicidade):", [
            "1. Placa calcificada",
            "2. Placa uniformemente ecogênica (fibrosa estável)",
            "3. Placa predominantemente ecogênica (fibrosa)",
            "4. Placa com componente anecogênico delimitado por halo hiperecogênico",
            "5. Placa predominantemente anecogênica",
            "6. Placa uniformemente anecogênica sem cápsula fibrosa definida"
        ])
        usar_plaque_rads = st.toggle("Deseja estimar e incluir a classificação Plaque-RADS?", value=False,
                                     help="Calculada pela espessura (< 3 mm = 2; ≥ 3 mm = 3) e por achados complicados "
                                          "(superfície ulcerada ou trombo adjacente = 4).")
        espessura = st.number_input("Espessura Máxima (mm):", min_value=1.5, max_value=20.0, value=2.5, step=0.1,
                                    help="Placa difusa: espessamento parietal ≥ 1,5 mm (ASE 2020). Espessamentos menores vão em Lesões Estruturais Incipientes.")
    with c2:
        superficie = st.selectbox("Superfície:", ["Regular", "Irregular", "Ulcerada"])
        profundidade_ulcura = st.text_input("Nicho Ulceroso:", placeholder="Ex: medindo 1.2 mm") if superficie == "Ulcerada" else ""
    with c3:
        st.markdown("**Achados Adicionais:**")
        tem_trombo = st.checkbox("Trombo adjacente")
        tem_fluxo = st.checkbox("Fluxo intraplaca")
        tem_calc_intra = st.checkbox("Focos de calcificação de permeio")

    if st.button("💾 Registrar Placa Ateromatosa"):
        achados_texto_lista = []
        if tem_trombo: achados_texto_lista.append("trombo adjacente")
        if tem_fluxo: achados_texto_lista.append("fluxo intraplaca")
        if tem_calc_intra: achados_texto_lista.append("calcificação intraplaca")
        pr_estimado = estimar_plaque_rads(espessura, superficie, tem_trombo) if usar_plaque_rads else None
        composicao_limpa = retirar_prefixo_numerico(composicao)
        nova_placa = {
            "vaso": vaso_selecionado, "localizacao": localizacao_selecionada, "culpada_hemo": culpada_hemo,
            "composicao_texto": composicao_limpa, "superficie_texto": superficie, "profundidade_ulcura": profundidade_ulcura,
            "espessura": espessura, "achados_adicionais": achados_texto_lista,
            "morfologia": morfologia, "distribuicao": distribuicao, "extensao_mm": extensao_mm.strip(),
            "acc_vps_pre": acc_vps_pre, "acc_vps_est": acc_vps_est, "acc_reducao_b": acc_reducao_b,
            "plaque_rads": pr_estimado
        }
        if nova_placa not in st.session_state.lista_placas:
            st.session_state.lista_placas.append(nova_placa)
        st.toast("✅ Placa registrada!")

    if st.session_state.lista_placas:
        for idx, p in enumerate(st.session_state.lista_placas):
            pr_tag = f" | {p['plaque_rads']}" if p['plaque_rads'] else ""
            st.write(f"`Item {idx+1:02d}` **{p['vaso']}** ({p['localizacao']}) — {p.get('morfologia', 'Focal')} | {p['composicao_texto']} | {p['espessura']} mm ({p['superficie_texto'].lower()}){pr_tag}.")
        if st.button("❌ Limpar Lista de Placas"):
            st.session_state.lista_placas = []
            st.rerun()

st.markdown("---")

with st.expander("5. Calcificações Parietais Isoladas (Sem Formação de Placa)"):
    tem_calc_parietal = st.checkbox("Incluir registro de Calcificações Parietais Isoladas?")
    if tem_calc_parietal:
        col_c1, col_c2 = st.columns(2)
        with col_c1:
            lado_calc = st.selectbox("Lado da Calcificação:", ["Direito", "Esquerdo", "Bilateral"])
        with col_c2:
            topografia_calc = st.selectbox("Localização Anatômica:", ["bulbo carotídeo", "bifurcação carotídea", "artéria carótida comum", "artéria carótida interna"])
        
        if st.button("💾 Adicionar Calcificação Isolada"):
            lados_calc_add = ["Direito", "Esquerdo"] if lado_calc == "Bilateral" else [lado_calc]
            for ld in lados_calc_add:
                item_calc = {"lado": ld, "topografia": topografia_calc}
                if item_calc not in st.session_state.calcificacoes_isoladas:
                    st.session_state.calcificacoes_isoladas.append(item_calc)
            st.toast("✅ Calcificação registrada!")

        if st.session_state.calcificacoes_isoladas:
            for idx, c in enumerate(st.session_state.calcificacoes_isoladas):
                st.write(f"• `{idx+1:02d}` Calcificação no Lado **{c['lado']}** — {c['topografia'].title()}")
            if st.button("❌ Limpar Lista de Calcificações"):
                st.session_state.calcificacoes_isoladas = []
                st.rerun()

st.markdown("---")

with st.expander("6. Template Personalizado do Laudo (opcional)"):
    st.markdown(
        "Cole abaixo um modelo de laudo usando os **marcadores** listados. "
        "Se o campo estiver vazio, o formato padrão será utilizado.\n\n"
        "**Marcadores disponíveis:**\n"
        "`{{nome}}` `{{tecnica}}` `{{cmi_dir}}` `{{cmi_esq}}`\n\n"
        "`{{acc_dir}}` `{{bulbo_dir}}` `{{aci_dir}}` `{{ace_dir}}` `{{vertebral_dir}}`\n\n"
        "`{{acc_esq}}` `{{bulbo_esq}}` `{{aci_esq}}` `{{ace_esq}}` `{{vertebral_esq}}`\n\n"
        "`{{impressao}}` `{{observacoes}}` `{{medico}}` `{{crm}}` `{{rqe}}`"
    )
    template_usuario = st.text_area(
        "Template personalizado:",
        height=250,
        placeholder="Exemplo:\nDUPLEX SCAN DAS ARTÉRIAS CARÓTIDAS E VERTEBRAIS\nPaciente: {{nome}}\n\nLADO DIREITO\n{{acc_dir}}\n{{bulbo_dir}}\n{{aci_dir}}\n\nLADO ESQUERDO\n{{acc_esq}}\n{{bulbo_esq}}\n{{aci_esq}}\n\nIMPRESSÃO DIAGNÓSTICA\n{{impressao}}\n\n{{observacoes}}\n\n{{medico}}\n{{crm}}\n{{rqe}}"
    )

st.markdown("---")
gerar_laudo = st.button("🚀 Gerar Laudo Clínico Completo", use_container_width=True)

# --- MOTOR DE GERAÇÃO TEXTUAL ADAPTATIVO & FORMATADOR ---
_alertas_hemo = (alertas_hemo("ACI direita", estado_aci_dir, vps_aci_dir, vcc_dir, vdf_aci_dir, diretriz_selecionada)
                 + alertas_hemo("ACI esquerda", estado_aci_esq, vps_aci_esq, vcc_esq, vdf_aci_esq, diretriz_selecionada))
if _alertas_hemo:
    st.warning("⚠️ **Conferir critérios hemodinâmicos:**\n\n" + "\n\n".join(f"• {a}" for a in _alertas_hemo))

if gerar_laudo:
    tem_placa_aci_dir = any("interna direita" in p['vaso'].lower() for p in st.session_state.lista_placas)
    tem_placa_aci_esq = any("interna esquerda" in p['vaso'].lower() for p in st.session_state.lista_placas)

    status_aci_dir_limpo, sufixo_hemo_aci_dir = obter_texto_hemo_continuo(estado_aci_dir, vps_aci_dir, vcc_dir, tem_placa_aci_dir, diretriz_selecionada, incluir_velocidades, vdf_aci_dir)
    status_aci_esq_limpo, sufixo_hemo_aci_esq = obter_texto_hemo_continuo(estado_aci_esq, vps_aci_esq, vcc_esq, tem_placa_aci_esq, diretriz_selecionada, incluir_velocidades, vdf_aci_esq)

    # Override hemodinâmico quando tortuosidade é a causa da aceleração focal
    tort_hemo_aci_dir = next((na for na in st.session_state.lesoes_nao_ateromatosas
                              if na.get('categoria') == 'tortuosidade' and na['hemo']
                              and na['lado'] == 'Direito' and 'interna' in na['vaso'].lower()), None)
    tort_hemo_aci_esq = next((na for na in st.session_state.lesoes_nao_ateromatosas
                              if na.get('categoria') == 'tortuosidade' and na['hemo']
                              and na['lado'] == 'Esquerdo' and 'interna' in na['vaso'].lower()), None)
    if tort_hemo_aci_dir:
        vps_t = tort_hemo_aci_dir.get('vps_tort', 0)
        sufixo_hemo_aci_dir = f"apresentando elevação focal da velocidade de pico sistólico (VPS de {vps_t:.0f} cm/s) no ponto de maior curvatura, secundária à tortuosidade de trajeto, sem evidência de processo estenótico ateromatoso associado."
        status_aci_dir_limpo = "Tortuosidade com Repercussão Hemodinâmica"
    elif vps_aci_dir == 0.0 and estado_aci_dir == "Pérvia (Calcular por Velocidade)":
        status_aci_dir_limpo = "Velocidade Não Informada"
    if tort_hemo_aci_esq:
        vps_t = tort_hemo_aci_esq.get('vps_tort', 0)
        sufixo_hemo_aci_esq = f"apresentando elevação focal da velocidade de pico sistólico (VPS de {vps_t:.0f} cm/s) no ponto de maior curvatura, secundária à tortuosidade de trajeto, sem evidência de processo estenótico ateromatoso associado."
        status_aci_esq_limpo = "Tortuosidade com Repercussão Hemodinâmica"
    elif vps_aci_esq == 0.0 and estado_aci_esq == "Pérvia (Calcular por Velocidade)":
        status_aci_esq_limpo = "Velocidade Não Informada"

    # --- Placa responsável pela estenose da origem da ACI (bulbo/bifurcação/ACI) ---
    # O bulbo (seio carotídeo) corresponde, na maioria dos casos, à origem da ACI; a estenose
    # bulbar é graduada pelos critérios de velocidade da ACI (NASCET/DIC 2023/SRU).
    _SEM_ESTENOSE = {"Normal", "Estenose < 50%", "Velocidade Não Informada", "Tortuosidade com Repercussão Hemodinâmica"}

    def _placas_origem_aci(lado):  # lado: "direit" / "esquerd"
        alvos = (f"bulbo carotídeo {lado}", f"bifurcação carotídea {lado}", f"carótida interna {lado}")
        return [p for p in st.session_state.lista_placas if any(a in p['vaso'].lower() for a in alvos)]

    def _culpada_origem(lado, status):
        if status in _SEM_ESTENOSE:
            return None
        cands = _placas_origem_aci(lado)
        if not cands:
            return None
        for p in cands:
            if p.get('culpada_hemo'):
                return p
        for p in cands:
            if "carótida interna" in p['vaso'].lower():
                return p
        return cands[0]

    culpada_origem_dir = _culpada_origem("direit", status_aci_dir_limpo)
    culpada_origem_esq = _culpada_origem("esquerd", status_aci_esq_limpo)

    def _hemo_placa_origem(p, culpada, sufixo, lado_txt):
        if culpada is not None and p is culpada:
            return f", acometendo a origem da artéria carótida interna {lado_txt} e {sufixo}"
        return ", sem repercussão hemodinâmica, denotando redução luminal inferior a 50%."

    # Texto de fluxo normal para usar quando há placa mas sem velocidade informada
    _, _txt_fluxo_normal = obter_texto_hemo_continuo("Pérvia (Calcular por Velocidade)", 0, 0, False, diretriz_selecionada, incluir_velocidades)
    txt_fluxo_normal_aci = _txt_fluxo_normal.lstrip("com ")

    _, texto_vert_dir = avaliar_vertebral(espectro_vert_dir, vps_vert_dir)
    _, texto_vert_esq = avaliar_vertebral(espectro_vert_esq, vps_vert_esq)

    doc = Document()
    
    # Configuração Dinâmica da Fonte Padrão
    style = doc.styles['Normal']
    font = style.font
    font.name = fonte_doc
    font.size = Pt(tamanho_fonte)
    
    # Funções Auxiliares de Injeção de Texto Adaptativo
    def adicionar_titulo(texto):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(18)
        run = p.add_run(texto.upper())
        run.bold = True
        run.font.name = fonte_doc
        run.font.size = Pt(tamanho_fonte + 1)

    def adicionar_subtitulo(texto):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(6)
        run = p.add_run(texto)
        run.bold = True
        run.font.name = fonte_doc
        run.font.size = Pt(tamanho_fonte)

    def adicionar_texto_esquerda(texto, bold_prefix=None, force_page_break=False, italico=False, fonte_menor=False):
        p = doc.add_paragraph()
        if force_page_break:
            p.insert_paragraph_before().add_run().add_break()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = espacamento_linhas
        tamanho_atual = Pt(tamanho_fonte - 2) if fonte_menor else Pt(tamanho_fonte)

        if bold_prefix:
            run_pre = p.add_run(bold_prefix)
            run_pre.bold = True
            run_pre.italic = italico
            run_pre.font.name = fonte_doc
            run_pre.font.size = tamanho_atual

        parts = re.split(r'(<i>.*?</i>)', texto)
        for part in parts:
            if part.startswith('<i>') and part.endswith('</i>'):
                run = p.add_run(part[3:-4])
                run.italic = True
            else:
                run = p.add_run(part)
                run.italic = italico
            run.font.name = fonte_doc
            run.font.size = tamanho_atual

    # --- CONSTRUÇÃO DOS PARÁGRAFOS DO RELATÓRIO ---

    _fluxo_acc_dir = "apresentando fluxo anterógrado" if ostial_acc_dir else "apresentando fluxo bifásico anterógrado de baixa resistência"
    txt_comum_dir = f"Artéria carótida comum direita pérvia, com diâmetro e trajeto conservados, {_fluxo_acc_dir}. Espessura do complexo médio-intimal: {cmi_dir} mm."
    txt_comum_dir += texto_ostial_acc(ostial_acc_dir, "direita")
    for na in [x for x in st.session_state.lesoes_nao_ateromatosas if x['lado'] == "Direito" and "comum" in x['vaso'].lower()]:
        if na.get('categoria') == 'tortuosidade':
            txt_comum_dir += " " + texto_tortuosidade_report(na)
        else:
            suf_h = "com alteração hemodinâmica local" if na.get('hemo') else "sem repercussão hemodinâmica"
            txt_comum_dir += f" Identifica-se espessamento parietal sugestivo de processo inflamatório, medindo {na.get('medida', 0)} mm, {suf_h}."
    for inc in [x for x in st.session_state.lesoes_incipientes if "carótida comum direita" in x['vaso'].lower()]:
        txt_comum_dir += f" Identifica-se espessamento focal da camada médio-intimal no {inc['localizacao']}, medindo {inc['espessura']} mm."
    for p in [x for x in st.session_state.lista_placas if "carótida comum direita" in x['vaso'].lower()]:
        suffix_pr = f" ({p['plaque_rads']})" if p['plaque_rads'] else ""
        comp_dir = p['composicao_texto'].lower().removeprefix("placa ")
        txt_comum_dir += f" Identifica-se {desc_placa(p, comp_dir)} com superfície {p['superficie_texto'].lower()}{suffix_pr}{_hemo_placa_acc(p)}"
    for c in st.session_state.calcificacoes_isoladas:
        if c['lado'] == "Direito" and "comum" in c['topografia']:
            txt_comum_dir += " Identificam-se calcificações parietais isoladas sem repercussão hemodinâmica."

    txt_bulbo_dir = "Bulbo carotídeo direito pérvio, com diâmetro e trajeto conservados."
    tem_achado_bulbo_dir = False
    for na in [x for x in st.session_state.lesoes_nao_ateromatosas if x['lado'] == "Direito" and "bulbo" in x['vaso'].lower()]:
        if na.get('categoria') == 'tortuosidade':
            txt_bulbo_dir += " " + texto_tortuosidade_report(na)
        else:
            suf_h = "com alteração hemodinâmica local" if na.get('hemo') else "sem repercussão hemodinâmica"
            txt_bulbo_dir += f" Identifica-se espessamento parietal sugestivo de processo inflamatório, medindo {na.get('medida', 0)} mm, {suf_h}."
        tem_achado_bulbo_dir = True
    for inc in [x for x in st.session_state.lesoes_incipientes if "bulbo carotídeo direito" in x['vaso'].lower()]:
        txt_bulbo_dir += f" Identifica-se espessamento focal da camada médio-intimal no {inc['localizacao']}, medindo {inc['espessura']} mm."
        tem_achado_bulbo_dir = True
    for p in [x for x in st.session_state.lista_placas if "bulbo carotídeo direito" in x['vaso'].lower()]:
        suffix_pr = f" ({p['plaque_rads']})" if p['plaque_rads'] else ""
        comp = p['composicao_texto'].lower().removeprefix("placa ")
        txt_bulbo_dir += f" Apresenta {desc_placa(p, comp)} com superfície {p['superficie_texto'].lower()}{suffix_pr}{_hemo_placa_origem(p, culpada_origem_dir, sufixo_hemo_aci_dir, 'direita')}"
        tem_achado_bulbo_dir = True
    for p in [x for x in st.session_state.lista_placas if "bifurcação carotídea direita" in x['vaso'].lower()]:
        suffix_pr = f" ({p['plaque_rads']})" if p['plaque_rads'] else ""
        comp = p['composicao_texto'].lower().removeprefix("placa ")
        txt_bulbo_dir += f" Na bifurcação carotídea direita: {desc_placa(p, comp)} com superfície {p['superficie_texto'].lower()}{suffix_pr}{_hemo_placa_origem(p, culpada_origem_dir, sufixo_hemo_aci_dir, 'direita')}"
        tem_achado_bulbo_dir = True
    for c in st.session_state.calcificacoes_isoladas:
        if c['lado'] == "Direito" and "bulbo" in c['topografia']:
            txt_bulbo_dir += " Identificam-se calcificações parietais isoladas sem repercussão hemodinâmica."
            tem_achado_bulbo_dir = True
    for c in st.session_state.calcificacoes_isoladas:
        if c['lado'] == "Direito" and "bifurcação" in c['topografia']:
            txt_bulbo_dir += " Identificam-se calcificações parietais isoladas na bifurcação carotídea direita, sem repercussão hemodinâmica."
            tem_achado_bulbo_dir = True
    if not tem_achado_bulbo_dir:
        txt_bulbo_dir += " Sem evidências de placas ou alterações estruturais."

    placas_aci_dir = [p for p in st.session_state.lista_placas if "interna direita" in p['vaso'].lower()]
    if (culpada_origem_dir is not None and "carótida interna" not in culpada_origem_dir['vaso'].lower()
            and estado_aci_dir == "Pérvia (Calcular por Velocidade)"):
        _loc = "do bulbo carotídeo" if "bulbo" in culpada_origem_dir['vaso'].lower() else "da bifurcação carotídea"
        sufixo_hemo_aci_dir = f"com aceleração de fluxo em sua origem atribuída à placa {_loc} descrita acima."
    nas_aci_dir = [x for x in st.session_state.lesoes_nao_ateromatosas if x['lado'] == "Direito" and "interna" in x['vaso'].lower()]
    calcs_aci_dir = [c for c in st.session_state.calcificacoes_isoladas if c['lado'] == "Direito" and "interna" in c['topografia']]
    incs_aci_dir = [x for x in st.session_state.lesoes_incipientes if "interna direita" in x['vaso'].lower()]

    if estado_aci_dir in ["Oclusão", "Suboclusão"]:
        if placas_aci_dir:
            p = placas_aci_dir[0]
            suffix_pr = f" ({p['plaque_rads']})" if p['plaque_rads'] else ""
            comp_aci_dir = p['composicao_texto'].lower().removeprefix("placa ")
            txt_aci_dir = f"Artéria carótida interna direita apresentando {desc_placa(p, comp_aci_dir)} com superfície {p['superficie_texto'].lower()}{suffix_pr}, {sufixo_hemo_aci_dir}"
        else:
            txt_aci_dir = f"Artéria carótida interna direita {sufixo_hemo_aci_dir}"
    elif placas_aci_dir:
        p = placas_aci_dir[0]
        suffix_pr = f" ({p['plaque_rads']})" if p['plaque_rads'] else ""
        comp_aci_dir = p['composicao_texto'].lower().removeprefix("placa ")
        if vps_aci_dir == 0.0 and not tort_hemo_aci_dir:
            txt_aci_dir = f"Artéria carótida interna direita pérvia. Apresenta {desc_placa(p, comp_aci_dir)} com superfície {p['superficie_texto'].lower()}{suffix_pr}, sem repercussão hemodinâmica, denotando redução luminal inferior a 50%. Mantém {txt_fluxo_normal_aci}"
        else:
            txt_aci_dir = f"Artéria carótida interna direita pérvia, apresentando {desc_placa(p, comp_aci_dir)} com superfície {p['superficie_texto'].lower()}{suffix_pr}, {sufixo_hemo_aci_dir}"
    else:
        txt_aci_dir = f"Artéria carótida interna direita pérvia, {sufixo_hemo_aci_dir}"
    for inc in incs_aci_dir:
        txt_aci_dir += f" Identifica-se espessamento focal da camada médio-intimal no {inc['localizacao']}, medindo {inc['espessura']} mm."
    for na in nas_aci_dir:
        if na.get('categoria') == 'tortuosidade':
            txt_aci_dir += " " + texto_tortuosidade_report(na)
        else:
            suf_h = "com alteração hemodinâmica local" if na.get('hemo') else "sem repercussão hemodinâmica"
            txt_aci_dir += f" Identifica-se espessamento parietal sugestivo de processo inflamatório, medindo {na.get('medida', 0)} mm, {suf_h}."
    for c in calcs_aci_dir:
        txt_aci_dir += " Identificam-se calcificações parietais isoladas sem repercussão hemodinâmica."

    # --- LADO ESQUERDO ---
    
    _fluxo_acc_esq = "apresentando fluxo anterógrado" if ostial_acc_esq else "apresentando fluxo bifásico anterógrado de baixa resistência"
    txt_comum_esq = f"Artéria carótida comum esquerda pérvia, com diâmetro e trajeto conservados, {_fluxo_acc_esq}. Espessura do complexo médio-intimal: {cmi_esq} mm."
    txt_comum_esq += texto_ostial_acc(ostial_acc_esq, "esquerda")
    for na in [x for x in st.session_state.lesoes_nao_ateromatosas if x['lado'] == "Esquerdo" and "comum" in x['vaso'].lower()]:
        if na.get('categoria') == 'tortuosidade':
            txt_comum_esq += " " + texto_tortuosidade_report(na)
        else:
            suf_h = "com alteração hemodinâmica local" if na.get('hemo') else "sem repercussão hemodinâmica"
            txt_comum_esq += f" Identifica-se espessamento parietal sugestivo de processo inflamatório, medindo {na.get('medida', 0)} mm, {suf_h}."
    for inc in [x for x in st.session_state.lesoes_incipientes if "carótida comum esquerda" in x['vaso'].lower()]:
        txt_comum_esq += f" Identifica-se espessamento focal da camada médio-intimal no {inc['localizacao']}, medindo {inc['espessura']} mm."
    for p in [x for x in st.session_state.lista_placas if "carótida comum esquerda" in x['vaso'].lower()]:
        suffix_pr = f" ({p['plaque_rads']})" if p['plaque_rads'] else ""
        comp = p['composicao_texto'].lower().removeprefix("placa ")
        txt_comum_esq += f" Identifica-se {desc_placa(p, comp)} com superfície {p['superficie_texto'].lower()}{suffix_pr}{_hemo_placa_acc(p)}"
    for c in st.session_state.calcificacoes_isoladas:
        if c['lado'] == "Esquerdo" and "comum" in c['topografia']:
            txt_comum_esq += " Identificam-se calcificações parietais isoladas sem repercussão hemodinâmica."

    txt_bulbo_esq = "Bulbo carotídeo esquerdo pérvio, com diâmetro e trajeto conservados."
    tem_achado_bulbo_esq = False
    for na in [x for x in st.session_state.lesoes_nao_ateromatosas if x['lado'] == "Esquerdo" and "bulbo" in x['vaso'].lower()]:
        if na.get('categoria') == 'tortuosidade':
            txt_bulbo_esq += " " + texto_tortuosidade_report(na)
        else:
            suf_h = "com alteração hemodinâmica local" if na.get('hemo') else "sem repercussão hemodinâmica"
            txt_bulbo_esq += f" Identifica-se espessamento parietal sugestivo de processo inflamatório, medindo {na.get('medida', 0)} mm, {suf_h}."
        tem_achado_bulbo_esq = True
    for inc in [x for x in st.session_state.lesoes_incipientes if "bulbo carotídeo esquerdo" in x['vaso'].lower()]:
        txt_bulbo_esq += f" Identifica-se espessamento focal da camada médio-intimal no {inc['localizacao']}, medindo {inc['espessura']} mm."
        tem_achado_bulbo_esq = True
    for p in [x for x in st.session_state.lista_placas if "bulbo carotídeo esquerdo" in x['vaso'].lower()]:
        suffix_pr = f" ({p['plaque_rads']})" if p['plaque_rads'] else ""
        comp = p['composicao_texto'].lower().removeprefix("placa ")
        txt_bulbo_esq += f" Apresenta {desc_placa(p, comp)} com superfície {p['superficie_texto'].lower()}{suffix_pr}{_hemo_placa_origem(p, culpada_origem_esq, sufixo_hemo_aci_esq, 'esquerda')}"
        tem_achado_bulbo_esq = True
    for p in [x for x in st.session_state.lista_placas if "bifurcação carotídea esquerda" in x['vaso'].lower()]:
        suffix_pr = f" ({p['plaque_rads']})" if p['plaque_rads'] else ""
        comp = p['composicao_texto'].lower().removeprefix("placa ")
        txt_bulbo_esq += f" Na bifurcação carotídea esquerda: {desc_placa(p, comp)} com superfície {p['superficie_texto'].lower()}{suffix_pr}{_hemo_placa_origem(p, culpada_origem_esq, sufixo_hemo_aci_esq, 'esquerda')}"
        tem_achado_bulbo_esq = True
    for c in st.session_state.calcificacoes_isoladas:
        if c['lado'] == "Esquerdo" and "bulbo" in c['topografia']:
            txt_bulbo_esq += " Identificam-se calcificações parietais isoladas sem repercussão hemodinâmica."
            tem_achado_bulbo_esq = True
    for c in st.session_state.calcificacoes_isoladas:
        if c['lado'] == "Esquerdo" and "bifurcação" in c['topografia']:
            txt_bulbo_esq += " Identificam-se calcificações parietais isoladas na bifurcação carotídea esquerda, sem repercussão hemodinâmica."
            tem_achado_bulbo_esq = True
    if not tem_achado_bulbo_esq:
        txt_bulbo_esq += " Sem evidências de placas ou alterações estruturais."

    placas_aci_esq = [p for p in st.session_state.lista_placas if "interna esquerda" in p['vaso'].lower()]
    if (culpada_origem_esq is not None and "carótida interna" not in culpada_origem_esq['vaso'].lower()
            and estado_aci_esq == "Pérvia (Calcular por Velocidade)"):
        _loc = "do bulbo carotídeo" if "bulbo" in culpada_origem_esq['vaso'].lower() else "da bifurcação carotídea"
        sufixo_hemo_aci_esq = f"com aceleração de fluxo em sua origem atribuída à placa {_loc} descrita acima."
    nas_aci_esq = [x for x in st.session_state.lesoes_nao_ateromatosas if x['lado'] == "Esquerdo" and "interna" in x['vaso'].lower()]
    calcs_aci_esq = [c for c in st.session_state.calcificacoes_isoladas if c['lado'] == "Esquerdo" and "interna" in c['topografia']]
    incs_aci_esq = [x for x in st.session_state.lesoes_incipientes if "interna esquerda" in x['vaso'].lower()]

    if estado_aci_esq in ["Oclusão", "Suboclusão"]:
        if placas_aci_esq:
            p = placas_aci_esq[0]
            suffix_pr = f" ({p['plaque_rads']})" if p['plaque_rads'] else ""
            comp_aci_esq = p['composicao_texto'].lower().removeprefix("placa ")
            txt_aci_esq = f"Artéria carótida interna esquerda apresentando {desc_placa(p, comp_aci_esq)} com superfície {p['superficie_texto'].lower()}{suffix_pr}, {sufixo_hemo_aci_esq}"
        else:
            txt_aci_esq = f"Artéria carótida interna esquerda {sufixo_hemo_aci_esq}"
    elif placas_aci_esq:
        p = placas_aci_esq[0]
        suffix_pr = f" ({p['plaque_rads']})" if p['plaque_rads'] else ""
        comp_aci_esq = p['composicao_texto'].lower().removeprefix("placa ")
        if vps_aci_esq == 0.0 and not tort_hemo_aci_esq:
            txt_aci_esq = f"Artéria carótida interna esquerda pérvia. Apresenta {desc_placa(p, comp_aci_esq)} com superfície {p['superficie_texto'].lower()}{suffix_pr}, sem repercussão hemodinâmica, denotando redução luminal inferior a 50%. Mantém {txt_fluxo_normal_aci}"
        else:
            txt_aci_esq = f"Artéria carótida interna esquerda pérvia, apresentando {desc_placa(p, comp_aci_esq)} com superfície {p['superficie_texto'].lower()}{suffix_pr}, {sufixo_hemo_aci_esq}"
    else:
        txt_aci_esq = f"Artéria carótida interna esquerda pérvia, {sufixo_hemo_aci_esq}"
    for inc in incs_aci_esq:
        txt_aci_esq += f" Identifica-se espessamento focal da camada médio-intimal no {inc['localizacao']}, medindo {inc['espessura']} mm."
    for na in nas_aci_esq:
        if na.get('categoria') == 'tortuosidade':
            txt_aci_esq += " " + texto_tortuosidade_report(na)
        else:
            suf_h = "com alteração hemodinâmica local" if na.get('hemo') else "sem repercussão hemodinâmica"
            txt_aci_esq += f" Identifica-se espessamento parietal sugestivo de processo inflamatório, medindo {na.get('medida', 0)} mm, {suf_h}."
    for c in calcs_aci_esq:
        txt_aci_esq += " Identificam-se calcificações parietais isoladas sem repercussão hemodinâmica."

    # --- COLETA DA IMPRESSÃO DIAGNÓSTICA ---
    impressao_linhas = []
    tem_achado = False
    cmi_alterado = (cmi_dir > 0.9 or cmi_esq > 0.9)
    tem_placa = len(st.session_state.lista_placas) > 0

    if cmi_dir > 0.9 and cmi_esq > 0.9:
        impressao_linhas.append("– Espessamento do complexo médio-intimal bilateralmente.")
        tem_achado = True
    elif cmi_dir > 0.9:
        impressao_linhas.append("– Espessamento do complexo médio-intimal à direita.")
        tem_achado = True
    elif cmi_esq > 0.9:
        impressao_linhas.append("– Espessamento do complexo médio-intimal à esquerda.")
        tem_achado = True

    for _lado_txt, _sinais in [("direita", ostial_acc_dir), ("esquerda", ostial_acc_esq)]:
        if _sinais:
            impressao_linhas.append(f"– Sinais indiretos de possível lesão estenótica ostial/proximal da artéria carótida comum {_lado_txt}. "
                                    "Sugere-se complementação com angiotomografia ou angiorressonância.")
            tem_achado = True

    for na in st.session_state.lesoes_nao_ateromatosas:
        tem_achado = True
        if na.get('categoria') == 'tortuosidade':
            impressao_linhas.append(impressao_tortuosidade_text(na))
        else:
            impressao_linhas.append(f"– Alterações sugestivas de processo inflamatório (vasculite) na {na.get('vaso','').lower()} {na.get('lado','').lower()}.")

    for inc in st.session_state.lesoes_incipientes:
        impressao_linhas.append(f"– Alteração ateromatosa incipiente na {inc['vaso'].lower()} ({inc['localizacao']}), medindo {inc['espessura']} mm.")
        tem_achado = True

    for p in st.session_state.lista_placas:
        tem_achado = True
        v_nome = p['vaso'].lower()
        _dir = "direit" in v_nome
        _culp = culpada_origem_dir if _dir else culpada_origem_esq
        _origem_aci = any(k in v_nome for k in ("bulbo carotídeo", "bifurcação carotídea", "carótida interna"))
        _nota_origem = ""
        if _origem_aci and _culp is not None:
            # há estenose significativa na origem da ACI: só a placa responsável recebe o grau
            if p is _culp:
                status_hemo = status_aci_dir_limpo if _dir else status_aci_esq_limpo
                if "carótida interna" not in v_nome:
                    _nota_origem = f" (origem da artéria carótida interna {'direita' if _dir else 'esquerda'})"
            else:
                status_hemo = "Velocidade Não Informada"
        elif "interna" in v_nome:
            status_hemo = status_aci_dir_limpo if _dir else status_aci_esq_limpo
        elif _origem_aci:
            status_hemo = "Velocidade Não Informada"
        elif "carótida comum" in v_nome:
            _st_acc, _ = classificar_estenose_acc(p)
            status_hemo = "Estenose > 50%" if _st_acc == "Estenose ≥ 50%" else "Velocidade Não Informada"
        else:
            status_hemo = "Velocidade Não Informada"

        _masc = v_nome.startswith("bulbo")
        _na, _da = ("no", "do") if _masc else ("na", "da")
        _difusa = " difusa" if p.get("morfologia") == "Difusa" else ""
        pr_str = p.get('plaque_rads') or ""
        try:
            pr_num = int(pr_str.split("Plaque-RADS")[1].strip()) if "Plaque-RADS" in pr_str else 0
        except (ValueError, IndexError):
            pr_num = 0
        risk_note = f", com achados sugestivos de risco de instabilidade plaqueária ({pr_str})" if pr_num >= 4 else ""

        if "Oclusão" in status_hemo:
            impressao_linhas.append(f"– Placa de ateroma{_difusa} determinando oclusão completa {_da} {v_nome}{_nota_origem}{risk_note}.")
        elif "Suboclusão" in status_hemo:
            impressao_linhas.append(f"– Placa de ateroma{_difusa} determinando suboclusão {_da} {v_nome}{_nota_origem}{risk_note}.")
        elif "Normal" in status_hemo or "< 50%" in status_hemo or "Velocidade Não Informada" in status_hemo or "Tortuosidade" in status_hemo:
            impressao_linhas.append(f"– Placa de ateroma{_difusa} discreta {_na} {v_nome}{_nota_origem}{risk_note}.")
        else:
            pct = status_hemo.replace('Estenose de ', '').replace('Estenose ', '')
            pct_frase = "estenose superior a 50%" if pct == "> 50%" else f"estenose de {pct}"
            impressao_linhas.append(f"– Placa de ateroma{_difusa} determinando {pct_frase} {_na} {v_nome}{_nota_origem}{risk_note}.")

    has_bulbo_dir = any(c['lado'] == "Direito" and c['topografia'] == "bulbo carotídeo" for c in st.session_state.calcificacoes_isoladas)
    has_bulbo_esq = any(c['lado'] == "Esquerdo" and c['topografia'] == "bulbo carotídeo" for c in st.session_state.calcificacoes_isoladas)
    if has_bulbo_dir and has_bulbo_esq:
        impressao_linhas.append("– Calcificações parietais isoladas sem repercussão hemodinâmica nos bulbos carotídeos bilateralmente.")
        tem_achado = True
        for c in [x for x in st.session_state.calcificacoes_isoladas if x['topografia'] != "bulbo carotídeo"]:
            prep = "na" if c['topografia'].startswith("artéria") else "no"
            impressao_linhas.append(f"– Calcificações parietais isoladas sem repercussão hemodinâmica {prep} {c['topografia']} {c['lado'].lower()}.")
            tem_achado = True
    else:
        for c in st.session_state.calcificacoes_isoladas:
            prep = "na" if c['topografia'].startswith("artéria") else "no"
            impressao_linhas.append(f"– Calcificações parietais isoladas sem repercussão hemodinâmica {prep} {c['topografia']} {c['lado'].lower()}.")
            tem_achado = True

    _STATUS_HEMO_SIG = {
        "Oclusão", "Suboclusão",
        "Estenose de 50-59%", "Estenose de 60-69%", "Estenose de 70-79%", "Estenose de 80-89%",
        "Estenose de 70-89%", "Estenose > 90%", "Estenose de 50-69%", "Estenose ≥ 70%",
        "Tortuosidade com Repercussão Hemodinâmica",
        "Sinal de Roubo Latente da Subclávia", "Sinal de Roubo Parcial da Subclávia",
        "Sinal de Roubo Total da Subclávia", "Estenose de Vertebral (>50%)"
    }
    _status_vert_dir_chk, _ = avaliar_vertebral(espectro_vert_dir, vps_vert_dir)
    _status_vert_esq_chk, _ = avaliar_vertebral(espectro_vert_esq, vps_vert_esq)
    _tem_hemo_sig = (
        status_aci_dir_limpo in _STATUS_HEMO_SIG or
        status_aci_esq_limpo in _STATUS_HEMO_SIG or
        _status_vert_dir_chk in _STATUS_HEMO_SIG or
        _status_vert_esq_chk in _STATUS_HEMO_SIG or
        any(na.get('hemo') for na in st.session_state.lesoes_nao_ateromatosas) or
        any(classificar_estenose_acc(p)[0] == "Estenose ≥ 50%" for p in st.session_state.lista_placas
            if "carótida comum" in p['vaso'].lower())
    )
    if not _tem_hemo_sig and not (ostial_acc_dir or ostial_acc_esq):
        impressao_linhas.append("– Parâmetros compatíveis com ausência de lesões hemodinamicamente significativas no território arterial carotídeo-vertebral extracraniano.")


    obs_ativas = []
    if incluir_observacoes:
        if cmi_alterado:
            obs_ativas.append(
                "O espessamento do complexo médio-intimal carotídeo é considerado marcador de aterosclerose subclínica "
                "e associa-se a aumento do risco de eventos cardiovasculares, devendo sua interpretação ser integrada ao "
                "contexto clínico e aos demais fatores de risco do paciente. Referências: Mannheim Carotid Intima-Media "
                "Thickness Consensus (2004–2006); ESC/EAS Guidelines for the Management of Dyslipidaemias (2021)."
            )
        if st.session_state.lesoes_incipientes:
            obs_ativas.append(
                "A presença de lesão ateromatosa incipiente, embora sem repercussão hemodinâmica significativa, "
                "constitui marcador de aterosclerose subclínica e possui relevância na estratificação do risco "
                "cardiovascular global, devendo ser considerada em conjunto com os demais fatores de risco e "
                "achados clínicos do paciente."
            )
        if tem_placa:
            obs_ativas.append(
                f"A presença de placa aterosclerótica carotídea, independentemente do grau de estenose, caracteriza "
                f"aterosclerose subclínica e constitui fator agravante de risco cardiovascular, devendo ser considerada "
                f"na estratificação global do risco cardiovascular, conforme a Diretriz Brasileira de Dislipidemias e "
                f"Prevenção da Aterosclerose – {ano_dislipidemia}."
            )
        if any(p['plaque_rads'] is not None for p in st.session_state.lista_placas):
            obs_ativas.append(
                "A classificação Plaque-RADS padroniza a caracterização ultrassonográfica das placas carotídeas, "
                "incorporando aspectos morfológicos relacionados à vulnerabilidade da placa e fornecendo informação "
                "complementar ao grau de estenose na estratificação do risco de eventos cerebrovasculares. Referências: "
                "Plaque-RADS™ Consensus Statement (2023); recomendações da Society of Radiologists in Ultrasound para "
                "avaliação ultrassonográfica da doença carotídea."
            )

    # Monta texto de obs para marcador
    obs_texto_linhas = []
    for i, obs in enumerate(obs_ativas):
        prefix = "– Observação: " if len(obs_ativas) == 1 else f"– Observação {i+1}: "
        obs_texto_linhas.append(prefix + obs)

    # --- DICIONÁRIO DE MARCADORES ---
    ace_dir_frase = f"Artéria carótida externa direita {(ace_dir if ace_dir.endswith('.') else ace_dir + '.').lower()}"
    ace_esq_frase = f"Artéria carótida externa esquerda {(ace_esq if ace_esq.endswith('.') else ace_esq + '.').lower()}"
    marcadores = {
        "{{nome}}": nome.strip(),
        "{{tecnica}}": texto_tecnica_final,
        "{{cmi_dir}}": str(cmi_dir),
        "{{cmi_esq}}": str(cmi_esq),
        "{{acc_dir}}": txt_comum_dir,
        "{{bulbo_dir}}": txt_bulbo_dir,
        "{{aci_dir}}": txt_aci_dir,
        "{{ace_dir}}": ace_dir_frase,
        "{{vertebral_dir}}": texto_vert_dir,
        "{{acc_esq}}": txt_comum_esq,
        "{{bulbo_esq}}": txt_bulbo_esq,
        "{{aci_esq}}": txt_aci_esq,
        "{{ace_esq}}": ace_esq_frase,
        "{{vertebral_esq}}": texto_vert_esq,
        "{{impressao}}": "\n".join(impressao_linhas),
        "{{observacoes}}": "\n".join(obs_texto_linhas),
        "{{medico}}": nome_medico,
        "{{crm}}": f"CRM-{crm_uf} {crm_medico}" if crm_medico else "",
        "{{rqe}}": f"RQE {rqe_medico}" if rqe_medico else "",
    }

    # --- GERAÇÃO DO DOCUMENTO ---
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

    if template_usuario.strip():
        # MODO TEMPLATE: substituição de marcadores
        if nome_clinica:
            p_cl = doc.add_paragraph()
            p_cl.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r_cl = p_cl.add_run(nome_clinica.upper())
            r_cl.bold = True
            r_cl.font.size = Pt(tamanho_fonte + 2)
        for linha_tmpl in template_usuario.split("\n"):
            texto_sub = linha_tmpl
            for marcador, valor in marcadores.items():
                texto_sub = texto_sub.replace(marcador, valor)
            for sub_linha in texto_sub.split("\n"):
                if sub_linha.strip():
                    adicionar_texto_esquerda(sub_linha)
    else:
        # MODO PADRÃO: layout estruturado existente
        if nome_clinica:
            p_cl = doc.add_paragraph()
            p_cl.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r_cl = p_cl.add_run(nome_clinica.upper())
            r_cl.bold = True
            r_cl.font.size = Pt(tamanho_fonte + 2)
            doc.add_paragraph().paragraph_format.space_after = Pt(12)

        adicionar_titulo('DUPLEX SCAN DAS ARTÉRIAS CARÓTIDAS E VERTEBRAIS')
        if nome.strip():
            adicionar_texto_esquerda(f"Paciente: {nome.strip()}")
        adicionar_texto_esquerda(texto_tecnica_final, bold_prefix="Técnica: ")
        adicionar_subtitulo('RELATÓRIO')
        adicionar_subtitulo('LADO DIREITO')
        adicionar_texto_esquerda(txt_comum_dir)
        adicionar_texto_esquerda(txt_bulbo_dir)
        adicionar_texto_esquerda(txt_aci_dir)
        adicionar_texto_esquerda(ace_dir_frase)
        adicionar_texto_esquerda(texto_vert_dir)
        adicionar_subtitulo('LADO ESQUERDO')
        adicionar_texto_esquerda(txt_comum_esq)
        adicionar_texto_esquerda(txt_bulbo_esq)
        adicionar_texto_esquerda(txt_aci_esq)
        adicionar_texto_esquerda(ace_esq_frase)
        adicionar_texto_esquerda(texto_vert_esq)

        if quebrar_pagina_diag:
            doc.add_page_break()
        adicionar_subtitulo('IMPRESSÃO DIAGNÓSTICA')
        for linha in impressao_linhas:
            adicionar_texto_esquerda(linha)

        total_obs = len(obs_ativas)
        if total_obs == 1:
            adicionar_texto_esquerda(obs_ativas[0], bold_prefix="– Observação: ", italico=True, fonte_menor=True)
        elif total_obs > 1:
            for i, obs in enumerate(obs_ativas):
                adicionar_texto_esquerda(obs, bold_prefix=f"– Observação {i+1}: ", italico=True, fonte_menor=True)

    # Bloco de Assinatura (comum a ambos os modos)
    if incluir_assinatura and (nome_medico or crm_medico):
        doc.add_paragraph().paragraph_format.space_before = Pt(36)
        p_assinatura = doc.add_paragraph()
        p_assinatura.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if nome_medico:
            run_n = p_assinatura.add_run(f"{nome_medico}\n")
            run_n.bold = True
        if crm_medico:
            p_assinatura.add_run(f"CRM-{crm_uf} {crm_medico}\n")
        if rqe_medico:
            p_assinatura.add_run(f"RQE {rqe_medico}")

    buffer = BytesIO()
    doc.save(buffer)
    buffer.seek(0)

    st.success("Laudo integrado gerado com sucesso!")

    # Visualização do laudo na própria página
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
                    celulas = ["".join(n.text or "" for n in tc.iter() if n.tag.endswith('}t')).strip()
                               for tc in tr.findall(_qn('w:tc'))]
                    celulas = [c for c in celulas if c]
                    if celulas:
                        linhas_viz.append("   |   ".join(celulas))
        texto_visualizacao = "\n".join(linhas_viz)
        st.markdown("## 👁️ Visualização do Laudo")
        st.text_area(
            "Laudo Gerado",
            value=texto_visualizacao,
            height=700
        )

    # Download DOCX
    if modo_saida in ["Somente DOCX", "Visualização + DOCX"]:
        st.download_button(
            label="📥 Baixar Laudo Formatado (.docx)",
            data=buffer,
            file_name="Laudo_Vascular_Completo.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )
