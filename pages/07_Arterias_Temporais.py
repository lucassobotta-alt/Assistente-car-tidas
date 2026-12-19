# pages/07_Arterias_Temporais.py
"""
Página: Duplex Scan das Artérias Temporais (e axilares) — pesquisa de arterite de células gigantes.

Achados por segmento: sinal do halo, sinal de compressão, espessura médio-intimal (EMI),
estenose/oclusão e ateromatose. Calcula o Halo Count (6 segmentos temporais + 2 axilares).

Cortes de EMI (técnica sem compressão): Schäfer et al., Rheumatology 2017 —
temporal comum 0,42; ramo frontal 0,34; ramo parietal 0,29; facial 0,37; axilar 1,0 mm.
Subclávia: 1,0 mm (Bull Haaversen et al., Front Med 2022).
Técnica com compressão (paredes somadas): cortes clinicamente ótimos de Seitz et al.,
Front Med 2024 — temporal comum 1,01; frontal 0,82; parietal 0,69 mm.

Lógica 100% por regras (sem API).
"""

import streamlit as st
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from io import BytesIO

EST_MOD = 2.0   # razão de VPS ≥ 2,0 → estenose ≥ 50%

# (chave, nome, grupo, corte sem compressão, corte com compressão)
SEGMENTOS = [
    ("tsc", "artéria temporal superficial comum", "cranial", 0.42, 1.01),
    ("fro", "ramo frontal da artéria temporal superficial", "cranial", 0.34, 0.82),
    ("par", "ramo parietal da artéria temporal superficial", "cranial", 0.29, 0.69),
    ("fac", "artéria facial", "cranial", 0.37, None),
    ("axi", "artéria axilar", "grandes vasos", 1.0, None),
    ("sub", "artéria subclávia", "grandes vasos", 1.0, None),
]
HALO_COUNT = ("tsc", "fro", "par", "axi")   # 3 temporais + axilar, por lado → 8 segmentos
OPCIONAIS = ("fac", "sub")
TECNICAS = ["Sem compressão (Schäfer 2017)", "Com compressão — paredes somadas (Seitz 2024)"]
LADOS = ["direita", "esquerda"]
LESOES = ["Nenhuma", "Estenose", "Oclusão"]


def fmt(x, casas=2):
    return f"{x:.{casas}f}".replace(".", ",")


def juntar(itens):
    itens = [i for i in itens if i]
    if len(itens) <= 1:
        return "".join(itens)
    return ", ".join(itens[:-1]) + " e " + itens[-1]


def corte(chave, tecnica):
    _, _, _, c_sem, c_com = next(s for s in SEGMENTOS if s[0] == chave)
    if tecnica == TECNICAS[1]:
        return c_com if c_com is not None else c_sem
    return c_sem


def avaliar_segmento(chave, s, tecnica):
    """Retorna dict com flags: vasculitico, emi_acima, emi_ateroma."""
    c = corte(chave, tecnica)
    emi = s.get("emi") or 0.0
    emi_acima = bool(emi) and emi > c
    # EMI acima do corte em segmento com placa e sem halo: não conta como vasculite
    emi_ateroma = emi_acima and s.get("placa") and not s.get("halo")
    vasc = bool(s.get("halo")) or (bool(s.get("compressao")) and not s.get("placa")) or (emi_acima and not emi_ateroma)
    return {"vasculitico": vasc, "emi_acima": emi_acima, "emi_ateroma": emi_ateroma, "corte": c}


def halo_count(dados):
    return sum(1 for lado in LADOS for k in HALO_COUNT
               if dados.get(lado, {}).get(k, {}).get("avaliado", True) and dados[lado][k].get("halo"))


def montar_laudo(dados, tecnica, cortico, obs):
    rel, conc = [], []
    vasc = {"cranial": [], "grandes vasos": []}
    nao_aval, ateroma_alerta, estenoses, normais = [], [], [], []

    for k, nome, grupo, *_ in SEGMENTOS:
        for lado in LADOS:
            s = dados.get(lado, {}).get(k)
            if s is None or (k in OPCIONAIS and not s.get("incluir")):
                continue
            nome_l = f"{nome} {lado}"
            if not s.get("avaliado", True):
                nao_aval.append(nome_l)
                continue
            a = avaliar_segmento(k, s, tecnica)
            partes = []
            if s.get("halo"):
                partes.append("espessamento parietal hipoecoico, homogêneo e concêntrico (sinal do halo), "
                              "identificado nos planos longitudinal e transversal")
            if s.get("compressao"):
                partes.append("parede persistentemente visível à compressão (sinal de compressão positivo)")
            if s.get("emi"):
                partes.append(f"espessura médio-intimal de {fmt(s['emi'])} mm"
                              + (f" (acima do valor de referência de {fmt(a['corte'])} mm)" if a["emi_acima"]
                                 else f" (valor de referência: {fmt(a['corte'])} mm)"))
            if s.get("placa"):
                partes.append("placa ateromatosa parietal")
            les = s.get("lesao", "Nenhuma")
            if les == "Estenose":
                r = (s["psv_les"] / s["psv_pre"]) if s.get("psv_les") and s.get("psv_pre") else None
                t = "aceleração focal do fluxo com aliasing"
                if r is not None:
                    t += (f" (VPS de {fmt(s['psv_les'], 0)} cm/s, razão de {fmt(r)}"
                          + (", compatível com estenose ≥ 50%" if r >= EST_MOD else "") + ")")
                partes.append(t)
                estenoses.append(("estenose ≥ 50% na " if r is not None and r >= EST_MOD else "aceleração focal do fluxo na ")
                                 + nome_l)
            elif les == "Oclusão":
                partes.append("ausência de fluxo detectável em segmento, compatível com oclusão")
                estenoses.append("oclusão da " + nome_l)

            if partes:
                rel.append(f"{nome_l[0].upper() + nome_l[1:]}: " + "; ".join(partes) + ".")
            else:
                normais.append(nome_l)
            if a["vasculitico"]:
                vasc[grupo].append(nome_l)
            if a["emi_ateroma"]:
                ateroma_alerta.append(nome_l)

    if normais:
        total = sum(1 for lado in LADOS for k, *_ in SEGMENTOS
                    if dados.get(lado, {}).get(k) is not None
                    and not (k in OPCIONAIS and not dados[lado][k].get("incluir")))
        sufixo = (" com paredes finas e regulares, sem sinal do halo, sinal de compressão negativo "
                  "e fluxo laminar ao estudo Doppler.")
        if len(normais) == total:
            grupos = ["artérias temporais superficiais (segmento comum e ramos frontal e parietal)"]
            if any(dados.get(l, {}).get("fac", {}).get("incluir") for l in LADOS):
                grupos.append("artérias faciais")
            grupos.append("artérias axilares")
            if any(dados.get(l, {}).get("sub", {}).get("incluir") for l in LADOS):
                grupos.append("artérias subclávias")
            _g = juntar(grupos)
            rel.insert(0, _g[0].upper() + _g[1:] + ", bilateralmente," + sufixo)
        else:
            rel.append("Demais segmentos avaliados (" + juntar(normais) + ")" + sufixo)
    for n in nao_aval:
        rel.append(f"Segmento não caracterizado adequadamente ao método: {n}.")

    hc = halo_count(dados)
    rel.append(f"Halo Count: {hc} de 8 segmentos (artérias temporais superficiais comuns, ramos frontais e "
               f"parietais e artérias axilares, bilateralmente).")

    if cortico.get("em_uso"):
        dias = cortico.get("dias")
        rel.append("Paciente em uso de glicocorticoide" + (f" há {dias} dia(s)" if dias else "") + ".")

    if obs.strip():
        rel.append(obs.strip())

    # Conclusões
    if vasc["cranial"] or vasc["grandes vasos"]:
        locais = []
        if vasc["cranial"]:
            locais.append("acometimento cranial (" + juntar(vasc["cranial"]) + ")")
        if vasc["grandes vasos"]:
            locais.append("acometimento de grandes vasos (" + juntar(vasc["grandes vasos"]) + ")")
        conc.append("Achados ultrassonográficos compatíveis com vasculite de células gigantes, com "
                    + " e ".join(locais) + ", a serem correlacionados com o quadro clínico e laboratorial.")
        conc.append(f"Halo Count: {hc}/8.")
    else:
        t = "Ausência de sinais ultrassonográficos de vasculite nas artérias avaliadas."
        if cortico.get("em_uso") and (cortico.get("dias") or 0) > 7:
            t += (" Exame realizado após mais de uma semana de glicocorticoide: a regressão dos achados "
                  "parietais pode reduzir a sensibilidade do método, não afastando o diagnóstico.")
        elif cortico.get("em_uso"):
            t += " Exame realizado na vigência de glicocorticoide, o que pode reduzir a sensibilidade do método."
        conc.append(t)
    if estenoses:
        _e = juntar(estenoses)
        conc.append(_e[0].upper() + _e[1:] + ".")
    if ateroma_alerta:
        conc.append("Espessamento parietal associado a placa ateromatosa, sem sinal do halo, em "
                    + juntar(ateroma_alerta) + ": achado atribuível à aterosclerose, de interpretação cautelosa.")
    if nao_aval:
        conc.append("Segmentos não caracterizados: " + juntar(nao_aval) + ".")

    tecnica_txt = ("Exame realizado com transdutor linear de alta frequência, em modo B, com mapeamento de fluxo "
                   "em cores e análise espectral, com avaliação bilateral das artérias temporais superficiais "
                   "(segmento comum e ramos frontal e parietal) e das artérias axilares, nos planos longitudinal "
                   "e transversal, incluindo pesquisa do sinal de compressão. Espessura médio-intimal medida "
                   + ("sem compressão, com valores de referência de Schäfer et al. (2017)." if tecnica == TECNICAS[0]
                      else "com compressão (paredes somadas), com valores de referência de Seitz et al. (2024)."))
    return tecnica_txt, rel, conc


def laudo_texto(tecnica, relatorio, conclusao):
    linhas = ["DUPLEX SCAN DAS ARTÉRIAS TEMPORAIS E AXILARES", "", "TÉCNICA:", tecnica, "", "RELATÓRIO:"]
    linhas += relatorio
    linhas += ["", "IMPRESSÃO DIAGNÓSTICA:"]
    linhas += [f"- {c}" for c in conclusao]
    return "\n".join(linhas)


# ---------------------------------------------------------------------
# Interface (padrão das demais páginas do app)
# ---------------------------------------------------------------------
UFS = ["AC", "AL", "AP", "AM", "BA", "CE", "DF", "ES", "GO", "MA", "MT", "MS", "MG", "PA", "PB",
       "PR", "PE", "PI", "RJ", "RN", "RS", "RO", "RR", "SC", "SP", "SE", "TO"]


st.title("🩺 Assistente de Laudos: Duplex Scan das Artérias Temporais")

# --- SIDEBAR ---
with st.sidebar:
    st.markdown("## ⚙️ Painel de Controle")

    st.markdown("### 📚 Referências Científicas")
    st.markdown(
        "📄 <a href='https://pubmed.ncbi.nlm.nih.gov/28431106/' target='_blank'>"
        "Schäfer VS et al. IMT cut-off values in GCA (Rheumatology, 2017)</a><br>"
        "📄 <a href='https://www.frontiersin.org/journals/medicine/articles/10.3389/fmed.2024.1389655' target='_blank'>"
        "Seitz L et al. IMT cut-offs with compression technique (Front Med, 2024)</a><br>"
        "📄 EULAR recommendations for imaging in large vessel vasculitis",
        unsafe_allow_html=True
    )

    st.markdown("---")
    st.markdown("### 📝 Formatação Externa (.docx)")
    fonte_doc = st.selectbox("Família da Fonte:", ["Arial", "Calibri", "Times New Roman"], key="at_fonte")
    tamanho_fonte = st.slider("Tamanho do Texto (pt):", 10, 14, 11, key="at_tam")
    espacamento_linhas = st.slider("Espaçamento entre Linhas:", 1.0, 1.5, 1.15, step=0.05, key="at_esp")
    quebrar_pagina_diag = st.toggle("Separar Impressão em Nova Página", value=False, key="at_qpd")
    modo_saida = st.radio("Modo de saída:", ["Somente DOCX", "Somente Visualização", "Visualização + DOCX"],
                          index=2, key="at_saida")

    st.markdown("---")
    st.markdown("### ✍️ Identidade & Assinatura")
    nome_clinica = st.text_input("Cabeçalho / Nome da Clínica:",
                                 placeholder="Ex: Instituto de Diagnóstico Vascular", key="at_clinica")
    nome_medico = st.text_input("Nome do Médico:", "Lucas Santos Guimarães", key="at_medico")
    _c1, _c2 = st.columns([2, 1])
    with _c1:
        crm_medico = st.text_input("CRM:", "4061", key="at_crm")
    with _c2:
        crm_uf = st.selectbox("UF", UFS, index=25, key="at_uf")
    rqe_medico = st.text_input("RQE:", "", key="at_rqe")
    incluir_assinatura = st.toggle("Incluir assinatura / carimbo no laudo", value=False, key="at_assin")
    incluir_cabecalho = st.toggle("Incluir cabeçalho institucional no laudo", value=False, key="at_cabecalho")

    st.markdown("---")
    _AT_SIDEBAR_KEYS = {
        "at_fonte", "at_tam", "at_esp", "at_qpd", "at_saida", "at_clinica", "at_medico", "at_crm",
        "at_uf", "at_rqe", "at_assin", "at_cabecalho", "at_rodape_tog", "at_rodape_url", 
    }
    if st.button("🔄 Resetar Todos os Parâmetros", use_container_width=True, type="secondary"):
        for _k in [k for k in st.session_state if k.startswith("at_") and k not in _AT_SIDEBAR_KEYS]:
            del st.session_state[_k]
        st.toast("🔄 Todos os dados clínicos foram limpos!")
        st.rerun()

    st.markdown("---")
    st.markdown("### 🔗 Rodapé do Documento")
    incluir_rodape_link = st.toggle("Incluir nota de rodapé com link do sistema", value=False, key="at_rodape_tog")
    rodape_url = ""
    if incluir_rodape_link:
        rodape_url = st.text_input("URL do sistema:", placeholder="Ex: https://seu-app.streamlit.app",
                                   key="at_rodape_url")

# --- CABEÇALHO INSTITUCIONAL (opcional) ---
cab_nome = cab_solicitante = cab_convenio = cab_idade = cab_dn = cab_data_exame = ""
if incluir_cabecalho:
    st.markdown("### 🏥 Cabeçalho do Laudo")
    _cb1, _cb2 = st.columns(2)
    with _cb1:
        cab_nome = st.text_input("NOME:", key="at_cab_nome")
        cab_solicitante = st.text_input("Solicitante: Dr.", key="at_cab_sol")
        cab_convenio = st.text_input("Convênio:", key="at_cab_conv")
    with _cb2:
        cab_idade = st.text_input("Idade (anos):", key="at_cab_idade")
        cab_dn = st.text_input("DN:", key="at_cab_dn")
        cab_data_exame = st.text_input("Data do exame:", key="at_cab_data")
    st.markdown("---")

nome_paciente = st.text_input("Nome do Paciente:", "", key="at_paciente")
st.markdown("---")


# =========================================================
# 1. TÉCNICA E CONTEXTO
# =========================================================
st.markdown("### 1. Técnica e Contexto")
_t1, _t2 = st.columns(2)
tecnica_emi = _t1.radio("Medida da EMI", TECNICAS, key="at_tecnica")
cortico = {"em_uso": _t2.toggle("Em uso de glicocorticoide", value=False, key="at_cortico")}
if cortico["em_uso"]:
    cortico["dias"] = _t2.number_input("Há quantos dias?", 0, 3650, 0, 1, key="at_cortico_dias")
    if cortico["dias"] > 7:
        _t2.warning("Mais de 7 dias de corticoide: os achados das temporais podem já ter regredido.")
incluir_opc = {}
_o1, _o2 = st.columns(2)
incluir_opc["fac"] = _o1.checkbox("Incluir artérias faciais", key="at_inc_fac")
incluir_opc["sub"] = _o2.checkbox("Incluir artérias subclávias", key="at_inc_sub")
st.markdown("---")

# =========================================================
# 2. SEGMENTOS
# =========================================================
st.markdown("### 2. Segmentos Arteriais")
dados = {lado: {} for lado in LADOS}
_abas = st.tabs(["🔴 Direita", "🔵 Esquerda"])
for _aba, lado in zip(_abas, LADOS):
    with _aba:
        for k, nome, grupo, *_ in SEGMENTOS:
            if k in OPCIONAIS and not incluir_opc[k]:
                continue
            s = {"incluir": True}
            _c = corte(k, tecnica_emi)
            with st.expander(f"{nome[0].upper() + nome[1:]} — corte EMI {fmt(_c)} mm", expanded=False):
                s["avaliado"] = not st.checkbox("Não caracterizada", key=f"at_{lado}_{k}_nc")
                if s["avaliado"]:
                    _a, _b, _cc = st.columns(3)
                    s["halo"] = _a.checkbox("Sinal do halo", key=f"at_{lado}_{k}_halo")
                    s["compressao"] = _b.checkbox("Sinal de compressão", key=f"at_{lado}_{k}_comp")
                    s["placa"] = _cc.checkbox("Placa ateromatosa", key=f"at_{lado}_{k}_placa")
                    s["emi"] = st.number_input("EMI (mm)", 0.0, 5.0, 0.0, 0.01, key=f"at_{lado}_{k}_emi")
                    if s["emi"]:
                        st.caption(("🔺 acima" if s["emi"] > _c else "✅ dentro") + " do valor de referência")
                    s["lesao"] = st.selectbox("Alteração de fluxo", LESOES, key=f"at_{lado}_{k}_les")
                    if s["lesao"] == "Estenose":
                        _p1, _p2 = st.columns(2)
                        s["psv_les"] = _p1.number_input("VPS na lesão (cm/s)", 0.0, 600.0, 0.0, 1.0,
                                                        key=f"at_{lado}_{k}_psv")
                        s["psv_pre"] = _p2.number_input("VPS pré (cm/s)", 0.0, 400.0, 0.0, 1.0,
                                                        key=f"at_{lado}_{k}_psvpre")
            dados[lado][k] = s

st.metric("Halo Count", f"{halo_count(dados)}/8")
st.markdown("---")

obs = st.text_area("Observações adicionais (entram no relatório):", "", key="at_obs")

with st.expander("📐 Critérios utilizados"):
    st.markdown("""
- **Sinal do halo**: espessamento parietal hipoecoico, homogêneo e concêntrico, visível nos dois planos.
- **Sinal de compressão**: parede inflamada permanece visível com a luz colapsada pelo transdutor.
- **EMI sem compressão (Schäfer 2017)**: temporal comum 0,42 · frontal 0,34 · parietal 0,29 · facial 0,37 · axilar 1,0 mm; subclávia 1,0 mm.
- **EMI com compressão (Seitz 2024, clinicamente ótimos)**: temporal comum 1,01 · frontal 0,82 · parietal 0,69 mm. Não misturar as técnicas.
- **Segmento vasculítico**: halo, ou sinal de compressão, ou EMI acima do corte — exceto quando o espessamento se associa a placa sem halo (atribuído à aterosclerose).
- **Halo Count**: número de segmentos com halo entre os 8 (temporais comuns, frontais, parietais e axilares, bilateralmente).
- **Glicocorticoide**: o halo temporal regride em dias a poucas semanas; exame tardio pode ser falso-negativo.
""")

# =========================================================
# 3. GERAÇÃO DO LAUDO
# =========================================================
def construir_laudo_temporais():
    tecnica, relatorio, conclusao = montar_laudo(dados, tecnica_emi, cortico, obs)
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

    add_p("DAS ARTÉRIAS TEMPORAIS E AXILARES", bold_pre="DUPLEX SCAN ", space_after=12)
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


if st.button("🚀 Gerar Laudo de Artérias Temporais", use_container_width=True):
    doc, texto_viz = construir_laudo_temporais()
    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    st.success("Laudo gerado com sucesso!")
    if modo_saida in ["Somente Visualização", "Visualização + DOCX"]:
        st.markdown("## 👁️ Visualização do Laudo")
        st.text_area("Laudo Gerado", value=texto_viz, height=600)
    if modo_saida in ["Somente DOCX", "Visualização + DOCX"]:
        st.download_button(
            "📥 Baixar Laudo de Artérias Temporais (.docx)",
            buf,
            "Laudo_Arterias_Temporais.docx",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True
        )
