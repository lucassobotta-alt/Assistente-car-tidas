"""
Avaliação ultrassonográfica do tecido subcutâneo na investigação de lipedema
(membros inferiores), usada pelo módulo Venoso MMII.

Base: "Critérios Diagnósticos Unificados do Lipedema" (SONIMED/IPEDI, 2026):
- Quantitativo: cutoffs de Amato et al., Phlebology 2021 (pontos I1–I4);
  medida da junção dermo-epidérmica à fáscia profunda, INCLUINDO a derme.
- Qualitativo: classificação LDHC (Vargas et al., 2025) e subtipos de nódulos
  LDHC 3a–3d (Foureaux et al., 2025) — linguagem descritiva, não estadiamento validado.
- O diagnóstico de lipedema é clínico (S2k 2024; Delphi LWA 2026): o laudo
  conclui sempre com "compatível com", nunca com "diagnóstico de".
"""

import streamlit as st

# Pontos de Amato 2021 (código, região, referência anatômica, cutoff em mm, AUC, posição)
PONTOS_MMII = [
    ("I1", "coxa anterior", "entre a crista ilíaca e o polo inferior da patela", 17.9, 0.89, "em pé"),
    ("I2", "região pré-tibial", "ponto médio entre a tuberosidade tibial anterior e o maléolo medial", 11.7, 0.91, "em pé"),
    ("I3", "face lateral da perna", "entre a cabeça da fíbula e o maléolo lateral", 8.4, 0.89, "decúbito lateral"),
    ("I4", "região supramaleolar medial", "5–8 cm acima do maléolo medial", 7.0, 0.77, "decúbito ou em pé"),
]

DERME = ["Preservada", "Espessada"]
JUNCAO = ["Preservada", "Irregular", "Serrilhada"]
SEPTOS = [
    "Lineares e finos, com arquitetura em camadas preservada",
    "Irregulares, com padrão de abaulamento (bulging)",
    "Desorganizados na hipoderme superficial",
    "Ruptura septal com ramificação e verticalização (padrão marmorizado)",
]
SUBTIPOS = {
    "3a": "margens mal definidas, levemente ecogênicos",
    "3b": "margens bem definidas, ecogênicos",
    "3c": "ecogênicos, com área anecoica de permeio",
    "3d": "margens bem definidas, ecogênicos, com discreta sombra acústica posterior",
}
EDEMA = ["Ausente", "Focal", "Difuso"]
MICROVASC = ["Não avaliada", "Sem aumento", "Aumentada"]
LDHC = ["Não atribuir", "LDHC-1", "LDHC-2", "LDHC-3", "LDHC-4"]


def fmt(x, casas=1):
    return f"{x:.{casas}f}".replace(".", ",")


def _lado_nome(m):
    return "direito" if m == "DIREITO" else "esquerdo"


def acima(cod, valor):
    corte = {p[0]: p[3] for p in PONTOS_MMII}[cod]
    return bool(valor) and valor > corte


def assimetria_max(medidas):
    """Maior diferença percentual D×E entre os pontos medidos bilateralmente."""
    difs = []
    for cod, *_ in PONTOS_MMII:
        d, e = medidas.get("DIREITO", {}).get(cod), medidas.get("ESQUERDO", {}).get(cod)
        if d and e:
            difs.append(abs(d - e) / max(d, e) * 100)
    return max(difs) if difs else None


# ---------------------------------------------------------------------
# Interface
# ---------------------------------------------------------------------
def render_ui(membros):
    """Desenha o bloco de lipedema e devolve o dicionário de dados (ou None se desativado)."""
    st.markdown("### 🦵 Avaliação do Tecido Subcutâneo — Investigação de Lipedema")
    if not st.toggle("Incluir avaliação de lipedema no laudo", value=False, key="lip_on"):
        return None

    st.caption("Medida da junção dermo-epidérmica à fáscia profunda (incluindo a derme), plano transversal, "
               "feixe perpendicular e pressão mínima. Marcar as distâncias com fita métrica antes do gel.")
    dados = {"medidas": {}}
    cols = st.columns(len(membros))
    for col, m in zip(cols, membros):
        with col:
            st.markdown(f"**Membro {m.lower()}**")
            dados["medidas"][m] = {}
            for cod, regiao, ref, corte, auc, pos in PONTOS_MMII:
                v = st.number_input(f"{cod} — {regiao} (> {fmt(corte)} mm)", 0.0, 150.0, 0.0, 0.1,
                                    key=f"lip_{cod}_{m}", help=f"{ref}; posição: {pos}; AUC {fmt(auc, 2)}")
                dados["medidas"][m][cod] = v
                if v:
                    st.caption(("🔺 acima" if acima(cod, v) else "✅ dentro") + " do valor de referência")

    if len(membros) == 2:
        a = assimetria_max(dados["medidas"])
        if a is not None:
            st.caption(f"Maior diferença entre os lados: {fmt(a, 0)}%")
        dados["assimetria"] = st.checkbox("Assimetria expressiva entre os membros", key="lip_assim")

    dados["imc30"] = st.checkbox("IMC ≥ 30", key="lip_imc30",
                                 help="Na obesidade, o valor absoluto perde especificidade.")

    st.markdown("**Análise morfoestrutural (LDHC)**")
    c1, c2 = st.columns(2)
    dados["derme"] = c1.selectbox("Derme", DERME, key="lip_derme")
    dados["juncao"] = c2.selectbox("Junção dermo-hipodérmica", JUNCAO, key="lip_juncao")
    dados["septos"] = st.selectbox("Septos fibrosos / hipoderme", SEPTOS, key="lip_septos")
    dados["nodulos"] = st.checkbox("Nódulos hiperecogênicos", key="lip_nod")
    if dados["nodulos"]:
        dados["subtipo"] = st.selectbox("Subtipo predominante", list(SUBTIPOS), key="lip_subtipo",
                                        format_func=lambda k: f"{k} — {SUBTIPOS[k]}")
        dados["nod_local"] = st.text_input("Localização dos nódulos (opcional)", "", key="lip_nod_loc",
                                           placeholder="ex.: face medial da coxa, nos pontos de dor referidos")
    c3, c4 = st.columns(2)
    dados["edema"] = c3.selectbox("Edema intersticial", EDEMA, key="lip_edema")
    dados["microvasc"] = c4.selectbox("Microvascularização (Doppler sensível)", MICROVASC, key="lip_micro")
    if dados["microvasc"] == "Aumentada":
        dados["ir"] = st.number_input("IR arterial no subcutâneo (opcional)", 0.0, 1.0, 0.0, 0.01, key="lip_ir")
    c5, c6 = st.columns(2)
    dados["ldhc"] = c5.selectbox("Padrão LDHC atribuído", LDHC, key="lip_ldhc")
    if dados["ldhc"] != "Não atribuir":
        dados["ldhc_regiao"] = c6.text_input("Região", "", key="lip_ldhc_reg", placeholder="ex.: coxas")
    return dados


# ---------------------------------------------------------------------
# Texto do laudo
# ---------------------------------------------------------------------
def tecnica(dados):
    t = ("Avaliação complementar do tecido subcutâneo com transdutor linear de alta frequência, em cortes "
         "transversais para as medidas de espessura e longitudinais para a análise morfoestrutural, com "
         "medidas obtidas da junção dermo-epidérmica à fáscia profunda (incluindo a derme), feixe perpendicular "
         "à pele e pressão mínima. Pontos de mensuração conforme Amato et al. (2021)")
    if dados.get("ldhc", "Não atribuir") != "Não atribuir" or dados.get("nodulos"):
        t += "; análise morfoestrutural segundo a classificação LDHC (Vargas et al., 2025)"
        if dados.get("nodulos"):
            t += ", com subclassificação dos nódulos conforme Foureaux et al. (2025)"
    return t + "."


def tabela(dados, membros):
    """Linhas para a tabela do .docx: cabeçalho + uma linha por ponto."""
    cab = ["Ponto", "Localização"] + [("D" if m == "DIREITO" else "E") + " (mm)" for m in membros] + ["Referência"]
    linhas = [cab]
    for cod, regiao, ref, corte, *_ in PONTOS_MMII:
        vals = []
        for m in membros:
            v = dados["medidas"].get(m, {}).get(cod)
            vals.append((fmt(v) + (" ↑" if acima(cod, v) else "")) if v else "—")
        linhas.append([cod, f"{regiao[0].upper() + regiao[1:]} ({ref})"] + vals + [f"> {fmt(corte)} mm"])
    return linhas


def relatorio(dados):
    linhas = []
    partes = [f"derme {dados['derme'].lower()}",
              f"junção dermo-hipodérmica {dados['juncao'].lower()}",
              f"septos fibrosos {dados['septos'][0].lower() + dados['septos'][1:]}"]
    linhas.append("Análise morfoestrutural: " + "; ".join(partes) + ".")
    if dados.get("nodulos"):
        t = (f"Nódulos hiperecogênicos na hipoderme, com predomínio do subtipo {dados['subtipo']} "
             f"({SUBTIPOS[dados['subtipo']]})")
        if dados.get("nod_local"):
            t += f", localizados {dados['nod_local']}"
        linhas.append(t + ".")
    else:
        linhas.append("Ausência de nódulos hiperecogênicos na hipoderme.")
    linhas.append("Edema intersticial no tecido subcutâneo: " + dados["edema"].lower() + ".")
    mv = dados.get("microvasc", "Não avaliada")
    if mv == "Aumentada":
        t = "Microvascularização aumentada no tecido subcutâneo, em torno dos septos fibrosos, ao Doppler de alta sensibilidade"
        if dados.get("ir"):
            t += f", com índice de resistividade arterial de {fmt(dados['ir'], 2)}"
        linhas.append(t + ".")
    elif mv == "Sem aumento":
        linhas.append("Sem aumento da microvascularização subcutânea ao Doppler de alta sensibilidade.")
    return linhas


def conclusoes(dados, membros):
    conc = []
    acima_por_lado = {m: [c for c, *_ in PONTOS_MMII if acima(c, dados["medidas"].get(m, {}).get(c))]
                      for m in membros}
    medidos = any(v for m in membros for v in dados["medidas"].get(m, {}).values())
    lados_acima = [m for m in membros if acima_por_lado[m]]

    if not medidos:
        conc.append("Avaliação de lipedema sem medidas de espessura registradas.")
    elif lados_acima:
        descr = []
        for m in lados_acima:
            pts = acima_por_lado[m]
            descr.append(f"{len(pts)} de 4 pontos no membro {_lado_nome(m)} ({', '.join(pts)})"
                         if len(membros) > 1 else f"{len(pts)} de 4 pontos ({', '.join(pts)})")
        conc.append("Espessura do conjunto dermo-hipodérmico acima dos valores de referência publicados "
                    "(Amato et al., 2021) em " + " e ".join(descr) + ".")
    else:
        conc.append("Espessura do conjunto dermo-hipodérmico dentro dos valores de referência nos pontos analisados "
                    "(Amato et al., 2021). Esse achado não afasta lipedema, pois a sensibilidade do método não é absoluta.")

    if dados.get("ldhc", "Não atribuir") != "Não atribuir":
        t = f"Padrão morfoestrutural dermo-hipodérmico compatível com {dados['ldhc']}"
        if dados.get("ldhc_regiao"):
            t += f" ({dados['ldhc_regiao']})"
        if dados.get("nodulos"):
            t += f", com nódulos hiperecogênicos subtipo {dados['subtipo']}"
        conc.append(t + ".")
    elif dados.get("nodulos"):
        conc.append(f"Nódulos hiperecogênicos subtipo {dados['subtipo']} na hipoderme.")

    assim = dados.get("assimetria")
    bilateral_acima = len(membros) == 2 and len(lados_acima) == 2
    if assim:
        conc.append("Assimetria expressiva entre os membros, achado não esperado no lipedema: considerar causa "
                    "unilateral (linfedema, trombose ou alteração pós-operatória).")
    if dados.get("edema", "Ausente") != "Ausente":
        conc.append(f"Edema intersticial subcutâneo {dados['edema'].lower()}: a etiologia do edema não deve ser "
                    "inferida apenas pelo modo B; correlacionar clinicamente (incluindo sinal de Stemmer).")
    if lados_acima and not assim and (bilateral_acima or len(membros) == 1):
        conc.append("Achados compatíveis com lipedema, a serem interpretados em conjunto com a avaliação clínica.")
    if lados_acima and dados.get("imc30"):
        conc.append("Em paciente com IMC ≥ 30, os valores absolutos de espessura perdem especificidade; o peso da "
                    "conclusão recai sobre o quadro clínico, a simetria, a poupança dos pés e os achados morfoestruturais.")
    if medidos:
        conc.append("Os valores de referência utilizados destinam-se ao rastreamento e à objetivação do acometimento "
                    "tecidual e não constituem critério diagnóstico isolado; o diagnóstico de lipedema é clínico.")
    return conc
