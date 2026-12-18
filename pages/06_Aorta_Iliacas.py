# pages/06_Aorta_Iliacas.py
"""
Página: Duplex Scan de Aorta Abdominal e Artérias Ilíacas
Estenoses/oclusões/stents, aneurismas, dissecção, endopróteses (EVAR,
com endoleaks) e enxertos cirúrgicos.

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
EST_MOD = 2.0            # razão de VPS: ≥ 2,0 → 50–70% (mesmo critério do módulo arterial de MMII)
EST_SEV = 4.0            # razão de VPS: > 4,0 → > 70%
AO_ECTASIA = 2.5         # cm — aorta subaneurismática
AO_ANEURISMA = 3.0       # cm
ANEUR_ILIACA = {"aic": 1.8, "aie": 1.5, "aii": 1.0}   # cm — ou ≥ 1,5× o segmento adjacente
LIMIAR_TTO_H = 5.5       # cm — ESVS 2024 (homens)
LIMIAR_TTO_M = 5.0       # cm — ESVS 2024 (mulheres)
LIMIAR_TTO_AIC = 3.5     # cm — ESVS 2024 (aneurisma de ilíaca comum)
CRESC_RAPIDO = 10.0      # mm/ano
VAR_SACO = 5.0           # mm — variação significativa do saco pós-EVAR

ILIACAS = [
    ("aic_d", "artéria ilíaca comum direita", "aic"),
    ("aic_e", "artéria ilíaca comum esquerda", "aic"),
    ("aie_d", "artéria ilíaca externa direita", "aie"),
    ("aie_e", "artéria ilíaca externa esquerda", "aie"),
    ("aii_d", "artéria ilíaca interna direita (segmento proximal)", "aii"),
    ("aii_e", "artéria ilíaca interna esquerda (segmento proximal)", "aii"),
]
PLACAS = ["Sem placas", "Placas esparsas", "Placas difusas"]
LESOES = ["Nenhuma", "Estenose", "Oclusão", "Stent"]
STENT_STATUS = ["Pérvio, sem alterações", "Reestenose intra-stent", "Ocluído"]
ONDAS_FEM = ["Trifásico", "Bifásico", "Monofásico", "Monofásico tardus parvus"]

EXTENSAO_AAA = ["infrarrenal", "justarrenal", "pararrenal", "suprarrenal (toracoabdominal)"]
TIPOS_PROTESE = [
    "Endoprótese aortobi-ilíaca (bifurcada)",
    "Endoprótese aorto-uni-ilíaca",
    "Endoprótese ilíaca (com ou sem ramo para ilíaca interna)",
    "Enxerto cirúrgico aórtico (cirurgia aberta)",
]
STATUS_RAMO = ["Pérvio, sem alterações", "Acotovelamento sem repercussão hemodinâmica",
               "Estenose hemodinamicamente significativa", "Ocluído", "Não se aplica"]
ENDOLEAKS = {
    "Ia": "tipo Ia (vazamento na zona de fixação proximal)",
    "Ib": "tipo Ib (vazamento na zona de fixação distal/ilíaca)",
    "II": "tipo II (enchimento retrógrado do saco por ramo colateral)",
    "III": "tipo III (desconexão modular ou falha estrutural da endoprótese)",
    "IV": "tipo IV (porosidade do tecido da endoprótese)",
    "Indeterminado": "de tipo indeterminado ao método",
}
NUTRIDORES = ["artéria lombar", "artéria mesentérica inferior", "artéria ilíaca interna"]
FLUXO_FALSA_LUZ = ["Pérvia, com fluxo anterógrado", "Pérvia, com fluxo lento/retrógrado",
                   "Parcialmente trombosada", "Totalmente trombosada"]
RAMOS_DISSEC = ["tronco celíaco", "artéria mesentérica superior", "artéria renal direita",
                "artéria renal esquerda", "artéria ilíaca comum direita", "artéria ilíaca comum esquerda"]
ORIGEM_RAMO = ["Luz verdadeira", "Falsa luz", "Ambas as luzes"]


# ---------------------------------------------------------------------
# Cálculos
# ---------------------------------------------------------------------
def fmt(x, casas=1):
    return f"{x:.{casas}f}".replace(".", ",")


def razao(a, b):
    if not a or not b or b <= 0:
        return None
    return a / b


def grau_estenose(r):
    if r is None:
        return None
    if r < EST_MOD:
        return "< 50%"
    if r <= EST_SEV:
        return "50–70%"
    return "> 70%"


def juntar(itens):
    itens = [i for i in itens if i]
    if len(itens) <= 1:
        return "".join(itens)
    return ", ".join(itens[:-1]) + " e " + itens[-1]


def classif_aorta(d):
    if not d:
        return None
    if d >= AO_ANEURISMA:
        return "aneurisma"
    if d >= AO_ECTASIA:
        return "ectasia"
    return "normal"


def aneurisma_iliaco(tipo, d, d_ref=0.0):
    if not d:
        return False
    if d_ref and d >= 1.5 * d_ref:
        return True
    return d >= ANEUR_ILIACA[tipo]


def taxa_crescimento(atual_cm, previo_cm, meses):
    """mm/ano"""
    if not atual_cm or not previo_cm or not meses:
        return None
    return (atual_cm - previo_cm) * 10 / meses * 12


def evolucao_saco(atual_cm, previo_cm):
    if not atual_cm or not previo_cm:
        return None, None
    delta = (atual_cm - previo_cm) * 10
    if delta >= VAR_SACO:
        return "crescimento", delta
    if delta <= -VAR_SACO:
        return "redução", delta
    return "estabilidade", delta


def texto_lesao(nome, s):
    """Texto e conclusão para estenose/oclusão/stent de um segmento."""
    rel, conc = [], []
    les = s.get("lesao", "Nenhuma")
    r = razao(s.get("psv_les"), s.get("psv_pre"))
    if les == "Estenose":
        g = grau_estenose(r)
        t = f"Na {nome} observa-se estenose focal"
        if s.get("psv_les") and s.get("psv_pre"):
            t += (f", com VPS de {fmt(s['psv_les'])} cm/s no ponto de maior aceleração e de "
                  f"{fmt(s['psv_pre'])} cm/s no segmento pré-estenótico (razão de {fmt(r, 2)})")
        rel.append(t + ", com turbulência pós-estenótica ao mapeamento colorido." if g and g != "< 50%"
                   else t + ".")
        if g:
            conc.append(f"Estenose de {g} na {nome}.")
        else:
            conc.append(f"Estenose na {nome} (grau não quantificado ao método).")
    elif les == "Oclusão":
        t = f"A {nome} encontra-se ocluída, sem fluxo detectável ao estudo Doppler"
        if s.get("reenchimento"):
            t += f", com reenchimento por colaterais na {s['reenchimento']}"
        rel.append(t + ".")
        conc.append(f"Oclusão da {nome}.")
    elif les == "Stent":
        stt = s.get("stent", STENT_STATUS[0])
        if stt == STENT_STATUS[0]:
            rel.append(f"Stent na {nome}, pérvio, com fluxo laminar e velocidades preservadas em seu interior.")
            conc.append(f"Stent na {nome} pérvio, sem sinais de reestenose.")
        elif stt == STENT_STATUS[1]:
            g = grau_estenose(r)
            t = f"Stent na {nome} com aceleração focal do fluxo em seu interior"
            if r is not None:
                t += (f" (VPS de {fmt(s['psv_les'])} cm/s no ponto de aceleração e de {fmt(s['psv_pre'])} cm/s "
                      f"no segmento pré-stent; razão de {fmt(r, 2)})")
            rel.append(t + ".")
            conc.append(f"Reestenose intra-stent na {nome}" + (f", estimada em {g}." if g else "."))
        else:
            rel.append(f"Stent na {nome} sem fluxo detectável em seu interior.")
            conc.append(f"Oclusão do stent na {nome}.")
    return rel, conc


def placas_txt(p):
    return {"Sem placas": "", "Placas esparsas": "placas ateromatosas parietais esparsas",
            "Placas difusas": "placas ateromatosas parietais difusas"}.get(p, "")


def montar_laudo(ao, ilis, fem, aaa, dis, prot, opc, obs):
    rel, conc = [], []

    # ---------------- Aorta ----------------
    d_sup, d_inf = ao.get("diam_sup"), ao.get("diam_inf")
    cls = classif_aorta(d_inf)
    medidas = []
    if d_sup:
        medidas.append(f"{fmt(d_sup)} cm no segmento suprarrenal")
    if d_inf:
        medidas.append(f"{fmt(d_inf)} cm no segmento infrarrenal")
    pl = placas_txt(ao.get("placas"))
    t = "Aorta abdominal de trajeto habitual"
    if medidas:
        t += ", com calibre máximo de " + juntar(medidas)
    t += (", com " + pl if pl else ", com paredes regulares, sem placas ateromatosas significativas")
    if ao.get("vps"):
        t += f" e VPS de {fmt(ao['vps'])} cm/s"
    nativa_sem_dados = not (medidas or pl or ao.get("vps") or ao.get("lesao", "Nenhuma") != "Nenhuma")
    if not (prot.get("ativo") and nativa_sem_dados):
        rel.append(t + ".")
    r_ao, c_ao = texto_lesao("aorta abdominal infrarrenal", ao)
    rel += r_ao
    conc += c_ao
    if pl:
        conc.append("Ateromatose aórtica" + (" difusa." if ao.get("placas") == "Placas difusas" else "."))

    # Aneurisma aórtico
    if cls == "ectasia" and not aaa.get("ativo"):
        conc.append(f"Ectasia da aorta abdominal infrarrenal ({fmt(d_inf)} cm), em faixa subaneurismática.")
    if aaa.get("ativo") and d_inf:
        morf = aaa.get("morfologia", "fusiforme")
        t = (f"Dilatação aneurismática {morf} da aorta abdominal, de localização {aaa.get('extensao', 'infrarrenal')}, "
             f"com diâmetro máximo de {fmt(d_inf)} cm (medida anteroposterior, de parede externa a parede externa)")
        if aaa.get("diam_tr"):
            t += f" e diâmetro transverso de {fmt(aaa['diam_tr'])} cm"
        if aaa.get("comprimento"):
            t += f", extensão longitudinal de {fmt(aaa['comprimento'])} cm"
        t += "."
        rel.append(t)
        colo = []
        if aaa.get("colo_dist"):
            colo.append(f"distância de {fmt(aaa['colo_dist'])} cm entre a artéria renal mais baixa e o início da dilatação")
        if aaa.get("colo_diam"):
            colo.append(f"calibre do colo proximal de {fmt(aaa['colo_diam'])} cm")
        if colo:
            rel.append("Colo proximal: " + juntar(colo) + ".")
        if aaa.get("trombo"):
            t = "Trombo mural parietal"
            if aaa.get("trombo_esp"):
                t += f" com espessura máxima de {fmt(aaa['trombo_esp'])} cm"
            if aaa.get("luz_residual"):
                t += f", determinando luz residual de {fmt(aaa['luz_residual'])} cm"
            rel.append(t + ".")
        if aaa.get("ext_iliacas"):
            rel.append("A dilatação estende-se às artérias ilíacas comuns.")
        if aaa.get("periaortica"):
            rel.append("Identifica-se coleção/densificação periaórtica.")

        c = (f"Aneurisma {morf} da aorta abdominal {aaa.get('extensao', 'infrarrenal')}, com diâmetro máximo de "
             f"{fmt(d_inf)} cm")
        tx = taxa_crescimento(d_inf, aaa.get("diam_prev"), aaa.get("meses"))
        if aaa.get("diam_prev"):
            delta = (d_inf - aaa["diam_prev"]) * 10
            c += (f" (exame anterior: {fmt(aaa['diam_prev'])} cm; variação de {'+' if delta >= 0 else ''}"
                  f"{fmt(delta)} mm" + (f", equivalente a {fmt(tx)} mm/ano" if tx is not None else "") + ")")
        c += "."
        conc.append(c)
        if aaa.get("periaortica"):
            conc.append("Coleção periaórtica: em contexto clínico compatível, considerar rotura contida/"
                        "aortite e correlacionar com angio-TC com urgência.")
        if opc.get("limiar"):
            lim = LIMIAR_TTO_M if opc.get("sexo") == "Feminino" else LIMIAR_TTO_H
            if d_inf >= lim:
                conc.append(f"Diâmetro igual ou superior ao limiar de {fmt(lim)} cm para considerar tratamento "
                            f"eletivo (ESVS 2024).")
            if tx is not None and tx >= CRESC_RAPIDO:
                conc.append(f"Crescimento rápido (≥ {fmt(CRESC_RAPIDO, 0)} mm/ano), critério para considerar "
                            f"tratamento após confirmação (ESVS 2024).")
    elif cls == "aneurisma" and not aaa.get("ativo"):
        conc.append(f"Dilatação aneurismática da aorta abdominal infrarrenal ({fmt(d_inf)} cm).")

    # ---------------- Dissecção ----------------
    if dis.get("ativo"):
        t = (f"Identifica-se lâmina de dissecção (flap intimal) na aorta abdominal, estendendo-se do segmento "
             f"{dis.get('inicio', 'suprarrenal')} até {dis.get('fim', 'a bifurcação aórtica')}, separando luz verdadeira "
             f"e falsa luz")
        fl = dis.get("falsa", FLUXO_FALSA_LUZ[0])
        t += ". Falsa luz " + fl[0].lower() + fl[1:]
        if dis.get("entrada"):
            t += f"; orifício de reentrada/comunicação identificado {dis['entrada']}"
        t += "."
        if dis.get("compressao"):
            t += " Há compressão da luz verdadeira pela falsa luz."
        if dis.get("diam_max"):
            t += f" Calibre aórtico máximo no segmento dissecado de {fmt(dis['diam_max'])} cm."
        rel.append(t)
        ramos = dis.get("ramos", {})
        if ramos:
            grupos = {}
            for ramo, orig in ramos.items():
                grupos.setdefault(orig, []).append(ramo)
            partes = [f"{juntar(v)} com origem {'em ambas as luzes' if k == 'Ambas as luzes' else 'na ' + k.lower()}"
                      for k, v in grupos.items()]
            rel.append("Ramos viscerais/ilíacos: " + "; ".join(partes) + ".")
        c = (f"Dissecção da aorta abdominal (do segmento {dis.get('inicio', 'suprarrenal')} até "
             f"{dis.get('fim', 'a bifurcação aórtica')}), com falsa luz {fl[0].lower() + fl[1:]}")
        falsa_ramos = [r for r, o in ramos.items() if o != "Luz verdadeira"]
        if falsa_ramos:
            c += f"; {juntar(falsa_ramos)} com origem envolvendo a falsa luz"
        if dis.get("compressao"):
            c += "; compressão da luz verdadeira"
        conc.append(c + ". Recomenda-se angio-TC para avaliação da extensão torácica e do orifício de entrada primário.")

    # ---------------- Prótese ----------------
    if prot.get("ativo"):
        tipo = prot.get("tipo", TIPOS_PROTESE[0])
        cirurgico = tipo == TIPOS_PROTESE[3]
        if not cirurgico:
            rel.append(f"{tipo} posicionada, com corpo pérvio e fluxo laminar em seu interior." if
                       prot.get("corpo", "Pérvio") == "Pérvio" else
                       f"{tipo} com alteração de fluxo no corpo principal ({prot['corpo'].lower()}).")
        else:
            rel.append("Enxerto aórtico cirúrgico pérvio, com fluxo laminar em seu interior." if
                       prot.get("corpo", "Pérvio") == "Pérvio" else
                       f"Enxerto aórtico cirúrgico com alteração de fluxo ({prot['corpo'].lower()}).")
        for lado in ("direito", "esquerdo"):
            stt = prot.get(f"ramo_{lado}", "Não se aplica")
            if stt in ("Não se aplica",):
                continue
            nome = f"ramo ilíaco {lado} da prótese"
            verbo = {STATUS_RAMO[1]: "apresenta acotovelamento sem repercussão hemodinâmica",
                     STATUS_RAMO[2]: "apresenta estenose hemodinamicamente significativa",
                     STATUS_RAMO[3]: "encontra-se ocluído, sem fluxo detectável"}
            if stt == STATUS_RAMO[0]:
                rel.append(f"O {nome} encontra-se pérvio, com fluxo laminar.")
            else:
                t = f"O {nome} {verbo[stt]}"
                r = razao(prot.get(f"psv_{lado}"), prot.get(f"psvpre_{lado}"))
                if r is not None and stt == STATUS_RAMO[2]:
                    t += (f" (VPS de {fmt(prot[f'psv_{lado}'])} cm/s; razão de {fmt(r, 2)}, estimada em "
                          f"{grau_estenose(r)})")
                rel.append(t + ".")
                conc.append(f"{nome[0].upper() + nome[1:]}: {stt[0].lower() + stt[1:]}.")
        if prot.get("corpo", "Pérvio") != "Pérvio":
            conc.append(f"Alteração no corpo principal da prótese: {prot['corpo'].lower()}.")

        if cirurgico:
            if prot.get("pseudo"):
                t = f"Pseudoaneurisma na anastomose {prot.get('pseudo_local', 'proximal')}"
                if prot.get("pseudo_diam"):
                    t += f", medindo {fmt(prot['pseudo_diam'])} cm"
                rel.append(t + ", com fluxo turbilhonado (padrão yin-yang) e colo comunicante.")
                conc.append(t + ".")
            if prot.get("colecao"):
                rel.append("Coleção periprotética.")
                conc.append("Coleção periprotética: correlacionar clinicamente (seroma, hematoma ou infecção do enxerto).")
            if not prot.get("pseudo") and not prot.get("colecao") and prot.get("corpo", "Pérvio") == "Pérvio":
                conc.append("Enxerto aórtico cirúrgico pérvio, sem sinais de complicações anastomóticas ao método.")
        else:
            # Saco aneurismático
            saco = prot.get("saco")
            evo, delta = evolucao_saco(saco, prot.get("saco_prev"))
            if saco:
                t = f"Saco aneurismático excluído com diâmetro máximo de {fmt(saco)} cm"
                if evo:
                    t += (f" (exame anterior: {fmt(prot['saco_prev'])} cm; variação de "
                          f"{'+' if delta >= 0 else ''}{fmt(delta)} mm)")
                rel.append(t + ".")
            # Endoleak
            el = prot.get("endoleak", "Ausente")
            ceus = " ao estudo com contraste ultrassonográfico" if prot.get("ceus") else " ao estudo Doppler"
            if el == "Ausente":
                rel.append("Não se identifica fluxo no interior do saco aneurismático" + ceus + ".")
            else:
                t = "Identifica-se fluxo no interior do saco aneurismático, fora da endoprótese" + ceus
                if prot.get("el_local"):
                    t += f", {prot['el_local']}"
                if el == "II" and prot.get("nutridor"):
                    t += f", com aferência por {juntar(prot['nutridor'])}"
                    if prot.get("vaivem"):
                        t += " e espectro bidirecional (vaivém) no vaso nutridor"
                rel.append(t + ".")

            if el != "Ausente":
                c = f"Endoleak {ENDOLEAKS[el]}"
                if evo:
                    c += f", com {evo} do saco aneurismático ({'+' if delta >= 0 else ''}{fmt(delta)} mm)"
                c += "."
                if el in ("Ia", "Ib", "III"):
                    c += " Endoleak de alta pressão: requer avaliação vascular com brevidade."
                elif el == "II" and evo == "crescimento":
                    c += " Endoleak tipo II associado a crescimento do saco ≥ 5 mm: considerar avaliação para tratamento."
                elif el == "Indeterminado":
                    c += " Considerar complementação com angio-TC ou ultrassonografia com contraste."
                conc.append(c)
            else:
                if evo == "crescimento":
                    conc.append(f"Crescimento do saco aneurismático ({'+' if delta >= 0 else ''}{fmt(delta)} mm) sem "
                                f"endoleak identificado ao método: considerar endoleak não detectado ou endotensão "
                                f"(tipo V); sugere-se complementação com angio-TC ou ultrassonografia com contraste.")
                else:
                    c = "Endoprótese aórtica bem posicionada ao método, sem sinais de endoleak"
                    if evo == "redução":
                        c += ", com redução do saco aneurismático"
                    elif evo == "estabilidade":
                        c += ", com saco aneurismático estável"
                    conc.append(c + ".")
            if prot.get("colecao"):
                rel.append("Coleção periprotética.")
                conc.append("Coleção periprotética: correlacionar clinicamente.")

    # ---------------- Ilíacas ----------------
    normais = []
    for k, nome, tipo in ILIACAS:
        s = ilis[k]
        if not s.get("avaliada", True):
            rel.append(f"A {nome} não foi adequadamente caracterizada ({s.get('motivo') or 'limitação técnica'}).")
            continue
        pl = placas_txt(s.get("placas"))
        aneur = aneurisma_iliaco(tipo, s.get("diam"), s.get("diam_ref"))
        r_l, c_l = texto_lesao(nome, s)
        if not pl and not aneur and not r_l:
            normais.append(nome.split(" (")[0] + (f" com {fmt(s['diam'])} cm" if s.get("diam") else ""))
            continue
        t = f"A {nome}"
        partes = []
        if s.get("diam") and not aneur:
            partes.append(f"calibre de {fmt(s['diam'])} cm")
        if pl:
            partes.append(pl)
        if partes:
            rel.append(t + " apresenta " + juntar(partes) + ".")
        if aneur:
            t2 = f"Dilatação aneurismática {s.get('morf', 'fusiforme')} da {nome}, com diâmetro máximo de {fmt(s['diam'])} cm"
            if s.get("trombo"):
                t2 += ", com trombo mural"
            rel.append(t2 + ".")
            c = f"Aneurisma {s.get('morf', 'fusiforme')} da {nome.split(' (')[0]} ({fmt(s['diam'])} cm)."
            if opc.get("limiar") and tipo == "aic" and s["diam"] >= LIMIAR_TTO_AIC:
                c += f" Diâmetro igual ou superior ao limiar de {fmt(LIMIAR_TTO_AIC)} cm para considerar tratamento (ESVS 2024)."
            conc.append(c)
        rel += r_l
        conc += c_l
    if normais:
        _nat = " nativas" if prot.get("ativo") else ""
        rel.append((f"Demais artérias ilíacas{_nat} avaliadas" if len(normais) < len(ILIACAS) else
                    f"Artérias ilíacas{_nat} comuns, externas e segmentos proximais das ilíacas internas") +
                   (f" ({juntar(normais)})" if len(normais) < len(ILIACAS) else "") +
                   " de calibre e trajeto preservados, sem placas ou acelerações focais do fluxo.")
    if any(ilis[k].get("avaliada", True) and ilis[k].get("placas", "Sem placas") != "Sem placas"
           for k, _, _ in ILIACAS):
        conc.append("Ateromatose ilíaca.")

    # ---------------- Femorais comuns ----------------
    ondas = {lado: fem.get(lado, "Trifásico") for lado in ("direita", "esquerda")}
    if ondas["direita"] == ondas["esquerda"]:
        rel.append(f"Artérias femorais comuns com fluxo de padrão {ondas['direita'].lower()} bilateralmente.")
    else:
        rel.append(f"Artéria femoral comum direita com fluxo de padrão {ondas['direita'].lower()} e esquerda com "
                   f"padrão {ondas['esquerda'].lower()}.")
    for lado, onda in ondas.items():
        if onda.startswith("Monofásico"):
            conc.append(f"Fluxo {onda.lower()} na artéria femoral comum {lado}, sugerindo obstrução hemodinamicamente "
                        f"significativa no segmento aortoilíaco a montante.")

    if obs.strip():
        rel.append(obs.strip())

    if not conc:
        conc.append("Aorta abdominal e artérias ilíacas de calibre preservado, sem sinais de estenose, aneurisma ou "
                    "dissecção ao método.")

    tecnica = ("Exame realizado com transdutor convexo multifrequencial, utilizando recursos de modo B, "
               "Doppler colorido e Doppler espectral, com avaliação morfológica e hemodinâmica da aorta "
               "abdominal e das artérias ilíacas"
               + (", incluindo a endoprótese/enxerto e o saco aneurismático" if prot.get("ativo") else "")
               + (". Utilizado agente de contraste ultrassonográfico" if prot.get("ativo") and prot.get("ceus") else "")
               + ".")
    return tecnica, rel, conc


def laudo_texto(tecnica, relatorio, conclusao):
    linhas = ["DUPLEX SCAN DE AORTA ABDOMINAL E ARTÉRIAS ILÍACAS", "", "TÉCNICA:", tecnica, "", "RELATÓRIO:"]
    linhas += relatorio
    linhas += ["", "IMPRESSÃO DIAGNÓSTICA:"]
    linhas += [f"- {c}" for c in conclusao]
    return "\n".join(linhas)


# ---------------------------------------------------------------------
# Interface (padrão das demais páginas do app)
# ---------------------------------------------------------------------
UFS = ["AC", "AL", "AP", "AM", "BA", "CE", "DF", "ES", "GO", "MA", "MT", "MS", "MG", "PA", "PB",
       "PR", "PE", "PI", "RJ", "RN", "RS", "RO", "RR", "SC", "SP", "SE", "TO"]


def campos_lesao(prefixo, s, col):
    """Widgets de estenose/oclusão/stent para um segmento."""
    s["lesao"] = col.selectbox("Lesão", LESOES, key=f"{prefixo}_les")
    if s["lesao"] in ("Estenose", "Stent"):
        if s["lesao"] == "Stent":
            s["stent"] = col.selectbox("Stent", STENT_STATUS, key=f"{prefixo}_stent")
        if s["lesao"] == "Estenose" or s.get("stent") == STENT_STATUS[1]:
            a, b = col.columns(2)
            s["psv_les"] = a.number_input("VPS na lesão (cm/s)", 0.0, 800.0, 0.0, 1.0, key=f"{prefixo}_psv")
            s["psv_pre"] = b.number_input("VPS pré (cm/s)", 0.0, 400.0, 0.0, 1.0, key=f"{prefixo}_psvpre")
            r = razao(s["psv_les"], s["psv_pre"])
            if r is not None:
                col.caption(f"Razão: **{fmt(r, 2)}** → estenose **{grau_estenose(r)}**")
    elif s["lesao"] == "Oclusão":
        s["reenchimento"] = col.text_input("Reenchimento (opcional)", "", key=f"{prefixo}_reench",
                                           placeholder="ex.: artéria ilíaca externa distal")
    return s


st.title("🫀 Assistente de Laudos: Duplex Scan de Aorta e Artérias Ilíacas")

# --- SIDEBAR ---
with st.sidebar:
    st.markdown("## ⚙️ Painel de Controle")

    st.markdown("### 📚 Referências Científicas")
    st.markdown(
        "📄 <a href='https://pubmed.ncbi.nlm.nih.gov/38307694/' target='_blank'>"
        "ESVS 2024 – Abdominal Aorto-Iliac Artery Aneurysms (Eur J Vasc Endovasc Surg)</a><br>"
        "📄 SBC – Vascular Ultrasound Statement (Arq Bras Cardiol, 2019)",
        unsafe_allow_html=True
    )

    st.markdown("---")
    st.markdown("### 📝 Formatação Externa (.docx)")
    fonte_doc = st.selectbox("Família da Fonte:", ["Arial", "Calibri", "Times New Roman"], key="ai_fonte")
    tamanho_fonte = st.slider("Tamanho do Texto (pt):", 10, 14, 11, key="ai_tam")
    espacamento_linhas = st.slider("Espaçamento entre Linhas:", 1.0, 1.5, 1.15, step=0.05, key="ai_esp")
    quebrar_pagina_diag = st.toggle("Separar Impressão em Nova Página", value=False, key="ai_qpd")
    modo_saida = st.radio("Modo de saída:", ["Somente DOCX", "Somente Visualização", "Visualização + DOCX"],
                          index=2, key="ai_saida")

    st.markdown("---")
    st.markdown("### ✍️ Identidade & Assinatura")
    nome_clinica = st.text_input("Cabeçalho / Nome da Clínica:",
                                 placeholder="Ex: Instituto de Diagnóstico Vascular", key="ai_clinica")
    nome_medico = st.text_input("Nome do Médico:", "Lucas Santos Guimarães", key="ai_medico")
    _c1, _c2 = st.columns([2, 1])
    with _c1:
        crm_medico = st.text_input("CRM:", "4061", key="ai_crm")
    with _c2:
        crm_uf = st.selectbox("UF", UFS, index=25, key="ai_uf")
    rqe_medico = st.text_input("RQE:", "", key="ai_rqe")
    incluir_assinatura = st.toggle("Incluir assinatura / carimbo no laudo", value=False, key="ai_assin")
    incluir_cabecalho = st.toggle("Incluir cabeçalho institucional no laudo", value=False, key="ai_cabecalho")

    st.markdown("---")
    st.markdown("### 📏 Limiares de Tratamento")
    mencionar_limiar = st.toggle("Mencionar limiares de tratamento (ESVS 2024) na conclusão", value=False,
                                 key="ai_limiar")
    sexo = st.radio("Sexo do paciente:", ["Masculino", "Feminino"], horizontal=True, key="ai_sexo")

    st.markdown("---")
    _AI_SIDEBAR_KEYS = {
        "ai_fonte", "ai_tam", "ai_esp", "ai_qpd", "ai_saida", "ai_clinica", "ai_medico", "ai_crm",
        "ai_uf", "ai_rqe", "ai_assin", "ai_cabecalho", "ai_rodape_tog", "ai_rodape_url", "ai_limiar",
    }
    if st.button("🔄 Resetar Todos os Parâmetros", use_container_width=True, type="secondary"):
        for _k in [k for k in st.session_state if k.startswith("ai_") and k not in _AI_SIDEBAR_KEYS]:
            del st.session_state[_k]
        st.toast("🔄 Todos os dados clínicos foram limpos!")
        st.rerun()

    st.markdown("---")
    st.markdown("### 🔗 Rodapé do Documento")
    incluir_rodape_link = st.toggle("Incluir nota de rodapé com link do sistema", value=False, key="ai_rodape_tog")
    rodape_url = ""
    if incluir_rodape_link:
        rodape_url = st.text_input("URL do sistema:", placeholder="Ex: https://seu-app.streamlit.app",
                                   key="ai_rodape_url")

# --- CABEÇALHO INSTITUCIONAL (opcional) ---
cab_nome = cab_solicitante = cab_convenio = cab_idade = cab_dn = cab_data_exame = ""
if incluir_cabecalho:
    st.markdown("### 🏥 Cabeçalho do Laudo")
    _cb1, _cb2 = st.columns(2)
    with _cb1:
        cab_nome = st.text_input("NOME:", key="ai_cab_nome")
        cab_solicitante = st.text_input("Solicitante: Dr.", key="ai_cab_sol")
        cab_convenio = st.text_input("Convênio:", key="ai_cab_conv")
    with _cb2:
        cab_idade = st.text_input("Idade (anos):", key="ai_cab_idade")
        cab_dn = st.text_input("DN:", key="ai_cab_dn")
        cab_data_exame = st.text_input("Data do exame:", key="ai_cab_data")
    st.markdown("---")

nome_paciente = st.text_input("Nome do Paciente:", "", key="ai_paciente")
st.markdown("---")

# =========================================================
# 1. AORTA ABDOMINAL
# =========================================================
st.markdown("### 1. Aorta Abdominal")
ao = {}
_a1, _a2, _a3, _a4 = st.columns(4)
ao["diam_sup"] = _a1.number_input("Calibre suprarrenal (cm)", 0.0, 12.0, 0.0, 0.1, key="ai_ao_sup")
ao["diam_inf"] = _a2.number_input("Calibre máx. infrarrenal (cm)", 0.0, 12.0, 0.0, 0.1, key="ai_ao_inf")
ao["vps"] = _a3.number_input("VPS aórtica (cm/s)", 0.0, 400.0, 0.0, 1.0, key="ai_ao_vps")
ao["placas"] = _a4.selectbox("Ateromatose", PLACAS, key="ai_ao_placas")
_cls = classif_aorta(ao["diam_inf"])
if _cls == "ectasia":
    st.info(f"Calibre de {fmt(ao['diam_inf'])} cm: faixa subaneurismática ({fmt(AO_ECTASIA)}–{fmt(AO_ANEURISMA - 0.1)} cm).")
elif _cls == "aneurisma":
    st.warning(f"Calibre de {fmt(ao['diam_inf'])} cm: aneurisma (≥ {fmt(AO_ANEURISMA)} cm). Detalhe na seção 2.")
campos_lesao("ai_ao", ao, st.container())
st.markdown("---")

# =========================================================
# 2. ANEURISMA AÓRTICO
# =========================================================
st.markdown("### 2. Aneurisma Aórtico")
if _cls == "aneurisma":
    aaa = {"ativo": True}
    st.caption(f"Ativado automaticamente: calibre infrarrenal ≥ {fmt(AO_ANEURISMA)} cm.")
else:
    aaa = {"ativo": st.toggle("Descrever aneurisma aórtico", value=False, key="ai_aaa_on")}
if aaa["ativo"]:
    _b1, _b2, _b3 = st.columns(3)
    aaa["extensao"] = _b1.selectbox("Localização", EXTENSAO_AAA, key="ai_aaa_ext")
    aaa["morfologia"] = _b2.selectbox("Morfologia", ["fusiforme", "sacular"], key="ai_aaa_morf")
    aaa["diam_tr"] = _b3.number_input("Diâmetro transverso (cm)", 0.0, 15.0, 0.0, 0.1, key="ai_aaa_tr")
    aaa["comprimento"] = _b1.number_input("Extensão longitudinal (cm)", 0.0, 30.0, 0.0, 0.1, key="ai_aaa_comp")
    aaa["colo_dist"] = _b2.number_input("Distância renal–aneurisma (cm)", 0.0, 10.0, 0.0, 0.1, key="ai_aaa_colod")
    aaa["colo_diam"] = _b3.number_input("Calibre do colo (cm)", 0.0, 6.0, 0.0, 0.1, key="ai_aaa_colo")
    aaa["trombo"] = st.checkbox("Trombo mural", key="ai_aaa_trombo")
    if aaa["trombo"]:
        _t1, _t2 = st.columns(2)
        aaa["trombo_esp"] = _t1.number_input("Espessura máx. do trombo (cm)", 0.0, 10.0, 0.0, 0.1, key="ai_aaa_trombo_e")
        aaa["luz_residual"] = _t2.number_input("Luz residual (cm)", 0.0, 10.0, 0.0, 0.1, key="ai_aaa_luz")
    aaa["ext_iliacas"] = st.checkbox("Estende-se às ilíacas comuns", key="ai_aaa_extil")
    aaa["periaortica"] = st.checkbox("Coleção/densificação periaórtica", key="ai_aaa_peri")
    _p1, _p2 = st.columns(2)
    aaa["diam_prev"] = _p1.number_input("Diâmetro no exame anterior (cm)", 0.0, 15.0, 0.0, 0.1, key="ai_aaa_prev")
    aaa["meses"] = _p2.number_input("Intervalo entre exames (meses)", 0, 240, 0, 1, key="ai_aaa_meses")
    _tx = taxa_crescimento(ao["diam_inf"], aaa["diam_prev"], aaa["meses"])
    if _tx is not None:
        st.metric("Taxa de crescimento", f"{fmt(_tx)} mm/ano",
                  delta="rápido" if _tx >= CRESC_RAPIDO else None, delta_color="inverse")
    if not ao["diam_inf"]:
        st.caption("Preencha o calibre máximo infrarrenal na seção 1.")
st.markdown("---")

# =========================================================
# 3. DISSECÇÃO
# =========================================================
st.markdown("### 3. Dissecção Aórtica")
dis = {"ativo": st.toggle("Dissecção presente", value=False, key="ai_dis_on")}
if dis["ativo"]:
    _d1, _d2 = st.columns(2)
    dis["inicio"] = _d1.selectbox("Início no abdome", ["suprarrenal", "justarrenal", "infrarrenal"], key="ai_dis_ini")
    dis["fim"] = _d2.selectbox("Término", ["a aorta infrarrenal", "a bifurcação aórtica",
                                           "a artéria ilíaca comum direita", "a artéria ilíaca comum esquerda",
                                           "ambas as artérias ilíacas comuns", "as artérias ilíacas externas"],
                               key="ai_dis_fim")
    dis["falsa"] = _d1.selectbox("Falsa luz", FLUXO_FALSA_LUZ, key="ai_dis_falsa")
    dis["diam_max"] = _d2.number_input("Calibre aórtico máx. no segmento (cm)", 0.0, 12.0, 0.0, 0.1, key="ai_dis_diam")
    dis["entrada"] = st.text_input("Comunicação/reentrada identificada (opcional)", "", key="ai_dis_ent",
                                   placeholder="ex.: no nível das artérias renais")
    dis["compressao"] = st.checkbox("Compressão da luz verdadeira", key="ai_dis_comp")
    _ramos_sel = st.multiselect("Ramos avaliados", RAMOS_DISSEC, key="ai_dis_ramos")
    dis["ramos"] = {}
    for _r in _ramos_sel:
        dis["ramos"][_r] = st.radio(f"Origem — {_r}", ORIGEM_RAMO, horizontal=True, key=f"ai_dis_or_{_r}")
st.markdown("---")

# =========================================================
# 4. ENDOPRÓTESE / ENXERTO
# =========================================================
st.markdown("### 4. Endoprótese / Enxerto")
prot = {"ativo": st.toggle("Paciente com endoprótese ou enxerto aórtico", value=False, key="ai_prot_on")}
if prot["ativo"]:
    prot["tipo"] = st.selectbox("Tipo", TIPOS_PROTESE, key="ai_prot_tipo")
    prot["corpo"] = st.selectbox("Corpo principal", ["Pérvio", "Estenose/acotovelamento", "Trombo parietal",
                                                     "Ocluído"], key="ai_prot_corpo")
    _cirurgico = prot["tipo"] == TIPOS_PROTESE[3]
    _uni = prot["tipo"] == TIPOS_PROTESE[1]
    _r1, _r2 = st.columns(2)
    for _lado, _col in (("direito", _r1), ("esquerdo", _r2)):
        _default = 4 if (_uni and _lado == "esquerdo") else 0
        prot[f"ramo_{_lado}"] = _col.selectbox(f"Ramo {_lado}", STATUS_RAMO, index=_default,
                                               key=f"ai_prot_ramo_{_lado}")
        if prot[f"ramo_{_lado}"] == STATUS_RAMO[2]:
            prot[f"psv_{_lado}"] = _col.number_input("VPS na estenose (cm/s)", 0.0, 800.0, 0.0, 1.0,
                                                     key=f"ai_prot_psv_{_lado}")
            prot[f"psvpre_{_lado}"] = _col.number_input("VPS pré (cm/s)", 0.0, 400.0, 0.0, 1.0,
                                                        key=f"ai_prot_psvpre_{_lado}")
    if _cirurgico:
        prot["pseudo"] = st.checkbox("Pseudoaneurisma anastomótico", key="ai_prot_pseudo")
        if prot["pseudo"]:
            _q1, _q2 = st.columns(2)
            prot["pseudo_local"] = _q1.selectbox("Anastomose", ["proximal", "distal direita", "distal esquerda"],
                                                 key="ai_prot_pseudo_loc")
            prot["pseudo_diam"] = _q2.number_input("Diâmetro (cm)", 0.0, 15.0, 0.0, 0.1, key="ai_prot_pseudo_d")
    else:
        _s1, _s2 = st.columns(2)
        prot["saco"] = _s1.number_input("Saco aneurismático atual (cm)", 0.0, 15.0, 0.0, 0.1, key="ai_prot_saco")
        prot["saco_prev"] = _s2.number_input("Saco no exame anterior (cm)", 0.0, 15.0, 0.0, 0.1, key="ai_prot_saco_prev")
        _evo, _delta = evolucao_saco(prot["saco"], prot["saco_prev"])
        if _evo:
            st.metric("Variação do saco", f"{'+' if _delta >= 0 else ''}{fmt(_delta)} mm", delta=_evo,
                      delta_color="off")
        prot["ceus"] = st.checkbox("Estudo com contraste ultrassonográfico (CEUS)", key="ai_prot_ceus")
        prot["endoleak"] = st.selectbox("Endoleak", ["Ausente"] + list(ENDOLEAKS.keys()), key="ai_prot_el",
                                        format_func=lambda k: k if k in ("Ausente", "Indeterminado") else f"Tipo {k}")
        if prot["endoleak"] != "Ausente":
            prot["el_local"] = st.text_input("Localização do fluxo no saco (opcional)", "", key="ai_prot_el_loc",
                                             placeholder="ex.: na parede posterior, junto ao colo proximal")
            if prot["endoleak"] == "II":
                prot["nutridor"] = st.multiselect("Vaso nutridor", NUTRIDORES, key="ai_prot_nutr")
                prot["vaivem"] = st.checkbox("Espectro bidirecional (vaivém)", key="ai_prot_vaivem")
        if prot["endoleak"] == "Ausente" and _evo == "crescimento":
            st.warning("Crescimento do saco sem endoleak identificado: o laudo sugerirá endotensão (tipo V) "
                       "ou endoleak não detectado.")
    prot["colecao"] = st.checkbox("Coleção periprotética", key="ai_prot_col")
st.markdown("---")

# =========================================================
# 5. ARTÉRIAS ILÍACAS
# =========================================================
st.markdown("### 5. Artérias Ilíacas")
ilis = {}
_cols = st.columns(2)
for _i, (k, nome, tipo) in enumerate(ILIACAS):
    with _cols[_i % 2].expander(nome[0].upper() + nome[1:], expanded=False):
        s = {"avaliada": not st.checkbox("Não caracterizada", key=f"ai_{k}_nc")}
        if not s["avaliada"]:
            s["motivo"] = st.text_input("Motivo", "interposição gasosa", key=f"ai_{k}_mot")
            ilis[k] = s
            continue
        _e1, _e2 = st.columns(2)
        s["diam"] = _e1.number_input("Calibre (cm)", 0.0, 10.0, 0.0, 0.1, key=f"ai_{k}_diam")
        s["placas"] = _e2.selectbox("Ateromatose", PLACAS, key=f"ai_{k}_placas")
        if aneurisma_iliaco(tipo, s["diam"]):
            st.warning(f"≥ {fmt(ANEUR_ILIACA[tipo])} cm: aneurismático.")
            s["morf"] = st.selectbox("Morfologia", ["fusiforme", "sacular"], key=f"ai_{k}_morf")
            s["trombo"] = st.checkbox("Trombo mural", key=f"ai_{k}_trombo")
        campos_lesao(f"ai_{k}", s, st.container())
        ilis[k] = s
st.markdown("---")

# =========================================================
# 6. FEMORAIS COMUNS (sinais indiretos)
# =========================================================
st.markdown("### 6. Artérias Femorais Comuns (sinais indiretos)")
fem = {}
_f1, _f2 = st.columns(2)
fem["direita"] = _f1.selectbox("Onda — femoral comum direita", ONDAS_FEM, key="ai_fem_d")
fem["esquerda"] = _f2.selectbox("Onda — femoral comum esquerda", ONDAS_FEM, key="ai_fem_e")
st.markdown("---")

obs = st.text_area("Observações adicionais (entram no relatório):", "", key="ai_obs")

with st.expander("📐 Critérios utilizados"):
    st.markdown(f"""
- **Estenose** (razão de VPS lesão / pré-lesão): < {fmt(EST_MOD)} → < 50%; {fmt(EST_MOD)}–{fmt(EST_SEV)} → 50–70%; > {fmt(EST_SEV)} → > 70%.
- **Aorta**: {fmt(AO_ECTASIA)}–{fmt(AO_ANEURISMA - 0.1)} cm → subaneurismática; ≥ {fmt(AO_ANEURISMA)} cm → aneurisma (medida AP, parede externa a parede externa).
- **Ilíacas**: aneurisma se ≥ 1,5× o segmento adjacente ou ≥ {fmt(ANEUR_ILIACA['aic'])} cm (comum), {fmt(ANEUR_ILIACA['aie'])} cm (externa), {fmt(ANEUR_ILIACA['aii'])} cm (interna).
- **Limiares de tratamento (ESVS 2024, opcional)**: AAA ≥ {fmt(LIMIAR_TTO_H)} cm (homens) / ≥ {fmt(LIMIAR_TTO_M)} cm (mulheres); crescimento ≥ {fmt(CRESC_RAPIDO, 0)} mm/ano; aneurisma de ilíaca comum ≥ {fmt(LIMIAR_TTO_AIC)} cm.
- **Pós-EVAR**: variação do saco ≥ {fmt(VAR_SACO, 0)} mm é significativa. Crescimento sem endoleak → considerar endotensão (tipo V) ou endoleak oculto. Tipos I e III são de alta pressão.
- **Femorais comuns**: onda monofásica/tardus parvus sugere obstrução aortoilíaca a montante.
""")

# =========================================================
# 7. GERAÇÃO DO LAUDO
# =========================================================
def construir_laudo_aorta_iliacas():
    tecnica, relatorio, conclusao = montar_laudo(
        ao, ilis, fem, aaa, dis, prot, {"limiar": mencionar_limiar, "sexo": sexo}, obs)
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

    add_p("DE AORTA ABDOMINAL E ARTÉRIAS ILÍACAS", bold_pre="DUPLEX SCAN ", space_after=12)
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


if st.button("🚀 Gerar Laudo de Aorta e Ilíacas", use_container_width=True):
    doc, texto_viz = construir_laudo_aorta_iliacas()
    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    st.success("Laudo gerado com sucesso!")
    if modo_saida in ["Somente Visualização", "Visualização + DOCX"]:
        st.markdown("## 👁️ Visualização do Laudo")
        st.text_area("Laudo Gerado", value=texto_viz, height=600)
    if modo_saida in ["Somente DOCX", "Visualização + DOCX"]:
        st.download_button(
            "📥 Baixar Laudo de Aorta e Ilíacas (.docx)",
            buf,
            "Laudo_Aorta_Iliacas.docx",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True
        )
