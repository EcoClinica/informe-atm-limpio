import streamlit as st
import streamlit.components.v1 as components
from docxtpl import DocxTemplate
import datetime
import io
import re

# Configuración de página ancha profesional
st.set_page_config(page_title="Informe Ecográfico ATM", layout="wide")

# Estilo CSS original e impecable
st.markdown("""
    <style>
    .titulo-principal { color: #1E3A8A; font-weight: bold; text-align: center; }
    .sub-seccion { color: #0284C7; border-bottom: 2px solid #0284C7; padding-bottom: 5px; margin-bottom: 15px; }
    .titulo-medidas { font-size: 14px; font-weight: bold; margin-bottom: 5px; color: #FFFFFF !important; }
    .esfera { font-size: 16px; vertical-align: middle; margin-right: 5px; }
    .resultado-calculo { background-color: #E0F2FE; padding: 10px; border-radius: 5px; border-left: 4px solid #0284C7; margin-top: 10px; font-size: 14px; color: #1E3A8A !important; }
    </style>
""", unsafe_allow_html=True)

st.markdown("<h1 class='titulo-principal'>Informe Ecográfico de la Articulación Temporomandibular (ATM)</h1>", unsafe_allow_html=True)
st.markdown("<hr style='border: 1px solid #1E3A8A;'>", unsafe_allow_html=True)

# --- FUNCIÓN DEL MICRÓFONO CON CAJA DE TEXTO VISIBLE INTEGRADA ---
def componente_microfono_visible(lado_id):
    js_code = f"""
    <div style="font-family: sans-serif; display: flex; flex-direction: column; gap: 5px;">
        <div style="display: flex; gap: 10px; align-items: center;">
            <button id="btn_{lado_id}" class="btn-voz btn-azul" onclick="conmutarMicro('{lado_id}')" style="flex-shrink: 0;">🎙️ Dictar 3 Medidas</button>
            <input type="text" id="output_local_{lado_id}" placeholder="Esperando dictado..." readonly 
                   style="flex-grow: 1; padding: 6px; font-size: 15px; font-weight: bold; border: 2px solid #0284C7; border-radius: 4px; background-color: #FFFFFF; color: #000000; text-align: center;">
        </div>
        <p id="status_{lado_id}" style="font-size:11px; color:#666; margin: 2px 0 0 2px; height: 14px; overflow: hidden;">Micro listo</p>
    </div>

    <script>
    let recognition_{lado_id} = null;
    let activo_{lado_id} = false;

    function enviarAStreamlit(textoNumeros) {{
        if (window.Streamlit) {{
            Streamlit.setComponentValue(textoNumeros);
        }}
    }}

    function conmutarMicro(lado) {{
        const btn = document.getElementById('btn_' + lado);
        const status = document.getElementById('status_' + lado);
        const inputLocal = document.getElementById('output_local_' + lado);

        if (activo_{lado_id}) {{
            if (recognition_{lado_id}) {{
                recognition_{lado_id}.abort();
            }}
            resetearBoton(lado, "🛑 Dictado cancelado.");
            return;
        }}

        if (!('webkitSpeechRecognition' in window) && !('SpeechRecognition' in window)) {{
            status.innerText = "Navegador no compatible.";
            return;
        }}

        const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;
        recognition_{lado_id} = new SpeechRecognition();
        recognition_{lado_id}.lang = 'es-ES';
        recognition_{lado_id}.interimResults = false;
        recognition_{lado_id}.maxAlternatives = 1;

        activo_{lado_id} = true;
        btn.innerText = "🛑 Cancelar";
        btn.className = "btn-voz btn-rojo";
        status.innerText = "🎙️ Escuchando... Di los 3 números seguidos";
        status.style.color = "#0284C7";
        inputLocal.value = "";

        recognition_{lado_id}.start();

        recognition_{lado_id}.onresult = function(event) {{
            const texto = event.results[0][0].transcript;
            const matches = texto.replace(/,/g, '.').match(/[0-9]+(\\.[0-9]+)?/g);
            
            if (matches && matches.length >= 3) {{
                const resultadoCadena = matches[0] + " , " + matches[1] + " , " + matches[2];
                inputLocal.value = resultadoCadena;
                status.innerText = "✓ Medidas capturadas (" + texto + ")";
                status.style.color = "#16A34A";
                
                enviarAStreamlit(resultadoCadena);
            }} else {{
                status.innerText = "❌ No se detectaron 3 números (" + texto + ")";
                status.style.color = "#DC2626";
            }}
        }};

        recognition_{lado_id}.onerror = function(e) {{
            if (e.error !== 'aborted') {{
                status.innerText = "❌ Error de micro (" + e.error + ")";
                status.style.color = "#DC2626";
            }}
            resetearBoton(lado, status.innerText);
        }};
        
        recognition_{lado_id}.onend = function() {{
            resetearBoton(lado, status.innerText);
        }};
    }}

    function resetearBoton(lado, msg) {{
        activo_{lado_id} = false;
        const btn = document.getElementById('btn_' + lado);
        const status = document.getElementById('status_' + lado);
        btn.innerText = "🎙️ Dictar 3 Medidas";
        btn.className = "btn-voz btn-azul";
        if(msg) status.innerText = msg;
    }}

    (function() {{
        var stScript = document.createElement('script');
        stScript.src = "https://cdn.jsdelivr.net/npm/@streamlit/component-lib@1.4.0/dist/index.min.js";
        stScript.onload = function() {{
            window.addEventListener('load', function() {{
                Streamlit.setFrameHeight(65);
            }});
        }};
        document.head.appendChild(stScript);
    }})();
    </script>

    <style>
    .btn-voz {{ border: none; padding: 8px 14px; border-radius: 4px; cursor: pointer; font-weight: bold; font-size: 13px; transition: background 0.2s; height: 35px; }}
    .btn-azul {{ background-color: #0284C7; color: white; }}
    .btn-azul:hover {{ background-color: #0369A1; }}
    .btn-rojo {{ background-color: #DC2626; color: white; }}
    .btn-rojo:hover {{ background-color: #B91C1C; }}
    </style>
    """
    return components.html(js_code, height=65, scrolling=False)

# --- FUNCIÓN INTELIGENTE: AUTORRELLENA LAS 3 CASILLAS EN ORDEN DESDE EL DICTADO ---
def aplicar_dictado_a_casillas(texto_dictado, clave_dictado_previo, key_as, key_lat, key_pi):
    if key_as not in st.session_state:
        st.session_state[key_as] = ""
    if key_lat not in st.session_state:
        st.session_state[key_lat] = ""
    if key_pi not in st.session_state:
        st.session_state[key_pi] = ""
    if clave_dictado_previo not in st.session_state:
        st.session_state[clave_dictado_previo] = None

    if texto_dictado and isinstance(texto_dictado, str) and texto_dictado.strip():
        if texto_dictado != st.session_state[clave_dictado_previo]:
            numeros = re.findall(r"[0-9]+(?:\.[0-9]+)?", texto_dictado.replace(",", "."))
            if len(numeros) >= 3:
                st.session_state[key_as] = numeros[0]
                st.session_state[key_lat] = numeros[1]
                st.session_state[key_pi] = numeros[2]
                st.session_state[clave_dictado_previo] = texto_dictado

# --- FUNCIÓN MATEMÁTICA DEL ÍNDICE DE PULLINGER ---
def calcular_posicion_condilo(ant_sup_txt, post_inf_txt):
    try:
        if not ant_sup_txt or not post_inf_txt:
            return "Esperando medidas..."
        as_val = float(str(ant_sup_txt).replace(',', '.'))
        pi_val = float(str(post_inf_txt).replace(',', '.'))
        if (pi_val + as_val) == 0: 
            return "0.00"
        resultado = ((pi_val - as_val) / (pi_val + as_val)) * 100
        signo = "+" if resultado > 0 else ""
        return f"{signo}{resultado:.2f}"
    except ValueError:
        return "Medidas no válidas"

# --- FUNCIONES PARA GENERAR LA CONCLUSIÓN REDACTADA POR PARTES (a, b, c, d) ---
def _unir_minusculas(lista):
    if not lista:
        return "no especificado"
    if len(lista) == 1:
        return lista[0].lower()
    return ", ".join(x.lower() for x in lista[:-1]) + " y " + lista[-1].lower()

def _redactar_parte_a_condilo(morfologia, cartilago, relacion):
    formas_str = _unir_minusculas(morfologia)
    texto = f"Cóndilo con morfología {formas_str}"
    if cartilago and cartilago != "Regular":
        texto += f" y cartílago {cartilago.lower()}"
    texto += f", con relación cóndilo-cavidad glenoidea {relacion.lower()}."
    return texto

def _redactar_parte_b_espacio(espacio_lista):
    if not espacio_lista:
        return "Espacio articular no especificado."
    items_min = [x.lower() for x in espacio_lista]
    hallazgos = []
    if any("derrame anecoico" in x or "partículas ecogénicas" in x or "con derrame" in x for x in items_min):
        derrames = [x for x in espacio_lista if "derrame" in x.lower() or "partículas" in x.lower()]
        hallazgos.append(f"derrame articular ({_unir_minusculas(derrames)})")
    elif any("sin derrame" in x for x in items_min):
        hallazgos.append("sin derrame articular")

    if any("osteofito" in x for x in items_min):
        osteof = [x for x in espacio_lista if "osteofito" in x.lower()]
        hallazgos.append(_unir_minusculas(osteof))

    if any("sinovial" in x for x in items_min):
        sino = [x for x in espacio_lista if "sinovial" in x.lower()]
        hallazgos.append(_unir_minusculas(sino))

    otros = [
        x for x in espacio_lista
        if not any(k in x.lower() for k in ["derrame", "partículas", "sin derrame", "osteofito", "sinovial"])
    ]
    if otros:
        hallazgos.append(_unir_minusculas(otros))

    if not hallazgos:
        return f"Espacio articular: {_unir_minusculas(espacio_lista)}."

    if len(hallazgos) == 1:
        resumen = hallazgos[0]
    else:
        resumen = ", ".join(hallazgos[:-1]) + " y " + hallazgos[-1]
    return f"Espacio articular con {resumen}."

def _redactar_parte_c_disco_apertura(ecoestructura, situacion, hora_cerrada, cerrada_txt, abierta_txt):
    eco_min = ecoestructura.lower() if ecoestructura else "no especificado"
    sit_min = situacion.lower() if situacion else ""
    cerrada_min = cerrada_txt[0].lower() + cerrada_txt[1:] if cerrada_txt else ""
    abierta_min = abierta_txt[0].lower() + abierta_txt[1:] if abierta_txt else ""
    hora_str = f" en hora {hora_cerrada}" if hora_cerrada else ""

    disco_base = f"Disco de ecoestructura {eco_min}"
    if sit_min:
        disco_base += f" ({sit_min})"
    disco_base += f"; con boca cerrada{hora_str} {cerrada_min}"
    if abierta_min:
        disco_base += f", y durante la apertura bucal máxima se observa {abierta_min}"
    disco_base += "."
    return disco_base

def _redactar_parte_d_reposicion(repo_forma, repo_tipo):
    if repo_forma == "Espontánea":
        forma_txt = "reposiciona espontáneamente al cerrar la boca"
    elif "paciente" in repo_forma.lower():
        forma_txt = "al cerrar la boca requiere maniobras mandibulares por parte del paciente para su recaptación"
    elif "médico" in repo_forma.lower():
        forma_txt = "al cerrar la boca requiere maniobras mandibulares por parte del médico para su recaptación"
    else:
        forma_txt = f"al cerrar la boca: {repo_forma.lower()}" if repo_forma else "al cerrar la boca"

    if repo_tipo:
        tipo_min = repo_tipo[0].lower() + repo_tipo[1:]
        return f"{forma_txt} ({tipo_min})."
    return f"{forma_txt}."

def _redactar_atm_redactada(
    titulo_atm, morfologia, cartilago, espacio, relacion,
    ecoestructura, situacion, hora_cerrada, cerrada_txt, abierta_txt, repo_forma, repo_tipo
):
    parte_a = _redactar_parte_a_condilo(morfologia, cartilago, relacion)
    parte_b = _redactar_parte_b_espacio(espacio)
    parte_c = _redactar_parte_c_disco_apertura(ecoestructura, situacion, hora_cerrada, cerrada_txt, abierta_txt)
    parte_d = _redactar_parte_d_reposicion(repo_forma, repo_tipo)
    return f"{titulo_atm}: {parte_a} {parte_b} {parte_c} {parte_d}"

def construir_conclusion_redactada(
    morfologia_der, cartilago_der, espacio_der, relacion_der,
    ecoestructura_der, situacion_der, hora_cerrada_der, cerrada_txt_der, open_txt_der, repo_forma_der, repo_tipo_der,
    morfologia_izq, cartilago_izq, espacio_izq, relacion_izq,
    ecoestructura_izq, situacion_izq, hora_cerrada_izq, cerrada_txt_izq, open_txt_izq, repo_forma_izq, repo_tipo_izq,
):
    atm_d = _redactar_atm_redactada(
        "ATM derecha", morfologia_der, cartilago_der, espacio_der, relacion_der,
        ecoestructura_der, situacion_der, hora_cerrada_der, cerrada_txt_der, open_txt_der, repo_forma_der, repo_tipo_der
    )
    atm_i = _redactar_atm_redactada(
        "ATM izquierda", morfologia_izq, cartilago_izq, espacio_izq, relacion_izq,
        ecoestructura_izq, situacion_izq, hora_cerrada_izq, cerrada_txt_izq, open_txt_izq, repo_forma_izq, repo_tipo_izq
    )
    return f"{atm_d}\n\n{atm_i}"

# --- DATOS GENERALES DEL PACIENTE ---
st.subheader("📋 Datos del Paciente")
cp1, cp2, cp3, cp4 = st.columns(4)
with cp1:
    nombres = st.text_input("Nombres:")
    apellidos = st.text_input("Apellidos:")
with cp2:
    edad = st.text_input("Edad:")
    derivado = st.text_input("Paciente derivado por Dr/a:")
with cp3:
    fecha = st.date_input("Fecha:", datetime.date.today(), format="DD/MM/YYYY")
    motivo = st.text_input("Motivo de consulta:")
with cp4:
    antecedentes = st.text_input("Antecedentes relacionados:")
    tratamiento_act = st.text_input("Tratamiento actual:")

st.markdown("<br>", unsafe_allow_html=True)

# --- OPCIONES MÉDICAS ---
opts_morfologia = ["Redondeado", "Aplanado", "En pico de pájaro (en punta)", "Con cresta central", "Con cresta marginal"]
opts_cartilago = ["Regular", "Irregular", "Fragmentado, sin exposición del hueso subyacente", "Fragmentado con exposición del hueso subyacente"]
opts_espacio = ["Libre", "Sin derrame articular", "Con engrosamiento sinovial", "Con derrame anecoico", "Con derrame articular y con partículas ecogénicas", "Osteofitos"]
opts_ecoestructura = ["Homogénea, hipoecogénico", "Heterogénea", "Irregular"]
opts_situacion = ["Central, cubre la cabeza condilar", "Cubre parcialmente la cabeza condilar", "Desplazamiento, no cubre la cabeza condilar"]
opts_relacion = ["Central", "Anterior", "Posterior"]
opts_horas = ["", "12", "11", "10", "1", "2", "otra"]
opts_boca_cerrada = ["Cubre totalmente la cabeza del cóndilo", "Cubre parcialmente la cabeza del cóndilo", "Desplazamiento, no cubre la cabeza condilar"]
opts_boca_abierta = [
    "Desplazamiento discal normal, cubre la cabeza del cóndilo",
    "Desplazamiento anterior, el disco cubre parcialmente la cabeza del cóndilo",
    "Desplazamiento anterior con subluxación discal, el cóndilo contacta con la cavidad glenoidea",
    "Desplazamiento anterior con luxación discal, el cóndilo contacta con la cavidad glenoidea",
    "Desplazamiento posterior, el disco cubre parcialmente la cabeza del cóndilo",
    "Desplazamiento posterior con subluxación discal, el cóndilo contacta con la cavidad glenoidea",
    "Desplazamiento posterior con luxación discal, el cóndilo contacta con la cavidad glenoidea"
]
opts_repo_forma = ["Espontánea", "Requiere maniobras mandibulares para su recaptación por parte del paciente", "Requiere maniobras mandibulares para su recaptación por parte del médico"]
opts_repo_tipo = ["Completa, cubre la cabeza del cóndilo", "Incompleta, vuelve a posicionarse en anterior", "Incompleta, vuelve a posicionarse en posterior", "No se reposiciona"]

# --- COLUMNAS PARALELAS ---
col_der, col_izq = st.columns(2)

# --- ARTICULACIÓN DERECHA ---
with col_der:
    st.markdown("<h2 class='sub-seccion'><span class='esfera'>🔹</span>Estudio ATM Derecha</h2>", unsafe_allow_html=True)
    
    st.subheader("Cóndilo Mandibular Derecho")
    morfologia_der = st.multiselect("Morfología cabeza condilar (D):", opts_morfologia, default=["Redondeado"], key="m_der")
    cartilago_der = st.selectbox("Cartílago articular (D):", opts_cartilago, key="ca_der")
    espacio_der = st.multiselect("Espacio articular (D):", opts_espacio, default=["Libre"], key="es_der")
    
    st.markdown("<p class='titulo-medidas'>Medidas (mm):</p>", unsafe_allow_html=True)
    
    dictado_der = componente_microfono_visible("der")
    aplicar_dictado_a_casillas(dictado_der, "_prev_dictado_der", "man_as_der", "man_lat_der", "man_pi_der")
    
    m1, m2, m3 = st.columns(3)
    with m1: manual_as_der = st.text_input("Anterosuperior (D)", key="man_as_der")
    with m2: manual_lat_der = st.text_input("Lateral (D)", key="man_lat_der")
    with m3: manual_pi_der = st.text_input("Posteroinferior (D)", key="man_pi_der")
    
    med_as_der, med_lat_der, med_pi_der = manual_as_der, manual_lat_der, manual_pi_der
    
    res_der = calcular_posicion_condilo(med_as_der, med_pi_der)
    st.markdown(f"<div class='resultado-calculo'><strong>🧮 Índice de posición condilar (Pullinger) (D):</strong> {res_der}</div>", unsafe_allow_html=True)
    relacion_der = st.selectbox("Relación cóndilo-cavidad glenoidea (D):", opts_relacion, key="rel_der")
    
    st.subheader("Disco Articular Derecho")
    ecoestructura_der = st.selectbox("Ecoestructura (D):", opts_ecoestructura, key="eco_der")
    situacion_der = st.selectbox("Situación (D):", opts_situacion, key="sit_der")
    
    st.markdown("<br>**Posición con Boca Cerrada (D):**", unsafe_allow_html=True)
    hora_cerrada_der = st.selectbox("En hora", opts_horas, key="h_c_der")
    cerrada_txt_der = st.selectbox("Estado (D):", opts_boca_cerrada, key="c_txt_der", label_visibility="collapsed")
    
    st.subheader("Estudio Dinámico Derecho")
    open_txt_der = st.selectbox("Boca abierta (D):", opts_boca_abierta, key="a_txt_der")
    
    st.subheader("Reposición del Disco Articular (D)")
    repo_forma_der = st.selectbox("Forma de producirse (D):", opts_repo_forma, key="rf_der")
    repo_tipo_der = st.selectbox("Tipo de reposición (D):", opts_repo_tipo, key="rt_der")

# --- ARTICULACIÓN IZQUIERDA ---
with col_izq:
    st.markdown("<h2 class='sub-seccion'><span class='esfera'>🔹</span>Estudio ATM Izquierda</h2>", unsafe_allow_html=True)
    
    st.subheader("Cóndilo Mandibular Izquierdo")
    morfologia_izq = st.multiselect("Morfología cabeza condilar (I):", opts_morfologia, default=["Redondeado"], key="m_izq")
    cartilago_izq = st.selectbox("Cartílago articular (I):", opts_cartilago, key="ca_izq")
    espacio_izq = st.multiselect("Espacio articular (I):", opts_espacio, default=["Libre"], key="es_izq")
    
    st.markdown("<p class='titulo-medidas'>Medidas (mm):</p>", unsafe_allow_html=True)
    
    dictado_izq = componente_microfono_visible("izq")
    aplicar_dictado_a_casillas(dictado_izq, "_prev_dictado_izq", "man_as_izq", "man_lat_izq", "man_pi_izq")
    
    m4, m5, m6 = st.columns(3)
    with m4: manual_as_izq = st.text_input("Anterosuperior (I)", key="man_as_izq")
    with m5: manual_lat_izq = st.text_input("Lateral (I)", key="man_lat_izq")
    with m6: manual_pi_izq = st.text_input("Posteroinferior (I)", key="man_pi_izq")
    
    med_as_izq, med_lat_izq, med_pi_izq = manual_as_izq, manual_lat_izq, manual_pi_izq
    
    res_izq = calcular_posicion_condilo(med_as_izq, med_pi_izq)
    st.markdown(f"<div class='resultado-calculo'><strong>🧮 Índice de posición condilar (Pullinger) (I):</strong> {res_izq}</div>", unsafe_allow_html=True)
    relacion_izq = st.selectbox("Relación cóndilo-cavidad glenoidea (I):", opts_relacion, key="rel_izq")
    
    st.subheader("Disco Articular Izquierdo")
    ecoestructura_izq = st.selectbox("Ecoestructura (I):", opts_ecoestructura, key="eco_izq")
    situacion_izq = st.selectbox("Situación (I):", opts_situacion, key="sit_izq")
    
    st.markdown("<br>**Posición con Boca Cerrada (I):**", unsafe_allow_html=True)
    hora_cerrada_izq = st.selectbox("En hora", opts_horas, key="h_c_izq")
    cerrada_txt_izq = st.selectbox("Estado (I):", opts_boca_cerrada, key="c_txt_izq", label_visibility="collapsed")
    
    st.subheader("Estudio Dinámico Izquierdo")
    open_txt_izq = st.selectbox("Boca abierta (I):", opts_boca_abierta, key="a_txt_izq")
    
    st.subheader("Reposición del Disco Articular (I)")
    repo_forma_izq = st.selectbox("Forma de producirse (I):", opts_repo_forma, key="rf_izq")
    repo_tipo_izq = st.selectbox("Tipo de reposición (I):", opts_repo_tipo, key="rt_izq")

st.markdown("<br><hr style='border: 1px solid #1E3A8A;'>", unsafe_allow_html=True)

conclusion_sugerida = construir_conclusion_redactada(
    morfologia_der, cartilago_der, espacio_der, relacion_der,
    ecoestructura_der, situacion_der, hora_cerrada_der, cerrada_txt_der, open_txt_der, repo_forma_der, repo_tipo_der,
    morfologia_izq, cartilago_izq, espacio_izq, relacion_izq,
    ecoestructura_izq, situacion_izq, hora_cerrada_izq, cerrada_txt_izq, open_txt_izq, repo_forma_izq, repo_tipo_izq,
)

if "conclusion_box" not in st.session_state:
    st.session_state.conclusion_box = conclusion_sugerida
    st.session_state.ultima_sugerida = conclusion_sugerida
    st.session_state.editada_a_mano = False
elif not st.session_state.editada_a_mano and conclusion_sugerida != st.session_state.ultima_sugerida:
    st.session_state.conclusion_box = conclusion_sugerida
    st.session_state.ultima_sugerida = conclusion_sugerida

def _al_editar_conclusion():
    st.session_state.editada_a_mano = True

c_txt, c_btn = st.columns([6, 1])
with c_btn:
    st.markdown("<br>", unsafe_allow_html=True)
    if st.button("🔄 Auto"):
        st.session_state.conclusion_box = conclusion_sugerida
        st.session_state.ultima_sugerida = conclusion_sugerida
        st.session_state.editada_a_mano = False

with c_txt:
    conclusion = st.text_area(
        "📝 CONCLUSIÓN / OBSERVACIONES:",
        height=150,
        key="conclusion_box",
        on_change=_al_editar_conclusion,
    )

# --- SECCIÓN DE DESCARGA ---
st.subheader("💾 Finalizar Informe")

try:
    doc = DocxTemplate("plantilla_atm.docx")
    morfologia_der_txt = ", ".join(morfologia_der)
    espacio_der_txt = ", ".join(espacio_der)
    morfologia_izq_txt = ", ".join(morfologia_izq)
    espacio_izq_txt = ", ".join(espacio_izq)

    pullinger_der_fmt = f"{res_der}%" if res_der not in ("Esperando medidas...", "Medidas no válidas") else res_der
    pullinger_izq_fmt = f"{res_izq}%" if res_izq not in ("Esperando medidas...", "Medidas no válidas") else res_izq

    contexto = {
        'nombres': nombres, 'apellidos': apellidos, 'edad': edad, 'derivado': derivado,
        'fecha': fecha.strftime("%d/%m/%Y"), 'motivo': motivo, 'antecedentes': antecedentes, 'tratamiento_act': tratamiento_act,

        # Derecha - claves originales y descriptivas para plantilla_atm.docx
        'morfologia_der': morfologia_der_txt, 'condilo_der': morfologia_der_txt, 'condilo_mandibular_der': morfologia_der_txt,
        'cartilago_der': cartilago_der,
        'espacio_der': espacio_der_txt, 'derrame_der': espacio_der_txt, 'derrame_articular_der': espacio_der_txt, 'espacio_articular_der': espacio_der_txt,
        'med_as_der': med_as_der, 'med_lat_der': med_lat_der, 'med_pi_der': med_pi_der,
        'anterior_der': med_as_der, 'lateral_der': med_lat_der, 'posterior_der': med_pi_der,
        'ecoestructura_der': ecoestructura_der,
        'situacion_der': situacion_der, 'disco_der': situacion_der, 'disco_articular_der': situacion_der,
        'relacion_der': relacion_der, 'relacion_condilo_der': relacion_der,
        'calculo_relacion_der': res_der, 'pullinger_der': pullinger_der_fmt, 'indice_pullinger_der': pullinger_der_fmt, 'porcentaje_pullinger_der': pullinger_der_fmt,
        'hora_cerrada_der': hora_cerrada_der, 'hora_der': hora_cerrada_der, 'situacion_hora_der': hora_cerrada_der,
        'cerrada_txt_der': cerrada_txt_der, 'boca_cerrada_der': cerrada_txt_der,
        'abierta_txt_der': open_txt_der, 'boca_abierta_der': open_txt_der,
        'repo_forma_der': repo_forma_der, 'repo_tipo_der': repo_tipo_der,
        'reposicion_der': f"{repo_forma_der} — {repo_tipo_der}".strip(" —"),

        # Izquierda - claves originales y descriptivas para plantilla_atm.docx
        'morfologia_izq': morfologia_izq_txt, 'condilo_izq': morfologia_izq_txt, 'condilo_mandibular_izq': morfologia_izq_txt,
        'cartilago_izq': cartilago_izq,
        'espacio_izq': espacio_izq_txt, 'derrame_izq': espacio_izq_txt, 'derrame_articular_izq': espacio_izq_txt, 'espacio_articular_izq': espacio_izq_txt,
        'med_as_izq': med_as_izq, 'med_lat_izq': med_lat_izq, 'med_pi_izq': med_pi_izq,
        'anterior_izq': med_as_izq, 'lateral_izq': med_lat_izq, 'posterior_izq': med_pi_izq,
        'ecoestructura_izq': ecoestructura_izq,
        'situacion_izq': situacion_izq, 'disco_izq': situacion_izq, 'disco_articular_izq': situacion_izq,
        'relacion_izq': relacion_izq, 'relacion_condilo_izq': relacion_izq,
        'calculo_relacion_izq': res_izq, 'pullinger_izq': pullinger_izq_fmt, 'indice_pullinger_izq': pullinger_izq_fmt, 'porcentaje_pullinger_izq': pullinger_izq_fmt,
        'hora_cerrada_izq': hora_cerrada_izq, 'hora_izq': hora_cerrada_izq, 'situacion_hora_izq': hora_cerrada_izq,
        'cerrada_txt_izq': cerrada_txt_izq, 'boca_cerrada_izq': cerrada_txt_izq,
        'abierta_txt_izq': open_txt_izq, 'boca_abierta_izq': open_txt_izq,
        'repo_forma_izq': repo_forma_izq, 'repo_tipo_izq': repo_tipo_izq,
        'reposicion_izq': f"{repo_forma_izq} — {repo_tipo_izq}".strip(" —"),

        'conclusion': conclusion
    }
    
    doc.render(contexto)
    
    bio = io.BytesIO()
    doc.save(bio)
    bio.seek(0)
    
    nombre_archivo = f"Informe_ATM_{apellidos}_{nombres}.docx".replace(" ", "_")
    
    st.download_button(
        label="🚀 DESCARGAR INFORME EN WORD",
        data=bio,
        file_name=nombre_archivo,
        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )
except Exception as e:
    st.error(f"Error al preparar el documento: {e}")
