import streamlit as st
import streamlit.components.v1 as components
import datetime
import io
import re
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

def generar_plantilla_fiel(ctx_datos):
    doc = Document()
    
    for section in doc.sections:
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)
        
    AZUL_CLINICA = RGBColor(2, 132, 199)
    NEGRO = RGBColor(0, 0, 0)
    GRIS_LINEA = RGBColor(156, 163, 175)
    
    p_titulo = doc.add_paragraph()
    p_titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_titulo.paragraph_format.space_after = Pt(12)
    r_t1 = p_titulo.add_run("INFORME ECOGRÁFICO DE LA ARTICULACIÓN\nTEMPOROMANDIBULAR (ATM)")
    r_t1.bold = True
    r_t1.font.name = 'Arial'
    r_t1.font.size = Pt(14)
    r_t1.font.color.rgb = AZUL_CLINICA
    
    p_linea = doc.add_paragraph()
    r_l1 = p_linea.add_run("--------------------------------------------------------------------------------")
    r_l1.font.name = 'Arial'
    r_l1.font.color.rgb = GRIS_LINEA
    
    # --- TABLA INVISIBLE PARA ALINEACIÓN PERFECTA DE MÁRGENES ---
    tabla_datos = doc.add_table(rows=2, cols=2)
    tabla_datos.autofit = False
    tabla_datos.columns[0].width = Inches(4.5)
    tabla_datos.columns[1].width = Inches(2.4)
    
    def agregar_celda_campo(celda, etiqueta, valor):
        p_celda = celda.paragraphs[0]
        p_celda.paragraph_format.space_after = Pt(4)
        r_etiq = p_celda.add_run(etiqueta)
        r_etiq.bold = True
        r_etiq.font.name = 'Arial'
        r_val = p_celda.add_run(str(valor))
        r_val.font.name = 'Arial'

    agregar_celda_campo(tabla_datos.cell(0, 0), "Paciente: ", ctx_datos.get('paciente', ''))
    agregar_celda_campo(tabla_datos.cell(0, 1), "Edad: ", ctx_datos.get('edad', ''))
    agregar_celda_campo(tabla_datos.cell(1, 0), "Fecha: ", ctx_datos.get('fecha', ''))
    agregar_celda_campo(tabla_datos.cell(1, 1), "Derivado por: ", ctx_datos.get('derivado', ''))
    
    p_motivo = doc.add_paragraph()
    p_motivo.paragraph_format.space_before = Pt(4)
    p_motivo.paragraph_format.space_after = Pt(8)
    r_mot_etiq = p_motivo.add_run("Motivo de consulta: ")
    r_mot_etiq.bold = True
    r_mot_etiq.font.name = 'Arial'
    r_mot_val = p_motivo.add_run(ctx_datos.get('motivo', ''))
    r_mot_val.font.name = 'Arial'
    
    p_linea_desc = doc.add_paragraph()
    p_linea_desc.paragraph_format.space_before = Pt(6)
    p_linea_desc.paragraph_format.space_after = Pt(12)
    r_ldesc = p_linea_desc.add_run("--------------------------------------------------------------------------------")
    r_ldesc.font.name = 'Arial'
    r_ldesc.font.color.rgb = GRIS_LINEA
    
    p_estudio = doc.add_paragraph()
    p_estudio.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_est = p_estudio.add_run("ESTUDIO DINÁMICO DE AMBAS ATM")
    r_est.bold = True
    r_est.font.name = 'Arial'
    r_est.font.size = Pt(12)
    r_est.font.color.rgb = AZUL_CLINICA
    
    def agregar_bloque_atm(lado_nombre, prefijo):
        p_sub = doc.add_paragraph()
        p_sub.paragraph_format.space_before = Pt(12)
        r_sub = p_sub.add_run(f"ESTUDIO ARTICULACIÓN TEMPOROMANDIBULAR {lado_nombre}")
        r_sub.bold = True
        r_sub.font.name = 'Arial'
        r_sub.font.size = Pt(11)
        r_sub.font.color.rgb = AZUL_CLINICA
        
        p_campos = doc.add_paragraph()
        p_campos.paragraph_format.space_after = Pt(4)
        
        def add_campo(parrafo, etiqueta, valor, espacio="   "):
            r_etiq = parrafo.add_run(etiqueta)
            r_etiq.bold = True
            r_etiq.font.name = 'Arial'
            r_val = parrafo.add_run(f"{valor}{espacio}")
            r_val.font.name = 'Arial'
            
        add_campo(p_campos, "Cóndilo mandibular: ", ctx_datos.get(f'condilo_{prefijo}', ''), "\n")
        add_campo(p_campos, "Espacio articular: ", ctx_datos.get(f'espacio_{prefijo}', ''), "\n")
        add_campo(p_campos, "Derrame articular: ", ctx_datos.get(f'derrame_{prefijo}', ''), "")
            
        p_med = doc.add_paragraph()
        p_med.paragraph_format.space_after = Pt(4)
        r_m_tit = p_med.add_run("Medidas condilares: ")
        r_m_tit.bold = True
        r_m_tit.font.name = 'Arial'
        
        r_ant = p_med.add_run("Anterior ")
        r_ant.italic = True
        r_ant.font.name = 'Arial'
        p_med.add_run(f"{ctx_datos.get(f'med_as_{prefijo}', '')} mm.  ").font.name = 'Arial'
        
        r_lat = p_med.add_run("Lateral: ")
        r_lat.italic = True
        r_lat.font.name = 'Arial'
        p_med.add_run(f"{ctx_datos.get(f'med_lat_{prefijo}', '')} mm.  ").font.name = 'Arial'
        
        r_post = p_med.add_run("Posterior: ")
        r_post.italic = True
        r_post.font.name = 'Arial'
        p_med.add_run(f"{ctx_datos.get(f'med_pi_{prefijo}', '')} mm.\n").font.name = 'Arial'
        
        add_campo(p_med, "Posición condilar (Pullinger): ", ctx_datos.get(f'pullinger_{prefijo}', ''), "\n")
        add_campo(p_med, "Relación cóndilo-fosa glenoidea: ", ctx_datos.get(f'relacion_{prefijo}', ''), "")
        
        p_disc = doc.add_paragraph()
        p_disc.paragraph_format.space_after = Pt(4)
        add_campo(p_disc, "Disco articular: ", ctx_datos.get(f'disco_{prefijo}', ''), "                                                           ")
        add_campo(p_disc, "Situación en hora: ", ctx_datos.get(f'hora_{prefijo}', ''), "")
        
        p_din = doc.add_paragraph()
        r_din_tit = p_din.add_run("Estudio dinámico:\n")
        r_din_tit.bold = True
        r_din_tit.font.name = 'Arial'
        
        add_campo(p_din, "·       Boca cerrada: ", ctx_datos.get(f'cerrada_{prefijo}', ''), "\n")
        add_campo(p_din, "·       Boca abierta: ", ctx_datos.get(f'abierta_{prefijo}', ''), "\n")
        add_campo(p_din, "·       Reposición: ", ctx_datos.get(f'repo_{prefijo}', ''), "")
        
    agregar_bloque_atm("DERECHA", "der")
    agregar_bloque_atm("IZQUIERDA", "izq")
    
    p_linea2 = doc.add_paragraph()
    p_linea2.add_run("--------------------------------------------------------------------------------").font.color.rgb = GRIS_LINEA
    
    p_c = doc.add_paragraph()
    r_c = p_c.add_run("CONCLUSIÓN: ")
    r_c.bold = True
    r_c.font.name = 'Arial'
    r_c.font.color.rgb = AZUL_CLINICA
    p_c.add_run(ctx_datos.get('conclusion', '')).font.name = 'Arial'
    
    bio = io.BytesIO()
    doc.save(bio)
    bio.seek(0)
    return bio

st.set_page_config(page_title="Informe Ecográfico ATM", layout="wide", page_icon="🎙️")

st.markdown("""
    <style>
    .titulo-principal { color: #1E3A8A; font-weight: bold; text-align: center; margin-top: -20px; }
    .sub-seccion { color: #0284C7; border-bottom: 2px solid #0284C7; padding-bottom: 5px; margin-bottom: 15px; font-size: 20px; }
    .titulo-medidas { font-size: 14px; font-weight: bold; margin-bottom: 5px; color: #1E3A8A !important; }
    .resultado-calculo { background-color: #E0F2FE; padding: 12px; border-radius: 5px; border-left: 4px solid #0284C7; margin-top: 10px; margin-bottom: 15px; font-size: 14px; color: #1E3A8A !important; font-weight: bold; }
    </style>
""", unsafe_allow_html=True)

st.markdown("<h1 class='titulo-principal'>Informe Ecográfico de la Articulación Temporomandibular (ATM)</h1>", unsafe_allow_html=True)

def componente_microfono_visible(lado_id):
    js_code = f"""
    <div style="font-family: sans-serif; display: flex; gap: 10px; align-items: center;">
        <button id="btn_{lado_id}" onclick="conmutarMicro('{lado_id}')" style="background-color:#0284C7; color:white; border:none; padding:6px 12px; border-radius:4px; font-weight:bold; cursor:pointer;">🎙️ Dictar 3 Medidas</button>
        <input type="text" id="out_{lado_id}" readonly style="padding:4px; border:2px solid #0284C7; border-radius:4px; text-align:center; width:150px;">
    </div>
    <script>
    let rec_{lado_id} = null; let act_{lado_id} = false;
    function conmutarMicro(l) {{
        const btn = document.getElementById('btn_'+l); const inp = document.getElementById('out_'+l);
        if(act_{lado_id}) {{ rec_{lado_id}.abort(); return; }}
        const SR = window.SpeechRecognition || window.webkitSpeechRecognition; if(!SR) return;
        rec_{lado_id} = new SR(); rec_{lado_id}.lang='es-ES'; act_{lado_id}=true; btn.innerText="🛑 Parar";
        rec_{lado_id}.start();
        rec_{lado_id}.onresult = function(e) {{
            const t = e.results[0][0].transcript.replace(/,/g, '.');
            const m = t.match(/[0-9]+(\\.[0-9]+)?/g);
            if(m && m.length >= 3) {{ inp.value = m[0]+" , "+m[1]+" , "+m[2]; if(window.Streamlit) Streamlit.setComponentValue(inp.value); }}
        }};
        rec_{lado_id}.onend = function() {{ act_{lado_id}=false; btn.innerText="🎙️ Dictar 3 Medidas"; }};
    }}
    (function() {{
        var s = document.createElement('script'); s.src = "https://cdn.jsdelivr.net/npm/@streamlit/component-lib@1.4.0/dist/index.min.js";
        s.onload = function() {{ window.addEventListener('load', function() {{ Streamlit.setFrameHeight(40); }}); }}; document.head.appendChild(s);
    }})();
    </script>
    """
    return components.html(js_code, height=40)

st.subheader("📋 Datos del Paciente")
with st.container(border=True):
    cp1, cp2, cp3 = st.columns(3)
    with cp1:
        nombres = st.text_input("Paciente:")
        edad = st.text_input("Edad:")
    with cp2:
        fecha = st.date_input("Fecha:", datetime.date.today(), format="DD/MM/YYYY")
        derivado = st.text_input("Derivado por:")
    with cp3:
        motivo = st.text_input("Motivo de consulta:")

opts_condilo = ["Redondeado", "Aplanado", "En pico de pájaro (en punta)", "Con cresta central", "Con cresta marginal"]
opts_espacio = ["Libre", "Con engrosamiento sinovial", "Osteofitos", "Regular", "Irregular"]
opts_derrame = ["Sin derrame articular", "Con derrame anecoico", "Con derrame articular y con partículas ecogénicas"]
opts_relacion = ["Central", "Anterior", "Posterior"]
opts_disco = ["Homogénea, hipoecogénico", "Heterogénea", "Irregular"]
opts_horas = ["12", "11", "10", "1", "2"]
opts_boca_cerrada = ["Cubre totalmente la cabeza del cóndilo", "Cubre parcialmente la cabeza del cóndilo", "Desplazamiento, no cubre la cabeza condilar"]
opts_boca_abierta = ["Desplazamiento discal normal, cubre la cabeza del cóndilo", "Desplazamiento anterior, el disco cubre parcialmente la cabeza del cóndilo", "Desplazamiento anterior con subluxación discal", "Desplazamiento anterior con luxación discal"]
opts_repo = ["Espontánea", "Requiere maniobras del paciente", "Requiere maniobras del médico", "No se reposiciona"]

col_der, col_izq = st.columns(2)

def evaluar_pullinger(anterior, posterior):
    val_ant = str(anterior).strip()
    val_post = str(posterior).strip()
    if not val_ant or not val_post:
        return "Pendiente"
    try:
        v_a = float(val_ant.replace(',', '.'))
        v_p = float(val_post.replace(',', '.'))
        resultado = ((v_p - v_a) / (v_p + v_a)) * 100
        signo = "+" if resultado > 0 else ""
        return f"{signo}{resultado:.2f}%"
    except ValueError:
        return "Pendiente"

with col_der:
    with st.container(border=True):
        st.markdown("<h2 class='sub-seccion'>🔹ATM Derecha</h2>", unsafe_allow_html=True)
        condilo_der = st.multiselect("Cóndilo (D):", opts_condilo, key="c_d")
        espacio_der = st.multiselect("Espacio (D):", opts_espacio, key="e_d")
        derrame_der = st.multiselect("Derrame (D):", opts_derrame, key="d_d")
        
        st.markdown("<p class='titulo-medidas'>Medidas condilares (mm):</p>", unsafe_allow_html=True)
        r_md = componente_microfono_visible("der")
        
        m1, m2, m3 = st.columns(3)
        with m1: ma_d = st.text_input("Anterior (D)", value="", key="ma_d")
        with m2: ml_d = st.text_input("Lateral (D)", value="", key="ml_d")
        with m3: mp_d = st.text_input("Posterior (D)", value="", key="mp_d")
        
        # El micrófono escribe directo en la UI, pero si la UI está vacía, manda la cadena vacía exacta.
        v1 = ma_d.strip()
        v2 = ml_d.strip()
        v3 = mp_d.strip()
        
        res_d = evaluar_pullinger(v1, v3)
        st.markdown(f"<div class='resultado-calculo'>🧮 Pullinger (D): {res_d}</div>", unsafe_allow_html=True)
        
        rel_d = st.multiselect("Relación (D):", opts_relacion, key="r_d")
        disc_d = st.multiselect("Disco (D):", opts_disco, key="di_d")
        h_d = st.multiselect("Hora (D):", opts_horas, key="h_d")
        cerr_d = st.multiselect("Boca cerrada (D):", opts_boca_cerrada, key="ce_d")
        ab_d = st.multiselect("Boca abierta (D):", opts_boca_abierta, key="ab_d")
        rep_d = st.multiselect("Reposición (D):", opts_repo, key="re_d")

with col_izq:
    with st.container(border=True):
        st.markdown("<h2 class='sub-seccion'>🔹ATM Izquierda</h2>", unsafe_allow_html=True)
        condilo_izq = st.multiselect("Cóndilo (I):", opts_condilo, key="c_i")
        espacio_izq = st.multiselect("Espacio (I):", opts_espacio, key="e_i")
        derrame_izq = st.multiselect("Derrame (I):", opts_derrame, key="d_i")
        
        st.markdown("<p class='titulo-medidas'>Medidas condilares (mm):</p>", unsafe_allow_html=True)
        r_mi = componente_microfono_visible("izq")
        
        m4, m5, m6 = st.columns(3)
        with m4: ma_i = st.text_input("Anterior (I)", value="", key="ma_i")
        with m5: ml_i = st.text_input("Lateral (I)", value="", key="ml_i")
        with m6: mp_i = st.text_input("Posterior (I)", value="", key="mp_i")
        
        v4 = ma_i.strip()
        v5 = ml_i.strip()
        v6 = mp_i.strip()
        
        res_i = evaluar_pullinger(v4, v6)
        st.markdown(f"<div class='resultado-calculo'>🧮 Pullinger (I): {res_i}</div>", unsafe_allow_html=True)
        
        rel_i = st.multiselect("Relación (I):", opts_relacion, key="r_i")
        disc_i = st.multiselect("Disco (I):", opts_disco, key="di_i")
        h_i = st.multiselect("Hora (I):", opts_horas, key="h_i")
        cerr_i = st.multiselect("Boca cerrada (I):", opts_boca_cerrada, key="ce_i")
        ab_i = st.multiselect("Boca abierta (I):", opts_boca_abierta, key="ab_i")
        rep_i = st.multiselect("Reposición (I):", opts_repo, key="re_i")

st.markdown("<br>", unsafe_allow_html=True)
conclusion = st.text_area("📝 CONCLUSIÓN:")

def unir_opciones(lista):
    return ", ".join(lista) if lista else ""

ctx = {
    'paciente': nombres, 'edad': edad, 'derivado': derivado, 'fecha': fecha.strftime("%d/%m/%Y"), 'motivo': motivo,
    'condilo_der': unir_opciones(condilo_der), 'espacio_der': unir_opciones(espacio_der), 'derrame_der': unir_opciones(derrame_der), 
    'med_as_der': v1, 'med_lat_der': v2, 'med_pi_der': v3, 'pullinger_der': res_d if res_d != "Pendiente" else "", 
    'relacion_der': unir_opciones(rel_d), 'disco_der': unir_opciones(disc_d), 'hora_der': unir_opciones(h_d), 
    'cerrada_der': unir_opciones(cerr_d), 'abierta_der': unir_opciones(ab_d), 'repo_der': unir_opciones(rep_d),
    
    'condilo_izq': unir_opciones(condilo_izq), 'espacio_izq': unir_opciones(espacio_izq), 'derrame_izq': unir_opciones(derrame_izq), 
    'med_as_izq': v4, 'med_lat_izq': v5, 'med_pi_izq': v6, 'pullinger_izq': res_i if res_i != "Pendiente" else "", 
    'relacion_izq': unir_opciones(rel_i), 'disco_izq': unir_opciones(disc_i), 'hora_izq': unir_opciones(h_i), 
    'cerrada_izq': unir_opciones(cerr_i), 'abierta_izq': unir_opciones(ab_i), 'repo_izq': unir_opciones(rep_i),
    'conclusion': conclusion
}

word_generado = generar_plantilla_fiel(ctx)
st.download_button(
    label="🚀 DESCARGAR INFORME EN WORD", 
    data=word_generado, 
    file_name=f"Informe_ATM_{nombres if nombres else 'Paciente'}.docx", 
    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"import streamlit as st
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
                status.innerText = "✓ Medidas capturadas correctamente.";
                status.style.color = "#16A34A";
                
                enviarAStreamlit(resultadoCadena);
            }} else {{
                status.innerText = "❌ Reintenta: Di 3 números claros.";
                status.style.color = "#DC2626";
            }}
        }};

        recognition_{lado_id}.onerror = function(e) {{
            if (e.error !== 'aborted') {{
                status.innerText = "❌ Error de micro o silencio.";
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

# --- FUNCIÓN INTELIGENTE: EXTRAE Y ASIGNA POR ORDEN LOS DATOS ---
def procesar_medidas_sistema(texto_dictado, manual_as, manual_lat, manual_pi):
    if texto_dictado and isinstance(texto_dictado, str) and texto_dictado.strip():
        numeros = re.findall(r"[0-9]+(?:\.[0-9]+)?", texto_dictado)
        if len(numeros) >= 3:
            return numeros[0], numeros[1], numeros[2]
    return manual_as, manual_lat, manual_pi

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

# --- FUNCIONES PARA GENERAR LA CONCLUSIÓN REDACTADA SIN NÚMEROS ---
def _unir_minusculas(lista):
    if not lista:
        return "no especificado"
    if len(lista) == 1:
        return lista[0].lower()
    return ", ".join(x.lower() for x in lista[:-1]) + " y " + lista[-1].lower()

def _describir_derrame(espacio_lista):
    if not espacio_lista:
        return "no se especifica derrame articular"
    tiene_derrame = any("derrame" in item.lower() for item in espacio_lista)
    detalle = _unir_minusculas(espacio_lista)
    if tiene_derrame:
        return f"sí presenta derrame articular ({detalle})"
    return f"no presenta derrame articular ({detalle})"

def _redactar_reposicion(repo_forma, repo_tipo):
    if repo_forma == "Espontánea":
        base = "reposiciona espontáneamente al cerrar la boca"
    elif "paciente" in repo_forma.lower():
        base = "requiere maniobras mandibulares por parte del paciente para su recaptación"
    elif "médico" in repo_forma.lower():
        base = "requiere maniobras mandibulares por parte del médico para su recaptación"
    else:
        base = repo_forma.lower() if repo_forma else ""

    if repo_tipo:
        tipo_min = repo_tipo[0].lower() + repo_tipo[1:]
        if base:
            base += f", con una reposición {tipo_min}"
        else:
            base = f"reposición {tipo_min}"
    return base

def _redactar_atm_redactada(
    titulo_atm, morfologia, cartilago, espacio, relacion,
    hora_cerrada, cerrada_txt, abierta_txt, repo_forma, repo_tipo
):
    formas_str = _unir_minusculas(morfologia)
    condilo_txt = f"Cóndilo con morfología {formas_str}"
    if cartilago and cartilago != "Regular":
        condilo_txt += f" y cartílago {cartilago.lower()}"

    posicion_txt = f"su posición en relación a la cavidad articular es {relacion.lower()}"
    derrame_txt = _describir_derrame(espacio)

    cerrada_min = cerrada_txt[0].lower() + cerrada_txt[1:]
    hora_str = f" en hora {hora_cerrada}" if hora_cerrada else ""
    abierta_min = abierta_txt[0].lower() + abierta_txt[1:]
    disco_txt = (
        f"con boca cerrada{hora_str} el disco {cerrada_min}, y cuando abre la boca al máximo, "
        f"{abierta_min}"
    )

    repo_txt = _redactar_reposicion(repo_forma, repo_tipo)

    return (
        f"{titulo_atm}: {condilo_txt}, {posicion_txt}, {derrame_txt}; "
        f"{disco_txt}, y {repo_txt}."
    )

def construir_conclusion_redactada(
    morfologia_der, cartilago_der, espacio_der, relacion_der,
    hora_cerrada_der, cerrada_txt_der, open_txt_der, repo_forma_der, repo_tipo_der,
    morfologia_izq, cartilago_izq, espacio_izq, relacion_izq,
    hora_cerrada_izq, cerrada_txt_izq, open_txt_izq, repo_forma_izq, repo_tipo_izq,
):
    atm_d = _redactar_atm_redactada(
        "ATM derecha", morfologia_der, cartilago_der, espacio_der, relacion_der,
        hora_cerrada_der, cerrada_txt_der, open_txt_der, repo_forma_der, repo_tipo_der
    )
    atm_i = _redactar_atm_redactada(
        "ATM izquierda", morfologia_izq, cartilago_izq, espacio_izq, relacion_izq,
        hora_cerrada_izq, cerrada_txt_izq, open_txt_izq, repo_forma_izq, repo_tipo_izq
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
    
    m1, m2, m3 = st.columns(3)
    with m1: manual_as_der = st.text_input("Anterosuperior (D)", key="man_as_der")
    with m2: manual_lat_der = st.text_input("Lateral (D)", key="man_lat_der")
    with m3: manual_pi_der = st.text_input("Posteroinferior (D)", key="man_pi_der")
    
    med_as_der, med_lat_der, med_pi_der = procesar_medidas_sistema(dictado_der, manual_as_der, manual_lat_der, manual_pi_der)
    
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
    
    m4, m5, m6 = st.columns(3)
    with m4: manual_as_izq = st.text_input("Anterosuperior (I)", key="man_as_izq")
    with m5: manual_lat_izq = st.text_input("Lateral (I)", key="man_lat_izq")
    with m6: manual_pi_izq = st.text_input("Posteroinferior (I)", key="man_pi_izq")
    
    med_as_izq, med_lat_izq, med_pi_izq = procesar_medidas_sistema(dictado_izq, manual_as_izq, manual_lat_izq, manual_pi_izq)
    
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
    hora_cerrada_der, cerrada_txt_der, open_txt_der, repo_forma_der, repo_tipo_der,
    morfologia_izq, cartilago_izq, espacio_izq, relacion_izq,
    hora_cerrada_izq, cerrada_txt_izq, open_txt_izq, repo_forma_izq, repo_tipo_izq,
)

if "conclusion_box" not in st.session_state:
    st.session_state.conclusion_box = conclusion_sugerida
    st.session_state.ultima_sugerida = conclusion_sugerida
    st.session_state.editada_a_mano = False

if not st.session_state.editada_a_mano and conclusion_sugerida != st.session_state.ultima_sugerida:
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
    
    contexto = {
        'nombres': nombres, 'apellidos': apellidos, 'edad': edad, 'derivado': derivado,
        'fecha': fecha.strftime("%d/%m/%Y"), 'motivo': motivo, 'antecedentes': antecedentes, 'tratamiento_act': tratamiento_act,
        'morfologia_der': morfologia_der_txt, 'cartilago_der': cartilago_der, 'espacio_der': espacio_der_txt, 
        'med_as_der': med_as_der, 'med_lat_der': med_lat_der, 'med_pi_der': med_pi_der,
        'ecoestructura_der': ecoestructura_der, 'situacion_der': situacion_der, 'relacion_der': relacion_der,
        'calculo_relacion_der': res_der,
        'hora_cerrada_der': hora_cerrada_der, 'cerrada_txt_der': cerrada_txt_der, 'abierta_txt_der': open_txt_der,
        'repo_forma_der': repo_forma_der, 'repo_tipo_der': repo_tipo_der,
        
        'morfologia_izq': morfologia_izq_txt, 'cartilago_izq': cartilago_izq, 'espacio_izq': espacio_izq_txt, 
        'med_as_izq': med_as_izq, 'med_lat_izq': med_lat_izq, 'med_pi_izq': med_pi_izq,
        'ecoestructura_izq': ecoestructura_izq, 'situacion_izq': situacion_izq, 'relacion_izq': relacion_izq,
        'calculo_relacion_izq': res_izq,
        'hora_cerrada_izq': hora_cerrada_izq, 'cerrada_txt_izq': cerrada_txt_izq, 'abierta_txt_izq': open_txt_izq,
        'repo_forma_izq': repo_forma_izq, 'repo_tipo_izq': repo_tipo_izq,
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
)
