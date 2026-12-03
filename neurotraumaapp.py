import streamlit as st
import pandas as pd
from datetime import datetime, date, timedelta
import io
import os
from docx import Document
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

try:
    import gspread
    from google.oauth2.service_account import Credentials
    GSHEETS_LIB_OK = True
except Exception:
    GSHEETS_LIB_OK = False

# --- CONFIGURACIÓN ---
st.set_page_config(page_title="Neurotrauma App", layout="wide", page_icon="🧠")

DB_FILE = "neuro_db.csv"
EVOL_FILE = "evoluciones_db.csv"

HOSPITALES_LISTA = [
    "Hospital Central Universitario Dr. Antonio María Pineda",
    "Hospital Pediátrico Dr. Agustín Zubillaga"
]

# --- DIRECTORIO DE USUARIOS Y ROLES ---
USUARIOS = {
    "mcorona":    {"nombre": "Dra. María Corona",     "rol": "CEO",       "cat": "R3 / Creadora",    "pass": "NeuroCEO2026*"},
    "warrieche":  {"nombre": "Dr. William Arrieche",  "rol": "Jefatura",  "cat": "Jefe de Servicio", "pass": "HCUAMP2026"},
    "vgonzalez":  {"nombre": "Dr. Víctor González",   "rol": "Adjunto",   "cat": "Adjunto",          "pass": "HCUAMP2026"},
    "ehernandez": {"nombre": "Dra. Eliana Hernández", "rol": "Adjunto",   "cat": "Adjunto",          "pass": "HCUAMP2026"},
    "lboschetti": {"nombre": "Dr. Levino Boschetti",  "rol": "Adjunto",   "cat": "Adjunto",          "pass": "HCUAMP2026"},
    "guerrero":   {"nombre": "Dr. Guerrero",          "rol": "Adjunto",   "cat": "Adjunto",          "pass": "HCUAMP2026"},
    "fmansaray":  {"nombre": "Dr. Foday Mansaray",    "rol": "Adjunto",   "cat": "Adjunto (R5)",     "pass": "HCUAMP2026"},
    "mortega":    {"nombre": "Dr. Michael Ortega",    "rol": "Adjunto",   "cat": "Adjunto (R5)",     "pass": "HCUAMP2026"},
    "alopez":     {"nombre": "Dr. Alejandro López",   "rol": "Adjunto",   "cat": "Adjunto (R5)",     "pass": "HCUAMP2026"},
    "dalvarado":  {"nombre": "Dr. Daniel Alvarado",   "rol": "Adjunto",   "cat": "Adjunto (R5)",     "pass": "HCUAMP2026"},
    "kmejias":    {"nombre": "Dr. Kenny Mejías",      "rol": "Adjunto",   "cat": "Adjunto (R5)",     "pass": "HCUAMP2026"},
    "yperez":     {"nombre": "Dr. Yeixon Pérez",      "rol": "Residente", "cat": "R4",               "pass": "NeuroR4"},
    "jalvarez":   {"nombre": "Dr. Jhorbis Álvarez",   "rol": "Residente", "cat": "R3",               "pass": "NeuroR3"},
    "rtelleria":  {"nombre": "Dra. Rudy Tellería",    "rol": "Residente", "cat": "R2",               "pass": "NeuroR2"},
    "ocartaya":   {"nombre": "Dr. Osman Cartaya",     "rol": "Residente", "cat": "R2",               "pass": "NeuroR2"},
    "mdun":       {"nombre": "Dra. Marialys Dun",     "rol": "Residente", "cat": "R1",               "pass": "NeuroR1"},
    "jolivar":    {"nombre": "Dr. Jonathan Olivar",   "rol": "Residente", "cat": "R1",               "pass": "NeuroR1"},
    "avalera":    {"nombre": "Dr. Alejandro Valera",  "rol": "Residente", "cat": "R1",               "pass": "NeuroR1"},
}

OPCIONES_GOSE = [
    "1. Fallecido",
    "2. Estado Vegetativo",
    "3. Discapacidad Severa Inferior",
    "4. Discapacidad Severa Superior",
    "5. Discapacidad Moderada Inferior",
    "6. Discapacidad Moderada Superior",
    "7. Buena Recuperación Inferior",
    "8. Buena Recuperación Superior"
]

CRITERIOS_GOSE = [
    "Hemicraniectomía Descompresiva",
    "TCE Severo (GCS ≤ 8)",
    "Hematoma Evacuado Quirúrgicamente",
    "Trauma Raquimedular con Déficit",
    "Otro criterio de seguimiento"
]

COLS_EVOLUCION = [
    "ID_Paciente", "Cedula", "Nombre", "Fecha_Hora",
    "Ubicacion", "Adjunto", "Residentes", "DH",
    "Diagnosticos_Ev", "Tratamiento", "Procedimientos",
    "Subjetivo", "PA", "FC", "FR", "SatO2",
    "Objetivo", "Comentario", "Medico"
]

# ==========================================
# --- CONEXIÓN GOOGLE SHEETS + FALLBACK ---
# ==========================================
def gsheets_disponible():
    try:
        return (
            GSHEETS_LIB_OK
            and "gcp_service_account" in st.secrets
            and "gsheets_url" in st.secrets
        )
    except Exception:
        return False

@st.cache_resource
def obtener_hoja_calculo():
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive"
    ]
    creds = Credentials.from_service_account_info(
        dict(st.secrets["gcp_service_account"]), scopes=scopes
    )
    client = gspread.authorize(creds)
    return client.open_by_url(st.secrets["gsheets_url"])

def _asegurar_columnas_db(df):
    if df.empty:
        return df
    if "ID_Paciente" not in df.columns:
        df.insert(0, "ID_Paciente", [f"NT-{i+1:04d}" for i in range(len(df))])
    else:
        mask_na = df["ID_Paciente"].isna() | (df["ID_Paciente"].astype(str).str.strip() == "")
        if mask_na.any():
            for idx in df[mask_na].index:
                df.at[idx, "ID_Paciente"] = f"NT-{idx+1:04d}"
    cols_extra = [
        "Candidato_GOSE", "Criterio_GOSE", "Fecha_Habilitacion_GOSE",
        "Informe_TC", "Estudios_Columna", "Informe_Columna",
        "Diagnosticos", "Plan_Tratamiento",
        "Ultima_Edicion_Por", "Ultima_Edicion_Fecha"
    ]
    for col in cols_extra:
        if col not in df.columns:
            df[col] = ""
    return df

@st.cache_data(ttl=15)
def cargar_db():
    if gsheets_disponible():
        try:
            sh = obtener_hoja_calculo()
            ws = sh.worksheet("Pacientes")
            data = ws.get_all_records()
            if not data:
                return pd.DataFrame()
            df = pd.DataFrame(data)
            return _asegurar_columnas_db(df)
        except Exception:
            pass
    if not os.path.exists(DB_FILE):
        return pd.DataFrame()
    df = pd.read_csv(DB_FILE, dtype={"Cedula": str, "ID_Paciente": str})
    return _asegurar_columnas_db(df)

def guardar_db(df):
    df_clean = df.fillna("").astype(str)
    if gsheets_disponible():
        try:
            sh = obtener_hoja_calculo()
            ws = sh.worksheet("Pacientes")
            ws.clear()
            ws.update([df_clean.columns.tolist()] + df_clean.values.tolist())
            cargar_db.clear()
            return True
        except Exception as e:
            st.warning(f"⚠️ No se pudo sincronizar con Google Sheets ({e}). Guardado localmente.")
    df.to_csv(DB_FILE, index=False)
    cargar_db.clear()
    return False

def generar_nuevo_id(df):
    return f"NT-{datetime.now().strftime('%y%m%d%H%M%S')}" if df.empty else f"NT-{len(df)+1:04d}-{datetime.now().strftime('%H%M')}"

@st.cache_data(ttl=15)
def cargar_evoluciones():
    if gsheets_disponible():
        try:
            sh = obtener_hoja_calculo()
            ws = sh.worksheet("Evoluciones")
            data = ws.get_all_records()
            if not data:
                return pd.DataFrame(columns=COLS_EVOLUCION)
            df_ev = pd.DataFrame(data)
            for c in COLS_EVOLUCION:
                if c not in df_ev.columns:
                    df_ev[c] = ""
            return df_ev
        except Exception:
            pass
    if not os.path.exists(EVOL_FILE):
        return pd.DataFrame(columns=COLS_EVOLUCION)
    df_ev = pd.read_csv(EVOL_FILE, dtype={"Cedula": str, "ID_Paciente": str})
    for c in COLS_EVOLUCION:
        if c not in df_ev.columns:
            df_ev[c] = ""
    return df_ev

def guardar_evolucion(registro_dict):
    df_ev = cargar_evoluciones()
    df_ev = pd.concat([df_ev, pd.DataFrame([registro_dict])], ignore_index=True)
    df_clean = df_ev.fillna("").astype(str)
    if gsheets_disponible():
        try:
            sh = obtener_hoja_calculo()
            ws = sh.worksheet("Evoluciones")
            ws.clear()
            ws.update([df_clean.columns.tolist()] + df_clean.values.tolist())
            cargar_evoluciones.clear()
            return True
        except Exception as e:
            st.warning(f"⚠️ No se pudo sincronizar evolución con Google Sheets ({e}). Guardada localmente.")
    df_ev.to_csv(EVOL_FILE, index=False)
    cargar_evoluciones.clear()
    return False

def evaluar_estado_gose(fecha_ing, es_candidato, condicion_egreso):
    if condicion_egreso == "FALLECIDO":
        return True, "1. Fallecido", None, 0
    if not es_candidato:
        return False, "No aplica", None, 0
    if isinstance(fecha_ing, str):
        try:
            fecha_ing = datetime.strptime(fecha_ing[:10], "%Y-%m-%d").date()
        except Exception:
            fecha_ing = date.today()
    elif isinstance(fecha_ing, datetime):
        fecha_ing = fecha_ing.date()
    fecha_hab = fecha_ing + timedelta(days=180)
    dias_pasados = (date.today() - fecha_ing).days
    dias_faltantes = max(0, 180 - dias_pasados)
    return (dias_pasados >= 180), None, fecha_hab, dias_faltantes

def safe_float(val, default=0.0):
    try:
        return float(val) if pd.notna(val) and str(val).strip() != "" else default
    except Exception:
        return default

def safe_int(val, default=0):
    try:
        return int(float(val)) if pd.notna(val) and str(val).strip() != "" else default
    except Exception:
        return default

def safe_str(val, default=""):
    return str(val) if pd.notna(val) and str(val).strip() not in ["nan", "None"] else default

# ==========================================
# --- FUNCIONES CIENTÍFICAS EXACTAS ---
# ==========================================
def calcular_pam(tas, tad):
    if tas == 0 or tad == 0:
        return 0
    return int((2 * tad + tas) / 3)

def calcular_ppc(pam, pic):
    return int(pam - pic)

def calcular_indice_choque(fc, tas):
    if tas == 0:
        return 0
    return fc / tas

def calcular_volumen_hematoma(a, b, c):
    return (a * b * c) / 2

def calcular_rotterdam_exacto(cisternas, desviacion_mm, tiene_epidural, hsa_estado, hiv_estado):
    score = 1
    if "Comprimidas" in cisternas:
        score += 1
    elif cisternas == "Ausentes":
        score += 2
    if desviacion_mm > 5.0:
        score += 1
    if not tiene_epidural:
        score += 1
    if hsa_estado != "Ausente" or hiv_estado == "Presente":
        score += 1
    return min(score, 6)

def calcular_marshall_exacto(tc_normal, cisternas, desviacion_mm, vol_max, evacuada):
    if tc_normal:
        return 1, "Grado I (Sin Patología Visible)"
    if evacuada == "SI":
        return 5, "Grado V (Masa Evacuada)"
    if vol_max > 25.0:
        return 6, "Grado VI (Masa No Evacuada >25 cc)"
    if desviacion_mm > 5.0:
        return 4, "Grado IV (Lesión Difusa, Shift >5 mm)"
    if "Comprimidas" in cisternas or cisternas == "Ausentes":
        return 3, f"Grado III (Edema / Cisternas {cisternas})"
    return 2, "Grado II (Lesión Difusa, Cisternas Presentes)"

def calcular_greene_exacto(hsa_estado, efecto_masa, desviacion_mm):
    if hsa_estado == "Ausente":
        return "0", "No aplica"
    es_mayor_5 = "> 5 mm" in hsa_estado
    desv_mayor_5 = desviacion_mm > 5.0

    if not efecto_masa:
        if not es_mayor_5:
            return "1", "GRADO 1: HSA igual o menor a 5 mm"
        else:
            return "2", "GRADO 2: HSA > 5 mm"
    else:
        if not es_mayor_5:
            if not desv_mayor_5:
                return "3A", "GRADO 3A: HSA ≤ 5 mm, desviación < 5 mm y efecto de masa"
            else:
                return "3B", "GRADO 3B: HSA ≤ 5 mm, desviación > 5 mm y efecto de masa"
        else:
            if not desv_mayor_5:
                return "4A", "GRADO 4A: HSA > 5 mm, desviación < 5 mm y efecto de masa"
            else:
                return "4B", "GRADO 4B: HSA > 5 mm, desviación > 5 mm y efecto de masa"

def evaluar_conducta_clinica(marshall_score, vol_epi, gros_sub, vol_ip, vol_cont, shift_mm, tlics_score):
    criterios_qx = []
    if vol_epi > 30:
        criterios_qx.append(f"Hematoma Epidural > 30 cc ({vol_epi:.1f} cc)")
    if gros_sub > 10:
        criterios_qx.append(f"Hematoma Subdural > 10 mm ({gros_sub:.1f} mm)")
    if vol_ip > 25:
        criterios_qx.append(f"Hematoma Intraparenquimatoso > 25 cc ({vol_ip:.1f} cc)")
    if vol_cont > 25:
        criterios_qx.append(f"Contusión con efecto de masa > 25 cc ({vol_cont:.1f} cc)")
    if shift_mm > 5:
        criterios_qx.append(f"Desviación de Línea Media > 5 mm ({shift_mm:.1f} mm)")
    if tlics_score >= 5:
        criterios_qx.append(f"Trauma Raquimedular Inestable (TLICS {tlics_score})")

    if criterios_qx or marshall_score in [4, 6]:
        return "QUIRURGICO", "🔴 POTENCIAL QUIRÚRGICO / CRITERIO QX (BTF)", criterios_qx
    elif marshall_score == 3:
        return "ANTIEDEMA", "🟠 ALTO RIESGO DE HIC (Marshall III) — Manejo Médico Antiedema / Neuroprotección (No Qx de entrada salvo HIC refractaria)", []
    elif marshall_score == 5:
        return "POSTQX", "🔵 POST-EVACUACIÓN (Marshall V) — Vigilancia UCI / Neuroprotección", []
    else:
        return "MEDICO", "🟢 BAJO RIESGO DE HIC (Marshall I–II) — Manejo Médico / Observación Neurológica", []

def clasificar_tce(gcs):
    if gcs >= 13:
        return "Leve"
    elif gcs >= 9:
        return "Moderado"
    else:
        return "Severo"

def calcular_tlics(morfologia, ligamento, neuro):
    score = 0
    if "Compresión" in morfologia:
        score += 1
    elif "Estallido" in morfologia:
        score += 2
    elif "Traslación" in morfologia:
        score += 3
    elif "Distracción" in morfologia:
        score += 4
    if "Indeterminado" in ligamento:
        score += 2
    elif "Roto" in ligamento:
        score += 3
    if "Raíz" in neuro:
        score += 2
    elif "Completa" in neuro:
        score += 2
    elif "Incompleta" in neuro:
        score += 3
    elif "Cauda" in neuro:
        score += 3
    return score

def encontrar_logo(nombre_base):
    for ext in [".png", ".jpg", ".jpeg"]:
        if os.path.exists(nombre_base + ext):
            return nombre_base + ext
    return None

def obtener_datos_hospital(hospital_nombre, logo_h, logo_p):
    if "Pediátrico" in str(hospital_nombre) or "Zubillaga" in str(hospital_nombre):
        return (
            logo_p if logo_p else logo_h,
            "HOSPITAL PEDIÁTRICO\nDR. “AGUSTÍN ZUBILLAGA”\n",
            "HOSPITAL PEDIATRICO DR. AGUSTIN ZUBILLAGA\n"
        )
    return (
        logo_h,
        "HOSPITAL CENTRAL UNIVERSITARIO\nDR. “ANTONIO MARÍA PINEDA”\n",
        "HOSPITAL CENTRAL UNIVERSITARIO ANTONIO MARIA PINEDA\n"
    )

def agregar_encabezado_word(doc, logo_hosp, logo_s, titulo_doc, linea_hospital="HOSPITAL CENTRAL UNIVERSITARIO\nDR. “ANTONIO MARÍA PINEDA”\n"):
    section = doc.sections[0]
    section.top_margin = Inches(0.5); section.bottom_margin = Inches(0.5)
    section.left_margin = Inches(0.6); section.right_margin = Inches(0.6)

    t = doc.add_table(1, 3); t.autofit = False
    t.columns[0].width = Inches(1); t.columns[1].width = Inches(5); t.columns[2].width = Inches(1)
    def p_img(c, i):
        if i:
            try:
                if hasattr(i, "seek"):
                    i.seek(0)
                c.paragraphs[0].add_run().add_picture(i, width=Inches(0.9))
            except Exception:
                pass
    p_img(t.cell(0, 0), logo_hosp); p_img(t.cell(0, 2), logo_s)

    p = t.cell(0, 1).paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run(linea_hospital).bold = True
    p.add_run("SERVICIO DE NEUROCIRUGÍA").bold = True

    doc.add_paragraph()
    p_tit = doc.add_paragraph(titulo_doc)
    p_tit.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_tit.runs[0].bold = True

def generar_anexo_word(logo_h, logo_p, logo_s, pac_row, medico_editor, secciones_actualizadas, imagenes_anexo=None):
    try:
        doc = Document()
        hosp_pac = safe_str(pac_row.get("Hospital"), HOSPITALES_LISTA[0])
        logo_sel, linea_hosp, _ = obtener_datos_hospital(hosp_pac, logo_h, logo_p)
        agregar_encabezado_word(doc, logo_sel, logo_s, "ANEXO DE HISTORIA CLÍNICA — ESTUDIOS Y ACTUALIZACIÓN", linea_hosp)

        doc.add_paragraph(
            f"PACIENTE: {safe_str(pac_row.get('Nombre'))} | C.I: {safe_str(pac_row.get('Cedula'))} | "
            f"EDAD: {safe_str(pac_row.get('Edad'))} | ID: {safe_str(pac_row.get('ID_Paciente'))}"
        )
        doc.add_paragraph(
            f"HOSPITAL: {hosp_pac} | FECHA INGRESO: {safe_str(pac_row.get('Fecha'))} | "
            f"ACTUALIZADO POR: {medico_editor} | FECHA ANEXO: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
        )
        doc.add_paragraph("")

        for titulo_sec, contenido in secciones_actualizadas:
            if contenido and str(contenido).strip():
                p = doc.add_paragraph(titulo_sec)
                p.runs[0].bold = True
                doc.add_paragraph(str(contenido))

        if imagenes_anexo:
            doc.add_page_break()
            doc.add_paragraph("ANEXO FOTOGRÁFICO DE ESTUDIOS").alignment = WD_ALIGN_PARAGRAPH.CENTER
            for img in imagenes_anexo:
                try:
                    img.seek(0)
                    doc.add_picture(img, width=Inches(3.5))
                    doc.add_paragraph("")
                except Exception:
                    pass

        bio = io.BytesIO()
        doc.save(bio)
        return bio
    except Exception:
        return None

def generar_evolucion_word(logo_h, logo_p, logo_s, pac_row, df_ev_pac, titulo_extra="EVOLUCION MEDICA"):
    try:
        doc = Document()
        hosp_pac = safe_str(pac_row.get("Hospital"), HOSPITALES_LISTA[0])
        logo_sel, _, linea_ev_hosp = obtener_datos_hospital(hosp_pac, logo_h, logo_p)

        for idx_i, (_, ev) in enumerate(df_ev_pac.iterrows()):
            if idx_i > 0:
                doc.add_page_break()

            section = doc.sections[0]
            section.top_margin = Inches(0.5); section.bottom_margin = Inches(0.5)
            section.left_margin = Inches(0.6); section.right_margin = Inches(0.6)

            t = doc.add_table(1, 3); t.autofit = False
            t.columns[0].width = Inches(1.1); t.columns[1].width = Inches(4.8); t.columns[2].width = Inches(1.1)
            def p_img(c, i):
                if i:
                    try:
                        if hasattr(i, "seek"):
                            i.seek(0)
                        c.paragraphs[0].add_run().add_picture(i, width=Inches(0.9))
                    except Exception:
                        pass
            p_img(t.cell(0, 0), logo_s); p_img(t.cell(0, 2), logo_sel)

            p = t.cell(0, 1).paragraphs[0]; p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run(linea_ev_hosp).bold = True
            p.add_run("BARQUISIMETO – ESTADO LARA\n").bold = True
            p.add_run("SERVICIO DE NEUROCIRUGIA").bold = True

            doc.add_paragraph()
            p_tit = doc.add_paragraph(titulo_extra.upper())
            p_tit.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_tit.runs[0].bold = True

            p1 = doc.add_paragraph()
            p1.add_run("FECHA: ").bold = True
            p1.add_run(f"{safe_str(ev.get('Fecha_Hora')).upper()}")

            p2 = doc.add_paragraph()
            p2.add_run("NOMBRE Y APELLIDO: ").bold = True
            p2.add_run(f"{safe_str(pac_row.get('Nombre')).upper()}   ")
            p2.add_run("EDAD: ").bold = True
            p2.add_run(f"{safe_str(pac_row.get('Edad'))} AÑOS   ")
            p2.add_run("C.I: ").bold = True
            p2.add_run(f"{safe_str(pac_row.get('Cedula'))}   ")
            p2.add_run("FI: ").bold = True
            p2.add_run(f"{safe_str(pac_row.get('Fecha'))}")

            p3 = doc.add_paragraph()
            p3.add_run("UBICACIÓN: ").bold = True
            p3.add_run(f"{safe_str(ev.get('Ubicacion')).upper()}")

            p4 = doc.add_paragraph()
            p4.add_run("ADJUNTO: ").bold = True
            p4.add_run(f"{safe_str(ev.get('Adjunto')).upper()}          ")
            p4.add_run("RESIDENTES: ").bold = True
            p4.add_run(f"{safe_str(ev.get('Residentes')).upper()}")

            p5 = doc.add_paragraph()
            p5.add_run("DH: ").bold = True
            p5.add_run(f"{safe_str(ev.get('DH')).upper()}")

            p_dx = doc.add_paragraph()
            p_dx.add_run("DIAGNOSTICOS:\n").bold = True
            p_dx.add_run(safe_str(ev.get("Diagnosticos_Ev")).upper())

            p_tto = doc.add_paragraph()
            p_tto.add_run("TRATAMIENTO: ").bold = True
            p_tto.add_run(safe_str(ev.get("Tratamiento")).upper())

            p_proc = doc.add_paragraph()
            p_proc.add_run("PROCEDIMIENTOS: ").bold = True
            p_proc.add_run(safe_str(ev.get("Procedimientos")).upper())

            p_sub = doc.add_paragraph()
            p_sub.add_run("SUBJETIVO: ").bold = True
            p_sub.add_run(safe_str(ev.get("Subjetivo")).upper())

            p_obj = doc.add_paragraph()
            p_obj.add_run("OBJETIVO: ").bold = True
            p_obj.add_run(
                f"PA: {safe_str(ev.get('PA'))} MMHG   FC: {safe_str(ev.get('FC'))} LPM   "
                f"FR: {safe_str(ev.get('FR'))} RPM   SATO2: {safe_str(ev.get('SatO2'))}%\n"
            ).bold = True
            p_obj.add_run(safe_str(ev.get("Objetivo")).upper())

            p_com = doc.add_paragraph()
            p_com.add_run("COMENTARIO:\n").bold = True
            p_com.add_run(safe_str(ev.get("Comentario")).upper())

        bio = io.BytesIO()
        doc.save(bio)
        return bio
    except Exception:
        return None

def generar_excel_investigacion(df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Base_Madre", index=False)

        total = len(df)
        fallecidos = len(df[df["Condicion_Egreso"] == "FALLECIDO"]) if "Condicion_Egreso" in df.columns else 0
        qx_total = len(df[df["Quirurgico_Si_No"] == "SI"]) if "Quirurgico_Si_No" in df.columns else 0
        txa_total = len(df[df["Acido_Tranexamico"] == "SI"]) if "Acido_Tranexamico" in df.columns else 0
        leve = len(df[df["Severidad_TCE"] == "Leve"]) if "Severidad_TCE" in df.columns else 0
        mod = len(df[df["Severidad_TCE"] == "Moderado"]) if "Severidad_TCE" in df.columns else 0
        sev = len(df[df["Severidad_TCE"] == "Severo"]) if "Severidad_TCE" in df.columns else 0
        motos = len(df[df["Mecanismo"].astype(str).str.contains("Moto", na=False)]) if "Mecanismo" in df.columns else 0

        resumen = pd.DataFrame([
            {"Indicador": "Total Pacientes", "Cantidad": total, "Porcentaje (%)": 100.0 if total else 0.0},
            {"Indicador": "Fallecidos (Mortalidad)", "Cantidad": fallecidos, "Porcentaje (%)": round(fallecidos / total * 100, 1) if total else 0.0},
            {"Indicador": "Casos Quirúrgicos", "Cantidad": qx_total, "Porcentaje (%)": round(qx_total / total * 100, 1) if total else 0.0},
            {"Indicador": "Uso de Ácido Tranexámico", "Cantidad": txa_total, "Porcentaje (%)": round(txa_total / total * 100, 1) if total else 0.0},
            {"Indicador": "TCE Leve (GCS 13-15)", "Cantidad": leve, "Porcentaje (%)": round(leve / total * 100, 1) if total else 0.0},
            {"Indicador": "TCE Moderado (GCS 9-12)", "Cantidad": mod, "Porcentaje (%)": round(mod / total * 100, 1) if total else 0.0},
            {"Indicador": "TCE Severo (GCS ≤ 8)", "Cantidad": sev, "Porcentaje (%)": round(sev / total * 100, 1) if total else 0.0},
            {"Indicador": "Accidentes en Moto", "Cantidad": motos, "Porcentaje (%)": round(motos / total * 100, 1) if total else 0.0},
        ])
        resumen.to_excel(writer, sheet_name="Resumen_Epidemiologico", index=False)

        dicc = pd.DataFrame([
            {"Variable": "Hospital", "Tipo": "Categórica", "Descripcion": "HCUAMP (Adultos) vs Hospital Pediátrico Dr. Agustín Zubillaga"},
            {"Variable": "GCS_Ingreso", "Tipo": "Numérica (3-15)", "Descripcion": "Puntaje Glasgow al ingreso"},
            {"Variable": "Severidad_TCE", "Tipo": "Categórica", "Descripcion": "Leve (13-15), Moderado (9-12), Severo (≤8)"},
            {"Variable": "Tipo_TCE", "Tipo": "Categórica", "Descripcion": "Cerrado vs Abierto"},
            {"Variable": "Marshall", "Tipo": "Ordinal (1-6)", "Descripcion": "Clasificación tomográfica de Marshall"},
            {"Variable": "Rotterdam", "Tipo": "Numérica (1-6)", "Descripcion": "Score pronóstico de Rotterdam"},
            {"Variable": "Greene", "Tipo": "Ordinal (1-4B)", "Descripcion": "Escala de HSA postraumática de Greene (1995)"},
            {"Variable": "Conducta_Sugerida", "Tipo": "Categórica", "Descripcion": "QUIRURGICO / ANTIEDEMA / MEDICO / POSTQX"},
            {"Variable": "Acido_Tranexamico", "Tipo": "Dicotómica", "Descripcion": "Protocolo CRASH-3 (SI/NO)"},
            {"Variable": "Quirurgico_Si_No", "Tipo": "Dicotómica", "Descripcion": "Intervención neuroquirúrgica (SI/NO)"},
            {"Variable": "Candidato_GOSE", "Tipo": "Dicotómica", "Descripcion": "Seleccionado para seguimiento GOSE a 6 meses (SI/NO)"},
            {"Variable": "GOSE", "Tipo": "Ordinal (1-8)", "Descripcion": "Glasgow Outcome Scale Extended (6 meses)"},
        ])
        dicc.to_excel(writer, sheet_name="Diccionario_Variables", index=False)

        df_ev = cargar_evoluciones()
        if not df_ev.empty:
            df_ev.to_excel(writer, sheet_name="Evoluciones_Clinicas", index=False)
    return output.getvalue()

# --- DATOS GLOBALES ---
municipios_data = {
    "Lara": ["Iribarren", "Palavecino", "Torres", "Jiménez", "Morán", "Crespo", "Andrés Eloy Blanco", "Urdaneta", "Simón Planas"],
    "Yaracuy": ["San Felipe", "Independencia", "Bastidas", "Bolívar", "Bruzual", "Cocorote", "La Trinidad", "Manuel Monge", "Nirgua", "Páez", "Peña", "Sucre", "Urachiche", "Veroes"],
    "Portuguesa": ["Guanare", "Araure", "Esteller", "Guanarito", "Monseñor José Vicente de Unda", "Ospino", "Páez", "Papelón", "San Genaro de Boconoíto", "San Rafael de Onoto", "Santa Rosalía", "Sucre", "Turén"],
    "Falcón": ["Miranda", "Carirubana", "Silva", "Bolívar", "Buchivacoa", "Cacique Manaure", "Colina", "Dabajuro", "Democracia", "Falcón", "Federación", "Jacura", "Los Taques", "Mauroa", "Monseñor Iturriza", "Palmasola", "Petit", "Píritu", "San Francisco", "Sucre", "Tocópero", "Unión", "Urumaco", "Zamora"],
    "Barinas": ["Barinas", "Alberto Arvelo Torrealba", "Andrés Eloy Blanco", "Antonio José de Sucre", "Arismendi", "Bolívar", "Cruz Paredes", "Ezequiel Zamora", "Obispos", "Pedraza", "Rojas", "Sosa"],
    "Trujillo": ["Trujillo", "Valera", "Andrés Bello", "Boconó", "Bolívar", "Candelaria", "Carache", "Escuque", "José Felipe Márquez Cañizales", "Juan Vicente Campo Elías", "La Ceiba", "Miranda", "Monte Carmelo", "Motatán", "Pampán", "Pampanito", "Rafael Rangel", "San Rafael de Carvajal", "Sucre", "Urdaneta"],
    "Zulia": ["Maracaibo", "San Francisco", "Cabimas", "Lagunillas", "Colón", "Mara", "Miranda", "Jesús Enrique Lossada", "Semprún", "Machiques", "La Cañada", "Baralt", "Rosario de Perijá", "Valmore Rodríguez", "Santa Rita", "Guajira", "Sucre", "Almirante Padilla", "Catatumbo", "Simón Bolívar", "Pulgar"]
}
codigos_tlf = ["0412", "0414", "0424", "0416", "0426", "0251 (Lara)", "0252", "0253", "0254 (Yaracuy)", "0255 (Port)", "0256", "0257", "0261 (Zulia)", "0268 (Falcón)", "0273 (Barinas)", "Otro"]
ocupaciones_comunes = ["Mototaxista / Delivery", "Comerciante", "Obrero / Construcción", "Agricultor", "Estudiante", "Oficios del Hogar", "Chofer / Conductor", "Profesional / Técnico", "Desempleado", "Otro"]
motivos_comunes = ["Traumatismo Craneoencefálico (TCE)", "Pérdida del Estado de Conciencia (LOC)", "Hecho Vial en Moto", "Cefalea Postraumática", "Herida en Scalp", "Convulsión Postraumática", "Déficit Motor / Focalización", "Vómitos Postraumáticos", "Trauma Raquimedular"]
loc_craneo = ["Frontal", "Temporal", "Parietal", "Occipital", "Frontotemporal", "Temporoparietal", "Frontoparietotemporal", "Fosa Posterior"]
loc_parenquima = ["Frontal", "Temporal", "Parietal", "Occipital", "Frontotemporal", "Ganglios Basales / Tálamo", "Tronco Encefálico", "Cerebelo"]
loc_subdural = ["Hemisférico", "Frontotemporoparietal", "Frontal", "Temporal", "Parietal", "Interhemisférico", "Tentorial", "Fosa Posterior"]

# --- PANTALLA DE LOGIN ---
def pantalla_login():
    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        st.title("🧠 Neurotrauma App")
        st.markdown("**Sistema Integral Clínico y de Investigación en Neurotrauma**")
        st.caption("Hospital Central Dr. Antonio María Pineda | Hospital Pediátrico Dr. Agustín Zubillaga — Servicio de Neurocirugía")
        st.divider()
        with st.form("login_form"):
            user_in = st.text_input("Usuario").strip().lower()
            pass_in = st.text_input("Contraseña", type="password")
            if st.form_submit_button("🔐 Iniciar Sesión", use_container_width=True):
                if user_in in USUARIOS and USUARIOS[user_in]["pass"] == pass_in:
                    st.session_state["auth"] = True
                    st.session_state["user_info"] = USUARIOS[user_in]
                    st.rerun()
                else:
                    st.error("❌ Usuario o contraseña incorrectos.")
        st.markdown("---")
        st.caption("© Neurotrauma App | Creada por **Dra. María Corona** (CEO & Fundadora)")

def main():
    if not st.session_state.get("auth", False):
        pantalla_login()
        return

    user_info = st.session_state["user_info"]
    es_ceo = (user_info["rol"] == "CEO")

    st.title("🧠 Neurotrauma App")
    st.markdown("**Sistema Integral Clínico y de Investigación en Neurotrauma**")

    # ==============================================================================
    # 1. INICIALIZACIÓN GLOBAL DE VARIABLES
    # ==============================================================================
    lenguaje = "Conservado"; orientacion = "Orientado"
    cn_1 = "No eval"; cn_2_visual = "Conservada"; cn_2_campimetria = "Conservada"; cn_2_fondo = "No eval"
    cn_346_motilidad = "Conservada"; cn_346_pupilas = "Normo"; cn_5_sens = "Conservada"; cn_7 = "Simétrico"
    cn_8 = "Conservado"; cn_bajos = "Sin alt"; sens_sup = "Conservada"; sens_prof = "Conservada"
    nivel_sensitivo = "Sin nivel"; tono_muscular = "Normal"; cerebelo_txt = ["Sin alt"]
    signos_meningeos = []; reflejos_txt = "2+"; babinski = "Flexor (Normal)"

    rx_segmentos = []; rx_hallazgos = "Sin alteraciones óseas evidentes"
    sindrome_medular = "Ninguno"; tlics_score = 0; tlics_decision = "N/A"
    herniacion_syndrome = "Ausente"
    uploaded_images = []

    scalp_desc = "Sin heridas evidentes"; trauma_txt = "Sin estigmas"; piel_desc = "Indemne"
    tx_str = "S/P"; cv_str = "S/P"; abd_str = "S/P"; ext_str = "S/P"
    lab_hb = 0.0; lab_hto = 0.0; lab_wbc = 0; lab_plt = 0; lab_tp = 0.0; lab_tpt = 0.0; lab_inr = 0.0
    lab_glu = 0; lab_urea = 0; lab_crea = 0.0; lab_na = 140; lab_k = 4.0; lab_cl = 100; lab_ca = 8.5
    lab_vih = "Pendiente"; lab_vdrl = "Pendiente"
    tipo_va = "Espontánea"; detalles_va = ""; accesos_list = []
    exposicion_dural_osea = False

    tipo_qx = "N/A"; hallazgos_qx = ""; cirujano = ""; qx_tamano = "No aplica"; qx_dura = "No aplica"
    patologias_list = []; var_alc = "No"; var_tab = "No"; var_chimo = "No"; var_drogas = "No"
    total_gcs = 15; gcs_display = "15/15"; clasif_tce = "Leve"
    mm_d = 3; mm_i = 3; r_d = "+"; r_i = "+"; anisocoria = "NO"
    fd = "5/5"; fi = "5/5"; asia_score = "E"; nivel_lesion = "N/A"
    dvno = 0.0; dvno_metodo = "No realizado"; dvno_resumen = "No realizado"; ppc = 0; pic = 0

    # ==========================================
    # 2. BARRA LATERAL
    # ==========================================
    with st.sidebar:
        st.markdown(f"### 👤 {user_info['nombre']}")
        st.caption(f"Rol: **{user_info['rol']}** ({user_info['cat']})")
        if gsheets_disponible():
            st.success("🟢 En vivo (Google Sheets)")
        else:
            st.warning("🟡 Modo Local (falta configurar Google Sheets)")

        c_sb1, c_sb2 = st.columns(2)
        if c_sb1.button("🔄 Sincronizar", use_container_width=True):
            cargar_db.clear()
            cargar_evoluciones.clear()
            st.rerun()
        if c_sb2.button("🚪 Salir", use_container_width=True):
            st.session_state["auth"] = False
            st.rerun()

        st.divider()
        st.header("1. Configuración")
        logo_h = encontrar_logo("logo_hospital")
        logo_p = encontrar_logo("logo_pediatrico")
        logo_s = encontrar_logo("logo_servicio")

        logo_h_up = st.file_uploader("Escudo Hospital Central", type=["png", "jpg"], key="lh")
        if logo_h_up:
            logo_h = logo_h_up
        elif logo_h:
            st.success("✅ Logo H. Central")

        logo_p_up = st.file_uploader("Escudo Hospital Pediátrico", type=["png", "jpg"], key="lp")
        if logo_p_up:
            logo_p = logo_p_up
        elif logo_p:
            st.success("✅ Logo H. Pediátrico")

        logo_s_up = st.file_uploader("Escudo Servicio", type=["png", "jpg"], key="ls")
        if logo_s_up:
            logo_s = logo_s_up
        elif logo_s:
            st.success("✅ Logo Servicio")

        if es_ceo:
            st.divider()
            st.header("👑 BASE MADRE (CEO)")
            df_exp = cargar_db()
            if not df_exp.empty:
                try:
                    excel_bytes = generar_excel_investigacion(df_exp)
                    st.download_button(
                        "📥 Bajar Base Madre (Excel .xlsx)",
                        excel_bytes,
                        f"Base_Madre_Neurotrauma_{date.today()}.xlsx",
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True
                    )
                except Exception:
                    st.download_button(
                        "📥 Bajar Base Madre (CSV)",
                        df_exp.to_csv(index=False).encode("utf-8"),
                        "DB_Neuro_HCUAMP.csv",
                        "text/csv",
                        use_container_width=True
                    )
            else:
                st.info("Sin registros guardados aún.")

        st.divider()
        st.caption("Creada por **Dra. María Corona**")

    # ==========================================
    # 3. PESTAÑAS
    # ==========================================
    tabs = st.tabs([
        "👤 1. Ingreso",
        "📜 2. Historia",
        "🚨 3. Vitales/Físico",
        "🧠 4. Neuro/Imagen",
        "📈 5. Protocolo/Labs",
        "💊 6. Qx/Plan",
        "🏁 7. Egreso/GOSE",
        "🔄 8. Seguimiento",
        "📊 9. Dashboard"
    ])

    # --- TAB 1: INGRESO ---
    with tabs[0]:
        st.subheader("Filiación y Fecha de Ingreso")
        c_fecha, c_hora, c_med, c_hosp = st.columns([1, 1, 1.5, 2])
        fecha_ingreso = c_fecha.date_input("Fecha de Ingreso", datetime.now())
        hora_ingreso = c_hora.time_input("Hora de Ingreso", datetime.now().time())
        medico = c_med.text_input("Médico que examina:", value=user_info["nombre"])
        hospital = c_hosp.selectbox("Hospital:", HOSPITALES_LISTA)
        st.divider()
        c1, c2, c3, c4 = st.columns(4)
        nombre = c1.text_input("Nombre y Apellido")
        cedula = c2.text_input("Cédula")
        edad = c3.number_input("Edad", min_value=0, value=25)
        sexo = c4.selectbox("Sexo", ["Masculino", "Femenino"])

        co1, co2 = st.columns(2)
        ocupacion_sel = co1.selectbox("Ocupación / Oficio", ocupaciones_comunes)
        ocupacion = co2.text_input("Especifique Ocupación") if ocupacion_sel == "Otro" else ocupacion_sel

        st.markdown("**Procedencia y Traslado**")
        cp1, cp2 = st.columns(2)
        estado = cp1.selectbox("Estado", ["Lara", "Yaracuy", "Portuguesa", "Falcón", "Barinas", "Trujillo", "Zulia", "Otro"])
        if estado in municipios_data:
            municipio = cp2.selectbox(f"Municipio ({estado})", municipios_data[estado])
        else:
            municipio = cp2.text_input("Municipio")
        traslado = st.selectbox("Medio de Traslado", ["Ambulancia (Bomberos/PC/Cruz Roja)", "Vehículo Particular", "Patrulla Policial/Militar", "Moto Particular", "Otro"])
        prehospitalaria = st.checkbox("¿Recibió Atención Prehospitalaria? (Collarín, Vía, O2)")

        st.divider()
        st.subheader("📞 Contacto y Emergencia")
        ct1, ct2 = st.columns([1, 3])
        with ct1:
            prefijo_pac = st.selectbox("Código", codigos_tlf, key="pp")
        with ct2:
            numero_pac = st.text_input("Número Teléfono Paciente", placeholder="Ej: 5555555")
        telefono_full = f"{prefijo_pac}-{numero_pac}"

        st.markdown("**Familiar / Emergencia**")
        cf1, cf2, cf3 = st.columns([2, 1, 2])
        with cf1:
            nombre_fam = st.text_input("Nombre y Apellido Familiar")
        with cf2:
            parentesco = st.selectbox("Parentesco", ["Madre", "Padre", "Esposo/a", "Hijo/a", "Hermano/a", "Tío/a", "Nieto/a", "Amigo/a", "Otro"])
        with cf3:
            c_sub1, c_sub2 = st.columns([1, 2])
            prefijo_fam = c_sub1.selectbox("Cód", codigos_tlf, key="pf")
            numero_fam = c_sub2.text_input("Número Familiar", placeholder="Ej: 5555555")

        st.divider()
        st.markdown("⏱️ **Tiempo de Latencia**")
        delta_t = st.number_input("Horas de Evolución (Desde trauma hasta ingreso)", min_value=0.0, step=0.5)

    # --- TAB 2: HISTORIA ---
    with tabs[1]:
        st.subheader("Anamnesis")
        c_mot, c_mec = st.columns([2, 1])
        motivos_sel = c_mot.multiselect("Motivo de Consulta (Selección rápida)", motivos_comunes)
        mecanismo = c_mec.selectbox("Mecanismo", ["Moto-Casco", "Moto-Sin Casco", "Auto", "Arrollamiento", "Caída", "Arma Fuego", "Otro", "No Trauma"])
        motivo_libre = st.text_input("Otro Motivo de Consulta / Detalle")
        motivo = ", ".join(motivos_sel) + (f". {motivo_libre}" if motivo_libre else "")
        ea = st.text_area("Enfermedad Actual", height=100)

        st.markdown("---")
        st.subheader("Estado Mental al Trauma")
        c_intox, c_loc = st.columns(2)
        with c_intox:
            intoxicacion = st.selectbox("Estado Intoxicación Aguda", ["No aparente", "Aliento Etílico", "Ebriedad Evidente", "Drogas"])
        with c_loc:
            loc = st.radio("Pérdida de Consciencia (LOC)", ["NO", "SI (< 30 min)", "SI (> 30 min)", "Desconocido"], horizontal=True)
            amnesia = st.checkbox("Amnesia del Evento")

        st.markdown("---")
        st.subheader("Protocolo CRASH-3 (Ácido Tranexámico)")
        c_txa1, c_txa2 = st.columns(2)
        txa_admin = c_txa1.radio("¿Se administró Ácido Tranexámico (TXA)?", ["NO", "SI"], horizontal=True)
        txa_tiempo = c_txa2.selectbox("Tiempo desde el trauma", ["< 3 horas (Ideal)", "> 3 horas", "Desconocido"]) if txa_admin == "SI" else "No aplica"

        st.markdown("---")
        st.subheader("Antecedentes")
        col_ant1, col_ant2, col_ant3 = st.columns(3)
        with col_ant1:
            st.markdown("🔴 **Patológicos**")
            alergia_check = st.radio("Alergias", ["NO", "SI"], horizontal=True)
            alergia_txt = st.text_input("Medicamento:") if alergia_check == "SI" else ""
            if st.checkbox("HTA"):
                patologias_list.append(f"HTA ({st.text_input('Tto HTA:')})")
            if st.checkbox("Diabetes"):
                patologias_list.append(f"DM ({st.text_input('Tto DM:')})")
            if st.checkbox("Asma"):
                patologias_list.append(f"Asma ({st.text_input('Crisis:')})")
            st.markdown("⚠️ **Medicación de Riesgo**")
            anticoagulantes_list = st.multiselect("¿Anticoagulantes/Antiagregantes?", ["Niega", "Aspirina", "Clopidogrel", "Warfarina", "Rivaroxaban", "Enoxaparina", "Desconocido"])
            otras = st.text_input("Otras Enf.")
            if otras:
                patologias_list.append(otras)
            quirurgicos = st.text_input("Qx Previas")
        with col_ant2:
            st.markdown("👪 **Familiares**")
            m_st = st.radio("Madre", ["Viva", "Fallecida"], horizontal=True)
            m_enf = st.text_input("Enf. Madre", placeholder="Ej: Sana")
            p_st = st.radio("Padre", ["Vivo", "Fallecido"], horizontal=True)
            p_enf = st.text_input("Enf. Padre", placeholder="Ej: Sano")
            st.divider()
            h_yn = st.radio("¿Tiene Hermanos?", ["SI", "NO"], horizontal=True)
            h_txt = st.text_input("Detalle Hermanos (¿Sanos?)") if h_yn == "SI" else "No tiene"
            hi_yn = st.radio("¿Tiene Hijos?", ["SI", "NO"], horizontal=True)
            hi_txt = st.text_input("Detalle Hijos (¿Sanos?)") if hi_yn == "SI" else "No tiene"
        with col_ant3:
            st.markdown("☕ **Hábitos**")
            if st.checkbox("Alcohol (Social/Frecuente)"):
                var_alc = "Si"
            if st.checkbox("Tabaco"):
                var_tab = "Si"
            if st.checkbox("Chimó"):
                var_chimo = "Si"
            if st.checkbox("Drogas"):
                var_drogas = "Si"
            if st.checkbox("Café"):
                t_caf = st.number_input("¿Cuántas tazas al día?", min_value=1)
                hab_cafe_txt = f"Café ({t_caf} tazas/día)"
            else:
                hab_cafe_txt = ""

    # --- TAB 3: VITALES Y FÍSICO ---
    with tabs[2]:
        st.header("Evaluación Primaria (ATLS)")
        st.subheader("C - Circulación y Hemodinamia")
        c_v1, c_v2 = st.columns(2)
        with c_v1:
            tas = st.number_input("TAS", 50, 250, 120)
            tad = st.number_input("TAD", 30, 150, 80)
            fc = st.number_input("FC", 30, 200, 80)
            pam = calcular_pam(tas, tad)
            shock_index = calcular_indice_choque(fc, tas)
            st.metric("PAM", f"{pam} mmHg")
            st.metric("Índice de Choque (FC/TAS)", f"{shock_index:.2f}")
            if shock_index > 0.9:
                st.error("⚠️ ALERTA CHOQUE: Índice > 0.9 (Posible sangrado oculto)")
            if tas < 90:
                st.error("🚨 HIPOTENSIÓN DOCUMENTADA (Factor de mal pronóstico BTF)")
            if tas > 160 and fc < 60:
                st.error("⚠️ ALERTA: TRIADA DE CUSHING (HIC Inminente)")
        with c_v2:
            st.markdown("**B - Ventilación**")
            fr = st.number_input("Frecuencia Resp", 8, 60, 18)
            sat = st.number_input("SatO2 (%)", 50, 100, 98)
            if sat < 90:
                st.error("🚨 HIPOXIA DOCUMENTADA (Factor de mal pronóstico BTF)")
            temp = st.number_input("Temp (ºC)", 30.0, 42.0, 37.0)
            st.markdown("**Antropometría**")
            peso = st.number_input("Peso (Kg) Aprox", 1.0, 150.0, 70.0)
            talla = st.number_input("Talla (m)", 0.50, 2.20, 1.70)
            imc = peso / (talla * talla)
            st.caption(f"IMC: {imc:.1f}")

        st.divider()
        st.subheader("A - Vía Aérea")
        col_va1, col_va2, col_va3 = st.columns(3)
        tipo_va = col_va1.selectbox("Dispositivo Vía Aérea", ["Espontánea (Aire Ambiente)", "Mascarilla / Cánula", "Tubo Endotraqueal (TET)", "Traqueostomía"])
        if "Tubo" in tipo_va or "Traqueo" in tipo_va:
            num_tet = col_va2.selectbox("Número TET/TQT", ["6.0", "6.5", "7.0", "7.5", "8.0", "8.5", "9.0"])
            fijacion_tet = col_va2.number_input("Fijación (cm)", 18, 26, 22)
            modo_vent = col_va3.selectbox("Modo Ventilatorio", ["Asisto-Controlado", "SIMV", "CPAP/PS", "T-Piece"])
            fio2 = col_va3.number_input("FiO2 (%)", 21, 100, 40)
            detalles_va = f"Nº {num_tet} fijado a {fijacion_tet}cm. Modo: {modo_vent} FiO2 {fio2}%"
        else:
            detalles_va = f"FR: {fr} rpm | SatO2: {sat}%"

        st.divider()
        st.subheader("E - Exposición y Adjuntos")
        col_inv1, col_inv2 = st.columns(2)
        with col_inv1:
            if st.checkbox("Vía Periférica"):
                accesos_list.append("VVP permeable")
            if st.checkbox("Vía Central (CVC)"):
                sitio_cvc = st.selectbox("Sitio CVC", ["Subclavia Der", "Subclavia Izq", "Yugular Der", "Yugular Izq", "Femoral"])
                accesos_list.append(f"CVC ({sitio_cvc})")
            if st.checkbox("Línea Arterial"):
                accesos_list.append("Línea Arterial")
        with col_inv2:
            if st.checkbox("Sonda Vesical (Foley)"):
                diuresis = st.text_input("Características Diuresis", "Clara / Colúrica")
                accesos_list.append(f"Foley ({diuresis})")
            if st.checkbox("Sonda Nasogástrica"):
                accesos_list.append("SNG a derivación")

        st.divider()
        st.subheader("Examen Físico Segmentario")
        st.markdown("**💀 Cabeza / Signos de Base de Cráneo**")
        ct1, ct2, ct3 = st.columns(3)
        signos_txt = []
        with ct1:
            st.caption("Fosa Anterior")
            mapache = st.selectbox("Ojos de Mapache", ["Ausente", "Derecho", "Izquierdo", "Bilateral"])
            if mapache != "Ausente":
                signos_txt.append(f"Ojos de Mapache ({mapache})")
            if st.checkbox("Rinorrea / Rinorraquia"):
                signos_txt.append("Rinorrea")
        with ct2:
            st.caption("Fosa Media/Posterior")
            battle = st.selectbox("Signo de Battle", ["Ausente", "Derecho", "Izquierdo", "Bilateral"])
            if battle != "Ausente":
                signos_txt.append(f"Signo de Battle ({battle})")
            otorragia = st.selectbox("Otorragia / Otorrea", ["Ausente", "Derecha", "Izquierda", "Bilateral"])
            if otorragia != "Ausente":
                signos_txt.append(f"Otorragia/Otorrea ({otorragia})")
        with ct3:
            st.caption("Heridas")
            if st.checkbox("Herida en Scalp"):
                h_ubic = st.selectbox("Ubicación", ["Frontal", "Parietal", "Temporal", "Occipital", "Vertex"])
                h_long = st.number_input("Longitud (cm)", 1, 30, 5)
                h_prof = st.selectbox("Profundidad", ["Piel/Celular", "Galea/Aponeurosis", "Exposición Ósea", "Duramadre expuesta"])
                if h_prof in ["Exposición Ósea", "Duramadre expuesta"]:
                    exposicion_dural_osea = True
                h_estado = st.selectbox("Estado", ["Sangrado activo", "Coágulos", "Suturada/Afrontada", "Bordes irregulares"])
                scalp_desc = f"Herida en región {h_ubic} de {h_long}cm, plano: {h_prof}. {h_estado}."
                signos_txt.append(f"Herida Scalp {h_ubic}")
        trauma_txt = ", ".join(signos_txt) if signos_txt else "Normocéfalo, sin estigmas de trauma."

        st.markdown("**🩹 Piel y Faneras (General)**")
        piel_desc = st.text_area("Describir: Abrasiones, Equimosis (Cinturón, Volante), Laceraciones en cuerpo", "Piel morena/blanca, normotérmica, turgencia conservada. Sin otras lesiones evidentes.")

        with st.expander("Cardiopulmonar, Abdomen y Extremidades", expanded=True):
            ce1, ce2 = st.columns(2)
            with ce1:
                st.markdown("**Tórax y Respiratorio**")
                tx_exp = st.selectbox("Expansibilidad", ["Normoexpansible", "Hipoexpansible", "Tórax Inestable"])
                tx_mv = st.selectbox("Murmullo Vesicular", ["Audible en ambos campos", "Disminuido derecho", "Disminuido izquierdo", "Abolido"])
                tx_agreg = st.multiselect("Ruidos Agregados", ["Ninguno", "Crepitantes", "Roncus", "Sibilancias"])
                tx_str = f"{tx_exp}. MV: {tx_mv}. Agregados: {', '.join(tx_agreg) if tx_agreg else 'Niega'}."
                st.markdown("**Cardiovascular**")
                cv_rs = st.radio("Ruidos Cardíacos", ["Rítmicos", "Arrítmicos"], horizontal=True)
                cv_soplo = st.checkbox("Soplos")
                cv_str = f"RsCs {cv_rs}, {'con soplos' if cv_soplo else 'sin soplos'}."
            with ce2:
                st.markdown("**Abdomen**")
                abd_ruidos = st.radio("Ruidos Hidroaéreos", ["Presentes", "Ausentes/Abolidos"], horizontal=True)
                abd_palp = st.selectbox("Palpación", ["Blando/Depresible", "Doloroso", "Defensa/Tabla", "Distendido"])
                abd_str = f"RHA {abd_ruidos}, {abd_palp}."
                st.markdown("**Extremidades**")
                ext_sim = st.selectbox("Simetría/Edema", ["Simétricas s/edema", "Edema MsIs", "Asimétricas"])
                ext_pulsos = st.radio("Pulsos Periféricos", ["Presentes", "Débiles/Ausentes"], horizontal=True)
                ext_str = f"{ext_sim}, pulsos {ext_pulsos}."
            st.markdown("**Cuello**")
            cuello_opt = st.radio("Estado Cuello", ["Móvil/No doloroso", "Collarín Cervical Puesto", "Doloroso/Rigidez", "Ingurgitación Yugular"], horizontal=True)

    # --- TAB 4: NEUROLOGÍA, NEUROIMAGEN Y COLUMNA ---
    with tabs[3]:
        tab_clinica, tab_craneo, tab_columna = st.tabs(["🩺 Examen Clínico Detallado", "☢️ Cráneo (TC/RMN)", "🦴 Columna (TLICS/ASIA)"])

        with tab_clinica:
            st.subheader("Evaluación Neurológica Integral")
            with st.expander("1. Estado Mental y Glasgow", expanded=True):
                c_gcs1, c_gcs2 = st.columns(2)
                with c_gcs1:
                    gao = st.selectbox("Ocular (O)", ["4-Espontánea", "3-Orden", "2-Dolor", "1-Nada"])
                    grv = st.selectbox("Verbal (V)", ["5-Orientado", "4-Confuso", "3-Palabras", "2-Sonidos", "1-Nada", "T-Tubo"])
                    grm = st.selectbox("Motor (M)", ["6-Obedece", "5-Localiza", "4-Flex.N", "3-Flex.A", "2-Ext", "1-Nada"])
                    es_intubado = grv.startswith("T")
                    total_gcs = int(gao[0]) + (1 if es_intubado else int(grv[0])) + int(grm[0])
                    gcs_display = f"{total_gcs}T" if es_intubado else f"{total_gcs}/15"
                    clasif_tce = clasificar_tce(total_gcs)
                    st.info(f"🧠 GCS: {gcs_display} (TCE {clasif_tce})")
                with c_gcs2:
                    lenguaje = st.selectbox("Lenguaje", ["Conservado", "Disartria", "Afasia Motora (Broca)", "Afasia Sensitiva", "Afasia Global", "Mutismo"])
                    orientacion = st.text_input("Orientación", "T/E/P Conservada")

            with st.expander("2. Pares Craneales (Detallado)", expanded=True):
                c_pc1, c_pc2 = st.columns(2)
                with c_pc1:
                    cn_1 = st.selectbox("I (Olfatorio)", ["No evaluado", "Conservado", "Anosmia", "Hiposmia"])
                    st.markdown("**II (Visual)**")
                    cn_2_visual = st.selectbox("Agudeza", ["Conservada", "Disminuida", "Amaurosis", "No evaluable"])
                    cn_2_campimetria = st.selectbox("Campimetría", ["Conservada", "Hemianopsia", "Cuadrantanopsia", "No evaluable"])
                    cn_2_fondo = st.selectbox("Fondo Ojo", ["No realizado", "Normal", "Papiledema", "Hemorragia Retiniana"])
                with c_pc2:
                    st.markdown("**III, IV, VI (Oculomotores)**")
                    mm_d = st.slider("Pupila Der (mm)", 1, 9, 3); r_d = st.selectbox("R. Der", ["+", "-"], key="rd")
                    mm_i = st.slider("Pupila Izq (mm)", 1, 9, 3); r_i = st.selectbox("R. Izq", ["+", "-"], key="ri")
                    anisocoria = "SI" if abs(mm_d - mm_i) >= 2 else "NO"
                    if anisocoria == "SI" or r_d == "-" or r_i == "-":
                        st.warning("⚠️ Alerta Pupilar: Anisocoria (≥ 2 mm) o arreactividad.")
                    cn_346_motilidad = st.selectbox("Motilidad", ["Conservada", "Paresia III", "Paresia VI", "Oftalmoplejía"])
                    cn_346_pupilas = f"OD {mm_d}mm {r_d} | OI {mm_i}mm {r_i}"

                st.divider()
                c_pc3, c_pc4 = st.columns(2)
                with c_pc3:
                    cn_5_sens = st.selectbox("V (Trigémino)", ["Sensibilidad Conservada", "Hipoestesia V1/V2/V3", "Neuralgia"])
                    cn_7 = st.selectbox("VII (Facial)", ["Simétrico", "Parálisis Central (Respeta frente)", "Parálisis Periférica (Bell)", "Asimetría leve"])
                    cn_8 = st.selectbox("VIII (Vestibulo-Coclear)", ["Conservado", "Hipoacusia", "Nistagmo", "Vértigo"])
                with c_pc4:
                    cn_bajos = st.selectbox("Pares Bajos (IX, X, XI, XII)", ["Sin alteraciones", "Disfagia/Disfonía", "Desviación Uvula/Lengua", "Debilidad Trapecio"])

            with st.expander("3. Motor, Sensitivo y Reflejos", expanded=True):
                cm1, cm2 = st.columns(2)
                with cm1:
                    st.markdown("**Fuerza (Daniels)**")
                    fd = st.selectbox("Fuerza Der", ["5/5", "4/5", "3/5", "2/5", "1/5", "0/5"])
                    fi = st.selectbox("Fuerza Izq", ["5/5", "4/5", "3/5", "2/5", "1/5", "0/5"])
                    tono_muscular = st.selectbox("Tono", ["Normal", "Hipotonía", "Espasticidad", "Rigidez"])
                with cm2:
                    st.markdown("**Sensibilidad**")
                    sens_sup = st.selectbox("Superficial (Táctil/Dolor)", ["Conservada", "Hipoestesia", "Anestesia", "Parestesias"])
                    sens_prof = st.selectbox("Profunda (Propiocepción)", ["Conservada", "Alterada"])
                    nivel_sensitivo = st.text_input("Nivel Sensitivo (Si aplica)", "Sin nivel")

                st.markdown("**Reflejos y Patológicos**")
                cr1, cr2 = st.columns(2)
                with cr1:
                    reflejos_txt = st.selectbox("Reflejos Osteotendinosos", ["2+ (Normal)", "0 (Arreflexia)", "1+ (Hiporreflexia)", "3+ (Hiperreflexia)", "4+ (Clonus)"])
                with cr2:
                    babinski = st.selectbox("Reflejo Plantar", ["Flexor (Normal)", "Extensor (Babinski Presente)", "Indiferente"])

            with st.expander("4. Cerebelo y Meninges"):
                cerebelo_txt = st.multiselect("Cerebelo", ["Sin alteraciones", "Dismetría", "Disdiadococinesia", "Ataxia", "Temblor"])
                signos_meningeos = st.multiselect("Meninges", ["Ausentes", "Rigidez Nuca", "Kernig", "Brudzinski"])

            herniacion_syndrome = st.selectbox("Síndrome Herniación", ["Ausente", "Uncal", "Central", "Amigdalina"])
            if herniacion_syndrome != "Ausente":
                st.error(f"⚠️ URGENCIA: {herniacion_syndrome}")

        with tab_craneo:
            st.subheader("☢️ Neuroimagen (TC de Cráneo)")
            with st.expander("📷 Técnica y Archivos", expanded=False):
                c_tec1, c_tec2, c_tec3 = st.columns(3)
                fecha_estudio_img = c_tec1.date_input("Fecha Estudio", datetime.now())
                tc_formato = c_tec2.selectbox("Formato", ["Digital", "CD", "Placas físicas", "Pendiente por TC"])
                tc_contraste = c_tec3.radio("Fase", ["Simple", "Con Contraste"], horizontal=True)
                tc_cortes = st.multiselect("Cortes", ["Axial", "Coronal", "Sagital"], default=["Axial", "Sagital", "Coronal"])
                uploaded_images = st.file_uploader("Subir Fotos", type=["png", "jpg", "jpeg"], accept_multiple_files=True)
                if uploaded_images:
                    cols = st.columns(3)
                    for i, img_file in enumerate(uploaded_images):
                        cols[i % 3].image(img_file, caption=f"Img {i+1}", use_column_width=True)

            tc_normal = st.checkbox("✅ TC Normal (Sin patología intracraneal visible — Marshall I)")

            st.markdown("#### 1. Cisternas Basales y Línea Media")
            c_cl1, c_cl2, c_cl3 = st.columns([2, 1.5, 1.5])
            tc_cisternas = c_cl1.selectbox(
                "Cisternas Basales",
                ["Normales", "Comprimidas (Unilateral)", "Comprimidas (Bilateral)", "Ausentes"],
                disabled=tc_normal
            )
            desviacion_lm_mm = c_cl2.number_input("Desviación Línea Media (mm)", 0.0, 30.0, 0.0, step=0.5, disabled=tc_normal)
            lado_shift = c_cl3.selectbox("Desviada hacia", ["Derecha", "Izquierda"], disabled=(tc_normal or desviacion_lm_mm == 0))

            st.markdown("#### 2. Lesiones de Masa (Marque las presentes)")
            cb_m1, cb_m2, cb_m3, cb_m4 = st.columns(4)
            chk_epi = cb_m1.checkbox("Hematoma Epidural", disabled=tc_normal)
            chk_sub = cb_m2.checkbox("Hematoma Subdural", disabled=tc_normal)
            chk_ip  = cb_m3.checkbox("H. Intraparenquimatoso", disabled=tc_normal)
            chk_cnt = cb_m4.checkbox("Contusión Hemorrágica", disabled=tc_normal)

            vol_epi = 0.0; gros_sub = 0.0; vol_sub = 0.0; vol_ip = 0.0; vol_cont = 0.0
            lesiones_detalles = []

            if not tc_normal and chk_epi:
                with st.container(border=True):
                    st.markdown("**Hematoma Epidural**")
                    e1, e2, e3, e4, e5 = st.columns([1.2, 1.5, 1, 1, 1])
                    epi_lat = e1.selectbox("Lado", ["Derecho", "Izquierdo", "Bilateral"], key="epi_l")
                    epi_loc = e2.selectbox("Localización", loc_craneo, key="epi_loc")
                    ea_cm = e3.number_input("A (cm)", 0.0, 20.0, 0.0, key="ea")
                    eb_cm = e4.number_input("B (cm)", 0.0, 20.0, 0.0, key="eb")
                    ec_cm = e5.number_input("C (cm)", 0.0, 20.0, 0.0, key="ec")
                    vol_epi = calcular_volumen_hematoma(ea_cm, eb_cm, ec_cm)
                    st.caption(f"Volumen Epidural (ABC/2): **{vol_epi:.1f} cc**")
                    lesiones_detalles.append(f"Hematoma Epidural {epi_loc} {epi_lat} ({vol_epi:.1f} cc)")

            if not tc_normal and chk_sub:
                with st.container(border=True):
                    st.markdown("**Hematoma Subdural**")
                    s1, s2, s3, s4 = st.columns([1.2, 1.5, 1.2, 1.2])
                    sub_lat = s1.selectbox("Lado", ["Derecho", "Izquierdo", "Bilateral"], key="sub_l")
                    sub_loc = s2.selectbox("Localización", loc_subdural, key="sub_loc")
                    gros_sub = s3.number_input("Grosor máximo (mm)", 0.0, 50.0, 0.0, step=0.5, key="sub_g")
                    vol_sub = s4.number_input("Volumen aprox. (cc, opc.)", 0.0, 200.0, 0.0, key="sub_v")
                    lesiones_detalles.append(f"Hematoma Subdural {sub_loc} {sub_lat} (grosor {gros_sub:.1f} mm)")

            if not tc_normal and chk_ip:
                with st.container(border=True):
                    st.markdown("**Hematoma Intraparenquimatoso**")
                    p1, p2, p3, p4, p5 = st.columns([1.2, 1.5, 1, 1, 1])
                    ip_lat = p1.selectbox("Lado", ["Derecho", "Izquierdo", "Bilateral"], key="ip_l")
                    ip_loc = p2.selectbox("Localización", loc_parenquima, key="ip_loc")
                    pa_cm = p3.number_input("A (cm)", 0.0, 20.0, 0.0, key="pa")
                    pb_cm = p4.number_input("B (cm)", 0.0, 20.0, 0.0, key="pb")
                    pc_cm = p5.number_input("C (cm)", 0.0, 20.0, 0.0, key="pc")
                    vol_ip = calcular_volumen_hematoma(pa_cm, pb_cm, pc_cm)
                    st.caption(f"Volumen Intraparenquimatoso (ABC/2): **{vol_ip:.1f} cc**")
                    lesiones_detalles.append(f"Hematoma Intraparenquimatoso {ip_loc} {ip_lat} ({vol_ip:.1f} cc)")

            if not tc_normal and chk_cnt:
                with st.container(border=True):
                    st.markdown("**Contusión Hemorrágica**")
                    k1, k2, k3, k4, k5 = st.columns([1.2, 1.5, 1, 1, 1])
                    cnt_lat = k1.selectbox("Lado", ["Derecho", "Izquierdo", "Bilateral"], key="cnt_l")
                    cnt_loc = k2.selectbox("Localización", loc_parenquima, key="cnt_loc")
                    ka_cm = k3.number_input("A (cm)", 0.0, 20.0, 0.0, key="ka")
                    kb_cm = k4.number_input("B (cm)", 0.0, 20.0, 0.0, key="kb")
                    kc_cm = k5.number_input("C (cm)", 0.0, 20.0, 0.0, key="kc")
                    vol_cont = calcular_volumen_hematoma(ka_cm, kb_cm, kc_cm)
                    st.caption(f"Volumen Contusión (ABC/2): **{vol_cont:.1f} cc**")
                    lesiones_detalles.append(f"Contusión Hemorrágica {cnt_loc} {cnt_lat} ({vol_cont:.1f} cc)")

            hay_masa = (not tc_normal) and (chk_epi or chk_sub or chk_ip or chk_cnt)
            vol_max = max(vol_epi, vol_sub, vol_ip, vol_cont)
            tc_evacuada = st.radio("¿Masa ya evacuada quirúrgicamente? (Marshall V)", ["NO", "SI"], horizontal=True, disabled=tc_normal)

            st.markdown("#### 3. Hemorragia Subaracnoidea (HSA) e Intraventricular (HIV)")
            cs1, cs2, cs3 = st.columns([2, 1.5, 1.5])
            tc_hsa_estado = cs1.selectbox(
                "HSA Traumática (Escala de Greene)",
                ["Ausente", "Igual o menor a 5 mm (≤ 5 mm)", "Mayor a 5 mm (> 5 mm)"],
                disabled=tc_normal
            )
            efecto_masa_greene = cs2.checkbox(
                "¿Presenta efecto de masa?",
                value=(hay_masa and desviacion_lm_mm > 0),
                disabled=(tc_normal or tc_hsa_estado == "Ausente")
            )
            tc_hiv_estado = cs3.selectbox("Hemorragia Intraventricular (HIV)", ["Ausente", "Presente"], disabled=tc_normal)

            st.markdown("#### 4. Ventana Ósea y Neumoencéfalo")
            cf1, cf2, cf3 = st.columns(3)
            tc_fractura = cf1.selectbox("Fractura Craneal", ["Ausente", "Lineal", "Deprimida Cerrada", "Deprimida Abierta", "Conminuta", "Base de Cráneo"])
            tc_fx_ubic = cf2.text_input("Ubicación Fractura", placeholder="Ej: Temporal derecha") if tc_fractura != "Ausente" else ""
            tc_neumo = cf3.selectbox("Neumoencéfalo", ["Ausente", "Presente", "A Tensión"])

            if tc_normal:
                marshall_score, marshall_desc = calcular_marshall_exacto(True, "Normales", 0.0, 0.0, "NO")
                rotterdam_score = calcular_rotterdam_exacto("Normales", 0.0, False, "Ausente", "Ausente")
                greene_score, greene_desc = "0", "No aplica"
            else:
                marshall_score, marshall_desc = calcular_marshall_exacto(False, tc_cisternas, desviacion_lm_mm, vol_max, tc_evacuada)
                rotterdam_score = calcular_rotterdam_exacto(tc_cisternas, desviacion_lm_mm, chk_epi, tc_hsa_estado, tc_hiv_estado)
                greene_score, greene_desc = calcular_greene_exacto(tc_hsa_estado, efecto_masa_greene, desviacion_lm_mm)

            st.divider()
            r1, r2, r3 = st.columns(3)
            r1.metric("Escala de Marshall", f"Grado {marshall_score}")
            r1.caption(marshall_desc)
            r2.metric("Score de Rotterdam", f"{rotterdam_score} / 6")
            r3.metric("Escala de Greene (HSA)", f"Grado {greene_score}" if greene_score != "0" else "No aplica")
            r3.caption(greene_desc)

            cortes_str = ", ".join(tc_cortes) if tc_cortes else "axial"
            shift_txt = f"desviación de línea media de {desviacion_lm_mm} mm hacia la {lado_shift.lower()}" if desviacion_lm_mm > 0 else "línea media centrada"
            plantilla_tc = (
                f"Se evidencia TC de cráneo {tc_contraste.lower()} en formato {tc_formato.lower()}, cortes {cortes_str.lower()}. "
                f"Ventana parenquimatosa: adecuada relación cortico-subcortical, sistema ventricular normoconfigurado, "
                f"cisternas basales {tc_cisternas.lower()}, {shift_txt}, fosa posterior indemne."
            )
            if lesiones_detalles:
                plantilla_tc += f" Lesiones de masa: {'; '.join(lesiones_detalles)}."
            if tc_hsa_estado != "Ausente":
                plantilla_tc += f" HSA traumática ({greene_desc})."
            if tc_hiv_estado == "Presente":
                plantilla_tc += " Hemorragia intraventricular presente."
            if tc_fractura != "Ausente":
                plantilla_tc += f" Ventana ósea: fractura {tc_fractura.lower()} ({tc_fx_ubic})."
            if tc_neumo != "Ausente":
                plantilla_tc += f" Neumoencéfalo: {tc_neumo}."
            desc_tc = st.text_area("Informe Descriptivo de TC (Editable)", value=plantilla_tc, height=110)

        with tab_columna:
            st.subheader("🦴 Columna y Médula")
            rx_segmentos = st.multiselect(
                "Estudios de Imagen Solicitados (RX / TC / RMN)",
                [
                    "RX Cervical (AP/Lat/Transoral)", "RX Dorsal (AP/Lat)", "RX Lumbar (AP/Lat)", "RX Sacra",
                    "TC Columna Cervical", "TC Columna Dorsal", "TC Columna Lumbar",
                    "RMN Columna Cervical", "RMN Columna Dorsal", "RMN Columna Lumbar"
                ],
                default=["RX Cervical (AP/Lat/Transoral)"]
            )
            plantilla_rx_normal = (
                "Radiografía de columna cervical en proyecciones AP, lateral y transoral (visualizándose adecuadamente hasta C7-T1): "
                "adecuada alineación de los cuerpos vertebrales y de las líneas espinales (vertebral anterior, vertebral posterior, "
                "espinolaminar y espinosa), altura de cuerpos vertebrales y espacios intervertebrales conservados, "
                "sin trazos de fractura ni listesis, articulación atlanto-axoidea conservada y espacio de partes blandas prevertebral dentro de límites normales."
            )
            valor_rx_inicial = plantilla_rx_normal if "RX Cervical (AP/Lat/Transoral)" in rx_segmentos else "Sin alteraciones óseas evidentes."
            rx_hallazgos = st.text_area("Informe Radiológico / Imagen de Columna (Editable)", value=valor_rx_inicial, height=110)

            st.divider()
            c_asia1, c_asia2, c_asia3 = st.columns(3)
            asia_score = c_asia1.selectbox("ASIA", ["E", "D", "C", "B", "A"])
            nivel_lesion = c_asia2.text_input("Nivel (NLI)", "N/A")
            sindrome_medular = c_asia3.selectbox("Síndrome Medular", ["Ninguno", "Síndrome Medular Completo", "Síndrome Medular Incompleto"])

            st.markdown("**TLICS (Toracolumbar)**")
            morf = st.selectbox("Morfología", ["Ninguna (0)", "Compresión (1)", "Estallido (2)", "Traslación (3)", "Distracción (4)"])
            plc = st.selectbox("Ligamento PLC", ["Intacto (0)", "Indeterminado (2)", "Roto (3)"])
            neuro_st = st.selectbox("Estado Neuro", ["Intacto (0)", "Raíz (2)", "Completa (2)", "Incompleta (3)", "Cauda (3)"])
            tlics_score = calcular_tlics(morf, plc, neuro_st)
            tlics_decision = "Conservador" if tlics_score <= 3 else ("QX" if tlics_score >= 5 else "Indeterminado")
            st.metric("TLICS", f"{tlics_score} ({tlics_decision})")

    # --- TAB 5: PROTOCOLO Y LABS ---
    with tabs[4]:
        st.subheader("👁️ Neuromonitoreo no invasivo")
        c_chk1, c_chk2 = st.columns(2)
        chk_dvno_eco = c_chk1.checkbox("Ecografía Ocular")
        chk_dvno_tc  = c_chk2.checkbox("Tomografía (TC)")

        dvno_partes = []
        dvno_metodos_sel = []
        dvno = 0.0

        if chk_dvno_eco:
            dvno_metodos_sel.append("Ecografía Ocular")
            with st.container(border=True):
                st.markdown("**DVNO por Ecografía Ocular**")
                ce1, ce2, ce3 = st.columns(3)
                eco_od = ce1.number_input("OD Eco (mm)", 0.0, 10.0, 4.5, step=0.1, key="eco_od")
                eco_oi = ce2.number_input("OI Eco (mm)", 0.0, 10.0, 4.5, step=0.1, key="eco_oi")
                prom_eco = (eco_od + eco_oi) / 2
                ce3.metric("Promedio Eco", f"{prom_eco:.2f} mm")
                if prom_eco > 5.2:
                    st.error("🚨 Eco DVNO > 5.2 mm (Signo indirecto de HIC)")
                else:
                    st.success("✅ Eco DVNO en rango normal")
                dvno_partes.append(f"Eco Ocular (OD {eco_od:.1f} / OI {eco_oi:.1f} mm | Prom {prom_eco:.2f} mm)")
                dvno = max(dvno, round(prom_eco, 2))

        if chk_dvno_tc:
            dvno_metodos_sel.append("Tomografía (TC)")
            with st.container(border=True):
                st.markdown("**DVNO por Tomografía (TC)**")
                ct1, ct2, ct3 = st.columns(3)
                tc_od = ct1.number_input("OD TC (mm)", 0.0, 10.0, 4.5, step=0.1, key="tc_od")
                tc_oi = ct2.number_input("OI TC (mm)", 0.0, 10.0, 4.5, step=0.1, key="tc_oi")
                prom_tc = (tc_od + tc_oi) / 2
                ct3.metric("Promedio TC", f"{prom_tc:.2f} mm")
                if prom_tc > 5.2:
                    st.error("🚨 TC DVNO > 5.2 mm (Signo indirecto de HIC)")
                else:
                    st.success("✅ TC DVNO en rango normal")
                dvno_partes.append(f"TC (OD {tc_od:.1f} / OI {tc_oi:.1f} mm | Prom {prom_tc:.2f} mm)")
                dvno = max(dvno, round(prom_tc, 2))

        dvno_metodo = " + ".join(dvno_metodos_sel) if dvno_metodos_sel else "No realizado"
        dvno_resumen = " | ".join(dvno_partes) if dvno_partes else "No realizado"

        with st.expander("➕ PIC Invasiva (Opcional)", expanded=False):
            pic = st.number_input("PIC Invasiva (mmHg)", 0, 100, 0)
            if pic > 0:
                ppc = calcular_ppc(pam, pic)
                st.metric("PPC", f"{ppc} mmHg")
                if ppc < 60:
                    st.error("⚠️ PPC < 60 mmHg (Meta BTF no cumplida)")
                if pic > 22:
                    st.warning("⚠️ PIC > 22 mmHg (Umbral BTF 4.ª ed.)")

        st.markdown("---")
        st.subheader("🧪 Laboratorios")
        cl1, cl2, cl3, cl4 = st.columns(4)
        lab_hb = cl1.number_input("Hb (g/dL)", 0.0, 25.0, 12.0)
        lab_hto = cl2.number_input("Hto (%)", 0.0, 70.0, 36.0)
        lab_wbc = cl3.number_input("Leucocitos", 0, 50000, 8000)
        lab_na = cl4.number_input("Sodio Na+ (mEq/L)", 100, 180, 140)
        cl5, cl6, cl7 = st.columns(3)
        lab_tp = cl5.number_input("TP (seg)", 0.0, 100.0, 12.0)
        lab_tpt = cl6.number_input("TPT (seg)", 0.0, 100.0, 30.0)
        lab_glu = cl7.number_input("Glucosa (mg/dL)", 0, 600, 90)

        with st.expander("➕ Otros Laboratorios (Opcional)", expanded=False):
            co1, co2, co3, co4 = st.columns(4)
            lab_plt = co1.number_input("Plaquetas", 0, 500000, 250000)
            lab_inr = co2.number_input("INR", 0.5, 10.0, 1.0)
            lab_urea = co3.number_input("Urea (mg/dL)", 0, 300, 30)
            lab_crea = co4.number_input("Creatinina (mg/dL)", 0.0, 20.0, 0.8)
            co5, co6, co7, co8 = st.columns(4)
            lab_k = co5.number_input("Potasio K+", 1.0, 10.0, 4.0)
            lab_cl = co6.number_input("Cloro Cl-", 60, 150, 100)
            lab_ca = co7.number_input("Calcio Ca++", 4.0, 15.0, 8.5)
            lab_vih = co8.selectbox("VIH", ["Pendiente", "No Reactivo", "Reactivo"])
            lab_vdrl = st.selectbox("VDRL", ["Pendiente", "No Reactivo", "Reactivo"])

        st.markdown("---")
        st.subheader("🛡️ Tiers de Manejo BTF")
        tier_manejo = st.selectbox("Escalón de Manejo (BTF)", ["Tier 0 (Observación)", "Tier 1 (Básico: Cabecera 30°, Sedación)", "Tier 2 (Hiperosmolar, RMN)", "Tier 3 (Barbitúricos, Hipotermia, Descompresiva)"])

    # --- TAB 6: PLAN, ORIENTACIÓN CLÍNICA, QX Y WORD ---
    with tabs[5]:
        conducta_cod, conducta_msg, criterios_qx = evaluar_conducta_clinica(
            marshall_score, vol_epi, gros_sub, vol_ip, vol_cont, desviacion_lm_mm, tlics_score
        )

        st.subheader("📋 Diagnóstico Jerárquico Automático")
        es_abierto = (tc_neumo != "Ausente" or tc_fractura == "Deprimida Abierta" or exposicion_dural_osea)
        tipo_tce_str = "Abierto" if es_abierto else "Cerrado"

        diag_lines = [
            "1. Politraumatismo",
            f"1.1 Traumatismo Craneoencefálico {clasif_tce} {tipo_tce_str} (GCS {gcs_display} | Marshall {marshall_score})"
        ]
        sub_i = 1
        for ld in lesiones_detalles:
            diag_lines.append(f"1.1.{sub_i} {ld}")
            sub_i += 1
        if not tc_normal and tc_hsa_estado != "Ausente":
            diag_lines.append(f"1.1.{sub_i} Hemorragia Subaracnoidea Postraumática (Greene {greene_score})")
            sub_i += 1
        if tc_fractura != "Ausente":
            diag_lines.append(f"1.1.{sub_i} Fractura Craneal {tc_fractura} ({tc_fx_ubic})")
            sub_i += 1
        if tc_neumo != "Ausente":
            diag_lines.append(f"1.1.{sub_i} Neumoencéfalo ({tc_neumo})")
            sub_i += 1
        if tlics_score > 0 or asia_score != "E":
            diag_lines.append(f"1.2 Trauma Raquimedular (ASIA {asia_score} | TLICS {tlics_score})")

        diagnostico_final = st.text_area("Diagnósticos (Editable)", value="\n".join(diag_lines), height=140)

        st.subheader("🚦 Orientación Clínica y Alertas (Marshall + BTF)")
        if conducta_cod == "QUIRURGICO":
            st.error(conducta_msg + ("\n\n" + "\n".join([f"• {c}" for c in criterios_qx]) if criterios_qx else ""))
        elif conducta_cod == "ANTIEDEMA":
            st.warning(conducta_msg)
        elif conducta_cod == "POSTQX":
            st.info(conducta_msg)
        else:
            st.success(conducta_msg)

        if total_gcs <= 8:
            st.error("🚨 BANDERA ROJA: GCS ≤ 8 (TCE Severo — Asegurar vía aérea definitiva / UCI)")
        if anisocoria == "SI" or r_d == "-" or r_i == "-":
            st.error("🚨 BANDERA ROJA: Alteración Pupilar (Anisocoria ≥ 2 mm o arreactividad)")

        plan_lines = [
            "1. Hospitalización / Cabecera a 30° en posición neutra.",
            "2. Hidratación isotónica (Solución 0.9% — evitar soluciones hipotónicas).",
            "3. Monitoreo neurológico estricto (GCS y pupilas horario).",
            "4. Neuroprotección (normotermia, normoglicemia, normonatremia)."
        ]
        if conducta_cod == "ANTIEDEMA":
            plan_lines.append("5. Terapia antiedema / hiperosmolar (Solución Salina Hipertónica o Manitol según protocolo BTF) + monitoreo DVNO seriado.")
        elif conducta_cod == "QUIRURGICO":
            plan_lines.append("5. Preparar para intervención neuroquirúrgica de urgencia: dieta absoluta, tipiaje, hemoderivados y consentimiento informado.")
        else:
            plan_lines.append("5. Analgesia, protección gástrica y vigilancia de signos de alarma.")

        plan = st.text_area("Órdenes Médicas Sugeridas (Editables)", value="\n".join(plan_lines), height=130)

        st.markdown("---")
        st.subheader("🔪 Registro Quirúrgico")
        qx_realizada = st.checkbox("¿Paciente llevado a Quirófano?")
        if qx_realizada:
            cirujano = st.text_input("Cirujano Principal", value=user_info["nombre"])
            tipo_qx = st.selectbox("Procedimiento", ["Hemicraniectomía Descompresiva", "Craneotomía Evacuadora", "Trepanación", "Cirugía Espinal", "DVE"])
            qx_tamano = st.selectbox("Tamaño Craniectomía (Calidad)", ["No aplica", "Adecuada (>12x15 cm)", "Pequeña (<12 cm)"])
            qx_dura = st.selectbox("Manejo Dural", ["No aplica", "Duroplastia Expansiva", "Cierre Primario Hermético", "Abierta"])
            hallazgos_qx = st.text_area("Hallazgos Quirúrgicos")

    # --- TAB 7: EGRESO Y GOSE INTELIGENTE (6 MESES) ---
    with tabs[6]:
        st.subheader("🏁 Resultados al Alta y Seguimiento GOSE (6 Meses)")

        sugerir_gose = (qx_realizada and tipo_qx == "Hemicraniectomía Descompresiva") or (total_gcs <= 8)
        candidato_gose = st.checkbox(
            "📌 Paciente candidato a seguimiento GOSE a 6 meses (ej. Craniectomía Descompresiva, TCE Severo, Post-Qx)",
            value=sugerir_gose
        )
        criterio_gose = "No aplica"
        fecha_hab_gose_str = ""
        if candidato_gose:
            criterio_gose = st.selectbox("Criterio de inclusión para seguimiento GOSE", CRITERIOS_GOSE)

        st.divider()
        egreso_check = st.checkbox("Egresar Paciente")
        condicion_egreso = "Hospitalizado"
        gose_desc = "Pendiente (6 meses)" if candidato_gose else "No aplica"
        complicaciones = []

        if egreso_check:
            condicion_egreso = st.radio("Condición al Egreso", ["VIVO", "FALLECIDO", "REFERIDO", "CONTRA OPINIÓN MÉDICA"], horizontal=True)
            st.markdown("**Complicaciones Intrahospitalarias**")
            complicaciones = st.multiselect("Marque si presentó:", ["Ninguna", "Neumonía Asociada a Ventilación (NAV)", "Meningitis/Ventriculitis", "Hidrocefalia Post-traumática", "Crisis Convulsivas", "Fístula de LCR"])

        st.divider()
        st.markdown("**🎯 Evaluación Glasgow Outcome Scale Extended (GOSE — 6 Meses)**")
        gose_hab, gose_auto, fecha_hab_gose, dias_falt_gose = evaluar_estado_gose(fecha_ingreso, candidato_gose, condicion_egreso)
        if fecha_hab_gose:
            fecha_hab_gose_str = fecha_hab_gose.strftime("%Y-%m-%d")

        if gose_auto == "1. Fallecido":
            gose_desc = "1. Fallecido"
            st.error("Condición: FALLECIDO → GOSE asignado automáticamente: **1. Fallecido**")
        elif not candidato_gose:
            gose_desc = "No aplica"
            st.info("ℹ️ Este paciente no está marcado para seguimiento GOSE a 6 meses. Activa la casilla superior si aplica.")
        elif not gose_hab:
            gose_desc = f"Bloqueado hasta {fecha_hab_gose_str}"
            st.warning(f"🔒 **GOSE bloqueado:** faltan **{dias_falt_gose} días** para cumplir los 6 meses desde el ingreso. Se habilitará automáticamente el **{fecha_hab_gose.strftime('%d/%m/%Y')}** (podrás llenarlo en la pestaña **8. Seguimiento**).")
            st.selectbox("Glasgow Outcome Scale Extended (GOSE)", OPCIONES_GOSE, disabled=True, key="gose_lock_t7")
        else:
            st.success(f"🔓 **Seguimiento de 6 meses cumplido** (habilitado desde el {fecha_hab_gose.strftime('%d/%m/%Y')}).")
            gose_desc = st.selectbox("Glasgow Outcome Scale Extended (GOSE)", OPCIONES_GOSE, key="gose_open_t7")

    # ==========================================
    # GENERADOR DE WORD (HISTORIA COMPLETA)
    # ==========================================
    def generar_reporte_word():
        try:
            doc = Document()
            logo_sel, linea_hosp, _ = obtener_datos_hospital(hospital, logo_h, logo_p)
            agregar_encabezado_word(doc, logo_sel, logo_s, "HISTORIA CLÍNICA NEUROCIRUGÍA (PROTOCOLO TRAUMA)", linea_hosp)

            doc.add_paragraph(f"PACIENTE: {nombre}. C.I: {cedula}. EDAD: {edad}. SEXO: {sexo}. OCUPACIÓN: {ocupacion}.")
            doc.add_paragraph(f"INGRESO: {fecha_ingreso} {hora_ingreso}. MÉDICO: {medico}. HOSPITAL: {hospital}.")
            doc.add_paragraph(f"PROCEDENCIA: {municipio}, {estado}. TLF: {telefono_full}.")
            doc.add_paragraph(f"MOTIVO: {motivo}.")
            doc.add_paragraph(f"EA: {ea}.")
            doc.add_paragraph(f"ANTECEDENTES: {', '.join(patologias_list) if patologias_list else 'Niega'}. Hábitos: Alc {var_alc}, Tab {var_tab}, Chimó {var_chimo}, Drogas {var_drogas}.")

            doc.add_paragraph("EXAMEN FÍSICO:").runs[0].bold = True
            doc.add_paragraph(f"VITALES: PA {tas}/{tad} (PAM {pam}). FC {fc}. FR {fr}. SatO2 {sat}%. Índice Choque: {shock_index:.2f}.")
            doc.add_paragraph(f"- GENERAL: {piel_desc}.")
            doc.add_paragraph(f"- SEGMENTARIO: {trauma_txt}. {tx_str}. {abd_str}. {ext_str}.")

            doc.add_paragraph("EXAMEN NEUROLÓGICO:").runs[0].bold = True
            doc.add_paragraph(f"1. MENTAL: GCS {gcs_display}. Lenguaje: {lenguaje}. Orientación: {orientacion}.")
            doc.add_paragraph("2. PARES CRANEALES:")
            doc.add_paragraph(f"   - I: {cn_1}. II: {cn_2_visual} / {cn_2_campimetria} / FO: {cn_2_fondo}.")
            doc.add_paragraph(f"   - III, IV, VI: {cn_346_motilidad}. Pupilas: {cn_346_pupilas}.")
            doc.add_paragraph(f"   - V: {cn_5_sens}. VII: {cn_7}. VIII: {cn_8}.")
            doc.add_paragraph(f"   - IX, X, XI, XII: {cn_bajos}.")
            doc.add_paragraph(f"3. MOTOR: Der {fd} | Izq {fi}. Tono: {tono_muscular}.")
            doc.add_paragraph(f"4. SENSITIVO: Sup {sens_sup} | Prof {sens_prof}. Nivel: {nivel_sensitivo}.")
            doc.add_paragraph(f"5. REFLEJOS: {reflejos_txt}. Babinski: {babinski}.")
            doc.add_paragraph(f"6. CEREBELO/MENÍNGEOS: {', '.join(cerebelo_txt) if cerebelo_txt else 'Sin alt'}. {', '.join(signos_meningeos)}.")

            if sindrome_medular != "Ninguno" or asia_score != "E":
                doc.add_paragraph(f"COLUMNA CLÍNICA: ASIA {asia_score}. Síndrome: {sindrome_medular}. TLICS: {tlics_score}.")

            doc.add_paragraph("IMAGENOLOGÍA Y ESCALAS:").runs[0].bold = True
            doc.add_paragraph(f"ESCALAS: Marshall {marshall_desc} | Rotterdam {rotterdam_score}/6 | Greene {greene_desc}.")
            if rx_segmentos:
                doc.add_paragraph(f"ESTUDIOS DE COLUMNA: {', '.join(rx_segmentos)}. Hallazgos: {rx_hallazgos}.")
            doc.add_paragraph(f"INFORME TC: {desc_tc}")

            doc.add_paragraph("PROTOCOLO Y PARACLÍNICOS:").runs[0].bold = True
            doc.add_paragraph(f"DVNO: {dvno_resumen}. PIC: {pic} mmHg. PPC: {ppc} mmHg.")
            doc.add_paragraph(f"Labs: Hb {lab_hb} | Hto {lab_hto}% | WBC {lab_wbc} | TP {lab_tp} | TPT {lab_tpt} | Na+ {lab_na} | Glu {lab_glu}.")
            doc.add_paragraph(f"TXA (Ácido Tranexámico): {txa_admin} (Tiempo: {txa_tiempo}). Manejo: {tier_manejo}.")

            doc.add_paragraph("DIAGNÓSTICOS:").runs[0].bold = True
            doc.add_paragraph(diagnostico_final)

            doc.add_paragraph("PLAN DE TRATAMIENTO:").runs[0].bold = True
            doc.add_paragraph(plan)

            if qx_realizada:
                doc.add_paragraph("REGISTRO QUIRÚRGICO:").runs[0].bold = True
                doc.add_paragraph(f"Cx: {cirujano}. Proc: {tipo_qx}. Tamaño: {qx_tamano}. Dura: {qx_dura}. Hallazgos: {hallazgos_qx}.")

            if egreso_check or candidato_gose:
                doc.add_paragraph("EGRESO Y SEGUIMIENTO GOSE:").runs[0].bold = True
                doc.add_paragraph(
                    f"Condición: {condicion_egreso}. Candidato GOSE 6m: {'SI (' + criterio_gose + ')' if candidato_gose else 'NO'}. "
                    f"GOSE: {gose_desc}. Complicaciones: {', '.join(complicaciones) if complicaciones else 'Ninguna'}."
                )

            if uploaded_images:
                doc.add_page_break()
                doc.add_paragraph("ANEXO FOTOGRÁFICO").alignment = WD_ALIGN_PARAGRAPH.CENTER
                for img in uploaded_images:
                    try:
                        img.seek(0)
                        doc.add_picture(img, width=Inches(3.5))
                        doc.add_paragraph("")
                    except Exception:
                        pass

            bio = io.BytesIO(); doc.save(bio); return bio
        except Exception:
            return None

    # --- GUARDAR E IMPRIMIR AL FINAL DE TAB 6 (QX/PLAN) ---
    with tabs[5]:
        st.divider()
        cb1, cb2 = st.columns(2)
        if cb1.button("💾 GUARDAR EN BASE DE DATOS", use_container_width=True):
            df_actual = cargar_db()
            nuevo_id = generar_nuevo_id(df_actual)
            nuevo = {
                "ID_Paciente": nuevo_id,
                "Fecha": str(fecha_ingreso), "Hora": str(hora_ingreso), "Hospital": hospital, "Medico": medico,
                "Cedula": cedula, "Nombre": nombre, "Edad": edad, "Sexo": sexo, "Ocupacion": ocupacion,
                "Estado": estado, "Municipio": municipio, "Mecanismo": mecanismo, "Horas_Evolucion": delta_t,
                "Alcohol": var_alc, "Tabaco": var_tab, "Chimo": var_chimo, "Drogas": var_drogas,
                "Acido_Tranexamico": txa_admin, "Ventana_TXA": txa_tiempo,
                "GCS_Ingreso": total_gcs, "GCS_Texto": gcs_display, "Severidad_TCE": clasif_tce, "Tipo_TCE": tipo_tce_str,
                "Anisocoria": anisocoria, "Cisternas": tc_cisternas, "Desviacion_LM_mm": desviacion_lm_mm,
                "Marshall": marshall_score, "Rotterdam": rotterdam_score, "Greene": greene_score,
                "Conducta_Sugerida": conducta_cod, "Lesiones_Masa": "; ".join(lesiones_detalles) if lesiones_detalles else "Ninguna",
                "Fractura": tc_fractura, "Neumoencefalo": tc_neumo,
                "ASIA": asia_score, "Sindrome_Medular": sindrome_medular, "TLICS": tlics_score,
                "DVNO_Metodo": dvno_metodo, "DVNO_mm": dvno, "PIC": pic, "PPC": ppc,
                "Hb": lab_hb, "Hto": lab_hto, "Leucocitos": lab_wbc, "TP": lab_tp, "TPT": lab_tpt, "Na": lab_na, "Glucosa": lab_glu,
                "Quirurgico_Si_No": "SI" if qx_realizada else "NO", "Tipo_QX": tipo_qx if qx_realizada else "N/A",
                "Condicion_Egreso": condicion_egreso,
                "Candidato_GOSE": "SI" if candidato_gose else "NO",
                "Criterio_GOSE": criterio_gose,
                "Fecha_Habilitacion_GOSE": fecha_hab_gose_str,
                "GOSE": gose_desc,
                "Informe_TC": desc_tc,
                "Estudios_Columna": ", ".join(rx_segmentos),
                "Informe_Columna": rx_hallazgos,
                "Diagnosticos": diagnostico_final,
                "Plan_Tratamiento": plan,
                "Ultima_Edicion_Por": user_info["nombre"],
                "Ultima_Edicion_Fecha": datetime.now().strftime("%Y-%m-%d %H:%M")
            }
            df_out = pd.concat([df_actual, pd.DataFrame([nuevo])], ignore_index=True)
            en_nube = guardar_db(df_out)
            destino = "Google Sheets (en vivo para todo el servicio)" if en_nube else "Base Local"
            st.success(f"✅ Registro guardado en **{destino}** (ID: **{nuevo_id}**).")

        wf = generar_reporte_word()
        if wf:
            cb2.download_button(
                "🖨️ IMPRIMIR / DESCARGAR HISTORIA WORD",
                wf.getvalue(),
                f"Historia_{nombre or 'Paciente'}.docx",
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True
            )

    # ==============================================================================
    # TAB 8: SEGUIMIENTO COLABORATIVO (COMPLETAR DATOS/ANEXO + EVOLUCIÓN HCUAMP)
    # ==============================================================================
    with tabs[7]:
        st.subheader("🔄 Seguimiento Colaborativo de Pacientes")
        df_pac = cargar_db()

        if df_pac.empty:
            st.info("Aún no hay pacientes registrados. Guarda un ingreso primero para poder completar estudios o registrar evoluciones.")
        else:
            pendientes_gose_hoy = []
            for _, row_chk in df_pac.iterrows():
                if safe_str(row_chk.get("Candidato_GOSE")) == "SI" and safe_str(row_chk.get("Condicion_Egreso")) != "FALLECIDO":
                    g_val = safe_str(row_chk.get("GOSE"))
                    if g_val not in OPCIONES_GOSE:
                        hab_chk, _, _, _ = evaluar_estado_gose(safe_str(row_chk.get("Fecha")), True, safe_str(row_chk.get("Condicion_Egreso")))
                        if hab_chk:
                            pendientes_gose_hoy.append(f"{safe_str(row_chk.get('Nombre'))} ({safe_str(row_chk.get('Cedula'))})")
            if pendientes_gose_hoy:
                st.warning(f"⏰ **GOSE de 6 meses habilitado para evaluación:** {', '.join(pendientes_gose_hoy)}")

            opciones_pac = [
                f"{safe_str(r['ID_Paciente'])} | {safe_str(r['Nombre'])} | C.I: {safe_str(r['Cedula'])} | Ing: {safe_str(r['Fecha'])}"
                for _, r in df_pac.iterrows()
            ]
            sel_idx = st.selectbox(
                "🔎 Seleccione el paciente registrado:",
                range(len(opciones_pac)),
                format_func=lambda i: opciones_pac[i],
                key="seg_sel_pac"
            )
            pac_sel = df_pac.iloc[sel_idx]
            pac_id = safe_str(pac_sel["ID_Paciente"])

            st.caption(
                f"Hospital: **{safe_str(pac_sel.get('Hospital'), HOSPITALES_LISTA[0])}** | "
                f"Ingresado por: **{safe_str(pac_sel.get('Medico'))}** | "
                f"Última actualización: **{safe_str(pac_sel.get('Ultima_Edicion_Por'), 'Sin ediciones')}** "
                f"({safe_str(pac_sel.get('Ultima_Edicion_Fecha'), '-')}) | "
                f"Estado: **{safe_str(pac_sel.get('Condicion_Egreso'), 'Hospitalizado')}**"
            )

            sub_completar, sub_evol = st.tabs(["🧩 Completar Estudios / Imprimir Anexo", "📝 Evolución Médica (HCUAMP)"])

            # --- SUBTAB 8.1: COMPLETAR DATOS FALTANTES + ANEXO WORD ---
            with sub_completar:
                st.markdown("Complete solo los estudios o datos pendientes. Al guardar, se actualizará la ficha del paciente para todo el servicio y podrá imprimir **únicamente el Anexo** sin reimprimir la historia inicial.")

                sec_tc = st.checkbox("☢️ Actualizar / Completar TC de Cráneo y Escalas", key="ed_chk_tc")
                sec_labs = st.checkbox("🧪 Actualizar / Completar Laboratorios y Neuromonitoreo (DVNO/PIC)", key="ed_chk_labs")
                sec_qx = st.checkbox("🔪 Actualizar Registro Quirúrgico / Diagnóstico / Plan", key="ed_chk_qx")
                sec_egreso = st.checkbox("🏁 Actualizar Condición de Egreso y GOSE (6 meses)", key="ed_chk_egr")

                anexo_secciones = []
                updates = {}
                ed_imgs = []

                if sec_tc:
                    with st.container(border=True):
                        st.markdown("#### ☢️ Completar Neuroimagen (TC de Cráneo)")
                        ed_tc_normal = st.checkbox("TC Normal (Marshall I)", key="ed_tc_norm")
                        c1, c2 = st.columns(2)
                        ed_cist = c1.selectbox(
                            "Cisternas Basales",
                            ["Normales", "Comprimidas (Unilateral)", "Comprimidas (Bilateral)", "Ausentes"],
                            disabled=ed_tc_normal, key="ed_cist"
                        )
                        ed_shift = c2.number_input("Desviación Línea Media (mm)", 0.0, 30.0, safe_float(pac_sel.get("Desviacion_LM_mm")), step=0.5, disabled=ed_tc_normal, key="ed_shift")

                        c3, c4, c5 = st.columns(3)
                        ed_epi = c3.checkbox("Hematoma Epidural", disabled=ed_tc_normal, key="ed_epi")
                        ed_vol_max = c4.number_input("Volumen Máximo Masa (cc)", 0.0, 250.0, 0.0, step=1.0, disabled=ed_tc_normal, key="ed_vmax")
                        ed_evac = c5.radio("¿Masa evacuada? (Marshall V)", ["NO", "SI"], horizontal=True, disabled=ed_tc_normal, key="ed_evac")

                        c6, c7, c8 = st.columns(3)
                        ed_hsa = c6.selectbox("HSA Traumática (Greene)", ["Ausente", "Igual o menor a 5 mm (≤ 5 mm)", "Mayor a 5 mm (> 5 mm)"], disabled=ed_tc_normal, key="ed_hsa")
                        ed_masa_g = c7.checkbox("Efecto de masa (Greene)", value=(ed_vol_max > 0 or ed_shift > 0), disabled=(ed_tc_normal or ed_hsa == "Ausente"), key="ed_mg")
                        ed_hiv = c8.selectbox("HIV", ["Ausente", "Presente"], disabled=ed_tc_normal, key="ed_hiv")

                        c9, c10 = st.columns(2)
                        ed_fx = c9.selectbox("Fractura Craneal", ["Ausente", "Lineal", "Deprimida Cerrada", "Deprimida Abierta", "Conminuta", "Base de Cráneo"], key="ed_fx")
                        ed_neumo = c10.selectbox("Neumoencéfalo", ["Ausente", "Presente", "A Tensión"], key="ed_neumo")

                        if ed_tc_normal:
                            ed_m_sc, ed_m_desc = calcular_marshall_exacto(True, "Normales", 0.0, 0.0, "NO")
                            ed_rot = calcular_rotterdam_exacto("Normales", 0.0, False, "Ausente", "Ausente")
                            ed_gr_sc, ed_gr_desc = "0", "No aplica"
                        else:
                            ed_m_sc, ed_m_desc = calcular_marshall_exacto(False, ed_cist, ed_shift, ed_vol_max, ed_evac)
                            ed_rot = calcular_rotterdam_exacto(ed_cist, ed_shift, ed_epi, ed_hsa, ed_hiv)
                            ed_gr_sc, ed_gr_desc = calcular_greene_exacto(ed_hsa, ed_masa_g, ed_shift)

                        rm1, rm2, rm3 = st.columns(3)
                        rm1.metric("Marshall", f"Grado {ed_m_sc}")
                        rm2.metric("Rotterdam", f"{ed_rot} / 6")
                        rm3.metric("Greene", f"Grado {ed_gr_sc}" if ed_gr_sc != "0" else "No aplica")

                        ed_lesiones = st.text_input("Detalle de Lesiones de Masa", value=safe_str(pac_sel.get("Lesiones_Masa"), "Ninguna"), key="ed_les")
                        ed_desc_tc = st.text_area("Informe Descriptivo de TC", value=safe_str(pac_sel.get("Informe_TC")), height=100, key="ed_desc_tc")
                        ed_imgs = st.file_uploader("Adjuntar imágenes de TC al Anexo (opcional)", type=["png", "jpg", "jpeg"], accept_multiple_files=True, key="ed_imgs")

                        updates.update({
                            "Cisternas": "Normales" if ed_tc_normal else ed_cist,
                            "Desviacion_LM_mm": 0.0 if ed_tc_normal else ed_shift,
                            "Marshall": ed_m_sc,
                            "Rotterdam": ed_rot,
                            "Greene": ed_gr_sc,
                            "Lesiones_Masa": ed_lesiones,
                            "Fractura": ed_fx,
                            "Neumoencefalo": ed_neumo,
                            "Informe_TC": ed_desc_tc
                        })
                        anexo_secciones.append((
                            "ACTUALIZACIÓN DE NEUROIMAGEN (TC DE CRÁNEO):",
                            f"Escalas: Marshall {ed_m_desc} | Rotterdam {ed_rot}/6 | Greene {ed_gr_desc}.\n"
                            f"Lesiones: {ed_lesiones}. Fractura: {ed_fx}. Neumoencéfalo: {ed_neumo}.\n"
                            f"Informe TC: {ed_desc_tc}"
                        ))

                if sec_labs:
                    with st.container(border=True):
                        st.markdown("#### 🧪 Completar Laboratorios y Neuromonitoreo")
                        cl1, cl2, cl3, cl4 = st.columns(4)
                        ed_hb = cl1.number_input("Hb (g/dL)", 0.0, 25.0, safe_float(pac_sel.get("Hb"), 12.0), key="ed_hb")
                        ed_hto = cl2.number_input("Hto (%)", 0.0, 70.0, safe_float(pac_sel.get("Hto"), 36.0), key="ed_hto")
                        ed_wbc = cl3.number_input("Leucocitos", 0, 50000, safe_int(pac_sel.get("Leucocitos"), 8000), key="ed_wbc")
                        ed_na = cl4.number_input("Sodio Na+", 100, 180, safe_int(pac_sel.get("Na"), 140), key="ed_na")
                        cl5, cl6, cl7 = st.columns(3)
                        ed_tp = cl5.number_input("TP (seg)", 0.0, 100.0, safe_float(pac_sel.get("TP"), 12.0), key="ed_tp")
                        ed_tpt = cl6.number_input("TPT (seg)", 0.0, 100.0, safe_float(pac_sel.get("TPT"), 30.0), key="ed_tpt")
                        ed_glu = cl7.number_input("Glucosa", 0, 600, safe_int(pac_sel.get("Glucosa"), 90), key="ed_glu")

                        cn1, cn2, cn3 = st.columns(3)
                        ed_dvno_met = cn1.selectbox("Método DVNO", ["No realizado", "Ecografía Ocular", "Tomografía (TC)", "Ecografía Ocular + Tomografía (TC)"], key="ed_dvno_m")
                        ed_dvno_val = cn2.number_input("DVNO Promedio (mm)", 0.0, 10.0, safe_float(pac_sel.get("DVNO_mm"), 0.0), step=0.1, key="ed_dvno_v")
                        ed_pic = cn3.number_input("PIC (mmHg)", 0, 100, safe_int(pac_sel.get("PIC"), 0), key="ed_pic")

                        updates.update({
                            "Hb": ed_hb, "Hto": ed_hto, "Leucocitos": ed_wbc, "Na": ed_na,
                            "TP": ed_tp, "TPT": ed_tpt, "Glucosa": ed_glu,
                            "DVNO_Metodo": ed_dvno_met, "DVNO_mm": ed_dvno_val, "PIC": ed_pic
                        })
                        anexo_secciones.append((
                            "ACTUALIZACIÓN DE LABORATORIOS Y NEUROMONITOREO:",
                            f"Labs: Hb {ed_hb} | Hto {ed_hto}% | WBC {ed_wbc} | TP {ed_tp} | TPT {ed_tpt} | Na+ {ed_na} | Glu {ed_glu}.\n"
                            f"DVNO ({ed_dvno_met}): {ed_dvno_val} mm | PIC: {ed_pic} mmHg."
                        ))

                if sec_qx:
                    with st.container(border=True):
                        st.markdown("#### 🔪 Actualizar Quirófano, Diagnósticos y Plan")
                        ed_qx_si = st.checkbox("¿Paciente llevado a Quirófano?", value=(safe_str(pac_sel.get("Quirurgico_Si_No")) == "SI"), key="ed_qx_si")
                        ed_tipo_qx = st.selectbox("Procedimiento", ["Hemicraniectomía Descompresiva", "Craneotomía Evacuadora", "Trepanación", "Cirugía Espinal", "DVE"], key="ed_tqx") if ed_qx_si else "N/A"
                        ed_diag = st.text_area("Diagnósticos Actualizados", value=safe_str(pac_sel.get("Diagnosticos")), height=100, key="ed_diag")
                        ed_plan = st.text_area("Plan / Órdenes Actualizadas", value=safe_str(pac_sel.get("Plan_Tratamiento")), height=100, key="ed_plan")

                        updates.update({
                            "Quirurgico_Si_No": "SI" if ed_qx_si else "NO",
                            "Tipo_QX": ed_tipo_qx,
                            "Diagnosticos": ed_diag,
                            "Plan_Tratamiento": ed_plan
                        })
                        anexo_secciones.append((
                            "ACTUALIZACIÓN QUIRÚRGICA, DIAGNÓSTICOS Y PLAN:",
                            f"Quirófano: {'SI (' + ed_tipo_qx + ')' if ed_qx_si else 'NO'}.\n"
                            f"Diagnósticos:\n{ed_diag}\n\nPlan:\n{ed_plan}"
                        ))

                if sec_egreso:
                    with st.container(border=True):
                        st.markdown("#### 🏁 Egreso y Seguimiento GOSE (6 Meses)")
                        conds = ["Hospitalizado", "VIVO", "FALLECIDO", "REFERIDO", "CONTRA OPINIÓN MÉDICA"]
                        cond_act = safe_str(pac_sel.get("Condicion_Egreso"), "Hospitalizado")
                        ed_cond = st.radio("Condición Actual / Egreso", conds, index=conds.index(cond_act) if cond_act in conds else 0, horizontal=True, key="ed_cond")

                        ed_cand = st.checkbox(
                            "📌 Candidato a seguimiento GOSE a 6 meses",
                            value=(safe_str(pac_sel.get("Candidato_GOSE")) == "SI"),
                            key="ed_cand_gose"
                        )
                        ed_crit = st.selectbox("Criterio GOSE", CRITERIOS_GOSE, key="ed_crit_gose") if ed_cand else "No aplica"

                        hab_ed, auto_ed, fhab_ed, dfalt_ed = evaluar_estado_gose(safe_str(pac_sel.get("Fecha")), ed_cand, ed_cond)
                        fhab_ed_str = fhab_ed.strftime("%Y-%m-%d") if fhab_ed else ""

                        if auto_ed == "1. Fallecido":
                            ed_gose_val = "1. Fallecido"
                            st.error("Condición: FALLECIDO → GOSE asignado: **1. Fallecido**")
                        elif not ed_cand:
                            ed_gose_val = "No aplica"
                            st.info("No marcado como candidato a seguimiento GOSE a 6 meses.")
                        elif not hab_ed:
                            ed_gose_val = f"Bloqueado hasta {fhab_ed_str}"
                            st.warning(f"🔒 **GOSE bloqueado:** faltan **{dfalt_ed} días** para cumplir los 6 meses desde el ingreso ({safe_str(pac_sel.get('Fecha'))}). Se habilitará el **{fhab_ed.strftime('%d/%m/%Y')}**.")
                            st.selectbox("GOSE (6 meses)", OPCIONES_GOSE, disabled=True, key="ed_gose_lock")
                        else:
                            st.success(f"🔓 **Seguimiento de 6 meses habilitado** (desde {fhab_ed.strftime('%d/%m/%Y')}).")
                            gose_prev = safe_str(pac_sel.get("GOSE"))
                            idx_g = OPCIONES_GOSE.index(gose_prev) if gose_prev in OPCIONES_GOSE else 0
                            ed_gose_val = st.selectbox("Seleccione GOSE (6 meses)", OPCIONES_GOSE, index=idx_g, key="ed_gose_open")

                        updates.update({
                            "Condicion_Egreso": ed_cond,
                            "Candidato_GOSE": "SI" if ed_cand else "NO",
                            "Criterio_GOSE": ed_crit,
                            "Fecha_Habilitacion_GOSE": fhab_ed_str,
                            "GOSE": ed_gose_val
                        })
                        anexo_secciones.append((
                            "ESTADO DE EGRESO Y SEGUIMIENTO GOSE (6 MESES):",
                            f"Condición: {ed_cond} | Candidato GOSE 6m: {'SI (' + ed_crit + ')' if ed_cand else 'NO'} | GOSE: {ed_gose_val}"
                        ))

                st.divider()
                ca1, ca2 = st.columns(2)
                if ca1.button("💾 GUARDAR ACTUALIZACIÓN EN BASE DE DATOS", use_container_width=True, key="btn_save_ed"):
                    if not updates:
                        st.warning("Marca al menos una sección arriba para actualizar.")
                    else:
                        df_pac = df_pac.astype(object)
                        updates["Ultima_Edicion_Por"] = user_info["nombre"]
                        updates["Ultima_Edicion_Fecha"] = datetime.now().strftime("%Y-%m-%d %H:%M")
                        for k, v in updates.items():
                            df_pac.at[sel_idx, k] = v
                        guardar_db(df_pac)
                        st.success(f"✅ Datos de **{safe_str(pac_sel['Nombre'])}** actualizados por **{user_info['nombre']}**.")

                if anexo_secciones:
                    anexo_bio = generar_anexo_word(logo_h, logo_p, logo_s, pac_sel, user_info["nombre"], anexo_secciones, ed_imgs)
                    if anexo_bio:
                        ca2.download_button(
                            "🖨️ IMPRIMIR SOLO ANEXO (WORD)",
                            anexo_bio.getvalue(),
                            f"Anexo_{safe_str(pac_sel['Nombre']) or 'Paciente'}.docx",
                            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            use_container_width=True,
                            key="btn_dl_anexo"
                        )

            # --- SUBTAB 8.2: MÓDULO DE EVOLUCIÓN CLÍNICA (FORMATO OFICIAL HCUAMP) ---
            with sub_evol:
                st.markdown(f"#### 📝 Evolución Médica — {safe_str(pac_sel['Nombre'])}")

                try:
                    f_ing_dt = datetime.strptime(safe_str(pac_sel.get("Fecha"))[:10], "%Y-%m-%d").date()
                    dh_calc = max(1, (date.today() - f_ing_dt).days)
                    dh_str = f"{dh_calc} {'DIA' if dh_calc == 1 else 'DIAS'}"
                except Exception:
                    dh_str = "1 DIA"

                plantilla_objetivo = (
                    "PACIENTE EN REGULARES CONDICIONES GENERALES, AFEBRIL AL TACTO, HIDRATADO, TOLERANDO OXIGENO AMBIENTE. "
                    "CABEZA: NORMOCEFALO (O DESCRIBIR HERIDA/VENDAJE/DREN). OJOS: PUPILAS ISOCORICAS, NORMORREACTIVAS A LA LUZ. "
                    "ORL: MUCOSA ORAL HUMEDA. CUELLO: SIMETRICO, NO DOLOROSO, NO SE PALPAN ADENOMEGALIAS. "
                    "TORAX: SIMETRICO, NORMOEXPANSIBLE, SIN LESIONES. RUIDOS RESPIRATORIOS AUDIBLES EN AMBOS HEMITORAX, SIN AGREGADOS. "
                    "RUIDOS CARDIACOS RITMICOS, NORMOFONETICOS, SIN SOPLOS. "
                    "ABDOMEN: PLANO, RUIDOS HIDROAEREOS PRESENTES, BLANDO, DEPRESIBLE, NO DOLOROSO A LA PALPACION SUPERFICIAL NI PROFUNDA, SIN VISCEROMEGALIAS. "
                    "EXTREMIDADES: SIMETRICAS, SIN EDEMA. "
                    f"NEUROLOGICO: CONSCIENTE, VIGIL, GLASGOW {safe_str(pac_sel.get('GCS_Texto'), '15/15')}. "
                    "SISTEMA MOTOR: FUERZA MUSCULAR C5, C6, C7, C8, T1: IZQUIERDO 5/5, DERECHO 5/5. L2, L3, L4, L5, S1: IZQUIERDO 5/5, DERECHO 5/5, NORMOTONICO. "
                    "REFLEJOS OSTEOTENDINOSOS: BICIPITAL ++/++++, TRICIPITAL ++/++++, ESTILORADIAL ++/++++, CUBITOPRONADOR ++/++++, ROTULIANO ++/++++ Y AQUILEO ++/++++ BILATERAL. "
                    "PATOLOGICOS: BABINSKI (-), CLONUS (-). SENSIBILIDAD SUPERFICIAL Y PROFUNDA CONSERVADA. "
                    "NERVIOS CRANEALES: I CONSERVADO, II SIN ALTERACIONES, III-IV-VI MOVIMIENTOS EXTRAOCULARES CONSERVADOS, "
                    "V SENSIBILIDAD FACIAL Y MASTICATORIOS CONSERVADOS, VII SIMETRICO, VIII AUDICION CONSERVADA SIN NISTAGMO, "
                    "IX-X ELEVACION DEL VELO DEL PALADAR Y REFLEJO NAUSEOSO CONSERVADOS, XI ECM Y TRAPECIO CONSERVADOS, XII SIN ALTERACIONES. "
                    "KERNIG Y BRUDZINSKI NEGATIVOS."
                )

                with st.form("form_evolucion", clear_on_submit=True):
                    ef1, ef2, ef3 = st.columns([1.2, 1.5, 0.8])
                    ev_ubic = ef1.text_input("Ubicación (Cama / Piso)", value="CAMA 1 PISO 5")
                    ev_adj = ef2.text_input("Adjunto(s)", value="DR. ARRIECHE")
                    ev_dh = ef3.text_input("DH (Días Hosp.)", value=dh_str)

                    ev_res = st.text_input("Residentes de Guardia / Revista", value=f"{user_info['nombre']} ({user_info['cat']})")
                    ev_dx = st.text_area("DIAGNOSTICOS", value=safe_str(pac_sel.get("Diagnosticos")), height=85)

                    et1, et2 = st.columns(2)
                    ev_tto = et1.text_input("TRATAMIENTO", placeholder="Ej: CEFTRIAXONA, ANTIEDEMA, ANALGESIA...")
                    ev_proc = et2.text_input("PROCEDIMIENTOS", value=f"CIRUGIA: {safe_str(pac_sel.get('Tipo_QX'))}" if safe_str(pac_sel.get("Quirurgico_Si_No")) == "SI" else "NINGUNO")

                    ev_sub = st.text_area(
                        "SUBJETIVO",
                        value="PACIENTE/FAMILIAR REFIERE SENTIRSE BIEN, NIEGA FIEBRE, VOMITOS Y NAUSEAS, TOLERA VIA ORAL. EMUNTORIOS CONSERVADOS.",
                        height=70
                    )

                    st.caption("OBJETIVO — Signos Vitales")
                    sv1, sv2, sv3, sv4 = st.columns(4)
                    ev_pa = sv1.text_input("PA (mmHg)", value="120/80")
                    ev_fc = sv2.text_input("FC (lpm)", value="78")
                    ev_fr = sv3.text_input("FR (rpm)", value="16")
                    ev_sat = sv4.text_input("SatO2 (%)", value="97")

                    ev_obj = st.text_area("OBJETIVO (Examen Físico y Neurológico — Editable)", value=plantilla_objetivo, height=190)
                    ev_com = st.text_area("COMENTARIO / PENDIENTES", value="MANTENER INDICACIONES.", height=80)

                    if st.form_submit_button("💾 Guardar Evolución Médica", use_container_width=True):
                        guardar_evolucion({
                            "ID_Paciente": pac_id,
                            "Cedula": safe_str(pac_sel.get("Cedula")),
                            "Nombre": safe_str(pac_sel.get("Nombre")),
                            "Fecha_Hora": datetime.now().strftime("%d/%m/%Y %I:%M %p"),
                            "Ubicacion": ev_ubic.strip(),
                            "Adjunto": ev_adj.strip(),
                            "Residentes": ev_res.strip(),
                            "DH": ev_dh.strip(),
                            "Diagnosticos_Ev": ev_dx.strip(),
                            "Tratamiento": ev_tto.strip(),
                            "Procedimientos": ev_proc.strip(),
                            "Subjetivo": ev_sub.strip(),
                            "PA": ev_pa.strip(),
                            "FC": ev_fc.strip(),
                            "FR": ev_fr.strip(),
                            "SatO2": ev_sat.strip(),
                            "Objetivo": ev_obj.strip(),
                            "Comentario": ev_com.strip(),
                            "Medico": user_info["nombre"]
                        })
                        st.success(f"✅ Evolución médica guardada por **{user_info['nombre']}**.")
                        st.rerun()

                st.divider()
                st.markdown("#### 📚 Historial de Evoluciones del Paciente")
                df_ev_all = cargar_evoluciones()
                df_ev_pac = df_ev_all[df_ev_all["ID_Paciente"].astype(str) == pac_id] if not df_ev_all.empty else pd.DataFrame()

                if df_ev_pac.empty:
                    st.info("Este paciente aún no tiene evoluciones registradas.")
                else:
                    cd1, cd2 = st.columns(2)
                    ultima_ev_df = df_ev_pac.iloc[[-1]]
                    ev_ultima_bio = generar_evolucion_word(logo_h, logo_p, logo_s, pac_sel, ultima_ev_df, "EVOLUCION MEDICA")
                    if ev_ultima_bio:
                        cd1.download_button(
                            "🖨️ DESCARGAR ÚLTIMA EVOLUCIÓN (WORD)",
                            ev_ultima_bio.getvalue(),
                            f"Evolucion_{safe_str(pac_sel['Nombre']) or 'Paciente'}_{datetime.now().strftime('%d%m%Y')}.docx",
                            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            use_container_width=True,
                            key="btn_dl_evol_last"
                        )
                    ev_todas_bio = generar_evolucion_word(logo_h, logo_p, logo_s, pac_sel, df_ev_pac, "EVOLUCION MEDICA")
                    if ev_todas_bio:
                        cd2.download_button(
                            "📚 DESCARGAR TODAS LAS EVOLUCIONES (WORD)",
                            ev_todas_bio.getvalue(),
                            f"Historial_Evoluciones_{safe_str(pac_sel['Nombre']) or 'Paciente'}.docx",
                            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            use_container_width=True,
                            key="btn_dl_evol_all"
                        )

                    for _, ev_row in df_ev_pac.iloc[::-1].iterrows():
                        with st.container(border=True):
                            st.markdown(
                                f"**{safe_str(ev_row['Fecha_Hora'])}** — 📍 *{safe_str(ev_row['Ubicacion'])}* | "
                                f"**DH:** {safe_str(ev_row.get('DH'))} | 👨‍⚕️ **{safe_str(ev_row['Medico'])}**"
                            )
                            st.caption(
                                f"PA: {safe_str(ev_row.get('PA'))} | FC: {safe_str(ev_row.get('FC'))} | "
                                f"FR: {safe_str(ev_row.get('FR'))} | SatO2: {safe_str(ev_row.get('SatO2'))}%"
                            )
                            st.write(f"**SUBJETIVO:** {safe_str(ev_row.get('Subjetivo'))}")
                            st.info(f"**COMENTARIO:** {safe_str(ev_row.get('Comentario'))}")

    # --- TAB 9: DASHBOARD ---
    with tabs[8]:
        st.subheader("📊 Dashboard Epidemiológico y de Investigación")
        df = cargar_db()
        if not df.empty:
            total_p = len(df)
            fallecidos = len(df[df["Condicion_Egreso"] == "FALLECIDO"]) if "Condicion_Egreso" in df.columns else 0
            qx_cnt = len(df[df["Quirurgico_Si_No"] == "SI"]) if "Quirurgico_Si_No" in df.columns else 0
            txa_cnt = len(df[df["Acido_Tranexamico"] == "SI"]) if "Acido_Tranexamico" in df.columns else 0

            k1, k2, k3, k4 = st.columns(4)
            k1.metric("Total Pacientes", total_p)
            k2.metric("Fallecidos (Mortalidad)", f"{fallecidos} ({(fallecidos/total_p*100):.1f}%)")
            k3.metric("Casos Quirúrgicos", f"{qx_cnt} ({(qx_cnt/total_p*100):.1f}%)")
            k4.metric("Ácido Tranexámico", f"{txa_cnt} ({(txa_cnt/total_p*100):.1f}%)")

            st.divider()
            if "Severidad_TCE" in df.columns:
                s1, s2, s3 = st.columns(3)
                n_leve = len(df[df["Severidad_TCE"] == "Leve"])
                n_mod = len(df[df["Severidad_TCE"] == "Moderado"])
                n_sev = len(df[df["Severidad_TCE"] == "Severo"])
                s1.metric("TCE Leve", f"{n_leve} ({(n_leve/total_p*100):.1f}%)")
                s2.metric("TCE Moderado", f"{n_mod} ({(n_mod/total_p*100):.1f}%)")
                s3.metric("TCE Severo", f"{n_sev} ({(n_sev/total_p*100):.1f}%)")

            st.divider()
            g1, g2 = st.columns(2)
            if "Mecanismo" in df.columns:
                g1.markdown("**Distribución por Mecanismo**")
                g1.bar_chart(df["Mecanismo"].value_counts())
            if "Severidad_TCE" in df.columns:
                g2.markdown("**Distribución por Severidad de TCE**")
                g2.bar_chart(df["Severidad_TCE"].value_counts())
        else:
            st.info("Aún no hay pacientes guardados en la base de datos.")

if __name__ == "__main__":
    main()
