import streamlit as st
import pandas as pd
from pathlib import Path
from datetime import date, datetime
from docx import Document
from docx.text.paragraph import Paragraph
import subprocess, shutil, re, zipfile, io, tempfile

BASE = Path(__file__).parent
TEMPLATE = BASE / "plantilla_auto.docx"
OUT = BASE / "salida"
OUT.mkdir(exist_ok=True)

MESES = ["enero","febrero","marzo","abril","mayo","junio","julio","agosto","septiembre","octubre","noviembre","diciembre"]
NUMEROS = ["CERO","UNO","DOS","TRES","CUATRO","CINCO","SEIS","SIETE","OCHO","NUEVE","DIEZ","ONCE","DOCE","TRECE","CATORCE","QUINCE","DIECISÉIS","DIECISIETE","DIECIOCHO","DIECINUEVE","VEINTE","VEINTIUNO","VEINTIDÓS","VEINTITRÉS","VEINTICUATRO","VEINTICINCO","VEINTISÉIS","VEINTISIETE","VEINTIOCHO","VEINTINUEVE","TREINTA","TREINTA Y UNO"]

MOTIVOS = {
    "Aplazamiento solicitado por la defensa": "sin embargo, será reprogramada, dado que se solicitó aplazamiento por parte de la defensa.",
    "Cruce con audiencia de COMBO URI": "sin embargo, será reprogramada, dado que se presentó cruce con audiencia de COMBO URI con CUI {cui_relacionado}.",
    "Error de la Secretaría: sin fecha de reprogramación": "no cuenta con fecha de reprogramación de audiencia por un error de la Secretaría.",
    "Cruce con audiencia de acusación": "sin embargo, será reprogramada, dado que se presentó cruce con audiencia de acusación.",
    "Jornada de preclusiones y cruce con audiencia de preclusión": "sin embargo, será reprogramada, dado que se realizó una jornada de preclusiones previamente programada y se presentó cruce con audiencia de preclusión con CUI {cui_relacionado}.",
    "Incomparecencia de las partes": "sin embargo, será reprogramada, dado que no comparecieron las partes a la diligencia.",
    "Cruce con audiencia de orden de captura": "sin embargo, será reprogramada, dado que se presentó cruce con audiencia de orden de captura con CUI {cui_relacionado}.",
    "El centro carcelario no conectó al detenido": "sin embargo, será reprogramada, dado que el centro carcelario no conectó al detenido, reportándose la Fiscalía a la diligencia.",
    "Incomparecencia de la Fiscalía": "sin embargo, será reprogramada, dado que no compareció la Fiscalía; se reportaron en la diligencia la defensa y el procesado.",
    "Otro motivo (escribir)": ""
}

def fecha_es(fecha):
    return f"{fecha.day:02d} de {MESES[fecha.month-1]} de {fecha.year}"

def fecha_providencia(fecha):
    return f"{NUMEROS[fecha.day]} ({fecha.day:02d}) DE {MESES[fecha.month-1].upper()} DE DOS MIL VEINTISÉIS (2026)"

def reemplazar_parrafo(paragraph, nuevo_texto):
    # Conserva el formato del primer fragmento de texto del párrafo.
    if paragraph.runs:
        first = paragraph.runs[0]
        for run in paragraph.runs:
            run.text = ""
        first.text = nuevo_texto
    else:
        paragraph.add_run(nuevo_texto)


def construir_doc(datos, destino):
    doc = Document(TEMPLATE)

    def recorrer_parrafos(parrafos):
        for p in parrafos:
            t = p.text.strip()

            if t.startswith("CUI:"):
                reemplazar_parrafo(p, f"CUI: {datos['cui']}")
            elif t.startswith("DELITO:"):
                reemplazar_parrafo(p, f"DELITO: {datos['delito']}")
            elif t.startswith("PROCESADO:"):
                reemplazar_parrafo(p, f"PROCESADO: {datos['procesado']}")
            elif t.startswith("AUDIENCIA:"):
                reemplazar_parrafo(p, f"AUDIENCIA: {datos['audiencia']}")

            elif t.startswith("INFORME SECRETARIAL."):
                reemplazar_parrafo(
                    p,
                    f"INFORME SECRETARIAL. Soledad, {fecha_es(datos['fecha_informe'])}."
                )
            elif t.startswith("Señora Juez,"):
                texto = (
                    "Señora Juez, a su despacho el asunto de la referencia, informándole que dicha "
                    f"audiencia se encontraba prevista para el día {fecha_es(datos['fecha_anterior'])} "
                    f"a las {datos['hora_anterior']}, {datos['motivo_texto']}"
                )
                reemplazar_parrafo(p, texto)
            elif t.upper().startswith(
                "JUZGADO TERCERO PENAL MUNICIPAL CON FUNCIONES MIXTAS"
            ):
                reemplazar_parrafo(
                    p,
                    "JUZGADO TERCERO PENAL MUNICIPAL CON FUNCIONES MIXTAS SOLEDAD "
                    + fecha_providencia(datos['fecha_providencia'])
                )
            elif t.startswith("FIJAR como fecha"):
                reemplazar_parrafo(
                    p,
                    f"FIJAR como fecha con el fin de celebrar audiencia {datos['audiencia']} "
                    f"el día {fecha_es(datos['nueva_fecha']).upper()} A LAS {datos['nueva_hora']}."
                )
            elif t == "ADRIANA MILENA BULA ALVAREZ":
                reemplazar_parrafo(p, datos['secretaria'].upper())

    recorrer_parrafos(doc.paragraphs)

    for tabla in doc.tables:
        for fila in tabla.rows:
            for celda in fila.cells:
                recorrer_parrafos(celda.paragraphs)
                for tabla_interna in celda.tables:
                    for fila_interna in tabla_interna.rows:
                        for celda_interna in fila_interna.cells:
                            recorrer_parrafos(celda_interna.paragraphs)
        # Recorrer los cuadros de texto de Word
    for elemento in doc.element.body.xpath('.//w:txbxContent//w:p'):
        p = Paragraph(elemento, doc)
        t = p.text.strip()

        if t.startswith("CUI:"):
            reemplazar_parrafo(
                p,
                f"CUI: {datos['cui']}"
            )

        elif t.startswith("DELITO:"):
            reemplazar_parrafo(
                p,
                f"DELITO: {datos['delito']} "
                f"PROCESADO: {datos['procesado']} "
                f"AUDIENCIA: {datos['audiencia']}"
            )

    doc.save(destino)



def convertir_pdf(docx_path):
    docx_path = Path(docx_path).resolve()
    pdf_path = docx_path.with_suffix(".pdf")

    candidatos = [
        shutil.which("libreoffice"),
        shutil.which("soffice"),
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]

    libre = next(
        (str(ruta) for ruta in candidatos if ruta and Path(ruta).is_file()),
        None
    )

    if not libre:
        return None, "No se encontró LibreOffice en las rutas habituales."

    if pdf_path.exists():
        try:
            pdf_path.unlink()
        except PermissionError:
            return None, "Cierra el PDF anterior e intenta nuevamente."

    with tempfile.TemporaryDirectory(prefix="lo_profile_") as profile:
        cmd = [
            libre,
            "-env:UserInstallation=" + Path(profile).as_uri(),
            "--headless",
            "--convert-to", "pdf",
            "--outdir", str(docx_path.parent),
            str(docx_path)
        ]

        try:
            proc = subprocess.run(
                cmd, capture_output=True, text=True, timeout=120
            )
        except subprocess.TimeoutExpired:
            return None, "LibreOffice tardó demasiado en convertir el documento."

    if proc.returncode == 0 and pdf_path.exists() and pdf_path.stat().st_size > 0:
        return pdf_path, None

    detail = (proc.stderr or proc.stdout or "").strip()
    return None, "No fue posible convertir el documento a PDF. " + detail

def datos_desde_fila(row):
    def dt(v):
        if isinstance(v, pd.Timestamp): return v.date()
        if isinstance(v, datetime): return v.date()
        if isinstance(v, date): return v
        return date.fromisoformat(str(v)[:10])
    motivo = str(row.get("motivo", "")).strip()
    if motivo == "Otro motivo (escribir)":
        motivo_texto = str(row.get("motivo_personalizado", "")).strip()
    else:
        motivo_texto = MOTIVOS.get(motivo, "")
        if "{cui_relacionado}" in motivo_texto:
            motivo_texto = motivo_texto.format(cui_relacionado=str(row.get("cui_relacionado","")).strip())
    return {
        "cui": str(row["cui"]).strip(), "delito": str(row["delito"]).strip(),
        "procesado": str(row["procesado"]).strip(), "audiencia": str(row["audiencia"]).strip().upper(),
        "fecha_informe": dt(row["fecha_informe"]), "fecha_anterior": dt(row["fecha_anterior"]),
        "hora_anterior": str(row["hora_anterior"]).strip(), "motivo_texto": motivo_texto,
        "fecha_providencia": dt(row["fecha_providencia"]), "nueva_fecha": dt(row["nueva_fecha"]),
        "nueva_hora": str(row["nueva_hora"]).strip(),
        "secretaria": str(row.get("secretaria","ADRIANA MILENA BULA ALVAREZ")).strip()
    }

st.set_page_config(page_title="Automatizador judicial", page_icon="⚖️", layout="wide")
st.title("⚖️ Sistema de automatización de autos judiciales")
st.caption("Prototipo local basado en la plantilla Word proporcionada. Revise cada documento antes de cualquier uso oficial.")

st.warning("Las imágenes de firma que pueda contener la plantilla se conservan como parte del archivo original. Este prototipo no crea, valida ni aplica firmas electrónicas. La firma oficial debe realizarse mediante el mecanismo institucional autorizado por sus titulares.")

tab1, tab2 = st.tabs(["Un auto (formulario)", "Varios autos (Excel)"])

with tab1:
    # Estos selectores van fuera del formulario para que los campos condicionales
    # aparezcan inmediatamente al cambiar la opción.
    tipo = st.selectbox("Tipo de audiencia", ["CONCENTRADA", "OTRA"], key="tipo_audiencia")
    otra = st.text_input(
        "Escribe el nombre de la otra audiencia *",
        placeholder="Ej.: AUDIENCIA DE PRECLUSIÓN, JUICIO ORAL, COMBO URI..."
        , key="nombre_otra_audiencia"
    ) if tipo == "OTRA" else ""

    motivo = st.selectbox("Motivo de reprogramación", list(MOTIVOS.keys()), key="motivo_reprogramacion")
    cui_rel = ""
    if motivo in ["Cruce con audiencia de COMBO URI", "Jornada de preclusiones y cruce con audiencia de preclusión", "Cruce con audiencia de orden de captura"]:
        cui_rel = st.text_input("CUI relacionado (opcional)", key="cui_relacionado")
    personalizado = st.text_area(
        "Escribe el texto del motivo *",
        key="motivo_personalizado"
    ) if motivo == "Otro motivo (escribir)" else ""

    with st.form("form_auto"):
        c1, c2 = st.columns(2)
        with c1:
            cui = st.text_input("CUI del proceso *")
            delito = st.text_input("Delito *")
            procesado = st.text_input("Procesado *")
            secretaria = st.text_input("Secretaria", value="ADRIANA MILENA BULA ALVAREZ")
        with c2:
            fi = st.date_input("Fecha del informe secretarial", value=date.today())
            fa = st.date_input("Fecha de audiencia inicialmente programada")
            ha = st.text_input("Hora inicialmente programada", placeholder="08:30 A.M.")
            fp = st.date_input("Fecha de elaboración de la providencia", value=date.today())
            fn = st.date_input("Nueva fecha de audiencia")
            hn = st.text_input("Nueva hora de audiencia", placeholder="10:15 A.M.")
        formato = st.selectbox("Formato de salida", ["Word", "PDF", "Word y PDF"], index=2)
        enviado = st.form_submit_button("GENERAR DOCUMENTO", type="primary")

    if enviado:
        faltan = [n for n, v in {"CUI": cui, "Delito": delito, "Procesado": procesado,
                                  "Hora anterior": ha, "Hora nueva": hn}.items()
                  if not v.strip()]
        if tipo == "OTRA" and not otra.strip():
            faltan.append("Nombre de la otra audiencia")
        if motivo == "Otro motivo (escribir)" and not personalizado.strip():
            faltan.append("Texto del motivo")
        if faltan:
            st.error("Completa estos campos: " + ", ".join(faltan))
        else:
            motivo_texto = personalizado.strip() if motivo == "Otro motivo (escribir)" else MOTIVOS[motivo]
            if "{cui_relacionado}" in motivo_texto:
                motivo_texto = motivo_texto.format(cui_relacionado=cui_rel.strip() or "[CUI relacionado]")
            elif cui_rel.strip():
                motivo_texto += f" CUI relacionado: {cui_rel.strip()}."
            datos = {"cui": cui, "delito": delito, "procesado": procesado,
                     "audiencia": (otra.strip().upper() if tipo == "OTRA" else tipo),
                     "fecha_informe": fi, "fecha_anterior": fa, "hora_anterior": ha,
                     "motivo_texto": motivo_texto, "fecha_providencia": fp,
                     "nueva_fecha": fn, "nueva_hora": hn, "secretaria": secretaria}
            safe = re.sub(r"[^A-Za-z0-9_-]", "_", cui)
            docx = OUT / f"Auto_{safe}.docx"
            try:
                construir_doc(datos, docx)
                pdf = None
                err = None
                if formato in ["PDF", "Word y PDF"]:
                    pdf, err = convertir_pdf(docx)
                if formato in ["Word", "Word y PDF"]:
                    st.success("Documento Word generado correctamente.")
                    st.download_button("Descargar Word", docx.read_bytes(), file_name=docx.name,
                                       mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
                if formato in ["PDF", "Word y PDF"]:
                    if pdf and pdf.exists():
                        st.success("Documento PDF generado correctamente.")
                        st.download_button("Descargar PDF", pdf.read_bytes(), file_name=pdf.name,
                                           mime="application/pdf")
                    else:
                        st.error("El Word se creó, pero no se pudo convertir a PDF.")
                        st.info(err or "Comprueba que LibreOffice esté instalado y cerrado.")
            except Exception as exc:
                st.error("No se pudo generar el documento.")
                st.exception(exc)

with tab2:
    st.write("Descarga la plantilla Excel, completa una fila por auto y vuelve a cargarla.")
    columnas = ["cui","delito","procesado","audiencia","fecha_informe","fecha_anterior","hora_anterior",
                "motivo","cui_relacionado","motivo_personalizado","secretaria","fecha_providencia","nueva_fecha","nueva_hora"]
    ejemplo = pd.DataFrame(columns=columnas)
    ejemplo.loc[0] = ["080016001067202600001","DELITO DE EJEMPLO","NOMBRE DE EJEMPLO","CONCENTRADA",
                      "2026-01-10","2026-01-08","08:30 A.M.","Aplazamiento solicitado por la defensa",
                      "","", "ADRIANA MILENA BULA ALVAREZ","2026-01-10","2026-02-15","10:15 A.M."]
    bio = io.BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as writer:
        ejemplo.to_excel(writer, index=False, sheet_name="Autos")
    st.download_button("Descargar plantilla Excel", bio.getvalue(), "plantilla_autos.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    archivo = st.file_uploader("Cargar Excel completado", type=["xlsx"])
    if archivo:
        df = pd.read_excel(archivo, dtype=str).fillna("")
        st.dataframe(df, use_container_width=True)
        if st.button("GENERAR TODOS LOS DOCUMENTOS", type="primary"):
            zip_buffer = io.BytesIO()
            errores = []
            with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
                for idx, row in df.iterrows():
                    try:
                        datos = datos_desde_fila(row)
                        if not all(datos[k] for k in ["cui","delito","procesado","hora_anterior","hora_nueva","motivo_texto"]):
                            raise ValueError("Hay campos obligatorios vacíos.")
                        safe = re.sub(r"[^A-Za-z0-9_-]", "_", datos["cui"])
                        docx = OUT / f"Auto_{safe}.docx"
                        construir_doc(datos, docx)
                        zf.write(docx, docx.name)
                        pdf, err = convertir_pdf(docx)
                        if pdf: zf.write(pdf, pdf.name)
                        else: errores.append(f"Fila {idx+2}: Word creado; PDF pendiente: {err}")
                    except Exception as e:
                        errores.append(f"Fila {idx+2}: {e}")
            st.download_button("Descargar documentos generados (ZIP)", zip_buffer.getvalue(),
                               "autos_generados.zip", mime="application/zip")
            if errores: st.warning("Revisa estos registros:\n\n" + "\n".join(errores))
            else: st.success("Se procesaron todas las filas.")
