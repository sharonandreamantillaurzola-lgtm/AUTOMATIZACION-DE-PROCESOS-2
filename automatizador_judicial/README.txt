# Automatizador judicial — versión corregida

## Archivos
- `app.py`: aplicación Streamlit corregida.
- `plantilla_auto.docx`: plantilla institucional original, conservada como base.
- `plantilla_autos.xlsx`: plantilla actualizada con listas desplegables para motivos y tipo de audiencia, una hoja de instrucciones y columnas de CUI configuradas como texto.
- `requirements.txt`: dependencias.
- `backup_original/`: copia de seguridad de los archivos recibidos y del ZIP original.
- `salida/`: documentos generados al utilizar la aplicación.

## Requisitos
1. Windows 10/11.
2. Python 3.10 o superior.
3. LibreOffice instalado únicamente si se desea generar PDF.
4. Microsoft Word o LibreOffice para abrir el DOCX.

## Instalación y ejecución en Windows
1. Descomprime `automatizador_judicial_corregido.zip` en una carpeta.
2. Abre la carpeta `automatizador_judicial` en Visual Studio Code.
3. Abre Terminal > New Terminal.
4. Crea y activa el entorno virtual:

```powershell
python -m venv .venv
.venv\Scripts\activate
```

5. Instala las dependencias:

```powershell
python -m pip install --upgrade pip
pip install -r requirements.txt
```

6. Ejecuta:

```powershell
streamlit run app.py
```

7. Abre la dirección local que indique Streamlit, normalmente `http://localhost:8501`.

## Formulario individual
- Completa CUI, delito y procesado/indiciado.
- Selecciona CONCENTRADA u OTRA. Para OTRA, escribe el nombre que debe aparecer en el auto.
- Escoge uno de los motivos predefinidos o escribe el motivo personalizado.
- Para los tres motivos que contienen `[CUI]`, ingresa el CUI relacionado cuando aparezca el campo.
- Selecciona el formato: Word, PDF o ambos.
- Descarga cada archivo individualmente desde su botón.

## Varios autos mediante Excel
- En la pestaña `Varios autos (Excel)`, descarga la plantilla nueva desde el botón de la aplicación.
- La hoja `Autos` contiene una fila por documento y conserva los encabezados requeridos.
- En `tipo_audiencia`, selecciona `CONCENTRADA` u `OTRA` desde la lista desplegable. Si eliges `OTRA`, escribe el nombre exacto en `otra_audiencia`.
- En `motivo`, selecciona uno de los diez motivos desde la lista desplegable.
- `cui_relacionado` solo se requiere para los tres motivos que incluyen un CUI relacionado.
- `motivo_personalizado` solo se requiere si eliges `Otro motivo (escribir)`.
- Los nombres de procesado/indiciado y secretaría se escriben manualmente porque cambian según el expediente.
- Los CUI deben permanecer como texto. Si Excel muestra un CUI como `8,7E+19` o notación científica, ese valor puede haber perdido dígitos: vuelve a escribirlo copiándolo de la fuente oficial en una celda configurada como Texto.
- No cambies los encabezados de la hoja `Autos`.

## PDF y LibreOffice
La aplicación busca `libreoffice` o `soffice` en el PATH. Si no lo encuentra, informa que el PDF no fue generado y muestra el sitio oficial de descarga:
https://www.libreoffice.org/download/download/

Después de instalar LibreOffice, cierra y vuelve a abrir la terminal para que Windows actualice el PATH. Si el comando aún no se reconoce, agrega la carpeta `program` de LibreOffice al PATH o ejecuta la aplicación desde una terminal donde `soffice.exe` sea localizable.

## Formato y conservación de la plantilla
La aplicación trabaja sobre una copia de `plantilla_auto.docx` y actualiza texto en los XML internos de Word, incluidos los cuadros de texto y los bloques repetidos. No reconstruye el documento ni inserta un diseño nuevo. Los demás componentes del paquete DOCX se copian sin cambios. Verifica visualmente cada documento resultante antes de su uso.

## Nota sobre imágenes de firma
Las imágenes de firma existentes se conservan como elementos gráficos de la plantilla. No constituyen por sí mismas una firma electrónica válida ni sustituyen el procedimiento oficial de firma del juzgado. La firma debe realizarse por el mecanismo institucional autorizado.
