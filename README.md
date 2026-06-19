# Cruce de Actas de Entrega ↔ Certificados de Emergencia

Compara actas de entrega de asistencia (escaneadas o digitales) contra certificados
de emergencia y detecta errores o faltantes. Maneja PDFs mixtos: usa el texto del PDF
cuando existe y aplica **OCR en español** cuando la página es una imagen escaneada.

## Qué compara

Cruza por **RENSPA** (clave principal) con respaldo en **CUIT**, y verifica que coincidan:
Productor, Establecimiento, CUIT y RENSPA. Clasifica cada caso en:

- **OK** – acta y certificado coinciden en todos los campos.
- **DISCREPANCIA** – existe el par pero hay diferencias (muestra cuáles).
- **Acta sin certificado** – hay acta pero ningún certificado con ese RENSPA/CUIT.
- **Certificado sin acta** – certificado sin su acta correspondiente.

## Requisitos

1. **Python 3.10+**
2. Librerías Python:
   ```
   pip install pymupdf openpyxl pytesseract pillow
   ```
3. **Tesseract OCR** con idioma español (para las páginas escaneadas):
   - Windows: instalar desde https://github.com/UB-Mannheim/tesseract/wiki
     (marcar "Spanish" en los idiomas). Si no queda en el PATH, agregar al inicio de
     `motor.py`:
     ```python
     pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
     ```
   - Linux: `sudo apt install tesseract-ocr tesseract-ocr-spa`
   - macOS: `brew install tesseract tesseract-lang`

> Si NO instalás Tesseract, el programa igual funciona con los PDFs digitales
> (texto seleccionable); solo no podrá leer los escaneados puros.

## Uso

### Opción A — App de escritorio
```
python app.py
```
1. Cargá las actas (carpeta o archivos sueltos).
2. Cargá los certificados.
3. **Procesar y cruzar** → ves la tabla coloreada por estado.
4. **Exportar a Excel** → guarda el reporte con hoja "Cruce" y "Resumen".

### Opción B — Por consola (sin interfaz)
```python
import os
from motor import extraer_registro, cruzar
from exportar import exportar_excel

def listar(d):
    return [os.path.join(d, f) for f in sorted(os.listdir(d)) if f.lower().endswith(".pdf")]

actas = [extraer_registro(p, "acta") for p in listar("ruta/a/actas")]
certs = [extraer_registro(p, "certificado") for p in listar("ruta/a/certificados")]
exportar_excel(cruzar(actas, certs), "reporte.xlsx")
```

## Ajustes según tus PDFs reales

Los datos se extraen con expresiones regulares en `motor.py`. Si tus documentos usan
otras etiquetas (por ej. "Razón Social" en vez de "Nombre del Productor"), editá los
patrones `_RE_PRODUCTOR`, `_RE_ESTAB`, `_RE_RENSPA`, `_RE_CUIT`, `_RE_FECHA_ENTREGA`.
Pasame un par de PDFs de muestra y los afino.

## Archivos

- `motor.py` – lectura de PDF + OCR, extracción de campos, lógica de cruce.
- `exportar.py` – generación del Excel con formato y resumen.
- `app.py` – interfaz de escritorio (Tkinter).
