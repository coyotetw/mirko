"""
Motor de extracción y cruce: Actas de Entrega vs Certificados de Emergencia.

- Maneja PDFs mixtos: intenta extraer texto; si la página es imagen, hace OCR (español).
- Extrae campos clave por expresiones regulares tolerantes a ruido de OCR.
- Cruza por RENSPA (clave primaria) con respaldo en CUIT.
- Reporta: coincidencias OK, discrepancias de campos, actas sin certificado y certificados sin acta.
"""

import os
import re
import unicodedata
from dataclasses import dataclass, field, asdict

import fitz  # PyMuPDF

try:
    import pytesseract
    from PIL import Image
    import io
    _OCR = True
except Exception:
    _OCR = False


# ---------------------------------------------------------------------------
# Utilidades de texto
# ---------------------------------------------------------------------------

def _strip_accents(s: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFKD", s) if not unicodedata.combining(c))


def normalizar_nombre(s: str) -> str:
    """Normaliza nombres/establecimientos para comparar (sin acentos, mayúsculas, espacios colapsados)."""
    if not s:
        return ""
    s = _strip_accents(s).upper()
    s = re.sub(r"[^A-Z0-9 ]", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def normalizar_renspa(s: str) -> str:
    """RENSPA típico: NN.NNN.N.NNNN/NN -> deja solo dígitos."""
    if not s:
        return ""
    return re.sub(r"\D", "", s)


def normalizar_cuit(s: str) -> str:
    """CUIT 11 dígitos -> solo dígitos."""
    if not s:
        return ""
    return re.sub(r"\D", "", s)


def normalizar_fecha(s: str) -> str:
    """Devuelve dd/mm/aaaa si puede; si no, el original limpio."""
    if not s:
        return ""
    m = re.search(r"(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})", s)
    if m:
        d, mo, a = m.groups()
        if len(a) == 2:
            a = "20" + a
        return f"{int(d):02d}/{int(mo):02d}/{a}"
    return s.strip()


# ---------------------------------------------------------------------------
# Lectura de PDF (texto + OCR fallback)
# ---------------------------------------------------------------------------

def leer_pdf_texto(path: str, dpi: int = 300) -> str:
    """Extrae texto de un PDF. Si una página no tiene texto, hace OCR."""
    partes = []
    doc = fitz.open(path)
    for page in doc:
        txt = page.get_text("text") or ""
        if len(txt.strip()) < 20 and _OCR:
            # Página probablemente escaneada -> OCR
            pix = page.get_pixmap(dpi=dpi)
            img = Image.open(io.BytesIO(pix.tobytes("png")))
            txt = pytesseract.image_to_string(img, lang="spa")
        partes.append(txt)
    doc.close()
    return "\n".join(partes)


# ---------------------------------------------------------------------------
# Extracción de campos por regex
# ---------------------------------------------------------------------------

# RENSPA: admite formato con puntos/guiones y separadores variables
_RE_RENSPA = re.compile(
    r"RENSPA\s*[:\-]?\s*([0-9]{2}\s*[.\- ]\s*[0-9]{3}\s*[.\- ]\s*[0-9]\s*[.\- ]\s*[0-9]{4,5}\s*[/\-]\s*[0-9]{1,3})",
    re.IGNORECASE,
)
_RE_CUIT = re.compile(
    r"C\.?U\.?I\.?[TL]\.?\s*[:\-]?\s*([0-9]{2}[\- ]?[0-9]{8}[\- ]?[0-9])",
    re.IGNORECASE,
)
_RE_FECHA_ENTREGA = re.compile(
    r"FECHA\s*(?:DE\s*)?ENTREGA\s*[:\-]?\s*([0-9]{1,2}[/\-.][0-9]{1,2}[/\-.][0-9]{2,4})",
    re.IGNORECASE,
)
_RE_PRODUCTOR = re.compile(
    r"(?:NOMBRE\s*(?:DEL?\s*)?PRODUCTOR|PRODUCTOR(?:\s*TITULAR)?)\s*[:\-]?\s*(.+)",
    re.IGNORECASE,
)
_RE_ESTAB = re.compile(
    r"(?:NOMBRE\s*(?:DEL?\s*)?ESTABLECIMIENTO|ESTABLECIMIENTO)\s*[:\-]?\s*(.+)",
    re.IGNORECASE,
)


def _primer_match(rx, texto):
    m = rx.search(texto)
    return m.group(1).strip() if m else ""


def _limpiar_linea(s: str) -> str:
    """Corta valores que se extienden a etiquetas siguientes en la misma línea."""
    if not s:
        return ""
    # corta en etiquetas conocidas que pudieran venir pegadas
    s = re.split(r"\b(?:CUIT|C\.U\.I|RENSPA|ESTABLECIMIENTO|FECHA|DNI)\b", s, flags=re.IGNORECASE)[0]
    return s.strip(" :,-\t")


@dataclass
class Registro:
    archivo: str
    tipo: str                       # "acta" | "certificado"
    productor: str = ""
    establecimiento: str = ""
    renspa: str = ""
    cuit: str = ""
    fecha_entrega: str = ""
    # normalizados
    productor_n: str = ""
    establecimiento_n: str = ""
    renspa_n: str = ""
    cuit_n: str = ""

    def normalizar(self):
        self.productor_n = normalizar_nombre(self.productor)
        self.establecimiento_n = normalizar_nombre(self.establecimiento)
        self.renspa_n = normalizar_renspa(self.renspa)
        self.cuit_n = normalizar_cuit(self.cuit)
        self.fecha_entrega = normalizar_fecha(self.fecha_entrega)
        return self


def extraer_registro(path: str, tipo: str) -> Registro:
    texto = leer_pdf_texto(path)
    r = Registro(archivo=os.path.basename(path), tipo=tipo)
    r.renspa = _primer_match(_RE_RENSPA, texto)
    r.cuit = _primer_match(_RE_CUIT, texto)
    r.productor = _limpiar_linea(_primer_match(_RE_PRODUCTOR, texto))
    r.establecimiento = _limpiar_linea(_primer_match(_RE_ESTAB, texto))
    if tipo == "acta":
        r.fecha_entrega = _primer_match(_RE_FECHA_ENTREGA, texto)
    return r.normalizar()


# ---------------------------------------------------------------------------
# Cruce
# ---------------------------------------------------------------------------

@dataclass
class ResultadoCruce:
    estado: str                     # OK | DISCREPANCIA | ACTA_SIN_CERTIFICADO | CERTIFICADO_SIN_ACTA
    clave: str                      # renspa o cuit usado para cruzar
    acta: Registro | None = None
    certificado: Registro | None = None
    diferencias: list = field(default_factory=list)


def _clave(reg: Registro) -> str:
    return reg.renspa_n or reg.cuit_n


def cruzar(actas: list[Registro], certificados: list[Registro]) -> list[ResultadoCruce]:
    cert_por_clave: dict[str, Registro] = {}
    for c in certificados:
        k = _clave(c)
        if k:
            cert_por_clave[k] = c

    usados = set()
    resultados: list[ResultadoCruce] = []

    for a in actas:
        k = _clave(a)
        cert = cert_por_clave.get(k)
        if not cert and a.cuit_n:           # respaldo: cruzar por CUIT si RENSPA falló
            cert = cert_por_clave.get(a.cuit_n)
        if not cert:
            resultados.append(ResultadoCruce("ACTA_SIN_CERTIFICADO", k, acta=a))
            continue
        usados.add(_clave(cert))
        difs = []
        if a.productor_n and cert.productor_n and a.productor_n != cert.productor_n:
            difs.append(("Productor", a.productor, cert.productor))
        if a.establecimiento_n and cert.establecimiento_n and a.establecimiento_n != cert.establecimiento_n:
            difs.append(("Establecimiento", a.establecimiento, cert.establecimiento))
        if a.cuit_n and cert.cuit_n and a.cuit_n != cert.cuit_n:
            difs.append(("CUIT", a.cuit, cert.cuit))
        if a.renspa_n and cert.renspa_n and a.renspa_n != cert.renspa_n:
            difs.append(("RENSPA", a.renspa, cert.renspa))
        estado = "OK" if not difs else "DISCREPANCIA"
        resultados.append(ResultadoCruce(estado, k, acta=a, certificado=cert, diferencias=difs))

    for c in certificados:
        if _clave(c) not in usados and not any(
            r.certificado is c for r in resultados
        ):
            resultados.append(ResultadoCruce("CERTIFICADO_SIN_ACTA", _clave(c), certificado=c))

    return resultados
