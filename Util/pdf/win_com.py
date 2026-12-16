"""Conversión DOCX/DOC a PDF vía Microsoft Word COM (Windows).

Esta es la rama primaria para Windows. Requiere Microsoft Word instalado
(situación habitual en máquinas de oficina). Word se invoca en modo oculto
(Visible=False), sin alertas (DisplayAlerts=0) y con macros deshabilitados
(AutomationSecurity=3) para que la conversión sea determinista.

El caller (PdfWindow en un worker thread) es responsable de haber llamado a
`pythoncom.CoInitialize()` antes de invocar a ninguna función de este módulo.
Word.Application es STA y los objetos COM no se pueden compartir entre threads.
"""
from __future__ import annotations

import os
import sys
from typing import Optional

# Solo importar win32com en Windows; en Linux/mac este modulo no se usa,
# pero el import top-level romperia la instalacion sin pywin32.
if sys.platform == "win32":  # pragma: no cover (rama Windows)
    import pythoncom
    import pywintypes
    import win32com.client

_HRESULT_NO_PROGID = 0x800401F3  # CO_E_CLASSSTRING -> Word no instalado


class NoWordInstalledError(EnvironmentError):
    """Se lanza cuando Word.Application no está registrado (Word ausente)."""


class ConvertError(RuntimeError):
    """Fallo durante la conversión (archivo corrupto, Protected View, etc.)."""


def word_available() -> bool:
    """True si Word.Application está registrado como ProgID COM.

    Probo sin invocar COM en si: solo resuelve el CLSID desde el registro.
    En Linux/mac devuelve False (no aplica).
    """
    if sys.platform != "win32":
        return False
    try:
        import winreg
        with winreg.OpenKey(
            winreg.HKEY_CLASSES_ROOT, "Word.Application\\CurVer"
        ):
            return True
    except FileNotFoundError:
        return False
    except OSError:
        return False


def _dispatch_word():
    """Crea la instancia Word.Application. Asume COM ya inicializado por el thread."""
    try:
        word = win32com.client.DispatchEx("Word.Application")
    except pywintypes.com_error as e:
        # HRESULT del error: e.hresult (en pywin32 moderno) extraído en e.excepinfo[5]
        hresult = getattr(e, "hresult", None)
        if hresult is None:
            # Fallback: extraerlo del str si es posible
            hresult_val = e.excepinfo[5] if e.excepinfo and len(e.excepinfo) > 5 else None
            if hresult_val == _HRESULT_NO_PROGID:
                raise NoWordInstalledError(
                    "Microsoft Word no está instalado (ProgID 'Word.Application' no registrado)."
                ) from e
        elif hresult == _HRESULT_NO_PROGID:
            raise NoWordInstalledError(
                "Microsoft Word no está instalado (ProgID 'Word.Application' no registrado)."
            ) from e
        raise ConvertError(f"Error al iniciar Word (hresult={hresult}): {e}") from e
    word.Visible = False
    word.DisplayAlerts = 0  # wdAlertsNone
    # msoAutomationSecurityForceDisable = 3 -> no se ejecutan macros
    word.AutomationSecurity = 3
    return word


def convert_to_pdf_via_word(source: str, output_pdf: str) -> str:
    """Convierte source (DOCX/DOC) a output_pdf usando Word COM.

    Asume: el thread llamador ya ejecutó `pythoncom.CoInitialize()`.

    Lanza:
      - NoWordInstalledError si Word no está registrado.
      - ConvertError si la conversión falla (archivo protegido, abierto, etc.).
    """
    if sys.platform != "win32":
        raise ConvertError(
            "convert_to_pdf_via_word solo está disponible en Windows."
        )

    source_abs = os.path.abspath(source)
    output_abs = os.path.abspath(output_pdf)
    os.makedirs(os.path.dirname(output_abs) or ".", exist_ok=True)

    # Si el dest ya existe, Word puede mostrar prompt; lo borramos antes.
    if os.path.exists(output_abs):
        try:
            os.remove(output_abs)
        except OSError:
            pass

    word = _dispatch_word()
    doc = None
    try:
        doc = word.Documents.Open(source_abs, ReadOnly=True)
        # SaveAs2 (Word 2010+). FileFormat=17 == wdFormatPDF.
        try:
            doc.SaveAs2(output_abs, FileFormat=17)
        except AttributeError:
            # Word pre-2010 sin SaveAs2: usar SaveAs legacy
            doc.SaveAs(output_abs, FileFormat=17)
    except pywintypes.com_error as e:
        hresult = getattr(e, "hresult", None)
        raise ConvertError(
            f"Word no pudo convertir '{os.path.basename(source)}' "
            f"(hresult={hresult}). ¿El archivo está en Protected View, "
            f"abierto en otro programa, o viene de internet (Mark of the Web)?"
        ) from e
    finally:
        try:
            if doc is not None:
                doc.Close(SaveChanges=0)
        except Exception:
            pass
        try:
            word.Quit()
        except Exception:
            pass

    return output_abs

