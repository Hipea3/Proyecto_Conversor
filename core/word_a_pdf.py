import os
import sys
import shutil
import subprocess
from pathlib import Path
from docx2pdf import convert as convert_ms_word
from docx import Document
from fpdf import FPDF

# Solo importamos pythoncom si el programa está corriendo en Windows
if sys.platform == "win32":
    import pythoncom


def buscar_libreoffice() -> str | None:
    """Busca si LibreOffice está instalado tanto en Windows como en Mac."""
    en_path = shutil.which("soffice")
    if en_path:
        return en_path

    if sys.platform == "win32":
        rutas_posibles = [
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ]
    elif sys.platform == "darwin":  # macOS
        rutas_posibles = [
            "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        ]
    else:
        rutas_posibles = []

    for ruta in rutas_posibles:
        if os.path.exists(ruta):
            return ruta
    return None


def convertir_con_python_puro(ruta_docx: Path, ruta_pdf: Path) -> None:
    """Modo Liviano: Funciona igual en Windows y Mac sin programas externos."""
    doc = Document(str(ruta_docx))
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()
    pdf.set_font("Helvetica", size=12)

    for parrafo in doc.paragraphs:
        texto = parrafo.text
        if texto.strip():
            texto_seguro = texto.encode("latin-1", "replace").decode("latin-1")
            pdf.multi_cell(0, 8, texto_seguro)
            pdf.ln(2)

    pdf.output(str(ruta_pdf))


def convertir_word_a_pdf(ruta_entrada: str, modo: str = "fidelidad") -> tuple[bool, str]:
    """Convierte .docx a .pdf de forma compatible con Windows y macOS."""
    entrada = Path(ruta_entrada)
    if not entrada.exists() or entrada.suffix.lower() != ".docx":
        return False, "El archivo seleccionado no es un documento Word (.docx) válido."

    carpeta_salida = entrada.parent
    archivo_pdf_final = carpeta_salida / f"{entrada.stem}.pdf"

    # OPCIÓN A: Modo Liviano (100% compatible con Windows y Mac)
    if modo == "liviano":
        try:
            convertir_con_python_puro(entrada, archivo_pdf_final)
            return True, str(archivo_pdf_final)
        except Exception as e:
            return False, f"Error en modo liviano: {e}"

    # OPCIÓN B: Modo Alta Fidelidad
    # 1. Intento con Microsoft Word (Windows y Mac)
    try:
        if sys.platform == "win32":
            pythoncom.CoInitialize()
        convert_ms_word(str(entrada), str(archivo_pdf_final))
        return True, str(archivo_pdf_final)
    except Exception:
        pass
    finally:
        if sys.platform == "win32":
            pythoncom.CoUninitialize()

    # 2. Intento con LibreOffice (Windows y Mac)
    soffice = buscar_libreoffice()
    if soffice:
        try:
            comando = [
                soffice,
                "--headless",
                "--convert-to", "pdf",
                str(entrada),
                "--outdir", str(carpeta_salida),
            ]
            creation_flags = subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0
            subprocess.run(comando, check=True, creationflags=creation_flags)
            if archivo_pdf_final.exists():
                return True, str(archivo_pdf_final)
        except Exception as e:
            return False, f"Error al convertir con LibreOffice: {e}"

    return False, "NO_MOTOR_FIDELIDAD"


def instalar_libreoffice_silencioso(callback_progreso=None) -> tuple[bool, str]:
    """
    Descarga e instala LibreOffice mostrando el progreso:
    - Windows: abre una consola visible con la barra de descarga de winget.
    - macOS: ejecuta brew y envía cada línea de avance a callback_progreso.
    """
    if sys.platform == "win32":
        if not shutil.which("winget"):
            return False, "No se encontró 'winget' en este Windows. Usá la descarga manual."
        comando = [
            "winget", "install",
            "--id", "TheDocumentFoundation.LibreOffice",
            "-e", "--silent",
            "--accept-package-agreements",
            "--accept-source-agreements",
        ]
        try:
            # CREATE_NEW_CONSOLE abre una ventana de terminal visible solo para winget
            subprocess.run(
                comando,
                check=True,
                creationflags=subprocess.CREATE_NEW_CONSOLE,
            )
            return True, "LibreOffice instalado correctamente."
        except subprocess.CalledProcessError:
            return False, "La instalación falló o fue cancelada por los permisos del sistema."
        except Exception as e:
            return False, f"Error inesperado durante la instalación: {e}"

    elif sys.platform == "darwin":
        if not shutil.which("brew"):
            return False, "Esta Mac no tiene Homebrew instalado. Usá la descarga manual."
        comando = ["brew", "install", "--cask", "libreoffice"]
        try:
            proceso = subprocess.Popen(
                comando,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
            )
            for linea in proceso.stdout:
                texto = linea.strip()
                if texto and callback_progreso:
                    callback_progreso(texto[:65])  # Envía la línea actual a la interfaz
            proceso.wait()
            if proceso.returncode == 0:
                return True, "LibreOffice instalado correctamente."
            return False, "La instalación con Homebrew falló."
        except Exception as e:
            return False, f"Error inesperado durante la instalación: {e}"

    return False, "Sistema operativo no soportado para instalación automática."