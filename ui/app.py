import os
import sys
import subprocess
import threading
import webbrowser
from pathlib import Path
from tkinter import filedialog, messagebox
import customtkinter as ctk
from core.word_a_pdf import convertir_word_a_pdf, instalar_libreoffice_silencioso

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")


class DialogoMotorFaltante(ctk.CTkToplevel):
    """Ventana emergente con botones personalizados cuando falta Word o LibreOffice."""

    def __init__(self, parent):
        super().__init__(parent)
        self.title("Motor de Alta Fidelidad no encontrado")
        self.geometry("460x290")
        self.resizable(False, False)
        self.eleccion: str | None = None

        # Bloquea la ventana principal hasta que el usuario elija una opción
        self.transient(parent)
        self.grab_set()

        lbl_titulo = ctk.CTkLabel(
            self,
            text="Se necesita Word o LibreOffice",
            font=ctk.CTkFont(size=18, weight="bold"),
        )
        lbl_titulo.pack(pady=(20, 8), padx=20)

        lbl_desc = ctk.CTkLabel(
            self,
            text="No se detectó un motor de alta fidelidad en esta computadora.\n¿Cómo querés continuar?",
            font=ctk.CTkFont(size=13),
            text_color="gray",
        )
        lbl_desc.pack(pady=(0, 18), padx=20)

        btn_auto = ctk.CTkButton(
            self,
            text="Instalar LibreOffice automáticamente (Silencioso)",
            font=ctk.CTkFont(size=13, weight="bold"),
            height=38,
            command=lambda: self._seleccionar("auto"),
        )
        btn_auto.pack(pady=5, padx=30, fill="x")

        btn_manual = ctk.CTkButton(
            self,
            text="Descargar manualmente desde la web oficial",
            font=ctk.CTkFont(size=13),
            height=36,
            fg_color="#3A3A3A",
            hover_color="#4A4A4A",
            command=lambda: self._seleccionar("manual"),
        )
        btn_manual.pack(pady=5, padx=30, fill="x")

        btn_liviano = ctk.CTkButton(
            self,
            text="Convertir ahora en Modo Liviano (Solo texto)",
            font=ctk.CTkFont(size=13),
            height=36,
            fg_color="transparent",
            border_width=1,
            command=lambda: self._seleccionar("liviano"),
        )
        btn_liviano.pack(pady=5, padx=30, fill="x")

    def _seleccionar(self, opcion: str):
        self.eleccion = opcion
        self.destroy()


class ConversorApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("Conversor Universal")
        self.geometry("760x460")
        self.minsize(700, 420)

        self.ultimo_pdf_generado: Path | None = None

        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self._construir_menu_lateral()
        self._construir_area_trabajo()

    def _construir_menu_lateral(self):
        self.sidebar = ctk.CTkFrame(self, width=210, corner_radius=0)
        self.sidebar.grid(row=0, column=0, sticky="nsew")
        self.sidebar.grid_propagate(False)

        self.logo_label = ctk.CTkLabel(
            self.sidebar,
            text="Conversor Hub",
            font=ctk.CTkFont(size=20, weight="bold"),
        )
        self.logo_label.pack(pady=(25, 5), padx=20)

        self.version_label = ctk.CTkLabel(
            self.sidebar,
            text="v0.1 - MVP",
            font=ctk.CTkFont(size=12),
            text_color="gray",
        )
        self.version_label.pack(pady=(0, 25), padx=20)

        self.btn_nav_word = ctk.CTkButton(
            self.sidebar,
            text="Word a PDF",
            font=ctk.CTkFont(size=14, weight="bold"),
            height=40,
            anchor="w",
        )
        self.btn_nav_word.pack(pady=5, padx=15, fill="x")

        for herramienta in ["PDF a Word (Pronto)", "Unir PDFs (Pronto)", "Imágenes (Pronto)"]:
            btn_futuro = ctk.CTkButton(
                self.sidebar,
                text=herramienta,
                font=ctk.CTkFont(size=13),
                height=36,
                anchor="w",
                fg_color="transparent",
                text_color="gray",
                state="disabled",
            )
            btn_futuro.pack(pady=4, padx=15, fill="x")

    def _construir_area_trabajo(self):
        self.main_frame = ctk.CTkFrame(self, corner_radius=12)
        self.main_frame.grid(row=0, column=1, padx=20, pady=20, sticky="nsew")

        self.titulo = ctk.CTkLabel(
            self.main_frame,
            text="Convertir Word (.docx) a PDF",
            font=ctk.CTkFont(size=22, weight="bold"),
        )
        self.titulo.pack(pady=(30, 5), padx=30, anchor="w")

        self.subtitulo = ctk.CTkLabel(
            self.main_frame,
            text="Transformá documentos de Word manteniendo su formato o extrayendo texto rápido.",
            font=ctk.CTkFont(size=13),
            text_color="gray",
        )
        self.subtitulo.pack(pady=(0, 25), padx=30, anchor="w")

        self.lbl_modo = ctk.CTkLabel(
            self.main_frame,
            text="Modo de conversión:",
            font=ctk.CTkFont(size=13, weight="bold"),
        )
        self.lbl_modo.pack(pady=(0, 6), padx=30, anchor="w")

        self.selector_modo = ctk.CTkSegmentedButton(
            self.main_frame,
            values=["Alta Fidelidad (Diseño original)", "Liviano (Solo texto, sin programas)"],
            font=ctk.CTkFont(size=13),
            height=36,
        )
        self.selector_modo.set("Alta Fidelidad (Diseño original)")
        self.selector_modo.pack(pady=(0, 25), padx=30, fill="x")

        self.btn_convertir = ctk.CTkButton(
            self.main_frame,
            text="Seleccionar archivo .docx y convertir",
            font=ctk.CTkFont(size=15, weight="bold"),
            height=48,
            command=self.seleccionar_y_convertir,
        )
        self.btn_convertir.pack(pady=(5, 15), padx=30, fill="x")

        self.lbl_archivo = ctk.CTkLabel(
            self.main_frame,
            text="Ningún archivo seleccionado",
            font=ctk.CTkFont(size=12),
            text_color="gray",
        )
        self.lbl_archivo.pack(pady=(0, 10), padx=30)

        self.barra_progreso = ctk.CTkProgressBar(self.main_frame, mode="indeterminate")

        self.lbl_estado = ctk.CTkLabel(
            self.main_frame,
            text="",
            font=ctk.CTkFont(size=13, weight="bold"),
        )
        self.lbl_estado.pack(pady=(5, 10), padx=30)

        self.btn_abrir_carpeta = ctk.CTkButton(
            self.main_frame,
            text="Abrir carpeta del PDF",
            font=ctk.CTkFont(size=13),
            height=34,
            fg_color="#2CC985",
            hover_color="#229A65",
            text_color="black",
            command=self.abrir_carpeta_destino,
        )

    def _iniciar_proceso_conversion(self, ruta: str, modo: str, mensaje_estado: str):
        """Deshabilita controles, activa la barra de progreso y lanza el hilo de conversión."""
        self.btn_abrir_carpeta.pack_forget()
        self.btn_convertir.configure(state="disabled")
        self.lbl_estado.configure(text=mensaje_estado, text_color="#3B8ED0")
        self.barra_progreso.pack(pady=(0, 10), padx=30, fill="x")
        self.barra_progreso.start()

        threading.Thread(
            target=self._hilo_conversion, args=(ruta, modo), daemon=True
        ).start()

    def seleccionar_y_convertir(self):
        ruta = filedialog.askopenfilename(
            title="Seleccionar documento Word",
            filetypes=[("Documentos de Word", "*.docx")],
        )
        if not ruta:
            return

        self.lbl_archivo.configure(text=f"Archivo: {Path(ruta).name}", text_color="white")
        modo_elegido = (
            "fidelidad" if "Fidelidad" in self.selector_modo.get() else "liviano"
        )
        self._iniciar_proceso_conversion(ruta, modo_elegido, "Convirtiendo documento...")

    def _hilo_conversion(self, ruta: str, modo: str):
        exito, resultado = convertir_word_a_pdf(ruta, modo)
        self.after(0, lambda: self.finalizar_conversion(exito, resultado, ruta))

    def finalizar_conversion(self, exito: bool, resultado: str, ruta_original: str):
        self.barra_progreso.stop()
        self.barra_progreso.pack_forget()
        self.btn_convertir.configure(state="normal")

        if exito:
            self.ultimo_pdf_generado = Path(resultado)
            self.lbl_estado.configure(
                text="¡Conversión completada con éxito!", text_color="#2CC985"
            )
            self.btn_abrir_carpeta.pack(pady=(5, 10))
        elif resultado == "NO_MOTOR_FIDELIDAD":
            self.lbl_estado.configure(
                text="Falta motor de alta fidelidad.", text_color="#E0A800"
            )
            dialogo = DialogoMotorFaltante(self)
            self.wait_window(dialogo)  # Espera hasta que el usuario cierre o elija en la ventana

            if dialogo.eleccion == "auto":
                self._iniciar_instalacion_libreoffice(ruta_original)
            elif dialogo.eleccion == "manual":
                webbrowser.open("https://es.libreoffice.org/descarga/libreoffice/")
            elif dialogo.eleccion == "liviano":
                self.selector_modo.set("Liviano (Solo texto, sin programas)")
                self._iniciar_proceso_conversion(
                    ruta_original, "liviano", "Convirtiendo en modo liviano..."
                )
        else:
            self.lbl_estado.configure(text="Error durante la conversión.", text_color="#FF4B4B")
            messagebox.showerror("Error", resultado)

    def _iniciar_instalacion_libreoffice(self, ruta_original: str):
        """Ejecuta la descarga e instalación silenciosa en un hilo secundario."""
        self.btn_convertir.configure(state="disabled")
        self.lbl_estado.configure(
            text="Descargando e instalando LibreOffice (puede tardar unos minutos)...",
            text_color="#3B8ED0",
        )
        self.barra_progreso.pack(pady=(0, 10), padx=30, fill="x")
        self.barra_progreso.start()

        threading.Thread(
            target=self._hilo_instalacion, args=(ruta_original,), daemon=True
        ).start()

    def _hilo_instalacion(self, ruta_original: str):
        def actualizar_texto(mensaje: str):
            self.after(0, lambda: self.lbl_estado.configure(text=mensaje))

        exito, mensaje = instalar_libreoffice_silencioso(callback_progreso=actualizar_texto)
        self.after(0, lambda: self._finalizar_instalacion(exito, mensaje, ruta_original))

    def _finalizar_instalacion(self, exito: bool, mensaje: str, ruta_original: str):
        self.barra_progreso.stop()
        self.barra_progreso.pack_forget()
        self.btn_convertir.configure(state="normal")

        if exito:
            # Reintenta automáticamente la conversión en Alta Fidelidad
            self._iniciar_proceso_conversion(
                ruta_original, "fidelidad", "Instalación lista. Convirtiendo documento..."
            )
        else:
            self.lbl_estado.configure(text="No se pudo instalar automáticamente.", text_color="#FF4B4B")
            if messagebox.askyesno(
                "Instalación automática no disponible",
                f"{mensaje}\n\n¿Querés abrir la página oficial para descargarlo manualmente?",
            ):
                webbrowser.open("https://es.libreoffice.org/descarga/libreoffice/")

    def abrir_carpeta_destino(self):
        if not self.ultimo_pdf_generado:
            return
        carpeta = str(self.ultimo_pdf_generado.parent)
        if sys.platform == "win32":
            os.startfile(carpeta)
        elif sys.platform == "darwin":
            subprocess.run(["open", carpeta])