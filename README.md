# Conversor Universal (Hub)

Aplicación de escritorio en modo oscuro diseñada para centralizar herramientas de conversión y edición de archivos en un solo lugar, sin depender de páginas web externas.

Actualmente se encuentra en su etapa **MVP (v0.1)** con el módulo de conversión de **Word (`.docx`) a PDF** operativo para Windows y macOS.

---

## Características actuales

* **Interfaz moderna tipo Hub:** Desarrollada con `CustomTkinter` en modo oscuro, con barra lateral de navegación, barra de progreso animada y acceso directo a la carpeta de destino.
* **Doble modo de conversión:**
  * **Alta Fidelidad:** Conserva exactamente el diseño, tablas, imágenes y tipografías originales utilizando Microsoft Word o LibreOffice.
  * **Liviano (Autónomo):** Extrae el texto y genera un PDF al instante en Python puro, sin requerir programas externos ni conexión a internet.
* **Asistente de motor inteligente:** Si el usuario selecciona *Alta Fidelidad* y no tiene Word ni LibreOffice instalados, la app permite instalar LibreOffice automáticamente por terminal (`winget` en Windows / `brew` en macOS), abrir la descarga manual o alternar al modo liviano en un clic.
* **Ejecución en segundo plano:** Procesamiento mediante hilos (`threading`) para evitar que la interfaz se congele durante las conversiones.

---

## Hoja de ruta (Próximas funciones)

* [x] Conversor de Word (`.docx`) a PDF con selector de calidad.
* [ ] Conversor de PDF a Word (`.docx`).
* [ ] Unir y dividir archivos PDF.
* [ ] Conversor de formatos de imagen (JPG, PNG, WebP).
* [ ] Empaquetado a ejecutable independiente (`.exe` para Windows y `.app` para macOS).

---

## Cómo ejecutarlo localmente

1. Cloná este repositorio y entrá a la carpeta del proyecto:
   ```bash
   git clone [https://github.com/Hipea3/Proyecto_Conversor.git](https://github.com/Hipea3/Proyecto_Conversor.git)
   cd Proyecto_Conversor
   ```

2. Creá y activá un entorno virtual:
   * **Windows:**
     ```bash
     python -m venv venv
     venv\Scripts\activate
     ```
   * **macOS / Linux:**
     ```bash
     python3 -m venv venv
     source venv/bin/activate
     ```

3. Instalá las dependencias y ejecutá la aplicación:
   ```bash
   pip install -r requirements.txt
   python main.py
   ```
