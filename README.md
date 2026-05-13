# PDF → Word Converter

Aplicación de escritorio para **Windows** que convierte archivos PDF a Word (.docx) con total fidelidad al original.

## Características

- Convierte uno o múltiples PDFs en una sola pasada
- Preserva texto, tablas, imágenes, columnas, fuentes y márgenes
- Instalación automática de dependencias en el primer arranque
- Interfaz oscura moderna (tema GitHub Dark)
- Selector de carpeta de salida
- Registro de conversión con timestamps
- Abre la carpeta de destino al finalizar

## Requisitos

- Windows 10/11
- Python 3.10+ — [descargar aquí](https://python.org)

> La dependencia `pdf2docx` se instala automáticamente la primera vez.

## Uso

1. Descarga o clona el repositorio
2. Doble clic en **`PDF a Word.bat`** (lanzador sin consola)  
   — o ejecuta: `python pdf_to_word.py`
3. Haz clic en el área central para seleccionar PDFs
4. (Opcional) Elige una carpeta de destino
5. Haz clic en **⚡ Convertir a Word**

## Drag & Drop (opcional)

Instala `tkinterdnd2` para arrastrar PDFs directamente a la ventana:

```bash
pip install tkinterdnd2
```

## Limitación

PDFs escaneados (solo imagen) no se convierten sin OCR previo.  
Funciona con PDFs que tengan texto digital embebido.

## Tecnología

| Componente | Librería |
|---|---|
| Conversión PDF→DOCX | [pdf2docx](https://github.com/dothinking/pdf2docx) |
| Interfaz gráfica | tkinter (stdlib) |
| Runtime | Python 3.12 |