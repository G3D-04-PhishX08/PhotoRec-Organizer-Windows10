# PhotoRec Organizer para Windows

PhotoRec Organizer es una utilidad grafica para Windows que analiza y organiza documentos recuperados por [PhotoRec](https://www.cgsecurity.org/wiki/PhotoRec).

El programa trabaja sobre copias: nunca renombra, mueve ni modifica los archivos originales.

## Vista previa

![Interfaz de PhotoRec Organizer](capturas.png)

## Que hace

- Busca recursivamente archivos recuperados en una carpeta.
- Analiza documentos de los siguientes tipos:
  - DOC
  - DOCX
  - PDF
  - ZIP
- Sugiere nombres descriptivos a partir del contenido extraible.
- Copia los archivos a carpetas separadas por extension.
- Evita sobrescrituras agregando `_2`, `_3`, etc. cuando ya existe un nombre.
- Genera inventarios en:
  - CSV compatible con Microsoft Excel
  - XLSX, si OpenPyXL esta disponible

## Requisitos

- Windows 10 o Windows 11.
- Python 3.13 recomendado. El instalador permite usar otro Python disponible como alternativa.
- LibreOffice, opcional pero necesario para leer archivos DOC antiguos.
- Conexion a internet solo durante la instalacion de las dependencias.

## Instalacion rapida

1. Extrae completamente la carpeta descargada desde el archivo ZIP.
2. Haz doble clic en `INSTALAR_Y_ABRIR.bat`.
3. El instalador agregara PyMuPDF y OpenPyXL mediante `pip`.
4. La aplicacion se abrira automaticamente.

## Uso

1. Pulsa **Examinar...** junto a **Carpeta recuperada** y selecciona la carpeta de salida generada por PhotoRec.
2. Pulsa **Examinar...** junto a **Carpeta de salida** y elige donde quieres guardar las copias organizadas.
3. Pulsa **Analizar archivos**.
4. Revisa los nombres sugeridos y el estado de cada archivo.
5. Pulsa **Guardar informe Excel/CSV** para crear el inventario.
6. Pulsa **Copiar y organizar** para crear las copias.

La aplicacion crea una estructura similar a esta:

```text
Salida/
├── DOC/
├── DOCX/
├── PDF/
├── ZIP/
├── Inventario_PhotoRec.csv
└── Inventario_PhotoRec.xlsx
```

## Limitaciones

- Los PDF escaneados sin OCR no tienen texto legible disponible.
- Los PDF protegidos con contraseña no pueden analizarse.
- Los DOC antiguos requieren LibreOffice instalado.
- Los archivos ZIP se inspeccionan sin extraer su contenido.
- Los nombres sugeridos son locales y se basan en el texto extraible; no utiliza IA generativa.
- Un documento danado puede aparecer como no leido.

## Informacion del informe

El inventario contiene:

- Nombre original
- Ruta original
- Tipo de archivo
- Nombre sugerido
- Estado del analisis
- Vista previa del texto
- Ruta de la copia organizada

## Instalacion manual

Si prefieres ejecutar el programa desde una terminal:

```bat
py -3.13 -m pip install --upgrade pip
py -3.13 -m pip install pymupdf openpyxl
py -3.13 PhotoRec_Organizer.py
```

Si tienes otro Python instalado:

```bat
py -m pip install pymupdf openpyxl
py PhotoRec_Organizer.py
```

## Privacidad y seguridad

- No envia archivos ni nombres a servicios externos.
- El proceso de lectura y organizacion ocurre localmente en el equipo.
- Los archivos originales se conservan sin cambios.

## Solucion de problemas

### No se encuentra Python

Instala Python desde la pagina oficial y activa **Add python.exe to PATH** durante la instalacion:

<https://www.python.org/downloads/windows/>

### Un archivo DOC no se puede leer

Instala LibreOffice y vuelve a ejecutar el analisis:

<https://es.libreoffice.org/descarga/libreoffice/>

### Solo se genera el CSV

Abre `INSTALAR_Y_ABRIR.bat` nuevamente para instalar OpenPyXL. Sin OpenPyXL, el CSV sigue disponible como respaldo compatible con Excel.

## Archivos del proyecto

- `PhotoRec_Organizer.py`: aplicacion y logica de organizacion.
- `INSTALAR_Y_ABRIR.bat`: instalador de dependencias y lanzador.
- `LEEME.txt`: guia corta para usuarios.
- `README.md`: documentacion completa del proyecto.

