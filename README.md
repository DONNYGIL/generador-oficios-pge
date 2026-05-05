# 📄 Generador Automático de Oficios - PGE

![Python](https://img.shields.io/badge/Python-3.9+-blue)
![Pandas](https://img.shields.io/badge/Pandas-2.x-green)
![python-docx](https://img.shields.io/badge/python--docx-1.x-red)

## 📌 Descripción

Script en Python para la **generación automática de oficios** en la **Procuraduría General del Estado (PGE)**. Toma datos de un archivo Excel y los inserta en una plantilla de Word para generar documentos personalizados.

**Contexto:** Implementación del sistema SAEP (Sistema Único de Administración de Expedientes de las Procuradurías Públicas).

---

## 🚀 Funcionalidades

- ✅ Lectura de datos desde Excel (Pandas)
- ✅ Reemplazo automático de placeholders en plantilla Word
- ✅ Formato profesional: Arial 11
- ✅ Negrita en nombres de procuradores
- ✅ Manejo de mayúsculas en asuntos
- ✅ Generación masiva de oficios

---

## 🛠️ Tecnologías

| Tecnología | Uso |
|------------|-----|
| Python 3.9+ | Lenguaje principal |
| Pandas | Lectura y procesamiento de Excel |
| python-docx | Manipulación de documentos Word |
| re (regex) | Limpieza de nombres de archivo |

---

## 📁 Estructura del proyecto
OFICIOS/
├── generador_oficios.py # Script principal
├── DATA_OFICIOS.xlsx # Datos de entrada
├── OFICIO.docx # Plantilla base
└── oficios_generados/ # Carpeta de salida

---

## 🔧 Instalación y uso

### Requisitos previos
```bash
pip install pandas python-docx openpyxl
```
---
### EJECUTAR
```bash
python generador_oficios.py
```
---
## Columnas requeridas en Excel
| Columna | Descripción |
|------------|-----|
| NOMBRE DEL PROCURADOR PÚBLICO Y/O ENCARGADO | Nombre completo |
| CARGO | Dirección institucional |
| link de mesa de partes | URL |
| TITULO | "Señor" o "Señora" |
| CUERPO | "saludarlo" o "saludarla" |
	
---
👨‍💻 Autor
```bash
Donny Gil Pineda
Ingeniero Senior de Sistemas | Líder Técnico
```
📧 soportedeveloped@gmail.com
🔗 [LinkedIn](https://www.linkedin.com/in/donny-gil-pineda-331b2322)
💻 [GitHub](https://github.com/DONNYGIL)
