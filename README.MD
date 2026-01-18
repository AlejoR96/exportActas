# Generador de Actas (Word) desde Excel

El script en /Scripts genera un **paquete de actas en formato `.docx`** a partir de un archivo Excel (`.xlsx`), usando una **plantilla Word fija**.  
Los campos que **no** vienen en el Excel se dejan **estáticos**, exactamente como están en la plantilla.

## Requisitos

- Python **3.9+** recomendado.
- Dependencias:
  - `python-docx`
  - `openpyxl`

Instalación:
```bash
pip install python-docx openpyxl
```
Ejecucion:
```bash
python generar_actas.py InfoInfraPromigas.xlsx
```
