# ExamBuilder AI – Banco de preguntas

## Ubicación recomendada

`/Users/robertoknop/Library/CloudStorage/Dropbox/CURSOS/Admin/Examenes/IA/question-bank-app/`

## Instalación

```bash
cd "/Users/robertoknop/Library/CloudStorage/Dropbox/CURSOS/Admin/Examenes/IA/question-bank-app"
python3 -m venv .venv
source .venv/bin/activate
python3 -m pip install -r requirements.txt
```

## Ejecución

```bash
cd "/Users/robertoknop/Library/CloudStorage/Dropbox/CURSOS/Admin/Examenes/IA/question-bank-app"
source .venv/bin/activate
python3 -m streamlit run app.py
```

## Funciones

- Importar preguntas desde la hoja `Alta` de `Aplicaciontest.xlsx`.
- Banco SQLite con filtros.
- Alta, edición, activación y eliminación.
- Selección aleatoria y mezcla de respuestas.
- Exportar CSV, Excel AFI, Excel IEB, Word FEF, Word IEB y Word ICA.
- Word FEF incluye soluciones y explicaciones.
- Copia de seguridad de la base de datos.
