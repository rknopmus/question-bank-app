#!/bin/zsh
set -e

APP_DIR="/Users/robertoknop/Library/CloudStorage/Dropbox/CURSOS/Admin/Examenes/IA/question-bank-app"

echo "========================================"
echo " ExamBuilder AI - Instalador para macOS"
echo "========================================"
echo ""

if [ ! -d "$APP_DIR" ]; then
  echo "ERROR: No existe la carpeta:"
  echo "$APP_DIR"
  echo ""
  echo "Comprueba que la aplicación esté descomprimida en esa ubicación."
  read "?Pulsa Enter para cerrar..."
  exit 1
fi

cd "$APP_DIR"

# Evita interferencias de Conda
if command -v conda >/dev/null 2>&1; then
  conda deactivate >/dev/null 2>&1 || true
fi

# Selección de Python
PYTHON_BIN=""

if [ -x "/Library/Frameworks/Python.framework/Versions/3.13/bin/python3" ]; then
  PYTHON_BIN="/Library/Frameworks/Python.framework/Versions/3.13/bin/python3"
elif [ -x "/usr/local/bin/python3" ]; then
  PYTHON_BIN="/usr/local/bin/python3"
elif command -v python3 >/dev/null 2>&1; then
  PYTHON_BIN="$(command -v python3)"
fi

if [ -z "$PYTHON_BIN" ]; then
  echo "ERROR: No se ha encontrado Python 3."
  echo "Instala Python desde python.org y vuelve a ejecutar este instalador."
  read "?Pulsa Enter para cerrar..."
  exit 1
fi

echo "Python seleccionado:"
echo "$PYTHON_BIN"
echo ""

# Crear entorno limpio
echo "Eliminando entorno anterior..."
rm -rf .venv

echo "Creando entorno virtual..."
"$PYTHON_BIN" -m venv .venv

echo "Activando entorno..."
source .venv/bin/activate

echo "Actualizando pip..."
python -m pip install --upgrade pip

echo "Instalando dependencias..."
if [ -f "requirements.txt" ]; then
  python -m pip install -r requirements.txt
else
  python -m pip install \
    "streamlit>=1.35,<2" \
    "pandas>=2,<4" \
    "openpyxl>=3.1,<4" \
    "python-docx>=1.1,<2" \
    "xlrd>=2,<3"
fi

echo ""
echo "Instalación completada correctamente."
echo ""
echo "Puedes abrir la aplicación con:"
echo "run_question_bank.command"
echo ""

# Crear launcher
cat > run_question_bank.command <<'EOF'
#!/bin/zsh
set -e
APP_DIR="/Users/robertoknop/Library/CloudStorage/Dropbox/CURSOS/Admin/Examenes/IA/question-bank-app"
cd "$APP_DIR"
source .venv/bin/activate
python -m streamlit run app.py --server.fileWatcherType none
EOF

chmod +x run_question_bank.command

echo "Iniciando ExamBuilder AI..."
python -m streamlit run app.py --server.fileWatcherType none
