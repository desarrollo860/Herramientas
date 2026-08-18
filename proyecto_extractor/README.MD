En Windows (PowerShell/CMD):

# Crear el entorno virtual
python -m venv venv

# Activar el entorno virtual
venv\Scripts\activate

En Linux / macOS:

# Crear el entorno virtual
python -m venv venv

# Activar el entorno virtual
source venv/bin/activate

Instalación de librerías:
Con el entorno virtual activado, instala las dependencias ejecutando:

pip install -r requirements.txt