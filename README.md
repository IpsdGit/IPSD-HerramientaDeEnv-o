# IPSD - Herramienta de Envío

Herramienta para automatizar el envío de correos institucionales de forma masiva con seguimiento y generación de reportes.

## Características

- 📧 Envío masivo de correos por Excel
- 📊 Generación automática de reportes
- ✅ Validación de direcciones de correo
- 📋 Seguimiento del estado de envíos
- 🎯 Interfaz gráfica intuitiva (CustomTkinter)

## Requisitos

- Python 3.8+
- Windows (para integración con Outlook)
- Outlook instalado y configurado

## Instalación

1. **Clonar el repositorio:**
```bash
git clone https://github.com/tu-usuario/IPSD-HerramientaDeEnvío.git
cd IPSD-HerramientaDeEnvío
```

2. **Crear entorno virtual:**
```bash
python -m venv venv
```

3. **Activar entorno virtual:**
```bash
# Windows CMD
venv\Scripts\activate

# Windows PowerShell
.\venv\Scripts\Activate.ps1
```

4. **Instalar dependencias:**
```bash
pip install -r requirements.txt
```

## Uso

```bash
python app.py
```

La aplicación abrirá una interfaz gráfica. Simplemente:
1. Carga un archivo Excel con los datos de destinatarios
2. Configura el asunto, mensaje y firma
3. Selecciona los archivos adjuntos (si aplica)
4. Envía y descarga el reporte

## Estructura del Proyecto

- `app.py` - Aplicación principal
- `plantilla_envio.xlsx` - Plantilla de ejemplo para cargar datos
- `requirements.txt` - Dependencias del proyecto
- `archivos_prueba/` - Carpeta para archivos de prueba
- `reportes/` - Reportes generados automáticamente

## Dependencias

- **pandas** - Lectura de archivos Excel
- **openpyxl** - Manipulación de Excel
- **customtkinter** - Interfaz gráfica moderna
- **pywin32** - Integración con Outlook
- **pyinstaller** - Compilación a ejecutable (opcional)

## Licencia

Libre para uso interno IPSD

## Contacto

Para reportar problemas o sugerencias, contacta al equipo de desarrollo.
