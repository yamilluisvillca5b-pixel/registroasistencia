# Control personal de asistencia y gastos

Aplicación web personal hecha con Python + Flask. Guarda los registros en `control_personal.xlsx` (tres hojas: `Asistencias`, `Gastos` y `Conceptos`). Está preparada para ejecutarse localmente en Windows.

## Funciones incluidas

- Una entrada y una salida por día.
- Guarda automáticamente fecha y hora de Bolivia (`America/La_Paz`).
- Calcula el tiempo trabajado en horas y minutos.
- Permite ingresar gastos durante la jornada.
- Recuerda conceptos nuevos (por ejemplo, Taxi o Refresco) y los ofrece como sugerencias la próxima vez.
- Al registrar la salida, agrega un gasto de almuerzo de Bs 17 cuando el tiempo trabajado es de **7 horas exactas o más**.
- Si ya se registró manualmente un gasto llamado `Almuerzo` ese día, no duplica ese gasto automático.
- Historial mensual y total de horas trabajadas.
- Descarga del archivo Excel desde la página.

## Qué necesitas instalar

1. **Python 3.12 o superior** (recomendado: una versión estable reciente): https://www.python.org/downloads/windows/
   - Durante la instalación marca **Add Python to PATH**.
2. **Visual Studio Code**: https://code.visualstudio.com/ (ya instalado, según los pasos previos).
3. En VS Code, instala la extensión **Python** publicada por Microsoft.
4. **Chrome o Edge** para abrir la página.
5. Excel o LibreOffice Calc es opcional; solo se necesita para abrir y revisar el archivo `.xlsx` cómodamente.

No necesitas instalar SQL Server, MySQL, PostgreSQL, Docker, Node.js, XAMPP ni Git para ejecutar esta versión.

## Instalación en Windows 11

1. Descomprime `control_asistencia.zip` en una carpeta fácil de encontrar, por ejemplo `Documentos`.
2. Abre VS Code y selecciona **File > Open Folder**. Abre la carpeta `control_asistencia` que acabas de descomprimir.
3. Abre **Terminal > New Terminal**.
4. Crea un entorno virtual:

   ```powershell
   py -m venv .venv
   ```

5. Activa el entorno virtual:

   ```powershell
   .\.venv\Scripts\Activate.ps1
   ```

   Si PowerShell bloquea la activación, ejecuta este comando en esa misma terminal y vuelve a activar:

   ```powershell
   Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
   .\.venv\Scripts\Activate.ps1
   ```

6. Instala las bibliotecas del proyecto:

   ```powershell
   python -m pip install --upgrade pip
   python -m pip install -r requirements.txt
   ```

7. Inicia la aplicación:

   ```powershell
   python app.py
   ```

8. Abre Chrome o Edge y entra a:

   http://127.0.0.1:5000

Para detener la aplicación, vuelve a la terminal y presiona `Ctrl + C`.

## Dónde se guardan los datos

El archivo `control_personal.xlsx` está dentro de la carpeta del proyecto. No lo muevas ni lo abras y guardes manualmente mientras la aplicación está funcionando. Haz copias de seguridad periódicas de ese archivo.

La aplicación también acepta la variable de entorno `CONTROL_DATA_FILE` para indicar una ubicación de almacenamiento distinta (útil al preparar un alojamiento con disco persistente).

## Importante antes de publicarla en Internet

Esta primera versión está preparada para uso local y **no tiene inicio de sesión**. No la publiques tal como está: los horarios y gastos son información personal. Antes de hacerla pública hay que añadir autenticación, proteger la configuración secreta y desplegarla en un alojamiento que tenga almacenamiento persistente para el Excel y copias de seguridad. Un alojamiento gratuito puede borrar archivos locales al reiniciar o volver a desplegar la aplicación.

El servidor integrado de Flask incluido aquí es para desarrollo local, no para producción. La publicación en Internet será una etapa posterior.
