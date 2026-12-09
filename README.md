# Microsoft Spark

Asistente de IA de escritorio para Windows y Microsoft 365, inspirado en el layout de Gemini Spark y con diseño estilo Microsoft Copilot. Chat con modelos **Gemini** y **DeepSeek** que trabaja con Outlook, Word, PowerPoint, Excel y OneDrive.

## Funciones

- **Correo y agenda (Outlook de escritorio):** revisa correos, extrae confirmaciones y facturas, redacta borradores (nunca envía) y crea o actualiza eventos del calendario.
- **Archivos en segundo plano:** genera Word, PowerPoint y Excel a partir de lo que le pases por chat. Aparecen en la sección **Archivos**.
  - Se guardan en `OneDrive\Microsoft Spark` por defecto, o en el Escritorio si lo pides.
  - **Presentaciones:** sin diseño (diapositivas básicas de PowerPoint), con un **tema real de Office** (archivos `.thmx` instalados, vía PowerPoint) o con diseño propio de la IA.
- **Rutinas:** tareas recurrentes (diarias, semanales, mensuales o al abrir la app).
- **Skills:** instrucciones o estilos reutilizables que se aplican automáticamente.
- **Adjuntos:** acepta `.docx`, `.pptx`, `.xlsx` y formatos de texto (`txt`, `md`, `csv`, `json`, `html`, `xml`, `log`, `eml`).
- **Segundo plano:** al cerrar la ventana queda en la bandeja del sistema y puede iniciarse con Windows, para que las rutinas se ejecuten.

## Requisitos

- Windows 10/11
- [Node.js](https://nodejs.org) 18 o superior
- Microsoft Office de escritorio (Outlook clásico y PowerPoint) para correo, agenda y presentaciones con tema de Office
- API key de [Google AI Studio](https://aistudio.google.com/apikey) y/o de [DeepSeek](https://platform.deepseek.com)

## Instalación y uso

```bash
git clone https://github.com/edwingsanchez/Spark-for-Microsoft-360.git
cd Spark-for-Microsoft-360
npm install
npm start
```

Luego abre **Configuración**, pega tu API key, elige el modelo (puedes usar "Cargar modelos" para listar los disponibles en tu cuenta) y empieza a chatear.

## Estructura

| Archivo | Descripción |
|---|---|
| `main.js` | Proceso principal: ventana, bandeja, agente de IA, herramientas, rutinas |
| `outlook.js` | Correo y calendario vía Outlook COM (PowerShell) |
| `generators.js` | Generación de Word, Excel y PowerPoint |
| `extract.js` | Extracción de texto de adjuntos `.docx`, `.pptx` y `.xlsx` |
| `preload.js`, `renderer.js`, `index.html`, `styles.css` | Interfaz |

## Notas

- Las API keys se guardan cifradas con Windows (DPAPI) en los datos de usuario de la app.
- Outlook funciona con la versión clásica de escritorio, no con el "nuevo Outlook".
- Las rutinas se ejecutan solo con la app activa (ventana abierta o en la bandeja).
- Para salir por completo: clic derecho en el icono de la bandeja → **Salir por completo**.
