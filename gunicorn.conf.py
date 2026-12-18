# Gunicorn lo carga solo desde la carpeta de trabajo.
# El Asistente puede tardar más de 30 s (descarga del índice + llamadas a Gemini).
timeout = 180
graceful_timeout = 30
