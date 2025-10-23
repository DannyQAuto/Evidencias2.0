FROM python:3.9-slim

WORKDIR /app

# Copiar requirements.txt primero
COPY requirements.txt .

# Instalar dependencias
RUN pip install --no-cache-dir -r requirements.txt

# Copiar la aplicación
COPY app.py .
COPY templates/ ./templates/

# Verificar que todo esté en su lugar
RUN echo "✅ Verificando archivos en el contenedor:" && \
    ls -la && \
    echo "✅ Templates:" && \
    ls -la templates/

EXPOSE 5000

ENV FLASK_APP=app.py
ENV FLASK_ENV=production

CMD ["python", "app.py"]