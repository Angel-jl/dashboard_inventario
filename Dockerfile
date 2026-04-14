# Usar una imagen oficial de Python ligera
FROM python:3.9-slim

# Establecer el directorio de trabajo dentro del contenedor
WORKDIR /app

# Copiar el archivo de requerimientos y las librerías
COPY requirements.txt .
RUN pip install -r requirements.txt

# Copiar todo el contenido de tu carpeta local al contenedor (tus csv y tu app.py)
COPY . .

# MinIO en el host (docker run -p 9000:9000): desde este contenedor se usa el host, no localhost.
# Sobrescribe con -e MINIO_ENDPOINT_URL=... si tu red es distinta (Linux sin host.docker.internal: usa --add-host o la IP del host).
ENV MINIO_ENDPOINT_URL=http://host.docker.internal:9000

# Exponer el puerto que usa Streamlit
EXPOSE 8502

# El comando que ejecutará Docker al encender el contenedor
CMD ["streamlit", "run", "app.py","--server.port=8502", "--server.address=0.0.0.0"]