# 📊 Dashboard de Inventario \& Rotación — Retail

[!\[Python](https://img.shields.io/badge/Python-3.9-3776AB?style=flat-square&logo=python&logoColor=white)](https://www.python.org/)
[!\[Streamlit](https://img.shields.io/badge/Streamlit-1.x-FF4B4B?style=flat-square&logo=streamlit&logoColor=white)](https://streamlit.io/)
[!\[Docker](https://img.shields.io/badge/Docker-Ready-2496ED?style=flat-square&logo=docker&logoColor=white)](https://www.docker.com/)
[!\[MinIO](https://img.shields.io/badge/MinIO-S3_Compatible-C72E49?style=flat-square&logo=minio&logoColor=white)](https://min.io/)

> Herramienta analítica para Account Managers y equipos comerciales del sector Retail.  
> Consolida datos de inventario y ventas para tomar decisiones de resurtido, markdown y rotación de producto — sin necesidad de ERP.

\---

## ✨ ¿Qué hace este dashboard?

|Módulo|Descripción|
|-|-|
|📦 **Inventario General**|Vista consolidada de piezas por estilo, tienda, marca y categoría|
|📈 **Rotación \& Sell-Through**|Calcula Sell-In, Sell-Out y % de Sell-Through por modelo|
|🏷️ **Capas de Antigüedad**|Clasifica el inventario en capas (0-6, 6-9, 9-12, +12 meses) con señales de descuento|
|⚠️ **Alertas de Resurtido**|Detecta modelos con alta rotación e inventario bajo antes de que caigan a descuento|
|🔴 **Inventario Rezagado**|Lista modelos que ya requieren acción de markdown|
|🖼️ **Imágenes de Producto**|Carga fotos del artículo desde MinIO directamente en la tabla|

\---

## 🗂️ Estructura del Proyecto

```
dashboard\\\_inventario/
├── app.py                # Aplicación principal Streamlit
├── Dockerfile            # Imagen Docker lista para producción
├── requirements.txt      # Dependencias Python
├── bd\\\_invt.csv           # (No incluido) Datos de inventario
└── bd\\\_ventas.csv         # (No incluido) Datos de ventas
```

> \\\*\\\*Nota:\\\*\\\* Los archivos CSV con datos reales \\\*\\\*no se incluyen\\\*\\\* en el repositorio por confidencialidad. La sección de configuración explica el formato esperado.

\---

## ⚙️ Instalación y Ejecución

### Opción 1 — Local con Python

```bash
# 1. Clona el repositorio
git clone https://github.com/Angel-jl/dashboard\\\_inventario.git
cd dashboard\\\_inventario

# 2. Instala dependencias
pip install -r requirements.txt

# 3. Coloca tus archivos CSV en la carpeta raíz

# 4. Ejecuta la app
streamlit run app.py
```

Abre tu navegador en `http://localhost:8501`

\---

### Opción 2 — Docker (Recomendado)

```bash
# 1. Construye la imagen
docker build -t dashboard-inventario .

# 2. Ejecuta el contenedor
docker run -p 8502:8502 dashboard-inventario
```

Abre tu navegador en `http://localhost:8502`

**Con MinIO en el host:**

```bash
docker run -p 8502:8502 \\\\
  -e MINIO\\\_ENDPOINT\\\_URL=http://host.docker.internal:9000 \\\\
  dashboard-inventario
```

\---

## 📋 Formato de Datos Esperado

### `bd\\\_invt.csv` — Inventario

|Campo|Descripción|
|-|-|
|`Estilo`|Código o nombre del modelo|
|`Marca`|Marca del producto|
|`Inventario Piezas`|Unidades en existencia|
|`Fecha\\\_Ultima\\\_Compra`|Fecha de ingreso del lote (para calcular antigüedad)|
|`Tienda`|Clave o nombre de la tienda|

### `bd\\\_ventas.csv` — Ventas

|Campo|Descripción|
|-|-|
|`Estilo`|Código del modelo (debe coincidir con inventario)|
|`Vtas Mes Pzas`|Piezas vendidas en el período|
|`Mes` / `Año`|Período de la venta|

\---

## 🖼️ Configuración de Imágenes (MinIO)

Las imágenes de producto se sirven desde un servidor **MinIO** (S3 compatible).  
La convención de carpetas en el bucket es:

```
imagenes-{marca}/
└── {ESTILO}/
    └── foto.jpg
```

Ejemplo: `imagenes-hoka/1234ABCD/image\\\_01.jpg`

Si no tienes MinIO configurado, el dashboard muestra un placeholder automáticamente — **la app funciona igual sin imágenes**.

\---

## 🧰 Stack Tecnológico

* [**Streamlit**](https://streamlit.io/) — Interfaz web interactiva
* [**Pandas**](https://pandas.pydata.org/) — Procesamiento de datos
* [**Plotly**](https://plotly.com/) — Visualizaciones interactivas
* [**Boto3**](https://boto3.amazonaws.com/) — Conexión a MinIO/S3
* [**Docker**](https://www.docker.com/) — Contenedorización y despliegue

\---

## 👤 Autor

**Ángel** — Account Manager \& Data Analytics Specialist  
[!\[LinkedIn](https://img.shields.io/badge/LinkedIn-Conectar-0A66C2?style=flat-square&logo=linkedin&logoColor=white)](www.linkedin.com/in/angel-jimenez-28696b255)

\---

## 📄 Licencia

MIT License — Libre para uso personal y comercial con atribución.

