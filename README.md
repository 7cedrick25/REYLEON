# Sistema de Registro de Consumo y Entregas - Streamlit

Este sistema permite registrar, visualizar y gestionar datos de consumo y entregas de materiales en mina. Incluye roles de usuario, exportación a Excel, control de stock y una interfaz visual amigable.

## Características principales

- Registro de consumo diario con recursos utilizados.
- Registro de entregas y stock inicial.
- Interfaz amigable con Streamlit.
- Exportación de registros a Excel con stock calculado.
- Control de usuarios (registro, login, cambio de contraseñas).
- Panel de administración con control de datos.

## Estructura de Archivos

- `app_consumo_modificado.py`: Código principal de la aplicación Streamlit.
- `registro_consumo.xlsx`: Archivo donde se almacenan los registros.
- `usuarios.json`: Archivo donde se almacenan los usuarios.
- `requirements.txt`: Dependencias del proyecto.

## Uso

1. Instala las dependencias:
    ```bash
    pip install -r requirements.txt
    ```

2. Ejecuta la aplicación:
    ```bash
    streamlit run app_consumo_modificado.py
    ```

3. Accede desde tu navegador en `http://localhost:8501`.

## Requisitos

- Python 3.8 o superior.
- Navegador web moderno.

## Autor

Desarrollado para gestionar eficientemente el consumo de materiales en entornos mineros.