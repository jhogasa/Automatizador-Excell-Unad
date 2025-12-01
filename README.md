# Automatizador-Excell-Unad

Automatizador-Excell-Unad es una herramienta desarrollada principalmente en Python para automatizar tareas con archivos Excel, pensada en facilitar procesos académicos en la Universidad Nacional Abierta y a Distancia (UNAD).

## Características principales

- **Automatización de Excel:** Procesa, genera y manipula archivos Excel de forma automática.
- **Generación de Reportes Académicos:** Permite crear documentos en formato TeX/LaTeX a partir de datos procesados.
- **Optimización de rendimiento:** Integra componentes en C, C++ y Cython para operaciones intensivas.
- **Interfaz ligera:** Incluye archivos HTML para visualización básica de resultados.
  
## ¿Cómo funciona?

1. **Ingreso de archivos:**  
   El usuario provee uno o varios archivos Excel (.xlsx) con información académica (notas, asistencias, evaluaciones, etc.).

2. **Procesamiento automático:**  
   Python procesa los datos utilizando librerías como `pandas` y `openpyxl`, aplicando las reglas requeridas (por ejemplo: cálculo de promedios, generación de listados, detección de faltantes).

3. **Generación de reportes:**  
   El sistema puede generar reportes en formato Excel, PDF (usando LaTeX), o HTML según la configuración y la necesidad.  
   - Reporte Excel: Se crea un archivo de salida con los resultados procesados.
   - Reporte TeX/PDF: Se transforma la información procesada en Documentos TeX, y luego pueden ser convertidos a PDF.
   - Vista HTML: Se puede visualizar un resumen de resultados en navegador.

4. **Optimización y extensiones:**  
   Para tareas que requieren mayor velocidad, como procesamiento de grandes volúmenes de datos, se emplea módulos en C/C++/Cython que aceleran ciertos procesos.
   
5. **Exportación y respaldo:**  
   Los archivos generados se almacenan en carpetas específicas para consulta o respaldo futuro.

## Instalación

1. Clona el repositorio:
   ```bash
   git clone https://github.com/jhogasa/Automatizador-Excell-Unad.git
   ```
2. Instala las dependencias:
   ```bash
   pip install -r requirements.txt
   ```

## Uso básico

1. Coloca tus archivos Excel en la carpeta `input/`.
2. Ejecuta el script principal:
   ```bash
   python main.py
   ```
3. Los resultados aparecerán en la carpeta `output/` y los reportes en `reports/`.

## Ejemplo de flujo de trabajo

- Input:  
  - `input/registro_notas.xlsx`
- Procesamiento:  
  - Se validan los datos, se calculan medias y estadísticas.
- Output:  
  - `output/resultados.xlsx`
  - `reports/informe_academico.tex` (puede convertirse a PDF)
  - `output/visualizacion.html`

## Estructura de carpetas

```
Automatizador-Excell-Unad/
├── input/        # Archivos Excel de entrada
├── output/       # Excel y HTML resultantes
├── reports/      # Documentos TeX/PDF generados
├── src/          # Código fuente principal en Python
├── extensions/   # Módulos optimizados en C/C++
├── main.py       # Script de inicio (puede variar según estructura)
├── requirements.txt
└── README.md
```

## Contribuir

Las contribuciones son bienvenidas.  
Haz un fork del repositorio y envía tu Pull Request con mejoras, correcciones o nuevas funcionalidades.

## Licencia

Este proyecto está bajo la licencia MIT. Consulta el archivo `LICENSE` para más detalles.

## Autor

Desarrollado por [jhogasa](https://github.com/jhogasa).
Jhon Jairo Gambin Salas

---

¿Tienes dudas, sugerencias o necesitas soporte? Abre una [issue](https://github.com/jhogasa/Automatizador-Excell-Unad/issues).
