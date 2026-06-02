# Simulador de Dilución – Taladros Largos Simba S7D

[![Streamlit App](https://static.streamlit.io/badges/streamlit_badge_black_white.svg)](https://tu-app-url.streamlit.app) <!-- Reemplaza con tu URL cuando esté desplegada -->

Aplicación interactiva para la **evaluación técnica y económica** de la perforación radial con taladros largos en yacimientos tipo manto. Integra modelos determinísticos, simulación Monte Carlo, análisis de sensibilidad, transformación Box‑Cox y pruebas no paramétricas (Mann‑Whitney), generando reportes ejecutivos y técnicos en PDF y Excel.

---

## 📌 Características principales

- **Parámetros configurables** – Geometría del sistema, propiedades geomecánicas (GSI, RQD, RMR, σ_ci, etc.), explosivos y voladura, dilución base.
- **Modelos determinísticos** implementados:
  - Geometría del taladro (Pitágoras, proyección efectiva)
  - Desviación de taladros (Holmberg, 1982)
  - Esfuerzos en el collar (Kirsch, 1898)
  - Criterio de falla del macizo (Hoek‑Brown, 2002)
  - Estabilidad de paredes (Mathews‑Potvin, 1981‑1988)
  - Dilución estructural (Laubscher, 1990)
  - Fragmentación (Kuz‑Ram, Cunningham, 1987)
- **Simulación Monte Carlo** (10 000+ iteraciones) con variables estocásticas (GSI, RQD, σ_ci, etc.).
- **Visualizaciones**:
  - Histogramas + curva CDF para dilución, fragmentación, estabilidad y desviación.
  - Diagrama de tornado (correlaciones de Pearson).
  - Diagramas de dispersión (GSI vs dilución, σ_ci vs x50).
  - Geometría polar del taladro.
  - Matriz de riesgos combinados.
- **Estadísticas avanzadas**:
  - Transformación Box‑Cox (percentiles robustos P5, P50, P90, P95).
  - Probabilidad de exceder un umbral crítico (ej. 15% dilución).
  - Prueba U de Mann‑Whitney para comparar zona sana vs zona de falla.
- **Reportes exportables**:
  - **PDF Gerencial** – Lenguaje ejecutivo, colores de riesgo, gráficos integrados.
  - **PDF Técnico** – Todas las fórmulas, tablas intermedias, estadísticas completas, muestra de simulaciones.
  - **Excel** – 5 hojas: datos de entrada, interpretaciones, cálculos detallados, estadísticas MC + Box‑Cox, muestra de 500 iteraciones.

---

## 🛠️ Requisitos previos

- Python **3.9 o superior** (recomendado 3.10 – 3.12)
- Gestor de paquetes `pip`
- (Opcional) Para generación de PDFs en local: instalar **GTK3 Runtime** en Windows (ver abajo)

---

## 🚀 Instalación local

### 1. Clonar el repositorio
```bash
git clone https://github.com/tuusuario/tu-repositorio.git
cd tu-repositorio