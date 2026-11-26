# Simulador de Triage del IMSS (Modelo de Colas)

Proyecto Final para la materia de **Investigación de Operaciones**.

## Descripción
Este programa modela y simula la atención de urgencias bajo un sistema de **Triage del IMSS** utilizando teoría de colas con prioridad apropiativa y reanudación (**M/M/1/∞/∞/PR**) para dos clases de pacientes:
* **Clase 1 (Rojo):** Reanimación / Nivel 1 (Prioridad máxima).
* **Clase 2 (Naranja):** Emergencia / Nivel 2.

## Características
* Cálculo de métricas teóricas en estado estacionario ($L_q, W_q, L, W, \rho$).
* Simulación de eventos discretos (DES) comparativa contra la teoría.
* Exportación automática de resultados a Excel (`PIA_Colas_IMSS.xlsx`) e interfaz gráfica interactiva.

## Ejecución
1. Asegúrate de tener Python 3 instalado.
2. Ejecuta el script principal (las dependencias necesarias se instalarán automáticamente):
```bash
python pia_colas.py
```
