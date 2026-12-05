@echo off
REM Abre el programa con la planilla de PRUEBA (pruebas/planilla_distribuidora.xlsx).
REM No toca la planilla real (datos/) ni los PDF reales (salida/).
REM Si la planilla no existe, primero ejecute: python -m herramientas.crear_planilla_prueba
start "" "%~dp0..\.venv\Scripts\pythonw.exe" "%~dp0app.py" "%~dp0pruebas\planilla_distribuidora.xlsx"
