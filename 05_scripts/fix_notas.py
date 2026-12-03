# -*- coding: utf-8 -*-
from openpyxl import load_workbook
OUT="/home/claude/caso_reevalua/04_entregable/Matriz_Experimentos_Reevalua_Victor_Morales.xlsx"
wb=load_workbook(OUT)
fixed=0
for name in wb.sheetnames:
    ws=wb[name]
    for row in ws.iter_rows(min_col=6, max_col=6):
        for cell in row:
            if isinstance(cell.value,str) and cell.value.startswith("="):
                cell.value = "Cálculo:  " + cell.value
                fixed+=1
# arreglar el formato de TEXT() en el chequeo de presupuesto: "/" es separador de fecha en codigos de formato
ws=wb["Simulación"]
for row in ws.iter_rows(min_col=2,max_col=4):
    for cell in row:
        if isinstance(cell.value,str) and 'TEXT(' in cell.value and 'S/ #,##0' in cell.value:
            cell.value = cell.value.replace('TEXT(', 'XTEXTX(').replace('"S/ #,##0"','"#,##0"').replace('XTEXTX(','"S/ "&TEXT(')
            print(f"  {cell.coordinate}: {cell.value[:150]}")
wb.save(OUT)
print(f"Notas corregidas: {fixed}")
