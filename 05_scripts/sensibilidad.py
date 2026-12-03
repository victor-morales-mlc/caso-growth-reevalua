# -*- coding: utf-8 -*-
import json, shutil, subprocess, os
from openpyxl import load_workbook
BASE="/home/claude/caso_reevalua/04_entregable/Matriz_Experimentos_Reevalua_Victor_Morales.xlsx"
RECALC="/root/.claude/skills/synced/1ba6abf0-d529-48ba-936e-ab06c0b70ff2_a08e22cd-9836-4682-8681-020252b2a7ef/xlsx/scripts/recalc.py"
A=json.load(open("/home/claude/scripts/addr_supuestos.json")); R=json.load(open("/home/claude/scripts/addr_sim.json"))
SALIDAS=[("e1_cac","C","CAC del EXP-01"),("e1_ratio","C","LTV/CAC del EXP-01"),
         ("e1_incr","C","Pagos incrementales EXP-01"),("t_incr","C","Pagos incrementales del programa"),
         ("g_cac","C","CAC mezclado en régimen"),("g_ratio","C","LTV/CAC en régimen"),
         ("g_meses","C","Meses de retención necesarios"),("g_ver","C","Veredicto en régimen"),
         ("e3_comax","C","Comisión máxima admisible")]
def medir(path):
    wb=load_workbook(path,data_only=True); ws=wb["Simulación"]; out={}
    for k,c,lab in SALIDAS:
        v=ws[f"{c}{R[k]}"].value
        out[lab]=round(v,2) if isinstance(v,float) else v
    return out
def escenario(nombre,cambios):
    tmp=f"/tmp/sens_{nombre}.xlsx"; shutil.copy(BASE,tmp)
    wb=load_workbook(tmp); ws=wb["Supuestos"]
    for key,col,val in cambios: ws[f"{col}{A[key]}"]=val
    wb.save(tmp)
    res=subprocess.run(["python3",RECALC,tmp,"90"],capture_output=True,text=True)
    assert '"status": "success"' in res.stdout, res.stdout[:400]
    return medir(tmp)

ref=medir(BASE)
pruebas=[
 ("msg025","Costo por mensaje de WhatsApp: S/ 0,12 → S/ 0,25 (si la plantilla se clasificara como marketing y no como utilidad)",
  [("costo_msg","B",0.25)]),
 ("base2000","Base libre contactable: 4.500 → 2.000 usuarios (si la base real fuera mucho menor)",
  [("e1_base","B",2000),("e1_base","C",2000),("e1_base","D",2000)]),
 ("meses3","Meses pagados por comprador: 2 → 3 (retención un mes mayor)",
  [("meses","B",3)]),
]
print("="*118)
print(f"{'Indicador':<36}{'BASE':>13}"+"".join(f"{n:>23}" for n,_,_ in pruebas))
print("="*118)
resultados={n:escenario(n,c) for n,_,c in pruebas}
for k,c,lab in SALIDAS:
    fila=f"{lab:<36}{str(ref[lab]):>13}"
    for n,_,_ in pruebas: fila+=f"{str(resultados[n][lab]):>23}"
    print(fila)
json.dump({"referencia":ref,"pruebas":{n:{"desc":d,"res":resultados[n]} for n,d,_ in pruebas}},
          open("/home/claude/scripts/sensibilidad.json","w"),indent=1,ensure_ascii=False)
