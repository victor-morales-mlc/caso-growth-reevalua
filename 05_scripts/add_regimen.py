# -*- coding: utf-8 -*-
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import json
OUT="/home/claude/caso_reevalua/04_entregable/Matriz_Experimentos_Reevalua_Victor_Morales.xlsx"
A=json.load(open("/home/claude/scripts/addr_supuestos.json")); R=json.load(open("/home/claude/scripts/addr_sim.json"))
S=lambda k:f"Supuestos!$B${A[k]}"
ARIAL="Arial"; F_TOT=PatternFill("solid",fgColor="E2EFDA"); F_KEY=PatternFill("solid",fgColor="FFF2CC")
THIN=Side(style="thin",color="BFBFBF"); BOX=Border(left=THIN,right=THIN,top=THIN,bottom=THIN)
MON='"S/ "#,##0.00'; MULT='0.00"x"'; NUM1='#,##0.0'
wb=load_workbook(OUT); ws=wb["Simulación"]

def line(row,key,label,fmaker,unit,note,fmt=NUM1,bold=True,fill=F_KEY):
    c=ws.cell(row=row,column=1,value=label); c.font=Font(name=ARIAL,size=10,bold=bold)
    c.border=BOX; c.alignment=Alignment(wrap_text=True,vertical="center")
    for col in ("B","C","D"):
        cell=ws[f"{col}{row}"]; cell.value=fmaker(col)
        cell.font=Font(name=ARIAL,size=10,bold=bold); cell.number_format=fmt
        cell.border=BOX; cell.alignment=Alignment(horizontal="center",vertical="center"); cell.fill=fill
    u=ws.cell(row=row,column=5,value=unit); u.font=Font(name=ARIAL,size=9,color="595959"); u.border=BOX
    u.alignment=Alignment(horizontal="center",vertical="center")
    n=ws.cell(row=row,column=6,value=note); n.font=Font(name=ARIAL,size=9,color="595959")
    n.border=BOX; n.alignment=Alignment(wrap_text=True,vertical="center")
    ws.row_dimensions[row].height=30; R[key]=row

r=95
ws.cell(row=r,column=1,value="LECTURA EN RÉGIMEN — excluyendo los costos que se pagan una sola vez").font=Font(name=ARIAL,size=11,bold=True,color="1F3864")
for col in range(1,7):
    ws.cell(row=r,column=col).fill=PatternFill("solid",fgColor="D9E2F3"); ws.cell(row=r,column=col).border=BOX
r+=1
ws.cell(row=r,column=1,value="El costo de firmar un convenio y el de construir el programa de referidos se pagan una vez y sirven para muchos meses. Cargarlos íntegros a los 30 días subestima los canales. Esta es la lectura del programa ya en marcha.")
ws.cell(row=r,column=1).font=Font(name=ARIAL,size=9,italic=True,color="595959")
ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=6); ws.row_dimensions[r].height=26
r+=1
line(r,"g_costo","Costo del programa en régimen",
     lambda c:f"={c}{R['e1_costo']}+{c}{R['e2_costoam']}+{c}{R['e3_ccom']}","S/",
     "Cálculo:  = costo del exp. 1 + costo mensual amortizado del exp. 2 + comisiones y operación del exp. 3. Excluye la firma del convenio y la construcción del programa de referidos.",MON); r+=1
line(r,"g_cac","CAC MEZCLADO EN RÉGIMEN",
     lambda c:f"=IF({c}{R['t_incr']}<=0,\"n/a\",{c}{R['g_costo']}/{c}{R['t_incr']})","S/",
     "Cálculo:  = costo en régimen ÷ pagos incrementales totales",MON); r+=1
line(r,"g_ratio","LTV / CAC EN RÉGIMEN",
     lambda c:f"=IF({c}{R['g_costo']}<=0,\"n/a\",{c}{R['t_margen']}/{c}{R['g_costo']})","x",
     "Cálculo:  = margen incremental total ÷ costo en régimen. CONCLUSIÓN DEL CASO: en régimen el programa supera el umbral de 1,5x. Lo que vuelve negativo el mes 1 son los costos de arranque, no la economía de los canales.",MULT); r+=1
line(r,"g_mda","MARGEN DESPUÉS DE ADQUISICIÓN EN RÉGIMEN",
     lambda c:f"={c}{R['t_margen']}-{c}{R['g_costo']}","S/",
     "Cálculo:  = margen incremental total − costo en régimen",MON,fill=F_TOT); r+=1
line(r,"g_meses","Meses de retención necesarios en régimen",
     lambda c:f"=IF(ISTEXT({c}{R['g_cac']}),\"n/a\",({S('u_esc')}*{c}{R['g_cac']})/{S('margen')})","meses",
     "Cálculo:  = (umbral × CAC en régimen) ÷ margen mensual. Si queda por debajo de los 2 meses que fija el caso, el programa se paga con la retención ya supuesta.",NUM1); r+=1
line(r,"g_ver","VEREDICTO EN RÉGIMEN",
     lambda c:f'=IF(ISTEXT({c}{R["g_ratio"]}),"SIN LECTURA",IF({c}{R["g_ratio"]}>={S("u_esc")},"ESCALAR EL PROGRAMA",IF({c}{R["g_ratio"]}>={S("u_aju")},"AJUSTAR LA MEZCLA","REDISEÑAR")))',"",
     "Veredicto del programa en marcha. Es la lectura con la que pediría el siguiente tramo de presupuesto.","General",fill=F_TOT); r+=1

wb.save(OUT); json.dump(R,open("/home/claude/scripts/addr_sim.json","w"),indent=1)
print("Regimen agregado hasta fila",r-1)
