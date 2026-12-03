# -*- coding: utf-8 -*-
"""Parte 3: experimento 3 (referidos, 2 generaciones) y consolidado del programa."""
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import json

OUT = "/home/claude/caso_reevalua/04_entregable/Matriz_Experimentos_Reevalua_Victor_Morales.xlsx"
A = json.load(open("/home/claude/scripts/addr_supuestos.json"))
R = json.load(open("/home/claude/scripts/addr_sim.json"))
S  = lambda k: f"Supuestos!$B${A[k]}"
SP = lambda k,col: f"Supuestos!{col}{A[k]}"

ARIAL="Arial"
F_HEAD=PatternFill("solid",fgColor="1F3864"); F_SEC=PatternFill("solid",fgColor="D9E2F3")
F_TOT=PatternFill("solid",fgColor="E2EFDA");  F_KEY=PatternFill("solid",fgColor="FFF2CC")
F_ALERT=PatternFill("solid",fgColor="FCE4D6")
THIN=Side(style="thin",color="BFBFBF"); BOX=Border(left=THIN,right=THIN,top=THIN,bottom=THIN)
MON='"S/ "#,##0.00'; PCT='0.0%'; PCT2='0.00%'; NUM1='#,##0.0'; NUM0='#,##0'; MULT='0.00"x"'

wb=load_workbook(OUT); ws=wb["Simulación"]

def section(row,text):
    ws.cell(row=row,column=1,value=text).font=Font(name=ARIAL,size=11,bold=True,color="1F3864")
    for col in range(1,7):
        ws.cell(row=row,column=col).fill=F_SEC; ws.cell(row=row,column=col).border=BOX
    ws.row_dimensions[row].height=18

def heads(row):
    for i,lab in enumerate(["Concepto","Bajo","Base","Alto","Unidad","Fórmula y nota"],start=1):
        c=ws.cell(row=row,column=i,value=lab)
        c.font=Font(name=ARIAL,size=10,bold=True); c.fill=PatternFill("solid",fgColor="F2F2F2")
        c.border=BOX; c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)

def line(row,key,label,fmaker,unit,note,fmt=NUM1,bold=False,fill=None,indent=0):
    c=ws.cell(row=row,column=1,value=label)
    c.font=Font(name=ARIAL,size=10,bold=bold); c.border=BOX
    c.alignment=Alignment(wrap_text=True,vertical="center",indent=indent)
    for col in ("B","C","D"):
        cell=ws[f"{col}{row}"]; cell.value=fmaker(col)
        cell.font=Font(name=ARIAL,size=10,bold=bold); cell.number_format=fmt
        cell.border=BOX; cell.alignment=Alignment(horizontal="center",vertical="center")
        if fill is not None: cell.fill=fill
    u=ws.cell(row=row,column=5,value=unit); u.font=Font(name=ARIAL,size=9,color="595959")
    u.border=BOX; u.alignment=Alignment(horizontal="center",vertical="center")
    n=ws.cell(row=row,column=6,value=note); n.font=Font(name=ARIAL,size=9,color="595959")
    n.border=BOX; n.alignment=Alignment(wrap_text=True,vertical="center")
    ws.row_dimensions[row].height=26
    R[key]=row

r=50
section(r,"EXPERIMENTO 3 — El comprador trae al siguiente, seguimiento de dos generaciones   (prioridad 3, apuesta)"); r+=1
heads(r); r+=1
line(r,"e3_g0","Compradores de origen (generación 0: experimentos 1 y 2)",
     lambda c:f"={c}{R['e1_incr']}+{c}{R['e2_incr']}", "compradores",
     "= pagos incrementales del experimento 1 + del experimento 2. Este experimento no tiene audiencia propia: se alimenta de los otros dos.", NUM1, fill=F_KEY); r+=1
line(r,"e3_ref","Referidores activos (activan su código)",
     lambda c:f"={c}{R['e3_g0']}*{SP('e3_act',c)}", "referidores",
     "= compradores de origen × % que activa su código", NUM1, indent=1); r+=1
line(r,"e3_invit","Invitaciones enviadas",
     lambda c:f"={c}{R['e3_ref']}*{SP('e3_invit',c)}", "invitaciones",
     "= referidores activos × invitaciones por referidor", NUM1, indent=1); r+=1
line(r,"e3_g1","Primeros pagos de la generación 1",
     lambda c:f"={c}{R['e3_invit']}*{SP('e3_pago',c)}", "pagos",
     "= invitaciones × % de invitaciones que llega a primer pago", NUM1, bold=True, indent=1); r+=1
line(r,"e3_k","FACTOR k  (referidos pagados ÷ compradores de la generación anterior)",
     lambda c:f"=IF({c}{R['e3_g0']}<=0,\"n/a\",{c}{R['e3_g1']}/{c}{R['e3_g0']})", "x",
     "= pagos de generación 1 ÷ compradores de generación 0. Si k ≥ 1 el bucle es autosostenido; por debajo de 1 decae.", MULT, bold=True, fill=F_KEY); r+=1
line(r,"e3_g2pot","Pagos potenciales de la generación 2",
     lambda c:f"=IF(ISTEXT({c}{R['e3_k']}),0,{c}{R['e3_g1']}*{c}{R['e3_k']})", "pagos",
     "= pagos de generación 1 × factor k. Se asume el mismo k para la segunda generación.", NUM1, indent=1); r+=1
line(r,"e3_g2","Pagos de la generación 2 dentro de la ventana de 30 días",
     lambda c:f"={c}{R['e3_g2pot']}*{SP('e3_g2',c)}", "pagos",
     "= generación 2 potencial × % que materializa en la ventana. El rezago de 18 días deja fuera la mayor parte de la G2.", NUM1, indent=1); r+=1
line(r,"e3_dem","Referidos pagados demandados (G1 + G2 en ventana)",
     lambda c:f"={c}{R['e3_g1']}+{c}{R['e3_g2']}", "pagos",
     "= generación 1 + generación 2 dentro de la ventana", NUM1, bold=True); r+=1
line(r,"e3_cvar","Costo variable por referido pagado",
     lambda c:f"={S('comision')}+{S('costo_ops')}", "S/",
     "= comisión por referido + costo de operación por pago. Es el CAC variable del canal, acotado por diseño contractual: solo se paga contra primer pago efectivo.", MON, bold=True, fill=F_KEY); r+=1
line(r,"e3_fin","Referidos financiables con el tope de comisiones",
     lambda c:f"=MIN({c}{R['e3_dem']},{SP('e3_tope',c)}/{c}{R['e3_cvar']})", "pagos",
     "= MÍNIMO entre los referidos demandados y los que alcanza a pagar el tope. Control de caja.", NUM1, bold=True); r+=1
line(r,"e3_nofin","Referidos NO financiados por el tope",
     lambda c:f"={c}{R['e3_dem']}-{c}{R['e3_fin']}", "pagos",
     "= demandados − financiables. Si es mayor que cero, el canal funcionó más de lo que el presupuesto puede pagar.", NUM1, indent=1, fill=F_ALERT); r+=1
line(r,"e3_tramo","Tramo adicional requerido para atender la demanda",
     lambda c:f"={c}{R['e3_nofin']}*{c}{R['e3_cvar']}", "S/",
     "= referidos no financiados × costo variable. Es la cifra que pediría a la gerencia si el piloto sale bien.", MON, bold=True, fill=F_ALERT); r+=1
line(r,"e3_sincamp","Pagos que habrían ocurrido sin campaña",
     lambda c:f"={c}{R['e3_invit']}*{SP('e3_esp',c)}", "pagos",
     "= invitaciones × tasa espontánea del público referido. Casi nula: el referido no tenía relación previa con Reevalúa.", NUM1, indent=1, fill=F_KEY); r+=1
line(r,"e3_incr","PAGOS INCREMENTALES",
     lambda c:f"={c}{R['e3_fin']}-{c}{R['e3_sincamp']}", "pagos",
     "= referidos financiables − pagos sin campaña", NUM1, bold=True, fill=F_TOT); r+=1
line(r,"e3_ccom","Costo de comisiones y operación",
     lambda c:f"={c}{R['e3_fin']}*{c}{R['e3_cvar']}", "S/",
     "= referidos financiables × costo variable por referido", MON, indent=1); r+=1
line(r,"e3_cfijo","Costo fijo de construcción del programa",
     lambda c:f"={SP('e3_fijo',c)}", "S/", "Supuestos. Se paga una vez, no por campaña.", MON, indent=1); r+=1
line(r,"e3_costo","COSTO TOTAL DEL EXPERIMENTO 3",
     lambda c:f"={c}{R['e3_ccom']}+{c}{R['e3_cfijo']}", "S/",
     "= comisiones y operación + costo fijo de construcción", MON, bold=True, fill=F_TOT); r+=1
line(r,"e3_margen","Margen incremental (LTV de margen)",
     lambda c:f"={c}{R['e3_incr']}*{S('ltv')}", "S/", "= pagos incrementales × LTV de margen", MON, indent=1); r+=1
line(r,"e3_ing","Ingreso incremental (2 meses)",
     lambda c:f"={c}{R['e3_incr']}*{S('precio')}*{S('meses')}", "S/", "= pagos incrementales × precio × meses", MON, indent=1); r+=1
line(r,"e3_cac","CAC INCREMENTAL (con costo de construcción)",
     lambda c:f"=IF({c}{R['e3_incr']}<=0,\"n/a\",{c}{R['e3_costo']}/{c}{R['e3_incr']})", "S/",
     "= costo total ÷ pagos incrementales", MON, bold=True, fill=F_TOT); r+=1
line(r,"e3_ratio","LTV / CAC (con costo de construcción)",
     lambda c:f"=IF({c}{R['e3_costo']}<=0,\"n/a\",{c}{R['e3_margen']}/{c}{R['e3_costo']})", "x",
     "= margen incremental ÷ costo total", MULT, bold=True, fill=F_TOT); r+=1
line(r,"e3_cacv","CAC variable (solo comisión y operación)",
     lambda c:f"=IF({c}{R['e3_incr']}<=0,\"n/a\",{c}{R['e3_ccom']}/{c}{R['e3_incr']})", "S/",
     "= comisiones y operación ÷ pagos incrementales. Es el CAC con el que escalaría el canal una vez construido.", MON, bold=True, fill=F_KEY); r+=1
line(r,"e3_ratiov","LTV / CAC variable",
     lambda c:f"=IF({c}{R['e3_ccom']}<=0,\"n/a\",{c}{R['e3_margen']}/{c}{R['e3_ccom']})", "x",
     "Lectura del canal en régimen, ya construido el programa.", MULT, bold=True, fill=F_KEY); r+=1
line(r,"e3_mda","MARGEN DESPUÉS DE ADQUISICIÓN",
     lambda c:f"={c}{R['e3_margen']}-{c}{R['e3_costo']}", "S/",
     "= margen incremental − costo total", MON, bold=True, fill=F_TOT); r+=1
line(r,"e3_comax","COMISIÓN MÁXIMA ADMISIBLE para alcanzar el umbral de escalamiento",
     lambda c:f"={S('ltv')}/{S('u_esc')}-{S('costo_ops')}", "S/",
     "= (LTV ÷ umbral LTV/CAC) − costo de operación. HALLAZGO CENTRAL DEL CASO: con LTV de 2 meses el techo de comisión es S/ 14, y el perfil referidor simulado declaró que S/ 10 no le mueve un dedo y pidió S/ 25 a S/ 30. El canal de referidos no es un problema de adquisición: es un problema de retención.", MON, bold=True, fill=F_ALERT); r+=1
line(r,"e3_mesesnec","Meses de retención necesarios para pagar una comisión de S/ 30",
     lambda c:f"=({S('u_esc')}*(30+{S('costo_ops')}))/{S('margen')}", "meses",
     "= (umbral × (comisión deseada + operación)) ÷ margen mensual. Con 4 meses de retención el LTV llega a S/ 48 y la comisión de S/ 30 que pidió el referidor se vuelve viable.", NUM1, bold=True, fill=F_ALERT); r+=1
line(r,"e3_ver","Veredicto automático (sobre el LTV/CAC variable)",
     lambda c:f'=IF(ISTEXT({c}{R["e3_ratiov"]}),"SIN LECTURA",IF({c}{R["e3_ratiov"]}>={S("u_esc")},"ESCALAR",IF({c}{R["e3_ratiov"]}>={S("u_aju")},"AJUSTAR","PARAR")))', "",
     "Se juzga por el CAC variable porque el costo de construcción es irrepetible.", "General", bold=True); r+=1

# ------------- CONSOLIDADO -------------
r+=1
section(r,"CONSOLIDADO DEL PROGRAMA — los tres experimentos juntos contra el presupuesto de S/ 4.000"); r+=1
heads(r); r+=1
line(r,"t_incr","PAGOS INCREMENTALES TOTALES",
     lambda c:f"={c}{R['e1_incr']}+{c}{R['e2_incr']}+{c}{R['e3_incr']}", "pagos",
     "= suma de los pagos incrementales de los tres experimentos", NUM1, bold=True, fill=F_TOT); r+=1
line(r,"t_costo","Costo total asignado a los tres experimentos",
     lambda c:f"={c}{R['e1_costo']}+{c}{R['e2_costo30']}+{c}{R['e3_costo']}", "S/",
     "= costo del exp. 1 + costo a 30 días del exp. 2 + costo del exp. 3", MON, bold=True, fill=F_TOT); r+=1
line(r,"t_instr","Saldo del presupuesto asignable: instrumentación y medición",
     lambda c:f"={S('asignable')}-{c}{R['t_costo']}", "S/",
     "= presupuesto asignable − costo de los tres experimentos. Se destina al tablero de medición y a una sonda pequeña de CPL en medio pagado, cuyo único fin es medir el costo real por lead de Reevalúa, no escalar.", MON, indent=1); r+=1
line(r,"t_comp","Presupuesto comprometido (experimentos + instrumentación + reserva)",
     lambda c:f"={c}{R['t_costo']}+MAX(0,{c}{R['t_instr']})+{S('reserva')}", "S/",
     "= costo de experimentos + saldo de instrumentación + reserva", MON, bold=True); r+=1
line(r,"t_chk","¿CIERRA DENTRO DEL PRESUPUESTO DE S/ 4.000?",
     lambda c:f'=IF({c}{R["t_costo"]}>{S("asignable")},"NO — excede el asignable en "&TEXT({c}{R["t_costo"]}-{S("asignable")},"S/ #,##0")&"; usar reserva o recortar alcance","SÍ")', "",
     "Chequeo automático. Si cambias un parámetro y el plan se pasa del presupuesto, esta celda lo avisa.", "General", bold=True, fill=F_ALERT); r+=1
line(r,"t_cac","CAC MEZCLADO DEL PROGRAMA",
     lambda c:f"=IF({c}{R['t_incr']}<=0,\"n/a\",{c}{R['t_costo']}/{c}{R['t_incr']})", "S/",
     "= costo total ÷ pagos incrementales totales", MON, bold=True, fill=F_TOT); r+=1
line(r,"t_ing","Ingreso incremental total (2 meses)",
     lambda c:f"={c}{R['t_incr']}*{S('precio')}*{S('meses')}", "S/", "= pagos incrementales totales × precio × meses", MON); r+=1
line(r,"t_margen","Margen incremental total (LTV de margen)",
     lambda c:f"={c}{R['t_incr']}*{S('ltv')}", "S/", "= pagos incrementales totales × LTV de margen", MON); r+=1
line(r,"t_ratio","LTV / CAC DEL PROGRAMA",
     lambda c:f"=IF({c}{R['t_costo']}<=0,\"n/a\",{c}{R['t_margen']}/{c}{R['t_costo']})", "x",
     "= margen incremental total ÷ costo total", MULT, bold=True, fill=F_TOT); r+=1
line(r,"t_mda","MARGEN DESPUÉS DE ADQUISICIÓN DEL PROGRAMA",
     lambda c:f"={c}{R['t_margen']}-{c}{R['t_costo']}", "S/",
     "= margen incremental total − costo total. Con LTV de 2 meses el programa de 30 días apenas empata: es el resultado que sustenta la recomendación de trabajar retención en paralelo.", MON, bold=True, fill=F_TOT); r+=1
line(r,"t_mesesnec","Meses de retención necesarios para que el programa alcance el umbral",
     lambda c:f"=IF(ISTEXT({c}{R['t_cac']}),\"n/a\",({S('u_esc')}*{c}{R['t_cac']})/{S('margen')})", "meses",
     "= (umbral LTV/CAC × CAC mezclado) ÷ margen mensual. Si el resultado supera los 2 meses que fija el caso, el programa necesita retención adicional para pagarse.", NUM1, bold=True, fill=F_ALERT); r+=1
line(r,"t_ver","VEREDICTO DEL PROGRAMA",
     lambda c:f'=IF(ISTEXT({c}{R["t_ratio"]}),"SIN LECTURA",IF({c}{R["t_ratio"]}>={S("u_esc")},"ESCALAR EL PROGRAMA",IF({c}{R["t_ratio"]}>={S("u_aju")},"AJUSTAR LA MEZCLA","REDISEÑAR")))', "",
     "Veredicto agregado de los tres experimentos.", "General", bold=True, fill=F_TOT); r+=1

ws.freeze_panes="A6"
wb.save(OUT)
json.dump(R, open("/home/claude/scripts/addr_sim.json","w"), indent=1)
print(f"Simulacion completa. Ultima fila: {r-1}")
