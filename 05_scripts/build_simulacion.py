# -*- coding: utf-8 -*-
"""Parte 2: hoja Simulacion con los tres escenarios y formulas a la vista."""
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import json

OUT = "/home/claude/caso_reevalua/04_entregable/Matriz_Experimentos_Reevalua_Victor_Morales.xlsx"
A = json.load(open("/home/claude/scripts/addr_supuestos.json"))
S = lambda k: f"Supuestos!$B${A[k]}"          # parametro global (absoluto)
SP = lambda k, col: f"Supuestos!{col}{A[k]}"  # parametro por escenario

ARIAL = "Arial"
F_HEAD = PatternFill("solid", fgColor="1F3864")
F_SEC  = PatternFill("solid", fgColor="D9E2F3")
F_TOT  = PatternFill("solid", fgColor="E2EFDA")
F_KEY  = PatternFill("solid", fgColor="FFF2CC")
F_ALERT= PatternFill("solid", fgColor="FCE4D6")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MON = '"S/ "#,##0.00'; MON0='"S/ "#,##0'; PCT='0.0%'; PCT2='0.00%'
NUM1='#,##0.0'; NUM0='#,##0'; MULT='0.00"x"'

wb = load_workbook(OUT)
ws = wb.create_sheet("Simulación")
ws.column_dimensions['A'].width = 62
for c in "BCD": ws.column_dimensions[c].width = 15
ws.column_dimensions['E'].width = 10
ws.column_dimensions['F'].width = 78
ws.sheet_view.showGridLines = False

R = {}  # nombre -> fila

def title(row, text):
    ws.cell(row=row, column=1, value=text).font = Font(name=ARIAL, size=14, bold=True, color="FFFFFF")
    for col in range(1,7): ws.cell(row=row, column=col).fill = F_HEAD
    ws.row_dimensions[row].height = 22

def section(row, text):
    ws.cell(row=row, column=1, value=text).font = Font(name=ARIAL, size=11, bold=True, color="1F3864")
    for col in range(1,7):
        ws.cell(row=row, column=col).fill = F_SEC; ws.cell(row=row, column=col).border = BOX
    ws.row_dimensions[row].height = 18

def heads(row):
    for i,lab in enumerate(["Concepto","Bajo","Base","Alto","Unidad","Fórmula y nota"], start=1):
        c = ws.cell(row=row, column=i, value=lab)
        c.font = Font(name=ARIAL, size=10, bold=True)
        c.fill = PatternFill("solid", fgColor="F2F2F2"); c.border = BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

def line(row, key, label, fmaker, unit, note, fmt=NUM1, bold=False, fill=None, indent=0):
    c = ws.cell(row=row, column=1, value=label)
    c.font = Font(name=ARIAL, size=10, bold=bold); c.border = BOX
    c.alignment = Alignment(wrap_text=True, vertical="center", indent=indent)
    for col in ("B","C","D"):
        cell = ws[f"{col}{row}"]
        cell.value = fmaker(col)
        cell.font = Font(name=ARIAL, size=10, bold=bold)
        cell.number_format = fmt; cell.border = BOX
        cell.alignment = Alignment(horizontal="center", vertical="center")
        if fill is not None: cell.fill = fill
    u = ws.cell(row=row, column=5, value=unit)
    u.font = Font(name=ARIAL, size=9, color="595959"); u.border = BOX
    u.alignment = Alignment(horizontal="center", vertical="center")
    n = ws.cell(row=row, column=6, value=note)
    n.font = Font(name=ARIAL, size=9, color="595959"); n.border = BOX
    n.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[row].height = 26
    R[key] = row

r = 1
title(r, "SIMULACIÓN — escenario bajo, base y alto por experimento")
r += 1
ws.cell(row=r, column=1, value="Todas las celdas de esta hoja son fórmulas que leen la hoja Supuestos. No hay números escritos a mano. El escenario Bajo lee la columna B de Supuestos, Base la columna C y Alto la columna D.")
ws.cell(row=r, column=1).font = Font(name=ARIAL, size=9, italic=True, color="595959")
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6); ws.row_dimensions[r].height = 26

# ---------------- EXPERIMENTO 1 ----------------
r = 4
section(r, "EXPERIMENTO 1 — Reactivación de base libre por WhatsApp   (prioridad 1)"); r += 1
heads(r); r += 1
line(r,"e1_alcance","Alcance: base libre contactable", lambda c:f"={SP('e1_base',c)}", "usuarios", "Supuestos, alcance del experimento.", NUM0); r+=1
line(r,"e1_trat","Usuarios en tratamiento (reciben mensaje)", lambda c:f"={c}{R['e1_alcance']}*(1-{SP('e1_hold',c)})", "usuarios", "= alcance × (1 − % holdout)", NUM0, indent=1); r+=1
line(r,"e1_ctrl","Usuarios en control (holdout, sin contacto)", lambda c:f"={c}{R['e1_alcance']}*{SP('e1_hold',c)}", "usuarios", "= alcance × % holdout. Este grupo es el que mide la conversión espontánea.", NUM0, indent=1); r+=1
line(r,"e1_envios","Mensajes enviados", lambda c:f"={c}{R['e1_trat']}*{SP('e1_msgs',c)}", "mensajes", "= usuarios tratados × mensajes por usuario", NUM0, indent=1); r+=1
line(r,"e1_cmsg","Costo de mensajería", lambda c:f"={c}{R['e1_envios']}*{S('costo_msg')}", "S/", "= mensajes enviados × costo por mensaje", MON, indent=1); r+=1
line(r,"e1_cfijo","Costo fijo de creativo y plantillas", lambda c:f"={SP('e1_fijo',c)}", "S/", "Supuestos.", MON, indent=1); r+=1
line(r,"e1_costo","COSTO TOTAL DEL EXPERIMENTO 1", lambda c:f"={c}{R['e1_cmsg']}+{c}{R['e1_cfijo']}", "S/", "= costo de mensajería + costo fijo", MON, bold=True, fill=F_TOT); r+=1
line(r,"e1_resp","Respuestas al CTA", lambda c:f"={c}{R['e1_trat']}*{SP('e1_resp',c)}", "respuestas", "= usuarios tratados × tasa de respuesta", NUM1, indent=1); r+=1
line(r,"e1_bruto","Primeros pagos en el grupo tratado (bruto)", lambda c:f"={c}{R['e1_resp']}*{SP('e1_pago',c)}", "pagos", "= respuestas × % que llega a primer pago", NUM1, indent=1); r+=1
line(r,"e1_obsctrl","Pagos observados en el control (mide la tasa espontánea)", lambda c:f"={c}{R['e1_ctrl']}*{SP('e1_esp',c)}", "pagos", "= usuarios en control × tasa espontánea. En el piloto este número se OBSERVA; aquí se proyecta con el supuesto S3.", NUM1, indent=1); r+=1
line(r,"e1_sincamp","Pagos que habrían ocurrido sin campaña, en el grupo tratado", lambda c:f"={c}{R['e1_trat']}*{SP('e1_esp',c)}", "pagos", "= usuarios tratados × tasa espontánea. Es el descuento de incrementalidad: la tasa se toma del control y se aplica al tratamiento.", NUM1, indent=1, fill=F_KEY); r+=1
line(r,"e1_incr","PAGOS INCREMENTALES", lambda c:f"={c}{R['e1_bruto']}-{c}{R['e1_sincamp']}", "pagos", "= pagos brutos − pagos que habrían ocurrido sin campaña", NUM1, bold=True, fill=F_TOT); r+=1
line(r,"e1_tasaneta","Tasa neta de conversión sobre el tratamiento", lambda c:f"=IF({c}{R['e1_trat']}<=0,\"n/a\",{c}{R['e1_incr']}/{c}{R['e1_trat']})", "%", "= pagos incrementales ÷ usuarios tratados", PCT2, indent=1); r+=1
line(r,"e1_ing","Ingreso incremental (2 meses)", lambda c:f"={c}{R['e1_incr']}*{S('precio')}*{S('meses')}", "S/", "= pagos incrementales × precio × meses pagados", MON, indent=1); r+=1
line(r,"e1_margen","Margen incremental (LTV de margen)", lambda c:f"={c}{R['e1_incr']}*{S('ltv')}", "S/", "= pagos incrementales × LTV de margen", MON, indent=1); r+=1
line(r,"e1_cac","CAC INCREMENTAL", lambda c:f"=IF({c}{R['e1_incr']}<=0,\"n/a\",{c}{R['e1_costo']}/{c}{R['e1_incr']})", "S/", "= costo total ÷ pagos incrementales. Se divide por los INCREMENTALES, no por los brutos.", MON, bold=True, fill=F_TOT); r+=1
line(r,"e1_ratio","LTV / CAC", lambda c:f"=IF({c}{R['e1_costo']}<=0,\"n/a\",{c}{R['e1_margen']}/{c}{R['e1_costo']})", "x", "= margen incremental ÷ costo total (equivale a LTV ÷ CAC)", MULT, bold=True, fill=F_TOT); r+=1
line(r,"e1_mda","MARGEN DESPUÉS DE ADQUISICIÓN", lambda c:f"={c}{R['e1_margen']}-{c}{R['e1_costo']}", "S/", "= margen incremental − costo total del experimento", MON, bold=True, fill=F_TOT); r+=1
line(r,"e1_ver","Veredicto automático", lambda c:f'=IF(ISTEXT({c}{R["e1_ratio"]}),"SIN LECTURA",IF({c}{R["e1_ratio"]}>={S("u_esc")},"ESCALAR",IF({c}{R["e1_ratio"]}>={S("u_aju")},"AJUSTAR","PARAR")))', "", "Compara el LTV/CAC contra los umbrales de la hoja Supuestos.", "General", bold=True); r+=1

# ---------------- EXPERIMENTO 2 ----------------
r += 1
section(r, "EXPERIMENTO 2 — Alianza con empleadores, la empresa avala pero no inscribe   (prioridad 2)"); r += 1
heads(r); r += 1
line(r,"e2_emp","Empresas con convenio firmado", lambda c:f"={SP('e2_emp',c)}", "empresas", "Supuestos. Es el riesgo de cronograma del experimento.", NUM0); r+=1
line(r,"e2_colab","Colaboradores alcanzados por empresa", lambda c:f"={SP('e2_colab',c)}", "personas", "Supuestos.", NUM0, indent=1); r+=1
line(r,"e2_alcance","Alcance total", lambda c:f"={c}{R['e2_emp']}*{c}{R['e2_colab']}", "personas", "= empresas × colaboradores por empresa", NUM0); r+=1
line(r,"e2_act","Activaciones por palabra clave", lambda c:f"={c}{R['e2_alcance']}*{SP('e2_act',c)}", "activaciones", "= alcance × % que activa. La activación es anónima para el empleador.", NUM1, indent=1); r+=1
line(r,"e2_bruto","Primeros pagos (bruto)", lambda c:f"={c}{R['e2_act']}*{SP('e2_pago',c)}", "pagos", "= activaciones × % que llega a primer pago", NUM1, indent=1); r+=1
line(r,"e2_sincamp","Pagos que habrían ocurrido sin campaña", lambda c:f"={c}{R['e2_alcance']}*{SP('e2_esp',c)}", "pagos", "= alcance × tasa espontánea del público no solicitante.", NUM1, indent=1, fill=F_KEY); r+=1
line(r,"e2_incr","PAGOS INCREMENTALES", lambda c:f"={c}{R['e2_bruto']}-{c}{R['e2_sincamp']}", "pagos", "= pagos brutos − pagos sin campaña", NUM1, bold=True, fill=F_TOT); r+=1
line(r,"e2_cfijo","Costo fijo de los convenios", lambda c:f"={c}{R['e2_emp']}*{SP('e2_fijo',c)}", "S/", "= empresas × costo fijo por convenio", MON, indent=1); r+=1
line(r,"e2_cmes","Costo del mes sin costo otorgado", lambda c:f"={c}{R['e2_bruto']}*{S('costo_mesgratis')}", "S/", "= pagos brutos × margen no cobrado del primer mes. Decisión de modelo: el mes regalado es un costo de adquisición.", MON, indent=1, fill=F_KEY); r+=1
line(r,"e2_costo30","COSTO TOTAL A 30 DÍAS", lambda c:f"={c}{R['e2_cfijo']}+{c}{R['e2_cmes']}", "S/", "= costo fijo de convenios + costo del mes sin costo", MON, bold=True, fill=F_TOT); r+=1
line(r,"e2_camort","Costo fijo amortizado por mes", lambda c:f"={c}{R['e2_cfijo']}/{SP('e2_vida',c)}", "S/", "= costo fijo ÷ meses de vida útil del convenio. El convenio es un activo reutilizable.", MON, indent=1); r+=1
line(r,"e2_costoam","Costo mensual amortizado", lambda c:f"={c}{R['e2_camort']}+{c}{R['e2_cmes']}", "S/", "= costo fijo amortizado + costo del mes sin costo", MON, indent=1); r+=1
line(r,"e2_margen","Margen incremental (LTV de margen)", lambda c:f"={c}{R['e2_incr']}*{S('ltv')}", "S/", "= pagos incrementales × LTV de margen", MON, indent=1); r+=1
line(r,"e2_ing","Ingreso incremental (2 meses)", lambda c:f"={c}{R['e2_incr']}*{S('precio')}*{S('meses')}", "S/", "= pagos incrementales × precio × meses", MON, indent=1); r+=1
line(r,"e2_cac30","CAC INCREMENTAL a 30 días", lambda c:f"=IF({c}{R['e2_incr']}<=0,\"n/a\",{c}{R['e2_costo30']}/{c}{R['e2_incr']})", "S/", "= costo total a 30 días ÷ pagos incrementales", MON, bold=True, fill=F_TOT); r+=1
line(r,"e2_ratio30","LTV / CAC a 30 días", lambda c:f"=IF({c}{R['e2_costo30']}<=0,\"n/a\",{c}{R['e2_margen']}/{c}{R['e2_costo30']})", "x", "= margen incremental ÷ costo a 30 días", MULT, bold=True, fill=F_TOT); r+=1
line(r,"e2_cacam","CAC amortizado sobre la vida del convenio", lambda c:f"=IF({c}{R['e2_incr']}<=0,\"n/a\",{c}{R['e2_costoam']}/{c}{R['e2_incr']})", "S/", "= costo mensual amortizado ÷ pagos incrementales del mes", MON, bold=True, fill=F_KEY); r+=1
line(r,"e2_ratioam","LTV / CAC amortizado", lambda c:f"=IF({c}{R['e2_costoam']}<=0,\"n/a\",{c}{R['e2_margen']}/{c}{R['e2_costoam']})", "x", "Esta es la lectura correcta del canal: el convenio se firma una vez y sigue produciendo.", MULT, bold=True, fill=F_KEY); r+=1
line(r,"e2_mda30","MARGEN DESPUÉS DE ADQUISICIÓN (30 días)", lambda c:f"={c}{R['e2_margen']}-{c}{R['e2_costo30']}", "S/", "= margen incremental − costo a 30 días", MON, bold=True, fill=F_TOT); r+=1
line(r,"e2_mdaam","MARGEN DESPUÉS DE ADQUISICIÓN (amortizado)", lambda c:f"={c}{R['e2_margen']}-{c}{R['e2_costoam']}", "S/", "= margen incremental − costo mensual amortizado", MON, bold=True, fill=F_TOT); r+=1
line(r,"e2_ver","Veredicto automático (sobre el LTV/CAC amortizado)", lambda c:f'=IF(ISTEXT({c}{R["e2_ratioam"]}),"SIN LECTURA",IF({c}{R["e2_ratioam"]}>={S("u_esc")},"ESCALAR",IF({c}{R["e2_ratioam"]}>={S("u_aju")},"AJUSTAR","PARAR")))', "", "Se juzga por el CAC amortizado, no por el de 30 días: a 30 días ningún convenio puede amortizar su costo de firma.", "General", bold=True); r+=1

wb.save(OUT)
json.dump(R, open("/home/claude/scripts/addr_sim.json","w"), indent=1)
print(f"Simulacion parte 1 (exp 1 y 2) OK. Ultima fila usada: {r-1}")
