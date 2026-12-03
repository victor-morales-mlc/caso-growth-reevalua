# -*- coding: utf-8 -*-
"""Parte 1: crea el libro y la hoja Supuestos (panel de parametros)."""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import json, os

OUT = "/home/claude/caso_reevalua/04_entregable/Matriz_Experimentos_Reevalua_Victor_Morales.xlsx"

ARIAL = "Arial"
C_INPUT   = "0000FF"   # azul: dato de entrada editable
C_FORMULA = "000000"   # negro: formula
C_LINK    = "008000"   # verde: enlace a otra hoja
F_KEY     = PatternFill("solid", fgColor="FFF2CC")   # supuesto clave
F_HEAD    = PatternFill("solid", fgColor="1F3864")
F_SEC     = PatternFill("solid", fgColor="D9E2F3")
F_TOT     = PatternFill("solid", fgColor="E2EFDA")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

MON = '"S/ "#,##0.00'
MON0 = '"S/ "#,##0'
PCT = '0.0%'
PCT2 = '0.00%'
NUM1 = '#,##0.0'
NUM0 = '#,##0'
MULT = '0.00"x"'

wb = Workbook()
ws = wb.active
ws.title = "Supuestos"

ws.column_dimensions['A'].width = 56
for c in "BCD":
    ws.column_dimensions[c].width = 14
ws.column_dimensions['E'].width = 12
ws.column_dimensions['F'].width = 74

def title(row, text):
    ws.cell(row=row, column=1, value=text)
    ws.cell(row=row, column=1).font = Font(name=ARIAL, size=14, bold=True, color="FFFFFF")
    ws.cell(row=row, column=1).fill = F_HEAD
    for col in range(2, 7):
        ws.cell(row=row, column=col).fill = F_HEAD
    ws.row_dimensions[row].height = 22

def section(row, text):
    ws.cell(row=row, column=1, value=text)
    ws.cell(row=row, column=1).font = Font(name=ARIAL, size=11, bold=True, color="1F3864")
    for col in range(1, 7):
        ws.cell(row=row, column=col).fill = F_SEC
        ws.cell(row=row, column=col).border = BOX
    ws.row_dimensions[row].height = 18

def headers(row, labels):
    for i, lab in enumerate(labels, start=1):
        c = ws.cell(row=row, column=i, value=lab)
        c.font = Font(name=ARIAL, size=10, bold=True)
        c.fill = PatternFill("solid", fgColor="F2F2F2")
        c.border = BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

addr = {}

def param(row, key, label, vals, unit, note, fmt=NUM0, kind="input", keyfill=False):
    """vals: lista de 1 (va a col B) o 3 (B,C,D)."""
    c = ws.cell(row=row, column=1, value=label)
    c.font = Font(name=ARIAL, size=10)
    c.border = BOX
    c.alignment = Alignment(wrap_text=True, vertical="center")
    cols = ["B"] if len(vals) == 1 else ["B", "C", "D"]
    for col, v in zip(cols, vals):
        cell = ws[f"{col}{row}"]
        cell.value = v
        is_formula = isinstance(v, str) and v.startswith("=")
        color = C_FORMULA if is_formula else (C_INPUT if kind == "input" else C_FORMULA)
        cell.font = Font(name=ARIAL, size=10, bold=(kind == "calc"), color=color)
        cell.number_format = fmt
        cell.border = BOX
        cell.alignment = Alignment(horizontal="center", vertical="center")
        if keyfill:
            cell.fill = F_KEY
    if len(vals) == 1:
        for col in ("C", "D"):
            ws[f"{col}{row}"].border = BOX
    u = ws.cell(row=row, column=5, value=unit)
    u.font = Font(name=ARIAL, size=9, color="595959")
    u.border = BOX
    u.alignment = Alignment(horizontal="center", vertical="center")
    n = ws.cell(row=row, column=6, value=note)
    n.font = Font(name=ARIAL, size=9, color="595959")
    n.border = BOX
    n.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[row].height = 28
    addr[key] = row

r = 1
title(r, "PANEL DE PARÁMETROS — Matriz de experimentos Reevalúa+")
r += 1
ws.cell(row=r, column=1, value="Cambia cualquier celda azul y se recalculan los tres escenarios, el CAC, el LTV/CAC, el margen y los veredictos de decisión de todas las hojas. Las celdas con fondo crema son los supuestos de mayor sensibilidad.")
ws.cell(row=r, column=1).font = Font(name=ARIAL, size=9, italic=True, color="595959")
ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
ws.row_dimensions[r].height = 26

r = 4
section(r, "1. PARÁMETROS DADOS POR EL CASO  (no editar: vienen del enunciado)")
r += 1
headers(r, ["Parámetro", "Valor", "", "", "Unidad", "Fuente / nota"])
r += 1
param(r, "precio", "Precio mensual de Reevalúa+", [20], "S/", "Enunciado del caso. Coincide con el precio publicado en reevalua.com.", MON, "input"); r += 1
param(r, "margen", "Margen por mes por comprador", [12], "S/", "Enunciado del caso.", MON, "input"); r += 1
param(r, "meses", "Meses pagados por comprador", [2], "meses", "Enunciado del caso.", NUM0, "input"); r += 1
param(r, "ltv", "LTV de margen por comprador", [f"=B{addr['margen']}*B{addr['meses']}"], "S/", "Calculado: margen mensual × meses pagados. El enunciado lo fija en S/ 24.", MON, "calc"); r += 1
param(r, "presup", "Presupuesto total, incluida reserva", [4000], "S/", "Enunciado del caso.", MON0, "input"); r += 1
param(r, "horizonte", "Horizonte de los experimentos", [30], "días", "Enunciado del caso.", NUM0, "input"); r += 1

r += 1
section(r, "2. POLÍTICAS DE DECISIÓN  (editable)")
r += 1
headers(r, ["Parámetro", "Valor", "", "", "Unidad", "Fuente / nota"])
r += 1
param(r, "u_esc", "Umbral LTV/CAC para ESCALAR", [1.5], "x", "Decisión propia. Por debajo de 1,5 no hay holgura para absorber error de medición en un piloto de 30 días.", MULT, "input", True); r += 1
param(r, "u_aju", "Umbral LTV/CAC para AJUSTAR", [1.0], "x", "Decisión propia. Entre 1,0 y 1,5 el canal recupera el margen pero no genera utilidad: se ajusta, no se escala.", MULT, "input", True); r += 1
param(r, "pct_res", "% de reserva del presupuesto", [0.20], "%", "Decisión propia. El enunciado pide que la reserva esté incluida en los S/ 4.000.", PCT, "input"); r += 1
param(r, "reserva", "Reserva (S/)", [f"=B{addr['presup']}*B{addr['pct_res']}"], "S/", "Calculado.", MON, "calc"); r += 1
param(r, "asignable", "Presupuesto asignable a experimentos", [f"=B{addr['presup']}-B{addr['reserva']}"], "S/", "Calculado: presupuesto total menos reserva.", MON, "calc"); r += 1
param(r, "cac_techo", "CAC techo para poder ESCALAR", [f"=B{addr['ltv']}/B{addr['u_esc']}"], "S/", "Calculado: LTV ÷ umbral de escalamiento. Es la restricción que ordena todo el caso.", MON, "calc"); r += 1
param(r, "cac_max", "CAC máximo para no destruir margen", [f"=B{addr['ltv']}/B{addr['u_aju']}"], "S/", "Calculado. Por encima de este CAC cada venta destruye margen.", MON, "calc"); r += 1

r += 1
section(r, "3. COSTOS UNITARIOS  (editable)")
r += 1
headers(r, ["Parámetro", "Valor", "", "", "Unidad", "Fuente / nota"])
r += 1
param(r, "costo_msg", "Costo por mensaje de WhatsApp", [0.12], "S/", "Supuesto S4. Se asume plantilla de categoría utilidad, no marketing: el mensaje informa al usuario sobre su propia cuenta. Si se clasificara como marketing el costo subiría y el experimento 1 perdería holgura. Rango razonable: S/ 0,08 a S/ 0,25.", MON, "input", True); r += 1
param(r, "costo_mesgratis", "Costo del mes sin costo (margen no cobrado)", [f"=B{addr['margen']}"], "S/", "Decisión de modelo: el mes regalado es margen que no se cobra, por lo tanto entra al CAC. No se trata como incentivo gratuito.", MON, "calc"); r += 1
param(r, "comision", "Comisión por referido que hace su primer pago", [15], "S/", "Decisión propia tras la simulación (CHAT-03). El perfil referidor pidió S/ 25 a S/ 30; S/ 15 es lo máximo que soporta el LTV de 2 meses. Ver fila de comisión máxima admisible en la hoja Simulación.", MON, "input", True); r += 1
param(r, "costo_ops", "Costo de operación por pago procesado", [2], "S/", "Bajo porque el seguimiento del árbol de referidos y el aviso al referidor están automatizados. Ver hoja Automatización.", MON, "input"); r += 1

r += 1
section(r, "4. PARÁMETROS POR EXPERIMENTO  (editable) — escenarios Bajo / Base / Alto")
r += 1
headers(r, ["Parámetro", "Bajo", "Base", "Alto", "Unidad", "Fuente / nota"])
r += 1

section(r, "EXPERIMENTO 1 — Reactivación de base libre por WhatsApp"); r += 1
param(r, "e1_base", "Alcance: base libre contactable sin Plus", [4500, 4500, 4500], "usuarios", "Supuesto S1. La web declara cuenta básica gratuita, score gratis y que miles de personas han usado el servicio. Si la base real fuera menor, todo el experimento recalcula al cambiar esta celda.", NUM0, "input", True); r += 1
param(r, "e1_hold", "% en holdout (control sin contacto)", [0.20, 0.20, 0.20], "%", "Decisión propia. Es lo que permite medir la incrementalidad en lugar de suponerla.", PCT, "input"); r += 1
param(r, "e1_msgs", "Mensajes por usuario tratado", [1.4, 1.4, 1.4], "mensajes", "Mensaje inicial más un seguimiento a quienes responden.", NUM1, "input"); r += 1
param(r, "e1_fijo", "Costo fijo de creativo y plantillas", [130, 130, 130], "S/", "Diseño de plantillas y aprobación.", MON, "input"); r += 1
param(r, "e1_resp", "Tasa de respuesta al CTA de un carácter", [0.06, 0.11, 0.18], "%", "Supuesto mío a validar en piloto. Derivado de CHAT-01: la fricción es de un toque y el primer dato es gratuito; el techo lo pone que es un mensaje no solicitado.", PCT, "input", True); r += 1
param(r, "e1_pago", "% de respondientes que llega a primer pago", [0.10, 0.18, 0.28], "%", "Supuesto mío a validar en piloto. En CHAT-01 el perfil aceptó el diagnóstico pero mantuvo la objeción de precio.", PCT, "input", True); r += 1
param(r, "e1_esp", "Conversión espontánea sin campaña (mensual)", [0.002, 0.004, 0.007], "%", "Supuesto S3, el más sensible del modelo: es el que decide si un experimento funcionó. El holdout lo mide en el piloto en lugar de asumirlo.", PCT2, "input", True); r += 1

r += 1
section(r, "EXPERIMENTO 2 — Alianza con empleadores (B2B2C)"); r += 1
param(r, "e2_emp", "Empresas con convenio firmado en 30 días", [2, 3, 4], "empresas", "Supuesto S5. Es el riesgo de cronograma del experimento, no de conversión.", NUM0, "input", True); r += 1
param(r, "e2_colab", "Colaboradores alcanzados por empresa", [400, 400, 400], "personas", "Tamaño de empresa mediana peruana con personal administrativo y operario.", NUM0, "input"); r += 1
param(r, "e2_act", "% que activa por palabra clave", [0.025, 0.07, 0.09], "%", "Supuesto mío a validar. Derivado de CHAT-02: la fricción es mínima y hay aval institucional; el techo lo pone que el beneficio llega sin que el colaborador lo haya pedido.", PCT, "input", True); r += 1
param(r, "e2_pago", "% de activaciones que llega a primer pago", [0.25, 0.40, 0.55], "%", "Mayor que en frío: el primer mes sin costo filtra intención y el aval reduce la desconfianza.", PCT, "input", True); r += 1
param(r, "e2_esp", "Conversión espontánea sin campaña", [0.001, 0.002, 0.004], "%", "Menor que en la base libre: este público no buscó a Reevalúa por su cuenta.", PCT2, "input", True); r += 1
param(r, "e2_fijo", "Costo fijo por convenio firmado", [350, 350, 350], "S/", "Materiales, afiches, charla, movilidad y horas de gestión por empresa.", MON, "input"); r += 1
param(r, "e2_vida", "Meses de vida útil del convenio", [6, 6, 6], "meses", "Decisión de modelo: el convenio es un activo reutilizable, no un gasto de una campaña. Permite leer el CAC amortizado además del CAC a 30 días.", NUM0, "input", True); r += 1

r += 1
section(r, "EXPERIMENTO 3 — El comprador trae al siguiente (dos generaciones)"); r += 1
param(r, "e3_act", "% de compradores que activa su código", [0.20, 0.35, 0.50], "%", "Supuesto mío a validar. De CHAT-03: el pedido llega en el pico de valor y el mensaje viene redactado; el techo lo pone el costo reputacional de referir, que no desaparece.", PCT, "input", True); r += 1
param(r, "e3_invit", "Invitaciones por referidor activo", [3, 6, 9], "invitaciones", "De CHAT-03: el perfil de círculo amplio declaró ~7, el selectivo 3. La base pondera hacia el selectivo.", NUM0, "input", True); r += 1
param(r, "e3_pago", "% de invitaciones que llega a primer pago", [0.08, 0.14, 0.22], "%", "Muy superior al contacto en frío. En CHAT-03 el conversor declarado fue la prueba social de un conocido, no el descuento.", PCT, "input", True); r += 1
param(r, "e3_rezago", "Rezago entre primer pago y disposición a referir", [25, 18, 12], "días", "Observado en CHAT-03, turno 8. Condiciona cuánta segunda generación cabe en la ventana de 30 días.", NUM0, "input"); r += 1
param(r, "e3_g2", "% de la 2da generación que materializa en la ventana", [0.15, 0.30, 0.45], "%", "Consecuencia del rezago anterior frente al horizonte de 30 días.", PCT, "input", True); r += 1
param(r, "e3_fijo", "Costo fijo de construcción del programa", [250, 250, 250], "S/", "Códigos por usuario, tablero de árbol de referidos y aviso automático al referidor.", MON, "input"); r += 1
param(r, "e3_tope", "Tope de presupuesto para comisiones", [480, 480, 480], "S/", "Control de caja. Sin tope, un escenario exitoso de referidos excede el presupuesto de S/ 4.000: el modelo lo detecta y calcula el tramo adicional requerido.", MON, "input", True); r += 1
param(r, "e3_esp", "Conversión espontánea del público referido", [0.001, 0.001, 0.001], "%", "Casi nula: el referido no tenía relación previa con Reevalúa, por lo que el contrafactual es cercano a cero. Se deja distinto de cero por prudencia.", PCT2, "input", True); r += 1

ws.freeze_panes = "A6"
ws.sheet_view.showGridLines = False

wb.save(OUT)
with open("/home/claude/scripts/addr_supuestos.json", "w") as f:
    json.dump(addr, f, indent=1)
print("Supuestos OK. Filas clave:")
for k, v in addr.items():
    print(f"  {k}: B{v}")
