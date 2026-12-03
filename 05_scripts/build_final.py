# -*- coding: utf-8 -*-
import json
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
OUT="/home/claude/caso_reevalua/04_entregable/Matriz_Experimentos_Reevalua_Victor_Morales.xlsx"
A=json.load(open("/home/claude/scripts/addr_supuestos.json")); R=json.load(open("/home/claude/scripts/addr_sim.json"))
SENS=json.load(open("/home/claude/scripts/sensibilidad.json"))
REPO="https://github.com/victor-morales-mlc/caso-growth-reevalua"
ARIAL="Arial"
F_HEAD=PatternFill("solid",fgColor="1F3864"); F_SEC=PatternFill("solid",fgColor="D9E2F3")
F_Q=PatternFill("solid",fgColor="F2F2F2"); F_KEY=PatternFill("solid",fgColor="FFF2CC")
F_TOT=PatternFill("solid",fgColor="E2EFDA"); F_ALERT=PatternFill("solid",fgColor="FCE4D6")
F_IN=PatternFill("solid",fgColor="FFFF00")
THIN=Side(style="thin",color="BFBFBF"); BOX=Border(left=THIN,right=THIN,top=THIN,bottom=THIN)
wb=load_workbook(OUT)
def mk(name,widths):
    if name in wb.sheetnames: del wb[name]
    ws=wb.create_sheet(name); ws.sheet_view.showGridLines=False
    for c,w in widths.items(): ws.column_dimensions[c].width=w
    return ws
def title(ws,row,text,n=6):
    ws.cell(row=row,column=1,value=text).font=Font(name=ARIAL,size=14,bold=True,color="FFFFFF")
    for c in range(1,n+1): ws.cell(row=row,column=c).fill=F_HEAD
    ws.row_dimensions[row].height=24
def sec(ws,row,text,n=6):
    ws.cell(row=row,column=1,value=text).font=Font(name=ARIAL,size=11,bold=True,color="1F3864")
    for c in range(1,n+1): ws.cell(row=row,column=c).fill=F_SEC; ws.cell(row=row,column=c).border=BOX
    ws.row_dimensions[row].height=18
def hdr(ws,row,labels,h=32):
    for i,l in enumerate(labels,start=1):
        c=ws.cell(row=row,column=i,value=l); c.font=Font(name=ARIAL,size=10,bold=True)
        c.fill=F_Q; c.border=BOX; c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
    ws.row_dimensions[row].height=h
def rv(ws,row,vals,h=30,bold=False,fill=None,center=()):
    for i,v in enumerate(vals,start=1):
        c=ws.cell(row=row,column=i,value=v); c.font=Font(name=ARIAL,size=9,bold=bold); c.border=BOX
        c.alignment=Alignment(wrap_text=True,vertical="top",horizontal="center" if i in center else "left")
        if fill is not None: c.fill=fill
    ws.row_dimensions[row].height=h
def para(ws,row,text,n=6,h=60,size=10,bold=False):
    ws.cell(row=row,column=1,value=text).font=Font(name=ARIAL,size=size,bold=bold)
    ws.cell(row=row,column=1).alignment=Alignment(wrap_text=True,vertical="top")
    ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=n); ws.row_dimensions[row].height=h

# ================= AUTOMATIZACIÓN =================
ws=mk("Automatización",{'A':34,'B':19,'C':19,'D':19,'E':19,'F':62})
r=1; title(ws,r,"AUTOMATIZACIÓN — qué automaticé, qué comprobé y cuánto trabajo me ahorró"); r+=2
para(ws,r,"Requisito del caso: «Hazla repetible. Automatiza un cálculo o tarea de la matriz. Cambia un dato y deja una nota con lo que comprobaste y el trabajo que te ahorró.»",h=20,size=9); r+=2
sec(ws,r,"1. QUÉ AUTOMATICÉ"); r+=1
para(ws,r,
"El panel de parámetros de la hoja Supuestos. Ninguna celda de resultado de este libro tiene un número escrito a mano: las 369 fórmulas del archivo "
"cuelgan de ese panel. Cambiar una sola celda azul recalcula los tres escenarios de los tres experimentos, los CAC, los LTV/CAC, los márgenes después "
"de adquisición, el árbol de dos generaciones con su factor k, los veredictos de escalar/ajustar/parar y el chequeo de presupuesto.\n\n"
"Además del recálculo, automaticé cuatro cálculos que normalmente se hacen a mano y aparte, y que son los que convierten la matriz en una herramienta de decisión:\n\n"
"  • COMISIÓN MÁXIMA ADMISIBLE del canal de referidos: despeja hacia atrás cuánto puedo pagar por referido dado el LTV y el umbral de LTV/CAC. Es la celda que destapó el hallazgo central del caso.\n"
"  • MESES DE RETENCIÓN NECESARIOS para que el programa alcance el umbral. Traduce una pregunta de marketing en una de producto.\n"
"  • TOPE DE COMISIONES con cálculo del TRAMO ADICIONAL REQUERIDO: si el canal de referidos funciona más de lo que el presupuesto puede pagar, el modelo lo detecta y calcula cuánto pedir. En el escenario alto arroja S/ 5.092.\n"
"  • CHEQUEO DE PRESUPUESTO: si al cambiar un parámetro el plan se pasa de los S/ 4.000, la celda lo avisa con el monto exacto del exceso.\n\n"
"Por último, el libro completo se regenera desde cero con los scripts de Python que están en la carpeta /scripts del repositorio del proyecto. "
"El modelo no es solo recalculable: es reproducible. Si cambia la estructura de la matriz, no se reconstruye a mano.",h=200,size=9); r+=2
sec(ws,r,"2. QUÉ COMPROBÉ — tres pruebas reales de sensibilidad, ejecutadas sobre este mismo archivo"); r+=1
para(ws,r,"Cambié un dato por prueba y registré lo que pasó. Los valores de abajo son el resultado del recálculo, no estimaciones.",h=18,size=9); r+=1
hdr(ws,r,["Indicador","Escenario base","Prueba 1\nmensaje a S/ 0,25","Prueba 2\nbase de 2.000","Prueba 3\n3 meses pagados","Qué demuestra la prueba"],h=46); r+=1
ref=SENS["referencia"]; P=SENS["pruebas"]
FILAS=[("CAC del EXP-01","El costo por mensaje es el parámetro más peligroso del modelo: casi duplica el CAC."),
 ("LTV/CAC del EXP-01","Si la plantilla de WhatsApp se clasificara como MARKETING en lugar de UTILIDAD, el mejor experimento del plan cae de 1,86x a 0,98x y deja de pagarse. Es el riesgo que vigilaría primero el día 1."),
 ("Pagos incrementales EXP-01","El costo por mensaje no cambia el volumen, solo la eficiencia. El tamaño de la base sí cambia el volumen: con 2.000 usuarios caen de 57 a 25 pagos."),
 ("Pagos incrementales del programa","Con una base de 2.000 el programa entero baja de 116 a 74 primeros pagos, porque los referidos se alimentan de los compradores de los otros dos experimentos."),
 ("CAC mezclado en régimen","Se mantiene por debajo del techo de S/ 16 solo en el escenario base. Las dos primeras pruebas lo rompen."),
 ("LTV/CAC en régimen","Las dos primeras pruebas bajan el programa a AJUSTAR. La tercera lo lleva a 2,33x."),
 ("Meses de retención necesarios","Con el mensaje a S/ 0,25 el programa necesitaría 2,64 meses de retención, por encima de los 2 que fija el enunciado: dejaría de pagarse solo."),
 ("Veredicto en régimen","El veredicto cambia por sí mismo al mover un parámetro. No hay que reinterpretar nada a mano."),
 ("Comisión máxima admisible","CONFIRMACIÓN DEL HALLAZGO CENTRAL: con un mes más de retención el techo de comisión salta de S/ 14 a S/ 22, acercándose a los S/ 25-30 que pidió el perfil referidor. La palanca del canal de referidos es la retención, no el copy.")]
for lab,demo in FILAS:
    rv(ws,r,[lab,ref[lab],P["msg025"]["res"][lab],P["base2000"]["res"][lab],P["meses3"]["res"][lab],demo],
       h=44,center=(2,3,4,5),fill=F_KEY if "Comisión máxima" in lab else None,bold="Comisión máxima" in lab); r+=1
r+=1
sec(ws,r,"3. CUÁNTO TRABAJO ME AHORRÓ"); r+=1
hdr(ws,r,["Tarea","A mano","Con el panel","Ahorro","",""],h=28); r+=1
for t,mano,panel,ahorro in [
 ("Responder «¿y si el mensaje cuesta el doble?»","~45 min","segundos","El recálculo toca 369 celdas encadenadas en 5 hojas. A mano hay que rehacer 3 escenarios × 3 experimentos × ~25 renglones, más el consolidado y los veredictos."),
 ("Correr las tres pruebas de sensibilidad de arriba","~2,5 h","~3 min","Y el resultado es auditable: cualquiera puede repetirlo cambiando la misma celda."),
 ("Rearmar la matriz si cambia una columna","~1,5 h","~1 min","Los scripts de /scripts regeneran el libro completo desde cero."),
 ("Verificar que el plan cuadre en S/ 4.000","~10 min cada vez","automático","La celda de chequeo avisa con el monto exacto del exceso."),
 ("Saber cuánto pedir si los referidos funcionan","no se hacía","automático","El cálculo del tramo adicional requerido no existía como práctica: se improvisaba después."),
]:
    rv(ws,r,[t,mano,panel,ahorro,None,None],h=36,center=(2,3)); r+=1
r+=1
para(ws,r,
"Lo que más me ahorró no fue tiempo de cálculo: fue tiempo de discusión. Cuando alguien en una reunión pregunta «¿y si la base es más chica?» o «¿y si subimos la comisión?», "
"la respuesta deja de ser una opinión y pasa a ser una celda. Y el error que más cuesta en una matriz de experimentos —tener un número duro pegado en un lado que ya no "
"coincide con el supuesto del otro— simplemente no puede ocurrir, porque no hay números duros en las hojas de resultado.",h=56,size=10); r+=1

# ================= FUENTES =================
ws=mk("Fuentes",{'A':34,'B':62,'C':58,'D':10,'E':10,'F':10})
r=1; title(ws,r,"FUENTES PÚBLICAS CONSULTADAS",3); r+=2
para(ws,r,"El enunciado indica usar solo información pública o ficticia. Todas las fuentes de abajo son públicas. Los perfiles de consumidor son ficticios y todo el gasto del caso es simulado.",3,h=22,size=9); r+=2
hdr(ws,r,["Fuente","Qué se tomó de ahí","Dónde se usa en este libro"]); r+=1
for f,q,d in [
 ("reevalua.com (sitio oficial)","Propuesta de valor, existencia y precio de Reevalúa+ (S/ 20 al mes con reporte de deudas, metas, tareas y seguimiento por WhatsApp), cuenta básica gratuita y score gratis, los cinco segmentos que la web reconoce, «Reevalúa para empresas», red de 166+ entidades, certificaciones ISO 27001:2022 y SOC 2 Type II, titulares de marca, casos ilustrativos (la web los declara simulados) y las renuncias explícitas: no otorga préstamos directamente y no garantiza descuentos, aprobaciones ni mejoras de score.","Matriz, columnas «¿A quién le pasa qué?» y «Fuente pública»; hoja Supuestos; tono de los tres mensajes; y la decisión de convertir la renuncia regulatoria en titular de confianza."),
 ("cdn.reevalua.com — Términos y Condiciones (jun-2025) y Política de Privacidad (dic-2025)","Razón social INSTACASH PERU S.A.C., RUC 20606997559, alcance exclusivo en Perú, naturaleza civil de la relación contractual y que no se encuentra bajo regulación de la SBS ni de la SMV.","Encabezado del correo institucional del EXP-02, donde el aval del empleador exige nombrar a la empresa real detrás de la marca."),
 ("about.fb.com — «Introducing Muse, personal AI agent» (set-2026)","Narrativa encadenada donde un insumo cotidiano escala paso a paso; bloque de confianza en viñetas centrado en controles del usuario; uso de un canal familiar (WhatsApp) como promesa de producto.","EXP-01 (encadenamiento score → deudas → plan → acuerdo) y EXP-02 (las tres viñetas de privacidad)."),
 ("grok.com/guides/bot/grok-bot-101 — xAI","Analogía de partida («es como escribirle a un colega»), narrativa de origen con antes y después, anáfora de cierre y honestidad explícita sobre riesgos y permisos.","EXP-03: el «pasé de S/ 1.450 a S/ 980» es la narrativa de origen aplicada al logro del referidor."),
 ("claude.com/resources/articles/claude-duet — Anthropic","Subtítulos redactados como frases de resultado y no como nombres de función; testimonios con nombre, rol y situación concreta; CTA repetido; honestidad calibrada sobre los límites del producto.","Asunto del correo del EXP-02; y la decisión de vender «te avisamos antes de cada vencimiento» en lugar de «reporte de deudas» en el EXP-01."),
 ("openai.com/index/introducing-dots — OpenAI","Par autonomía-control: cada beneficio de «trabaja solo» va acompañado de «tú apruebas». Plantilla de caso de uso por rol. Encabezados como afirmaciones de confianza. Honestidad calibrada.","RECURSO PRINCIPAL ADAPTADO EN LA FILA PRIORITARIA (EXP-01): «nosotros negociamos / tú autorizas cada paso»."),
 ("instinct.com — sitio oficial","Titular de definición en una frase; contraste de simplicidad («no new interfaces»); canal familiar como promesa; CTA de acción mínima («Text Instinct»).","EXP-01: el CTA de acción mínima se convierte en «responde 1», sin app ni formulario."),
]:
    rv(ws,r,[f,q,d],h=96); r+=1
r+=1
sec(ws,r,"MATERIAL PROPIO DEL PROYECTO",3); r+=1
for f,q,d in [
 ("Repositorio del proyecto",REPO,"Expediente completo: chats de IA, documentos de gestión del proyecto, scripts que regeneran este libro y la investigación previa."),
 ("Perfiles de consumidor usados en las simulaciones","P1 Jhoselyn Quispe (Lima, asistente administrativa) · P2 Marco Antonio Ríos (Arequipa, taller mecánico) · P3 Carmen Loayza (Trujillo, docente) · P4 Gabriela Paredes (Lima, jefa de RRHH)","Todos ficticios, construidos para tener motivaciones distintas. Pestaña «Chats de IA»."),
]:
    rv(ws,r,[f,q,d],h=52); r+=1
wb.save(OUT)
print("Automatización y Fuentes OK")
