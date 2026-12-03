# -*- coding: utf-8 -*-
import json
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
OUT="/home/claude/caso_reevalua/04_entregable/Matriz_Experimentos_Reevalua_Victor_Morales.xlsx"
REPO="https://github.com/victor-morales-mlc/caso-growth-reevalua"
ARIAL="Arial"
F_HEAD=PatternFill("solid",fgColor="1F3864"); F_SEC=PatternFill("solid",fgColor="D9E2F3")
F_Q=PatternFill("solid",fgColor="F2F2F2"); F_KEY=PatternFill("solid",fgColor="FFF2CC")
F_TOT=PatternFill("solid",fgColor="E2EFDA"); F_IN=PatternFill("solid",fgColor="FFFF00")
F_LNK=PatternFill("solid",fgColor="E2EFDA")
THIN=Side(style="thin",color="BFBFBF"); BOX=Border(left=THIN,right=THIN,top=THIN,bottom=THIN)
wb=load_workbook(OUT)
if "Léeme" in wb.sheetnames: del wb["Léeme"]
ws=wb.create_sheet("Léeme"); ws.sheet_view.showGridLines=False
for c,w in {'A':30,'B':58,'C':64,'D':8,'E':8,'F':8}.items(): ws.column_dimensions[c].width=w
def title(row,text,n=3):
    ws.cell(row=row,column=1,value=text).font=Font(name=ARIAL,size=16,bold=True,color="FFFFFF")
    for c in range(1,n+1): ws.cell(row=row,column=c).fill=F_HEAD
    ws.row_dimensions[row].height=30
def sec(row,text,n=3):
    ws.cell(row=row,column=1,value=text).font=Font(name=ARIAL,size=11,bold=True,color="1F3864")
    for c in range(1,n+1): ws.cell(row=row,column=c).fill=F_SEC; ws.cell(row=row,column=c).border=BOX
    ws.row_dimensions[row].height=18
def hdr(row,labels,h=26):
    for i,l in enumerate(labels,start=1):
        c=ws.cell(row=row,column=i,value=l); c.font=Font(name=ARIAL,size=10,bold=True)
        c.fill=F_Q; c.border=BOX; c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
    ws.row_dimensions[row].height=h
def rv(row,vals,h=30,bold=False,fill=None,center=()):
    for i,v in enumerate(vals,start=1):
        c=ws.cell(row=row,column=i,value=v); c.font=Font(name=ARIAL,size=9,bold=bold); c.border=BOX
        c.alignment=Alignment(wrap_text=True,vertical="top",horizontal="center" if i in center else "left")
        if fill is not None: c.fill=fill
    ws.row_dimensions[row].height=h
def para(row,text,h=60,size=10,bold=False,n=3):
    ws.cell(row=row,column=1,value=text).font=Font(name=ARIAL,size=size,bold=bold)
    ws.cell(row=row,column=1).alignment=Alignment(wrap_text=True,vertical="top")
    ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=n); ws.row_dimensions[row].height=h

r=1
title(r,"MATRIZ DE EXPERIMENTOS DE GROWTH — Reevalúa+ Perú"); r+=1
para(r,"Prueba en casa · Proceso de selección Gerente de Marketing de Crecimiento · Reevalúa (Instacash Perú)",h=18,size=10,bold=True); r+=1
para(r,"Víctor Waldir Morales Mallaupoma  ·  victor.moramall@gmail.com  ·  linkedin.com/in/victor-morales21  ·  3 de diciembre de 2026",h=18,size=9); r+=2

sec(r,"LA TESIS DEL CASO, EN UN PÁRRAFO"); r+=1
para(r,
"El enunciado fija el LTV de margen en S/ 24 (S/ 12 al mes × 2 meses). Con un umbral de LTV/CAC de 1,5x, eso pone el techo de CAC en S/ 16. "
"Un lead pagado en frío en Perú cuesta entre S/ 3 y S/ 8 y convierte a primer pago entre 1% y 3%, lo que deja el CAC entre S/ 100 y S/ 800: "
"entre 6 y 50 veces por encima del techo. La conclusión es que, con esta economía, la adquisición pagada en frío no puede ser el motor de las "
"primeras suscripciones, y los tres experimentos tienen que apoyarse en las únicas tres palancas que respetan la restricción: la base propia "
"(costo marginal casi nulo), la distribución prestada por una alianza (costo fijo repartido entre muchos conversos) y el pago por resultado "
"(donde el CAC queda acotado por contrato y no por pronóstico). El medio pagado entra una sola vez, con S/ 283, y no para adquirir sino para "
"medir el CPL real de Reevalúa.\n\n"
"Y el hallazgo que salió de simular los mensajes es que el techo de comisión que admite el canal de referidos es de S/ 14, mientras que el perfil "
"referidor simulado declaró que S/ 10 no le mueve un dedo y pidió entre S/ 25 y S/ 30. Esa brecha no se cierra con mejor copy ni con más "
"generaciones de referidos: se cierra con retención. Con un mes más de vida del cliente el techo salta a S/ 22. Por eso la recomendación final "
"del caso incluye abrir un frente de retención en paralelo, aunque el enunciado no lo pida.",h=180,size=10); r+=2

sec(r,"CÓMO LEER ESTE ARCHIVO"); r+=1
hdr(r,["Pestaña","Qué contiene","Por dónde empezar"]); r+=1
for p,q,d in [
 ("Matriz","La matriz de experimentos: un experimento por fila, ordenados por prioridad, con los cinco bloques que pide el enunciado (idea y mensaje, ejecución, métricas, simulación y decisión) en 40 columnas agrupadas por color.","ES LA HOJA PRINCIPAL. Si solo se va a mirar una pestaña, es esta. Está congelada en la columna D para poder desplazarse sin perder de vista el nombre del experimento."),
 ("Supuestos","El panel de parámetros. Todo lo editable del modelo vive aquí, en azul. Las celdas con fondo crema son los supuestos de mayor sensibilidad, cada uno con su fuente y su nota.","Para auditar de dónde sale cada número. Cambiar cualquier celda azul recalcula todo el libro."),
 ("Simulación","Los tres escenarios (bajo, base, alto) de cada experimento, línea por línea, con alcance y tasas con y sin campaña, pagos adicionales, ingresos, CAC, LTV/CAC y margen después de adquisición. Al final, el consolidado del programa y la lectura en régimen.","Para ver las fórmulas. Ninguna celda de esta hoja tiene un número escrito a mano: la columna F explica el cálculo de cada renglón."),
 ("Referidos 2 generaciones","El árbol G0 → G1 → G2 → G3, el factor k, el multiplicador total y los seis campos que se guardan en cada alta para poder reconstruir el árbol.","Responde el pedido de «cómo un comprador trae al siguiente y cómo seguirías dos generaciones»."),
 ("Decisión","Las tres filas ordenadas con la razón del orden, el reparto de los S/ 4.000 con chequeo automático, la lectura del programa completo y las tres decisiones que tomaría el día 30.","Para la conversación de negocio. Es la hoja que llevaría a un comité."),
 ("Chats de IA","Las tres conversaciones de simulación completas, de principio a fin: instrucciones, respuestas, repreguntas e intentos descartados, con el perfil ficticio usado en cada turno. Pegadas íntegras y además enlazadas al repositorio.","Cada chat está mapeado a su fila de la matriz. Los intentos descartados están marcados en naranja: son la parte más útil de leer."),
 ("Automatización","Qué automaticé, las tres pruebas de sensibilidad que ejecuté de verdad sobre este archivo con sus resultados, y el trabajo que ahorró.","La prueba 1 es la más importante: muestra cuál es el supuesto que puede tumbar el plan."),
 ("Fuentes","Las siete fuentes públicas consultadas, qué se tomó de cada una y en qué parte del libro se usa.","Para verificar que todo sale de información pública."),
]:
    rv(r,[p,q,d],h=62); r+=1
r+=1

sec(r,"LEYENDA DE COLORES"); r+=1
hdr(r,["Formato","Significado",""]); r+=1
for a,b in [("Texto azul","Dato de entrada editable. Cambiarlo recalcula el modelo."),
            ("Texto negro","Fórmula. No contiene números escritos a mano."),
            ("Fondo crema","Supuesto de alta sensibilidad: mover esta celda cambia la decisión."),
            ("Fondo verde","Resultado o total."),
            ("Fondo naranja","Alerta, restricción o hallazgo que exige una decisión."),
            ("Fondo amarillo","Celda para llenar con el resultado real del piloto.")]:
    c=ws.cell(row=r,column=1,value=a); c.border=BOX; c.alignment=Alignment(vertical="center")
    c.font=Font(name=ARIAL,size=9,bold=True,color={"Texto azul":"0000FF"}.get(a,"000000"))
    if a=="Fondo crema": c.fill=F_KEY
    if a=="Fondo verde": c.fill=F_TOT
    if a=="Fondo naranja": c.fill=PatternFill("solid",fgColor="FCE4D6")
    if a=="Fondo amarillo": c.fill=F_IN
    d=ws.cell(row=r,column=2,value=b); d.font=Font(name=ARIAL,size=9); d.border=BOX
    d.alignment=Alignment(wrap_text=True,vertical="center")
    ws.cell(row=r,column=3).border=BOX
    ws.row_dimensions[r].height=20; r+=1
r+=1

sec(r,"DÓNDE SE RESUELVE CADA REQUISITO DEL ENUNCIADO"); r+=1
hdr(r,["Lo que pide el caso","Dónde está","Nota"]); r+=1
REQ=[
 ("Hoja de cálculo editable, un experimento por fila","Pestaña Matriz, filas 6 a 8","Archivo .xlsx sin macros, para que abra y se edite en cualquier Excel y no lo bloquee ningún correo corporativo."),
 ("Columnas diseñadas como las usaría con mi equipo","Pestaña Matriz, 40 columnas en 6 grupos","Agrupadas por color: identificación, idea y mensaje, ejecución, métricas, simulación y decisión."),
 ("Idea y mensaje: a quién le pasa qué, fuente pública, mensaje e hipótesis","Matriz, columnas D a H","La columna E cita la fuente pública concreta que inspiró cada caso de uso."),
 ("Canal, audiencia, control y variante","Matriz, columnas I a L","Cada experimento tiene un control distinto y explícito: holdout aleatorio, sedes no intervenidas y compradores sin invitación."),
 ("Tres pasos de lanzamiento, responsable, costo y cuándo leería","Matriz, columnas M a S","Con días concretos del cronograma de 30 días."),
 ("Cómo atribuiría el primer pago","Matriz, columna U","Parámetro único por usuario, palabra clave por sede y código por referidor, según el canal."),
 ("Cómo descontaría lo que ocurriría sin campaña","Matriz, columna V; Simulación, renglones de «pagos sin campaña»","El holdout del EXP-01 MIDE la tasa espontánea en lugar de asumirla, y esa tasa medida se aplica al grupo tratado."),
 ("Espacio para comparar pronóstico y resultado real","Matriz, columnas W, X e Y","La columna X está en amarillo para llenar; la Y calcula el desvío sola."),
 ("Escenario bajo, base y alto","Pestaña Simulación, columnas B, C y D","Los tres salen del mismo panel de parámetros."),
 ("Alcance y tasas con y sin campaña","Simulación, renglones de alcance, tratamiento, control y tasa espontánea","Visibles por separado en cada experimento."),
 ("Pagos adicionales, ingresos, CAC, LTV/CAC y margen después de adquisición","Simulación, los cinco renglones en verde de cada bloque","Y repetidos en resumen en la Matriz, columnas AA a AG."),
 ("Fórmulas visibles","Todo el libro","Ninguna celda de resultado tiene números escritos a mano, y la columna F de Simulación explica el cálculo de cada renglón en palabras."),
 ("Filas ordenadas por prioridad","Matriz, columna B; pestaña Decisión, sección 1","La pestaña Decisión explica la razón del orden, no solo el orden."),
 ("Umbral para escalar, ajustar o parar","Matriz, columnas AH, AI y AJ; veredicto automático en AK","Los umbrales viven en la hoja Supuestos y el veredicto se recalcula solo."),
 ("Cuánto pondría en el siguiente tramo","Matriz, columna AL; pestaña Decisión, sección 2","Con el criterio de por qué ese monto y a dónde iría."),
 ("Cómo un comprador trae al siguiente y seguimiento de dos generaciones","Matriz, columna AM, fila EXP-03; pestaña Referidos 2 generaciones","Árbol completo, factor k por generación y los seis campos que se guardan en cada alta."),
 ("Mensajes probados con IA usando perfiles ficticios de motivaciones distintas","Pestaña Chats de IA","Cuatro perfiles ficticios. Las motivaciones son deliberadamente distintas: rechazo crediticio, consolidación para invertir, orden con meta de ahorro y dolor operativo de RRHH."),
 ("Por fila: una reacción, qué cambiaría y por qué","Chats de IA, bloque «Registro de la simulación» de cada chat","Uno por cada una de las tres filas."),
 ("Conversaciones completas, con intentos descartados","Pestaña Chats de IA, transcripciones íntegras","Cinco intentos descartados en total, marcados en naranja, con la razón del descarte."),
 ("Chats exclusivos para esta prueba, legibles por el evaluador",f"Pegados completos en la pestaña Chats de IA, y enlazados a {REPO}","Pegados dentro del archivo para que se puedan leer sin depender de ningún enlace externo."),
 ("Valores en soles: S/ 20, margen S/ 12, LTV de margen S/ 24","Pestaña Supuestos, sección 1","Tomados del enunciado y usados como referencia absoluta por todo el modelo."),
 ("Presupuesto de S/ 4.000 incluida la reserva","Pestaña Decisión, sección 2","Reserva del 20% (S/ 800) y chequeo automático de que el reparto cuadre exacto."),
 ("Horizonte de 30 días","Supuestos, sección 1; cronograma en Matriz, columnas M a S","Y la hoja Referidos explica qué parte de la segunda generación NO cabe en esa ventana y por qué."),
 ("Hazla repetible: automatizar un cálculo y dejar nota de lo comprobado","Pestaña Automatización","Tres pruebas de sensibilidad ejecutadas de verdad sobre este archivo, con los resultados del recálculo."),
 ("Empezar por el sitio de Reevalúa y revisar los cinco referentes","Pestaña Fuentes; Matriz, columna F","Los cinco referentes revisados, con el recurso concreto que se tomó de cada uno."),
 ("Señalar en la fila prioritaria qué recurso adapté","Matriz, columna F, fila EXP-01","El par autonomía-control de Dots más el CTA de acción mínima de Instinct, y la honestidad calibrada común a Muse, Duet y Dots."),
 ("Usar solo información pública o ficticia; gasto simulado","Pestaña Fuentes","Siete fuentes públicas; cuatro perfiles ficticios; todo el gasto es simulado."),
 ("Supuestos escritos donde el enunciado deja puntos abiertos","Supuestos, columna «Fuente / nota»; hoja Decisión","Siete supuestos declarados (S1 a S7), cada uno con su base y su sensibilidad."),
]
for a,b,c in REQ:
    rv(r,[a,b,c],h=40); r+=1
r+=1
para(r,
"Nota final sobre los números: todas las tasas de compra de este modelo son supuestos míos, declarados como tales, y existen para hacer explícito el "
"razonamiento, no para predecir el resultado. Lo que el piloto de 30 días está diseñado para producir no es un pronóstico acertado: es una medición "
"de la tasa espontánea contra un holdout real, que es el único número que hoy nadie tiene y sin el cual no se puede saber si un experimento funcionó.",h=56,size=10,bold=True); r+=1

# ordenar las hojas
orden=["Léeme","Matriz","Supuestos","Simulación","Referidos 2 generaciones","Decisión","Chats de IA","Automatización","Fuentes"]
wb._sheets=[wb[n] for n in orden if n in wb.sheetnames]+[s for s in wb._sheets if s.title not in orden]
wb.active=0
wb.save(OUT)
print("Léeme OK. Orden de hojas:", wb.sheetnames)
