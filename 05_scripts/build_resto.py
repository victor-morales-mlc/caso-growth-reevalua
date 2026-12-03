# -*- coding: utf-8 -*-
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import json, re, os
OUT="/home/claude/caso_reevalua/04_entregable/Matriz_Experimentos_Reevalua_Victor_Morales.xlsx"
A=json.load(open("/home/claude/scripts/addr_supuestos.json")); R=json.load(open("/home/claude/scripts/addr_sim.json"))
S=lambda k:f"Supuestos!$B${A[k]}"; SIM=lambda k,c="C":f"Simulación!{c}{R[k]}"
ARIAL="Arial"
F_HEAD=PatternFill("solid",fgColor="1F3864"); F_SEC=PatternFill("solid",fgColor="D9E2F3")
F_TOT=PatternFill("solid",fgColor="E2EFDA"); F_KEY=PatternFill("solid",fgColor="FFF2CC")
F_ALERT=PatternFill("solid",fgColor="FCE4D6"); F_Q=PatternFill("solid",fgColor="F2F2F2")
THIN=Side(style="thin",color="BFBFBF"); BOX=Border(left=THIN,right=THIN,top=THIN,bottom=THIN)
MON='"S/ "#,##0.00'; NUM1='#,##0.0'; NUM0='#,##0'; MULT='0.00"x"'; PCT='0.0%'
wb=load_workbook(OUT)

def mk(name,widths):
    ws=wb.create_sheet(name); ws.sheet_view.showGridLines=False
    for col,w in widths.items(): ws.column_dimensions[col].width=w
    return ws
def title(ws,row,text,ncol=6):
    ws.cell(row=row,column=1,value=text).font=Font(name=ARIAL,size=14,bold=True,color="FFFFFF")
    for c in range(1,ncol+1): ws.cell(row=row,column=c).fill=F_HEAD
    ws.row_dimensions[row].height=24
def sec(ws,row,text,ncol=6):
    ws.cell(row=row,column=1,value=text).font=Font(name=ARIAL,size=11,bold=True,color="1F3864")
    for c in range(1,ncol+1): ws.cell(row=row,column=c).fill=F_SEC; ws.cell(row=row,column=c).border=BOX
    ws.row_dimensions[row].height=18
def note(ws,row,text,ncol=6,h=26):
    ws.cell(row=row,column=1,value=text).font=Font(name=ARIAL,size=9,italic=True,color="595959")
    ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=ncol); ws.row_dimensions[row].height=h
def hdr(ws,row,labels):
    for i,l in enumerate(labels,start=1):
        c=ws.cell(row=row,column=i,value=l); c.font=Font(name=ARIAL,size=10,bold=True)
        c.fill=F_Q; c.border=BOX; c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
    ws.row_dimensions[row].height=34
def row_vals(ws,row,vals,fmts=None,bold=False,fill=None,h=26,align_top=False):
    for i,v in enumerate(vals,start=1):
        c=ws.cell(row=row,column=i,value=v); c.font=Font(name=ARIAL,size=9,bold=bold); c.border=BOX
        c.alignment=Alignment(wrap_text=True,vertical="top" if align_top else "center",
                              horizontal="center" if (fmts and i<=len(fmts) and fmts[i-1]) else "left")
        if fmts and i<=len(fmts) and fmts[i-1]: c.number_format=fmts[i-1]
        if fill is not None: c.fill=fill
    ws.row_dimensions[row].height=h

# ============ HOJA: Referidos 2 generaciones ============
ws=mk("Referidos 2 generaciones",{'A':46,'B':15,'C':15,'D':15,'E':11,'F':74})
r=1; title(ws,r,"SEGUIMIENTO DE DOS GENERACIONES — árbol de referidos y factor k"); r+=2
note(ws,r,"Requisito del caso: «explica cómo un comprador podría traer al siguiente y cómo seguirías dos generaciones». Esta hoja desarrolla el mecanismo de la fila EXP-03. Todas las celdas son fórmulas que leen la hoja Simulación.",6,30); r+=2
sec(ws,r,"1. ÁRBOL DE GENERACIONES (escenario base, con proyección más allá de la ventana de 30 días)"); r+=1
hdr(ws,r,["Generación","Compradores","Factor k","Acumulado","Unidad","Cómo se calcula y cuándo se lee"]); r+=1
g0=r
row_vals(ws,r,["G0 — Compradores de origen (EXP-01 + EXP-02)",f"={SIM('e3_g0')}",None,f"=B{r}","compradores",
  "Origen del árbol. No vienen de referidos: los producen los experimentos 1 y 2. Se leen el día 30."],[None,NUM1,MULT,NUM1,None,None],bold=True,fill=F_KEY); r+=1
row_vals(ws,r,["G1 — Referidos por un G0 que hacen su primer pago",f"={SIM('e3_g1')}",f"=IF(B{g0}<=0,\"n/a\",B{r}/B{g0})",f"=D{r-1}+B{r}","compradores",
  "Cálculo:  = invitaciones enviadas × % que llega a primer pago. Se lee el día 30. Cada alta guarda codigo_usado e id_referidor, por lo que la generación es un dato, no una estimación."],[None,NUM1,MULT,NUM1,None,None]); r+=1
g2=r
row_vals(ws,r,["G2 — Referidos por un G1 que hacen su primer pago",f"=B{r-1}*C{r-1}",f"=IF(B{r-1}<=0,\"n/a\",B{r}/B{r-1})",f"=D{r-1}+B{r}","compradores",
  "Cálculo:  = compradores G1 × factor k. Se confirma el día 48: en CHAT-03 el rezago observado entre el primer pago y la disposición a referir fue de 18 días, por lo que la G2 no cabe completa en la ventana de 30 días."],[None,NUM1,MULT,NUM1,None,None]); r+=1
row_vals(ws,r,["G2 que SÍ materializa dentro de la ventana de 30 días",f"={SIM('e3_g2')}",None,None,"compradores",
  "Cálculo:  = G2 potencial × % que materializa en la ventana. Es la única parte de la G2 que entra en el pronóstico del experimento; el resto se reporta como cola."],[None,NUM1,None,None,None,None],fill=F_ALERT); r+=1
row_vals(ws,r,["G3 y siguientes (cola, fuera del alcance del caso)",f"=B{g2}*C{g2}",None,f"=D{g2}+B{r}","compradores",
  "Cálculo:  = compradores G2 × factor k. Se incluye solo para mostrar que el bucle decae y no es infinito."],[None,NUM1,MULT,NUM1,None,None]); r+=1
r+=1
sec(ws,r,"2. LO QUE EL FACTOR k SÍ Y NO HACE"); r+=1
hdr(ws,r,["Indicador","Bajo","Base","Alto","Unidad","Interpretación"]); r+=1
row_vals(ws,r,["Factor k de la generación 1",f"={SIM('e3_k','B')}",f"={SIM('e3_k')}",f"={SIM('e3_k','D')}","x",
  "k < 1: el bucle decae y necesita alimentación constante de los experimentos 1 y 2. k ≥ 1: el canal se autosostiene. En el escenario alto k llega a 0,99, es decir, al borde de la autosostenibilidad."],[None,MULT,MULT,MULT,None,None],bold=True,fill=F_KEY); r+=1
row_vals(ws,r,["Multiplicador total del árbol = 1 ÷ (1 − k)",
  f"=IF(OR(ISTEXT({SIM('e3_k','B')}),{SIM('e3_k','B')}>=1),\"n/a\",1/(1-{SIM('e3_k','B')}))",
  f"=IF(OR(ISTEXT({SIM('e3_k')}),{SIM('e3_k')}>=1),\"n/a\",1/(1-{SIM('e3_k')}))",
  f"=IF(OR(ISTEXT({SIM('e3_k','D')}),{SIM('e3_k','D')}>=1),\"n/a\",1/(1-{SIM('e3_k','D')}))","x",
  "Compradores totales que termina produciendo cada comprador de origen, sumando todas las generaciones. En el escenario base 1,41: cada comprador de origen trae 0,41 compradores más."],[None,MULT,MULT,MULT,None,None],bold=True); r+=1
row_vals(ws,r,["CAC variable por referido pagado",f"={SIM('e3_cvar','B')}",f"={SIM('e3_cvar')}",f"={SIM('e3_cvar','D')}","S/",
  "IDÉNTICO EN LOS TRES ESCENARIOS Y EN TODAS LAS GENERACIONES. Es el punto clave: a cada referidor se le paga lo mismo sea de la generación que sea, así que k NO cambia el CAC unitario. Lo que k cambia es el volumen, y con él el reparto de los costos fijos de los experimentos 1 y 2 entre más compradores."],[None,MON,MON,MON,None,None],bold=True,fill=F_ALERT); r+=1
r+=1
sec(ws,r,"3. CAMPOS QUE SE GUARDAN EN CADA ALTA PARA PODER RECONSTRUIR EL ÁRBOL"); r+=1
hdr(ws,r,["Campo","Tipo","Ejemplo","","","Para qué sirve"]); r+=1
for campo,tipo,ej,uso in [
 ("codigo_usado","texto","MARCO2026","Identifica con qué código entró el nuevo usuario. Es la arista del árbol."),
 ("id_referidor","entero","U-10482","Apunta al usuario dueño de ese código. Permite subir un nivel en el árbol."),
 ("generacion","entero","2","Se calcula al dar de alta: generación del referidor + 1. Guardarlo evita recorrer el árbol en cada consulta."),
 ("fecha_primer_pago","fecha","2026-12-19","Marca cuándo el referido se vuelve comprador. Dispara la comisión y permite medir el rezago entre generaciones."),
 ("hito_de_valor","texto","acuerdo_cerrado","Hito que disparó el pedido de referido. Permite saber qué logro genera más referidos."),
 ("estado_comision","texto","pagada","Trazabilidad del pago al referidor. Ambos perfiles de CHAT-03 pidieron aviso y pago rápido sin que se les preguntara.")]:
    row_vals(ws,r,[campo,tipo,ej,None,None,uso],h=30); r+=1
r+=1
sec(ws,r,"4. LA PREGUNTA QUE RESPONDE ESTA HOJA"); r+=1
ws.cell(row=r,column=1,value=
"Con LTV de margen de S/ 24 (2 meses), la comisión máxima que admite el canal para alcanzar un LTV/CAC de 1,5x es de S/ 14. "
"El perfil referidor simulado en CHAT-03 declaró que S/ 10 no le mueve un dedo y pidió entre S/ 25 y S/ 30, porque referir le cuesta "
"reputación frente a sus proveedores. Esa brecha no se cierra con mejor copy ni con más generaciones: a cada referidor se le paga igual "
"en cualquier generación, así que k no mejora el CAC unitario.\n\n"
"Lo que sí cierra la brecha es la retención. Con 4 meses pagados el LTV sube a S/ 48 y la comisión de S/ 30 que pidió el referidor se "
"vuelve pagable con el mismo umbral de 1,5x. Por eso el experimento 3 se corre como piloto instrumentado con comisión de S/ 15, su métrica "
"de decisión es el factor k junto con la retención del mes 3, y su umbral de escalamiento está amarrado a la retención y no al CAC de los 30 días.\n\n"
"Conclusión para la fila EXP-03: el canal de referidos de Reevalúa+ no es un problema de adquisición. Es un problema de retención.")
ws.cell(row=r,column=1).font=Font(name=ARIAL,size=10)
ws.cell(row=r,column=1).alignment=Alignment(wrap_text=True,vertical="top")
ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=6); ws.row_dimensions[r].height=160
ws.freeze_panes="A7"

# ============ HOJA: Decisión ============
ws=mk("Decisión",{'A':30,'B':17,'C':17,'D':17,'E':13,'F':76})
r=1; title(ws,r,"DECISIÓN — orden de prioridad, umbrales y siguiente tramo"); r+=2
sec(ws,r,"1. LAS TRES FILAS ORDENADAS POR PRIORIDAD, Y POR QUÉ EN ESE ORDEN"); r+=1
hdr(ws,r,["Prioridad / experimento","LTV / CAC (base)","Pagos incr. (base)","Costo (base)","Veredicto","Razón del orden"]); r+=1
for lab,ratio,incr,costo,ver,razon in [
 ("1 · EXP-01 Base libre por WhatsApp",f"={SIM('e1_ratio')}",f"={SIM('e1_incr')}",f"={SIM('e1_costo')}",f"={SIM('e1_ver')}",
  "Va primero porque es el único canal donde la disposición a pagar se mide LIMPIA: no hay mes gratis, no hay aval de un tercero y no hay comisión que distorsione. Si la gente paga aquí, paga de verdad. Además es el más barato, el más rápido de montar y el único con un holdout aleatorio puro, que es lo que convierte el supuesto S3 en un dato medido."),
 ("2 · EXP-02 Alianza con empleadores",f"={SIM('e2_ratioam')}",f"={SIM('e2_incr')}",f"={SIM('e2_costo30')}",f"={SIM('e2_ver')}",
  "Va segundo porque construye un ACTIVO, no una campaña: el convenio se firma una vez y sigue produciendo durante meses. Su CAC a 30 días es malo por definición, porque carga entera la firma del convenio en un solo mes. Su métrica de decisión a 30 días es la tasa de activación, no el CAC."),
 ("3 · EXP-03 El comprador trae al siguiente",f"={SIM('e3_ratiov')}",f"={SIM('e3_incr')}",f"={SIM('e3_costo')}",f"={SIM('e3_ver')}",
  "Va tercero por dependencia, no por calidad: no tiene audiencia propia y se alimenta de los compradores que producen los dos primeros. Es la apuesta del portafolio y su valor real es informativo: mide si el producto retiene lo suficiente para que el crecimiento se pague solo.")]:
    row_vals(ws,r,[lab,ratio,incr,costo,ver,razon],[None,MULT,NUM1,MON,None,None],bold=False,h=96,align_top=True); r+=1
r+=1
sec(ws,r,"2. REPARTO DEL PRESUPUESTO DE S/ 4.000"); r+=1
hdr(ws,r,["Destino","Monto","% del total","","","Criterio"]); r+=1
for lab,f,crit in [
 ("EXP-01 Base libre por WhatsApp",f"={SIM('e1_costo')}","El canal con mejor LTV/CAC recibe el gasto que puede absorber sin degradar la lectura: el límite no es el presupuesto, es el tamaño de la base contactable."),
 ("EXP-02 Alianza con empleadores",f"={SIM('e2_costo30')}","Es la partida más grande porque incluye la firma de 3 convenios, que es inversión en un activo reutilizable, más el mes sin costo otorgado."),
 ("EXP-03 Referidos, dos generaciones",f"={SIM('e3_costo')}","Acotado por el tope de comisiones. Deliberadamente pequeño: es un piloto para medir k y retención, no un canal para escalar todavía."),
 ("Instrumentación y medición",f"={SIM('t_instr')}","Saldo del asignable. Tablero de lectura, árbol de referidos y una sonda pequeña de CPL en medio pagado cuyo único fin es medir el costo real por lead de Reevalúa, no adquirir."),
 ("Reserva",f"={S('reserva')}","20% del total, exigido por el enunciado. Primer uso previsto: ampliar EXP-01 si pasa su umbral, porque es el canal con mejor retorno marginal.")]:
    row_vals(ws,r,[lab,f,f"=B{r}/{S('presup')}",None,None,crit],[None,MON,PCT,None,None,None],h=46,align_top=True); r+=1
row_vals(ws,r,["TOTAL",f"=SUM(B{r-5}:B{r-1})",f"=B{r}/{S('presup')}",None,None,
  "Cálculo:  = suma de las cinco partidas. Debe cuadrar exactamente con los S/ 4.000 del enunciado."],[None,MON,PCT,None,None,None],bold=True,fill=F_TOT,h=26); r+=1
row_vals(ws,r,["¿Cuadra con el presupuesto del caso?",f'=IF(ROUND(B{r-1}-{S("presup")},2)=0,"SÍ, cuadra exacto","NO — diferencia de "&TEXT(B{r-1}-{S("presup")},"#,##0.00"))',None,None,None,
  "Chequeo automático. Si cambias cualquier parámetro y el plan deja de cuadrar, esta celda lo avisa."],[None,None,None,None,None,None],bold=True,fill=F_ALERT,h=26); r+=1
r+=1
sec(ws,r,"3. LECTURA DEL PROGRAMA COMPLETO"); r+=1
hdr(ws,r,["Indicador","Bajo","Base","Alto","Unidad","Lectura"]); r+=1
for lab,k,fmt,lect in [
 ("Pagos incrementales totales","t_incr",NUM1,"Primeras suscripciones a Reevalúa+ atribuibles al programa en 30 días, ya descontado lo que habría ocurrido sin campaña."),
 ("CAC mezclado a 30 días","t_cac",MON,"Carga entera la firma de los convenios y la construcción del programa de referidos en el primer mes. Es la lectura más dura."),
 ("LTV / CAC a 30 días","t_ratio",MULT,"Por debajo del umbral en el escenario base. No porque los canales sean malos, sino porque los costos de arranque se pagan una vez y se cargan a un solo mes."),
 ("Costo del programa EN RÉGIMEN","g_costo",MON,"Excluye la firma del convenio y la construcción del programa, que no se repiten."),
 ("CAC mezclado EN RÉGIMEN","g_cac",MON,"Queda por debajo del CAC techo de S/ 16 que fija la hoja Supuestos."),
 ("LTV / CAC EN RÉGIMEN","g_ratio",MULT,"CONCLUSIÓN DEL CASO: en régimen el programa supera el umbral de 1,5x. Lo que vuelve negativo el mes 1 son los costos de arranque, no la economía de los canales."),
 ("Meses de retención necesarios en régimen","g_meses",NUM1,"Si queda por debajo de los 2 meses que fija el enunciado, el programa se paga con la retención ya supuesta. En el escenario base queda en 1,9 meses: cabe, pero sin holgura."),
 ("Margen después de adquisición en régimen","g_mda",MON,"Margen que queda después de pagar la adquisición, una vez el programa en marcha."),
 ("VEREDICTO EN RÉGIMEN","g_ver",None,"Es la lectura con la que pediría el siguiente tramo de presupuesto a la gerencia.")]:
    row_vals(ws,r,[lab,f"={SIM(k,'B')}",f"={SIM(k)}",f"={SIM(k,'D')}",
                   "S/" if fmt==MON else ("x" if fmt==MULT else ("meses" if "retención" in lab else "")),lect],
             [None,fmt,fmt,fmt,None,None],bold=("VEREDICTO" in lab or "RÉGIMEN" in lab),
             fill=F_KEY if "RÉGIMEN" in lab else None,h=42,align_top=True); r+=1
r+=1
sec(ws,r,"4. LAS TRES DECISIONES QUE TOMARÍA EL DÍA 30"); r+=1
for n,txt in [
 ("Decisión 1 — ESCALAR EXP-01","Es el único canal que pasa su umbral con holgura en el escenario base (1,86x). Ampliar a la base contactable restante con la reserva, y bajar el holdout del 20% al 10% una vez medida la tasa espontánea, para liberar alcance sin perder la capacidad de leer incrementalidad."),
 ("Decisión 2 — AJUSTAR EXP-02 cambiando el tamaño, no el mensaje","El modelo muestra que la palanca de este canal es el número de colaboradores por convenio, no la tasa de conversión: pasar de 400 a 500 colaboradores por empresa sube el LTV/CAC amortizado de 1,30x a cerca de 1,48x, mientras que sumar más empresas de 400 lo deja igual. El siguiente tramo va a empresas de 500+ colaboradores, no a más empresas."),
 ("Decisión 3 — NO escalar EXP-03 todavía, y medir retención","El canal funciona en volumen (k = 0,29, multiplicador 1,41) pero su comisión está en el techo de lo que admite un LTV de 2 meses. Escalarlo antes de conocer la retención del mes 3 sería comprar crecimiento con margen que todavía no existe. Si la retención sostiene 4 meses, la comisión de S/ 30 que pidió el referidor se vuelve pagable y el canal cambia de categoría."),
 ("Lo que haría en paralelo, aunque el caso no lo pida","Abrir un cuarto frente de retención. Los tres experimentos comparten la misma restricción y ninguno la puede resolver: con 2 meses de vida del cliente, el techo de CAC es S/ 16 y eso descarta de entrada toda adquisición pagada en frío. Mover la retención de 2 a 3 meses sube el LTV de S/ 24 a S/ 36 y relaja el techo a S/ 24, lo que vale más que cualquier optimización de copy en los tres experimentos juntos.")]:
    ws.cell(row=r,column=1,value=n).font=Font(name=ARIAL,size=10,bold=True,color="1F3864")
    ws.cell(row=r,column=1).alignment=Alignment(wrap_text=True,vertical="top")
    ws.cell(row=r,column=2,value=txt).font=Font(name=ARIAL,size=9)
    ws.cell(row=r,column=2).alignment=Alignment(wrap_text=True,vertical="top")
    ws.merge_cells(start_row=r,start_column=2,end_row=r,end_column=6)
    for c in range(1,7): ws.cell(row=r,column=c).border=BOX
    ws.row_dimensions[r].height=76; r+=1
ws.freeze_panes="A5"
wb.save(OUT)
print("Hojas Referidos y Decisión OK")
