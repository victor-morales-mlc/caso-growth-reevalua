# -*- coding: utf-8 -*-
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import json
OUT="/home/claude/caso_reevalua/04_entregable/Matriz_Experimentos_Reevalua_Victor_Morales.xlsx"
A=json.load(open("/home/claude/scripts/addr_supuestos.json")); R=json.load(open("/home/claude/scripts/addr_sim.json"))
ARIAL="Arial"
F_HEAD=PatternFill("solid",fgColor="1F3864"); F_G1=PatternFill("solid",fgColor="D9E2F3")
F_G2=PatternFill("solid",fgColor="E2EFDA");   F_G3=PatternFill("solid",fgColor="FFF2CC")
F_G4=PatternFill("solid",fgColor="FCE4D6");   F_G5=PatternFill("solid",fgColor="EDEDED")
F_FILL=PatternFill("solid",fgColor="FFFF00")
THIN=Side(style="thin",color="A6A6A6"); BOX=Border(left=THIN,right=THIN,top=THIN,bottom=THIN)
MON='"S/ "#,##0.00'; NUM1='#,##0.0'; NUM0='#,##0'; MULT='0.00"x"'; PCT='0.0%'

wb=load_workbook(OUT); ws=wb.create_sheet("Matriz")
ws.sheet_view.showGridLines=False

SIM=lambda key,col="C": f"Simulación!{col}{R[key]}"

# ---- contenido de las tres filas ----
MSG1=("Hola [nombre]. Reevalúa aquí 👋\n\n"
"Revisamos las 3 deudas que figuran a tu nombre: S/ [total] en total.\n\n"
"La de [entidad] es la que más te está costando — es la de tasa más alta de las tres. "
"Si ordenas pagos, esa va primero.\n"
"Eso te lo decimos gratis, es tu información.\n\n"
"Lo que cobramos (S/ 20 al mes) es el trabajo de después: te armamos el orden de pago completo, "
"te avisamos antes de cada vencimiento y, si decides negociar, hablamos nosotros con la entidad.\n\n"
"No borramos registros. No garantizamos rebajas. Tú autorizas cada paso.\n\n"
"Si quieres, responde 1 y te mando el orden de tus 3 deudas sin costo. Sin compromiso.\n\n"
"— — — VARIANTE B (perfil al día, sin mora) — — —\n"
"Hola [nombre]. Revisamos lo que tienes registrado: [n] productos, S/ [total].\n"
"Con el orden de pagos que llevas hoy, tu meta de [meta] se cumple en [mes lejano].\n"
"Cambiando el orden, llega en [mes cercano]. Eso te lo calculamos gratis.\n"
"Los S/ 20 al mes son el seguimiento: te avisamos cada vencimiento y recalculamos tu fecha cada mes.\n"
"No borramos registros. No garantizamos rebajas. Responde 1 y te mando tu fecha.")

MSG2=("CORREO INSTITUCIONAL + afiche en comedor + mención en reunión de equipo\n\n"
"Asunto: Un beneficio que la empresa paga en parte y no administra\n\n"
"Estimados colaboradores:\n\n"
"Firmamos un convenio con Reevalúa (Instacash Perú), plataforma peruana de salud financiera "
"con certificación ISO 27001 y SOC 2.\n\n"
"Cómo funciona, en claro:\n"
"• La empresa NO te inscribe, NO recibe listas y NO puede consultar tu información. "
"No sabemos quién usa el beneficio ni quién no.\n"
"• Lo único que hicimos fue negociar el precio: el primer mes es sin costo y luego S/ 20 al mes, "
"que pagas tú directamente a Reevalúa. Cancelas cuando quieras.\n"
"• NO se descuenta por planilla. No pasa por nosotros.\n\n"
"Cómo se activa: escribe la palabra CONVENIO al WhatsApp de Reevalúa [número]. Nada más. "
"No necesitas pedirle nada a nadie aquí.\n\n"
"Qué hace Reevalúa por ti: te muestra todas tus deudas en un solo lugar, te dice cuál conviene pagar primero, "
"te avisa antes de cada vencimiento y, si tú lo autorizas, negocia por ti. "
"No borra registros ni garantiza rebajas.")

MSG3=("MENSAJE AL COMPRADOR (se dispara al cumplir un hito de valor, no en fecha de calendario)\n\n"
"[nombre], pasaste de S/ [cuota antes] a S/ [cuota después] al mes 💪 Esa es tu gestión.\n\n"
"Si quieres que alguien haga lo mismo, mándale esto:\n\n"
"«Mira, yo bajé mi cuota con Reevalúa. Si entras con mi código te dan el primer mes sin costo. "
"A mí me dan S/ [comisión] si te quedas. Te lo paso porque te sirve, no por los [comisión].»\n\n"
"Tu código: [CÓDIGO]\n"
"Tú y él arrancan parejo: él, primer mes sin costo. Tú, S/ [comisión] cuando él haga su primer pago.\n\n"
"— — — PLANTILLA DE LOGRO VARIABLE (el logro se toma del resultado real del usuario) — — —\n"
"• Cerró negociación → «bajé mi cuota de X a Y»\n"
"• Evitó moras → «llevo [n] meses sin atrasarme»\n"
"• Cerró una deuda → «ya cerré una de mis deudas y tengo la carta»\n"
"El mensaje de la 2da generación NUNCA se hereda del referidor: se genera del logro propio. "
"En CHAT-03 el perfil de la generación 2 lo dijo explícitamente: «si me pones a decir que bajé una cuota "
"estaría mintiendo y mis amigas me conocen».")

COLS=[
 # (grupo, encabezado, ancho, [val_exp1, val_exp2, val_exp3], fmt, fill_override)
 ("IDENT","ID",10,["EXP-01","EXP-02","EXP-03"],None,None),
 ("IDENT","Prioridad",10,[1,2,3],NUM0,None),
 ("IDENT","Experimento",34,[
   "Reactivación de base libre por WhatsApp con diagnóstico ya consentido",
   "Alianza con empleadores: la empresa avala pero no inscribe (B2B2C)",
   "El comprador trae al siguiente: referidos con pago por resultado, dos generaciones"],None,None),

 ("IDEA Y MENSAJE","¿A quién le pasa qué?",46,[
   "A la persona que ya consultó su score gratis en Reevalúa y tiene deudas registradas, pero nadie le explicó cuál pagar primero. Caso típico: le rechazaron un crédito y no le dieron el motivo. Se atrasa por olvido de fechas, no por falta de dinero, y cada atraso le suma mora e interés.",
   "Al colaborador de una empresa mediana que necesita ordenar sus finanzas pero no puede pedir ayuda donde trabaja. Si levanta la mano ante RRHH queda señalado como endeudado, y si maneja caja o valores eso le puede costar responsabilidades. Su empleador, a la vez, pierde horas atendiendo adelantos de sueldo y descuentos judiciales en planilla.",
   "Al suscriptor que acaba de obtener un resultado concreto (bajó su cuota, cerró una deuda, dejó de atrasarse) y tiene alrededor gente con el mismo problema. Quiere contar el logro, pero no quiere declarar que estaba endeudado ante proveedores o ante el banco, porque eso le puede cerrar su línea de crédito comercial."],None,None),
 ("IDEA Y MENSAJE","Fuente pública que inspiró el caso de uso",40,[
   "reevalua.com: la web declara cuenta básica gratuita, consulta de score gratis, reporte de deudas y seguimiento por WhatsApp, y reconoce explícitamente el segmento «personas con rechazos crediticios o que evalúan un préstamo» y «personas que quieren una ruta con tareas y seguimiento».",
   "reevalua.com: «Reevalúa para empresas» ya existe como oferta pública dirigida a «empresas que ofrecen el servicio a sus colaboradores». El canal no se inventa en este caso: ya está publicado, lo que se rediseña es su mecánica de activación.",
   "reevalua.com: el flujo público de negociación de deudas culmina en una «carta de no adeudo al cierre», y la web publica el ejemplo ilustrativo de una deuda de S/ 8.000 cerrada en S/ 3.800. Ese cierre documentado es el hito de valor donde se pide el referido."],None,None),
 ("IDEA Y MENSAJE","Recurso adaptado de los cinco referentes",44,[
   "FILA PRIORITARIA — RECURSO ADAPTADO AQUÍ. (1) Par autonomía-control de Dots (OpenAI): cada beneficio de «trabaja solo» va acompañado de «tú apruebas». Se traduce a «nosotros negociamos / tú autorizas cada paso». (2) CTA de acción mínima de Instinct, cuyo «Text Instinct» se vuelve «responde 1»: sin app, sin formulario. (3) Honestidad calibrada presente en Muse, Duet y Dots, los tres reconocen que el producto puede equivocarse: aquí la renuncia regulatoria de Reevalúa («no borramos registros, no garantizamos rebajas») pasa de letra chica a titular de confianza, porque en una categoría contaminada por el fraude de «limpieza de Infocorp» prometer menos genera más credibilidad. Verificado en CHAT-01, turno 3.",
   "Bloque de confianza de Muse (Meta), orientado a controles en manos del usuario y no a promesas técnicas: se adapta como las tres viñetas de «la empresa no te inscribe, no recibe listas, no puede consultar». Más los subtítulos orientados al beneficio de Claude Duet, redactados como frases de resultado y no como nombres de función: por eso el asunto del correo no dice «asesoría financiera» sino «un beneficio que la empresa paga en parte y no administra».",
   "Narrativa de origen de Grok Bot (xAI), el antes y después en primera persona («lo que costó semanas ahora es un chat»), que aquí es «pasé de S/ 1.450 a S/ 980». Más los testimonios con contexto de Claude Duet, que traen nombre, rol y situación concreta en lugar de una opinión genérica: el mensaje del referido no es un testimonio de marca, es el logro propio del referidor contado con sus números."],None,None),
 ("IDEA Y MENSAJE","Mensaje que vería la persona",56,[MSG1,MSG2,MSG3],None,None),
 ("IDEA Y MENSAJE","Hipótesis",42,[
   "SI entrego un dato propio y accionable (cuál de tus deudas es la más cara) antes de nombrar el precio, y vendo el aviso de vencimiento en lugar del reporte de deudas, ENTONCES la base libre convierte a primer pago por encima del 1,2% neto sobre el grupo tratado, con un CAC incremental por debajo del techo de S/ 16.",
   "SI el empleador avala el servicio pero la activación es anónima para él y no toca planilla, ENTONCES la activación supera el 5% del alcance y el paso a primer pago supera el 35%, porque se conserva la confianza prestada por la empresa y se elimina el costo de exposición social del colaborador.",
   "SI pido el referido en el pico de valor, con el mensaje ya redactado, el logro atribuido al usuario y la comisión declarada dentro del texto, ENTONCES al menos el 30% de los compradores activa su código y el factor k supera 0,30, con un CAC variable igual a la comisión más la operación, acotado por contrato."],None,None),

 ("EJECUCIÓN","Canal",26,[
   "WhatsApp Business API. Plantilla de categoría UTILIDAD, no marketing: el mensaje informa al usuario sobre su propia cuenta y sus propias deudas. Esto es lo que mantiene el costo por mensaje en S/ 0,12 y es el supuesto de costo más sensible del experimento.",
   "Empleador como avalista: correo institucional, afiche en comedor y mención en reunión de equipo. La activación ocurre fuera del empleador, por WhatsApp directo a Reevalúa.",
   "WhatsApp del propio suscriptor (mensaje reenviado por él), disparado por evento desde el sistema de Reevalúa."],None,None),
 ("EJECUCIÓN","Audiencia (definición operativa)",38,[
   "Usuarios con cuenta básica y sin Plus, con al menos una deuda registrada, que consultaron su score en los últimos 90 días y tienen número de celular validado. Exclusiones: quienes pidieron no ser contactados y quienes ya tuvieron un intento de cobro fallido.",
   "Colaboradores de las empresas con convenio firmado. Sin segmentación interna: el mensaje llega a toda la planta precisamente para que activar no señale a nadie. Exclusión: ninguna, por diseño.",
   "Todos los compradores de EXP-01 y EXP-02 que alcanzaron un hito de valor verificable en el sistema. Exclusión: quien no tiene hito aún, para no pedir recomendación sin resultado que mostrar."],None,None),
 ("EJECUCIÓN","Control",34,[
   "HOLDOUT ALEATORIO del 20% de la base elegible, sin ningún contacto durante los 30 días, por aleatorización simple sobre el ID de usuario. Es el control más limpio de los tres y el que convierte el supuesto S3 en una medición.",
   "COHORTE DE SEDES O ÁREAS NO INTERVENIDAS dentro de la misma empresa: se despliega en unas sedes y no en otras, comparables en tamaño y perfil salarial. Permite leer incrementalidad sin esperar a conseguir otra empresa.",
   "COMPRADORES ELEGIBLES SIN INVITACIÓN: 20% de los que alcanzan un hito de valor no recibe el pedido de referido. Mide cuántas recomendaciones espontáneas ocurren igual, sin programa ni comisión."],None,None),
 ("EJECUCIÓN","Variante",34,[
   "A: orden de pago + aviso de vencimiento (perfil con mora o con rechazo crediticio). B: meta y plazo, «con lo que haces hoy llegas en [mes]» (perfil al día). La partición es por MOTIVACIÓN, no por demografía, y surgió de CHAT-01 turno 6: el mensaje de deuda ofende al usuario sin mora.",
   "A: énfasis en privacidad («la empresa no ve nada»). B: énfasis en resultado («te avisamos antes de cada vencimiento»). Se prueban en sedes distintas de la misma empresa.",
   "A: comisión de S/ 15 en efectivo. B: S/ 15 más reconocimiento no monetario (acceso anticipado a funciones). Mide si el estatus sustituye parte del incentivo, que es la tensión central del experimento."],None,None),
 ("EJECUCIÓN","Paso 1",32,[
   "Días 1-3: construir la audiencia en SQL, marcar el holdout, precargar el calendario de vencimientos de cada usuario y aprobar las dos plantillas de WhatsApp.",
   "Días 1-12: cerrar 3 convenios. Reunión de 20 minutos con RRHH enfocada en su dolor operativo (adelantos de sueldo y descuentos judiciales), no en bienestar. Dejar por escrito: sin planilla, sin acceso a datos, reporte agregado con piso de 10.",
   "Días 1-5: construir los códigos por usuario, el árbol de referidos con campos de generación, el disparador por hito de valor y el aviso automático al referidor cuando su referido paga."],None,None),
 ("EJECUCIÓN","Paso 2",32,[
   "Día 4: enviar la variante A y la B a mitades iguales del grupo tratado, en tandas de 600 para no saturar el canal ni la bandeja de atención. Primera lectura a las 48 horas.",
   "Días 13-18: desplegar correo, afiche y mención en reunión en las sedes de tratamiento. Nada en las sedes de control. Monitorear que ningún RRHH empiece a inscribir gente por su cuenta, que es el riesgo de ejecución del experimento.",
   "Días 6-30: disparar el pedido de referido en cuanto el sistema registra un hito, con el mensaje generado desde el logro real de ese usuario."],None,None),
 ("EJECUCIÓN","Paso 3",32,[
   "Días 5-30: seguimiento a las 72 horas a quien respondió «1» y no pagó. Cierre el día 30 y comparación contra el holdout.",
   "Días 19-30: medir activaciones por sede, entregar a RRHH el agregado con piso de 10 y cerrar la lectura. El entregable al empleador es lo que sostiene la renovación.",
   "Días 6-30: pagar a las 72 horas de cada primer pago y avisar al referidor. Reconstruir el árbol y calcular k por generación el día 30."],None,None),
 ("EJECUCIÓN","Responsable",26,[
   "Diseño y lectura: yo (growth). Audiencia y holdout: analista de datos. Respuestas entrantes: un agente del equipo de WhatsApp.",
   "Cierre de convenios y charla: yo (growth), con apoyo de la jefatura comercial para la firma. Materiales: diseño. Reporte agregado: analista de datos.",
   "Diseño del incentivo y lectura: yo (growth). Árbol de referidos, disparadores y automatización del pago: desarrollo. Validación de pagos: finanzas."],None,None),
 ("EJECUCIÓN","Costo presupuestado (escenario base)",18,[f"={SIM('e1_costo')}",f"={SIM('e2_costo30')}",f"={SIM('e3_costo')}"],MON,None),
 ("EJECUCIÓN","Fecha de lanzamiento",16,["Día 4","Día 13","Día 6"],None,None),
 ("EJECUCIÓN","Cuándo leería el resultado",24,[
   "Primera señal día 6 (48 h del envío). Lectura de decisión día 30, contra el holdout.",
   "Activación: día 20. Lectura de decisión día 30. El CAC amortizado se relee al mes 3 y al mes 6.",
   "Factor k de la generación 1: día 30. La generación 2 se proyecta al día 30 y se confirma al día 48, por el rezago de 18 días."],None,None),

 ("MÉTRICAS","Métrica primaria",26,[
   "Pagos incrementales de Reevalúa+ sobre el grupo tratado (no pagos brutos).",
   "Tasa de activación por palabra clave sobre el alcance. Es la métrica de decisión a 30 días, no el CAC: ningún convenio amortiza su costo de firma en un mes.",
   "Factor k de la generación 1 y retención del mes 3 de los referidos. El CAC no es la métrica de decisión porque está fijado por contrato."],None,None),
 ("MÉTRICAS","Cómo atribuiría el primer pago",44,[
   "Enlace de pago con parámetro único por usuario (uid + variante + campaña) generado dentro del mensaje; el primer pago se liga a ese uid. Ventana de atribución de 14 días desde el envío. Si el usuario paga por otra vía, se reconcilia por número de celular contra la lista de tratamiento. Un usuario que estaba en el holdout y paga se cuenta como conversión espontánea, nunca como atribuida.",
   "Palabra clave de activación distinta por empresa y por sede (CONVENIO + código de 3 letras), registrada en el primer mensaje entrante. El primer pago se liga a esa palabra clave. La atribución es a nivel de sede, nunca de persona, porque el reporte al empleador es agregado con piso de 10.",
   "Código único por referidor presente en el enlace de alta del referido. El primer pago se liga al código y queda guardado con id_referidor, generacion y fecha_primer_pago. La comisión se paga solo contra primer pago efectivo cobrado, no contra registro: el propio perfil referidor de CHAT-03 prefirió ese diseño porque protege su reputación."],None,None),
 ("MÉTRICAS","Cómo descontaría lo que ocurriría sin campaña",46,[
   "Se mide la conversión del holdout en los mismos 30 días y esa tasa observada se aplica al grupo tratado. Incremental = pagos del tratado − (tasa del holdout × usuarios tratados). El holdout MIDE el supuesto S3 en lugar de asumirlo; el pronóstico de esta hoja usa el supuesto solo porque todavía no hay piloto.",
   "Se compara la tasa de primeros pagos de las sedes intervenidas contra las sedes de control de la misma empresa, pareadas por tamaño y perfil salarial. La diferencia entre ambas es el efecto. Esto neutraliza además cualquier campaña nacional de Reevalúa corriendo en paralelo, que afectaría a las dos sedes por igual.",
   "Se compara la tasa de alta de referidos de los compradores invitados contra los compradores elegibles no invitados. La recomendación espontánea existe sin programa, y lo que se paga es solo el excedente sobre esa base. Adicionalmente, el referido no tenía relación previa con Reevalúa, por lo que su contrafactual es cercano a cero."],None,None),
 ("MÉTRICAS","Pronóstico: pagos incrementales (base)",16,[f"={SIM('e1_incr')}",f"={SIM('e2_incr')}",f"={SIM('e3_incr')}"],NUM1,None),
 ("MÉTRICAS","RESULTADO REAL: pagos incrementales",16,[None,None,None],NUM1,F_FILL),
 ("MÉTRICAS","Desvío vs pronóstico",14,[None,None,None],PCT,None),

 ("SIMULACIÓN (base; detalle y escenarios en la hoja Simulación)","Alcance",14,
   [f"={SIM('e1_trat')}",f"={SIM('e2_alcance')}",f"={SIM('e3_invit')}"],NUM0,None),
 ("SIMULACIÓN (base; detalle y escenarios en la hoja Simulación)","Pagos adicionales — BAJO",14,
   [f"={SIM('e1_incr','B')}",f"={SIM('e2_incr','B')}",f"={SIM('e3_incr','B')}"],NUM1,None),
 ("SIMULACIÓN (base; detalle y escenarios en la hoja Simulación)","Pagos adicionales — BASE",14,
   [f"={SIM('e1_incr')}",f"={SIM('e2_incr')}",f"={SIM('e3_incr')}"],NUM1,None),
 ("SIMULACIÓN (base; detalle y escenarios en la hoja Simulación)","Pagos adicionales — ALTO",14,
   [f"={SIM('e1_incr','D')}",f"={SIM('e2_incr','D')}",f"={SIM('e3_incr','D')}"],NUM1,None),
 ("SIMULACIÓN (base; detalle y escenarios en la hoja Simulación)","Ingreso incremental",16,
   [f"={SIM('e1_ing')}",f"={SIM('e2_ing')}",f"={SIM('e3_ing')}"],MON,None),
 ("SIMULACIÓN (base; detalle y escenarios en la hoja Simulación)","CAC incremental",16,
   [f"={SIM('e1_cac')}",f"={SIM('e2_cacam')}",f"={SIM('e3_cacv')}"],MON,None),
 ("SIMULACIÓN (base; detalle y escenarios en la hoja Simulación)","LTV / CAC",13,
   [f"={SIM('e1_ratio')}",f"={SIM('e2_ratioam')}",f"={SIM('e3_ratiov')}"],MULT,None),
 ("SIMULACIÓN (base; detalle y escenarios en la hoja Simulación)","Margen después de adquisición",18,
   [f"={SIM('e1_mda')}",f"={SIM('e2_mdaam')}",f"={SIM('e3_mda')}"],MON,None),
 ("SIMULACIÓN (base; detalle y escenarios en la hoja Simulación)","Base de la lectura de CAC",30,[
   "CAC directo a 30 días: el experimento no tiene costos de arranque reutilizables.",
   "CAC AMORTIZADO sobre 6 meses de vida del convenio. A 30 días el CAC es de S/ 46,58 y el LTV/CAC de 0,52, porque la firma del convenio se paga una vez y sirve para muchos meses. Juzgarlo a 30 días mataría un activo reutilizable.",
   "CAC VARIABLE (comisión + operación), excluyendo el costo irrepetible de construir el programa. Con la construcción incluida el LTV/CAC baja a 0,92."],None,None),

 ("DECISIÓN","Umbral para ESCALAR",30,[
   "LTV/CAC ≥ 1,5x Y al menos 35 pagos incrementales Y tasa de respuesta ≥ 8%.",
   "Tasa de activación ≥ 5% Y LTV/CAC amortizado ≥ 1,5x Y ninguna empresa exigiendo descuento por planilla.",
   "LTV/CAC variable ≥ 1,5x Y factor k ≥ 0,30 Y retención del mes 3 de los referidos ≥ 60%."],None,None),
 ("DECISIÓN","Umbral para AJUSTAR",30,[
   "LTV/CAC entre 1,0x y 1,5x. Ajuste previsto: subir la tasa de respuesta antes que el gasto — reescribir el primer renglón y mover el horario de envío, que no cuestan nada.",
   "LTV/CAC amortizado entre 1,0x y 1,5x, o activación entre 2% y 5%. Ajuste previsto: subir colaboradores por convenio antes que número de convenios. La palanca de este canal es el tamaño de la empresa, no la tasa de conversión.",
   "LTV/CAC variable entre 1,0x y 1,5x, o k entre 0,10 y 0,30. Ajuste previsto: mover el momento del pedido y la plantilla de logro antes de tocar la comisión."],None,None),
 ("DECISIÓN","Umbral para PARAR",30,[
   "LTV/CAC < 1,0x, o tasa de respuesta < 4%, o más de 3 reportes de spam por cada 1.000 envíos. El riesgo de reputación del canal propio pesa más que el resultado de un experimento.",
   "Activación < 2% (el canal no tiene demanda real), o cualquier empresa condicionando la firma al descuento por planilla, o una solicitud de datos individuales de colaboradores.",
   "k < 0,10, o cualquier señal de que los referidores están forzando altas para cobrar comisión. En ese caso se para el programa, no se recorta la comisión."],None,None),
 ("DECISIÓN","Veredicto automático (escenario base)",20,[
   f"={SIM('e1_ver')}",f"={SIM('e2_ver')}",f"={SIM('e3_ver')}"],None,None),
 ("DECISIÓN","Cuánto pondría en el siguiente tramo",34,[
   "S/ 1.200 (reserva de S/ 800 + saldo de instrumentación de S/ 283, redondeado): ampliar a la base contactable restante y al siguiente corte de score. Reducir el holdout del 20% al 10% una vez medida la tasa espontánea, para liberar alcance sin perder la lectura.",
   "S/ 1.050 para 3 convenios más, pero priorizando empresas de 500+ colaboradores en lugar de más empresas pequeñas: el modelo muestra que pasar de 400 a 500 colaboradores por convenio sube el LTV/CAC amortizado de 1,30x a cerca de 1,48x, mientras que sumar empresas de 400 lo deja igual.",
   "Nada adicional hasta tener la retención del mes 3. Si k ≥ 0,30 y la retención sostiene un LTV de 4 meses, el tramo que pide la celda «tramo adicional requerido» de la hoja Simulación llega a S/ 5.092 en el escenario alto, y recién ahí la comisión de S/ 30 que pidió el referidor se vuelve pagable."],None,None),
 ("DECISIÓN","Cómo un comprador trae al siguiente y cómo sigo dos generaciones",56,[
   "Alimenta la generación 0 de EXP-03: todo comprador de esta fila recibe el pedido de referido al alcanzar su primer hito de valor. Ver el detalle del mecanismo en la fila EXP-03 y el árbol completo en la hoja «Referidos 2 generaciones».",
   "Alimenta la generación 0 de EXP-03 igual que EXP-01, con una salvededad: el referido de un colaborador suele ser un compañero de la misma empresa, de modo que la generación 2 de este canal refuerza la activación del convenio y mejora el agregado que se reporta a RRHH.",
   "MECANISMO: cada suscriptor recibe un código propio (p. ej. MARCO2026). El pedido se dispara al cumplir un hito de valor verificable en el sistema (acuerdo cerrado, carta de no adeudo, segunda mora evitada), nunca en fecha de calendario. El mensaje llega pre-redactado, con el logro real del usuario y la comisión declarada dentro del texto, y premia a ambas partes: el referido recibe el primer mes sin costo y el referidor S/ 15 cuando el referido hace su PRIMER PAGO EFECTIVO, no cuando se registra.\n\nSEGUIMIENTO DE DOS GENERACIONES: cada alta guarda codigo_usado, id_referidor, generacion y fecha_primer_pago. G0 = comprador originado por EXP-01 o EXP-02. G1 = quien entra con el código de un G0 y paga. G2 = quien entra con el código de un G1 y paga. Con esos cuatro campos se reconstruye el árbol y se calcula k por generación: k = referidos pagados ÷ compradores de la generación anterior.\n\nLECTURA: G1 al día 30; G2 se proyecta al día 30 y se confirma al día 48, porque en CHAT-03 el rezago observado entre el primer pago y la disposición a referir fue de 18 días. En el escenario base k = 0,29, por lo que el bucle decae y el multiplicador total es 1 ÷ (1 − k) = 1,41: cada comprador de origen termina trayendo 0,41 compradores más entre todas las generaciones.\n\nLO QUE k NO HACE: k no cambia el CAC unitario, porque a cada referidor se le paga igual sea de la generación que sea. Lo que cambia es el volumen, y con él el reparto de los costos fijos de EXP-01 y EXP-02 entre más compradores totales. Ver la lectura en régimen al final de la hoja Simulación."],None,None),
]

# ---- escribir ----
# fila 1 titulo, 2 nota, 4 grupos, 5 encabezados, 6-8 datos
ws.cell(row=1,column=1,value="MATRIZ DE EXPERIMENTOS DE GROWTH — Reevalúa+ Perú   |   un experimento por fila, ordenadas por prioridad").font=Font(name=ARIAL,size=14,bold=True,color="FFFFFF")
for col in range(1,len(COLS)+1): ws.cell(row=1,column=col).fill=F_HEAD
ws.row_dimensions[1].height=24
ws.cell(row=2,column=1,value="Las celdas numéricas son fórmulas que leen la hoja Simulación, que a su vez lee el panel de la hoja Supuestos. Las celdas en amarillo son para llenar con el resultado real del piloto. Cambia un parámetro en Supuestos y toda esta fila se actualiza.").font=Font(name=ARIAL,size=9,italic=True,color="595959")
ws.row_dimensions[2].height=16

GFILL={"IDENT":F_G5,"IDEA Y MENSAJE":F_G1,"EJECUCIÓN":F_G2,"MÉTRICAS":F_G3,
       "SIMULACIÓN (base; detalle y escenarios en la hoja Simulación)":F_G4,"DECISIÓN":F_G5}

prev=None; start=1
for i,(grupo,enc,w,vals,fmt,ovf) in enumerate(COLS,start=1):
    L=get_column_letter(i); ws.column_dimensions[L].width=w
    # encabezado de columna
    c=ws.cell(row=5,column=i,value=enc)
    c.font=Font(name=ARIAL,size=9,bold=True); c.fill=GFILL[grupo]; c.border=BOX
    c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
    # datos
    for j,v in enumerate(vals):
        d=ws.cell(row=6+j,column=i,value=v)
        d.font=Font(name=ARIAL,size=9)
        d.border=BOX
        d.alignment=Alignment(wrap_text=True,vertical="top")
        if fmt: d.number_format=fmt
        if ovf is not None: d.fill=ovf
        if enc=="Veredicto automático (escenario base)":
            d.font=Font(name=ARIAL,size=10,bold=True)
            d.alignment=Alignment(horizontal="center",vertical="center")
    # banda de grupo
    if grupo!=prev:
        if prev is not None:
            ws.merge_cells(start_row=4,start_column=start,end_row=4,end_column=i-1)
        prev=grupo; start=i
    gc=ws.cell(row=4,column=start,value=prev)
    gc.font=Font(name=ARIAL,size=10,bold=True,color="1F3864")
    gc.alignment=Alignment(horizontal="center",vertical="center")
    for k in range(start,i+1):
        ws.cell(row=4,column=k).fill=GFILL[grupo]; ws.cell(row=4,column=k).border=BOX
ws.merge_cells(start_row=4,start_column=start,end_row=4,end_column=len(COLS))
ws.row_dimensions[4].height=18; ws.row_dimensions[5].height=42
for j in range(3): ws.row_dimensions[6+j].height=300

# desvio: formula que compara real vs pronostico
col_pron=[i for i,(g,e,*_ ) in enumerate(COLS,start=1) if e=="Pronóstico: pagos incrementales (base)"][0]
col_real=col_pron+1; col_desv=col_pron+2
for j in range(3):
    r=6+j
    ws.cell(row=r,column=col_desv,value=f'=IF(OR({get_column_letter(col_real)}{r}="",{get_column_letter(col_pron)}{r}=0),"pendiente",{get_column_letter(col_real)}{r}/{get_column_letter(col_pron)}{r}-1)')
    ws.cell(row=r,column=col_desv).number_format=PCT
    ws.cell(row=r,column=col_desv).alignment=Alignment(horizontal="center",vertical="center")
    ws.cell(row=r,column=col_desv).border=BOX
    ws.cell(row=r,column=col_desv).font=Font(name=ARIAL,size=9)

ws.freeze_panes="D6"
wb.save(OUT)
print(f"Matriz OK — {len(COLS)} columnas, 3 filas de experimento")
