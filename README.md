# Matriz de experimentos de growth — Reevalúa+ Perú

Prueba en casa del proceso de selección para **Gerente de Marketing de Crecimiento** de Reevalúa (Instacash Perú S.A.C.).

**Víctor Waldir Morales Mallaupoma** · victor.moramall@gmail.com · [linkedin.com/in/victor-morales21](https://linkedin.com/in/victor-morales21)
Elaborado entre el 2 y el 3 de diciembre de 2026.

---

## La tesis, en un párrafo

El enunciado fija el LTV de margen en **S/ 24** (S/ 12 al mes × 2 meses). Con un umbral de LTV/CAC de 1,5x, eso pone el techo de CAC en **S/ 16**. Un lead pagado en frío en Perú cuesta entre S/ 3 y S/ 8 y convierte a primer pago entre 1% y 3%, lo que deja el CAC entre S/ 100 y S/ 800: entre 6 y 50 veces por encima del techo.

**La adquisición pagada en frío no puede ser el motor de las primeras suscripciones.** Los tres experimentos se apoyan en las únicas tres palancas que respetan la restricción: la base propia, la distribución prestada por una alianza y el pago por resultado. El medio pagado entra una sola vez, con S/ 283, y no para adquirir sino para *medir* el CPL real de Reevalúa.

## Los tres experimentos

| # | Experimento | Control | Costo | LTV/CAC | Veredicto |
|---|---|---|---|---|---|
| 1 | **Base libre por WhatsApp** — reactiva a quien ya consultó su score gratis; entrega el diagnóstico antes de nombrar el precio | Holdout aleatorio 20% | S/ 735 | **1,86x** | **ESCALAR** |
| 2 | **Alianza con empleadores** — la empresa avala pero no inscribe; activación anónima, sin planilla | Sedes no intervenidas | S/ 1.453 | 1,30x *(amortizado)* | AJUSTAR |
| 3 | **El comprador trae al siguiente** — referidos contra primer pago efectivo, dos generaciones | Compradores sin invitación | S/ 729 | 1,40x *(variable)* | AJUSTAR |
| — | Instrumentación y medición | — | S/ 283 | — | — |
| — | Reserva (20%) | — | S/ 800 | — | — |
| | **TOTAL** | | **S/ 4.000** | **1,55x** *(en régimen)* | **ESCALAR** |

## Los tres hallazgos

**1 · En esta categoría, prometer menos vende más.** El perfil simulado leyó «negociamos tus deudas por ti» como el fraude de «limpieza de Infocorp». Lo que bajó la desconfianza fue la frase contraria: *«no borramos registros, no garantizamos rebajas»*. Textual del perfil: «el que me promete menos me da más confianza». Reevalúa ya hace esa renuncia por obligación regulatoria; la decisión de copy es convertirla en titular.

**2 · El canal del empleador resuelve la desconfianza y crea un problema peor.** Ambos perfiles rechazaron el beneficio porque *pedirlo* es confesar que estás endeudado. El perfil que maneja caja chica vio riesgo laboral directo. Rediseño: la empresa avala y **no inscribe**, activación anónima por palabra clave, prohibición de descuento por planilla y reporte agregado con piso de 10.

**3 · Los referidos no son un problema de adquisición, son un problema de retención.** Con LTV de S/ 24 el techo de comisión es **S/ 14**; el referidor simulado pidió S/ 25–30. Esa brecha no se cierra con copy ni con más generaciones —el factor k cambia el volumen, no el CAC unitario— sino con retención: con un mes más de vida del cliente el techo salta a S/ 22.

---

## Contenido del repositorio

| Carpeta | Qué hay |
|---|---|
| [`03_entregable/`](03_entregable/) | **El entregable principal:** `Matriz_Experimentos_Reevalua_Victor_Morales.xlsx` — 9 pestañas, 369 fórmulas, cero errores, sin macros. |
| [`04_expediente/`](04_expediente/) | **Expediente de proyecto en PDF** (29 páginas) bajo el marco del PMBOK 8: acta, planificación por dominios, bitácora de trabajo con IA, control de cambios, 27 decisiones con sus alternativas descartadas, 10 riesgos y trazabilidad. Incluye además un documento de **fundamentos** (13 páginas) con la aritmética reproducible de cada cifra, el porqué de los siete canales descartados y las veintiuna preguntas difíciles con su respuesta. |
| [`02_chats_ia/`](02_chats_ia/) | **Las tres conversaciones de simulación completas**, de principio a fin, con los cinco intentos descartados. También están pegadas íntegras dentro del Excel. |
| [`01_investigacion/`](01_investigacion/) | Síntesis de las fuentes públicas: Reevalúa y los cinco referentes del enunciado. |
| [`05_scripts/`](05_scripts/) | Los scripts de Python que **regeneran el libro de cálculo desde cero**. El modelo no es solo recalculable: es reproducible. |

## Los chats de IA

| Chat | Fila | Perfiles | Qué pasó |
|---|---|---|---|
| [CHAT-01](02_chats_ia/CHAT-01_experimento-1_base-libre-whatsapp.md) | EXP-01 | Jhoselyn (asistente administrativa) · Carmen (docente) | V1 rechazado por sonar a fraude; **V2 descartado** por retener el diagnóstico como anzuelo; V3 aceptado al dar el dato antes del precio. |
| [CHAT-02](02_chats_ia/CHAT-02_experimento-2_alianza-empleadores.md) | EXP-02 | Carmen · Jhoselyn · Gabriela (jefa de RRHH) | V1 y **V2 descartados**: pedir el beneficio en RRHH equivale a confesar endeudamiento. V3 aceptado al separar aval de activación. |
| [CHAT-03](02_chats_ia/CHAT-03_experimento-3_socio-referidor.md) | EXP-03 | Marco (taller mecánico) · Jhoselyn (referida, G1) | **V1, V2 y V3 descartados**: monto irrelevante, rol de comisionista e incentivo unilateral. V4 aceptado con logro reencuadrado. |

## Una corrección que quedó registrada

A mitad del trabajo concluí que *«el canal de referidos solo se sostiene si existe la segunda generación»*. Al construir el modelo resultó falso: **el factor k no cambia el CAC unitario**, porque a cada referidor se le paga igual sea de la generación que sea. La corrección y sus consecuencias están documentadas en el §6.1 del expediente. Queda escrita porque un registro de decisiones del que se borran los errores no sirve para decidir — y porque era del tipo más peligroso: una conclusión que sonaba sofisticada y que nadie habría cuestionado en una presentación.

---

## Notas de alcance

- Toda la información sobre Reevalúa proviene de **fuentes públicas** (sitio oficial, términos y condiciones, política de privacidad).
- Los cuatro perfiles de consumidor son **ficticios**.
- **Todo el gasto es simulado.**
- Las tasas de compra son **supuestos propios**, declarados como tales, a validar en el piloto. La simulación con IA sirvió para encontrar objeciones y descartar versiones, no para estimar tasas.
- El enunciado del caso no se reproduce en este repositorio por ser material de la empresa convocante.
- PMBOK es una marca registrada del Project Management Institute. Este trabajo no está avalado por el PMI.
