# -*- coding: utf-8 -*-
import re, json
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
OUT="/home/claude/caso_reevalua/04_entregable/Matriz_Experimentos_Reevalua_Victor_Morales.xlsx"
REPO="https://github.com/victor-morales-mlc/caso-growth-reevalua"
ARIAL="Arial"
F_HEAD=PatternFill("solid",fgColor="1F3864"); F_SEC=PatternFill("solid",fgColor="D9E2F3")
F_Q=PatternFill("solid",fgColor="F2F2F2"); F_KEY=PatternFill("solid",fgColor="FFF2CC")
F_AI=PatternFill("solid",fgColor="EAF3EA"); F_ME=PatternFill("solid",fgColor="EDF1F8")
F_DESC=PatternFill("solid",fgColor="FCE4D6")
THIN=Side(style="thin",color="BFBFBF"); BOX=Border(left=THIN,right=THIN,top=THIN,bottom=THIN)
wb=load_workbook(OUT)
if "Chats de IA" in wb.sheetnames: del wb["Chats de IA"]
ws=wb.create_sheet("Chats de IA"); ws.sheet_view.showGridLines=False
ws.column_dimensions['A'].width=22
ws.column_dimensions['B'].width=132

CHATS=[("CHAT-01","EXP-01 · Fila 1","CHAT-01_experimento-1_base-libre-whatsapp.md",
        "P1 Jhoselyn Quispe (principal) · P3 Carmen Loayza (prueba de resistencia)",
        "V1 rechazado por sonar a fraude de «limpieza de Infocorp»; V2 descartado por retener el diagnóstico como anzuelo; V3 aceptado al entregar el dato antes del precio."),
       ("CHAT-02","EXP-02 · Fila 2","CHAT-02_experimento-2_alianza-empleadores.md",
        "P3 Carmen Loayza (principal) · P1 Jhoselyn Quispe (resistencia) · P4 Gabriela Paredes, jefa de RRHH (contraparte del canal)",
        "V1 y V2 rechazados: pedir el beneficio en RRHH equivale a confesar endeudamiento. V3 aceptado al separar aval de activación."),
       ("CHAT-03","EXP-03 · Fila 3","CHAT-03_experimento-3_socio-referidor.md",
        "P2 Marco Antonio Ríos (comprador → referidor) · P1 Jhoselyn Quispe (referida, generación 1)",
        "V1, V2 y V3 descartados: monto irrelevante, rol de «comisionista» e incentivo unilateral. V4 aceptado con logro reencuadrado y comisión declarada.")]

def title(row,text):
    ws.cell(row=row,column=1,value=text).font=Font(name=ARIAL,size=14,bold=True,color="FFFFFF")
    for c in (1,2): ws.cell(row=row,column=c).fill=F_HEAD
    ws.row_dimensions[row].height=24

r=1; title(r,"CHATS DE IA — conversaciones de simulación completas"); r+=1
ws.cell(row=r,column=1,value="Requisito del caso: «Abre chats exclusivos para esta prueba. En una pestaña Chats de IA, pega o enlaza cada conversación de simulación de principio a fin: tus instrucciones, las respuestas, las repreguntas y los intentos descartados. Indica a qué fila corresponde cada chat y verifica que podamos leerlo.»")
ws.cell(row=r,column=1).font=Font(name=ARIAL,size=9,italic=True,color="595959")
ws.cell(row=r,column=1).alignment=Alignment(wrap_text=True,vertical="top")
ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=2); ws.row_dimensions[r].height=40; r+=1
ws.cell(row=r,column=1,value="Las tres conversaciones están PEGADAS COMPLETAS más abajo en esta misma pestaña, de principio a fin, para que se puedan leer sin salir del archivo. Los enlaces del cuadro siguiente apuntan a la misma conversación en el repositorio del proyecto, con historial de versiones. Perfiles ficticios; todo el gasto es simulado; las tasas de compra son supuestos míos a validar en el piloto.")
ws.cell(row=r,column=1).font=Font(name=ARIAL,size=9,bold=True,color="1F3864")
ws.cell(row=r,column=1).alignment=Alignment(wrap_text=True,vertical="top")
ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=2); ws.row_dimensions[r].height=42; r+=2

# ---- cuadro de mapeo ----
ws.cell(row=r,column=1,value="ÍNDICE DE CHATS").font=Font(name=ARIAL,size=11,bold=True,color="1F3864")
for c in (1,2): ws.cell(row=r,column=c).fill=F_SEC; ws.cell(row=r,column=c).border=BOX
r+=1
for cid,fila,fn,perfiles,result in CHATS:
    ws.cell(row=r,column=1,value=f"{cid}\n{fila}").font=Font(name=ARIAL,size=10,bold=True)
    ws.cell(row=r,column=1).alignment=Alignment(wrap_text=True,vertical="center",horizontal="center")
    ws.cell(row=r,column=1).fill=F_KEY; ws.cell(row=r,column=1).border=BOX
    url=f"{REPO}/blob/main/03_chats_ia/{fn}"
    b=ws.cell(row=r,column=2)
    b.value=f"Perfiles usados: {perfiles}\nResultado: {result}\nEnlace en el repositorio: {url}\nTranscripción completa: más abajo en esta misma pestaña."
    b.font=Font(name=ARIAL,size=9); b.alignment=Alignment(wrap_text=True,vertical="center"); b.border=BOX
    ws.row_dimensions[r].height=66; r+=1
r+=2

# ---- transcripciones ----
def est_height(text,width_chars=150,line_h=12.5,minh=15):
    if not text: return minh
    lines=0
    for para in str(text).split("\n"):
        lines += max(1,(len(para)//width_chars)+1)
    return max(minh,min(409,lines*line_h+4))

def put(row,label,text,fill=None,bold=False,size=9,color="000000",indent=0):
    a=ws.cell(row=row,column=1,value=label)
    a.font=Font(name=ARIAL,size=8,bold=True,color="595959")
    a.alignment=Alignment(wrap_text=True,vertical="top",horizontal="right")
    a.border=BOX
    if fill: a.fill=fill
    b=ws.cell(row=row,column=2,value=text)
    b.font=Font(name=ARIAL,size=size,bold=bold,color=color)
    b.alignment=Alignment(wrap_text=True,vertical="top",indent=indent)
    b.border=BOX
    if fill: b.fill=fill
    ws.row_dimensions[row].height=est_height(text)

def flush_quote(row,buf,speaker):
    if not buf: return row
    txt="\n".join(buf).strip().replace("**","")
    if txt:
        if txt.startswith("Nota de método"):
            put(row,"NOTA DE MÉTODO",txt,fill=F_Q,size=8); buf.clear(); return row+1
        if speaker=="ai":
            put(row,"RESPUESTA DE LA IA\n(perfil ficticio)",txt,fill=F_AI); row+=1
        else:
            put(row,"PROMPT\n(Víctor)",txt,fill=F_ME); row+=1
    buf.clear()
    return row

for cid,fila,fn,_,_ in CHATS:
    path=f"/home/claude/caso_reevalua/03_chats_ia/{fn}"
    raw=open(path,encoding="utf-8").read().split("\n")
    ws.cell(row=r,column=1,value=cid).font=Font(name=ARIAL,size=12,bold=True,color="FFFFFF")
    ws.cell(row=r,column=2,value=f"TRANSCRIPCIÓN COMPLETA — {fila}").font=Font(name=ARIAL,size=12,bold=True,color="FFFFFF")
    for c in (1,2): ws.cell(row=r,column=c).fill=F_HEAD
    ws.row_dimensions[r].height=22; r+=1
    buf=[]; speaker="me"; in_table=False; tbuf=[]
    for ln in raw:
        s=ln.rstrip()
        if s.startswith("|"):
            if re.match(r"^\|[\s\-:|]+\|$",s): continue
            cells=[x.strip() for x in s.strip("|").split("|")]
            cells=[c for c in cells if c!=""]
            if cells: tbuf.append(" · ".join(cells).replace("**",""))
            in_table=True; continue
        if in_table and not s.startswith("|"):
            r=flush_quote(r,buf,speaker)
            if tbuf:
                put(r,"CUADRO","\n".join(tbuf),fill=F_Q,size=8); r+=1; tbuf=[]
            in_table=False
        if s.startswith("> "):
            buf.append(s[2:]); continue
        if s==">":
            buf.append(""); continue
        r=flush_quote(r,buf,speaker)
        if s.startswith("## "):
            t=s[3:].replace("**","")
            low=t.lower()
            if "descartado" in low: fillx=F_DESC
            elif "registro" in low or "supuesto" in low: fillx=F_KEY
            else: fillx=F_SEC
            speaker="ai" if "respuesta" in low else ("me" if ("víctor" in low or "instrucción" in low or "mensaje" in low or "turno" in low or "repregunta" in low or "prueba" in low) else speaker)
            put(r,"",t,fill=fillx,bold=True,size=10,color="1F3864"); r+=1
            continue
        if s.startswith("### "):
            put(r,"",s[4:].replace("**",""),bold=True,size=10,color="1F3864"); r+=1; continue
        if s.startswith("# "):
            put(r,"",s[2:].replace("**",""),bold=True,size=11,color="1F3864"); r+=1; continue
        if s.strip() in ("---",""):
            continue
        if s.startswith("**Respuesta:**"):
            speaker="ai"; continue
        if s.startswith("**Víctor:**"):
            put(r,"NOTA DE VÍCTOR",s.replace("**Víctor:**","").strip(),fill=F_DESC,size=9); r+=1
            speaker="me"; continue
        plain=s.replace("**","").replace("_","").strip()
        if plain:
            put(r,"",plain,size=9); r+=1
    r=flush_quote(r,buf,speaker)
    if tbuf: put(r,"CUADRO","\n".join(tbuf),fill=F_Q,size=8); r+=1
    r+=2

ws.freeze_panes="A6"
wb.save(OUT)
print(f"Chats de IA OK — hasta la fila {r}")
