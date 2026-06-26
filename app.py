import os
import io
from datetime import datetime, timedelta
from functools import wraps

from flask import (Flask, render_template, request, redirect,
                   url_for, session, send_file, flash)
from werkzeug.security import generate_password_hash, check_password_hash

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────────────────────────────────────
app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "lmc-sped-2026-chave-secreta")
app.permanent_session_lifetime = timedelta(hours=8)

# ── Usuários (em produção use banco de dados)
# Para adicionar usuários: gere o hash com generate_password_hash("senha")
USUARIOS = {
    "admin": {
        "senha_hash": generate_password_hash(os.environ.get("SENHA_ADMIN", "admin123")),
        "nome": "Administrador",
        "perfil": "admin",
    },
    "usuario1": {
        "senha_hash": generate_password_hash(os.environ.get("SENHA_USER1", "user123")),
        "nome": "Usuária 1",
        "perfil": "user",
    },
}

# ─────────────────────────────────────────────────────────────────────────────
# DECORADOR DE LOGIN
# ─────────────────────────────────────────────────────────────────────────────
def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if "usuario" not in session:
            flash("Faça login para continuar.", "warning")
            return redirect(url_for("login"))
        return f(*args, **kwargs)
    return decorated

# ─────────────────────────────────────────────────────────────────────────────
# ROTAS DE AUTENTICAÇÃO
# ─────────────────────────────────────────────────────────────────────────────
@app.route("/", methods=["GET", "POST"])
def login():
    if "usuario" in session:
        return redirect(url_for("index"))

    erro = None
    if request.method == "POST":
        user = request.form.get("usuario", "").strip().lower()
        senha = request.form.get("senha", "")
        if user in USUARIOS and check_password_hash(USUARIOS[user]["senha_hash"], senha):
            session.permanent = True
            session["usuario"] = user
            session["nome"] = USUARIOS[user]["nome"]
            return redirect(url_for("index"))
        erro = "Usuário ou senha incorretos."

    return render_template("login.html", erro=erro)


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


# ─────────────────────────────────────────────────────────────────────────────
# ROTA PRINCIPAL
# ─────────────────────────────────────────────────────────────────────────────
@app.route("/sistema")
@login_required
def index():
    return render_template("index.html", nome=session.get("nome"))


# ─────────────────────────────────────────────────────────────────────────────
# ROTA DE PROCESSAMENTO
# ─────────────────────────────────────────────────────────────────────────────
@app.route("/processar", methods=["POST"])
@login_required
def processar():
    arq_ant = request.files.get("ant")
    arq_atu = request.files.get("atu")

    if not arq_ant or not arq_atu:
        flash("Selecione os dois arquivos SPED.", "danger")
        return redirect(url_for("index"))

    try:
        bytes_ant = arq_ant.read()
        bytes_atu = arq_atu.read()

        d_ant   = ler_sped_bytes(bytes_ant)
        d_atu   = ler_sped_bytes(bytes_atu)
        conf_m  = confronto_mensal(d_ant, d_atu)
        d_mai   = confronto_diario(d_atu)
        neg_abr = verificar_negativos_bytes(bytes_ant)
        neg_mai = verificar_negativos_bytes(bytes_atu)
        vc_mai  = verificar_versao_capacidade(d_atu)

        wb = openpyxl.Workbook()
        ws1 = wb.active; ws1.title = "Resumo"
        aba_resumo(ws1, conf_m, d_mai, d_ant, d_atu, neg_abr, neg_mai, vc_mai)
        ws2 = wb.create_sheet("Confronto Meses")
        aba_mensal(ws2, conf_m)
        ws3 = wb.create_sheet("Comparativo Diário")
        aba_diario(ws3, d_mai)

        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)

        nome_ant = arq_ant.filename.replace(".txt", "")
        nome_atu = arq_atu.filename.replace(".txt", "")
        nome_saida = f"Relatorio_LMC_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

        return send_file(
            buf,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name=nome_saida,
        )

    except Exception as e:
        flash(f"Erro ao processar: {str(e)}", "danger")
        return redirect(url_for("index"))


# ─────────────────────────────────────────────────────────────────────────────
# LÓGICA LMC (igual ao script Python local)
# ─────────────────────────────────────────────────────────────────────────────
C_AZUL_ESC = "1F3864"; C_AZUL_MED = "2E75B6"
C_VERDE_BG = "C6EFCE"; C_VERDE_FG = "375623"
C_VERM_BG  = "FFC7CE"; C_VERM_FG  = "9C0006"
C_AMAR_BG  = "FFEB9C"; C_AMAR_FG  = "7D6608"
C_CINZA    = "D9D9D9"
NF = "#,##0.000"
VERSAO_OBRIGATORIA = "020"

def _brd():
    s = Side(style="thin", color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)

def _fl(v):
    return float(v.strip().replace(",", ".")) if v.strip() else 0.0

def _dt(s):
    s = s.strip()
    return datetime.strptime(s, "%d%m%Y").date() if len(s) == 8 else None

def _st(dif):
    if dif is None: return "⚠️ AUSENTE"
    return "✅ OK" if dif == 0 else "❌ DIVERGÊNCIA"

def _row_bg(status):
    return {"✅ OK": C_VERDE_BG, "❌ DIVERGÊNCIA": C_VERM_BG, "⚠️ AUSENTE": C_AMAR_BG}.get(status)

def _brd_cel(ws, r, c, val, bg=None, fg="000000", bold=False, sz=10,
             align="center", wrap=False, fmt=None):
    cel = ws.cell(row=r, column=c, value=val)
    cel.font = Font(name="Arial", size=sz, bold=bold, color=fg)
    cel.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    cel.border = _brd()
    if bg:  cel.fill = PatternFill("solid", start_color=bg)
    if fmt: cel.number_format = fmt
    return cel

def _ch(ws, r, c, val, bg=C_AZUL_ESC, fg="FFFFFF", sz=10):
    cel = ws.cell(row=r, column=c, value=val)
    cel.font = Font(name="Arial", bold=True, color=fg, size=sz)
    cel.fill = PatternFill("solid", start_color=bg)
    cel.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cel.border = _brd()
    return cel

def _dc(ws, r, c, val, fmt=None, bg=None):
    return _brd_cel(ws, r, c, val, bg=bg, fmt=fmt)

def _sc(ws, r, c, status):
    mapa = {
        "✅ OK":             (C_VERDE_BG, C_VERDE_FG),
        "❌ DIVERGÊNCIA":    (C_VERM_BG,  C_VERM_FG),
        "⚠️ AUSENTE":       (C_AMAR_BG,  C_AMAR_FG),
        "❌ AUSENTE":        (C_VERM_BG,  C_VERM_FG),
        "⚠️ INCONSISTENTE": (C_AMAR_BG,  C_AMAR_FG),
        "❌ INVÁLIDA":       (C_VERM_BG,  C_VERM_FG),
    }
    bg, fg = mapa.get(status, (C_CINZA, "000000"))
    cel = ws.cell(row=r, column=c, value=status)
    cel.font = Font(name="Arial", bold=True, size=10, color=fg)
    cel.fill = PatternFill("solid", start_color=bg)
    cel.alignment = Alignment(horizontal="center", vertical="center")
    cel.border = _brd()
    return cel

def _titulo(ws, r, texto, n, sz=12):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=n)
    c = ws.cell(row=r, column=1, value=texto)
    c.font = Font(name="Arial", bold=True, size=sz, color="FFFFFF")
    c.fill = PatternFill("solid", start_color=C_AZUL_ESC)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[r].height = 26
    return c

def _subtit(ws, r, texto, n):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=n)
    c = ws.cell(row=r, column=1, value=texto)
    c.font = Font(name="Arial", bold=True, size=10, color="FFFFFF")
    c.fill = PatternFill("solid", start_color=C_AZUL_MED)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[r].height = 20
    return c


# ── Leitura ──────────────────────────────────────────────────────────────────
def ler_sped_bytes(data):
    text  = data.decode("latin-1", errors="replace")
    tanques = {}; bicos = {}; info = {}
    data_atual = None
    tanque_mapa = {}; bico_mapa = {}

    for linha in text.splitlines():
        c = linha.strip().split("|")
        if len(c) < 2: continue
        tp = c[1]

        if tp == "0000":
            info = {"versao": c[2].strip() if len(c)>2 else "",
                    "razao":  c[6].strip() if len(c)>6 else "",
                    "cnpj":   c[7].strip() if len(c)>7 else "",
                    "dt_ini": c[4].strip() if len(c)>4 else "",
                    "dt_fin": c[5].strip() if len(c)>5 else ""}

        elif tp == "1300":
            data_atual  = _dt(c[3]) if len(c)>3 else None
            tanque_raw  = c[2].strip()
            if tanque_raw not in tanque_mapa:
                tanque_mapa[tanque_raw] = str(len(tanque_mapa) + 1)
            tanque = tanque_mapa[tanque_raw]
            if not data_atual: continue
            tanques[(tanque, data_atual)] = {
                "tanque": tanque, "data": data_atual,
                "est_abert": _fl(c[4]), "entrada": _fl(c[5]),
                "saida":     _fl(c[7]),
                "evap":      _fl(c[9])  if len(c)>9  else 0.0,
                "ajuste":    _fl(c[10]) if len(c)>10 else 0.0,
                "est_fech":  _fl(c[11]) if len(c)>11 else 0.0,
            }

        elif tp == "1310":
            tanque_raw = c[2].strip()
            tanque     = tanque_mapa.get(tanque_raw, tanque_raw)
            cap = _fl(c[11]) if len(c)>11 and c[11].strip() else None
            if data_atual and (tanque, data_atual) in tanques:
                tanques[(tanque, data_atual)]["capacidade"] = cap

        elif tp == "1320":
            bico_raw = c[2].strip()
            if bico_raw not in bico_mapa:
                bico_mapa[bico_raw] = str(len(bico_mapa) + 1)
            bico = bico_mapa[bico_raw]
            if not data_atual: continue
            bicos[(bico, data_atual)] = {
                "bico":      bico, "data": data_atual,
                "enc_abert": _fl(c[9]) if len(c)>9 else 0.0,
                "enc_fech":  _fl(c[8]) if len(c)>8 else 0.0,
            }

    return {"info": info, "tanques": tanques, "bicos": bicos}


def _sort_key(x):
    return int(x) if str(x).isdigit() else x


# ── Confronto Mensal ─────────────────────────────────────────────────────────
def confronto_mensal(d_ant, d_atu):
    res = {"tanques": [], "bicos": []}
    datas_t_ant = sorted(set(d for (_,d) in d_ant["tanques"]))
    datas_t_atu = sorted(set(d for (_,d) in d_atu["tanques"]))
    if not datas_t_ant or not datas_t_atu: return res
    ult = datas_t_ant[-1]; pri = datas_t_atu[0]

    for t in sorted(set([t for (t,d) in d_ant["tanques"] if d==ult] +
                        [t for (t,d) in d_atu["tanques"] if d==pri]), key=_sort_key):
        fa = d_ant["tanques"].get((t,ult),{}); aa = d_atu["tanques"].get((t,pri),{})
        fech = fa.get("est_fech"); aber = aa.get("est_abert")
        dif  = round(aber-fech,3) if fech is not None and aber is not None else None
        res["tanques"].append({"id":t,"dt_fech":ult,"fech":fech,
                               "dt_aber":pri,"aber":aber,"dif":dif,"status":_st(dif)})

    datas_b_ant = sorted(set(d for (_,d) in d_ant["bicos"]))
    datas_b_atu = sorted(set(d for (_,d) in d_atu["bicos"]))
    ult_b = datas_b_ant[-1] if datas_b_ant else ult
    pri_b = datas_b_atu[0]  if datas_b_atu else pri

    for b in sorted(set([b for (b,d) in d_ant["bicos"] if d==ult_b] +
                        [b for (b,d) in d_atu["bicos"] if d==pri_b]), key=_sort_key):
        fa = d_ant["bicos"].get((b,ult_b),{}); aa = d_atu["bicos"].get((b,pri_b),{})
        fech = fa.get("enc_fech"); aber = aa.get("enc_abert")
        dif  = round(aber-fech,3) if fech is not None and aber is not None else None
        res["bicos"].append({"id":b,"dt_fech":ult_b,"fech":fech,
                             "dt_aber":pri_b,"aber":aber,"dif":dif,"status":_st(dif)})
    return res


# ── Confronto Diário ─────────────────────────────────────────────────────────
def confronto_diario(dados):
    res_t = []; res_b = []
    for tanque in sorted(set(t for (t,_) in dados["tanques"]), key=_sort_key):
        dias = sorted(d for (t,d) in dados["tanques"] if t==tanque)
        for i in range(len(dias)-1):
            d1,d2 = dias[i],dias[i+1]
            r1=dados["tanques"][(tanque,d1)]; r2=dados["tanques"][(tanque,d2)]
            fech=r1["est_fech"]; aber=r2["est_abert"]; dif=round(aber-fech,3)
            res_t.append({"tanque":tanque,"dia_fech":d1,"fech":fech,"dia_aber":d2,
                          "aber":aber,"dif":dif,"status":_st(dif),"consec":(d2-d1).days==1})
    for bico in sorted(set(b for (b,_) in dados["bicos"]), key=_sort_key):
        dias = sorted(d for (b,d) in dados["bicos"] if b==bico)
        for i in range(len(dias)-1):
            d1,d2 = dias[i],dias[i+1]
            r1=dados["bicos"][(bico,d1)]; r2=dados["bicos"][(bico,d2)]
            fech=r1["enc_fech"]; aber=r2["enc_abert"]; dif=round(aber-fech,3)
            res_b.append({"bico":bico,"dia_fech":d1,"fech":fech,"dia_aber":d2,
                          "aber":aber,"dif":dif,"status":_st(dif),"consec":(d2-d1).days==1})
    return {"tanques": res_t, "bicos": res_b}


# ── Negativos ─────────────────────────────────────────────────────────────────
CAMPOS_1300 = {5:"Est. Abertura",6:"Entrada",7:"Est. Aber. Pós Entrada",8:"Saída",
               9:"Est. Fech. Pré Ajuste",10:"Evaporação",11:"Ajuste",12:"Est. Fechamento Final"}
CAMPOS_1320 = {8:"Enc. Fechamento",9:"Enc. Abertura",10:"Volume Vendido",11:"Diferença Encerrante"}

def verificar_negativos_bytes(data):
    text = data.decode("latin-1", errors="replace")
    neg_t=[]; neg_b=[]; data_atual=None
    tanque_mapa={}; bico_mapa={}
    for n, linha in enumerate(text.splitlines(), 1):
        c = linha.strip().split("|")
        if len(c)<2: continue
        tp = c[1]
        if tp=="1300":
            data_atual = _dt(c[3]) if len(c)>3 else None
            raw = c[2].strip()
            if raw not in tanque_mapa: tanque_mapa[raw]=str(len(tanque_mapa)+1)
            tanque = tanque_mapa[raw]
            for idx,nome in CAMPOS_1300.items():
                if idx>=len(c): continue
                try:
                    v=_fl(c[idx])
                    if v<0: neg_t.append({"tanque":tanque,"data":data_atual,
                                          "campo":nome,"valor":v,"linha":n})
                except: pass
        elif tp=="1320":
            raw = c[2].strip()
            if raw not in bico_mapa: bico_mapa[raw]=str(len(bico_mapa)+1)
            bico = bico_mapa[raw]
            for idx,nome in CAMPOS_1320.items():
                if idx>=len(c): continue
                try:
                    v=_fl(c[idx])
                    if v<0: neg_b.append({"bico":bico,"data":data_atual,
                                          "campo":nome,"valor":v,"linha":n})
                except: pass
    return {"tanques": neg_t, "bicos": neg_b}


# ── Versão e Capacidade ───────────────────────────────────────────────────────
def verificar_versao_capacidade(dados):
    info   = dados["info"]
    versao = info.get("versao",""); dt_ini = info.get("dt_ini","")
    periodo = f"{dt_ini[2:4]}/{dt_ini[4:]}" if len(dt_ini)==8 else dt_ini
    ano     = int(dt_ini[4:]) if len(dt_ini)==8 else 0
    cap_obrig = ano >= 2026
    tanques_ids = sorted(set(t for (t,_) in dados["tanques"]), key=_sort_key)
    cap_tanques = []
    for t in tanques_ids:
        caps = set()
        for d in sorted(d for (tt,d) in dados["tanques"] if tt==t):
            cv = dados["tanques"].get((t,d),{}).get("capacidade")
            if cv is not None: caps.add(cv)
        if not caps:
            st="❌ AUSENTE" if cap_obrig else "⚠️ NÃO DECLARADA"
            obs="Capacidade não informada"
        elif len(caps)>1:
            st="⚠️ INCONSISTENTE"; obs=f"Valores distintos: {sorted(caps)}"
        elif list(caps)[0]<=0:
            st="❌ INVÁLIDA"; obs=f"Valor zero/negativo: {list(caps)[0]}"
        else:
            st="✅ OK"; obs=f"{list(caps)[0]:,.0f} L"
        cap_tanques.append({"tanque":t,"caps":sorted(caps),"status":st,"obs":obs})
    return {"versao":versao,"versao_ok":versao==VERSAO_OBRIGATORIA,
            "periodo":periodo,"cap_obrig":cap_obrig,"tanques":cap_tanques}


# ── Abas Excel ────────────────────────────────────────────────────────────────
def aba_resumo(ws, conf_m, d_mai, info_ant, info_atu, neg_abr, neg_mai, vc_mai):
    ws.sheet_view.showGridLines = False; N = 7
    _titulo(ws,1,"CONFERÊNCIA LMC – LIVRO DE MOVIMENTAÇÃO DE COMBUSTÍVEIS",N,sz=13)
    ws.row_dimensions[1].height = 30
    ia=info_ant["info"]; iu=info_atu["info"]
    for i,(a,e) in enumerate([
        (f"Empresa: {ia.get('razao','')}", f"CNPJ: {ia.get('cnpj','')}"),
        (f"Competência anterior: {ia.get('dt_ini','')} a {ia.get('dt_fin','')}", f"Competência atual: {iu.get('dt_ini','')} a {iu.get('dt_fin','')}"),
        (f"Gerado em: {datetime.now().strftime('%d/%m/%Y %H:%M')}", ""),
    ], start=2):
        ws.merge_cells(start_row=i,start_column=1,end_row=i,end_column=4)
        c1=ws.cell(row=i,column=1,value=a); c1.font=Font(name="Arial",bold=(i==2),size=10)
        c1.alignment=Alignment(horizontal="left",vertical="center")
        ws.merge_cells(start_row=i,start_column=5,end_row=i,end_column=N)
        c2=ws.cell(row=i,column=5,value=e); c2.font=Font(name="Arial",size=10)
        c2.alignment=Alignment(horizontal="right",vertical="center")
        ws.row_dimensions[i].height=16

    def bloco_ok(r, texto):
        ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=N)
        c=ws.cell(row=r,column=1,value=f"✅  {texto}")
        c.font=Font(name="Arial",bold=True,size=10,color=C_VERDE_FG)
        c.fill=PatternFill("solid",start_color=C_VERDE_BG)
        c.alignment=Alignment(horizontal="left",vertical="center"); c.border=_brd()
        ws.row_dimensions[r].height=18; return r+1

    def bloco_err(r, texto):
        ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=N)
        c=ws.cell(row=r,column=1,value=f"❌  {texto}")
        c.font=Font(name="Arial",bold=True,size=10,color=C_VERM_FG)
        c.fill=PatternFill("solid",start_color=C_VERM_BG)
        c.alignment=Alignment(horizontal="left",vertical="center"); c.border=_brd()
        ws.row_dimensions[r].height=18; return r+1

    def detalhe(r, texto, cor_bg=C_VERM_BG, cor_fg=C_VERM_FG):
        ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=N)
        c=ws.cell(row=r,column=1,value=f"     ▸  {texto}")
        c.font=Font(name="Arial",size=10,color=cor_fg)
        c.fill=PatternFill("solid",start_color=cor_bg)
        c.alignment=Alignment(horizontal="left",vertical="center"); c.border=_brd()
        ws.row_dimensions[r].height=16; return r+1

    row = 6

    # 1. Confronto mensal
    _subtit(ws,row,"1.  CONFRONTO ENTRE MESES  –  Fechamento Anterior × Abertura Atual",N); row+=1
    for i,h in enumerate(["Tipo","ID","Data Fech.","Valor Fech.","Data Aber.","Valor Aber.","Status"],1):
        _ch(ws,row,i,h,bg=C_CINZA,fg=C_AZUL_ESC)
    ws.row_dimensions[row].height=22; row+=1
    for tipo, lista in [("Tanque", conf_m["tanques"]), ("Bico", conf_m["bicos"])]:
        for x in lista:
            bg=_row_bg(x["status"])
            _dc(ws,row,1,tipo,bg=bg)
            _dc(ws,row,2,f"{tipo} {x['id']}",bg=bg)
            _dc(ws,row,3,x["dt_fech"].strftime("%d/%m/%Y") if x.get("dt_fech") else "",bg=bg)
            _dc(ws,row,4,x["fech"],NF,bg=bg)
            _dc(ws,row,5,x["dt_aber"].strftime("%d/%m/%Y") if x.get("dt_aber") else "",bg=bg)
            _dc(ws,row,6,x["aber"],NF,bg=bg); _sc(ws,row,7,x["status"])
            ws.row_dimensions[row].height=15; row+=1
    row+=1

    # 2. Consistência diária
    _subtit(ws,row,"2.  CONSISTÊNCIA DIÁRIA – COMPETÊNCIA ATUAL  (Fechamento dia N = Abertura dia N+1)",N); row+=1
    divs_t=[x for x in d_mai["tanques"] if x["status"]=="❌ DIVERGÊNCIA"]
    divs_b=[x for x in d_mai["bicos"]   if x["status"]=="❌ DIVERGÊNCIA"]
    if not divs_t:
        row=bloco_ok(row,f"Tanques: {len(d_mai['tanques'])} transições verificadas — nenhuma divergência encontrada")
    else:
        row=bloco_err(row,f"Tanques: {len(divs_t)} divergência(s) de {len(d_mai['tanques'])} transições")
        for x in divs_t:
            row=detalhe(row,f"Tanque {x['tanque']}  |  Fech. {x['dia_fech'].strftime('%d/%m/%Y')}: {x['fech']:,.3f}  →  Aber. {x['dia_aber'].strftime('%d/%m/%Y')}: {x['aber']:,.3f}  |  Dif.: {x['dif']:,.3f} L")
    if not divs_b:
        row=bloco_ok(row,f"Bicos: {len(d_mai['bicos'])} transições verificadas — nenhuma divergência encontrada")
    else:
        row=bloco_err(row,f"Bicos: {len(divs_b)} divergência(s) de {len(d_mai['bicos'])} transições")
        for x in divs_b:
            row=detalhe(row,f"Bico {x['bico']}  |  Fech. {x['dia_fech'].strftime('%d/%m/%Y')}: {x['fech']:,.3f}  →  Aber. {x['dia_aber'].strftime('%d/%m/%Y')}: {x['aber']:,.3f}  |  Dif.: {x['dif']:,.3f}")
    row+=1

    # 3. Negativos
    _subtit(ws,row,"3.  VALORES NEGATIVOS NOS REGISTROS 1310 / 1320  (Ambas as competências)",N); row+=1
    todos_neg_t=neg_abr["tanques"]+neg_mai["tanques"]
    todos_neg_b=neg_abr["bicos"]  +neg_mai["bicos"]
    if not todos_neg_t:
        row=bloco_ok(row,"Tanques (Reg. 1310): nenhum valor negativo detectado")
    else:
        row=bloco_err(row,f"Tanques: {len(todos_neg_t)} valor(es) negativo(s) encontrado(s)")
        for x in todos_neg_t:
            row=detalhe(row,f"Tanque {x['tanque']}  |  Data: {x['data'].strftime('%d/%m/%Y') if x.get('data') else 'N/D'}  |  Campo: {x['campo']}  |  Valor: {x['valor']:,.3f}  |  Linha: {x['linha']}")
    if not todos_neg_b:
        row=bloco_ok(row,"Bicos (Reg. 1320): nenhum valor negativo detectado")
    else:
        row=bloco_err(row,f"Bicos: {len(todos_neg_b)} valor(es) negativo(s) encontrado(s)")
        for x in todos_neg_b:
            row=detalhe(row,f"Bico {x['bico']}  |  Data: {x['data'].strftime('%d/%m/%Y') if x.get('data') else 'N/D'}  |  Campo: {x['campo']}  |  Valor: {x['valor']:,.3f}  |  Linha: {x['linha']}")
    row+=1

    # 4. Versão e capacidade
    _subtit(ws,row,f"4.  VERSÃO DO SPED E CAPACIDADE DOS TANQUES  –  {vc_mai['periodo']}",N); row+=1
    versao_txt=(f"✅  Versão do SPED: {vc_mai['versao']} — correta (obrigatório: {VERSAO_OBRIGATORIA})"
                if vc_mai["versao_ok"] else
                f"❌  Versão do SPED: {vc_mai['versao']} — incorreta! Obrigatório: {VERSAO_OBRIGATORIA}. Pode causar rejeição no validador.")
    ws.merge_cells(start_row=row,start_column=1,end_row=row,end_column=N)
    c=ws.cell(row=row,column=1,value=versao_txt)
    bg=C_VERDE_BG if vc_mai["versao_ok"] else C_VERM_BG
    fg=C_VERDE_FG if vc_mai["versao_ok"] else C_VERM_FG
    c.font=Font(name="Arial",bold=True,size=10,color=fg)
    c.fill=PatternFill("solid",start_color=bg)
    c.alignment=Alignment(horizontal="left",vertical="center"); c.border=_brd()
    ws.row_dimensions[row].height=18; row+=1
    n_ok=sum(1 for t in vc_mai["tanques"] if t["status"]=="✅ OK")
    n_err=sum(1 for t in vc_mai["tanques"] if t["status"]!="✅ OK")
    if n_err==0:
        row=bloco_ok(row,f"Capacidade: todos os {n_ok} tanques declarados corretamente  |  "
                     +"  ".join(f"Tanque {t['tanque']}: {t['obs']}" for t in vc_mai["tanques"]))
    else:
        row=bloco_err(row,f"Capacidade: {n_err} tanque(s) com problema")
        for t in vc_mai["tanques"]:
            bg2=_row_bg(t["status"]) or C_AMAR_BG
            fg2=C_VERM_FG if "❌" in t["status"] else C_AMAR_FG
            row=detalhe(row,f"Tanque {t['tanque']}  |  {t['status']}  |  {t['obs']}",cor_bg=bg2,cor_fg=fg2)

    ws.column_dimensions["A"].width=90
    for i in range(2,N+1):
        ws.column_dimensions[get_column_letter(i)].width=0.1


def aba_mensal(ws, conf_m):
    ws.sheet_view.showGridLines=False; r=1
    for secao,lista,tipo,v_fech,v_aber in [
        ("TANQUES – Confronto Fechamento Anterior × Abertura Atual (Reg. 1310)",
         conf_m["tanques"],"Tanque","Est. Fech. Anterior (L)","Est. Aber. Atual (L)"),
        ("BICOS – Confronto Fechamento Anterior × Abertura Atual (Reg. 1320)",
         conf_m["bicos"],"Bico","Enc. Fech. Anterior","Enc. Aber. Atual"),
    ]:
        _titulo(ws,r,secao,7); r+=1
        for i,h in enumerate([tipo,"Data Fech.",v_fech,"Data Aber.",v_aber,"Diferença","Status"],1):
            _ch(ws,r,i,h)
        ws.row_dimensions[r].height=30; r+=1
        for x in lista:
            bg=_row_bg(x["status"])
            _dc(ws,r,1,f"{tipo} {x['id']}",bg=bg)
            _dc(ws,r,2,x["dt_fech"].strftime("%d/%m/%Y") if x.get("dt_fech") else "",bg=bg)
            _dc(ws,r,3,x["fech"],NF,bg=bg)
            _dc(ws,r,4,x["dt_aber"].strftime("%d/%m/%Y") if x.get("dt_aber") else "",bg=bg)
            _dc(ws,r,5,x["aber"],NF,bg=bg)
            _dc(ws,r,6,x["dif"],NF,bg=bg)
            _sc(ws,r,7,x["status"])
            ws.row_dimensions[r].height=15; r+=1
        r+=2
    for i,w in enumerate([14,16,20,16,20,16,22],1):
        ws.column_dimensions[get_column_letter(i)].width=w


def aba_diario(ws, d_mai):
    ws.sheet_view.showGridLines=False; r=1
    for secao,lista,id_f,cols in [
        ("TANQUES – Comparativo Diário Competência Atual (Reg. 1310)",
         d_mai["tanques"],"tanque",
         ["Tanque","Data Fech.","Est. Fechamento (L)","Data Aber.","Est. Abertura (L)","Diferença (L)","Dias Consec.","Status"]),
        ("BICOS – Comparativo Diário Competência Atual (Reg. 1320)",
         d_mai["bicos"],"bico",
         ["Bico","Data Fech.","Enc. Fechamento","Data Aber.","Enc. Abertura","Diferença","Dias Consec.","Status"]),
    ]:
        _titulo(ws,r,secao,8); r+=1
        for i,h in enumerate(cols,1): _ch(ws,r,i,h)
        ws.row_dimensions[r].height=30; r+=1
        tipo=cols[0]
        for x in lista:
            bg=_row_bg(x["status"])
            _dc(ws,r,1,f"{tipo} {x[id_f]}",bg=bg)
            _dc(ws,r,2,x["dia_fech"].strftime("%d/%m/%Y"),bg=bg)
            _dc(ws,r,3,x["fech"],NF,bg=bg)
            _dc(ws,r,4,x["dia_aber"].strftime("%d/%m/%Y"),bg=bg)
            _dc(ws,r,5,x["aber"],NF,bg=bg)
            _dc(ws,r,6,x["dif"],NF,bg=bg)
            _dc(ws,r,7,"Sim" if x["consec"] else "⚠️ Não",bg=bg)
            _sc(ws,r,8,x["status"])
            ws.row_dimensions[r].height=15; r+=1
        r+=2
    for i,w in enumerate([14,14,22,14,22,16,14,22],1):
        ws.column_dimensions[get_column_letter(i)].width=w


# ─────────────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)
