# -*- coding: utf-8 -*-
"""Sorena Market Holoo -> PDFs + customers.json + GitHub Pages.
Python 3.8 / Windows 7 / pyodbc. Holoo access is SELECT-only.
"""
import os, json, hashlib, subprocess, threading, tkinter as tk
from tkinter import ttk, messagebox, filedialog
from decimal import Decimal
from datetime import datetime

SERVER = r".\TNC"
DATABASE = "Holoo1"
EXCLUDED = ("00261", "00269")
DEFAULT_REPO = r"F:\exel\حساب\حساب\hesab"
STATE_FILE = ".hamidmarket_sync_state.json"
PUBLISH_LIST = "customers_to_publish.txt"
PDF_DIR = "pdf"

def fa(s):
    # Shape Persian/Arabic letters and force right-to-left base direction.
    import arabic_reshaper
    from bidi.algorithm import get_display
    return get_display(arabic_reshaper.reshape(str(s)), base_dir="R")

def money(v):
    return "{:,}".format(int(Decimal(str(v or 0)).quantize(Decimal("1"))))

def jalali(d):
    if d is None: return "-"
    gy, gm, gd = d.year, d.month, d.day
    md = [31,28,31,30,31,30,31,31,30,31,30,31]
    n = 365*(gy-1600)+(gy-1600+3)//4-(gy-1600+99)//100+(gy-1600+399)//400
    for i in range(gm-1): n += md[i]
    if gm > 2 and ((gy%4==0 and gy%100!=0) or gy%400==0): n += 1
    n += gd-1; j=n-79; q=j//12053; j%=12053
    jy=979+33*q+4*(j//1461); j%=1461
    if j>=366: jy+=(j-1)//365; j=(j-1)%365
    if j<186: jm,jd=1+j//31,1+j%31
    else: jm,jd=7+(j-186)//30,1+(j-186)%30
    return "%04d/%02d/%02d"%(jy,jm,jd)

def db_connect():
    import pyodbc
    drivers = [x for x in pyodbc.drivers()]
    driver = next((x for x in ("SQL Server Native Client 10.0","SQL Server","SQL Server Native Client 11.0") if x in drivers), None)
    if not driver: raise Exception("درایور SQL Server پیدا نشد.")
    return pyodbc.connect("DRIVER={%s};SERVER=%s;DATABASE=%s;Trusted_Connection=yes;"%(driver,SERVER,DATABASE),timeout=30,autocommit=True)

def get_customers(cur):
    # C_Code_C is the public/login code; C_Code is the internal customer identity.
    # If multiple internal customers share one public code, prefer the record
    # whose internal code exactly matches that public code. Never merge accounts
    # belonging to different internal customers.
    cur.execute("""
    SELECT LTRIM(RTRIM(C.C_Code)) InternalCode,
      LTRIM(RTRIM(C.C_Code_C)) Code,
      CONVERT(NVARCHAR(255),C.C_Name) Name,
      LTRIM(RTRIM(S.Col_Code)) ColCode,
      LTRIM(RTRIM(S.Moien_Code)) MoienCode,
      LTRIM(RTRIM(ISNULL(S.Tafzili_Code,''))) TafziliCode,
      ISNULL(W.Sum_Bed,0) Debit, ISNULL(W.Sum_Bes,0) Credit,
      ISNULL(W.Sum_Mandeh,0) Balance
    FROM CUSTOMER C
    INNER JOIN SARFASL S ON LTRIM(RTRIM(S.Common))=LTRIM(RTRIM(C.C_Code))
    LEFT JOIN W_SarfaslMandeh W ON W.Col_Code=S.Col_Code AND W.Moien_Code=S.Moien_Code
      AND ISNULL(W.Tafzili_Code,'')=ISNULL(S.Tafzili_Code,'')
    WHERE LTRIM(RTRIM(ISNULL(C.C_Code_C,'')))<>'' 
      AND LTRIM(RTRIM(C.C_Code_C)) NOT IN (?,?)
    ORDER BY C.C_Code_C,C.C_Code
    """, EXCLUDED[0], EXCLUDED[1])
    rows=cur.fetchall()

    # First partition by public code, then by internal customer code.
    by_public={}
    for r in rows:
        code=str(r.Code or "").strip()
        internal=str(r.InternalCode or "").strip()
        if not code or code in EXCLUDED: continue
        by_public.setdefault(code,{})
        by_public[code].setdefault(internal,[]).append(r)

    result=[]
    for code, internal_groups in by_public.items():
        if len(internal_groups)==1:
            chosen_internal=list(internal_groups.keys())[0]
        elif code in internal_groups:
            # Collision: the record whose internal C_Code equals public C_Code
            # is the canonical matching customer (e.g. Hope Khalili 00361).
            chosen_internal=code
        else:
            raise Exception(
                "کد عمومی %s بین چند مشتری داخلی مشترک است و هیچ‌کدام کد داخلی برابر کد عمومی ندارند. "
                "برای جلوگیری از ادغام اشتباه، آپدیت متوقف شد. کدهای داخلی: %s"
                % (code, ", ".join(sorted(internal_groups.keys())))
            )

        chosen_rows=internal_groups[chosen_internal]
        first=chosen_rows[0]
        customer={"code":code,"name":str(first.Name or "").strip(),"accounts":[],"_account_map":{}}
        for r in chosen_rows:
            account={
                "col":str(r.ColCode or "").strip(),"moien":str(r.MoienCode or "").strip(),
                "tafzili":str(r.TafziliCode or "").strip(),
                "debit":Decimal(str(r.Debit or 0)),"credit":Decimal(str(r.Credit or 0)),
                "balance":Decimal(str(r.Balance or 0))}
            key=(account["col"],account["moien"],account["tafzili"])
            prior=customer["_account_map"].get(key)
            if prior is None:
                customer["_account_map"][key]=account
            elif (prior["debit"],prior["credit"],prior["balance"]) != (account["debit"],account["credit"],account["balance"]):
                raise Exception("مانده حساب تکراری با مقادیر متفاوت در هلو پیدا شد. کد مشتری: %s | سرفصل: %s-%s-%s" % (code,*key))
        customer["accounts"]=list(customer.pop("_account_map").values())
        result.append(customer)
    return result

def fetch_customer(cur, customer, status):
    # Batch read: one query for all account movements, then chunked queries
    # for invoice items instead of one SQL round-trip per movement.
    moves=[]
    debit=Decimal("0"); credit=Decimal("0"); balance=Decimal("0")
    accounts=customer["accounts"]
    if not accounts:
        return {"code":customer["code"],"name":customer["name"],"moves":[],
                "debit":debit,"credit":credit,"balance":balance,"calc":Decimal("0")}

    conditions=[]; params=[]
    for a in accounts:
        conditions.append("(L.Col_Code=? AND L.Moien_Code=? AND ISNULL(L.Tafzili_Code,'')=?)")
        params.extend([a["col"],a["moien"],a["tafzili"]])
        debit += a["debit"]; credit += a["credit"]; balance += a["balance"]

    status("کد %s: دریافت یک‌جای گردش حساب‌ها..." % customer["code"])
    sql = """
    SELECT TOP 20 L.Sanad_Code Sanad, ISNULL(SN.Sanad_Code_C,'') DocNo,
      SN.Sanad_Date DocDate, SN.Sanad_Time DocTime,
      ISNULL(L.Bed,0) Bed, ISNULL(L.Bes,0) Bes,
      CONVERT(NVARCHAR(1000),ISNULL(L.Comment_Line,'')) Comment,
      CONVERT(NVARCHAR(1000),ISNULL(SN.Comment,'')) DocComment,
      ISNULL(L.[Index],0) LineIndex
    FROM SND_LIST L INNER JOIN SANAD SN ON SN.Sanad_Code=L.Sanad_Code
    WHERE (""" + " OR ".join(conditions) + """) AND ISNULL(SN.[Delete],0)=0
    ORDER BY SN.Sanad_Date DESC,L.Sanad_Code DESC,L.[Index] DESC
    """
    cur.execute(sql, *params)
    for r in cur.fetchall():
        moves.append({"sanad":r.Sanad,"doc":str(r.DocNo or ""),
            "date":r.DocDate,"bed":Decimal(str(r.Bed or 0)),
            "bes":Decimal(str(r.Bes or 0)),
            "comment":str(r.Comment or r.DocComment or "").strip(),
            "idx":int(r.LineIndex or 0),"items":[]})
    # Display the selected 20 movements in chronological order.
    moves.reverse()

    # Fetch invoice item rows only for the selected 20 movements.
    sanad_ids=list(dict.fromkeys(m["sanad"] for m in moves if m["sanad"] is not None))
    items_by_sanad={}
    chunk_size=700
    for offset in range(0,len(sanad_ids),chunk_size):
        chunk=sanad_ids[offset:offset+chunk_size]
        marks=",".join(["?"]*len(chunk))
        status("کد %s: دریافت کالاهای %s از %s سند..." %
               (customer["code"],min(offset+len(chunk),len(sanad_ids)),len(sanad_ids)))
        cur.execute("""
        SELECT F.Sanad_Code Sanad, CONVERT(NVARCHAR(255),A.A_Name) ItemName,
          FA.Few_Article Qty, FA.A_Index ItemIndex
        FROM FACTURE F
        INNER JOIN FACTART FA ON FA.Fac_Code=F.Fac_Code AND FA.Fac_Type=F.Fac_Type
        INNER JOIN ARTICLE A ON A.A_Code=FA.A_Code
        WHERE F.Sanad_Code IN (""" + marks + """) AND ISNULL(F.[Delete],0)=0
        ORDER BY F.Sanad_Code,FA.A_Index
        """, *chunk)
        for x in cur.fetchall():
            items_by_sanad.setdefault(x.Sanad,[]).append((str(x.ItemName or "").strip(),x.Qty))
    for m in moves:
        m["items"]=items_by_sanad.get(m["sanad"],[])

    calc=sum((m["bed"]-m["bes"] for m in moves),Decimal("0"))
    return {"code":customer["code"],"name":customer["name"],"moves":moves,
            "debit":debit,"credit":credit,"balance":balance,"calc":calc}

def customer_fingerprint(d):
    data=[]
    for m in d["moves"]:
        data.append([str(m["sanad"]),m["doc"],str(m["date"]),str(m["bed"]),str(m["bes"]),
                     m["comment"],[(n,str(q)) for n,q in m["items"]]])
    raw=json.dumps([d["name"],str(d["balance"]),data],ensure_ascii=False,sort_keys=True).encode("utf-8")
    return hashlib.sha256(raw).hexdigest()

def make_pdf(d,path):
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4,landscape
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.enums import TA_CENTER,TA_RIGHT
    from reportlab.platypus import SimpleDocTemplate,Paragraph,Spacer,LongTable,TableStyle
    from reportlab.pdfbase import pdfmetrics
    from xml.sax.saxutils import escape
    from reportlab.pdfbase.ttfonts import TTFont
    font=next((x for x in [r"C:\Windows\Fonts\tahoma.ttf",r"C:\Windows\Fonts\arial.ttf"] if os.path.exists(x)),None)
    if not font: raise Exception("فونت Tahoma یا Arial پیدا نشد.")
    try: pdfmetrics.getFont("HMFont")
    except: pdfmetrics.registerFont(TTFont("HMFont",font))
    title=ParagraphStyle("t",fontName="HMFont",fontSize=15,leading=20,alignment=TA_CENTER,textColor=colors.HexColor("#183153"))
    info=ParagraphStyle("i",fontName="HMFont",fontSize=8.5,leading=13,alignment=TA_RIGHT)
    cell=ParagraphStyle("c",fontName="HMFont",fontSize=7.2,leading=9.5,alignment=TA_CENTER,wordWrap="CJK")
    desc=ParagraphStyle("d",parent=cell,alignment=TA_RIGHT)
    def P(s,style=cell): return Paragraph(escape(fa(s)),style)
    def split_desc(value, limit=28):
        value = str(value or "-").replace("\r", " ").replace("\n", " ")
        words = value.split()
        chunks, line = [], ""
        for word in words:
            while len(word) > limit:
                if line:
                    chunks.append(line); line = ""
                chunks.append(word[:limit]); word = word[limit:]
            candidate = (line + " " + word).strip()
            if len(candidate) > limit and line:
                chunks.append(line); line = word
            else:
                line = candidate
        if line or not chunks: chunks.append(line or "-")
        return chunks
    story=[P("سورنا مارکت | صورتحساب ریزحساب مشتری",title),Spacer(1,8),
      P("نام مشتری: %s    |    کد مشتری: %s"%(d["name"],d["code"]),info),
      P("تعداد تراکنش‌های نمایش‌داده‌شده: %s از حداکثر ۲۰ تراکنش آخر"%len(d["moves"]),info),
      P("توجه: این PDF فقط شامل ۲۰ تراکنش آخر مشتری است و ریزحساب کامل یا سوابق تمام سال‌ها نیست.",info),
      P("مانده کل حساب و جمع بدهکار/بستانکار از اطلاعات کامل هلو محاسبه شده است.",info),Spacer(1,8)]
    rows=[[P(x) for x in ["بستانکار (ریال)","بدهکار (ریال)","شرح / کالاهای خریداری‌شده","تاریخ","شماره سند"]]]
    for m in d["moves"]:
        text=("، ".join(n+(" × "+str(q) if q is not None else "") for n,q in m["items"]) if m["items"] else m["comment"] or "-")
        parts = split_desc(text)
        for part_index, part in enumerate(parts):
            rows.append([
                P(money(m["bes"]) if m["bes"] and part_index == 0 else "-"),
                P(money(m["bed"]) if m["bed"] and part_index == 0 else "-"),
                P(part, desc),
                P(jalali(m["date"]) if part_index == 0 else ""),
                P(m["doc"] or str(m["sanad"]) if part_index == 0 else "")
            ])
    table=LongTable(rows,colWidths=[90,90,480,90,90],repeatRows=1,splitByRow=1)
    table.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#DCE6F1")),
      ("GRID",(0,0),(-1,-1),.35,colors.HexColor("#AAB4C0")),
      ("ROWBACKGROUNDS",(0,1),(-1,-1),[colors.white,colors.HexColor("#F5F7FA")]),
      ("VALIGN",(0,0),(-1,-1),"MIDDLE"),("ALIGN",(0,0),(-1,-1),"CENTER"),
      ("TOPPADDING",(0,0),(-1,-1),5),("BOTTOMPADDING",(0,0),(-1,-1),5)]))
    story += [table,Spacer(1,9),P("جمع بدهکار کل طبق هلو: %s ریال"%money(d["debit"]),info),
      P("جمع بستانکار کل طبق هلو: %s ریال"%money(d["credit"]),info),
      P("مانده کل حساب طبق هلو: %s ریال"%money(d["balance"]),info)]
    SimpleDocTemplate(path,pagesize=landscape(A4),rightMargin=20,leftMargin=20,topMargin=22,bottomMargin=22).build(story)

def run_git(repo, args):
    p=subprocess.Popen(["git"]+args,cwd=repo,stdout=subprocess.PIPE,stderr=subprocess.STDOUT,shell=False)
    out=p.communicate()[0].decode("utf-8","replace")
    if p.returncode: raise Exception("خطای Git:\n"+out)
    return out.strip()

class App:
    def __init__(self,root):
        self.root=root; root.title("سورنا مارکت | آپدیت حساب مشتریان"); root.geometry("660x430"); root.resizable(False,False)
        root.configure(bg="#f3f6fa")
        box=tk.Frame(root,bg="#f3f6fa",padx=22,pady=18); box.pack(fill="both",expand=True)
        tk.Label(box,text="آپدیتر حساب مشتریان سورنا مارکت",font=("Tahoma",16,"bold"),fg="#183153",bg="#f3f6fa").pack(pady=8)
        row=tk.Frame(box,bg="#f3f6fa"); row.pack(fill="x",pady=6)
        self.repo=tk.StringVar(value=DEFAULT_REPO)
        ttk.Entry(row,textvariable=self.repo,width=66).pack(side="left",fill="x",expand=True)
        ttk.Button(row,text="انتخاب پوشه",command=self.browse).pack(side="left",padx=5)
        controls=tk.Frame(box,bg="#f3f6fa"); controls.pack(pady=10)
        self.btn=ttk.Button(controls,text="آپدیت مشتریان انتخاب‌شده",command=self.start); self.btn.pack(side="left",padx=5)
        ttk.Button(controls,text="باز کردن فهرست مشتریان",command=self.open_publish_list).pack(side="left",padx=5)
        self.status=tk.StringVar(value="کد مشتریان موردنظر را در فایل customers_to_publish.txt بنویس؛ هر کد در یک خط، سپس آپدیت را بزن.")
        tk.Label(box,textvariable=self.status,font=("Tahoma",10),bg="#f3f6fa",fg="#23415f",wraplength=610,justify="center").pack(pady=7)
        self.progress_text=tk.StringVar(value="پیشرفت: هنوز شروع نشده")
        tk.Label(box,textvariable=self.progress_text,font=("Tahoma",10,"bold"),bg="#f3f6fa",fg="#183153").pack(pady=(2,4))
        self.progress=ttk.Progressbar(box,orient="horizontal",length=590,mode="determinate",maximum=100)
        self.progress.pack(pady=(0,7))
        self.log=tk.Text(box,height=9,width=76,font=("Tahoma",9),state="disabled")
        self.log.pack(pady=6)
        tk.Label(box,text="فقط کدهای داخل فایل customers_to_publish.txt منتشر می‌شوند؛ سایر مشتریان سایت حفظ می‌شوند.",font=("Tahoma",8),bg="#f3f6fa",fg="#777").pack()
    def browse(self):
        x=filedialog.askdirectory(initialdir=self.repo.get())
        if x:self.repo.set(x)
    def ensure_publish_list(self, repo):
        path=os.path.join(repo,PUBLISH_LIST)
        if not os.path.isfile(path):
            with open(path,"w",encoding="utf-8") as f:
                f.write("# کد مشتری‌ها را هر کدام در یک خط وارد کن؛ فقط همین کدها در سایت آپدیت می‌شوند.\\n")
        return path
    def open_publish_list(self):
        repo=self.repo.get().strip()
        if not os.path.isdir(repo):
            messagebox.showerror("مسیر نامعتبر","ابتدا پوشه اصلی سایت را انتخاب کن."); return
        path=self.ensure_publish_list(repo)
        try:
            os.startfile(path)
        except Exception as ex:
            messagebox.showerror("خطا","باز کردن فایل ممکن نشد: "+str(ex))
    def write_log(self,s):
        def f():
            self.log.config(state="normal"); self.log.insert("end",s+"\n"); self.log.see("end"); self.log.config(state="disabled")
            self.status.set(s)
        self.root.after(0,f)
    def set_progress(self,current,total,name=""):
        def f():
            percent=(current*100.0/total) if total else 0
            self.progress.configure(value=percent)
            self.progress_text.set("در حال پردازش مشتری %s از %s%s" %
                (current,total,(" | "+name) if name else ""))
        self.root.after(0,f)
    def start(self):
        repo=self.repo.get().strip()
        if not os.path.isdir(repo) or not os.path.isfile(os.path.join(repo,"index.html")) or not os.path.isdir(os.path.join(repo,".git")):
            messagebox.showerror("مسیر نامعتبر","پوشه انتخاب‌شده باید index.html و پوشه .git داشته باشد."); return
        listpath=self.ensure_publish_list(repo)
        try:
            with open(listpath,"r",encoding="utf-8-sig") as f:
                selected=[line.strip() for line in f if line.strip() and not line.lstrip().startswith("#")]
        except Exception as ex:
            messagebox.showerror("خطا در فهرست مشتریان",str(ex)); return
        selected=list(dict.fromkeys(selected))
        if not selected:
            messagebox.showwarning("فهرست خالی است","داخل customers_to_publish.txt حداقل یک کد مشتری بنویس."); return
        if not messagebox.askyesno("تأیید شروع","فقط %s کد نوشته‌شده در فایل در سایت باقی می‌مانند و سایر مشتریان از فهرست سایت حذف می‌شوند.\\n\\nاطلاعات هلو فقط خوانده می‌شود. ادامه می‌دهی؟"%len(selected)): return
        self.btn.config(state="disabled")
        threading.Thread(target=self.worker,args=(repo,selected),daemon=True).start()
    def worker(self,repo,selected):
        try:
            self.write_log("اتصال به هلو...")
            cn=db_connect(); cur=cn.cursor()
            try:
                all_customers=get_customers(cur)
                by_code={c["code"]:c for c in all_customers}
                missing=[x for x in selected if x not in by_code]
                if missing:
                    raise Exception("این کدها در هلو پیدا نشدند؛ فهرست را بررسی کن:\\n"+", ".join(missing[:30]))
                customers=[by_code[x] for x in selected]
                self.write_log("تعداد کدهای انتخاب‌شده: %s"%len(customers))
                pdfdir=os.path.join(repo,PDF_DIR)
                if not os.path.isdir(pdfdir): os.makedirs(pdfdir)
                statepath=os.path.join(repo,STATE_FILE)
                try:
                    with open(statepath,"r",encoding="utf-8") as f: state=json.load(f)
                    if not isinstance(state,dict): state={}
                except: state={}
                jsonpath=os.path.join(repo,"customers.json")
                try:
                    with open(jsonpath,"r",encoding="utf-8-sig") as f: old=json.load(f)
                except: old={}
                old_by_code={}
                if isinstance(old,dict):
                    old_by_code={str(k):v for k,v in old.items() if isinstance(v,dict)}
                elif isinstance(old,list):
                    old_by_code={str(x.get("code",x.get("customer_code",""))):x
                                 for x in old if isinstance(x,dict)}
                newstate=dict(state); entries={}
                changed=0; full_reads=0
                total_customers=len(customers)
                self.set_progress(0,total_customers)
                for i,c in enumerate(customers,1):
                    self.set_progress(i,total_customers,c["name"])
                    code=c["code"]; filename=code+".pdf"
                    pdfpath=os.path.join(pdfdir,filename)
                    balance=sum((a["balance"] for a in c["accounts"]),Decimal("0"))
                    old_state=state.get(code,{})
                    old_balance=old_state.get("balance") if isinstance(old_state,dict) else None
                    old_name=old_state.get("name") if isinstance(old_state,dict) else None
                    previous=old_by_code.get(code,{})
                    # Old state files stored fingerprints. Use the published balance as
                    # the baseline during migration so unchanged customers do not need a ledger read.
                    if old_balance is None and isinstance(previous,dict):
                        old_money=str(previous.get("money","")).replace("تومان","").replace(",","").replace("٬","").strip()
                        try:
                            old_balance=str(Decimal(old_money)*Decimal("10"))
                            old_name=previous.get("name")
                        except Exception:
                            old_balance=None
                    needs_detail=(old_balance is None or str(old_balance)!=str(balance)
                                  or old_name!=c["name"] or not os.path.isfile(pdfpath))
                    self.write_log("مشتری انتخاب‌شده %s از %s: %s"%(i,len(customers),c["name"]))
                    latest_text=previous.get("date","-") if isinstance(previous,dict) else "-"
                    if needs_detail:
                        d=fetch_customer(cur,c,self.write_log)
                        full_reads+=1
                        make_pdf(d,pdfpath)
                        changed+=1
                        latest=max((m["date"] for m in d["moves"] if m["date"]),default=None)
                        latest_text=(jalali(latest)+" - 00:00") if latest else "-"
                    newstate[code]={"balance":str(balance),"name":c["name"]}
                    entries[code]={"name":c["name"],
                        "money":money(balance/Decimal("10"))+" تومان",
                        "date":latest_text,"file":"pdf/"+filename}
                # Publish ONLY the selected customers. All other customers are
                # omitted from customers.json and therefore disappear from the website list.
                customer_list=[]
                for code,obj in entries.items():
                    previous=old_by_code.get(code,{})
                    merged=dict(previous) if isinstance(previous,dict) else {}
                    merged.update(obj)
                    merged["code"]=code
                    customer_list.append(merged)
                customer_list.sort(key=lambda x:str(x.get("code","")))
                with open(jsonpath,"w",encoding="utf-8") as f:
                    json.dump(customer_list,f,ensure_ascii=False,indent=2)
                with open(statepath,"w",encoding="utf-8") as f:
                    json.dump(newstate,f,ensure_ascii=False,indent=2)
            finally:
                cur.close(); cn.close()
            self.set_progress(len(selected),len(selected),"پایان پردازش مشتریان")
            self.write_log("ریزخوانی کامل: %s مشتری | PDF جدید/تغییرکرده: %s"%(full_reads,changed))
            run_git(repo,["add","customers.json",STATE_FILE])
            for code in entries:
                run_git(repo,["add","--",PDF_DIR+"/"+code+".pdf"])
            status=run_git(repo,["status","--short"])
            if not status:
                self.write_log("هیچ تغییری برای انتشار وجود ندارد.")
                self.root.after(0,lambda:messagebox.showinfo("پایان","اطلاعات مشتریان انتخاب‌شده به‌روز است؛ تغییری برای ارسال نبود."))
            else:
                run_git(repo,["commit","-m","Update selected Sorena Market customers"])
                run_git(repo,["push","origin","HEAD"])
                self.write_log("انتشار در GitHub با موفقیت انجام شد.")
                self.root.after(0,lambda:messagebox.showinfo("موفقیت","به‌روزرسانی انجام شد.\\nکدهای انتخاب‌شده: %s\\nریزخوانی کامل: %s\\nPDF ساخته/به‌روزشده: %s"%(len(entries),full_reads,changed)))
        except Exception as ex:
            msg=str(ex); self.write_log("خطا: "+msg)
            self.root.after(0,lambda:messagebox.showerror("عملیات ناموفق بود",msg))
        finally:
            self.root.after(0,lambda:self.btn.config(state="normal"))

if __name__=="__main__":
    r=tk.Tk(); App(r); r.mainloop()
