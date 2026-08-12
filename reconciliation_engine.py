import io, re
from itertools import combinations
import pandas as pd
import numpy as np

try:
    from rapidfuzz.fuzz import ratio
except Exception:
    ratio = None

def norm_text(x):
    if pd.isna(x): return ""
    x = str(x).upper().strip()
    x = re.sub(r"\s+", " ", x)
    x = re.sub(r"[^A-Z0-9À-ÖØ-Ý ]", " ", x)
    return re.sub(r"\s+", " ", x).strip()

def norm_amount(x):
    if pd.isna(x) or x == "": return 0.0
    if isinstance(x,(int,float,np.number)): return float(x)
    s=str(x).strip().replace(" ","")
    neg=s.endswith("-") or s.startswith("-")
    s=s.replace("-","")
    if "," in s and "." in s: s=s.replace(".","").replace(",",".")
    elif "," in s: s=s.replace(",",".")
    try:
        v=float(s)
        return -v if neg else v
    except: return np.nan

def parse_date(x):
    if pd.isna(x): return pd.NaT
    s=str(x).strip()
    if re.match(r"^\d{4}-\d{2}-\d{2}$",s): return pd.to_datetime(s,format="%Y-%m-%d",errors="coerce")
    return pd.to_datetime(s,dayfirst=True,errors="coerce")

def detect_col(df,candidates):
    cols={norm_text(c):c for c in df.columns}
    for x in candidates:
        if norm_text(x) in cols: return cols[norm_text(x)]
    for c in df.columns:
        nc=norm_text(c)
        if any(norm_text(x) in nc for x in candidates): return c
    return None

def _score_sheet(df):
    cols=[norm_text(c) for c in df.columns]
    return ((3 if any("DATA" in c for c in cols) else 0)+
            (3 if any("DEBIT" in c for c in cols) else 0)+
            (3 if any("CREDIT" in c for c in cols) else 0)+
            (2 if any("DESCRI" in c or "MOVIMENTO" in c for c in cols) else 0))

def read_accounting_excel(file):
    raw=file.read() if hasattr(file,"read") else open(file,"rb").read()
    bio=io.BytesIO(raw); name=getattr(file,"name",str(file)).lower()
    if name.endswith(".csv"): df=pd.read_csv(bio)
    else:
        xls=pd.ExcelFile(bio); best=None; best_score=-1
        for sheet in xls.sheet_names:
            t=pd.read_excel(xls,sheet_name=sheet)
            score=_score_sheet(t)
            if score>best_score: best_score,best=score,t
        df=best
    date_col=detect_col(df,["Data","Date","Data Movimento","Data de Lançamento"])
    desc_col=detect_col(df,["Descrição","Descricao","Histórico","Historico","Description","Descritivo"])
    debit_col=detect_col(df,["Débito","Debito","Debit"])
    credit_col=detect_col(df,["Crédito","Credito","Credit"])
    if not date_col: raise ValueError("Não consegui identificar a DATA no ficheiro contabilístico.")
    if not debit_col and not credit_col: raise ValueError("Não consegui identificar Débito/Crédito no ficheiro contabilístico.")
    out=pd.DataFrame({"data":df[date_col].map(parse_date),"descricao":df[desc_col].map(norm_text) if desc_col else "","debito":df[debit_col].map(norm_amount) if debit_col else 0.0,"credito":df[credit_col].map(norm_amount) if credit_col else 0.0})
    out["origem_id"]=range(1,len(out)+1)
    return out.dropna(subset=["data"]).reset_index(drop=True)

# ---------- Bank profiles / PDF ----------
DATE_RE=re.compile(r"^\d{4}-\d{2}-\d{2}$|^\d{2}-\d{2}-\d{4}$")
MONEY_RE=re.compile(r"^[+-]?\d[\d.\s]*(?:,\d{2})-?$")

def _is_date(s): return bool(DATE_RE.match(str(s).strip()))
def _money_text(s): return bool(MONEY_RE.match(str(s).strip()))
def _money_value(s): return norm_amount(s)

def detect_bank_profile(raw):
    text_parts=[]
    try:
        import fitz
        doc=fitz.open(stream=raw,filetype="pdf")
        for p in doc[:3]: text_parts.append(p.get_text() or "")
    except Exception: pass
    sample=norm_text(" ".join(text_parts))
    if "BANCO ANGOLANO DE INVESTIMENTOS" in sample or "BAIPAOLU" in sample: return "BAI"
    if "BANCO DE FOMENTO ANGOLA" in sample or "BFMXAOLU" in sample: return "BFA"
    if "BANCO BIC" in sample or "BCCBAOLU" in sample: return "BIC"
    if "BANCO DO COMERCIO E INDUSTRIA" in sample or "BANCO DE COMERCIO E INDUSTRIA" in sample or "UDC24659" in sample: return "BCI"
    return "GENÉRICO"

def _group_words(page, tol=3):
    words=page.extract_words(use_text_flow=False,keep_blank_chars=False)
    rows=[]
    for w in sorted(words,key=lambda x:(x['top'],x['x0'])):
        for row in rows:
            if abs(row[0]['top']-w['top'])<=tol:
                row.append(w); break
        else: rows.append([w])
    return rows

def _concat_col(row, xmin, xmax):
    vals=[w['text'] for w in row if xmin<=w['x0']<xmax]
    return "".join(vals).strip()

def _layout_profile(profile):
    if profile=="BAI": return dict(desc=(135,315),debit=(295,410),credit=(410,505),balance=(505,595),date2=(75,130))
    if profile=="BFA": return dict(desc=(115,340),debit=(330,415),credit=(415,505),balance=(500,595),date2=(75,130))
    if profile=="BIC": return dict(desc=(160,360),debit=(350,430),credit=(430,515),balance=(515,595),date2=(75,130))
    if profile=="BCI": return dict(desc=(90,300),debit=(285,390),credit=(390,500),balance=(500,595),date2=(0,0))
    return None

def _parse_layout_pdf(raw, profile):
    prof=_layout_profile(profile)
    if not prof: return None
    import pdfplumber
    records=[]
    with pdfplumber.open(io.BytesIO(raw)) as pdf:
        for page in pdf.pages:
            rows=_group_words(page)
            starts=[]
            for i,row in enumerate(rows):
                # A transaction starts with a movement date in the leftmost date column.
                if any(_is_date(w['text']) and w['x0']<80 for w in row): starts.append(i)
            for j,si in enumerate(starts):
                ei=starts[j+1] if j+1<len(starts) else len(rows)
                block=rows[si:ei]
                # Truncate at bank footer / transport markers so phone numbers and tax IDs are never treated as movements.
                clean=[]
                for r in block:
                    rt=norm_text(" ".join(w['text'] for w in r))
                    if any(k in rt for k in ["A TRANSPORTAR","TRANSPORTE","SALDO FINAL","BANCO BIC S A","BANCO DE FOMENTO ANGOLA S A","ESTE DOCUMENTO FOI GERADO"]):
                        break
                    clean.append(r)
                block=clean
                date_words=[w for r in block[:3] for w in r if _is_date(w['text']) and w['x0']<130]
                if not date_words: continue
                mov=date_words[0]['text']; val=date_words[1]['text'] if len(date_words)>1 else mov
                d=parse_date(mov); dv=parse_date(val)
                if pd.isna(d): continue
                desc=[]; deb_parts=[]; cred_parts=[]
                for r in block:
                    for w in r:
                        x,t=w['x0'],w['text']
                        if _is_date(t): continue
                        nt=norm_text(t)
                        if nt in {"SALDO","INICIAL","A","TRANSPORTAR","TRANSPORTE","SALDO FINAL"}: continue
                        if prof['desc'][0] <= x < prof['debit'][0]: desc.append(t)
                    # Amounts can be split into multiple PDF words (e.g. -5 + 650,00).
                    deb_parts.extend([w['text'] for w in r if prof['debit'][0] <= w['x0'] < prof['credit'][0] and not _is_date(w['text']) and (re.match(r"^[+-]?\d[\d.]*$",w['text']) or _money_text(w['text']))])
                    cred_parts.extend([w['text'] for w in r if prof['credit'][0] <= w['x0'] < prof['balance'][0] and not _is_date(w['text']) and (re.match(r"^[+-]?\d[\d.]*$",w['text']) or _money_text(w['text']))])
                deb_text="".join(deb_parts).replace(" ",""); cred_text="".join(cred_parts).replace(" ","")
                deb=abs(_money_value(deb_text)) if deb_text and re.search(r",\d{2}",deb_text) else 0.0
                cred=abs(_money_value(cred_text)) if cred_text and re.search(r",\d{2}",cred_text) else 0.0
                if deb==0 and cred==0: continue
                desc=" ".join(desc); desc=re.sub(r"\s+"," ",desc).strip()
                records.append([d,dv if not pd.isna(dv) else d,desc,deb,cred])
    if not records: return None
    out=pd.DataFrame(records,columns=["data","data_valor","descricao","debito","credito"])
    out["descricao"]=out["descricao"].map(norm_text); out["origem_id"]=range(1,len(out)+1)
    return out

def _parse_bci_text(raw):
    import fitz
    doc=fitz.open(stream=raw,filetype="pdf")
    records=[]
    date_re=re.compile(r"^\d{2}-\d{2}-\d{4}$")
    for page in doc:
        lines=[x.strip() for x in (page.get_text() or "").splitlines() if x.strip()]
        starts=[i for i,x in enumerate(lines) if date_re.match(x)]
        for j,si in enumerate(starts):
            ei=starts[j+1] if j+1<len(starts) else len(lines)
            block=lines[si:ei]
            if not block: continue
            d=parse_date(block[0]);
            if pd.isna(d): continue
            money=[x for x in block[1:] if _money_text(x)]
            if not money: continue
            amt=_money_value(money[0])
            if pd.isna(amt) or amt==0: continue
            # In BCI the transaction amount carries a trailing '-' for debits.
            debit=abs(amt) if amt<0 else 0.0; credit=amt if amt>0 else 0.0
            # Description is everything before the first monetary token, excluding page/header noise.
            desc=[]
            for x in block[1:]:
                if _money_text(x): break
                if not date_re.match(x) and norm_text(x) not in {"A TRANSPORTAR","TRANSPORTE"}: desc.append(x)
            records.append([d,d," ".join(desc),debit,credit])
    if not records: return None
    out=pd.DataFrame(records,columns=["data","data_valor","descricao","debito","credito"])
    out["descricao"]=out["descricao"].map(norm_text); out["origem_id"]=range(1,len(out)+1)
    return out

def _parse_generic_text(raw):
    import fitz
    doc=fitz.open(stream=raw,filetype="pdf")
    records=[]
    for page in doc:
        lines=[x.strip() for x in (page.get_text() or "").splitlines() if x.strip()]
        starts=[i for i,x in enumerate(lines) if _is_date(x)]
        for j,si in enumerate(starts):
            ei=starts[j+1] if j+1<len(starts) else len(lines); block=lines[si:ei]
            if len(block)<3: continue
            d=parse_date(block[0]);
            if pd.isna(d): continue
            # Look for a signed amount followed by a balance. This fallback is conservative.
            signed=[x for x in block if _money_text(x) and (x.endswith("-") or x.startswith("-"))]
            positives=[x for x in block if _money_text(x) and not x.endswith("-") and not x.startswith("-")]
            if signed: amt=_money_value(signed[0]); debit=abs(amt); credit=0.0
            elif positives:
                # If two positives exist, first is usually the transaction and second the balance.
                amt=_money_value(positives[0]); debit=0.0; credit=amt
            else: continue
            desc=" ".join(x for x in block[1:] if not _money_text(x) and not _is_date(x))
            records.append([d,d,desc,debit,credit])
    if not records: return None
    out=pd.DataFrame(records,columns=["data","data_valor","descricao","debito","credito"])
    out["descricao"]=out["descricao"].map(norm_text); out["origem_id"]=range(1,len(out)+1)
    return out

def _rows_to_bank_df(tables):
    if not tables: return None
    rows=[r for t in tables for r in t if r and any(v not in (None,"") for v in r)]
    header_idx=None
    for i,r in enumerate(rows[:150]):
        txt=" ".join(norm_text(v) for v in r if v)
        if "DATA" in txt and any(x in txt for x in ["DEBIT","CREDIT","VALOR"]): header_idx=i; break
    if header_idx is None: return None
    header=[str(x or "") for x in rows[header_idx]]; data=rows[header_idx+1:]; width=len(header)
    data=[(list(r)+[None]*width)[:width] for r in data]; df=pd.DataFrame(data,columns=header)
    date_col=detect_col(df,["Data","Date","Data Movimento","Data Mov"]); desc_col=detect_col(df,["Descrição","Descricao","Histórico","Historico","Movimento","Descritivo"])
    debit_col=detect_col(df,["Débito","Debito","Debit","Saída","Saida"]); credit_col=detect_col(df,["Crédito","Credito","Credit","Entrada"])
    amount_col=detect_col(df,["Valor","Montante","Amount"])
    if not date_col: return None
    out=pd.DataFrame({"data":df[date_col].map(parse_date),"descricao":df[desc_col].map(norm_text) if desc_col else ""})
    if debit_col or credit_col:
        out["debito"]=df[debit_col].map(norm_amount) if debit_col else 0.0; out["credito"]=df[credit_col].map(norm_amount) if credit_col else 0.0
    elif amount_col:
        a=df[amount_col].map(norm_amount); out["debito"]=a.where(a<0,0).abs(); out["credito"]=a.where(a>=0,0)
    else: return None
    out["origem_id"]=range(1,len(out)+1); out=out.dropna(subset=["data"]).reset_index(drop=True)
    return out if len(out) else None

def read_bank_excel(file):
    raw=file.read() if hasattr(file,"read") else open(file,"rb").read(); bio=io.BytesIO(raw); name=getattr(file,"name",str(file)).lower()
    if name.endswith(".csv"): df=pd.read_csv(bio); profile="GENÉRICO"
    else:
        xls=pd.ExcelFile(bio); best=None; best_score=-1
        for sheet in xls.sheet_names:
            t=pd.read_excel(xls,sheet_name=sheet,header=None)
            # Find the header row containing DATA MOVIMENTO / DEBITO / CREDITO.
            for hi in range(min(30,len(t))):
                vals=[norm_text(x) for x in t.iloc[hi].tolist()]
                score=(3 if any("DATA MOVIMENTO" in x or x=="DATA" for x in vals) else 0)+(3 if any("DEBITO" in x for x in vals) else 0)+(3 if any("CREDITO" in x for x in vals) else 0)
                if score>best_score:
                    best_score=score; best=(t,hi)
        if best is None or best_score<6: raise ValueError("Não consegui identificar a estrutura do extracto bancário Excel.")
        t,hi=best; t=t.iloc[hi:].reset_index(drop=True); t.columns=[str(x or "") for x in t.iloc[0]]; df=t.iloc[1:].reset_index(drop=True); profile="GENÉRICO"
    date_col=detect_col(df,["Data Movimento","Data Mov","Data de Lançamento","Data"]); desc_col=detect_col(df,["Descritivo","Descrição","Descricao","Tipo de Movimento"]); debit_col=detect_col(df,["Debito Kz","Débito","Debito"]); credit_col=detect_col(df,["Credito Kz","Crédito","Credito"])
    if not date_col: raise ValueError("Não consegui identificar a DATA no extracto bancário Excel.")
    if not debit_col and not credit_col: raise ValueError("Não consegui identificar Débito/Crédito no extracto bancário Excel.")
    out=pd.DataFrame({"data":df[date_col].map(parse_date),"descricao":df[desc_col].map(norm_text) if desc_col else "","debito":df[debit_col].map(norm_amount).abs() if debit_col else 0.0,"credito":df[credit_col].map(norm_amount).abs() if credit_col else 0.0})
    sample=" ".join(norm_text(x) for x in df.astype(str).head(5).values.flatten())
    if "BAIPAOLU" in sample or "DATA MOVIMENTO" in norm_text(str(df.columns[0])): profile="BAI"
    out["origem_id"]=range(1,len(out)+1); return out.dropna(subset=["data"]).reset_index(drop=True),profile

def extract_bank_pdf(file, return_profile=False):
    raw=file.read() if hasattr(file,"read") else open(file,"rb").read(); profile=detect_bank_profile(raw)
    df=None
    if profile=="BCI": df=_parse_bci_text(raw)
    else: df=_parse_layout_pdf(raw,profile) if profile!="GENÉRICO" else None
    if df is None: df=_parse_generic_text(raw)
    if df is None: raise ValueError("Não consegui identificar movimentos bancários no PDF. O formato precisa de ser analisado para criar um parser específico.")
    if return_profile: return df,profile
    return df

# ---------- reconciliation ----------
def bank_amount(b): return b["debito"] if b["debito"]>0 else b["credito"]
def acc_amount(a): return a["debito"] if a["debito"]>0 else a["credito"]
def direction_ok(b,a): return (b["debito"]>0 and a["credito"]>0) or (b["credito"]>0 and a["debito"]>0)
def compatible_1to1(b,a,date_tol,amount_tol): return direction_ok(b,a) and abs((b["data"]-a["data"]).days)<=date_tol and abs(bank_amount(b)-acc_amount(a))<=amount_tol
def desc_score(b,a,use_fuzzy):
    if not use_fuzzy or ratio is None or not b["descricao"] or not a["descricao"]: return 0
    return ratio(b["descricao"],a["descricao"])
def group_score(b,group,use_fuzzy):
    if use_fuzzy and ratio is not None and b["descricao"]: return ratio(b["descricao"]," ".join(group["descricao"].tolist()))
    return 0

def find_group_candidates(source_row,target,source_is_bank,date_tol,amount_tol,max_group=3,use_fuzzy=False):
    if source_is_bank:
        target=target[target.apply(lambda x: direction_ok(source_row,x),axis=1)]; target=target[abs(target["data"].sub(source_row["data"]).dt.days)<=date_tol].copy(); target["amt"]=target.apply(acc_amount,axis=1)
        amount=bank_amount(source_row)
    else:
        target=target[target.apply(lambda x: direction_ok(x,source_row),axis=1)]; target=target[abs(target["data"].sub(source_row["data"]).dt.days)<=date_tol].copy(); target["amt"]=target.apply(bank_amount,axis=1)
        amount=acc_amount(source_row)
    target=target[target["amt"]>0].head(40)
    if len(target)<2: return None
    for n in range(2,min(max_group,len(target))+1):
        for idxs in combinations(list(target.index),n):
            g=target.loc[list(idxs)]
            if abs(g["amt"].sum()-amount)<=amount_tol: return list(idxs)
    return None

def make_row(rec_id,tipo,b,a,score,state,explain=""):
    return {"id_reconciliacao":f"REC-{rec_id:04d}","tipo":tipo,"id_banco":int(b["origem_id"]) if b is not None else None,"data_banco":b["data"] if b is not None else None,"descricao_banco":b["descricao"] if b is not None else "","valor_banco":bank_amount(b) if b is not None else 0,"id_contabilidade":int(a["origem_id"]) if a is not None else None,"data_contabilidade":a["data"] if a is not None else None,"descricao_contabilidade":a["descricao"] if a is not None else "","valor_contabilidade":acc_amount(a) if a is not None else 0,"score":score,"estado":state,"explicacao":explain}

def make_group_row(rec_id,tipo,source,group,score,state,explain=""):
    if tipo=="1:N":
        b=source; return {"id_reconciliacao":f"REC-{rec_id:04d}","tipo":tipo,"id_banco":int(b["origem_id"]),"data_banco":b["data"],"descricao_banco":b["descricao"],"valor_banco":bank_amount(b),"id_contabilidade":",".join(str(int(x)) for x in group["origem_id"]),"data_contabilidade":" | ".join(x.strftime("%d/%m/%Y") for x in group["data"]),"descricao_contabilidade":" | ".join(group["descricao"].tolist()),"valor_contabilidade":group.apply(acc_amount,axis=1).sum(),"score":score,"estado":state,"explicacao":explain}
    a=source; return {"id_reconciliacao":f"REC-{rec_id:04d}","tipo":tipo,"id_banco":",".join(str(int(x)) for x in group["origem_id"]),"data_banco":" | ".join(x.strftime("%d/%m/%Y") for x in group["data"]),"descricao_banco":" | ".join(group["descricao"].tolist()),"valor_banco":group.apply(bank_amount,axis=1).sum(),"id_contabilidade":int(a["origem_id"]),"data_contabilidade":a["data"],"descricao_contabilidade":a["descricao"],"valor_contabilidade":acc_amount(a),"score":score,"estado":state,"explicacao":explain}

def reconcile(bank,accounting,date_tolerance=0,amount_tolerance=0.0,use_fuzzy=False,max_group=3):
    bank=bank.copy(); acc=accounting.copy(); used_b=set(); used_a=set(); rows=[]; rec_id=1
    for bi,b in bank.iterrows():
        cand=[]
        for ai,a in acc.iterrows():
            if ai in used_a or not compatible_1to1(b,a,date_tolerance,amount_tolerance): continue
            s=95+(5 if abs((b["data"]-a["data"]).days)==0 and abs(bank_amount(b)-acc_amount(a))==0 else 0); s=min(100,s+round(desc_score(b,a,use_fuzzy)/20)); cand.append((s,ai))
        if cand:
            cand.sort(reverse=True); s,ai=cand[0]; used_b.add(bi); used_a.add(ai); a=acc.loc[ai]
            exp=("Valor exacto" if abs(bank_amount(b)-acc_amount(a))==0 else "Valor dentro da tolerância")+" • "+("Data exacta" if b["data"]==a["data"] else f"Data com diferença de {abs((b['data']-a['data']).days)} dia(s)")+" • Direcção contabilística compatível"
            rows.append(make_row(rec_id,"1:1",b,a,s,"LANÇADO" if s>=95 else "REVER",exp)); rec_id+=1
    for bi,b in bank.iterrows():
        if bi in used_b: continue
        idxs=find_group_candidates(b,acc.drop(index=list(used_a),errors="ignore"),True,date_tolerance,amount_tolerance,max_group,use_fuzzy)
        if idxs:
            used_b.add(bi); used_a.update(idxs); g=acc.loc[idxs]; s=98 if all(b["data"]==d for d in g["data"]) else 95
            rows.append(make_group_row(rec_id,"1:N",b,g,s,"LANÇADO",f"Soma exacta: {bank_amount(b):,.2f} Kz • {len(g)} movimentos contabilísticos • Direcção contabilística compatível")); rec_id+=1
    for ai,a in acc.iterrows():
        if ai in used_a: continue
        idxs=find_group_candidates(a,bank.drop(index=list(used_b),errors="ignore"),False,date_tolerance,amount_tolerance,max_group,use_fuzzy)
        if idxs:
            used_a.add(ai); used_b.update(idxs); g=bank.loc[idxs]; s=98 if all(d==a["data"] for d in g["data"]) else 95
            rows.append(make_group_row(rec_id,"N:1",a,g,s,"LANÇADO",f"Soma exacta: {acc_amount(a):,.2f} Kz • {len(g)} movimentos bancários • Direcção contabilística compatível")); rec_id+=1
    for bi,b in bank.iterrows():
        if bi not in used_b: rows.append(make_row(rec_id,"EXCEPÇÃO",b,None,0,"POR LANÇAR","Movimento bancário sem correspondência contabilística encontrada.")); rec_id+=1
    for ai,a in acc.iterrows():
        if ai not in used_a: rows.append(make_row(rec_id,"EXCEPÇÃO",None,a,0,"RETIRAR","Movimento contabilístico sem correspondência bancária encontrada.")); rec_id+=1
    return pd.DataFrame(rows)

def build_result_excel(result):
    from openpyxl.styles import Font,Alignment
    from openpyxl.utils import get_column_letter
    output=io.BytesIO()
    with pd.ExcelWriter(output,engine="openpyxl") as writer:
        result.to_excel(writer,sheet_name="Reconciliação",index=False)
        for state,sheet in [("LANÇADO","Lançados"),("REVER","Para Revisão"),("POR LANÇAR","Por Lançar"),("RETIRAR","Retirar")]: result[result.estado==state].to_excel(writer,sheet_name=sheet,index=False)
        result[result.tipo.isin(["1:N","N:1"])].to_excel(writer,sheet_name="Agrupamentos",index=False)
        for ws in writer.book.worksheets:
            ws.freeze_panes="A2"; ws.auto_filter.ref=ws.dimensions
            for c in ws[1]: c.font=Font(bold=True); c.alignment=Alignment(horizontal="center")
            for col in range(1,ws.max_column+1):
                letter=get_column_letter(col); ws.column_dimensions[letter].width=min(max(12,max(len(str(c.value or "")) for c in ws[letter])+2),42)
    output.seek(0); return output.getvalue()
