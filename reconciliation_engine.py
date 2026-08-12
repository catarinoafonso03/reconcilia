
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
    if "," in s and "." in s: s=s.replace(".","").replace(",",".")
    elif "," in s: s=s.replace(",",".")
    try: return float(s)
    except: return np.nan

def parse_date(x): return pd.to_datetime(x,dayfirst=True,errors="coerce")

def detect_col(df,candidates):
    cols={norm_text(c):c for c in df.columns}
    for x in candidates:
        if norm_text(x) in cols: return cols[norm_text(x)]
    for c in df.columns:
        nc=norm_text(c)
        if any(norm_text(x) in nc for x in candidates): return c
    return None

def read_accounting_excel(file):
    raw=file.read() if hasattr(file,"read") else open(file,"rb").read()
    bio=io.BytesIO(raw); name=getattr(file,"name",str(file)).lower()
    if name.endswith(".csv"): df=pd.read_csv(bio)
    else:
        xls=pd.ExcelFile(bio); best=None; best_score=-1
        for sheet in xls.sheet_names:
            t=pd.read_excel(xls,sheet_name=sheet)
            cols=[norm_text(c) for c in t.columns]
            score=(2 if any("DATA" in c for c in cols) else 0)+(2 if any("DEBIT" in c for c in cols) else 0)+(2 if any("CREDIT" in c for c in cols) else 0)+(1 if any("DESCRI" in c for c in cols) else 0)
            if score>best_score: best_score,best=score,t
        df=best
    date_col=detect_col(df,["Data","Date"])
    desc_col=detect_col(df,["Descrição","Descricao","Histórico","Historico","Description"])
    debit_col=detect_col(df,["Débito","Debito","Debit"])
    credit_col=detect_col(df,["Crédito","Credito","Credit"])
    if not date_col: raise ValueError("Não consegui identificar a DATA no ficheiro contabilístico.")
    if not debit_col and not credit_col: raise ValueError("Não consegui identificar Débito/Crédito no ficheiro contabilístico.")
    out=pd.DataFrame({
        "data":df[date_col].map(parse_date),
        "descricao":df[desc_col].map(norm_text) if desc_col else "",
        "debito":df[debit_col].map(norm_amount) if debit_col else 0.0,
        "credito":df[credit_col].map(norm_amount) if credit_col else 0.0,
    })
    out["origem_id"]=range(1,len(out)+1)
    return out.dropna(subset=["data"]).reset_index(drop=True)

def extract_bank_pdf(file):
    import pdfplumber
    raw=file.read() if hasattr(file,"read") else open(file,"rb").read()
    tables=[]
    with pdfplumber.open(io.BytesIO(raw)) as pdf:
        for page in pdf.pages:
            for t in page.extract_tables() or []:
                if t: tables.append(t)
    if not tables: raise ValueError("Não foi encontrada uma tabela no PDF. O ficheiro pode ser digitalizado ou ter um formato bancário ainda não configurado.")
    rows=[r for t in tables for r in t if r and any(v not in (None,"") for v in r)]
    header_idx=None
    for i,r in enumerate(rows[:100]):
        txt=" ".join(norm_text(v) for v in r if v)
        if "DATA" in txt and any(x in txt for x in ["VALOR","DEBIT","CREDIT","DÉBITO","CRÉDITO"]):
            header_idx=i; break
    if header_idx is None:
        first=tables[0]; header=[str(x or "") for x in first[0]]; data=first[1:]
    else:
        header=[str(x or "") for x in rows[header_idx]]; data=rows[header_idx+1:]
    width=len(header); data=[(list(r)+[None]*width)[:width] for r in data]
    df=pd.DataFrame(data,columns=header)
    date_col=detect_col(df,["Data","Date","Data Movimento"])
    desc_col=detect_col(df,["Descrição","Descricao","Histórico","Historico","Movimento"])
    debit_col=detect_col(df,["Débito","Debito","Debit","Saída","Saida"])
    credit_col=detect_col(df,["Crédito","Credito","Credit","Entrada"])
    amount_col=detect_col(df,["Valor","Montante","Amount"])
    if not date_col: raise ValueError("Não consegui identificar a DATA no PDF bancário.")
    out=pd.DataFrame({"data":df[date_col].map(parse_date),"descricao":df[desc_col].map(norm_text) if desc_col else ""})
    if debit_col or credit_col:
        out["debito"]=df[debit_col].map(norm_amount) if debit_col else 0.0
        out["credito"]=df[credit_col].map(norm_amount) if credit_col else 0.0
    elif amount_col:
        a=df[amount_col].map(norm_amount); out["debito"]=a.where(a<0,0).abs(); out["credito"]=a.where(a>=0,0)
    else: raise ValueError("Não consegui identificar Valor/Débito/Crédito no PDF bancário.")
    out["origem_id"]=range(1,len(out)+1)
    return out.dropna(subset=["data"]).reset_index(drop=True)

def bank_amount(b): return b["debito"] if b["debito"]>0 else b["credito"]
def acc_amount(a): return a["debito"] if a["debito"]>0 else a["credito"]

def direction_ok(b,a):
    # Excel rule: bank debit <-> accounting credit; bank credit <-> accounting debit
    return (b["debito"]>0 and a["credito"]>0) or (b["credito"]>0 and a["debito"]>0)

def compatible_1to1(b,a,date_tol,amount_tol):
    return direction_ok(b,a) and abs((b["data"]-a["data"]).days)<=date_tol and abs(bank_amount(b)-acc_amount(a))<=amount_tol

def desc_score(b,a,use_fuzzy):
    if not use_fuzzy or ratio is None or not b["descricao"] or not a["descricao"]: return 0
    return ratio(b["descricao"],a["descricao"])

def group_score(b, group, use_fuzzy):
    if not group: return 0
    if use_fuzzy and ratio is not None and b["descricao"]:
        txt=" ".join(group["descricao"].tolist())
        return ratio(b["descricao"],txt)
    return 0

def find_group_candidates(source_row, target, source_is_bank, date_tol, amount_tol, max_group=3, use_fuzzy=False):
    """
    Finds 2..max_group target rows that can represent the source amount.
    We keep this intentionally conservative: same direction, dates within tolerance,
    and exact/tolerant sum. The group must not mix opposite accounting directions.
    """
    if source_is_bank:
        target = target[target.apply(lambda x: direction_ok(source_row,x),axis=1)]
        target = target[abs(target["data"].sub(source_row["data"]).dt.days)<=date_tol]
        target = target.copy()
        target["amt"]=target.apply(acc_amount,axis=1)
        target["diff"]=abs(target["amt"]-bank_amount(source_row))
    else:
        target = target[target.apply(lambda x: direction_ok(x,source_row),axis=1)]
        target = target[abs(target["data"].sub(source_row["data"]).dt.days)<=date_tol]
        target = target.copy()
        target["amt"]=target.apply(bank_amount,axis=1)
        target["diff"]=abs(target["amt"]-acc_amount(source_row))
    target=target[target["amt"]>0].sort_values(["diff","data"]).head(30)
    if len(target)<2: return None
    amount=bank_amount(source_row) if source_is_bank else acc_amount(source_row)
    for n in range(2,min(max_group,len(target))+1):
        for idxs in combinations(list(target.index),n):
            g=target.loc[list(idxs)]
            if abs(g["amt"].sum()-amount)<=amount_tol:
                return list(idxs)
    return None

def reconcile(bank, accounting, date_tolerance=0, amount_tolerance=0.0, use_fuzzy=False, max_group=3):
    bank=bank.copy(); acc=accounting.copy()
    used_b=set(); used_a=set(); rows=[]; rec_id=1

    # Pass 1: exact/simple 1:1
    for bi,b in bank.iterrows():
        candidates=[]
        for ai,a in acc.iterrows():
            if ai in used_a: continue
            if compatible_1to1(b,a,date_tolerance,amount_tolerance):
                s=95
                s += 5 if abs((b["data"]-a["data"]).days)==0 and abs(bank_amount(b)-acc_amount(a))==0 else 0
                s=min(100,s+round(desc_score(b,a,use_fuzzy)/20))
                candidates.append((s,ai))
        if candidates:
            candidates.sort(reverse=True); s,ai=candidates[0]
            used_b.add(bi); used_a.add(ai)
            a=acc.loc[ai]
            rows.append(make_row(rec_id,"1:1",b,a,s,"LANÇADO" if s>=95 else "REVER"))
            rec_id+=1

    # Pass 2: 1:N from remaining bank -> accounting
    for bi,b in bank.iterrows():
        if bi in used_b: continue
        remaining=acc.drop(index=list(used_a),errors="ignore")
        idxs=find_group_candidates(b,remaining,True,date_tolerance,amount_tolerance,max_group,use_fuzzy)
        if idxs:
            used_b.add(bi); used_a.update(idxs)
            g=acc.loc[idxs]
            s=95
            if all(abs((b["data"]-d).days)==0 for d in g["data"]): s+=3
            if use_fuzzy: s=min(100,s+round(group_score(b,g,use_fuzzy)/25))
            state="REVER" if s<95 else "LANÇADO"
            rows.append(make_group_row(rec_id,"1:N",b,g,s,state))
            rec_id+=1

    # Pass 3: N:1 from remaining accounting -> bank
    for ai,a in acc.iterrows():
        if ai in used_a: continue
        remaining=bank.drop(index=list(used_b),errors="ignore")
        idxs=find_group_candidates(a,remaining,False,date_tolerance,amount_tolerance,max_group,use_fuzzy)
        if idxs:
            used_a.add(ai); used_b.update(idxs)
            g=bank.loc[idxs]
            s=95
            if all(abs((d-a["data"]).days)==0 for d in g["data"]): s+=3
            if use_fuzzy: s=min(100,s+round(group_score(a,g,use_fuzzy)/25))
            state="REVER" if s<95 else "LANÇADO"
            rows.append(make_group_row(rec_id,"N:1",a,g,s,state))
            rec_id+=1

    # Remaining exceptions
    for bi,b in bank.iterrows():
        if bi not in used_b:
            rows.append(make_row(rec_id,"EXCEPÇÃO",b,None,0,"POR LANÇAR")); rec_id+=1
    for ai,a in acc.iterrows():
        if ai not in used_a:
            rows.append(make_row(rec_id,"EXCEPÇÃO",None,a,0,"RETIRAR")); rec_id+=1

    return pd.DataFrame(rows)

def make_row(rec_id,tipo,b,a,score,state):
    return {
        "id_reconciliacao":f"REC-{rec_id:04d}","tipo":tipo,
        "id_banco":int(b["origem_id"]) if b is not None else None,
        "data_banco":b["data"] if b is not None else None,
        "descricao_banco":b["descricao"] if b is not None else "",
        "valor_banco":bank_amount(b) if b is not None else 0,
        "id_contabilidade":int(a["origem_id"]) if a is not None else None,
        "data_contabilidade":a["data"] if a is not None else None,
        "descricao_contabilidade":a["descricao"] if a is not None else "",
        "valor_contabilidade":acc_amount(a) if a is not None else 0,
        "score":score,"estado":state
    }

def make_group_row(rec_id,tipo,source,group,score,state):
    if tipo=="1:N":
        b=source; a_desc=" | ".join(group["descricao"].tolist()); a_ids=",".join(str(int(x)) for x in group["origem_id"])
        return {"id_reconciliacao":f"REC-{rec_id:04d}","tipo":tipo,"id_banco":int(b["origem_id"]),"data_banco":b["data"],"descricao_banco":b["descricao"],"valor_banco":bank_amount(b),
                "id_contabilidade":a_ids,"data_contabilidade":" | ".join(x.strftime("%d/%m/%Y") for x in group["data"]),"descricao_contabilidade":a_desc,"valor_contabilidade":group["origem_id"].map(lambda _:0).sum()+group.apply(acc_amount,axis=1).sum(),"score":score,"estado":state}
    a=group
    b_desc=" | ".join(a["descricao"].tolist())
    b_ids=",".join(str(int(x)) for x in a["origem_id"])
    return {"id_reconciliacao":f"REC-{rec_id:04d}","tipo":tipo,"id_banco":b_ids,
            "data_banco":" | ".join(x.strftime("%d/%m/%Y") for x in a["data"]),
            "descricao_banco":b_desc,"valor_banco":a.apply(bank_amount,axis=1).sum(),
            "id_contabilidade":int(source["origem_id"]),"data_contabilidade":source["data"],
            "descricao_contabilidade":source["descricao"],"valor_contabilidade":acc_amount(source),
            "score":score,"estado":state}

def build_result_excel(result):
    from openpyxl.styles import Font, Alignment
    from openpyxl.utils import get_column_letter
    output=io.BytesIO()
    with pd.ExcelWriter(output,engine="openpyxl") as writer:
        result.to_excel(writer,sheet_name="Reconciliação",index=False)
        for state,sheet in [("LANÇADO","Lançados"),("REVER","Para Revisão"),("POR LANÇAR","Por Lançar"),("RETIRAR","Retirar")]:
            result[result.estado==state].to_excel(writer,sheet_name=sheet,index=False)
        result[result.tipo.isin(["1:N","N:1"])].to_excel(writer,sheet_name="Agrupamentos",index=False)
        wb=writer.book
        for ws in wb.worksheets:
            ws.freeze_panes="A2"; ws.auto_filter.ref=ws.dimensions
            for c in ws[1]: c.font=Font(bold=True); c.alignment=Alignment(horizontal="center")
            for col in range(1,ws.max_column+1):
                letter=get_column_letter(col); ws.column_dimensions[letter].width=min(max(12,max(len(str(c.value or "")) for c in ws[letter])+2),42)
    output.seek(0); return output.getvalue()
