
from fastapi import FastAPI,UploadFile,File,HTTPException
from fastapi.responses import HTMLResponse,StreamingResponse
from fastapi.staticfiles import StaticFiles
from pathlib import Path
import io,pandas as pd
from reconciliation_engine import extract_bank_pdf,read_accounting_excel,reconcile,build_result_excel

app=FastAPI(title="Reconcilia",version="0.3.0")
BASE=Path(__file__).parent
app.mount("/static",StaticFiles(directory=BASE/"static"),name="static")
@app.get("/",response_class=HTMLResponse)
def home(): return (BASE/"static"/"index.html").read_text(encoding="utf-8")
@app.post("/api/reconcile")
async def api_reconcile(bank_file:UploadFile=File(...),accounting_file:UploadFile=File(...),date_tolerance:int=0,amount_tolerance:float=0.0,fuzzy:bool=False,max_group:int=3):
    try:
        if not bank_file.filename.lower().endswith(".pdf"): raise ValueError("O extracto bancário deve ser PDF.")
        if not accounting_file.filename.lower().endswith((".xlsx",".xls",".csv")): raise ValueError("O ficheiro contabilístico deve ser XLSX, XLS ou CSV.")
        bank=extract_bank_pdf(io.BytesIO(await bank_file.read()))
        a=io.BytesIO(await accounting_file.read()); a.name=accounting_file.filename
        acc=read_accounting_excel(a)
        result=reconcile(bank,acc,int(date_tolerance),float(amount_tolerance),bool(fuzzy),int(max_group))
    except Exception as e: raise HTTPException(422,str(e))
    return {"summary":{
        "movimentos_banco":int(len(bank)),
        "lancados":int((result.estado=="LANÇADO").sum()),
        "rever":int((result.estado=="REVER").sum()),
        "por_lancar":int((result.estado=="POR LANÇAR").sum()),
        "retirar":int((result.estado=="RETIRAR").sum()),
        "agrupamentos":int(result.tipo.isin(["1:N","N:1"]).sum())
    },"columns":list(result.columns),"rows":result.where(pd.notna(result),None).to_dict("records")}
@app.post("/api/export")
async def api_export(payload:dict):
    try: content=build_result_excel(pd.DataFrame(payload["rows"]))
    except Exception as e: raise HTTPException(422,str(e))
    return StreamingResponse(io.BytesIO(content),media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",headers={"Content-Disposition":'attachment; filename="Reconciliação_Bancária.xlsx"'})
