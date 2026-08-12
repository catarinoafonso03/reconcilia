from fastapi import FastAPI,UploadFile,File,HTTPException
from fastapi.responses import HTMLResponse,StreamingResponse
from fastapi.staticfiles import StaticFiles
from pathlib import Path
import io,json,pandas as pd
from reconciliation_engine import extract_bank_pdf,read_bank_excel,read_accounting_excel,reconcile,build_result_excel

app=FastAPI(title="Reconcilia",version="0.6.0")
BASE=Path(__file__).parent
app.mount("/static",StaticFiles(directory=BASE/"static"),name="static")
@app.get("/",response_class=HTMLResponse)
def home(): return (BASE/"static"/"index.html").read_text(encoding="utf-8")
@app.post("/api/reconcile")
async def api_reconcile(bank_file:UploadFile=File(...),accounting_file:UploadFile=File(...),date_tolerance:int=0,amount_tolerance:float=0.0,fuzzy:bool=False,max_group:int=3):
    try:
        braw=await bank_file.read(); bname=bank_file.filename.lower()
        if bname.endswith('.pdf'):
            bank,profile=extract_bank_pdf(io.BytesIO(braw),return_profile=True)
        elif bname.endswith(('.xlsx','.xls','.csv')):
            b=io.BytesIO(braw); b.name=bank_file.filename; bank,profile=read_bank_excel(b)
        else: raise ValueError("O extracto bancário deve ser PDF, XLSX, XLS ou CSV.")
        araw=io.BytesIO(await accounting_file.read()); araw.name=accounting_file.filename
        if not accounting_file.filename.lower().endswith((".xlsx",".xls",".csv")): raise ValueError("O ficheiro contabilístico deve ser XLSX, XLS ou CSV.")
        acc=read_accounting_excel(araw)
        result=reconcile(bank,acc,int(date_tolerance),float(amount_tolerance),bool(fuzzy),int(max_group))
    except Exception as e: raise HTTPException(422,str(e))
    return {"summary":{"banco_detectado":profile,"movimentos_banco":int(len(bank)),"movimentos_contabilidade":int(len(acc)),"lancados":int((result.estado=="LANÇADO").sum()),"rever":int((result.estado=="REVER").sum()),"por_lancar":int((result.estado=="POR LANÇAR").sum()),"retirar":int((result.estado=="RETIRAR").sum()),"agrupamentos":int(result.tipo.isin(["1:N","N:1"]).sum())},"columns":list(result.columns),"rows":json.loads(result.to_json(orient="records",date_format="iso"))}
@app.post("/api/export")
async def api_export(payload:dict):
    try: content=build_result_excel(pd.DataFrame(payload["rows"]))
    except Exception as e: raise HTTPException(422,str(e))
    return StreamingResponse(io.BytesIO(content),media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",headers={"Content-Disposition":'attachment; filename="Reconciliação_Bancária.xlsx"'})
