# Reconcilia Web MVP v0.3

Nova capacidade: reconciliação 1:N e N:1, além do 1:1.

Regras:
- 1:1: correspondência exacta/tolerada;
- 1:N: um movimento bancário pode corresponder a 2-3 movimentos contabilísticos quando a soma coincide e a direcção contabilística é compatível;
- N:1: vários movimentos bancários podem corresponder a um lançamento contabilístico;
- N:N não é automatizado e fica para revisão numa versão futura.

O sistema gera IDs de reconciliação REC-0001, etc., e exporta uma folha Agrupamentos.

Executar:
pip install -r requirements.txt
uvicorn app:app --reload
Abrir http://127.0.0.1:8000
