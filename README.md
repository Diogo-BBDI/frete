# Calculadora de Frete em Lote

Projeto FastAPI para consultar frete VTEX em massa via planilha Excel e gerar:
- arquivos por lote (1.000 CEPs por arquivo)
- dashboard consolidado em Excel

## Rodar local

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
uvicorn app:app --host 0.0.0.0 --port 8000
```

Abra `http://localhost:8000`.

## Estrutura

- `app.py`: API e processamento em background
- `static/frete.html`: interface web
- `scripts/calcular_frete.py`: consulta de fretes e gera lotes
- `scripts/gerar_dashboard.py`: gera dashboard final
- `entrada_frete.xlsx`: template de entrada

## Deploy no Coolify (recomendado)

Este repositório já inclui `Dockerfile`.

1. Suba o projeto no GitHub
2. No Coolify, crie um novo recurso a partir do repositório
3. Build Pack: `Dockerfile`
4. Porta exposta: `8000`
5. Health check path: `/health`

Se quiser outra porta interna, ajuste o `Dockerfile`/comando de start.
