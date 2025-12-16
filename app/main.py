from fastapi import FastAPI, Request, Form
from fastapi.responses import HTMLResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from app.agentes.agente_op import generar_documento_op

app = FastAPI(title="Plataforma Agentes IA")

# Montar archivos estáticos (CSS, JS, Archivos generados)
app.mount("/static", StaticFiles(directory="app/static"), name="static")

# Configurar plantillas HTML
templates = Jinja2Templates(directory="app/templates")

@app.get("/", response_class=HTMLResponse)
async def home(request: Request):
    return templates.TemplateResponse("index.html", {"request": request})

@app.post("/api/agente-op/generar")
async def generar_op(numero_proyecto: str = Form(...)):
    resultado = generar_documento_op(numero_proyecto)
    return resultado
