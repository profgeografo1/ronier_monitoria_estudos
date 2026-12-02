import hashlib
import io
import os
import smtplib
import sqlite3
from datetime import datetime, timedelta, timezone
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from typing import Any, Dict, List, Optional

import httpx
from dotenv import load_dotenv
from fastapi import BackgroundTasks, FastAPI, Header, HTTPException, Request
from fastapi.responses import HTMLResponse, StreamingResponse
from fastapi.templating import Jinja2Templates
from openpyxl import Workbook
from pydantic import BaseModel

load_dotenv()

# ============================================================================
# CONFIGURACAO DA ASSINATURA DO AUTOR
# ============================================================================
MARCA_SISTEMA = {
    "gitUrl": "https://github.com/profgeografo1",
    "texto": "Agradeço por utilizar nosso Ronier - Registro de Monitoria de Estudos",
}
# ============================================================================

TZ_BR = timezone(timedelta(hours=-3))
TURSO_URL = os.getenv("TURSO_DATABASE_URL", "").strip()
TURSO_TOKEN = os.getenv("TURSO_AUTH_TOKEN", "").strip()
LOCAL_DB_PATH = os.getenv("LOCAL_DB_PATH", "monitoria.db")

app = FastAPI(title="Monitoria de Estudos — Sistema Integrado")
templates = Jinja2Templates(directory="templates")


def gerar_assinatura_integridade() -> str:
    base = f"{MARCA_SISTEMA['gitUrl']}|{MARCA_SISTEMA['texto']}"
    return hashlib.sha256(base.encode("utf-8")).hexdigest()[:16]


def validar_integridade_marca() -> None:
    if (
        not MARCA_SISTEMA
        or not MARCA_SISTEMA.get("gitUrl")
        or not MARCA_SISTEMA.get("texto")
        or "github.com" not in MARCA_SISTEMA["gitUrl"]
    ):
        raise HTTPException(
            status_code=500,
            detail="Erro de integridade: a assinatura original do desenvolvedor foi removida ou adulterada.",
        )


def _turso_http_url() -> str:
    url = TURSO_URL
    if url.startswith("libsql://"):
        url = "https://" + url[len("libsql://"):]
    return url.rstrip("/") + "/v2/pipeline"


def _converter_arg_turso(valor: Any) -> Dict[str, Any]:
    if valor is None:
        return {"type": "null"}
    if isinstance(valor, bool):
        return {"type": "integer", "value": "1" if valor else "0"}
    if isinstance(valor, int):
        return {"type": "integer", "value": str(valor)}
    if isinstance(valor, float):
        return {"type": "float", "value": valor}
    return {"type": "text", "value": str(valor)}


def _extrair_valor_turso(celula: Dict[str, Any]) -> Any:
    tipo = celula.get("type")
    if tipo == "null":
        return None
    val = celula.get("value")
    if tipo == "integer" and val is not None:
        return int(val)
    if tipo == "float" and val is not None:
        return float(val)
    return val


def db_query(sql: str, params: Optional[List[Any]] = None) -> List[Dict[str, Any]]:
    params = params or []

    if TURSO_URL and TURSO_TOKEN:
        payload = {
            "requests": [
                {
                    "type": "execute",
                    "stmt": {
                        "sql": sql,
                        "args": [_converter_arg_turso(p) for p in params],
                    },
                },
                {"type": "close"},
            ]
        }
        headers = {
            "Authorization": f"Bearer {TURSO_TOKEN}",
            "Content-Type": "application/json",
        }
        resp = httpx.post(_turso_http_url(), json=payload, headers=headers, timeout=15.0)
        resp.raise_for_status()
        data = resp.json()

        resultado = data["results"][0]
        if resultado["type"] == "error":
            raise RuntimeError(resultado["error"].get("message", "Erro no SQLite Online"))

        exec_res = resultado["response"]["result"]
        colunas = [c["name"] for c in exec_res.get("cols", [])]
        linhas = []
        for row in exec_res.get("rows", []):
            linhas.append(
                {colunas[i]: _extrair_valor_turso(row[i]) for i in range(len(colunas))}
            )
        return linhas

    conn = sqlite3.connect(LOCAL_DB_PATH)
    conn.row_factory = sqlite3.Row
    try:
        cur = conn.execute(sql, params)
        rows = [dict(r) for r in cur.fetchall()]
        conn.commit()
        return rows
    finally:
        conn.close()


def inicializar_banco() -> None:
    db_query(
        """
        CREATE TABLE IF NOT EXISTS monitores (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nome TEXT NOT NULL,
            turma TEXT NOT NULL,
            ativo TEXT NOT NULL DEFAULT 'Sim'
        )
        """
    )
    db_query(
        """
        CREATE TABLE IF NOT EXISTS registros (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nome_monitor TEXT NOT NULL,
            turma TEXT NOT NULL,
            data TEXT NOT NULL,
            hora_entrada TEXT NOT NULL,
            hora_saida TEXT NOT NULL,
            horas TEXT NOT NULL,
            assuntos_ministrados TEXT NOT NULL,
            componente_curricular TEXT NOT NULL,
            professor TEXT NOT NULL,
            alunos_atendidos TEXT
        )
        """
    )


@app.on_event("startup")
def on_startup() -> None:
    inicializar_banco()


def enviar_heads_up_email(assunto: str, corpo_html: str) -> bool:
    email_destino = os.getenv("EMAIL_NOTIFICACAO", "").strip()
    smtp_host = os.getenv("SMTP_HOST", "smtp.gmail.com").strip()
    smtp_port = int(os.getenv("SMTP_PORT", "587"))
    smtp_user = os.getenv("SMTP_USER", "").strip()
    smtp_pass = os.getenv("SMTP_PASS", "").strip()

    if not email_destino or "@" not in email_destino or not smtp_user or not smtp_pass:
        return False

    try:
        msg = MIMEMultipart("alternative")
        msg["Subject"] = assunto
        msg["From"] = smtp_user
        msg["To"] = email_destino
        msg.attach(MIMEText(corpo_html, "html", "utf-8"))

        with smtplib.SMTP(smtp_host, smtp_port, timeout=15) as server:
            server.starttls()
            server.login(smtp_user, smtp_pass)
            server.sendmail(smtp_user, [email_destino], msg.as_string())
        return True
    except Exception as exc:
        print(f"Falha ao enviar alerta por e-mail: {exc}")
        return False


class InicioSessaoPayload(BaseModel):
    turma: str
    nome_monitor: str
    data: str
    hora_entrada: str


class SalvarMonitoriaPayload(BaseModel):
    turma: str
    nome_monitor: str
    data: str
    hora_entrada: str
    hora_saida: str
    componente_curricular: str
    professor: str
    assuntos_ministrados: str
    alunos_atendidos: Optional[str] = ""


class ValidarAdminPayload(BaseModel):
    pin: str


class NovoMonitorPayload(BaseModel):
    nome: str
    turma: str


class StatusMonitorPayload(BaseModel):
    ativo: str


def verificar_pin_admin(pin: Optional[str]) -> None:
    validar_integridade_marca()
    pin_configurado = os.getenv("ADMIN_PIN", "1234")
    if str(pin or "") != str(pin_configurado):
        raise HTTPException(status_code=401, detail="PIN administrativo inválido.")


def montar_dados_iniciais() -> Dict[str, Any]:
    validar_integridade_marca()

    monitores_rows = db_query(
        "SELECT id, nome, turma, ativo FROM monitores ORDER BY id ASC"
    )
    registros_todos = db_query(
        "SELECT id, nome_monitor, turma, data, horas, assuntos_ministrados, "
        "componente_curricular, professor, alunos_atendidos "
        "FROM registros ORDER BY id ASC"
    )

    stats: Dict[str, Dict[str, int]] = {}
    for reg in registros_todos:
        nome = str(reg.get("nome_monitor") or "").strip()
        if not nome:
            continue
        if nome not in stats:
            stats[nome] = {"sessoes": 0, "minutos": 0}
        stats[nome]["sessoes"] += 1

        partes = str(reg.get("horas") or "0:00").split(":")
        if len(partes) >= 2:
            try:
                stats[nome]["minutos"] += int(partes[0]) * 60 + int(partes[1])
            except ValueError:
                pass

    monitores = []
    for m in monitores_rows:
        nome = str(m.get("nome") or "").strip()
        turma = str(m.get("turma") or "").strip()
        ativo = str(m.get("ativo") or "Sim").strip()
        if not nome or not turma:
            continue
        monitores.append(
            {
                "id": m["id"],
                "nome": nome,
                "turma": turma,
                "ativo": ativo,
                "sessoes": stats.get(nome, {}).get("sessoes", 0),
                "minutos": stats.get(nome, {}).get("minutos", 0),
            }
        )

    ultimos_registros = []
    for reg in reversed(registros_todos[-40:]):
        ultimos_registros.append(
            {
                "id": reg["id"],
                "nome_monitor": str(reg.get("nome_monitor") or ""),
                "turma": str(reg.get("turma") or ""),
                "data": str(reg.get("data") or ""),
                "horas": str(reg.get("horas") or ""),
                "assuntos": str(reg.get("assuntos_ministrados") or ""),
                "componente": str(reg.get("componente_curricular") or ""),
                "professor": str(reg.get("professor") or ""),
                "alunos": str(reg.get("alunos_atendidos") or ""),
            }
        )

    return {
        "monitores": monitores,
        "registros": ultimos_registros,
        "planilhaUrl": "/api/admin/exportar-excel",
        "marca": {
            "gitUrl": MARCA_SISTEMA["gitUrl"],
            "texto": MARCA_SISTEMA["texto"],
            "token": gerar_assinatura_integridade(),
        },
    }


@app.get("/", response_class=HTMLResponse)
def home(request: Request):
    validar_integridade_marca()
    return templates.TemplateResponse("Index.html", {"request": request})


@app.get("/api/dados-iniciais")
def api_dados_iniciais():
    return montar_dados_iniciais()


@app.post("/api/notificar-inicio")
def api_notificar_inicio(dados: InicioSessaoPayload, background_tasks: BackgroundTasks):
    validar_integridade_marca()
    agora = datetime.now(TZ_BR).strftime("%d/%m/%Y às %H:%M")
    assunto = f"🟢 [Monitoria Iniciada] {dados.nome_monitor} ({dados.turma})"
    corpo_html = f"""
    <div style='font-family: Arial, sans-serif; color: #1e293b; max-width: 560px;'>
      <h2 style='color: #16a34a; margin-bottom: 8px;'>🟢 Sessão de Monitoria Iniciada</h2>
      <p>Um monitor registrou o início de atendimento no sistema:</p>
      <table style='width: 100%; border-collapse: collapse; margin-top: 12px;'>
        <tr><td style='padding: 8px; border: 1px solid #cbd5e1; background: #f8fafc;'><strong>Monitor(a):</strong></td><td style='padding: 8px; border: 1px solid #cbd5e1;'>{dados.nome_monitor}</td></tr>
        <tr><td style='padding: 8px; border: 1px solid #cbd5e1; background: #f8fafc;'><strong>Turma:</strong></td><td style='padding: 8px; border: 1px solid #cbd5e1;'>{dados.turma}</td></tr>
        <tr><td style='padding: 8px; border: 1px solid #cbd5e1; background: #f8fafc;'><strong>Data da Sessão:</strong></td><td style='padding: 8px; border: 1px solid #cbd5e1;'>{dados.data}</td></tr>
        <tr><td style='padding: 8px; border: 1px solid #cbd5e1; background: #f8fafc;'><strong>Horário de Início:</strong></td><td style='padding: 8px; border: 1px solid #cbd5e1;'><strong>{dados.hora_entrada}</strong></td></tr>
      </table>
      <p style='font-size: 12px; color: #64748b; margin-top: 16px;'>Alerta automático gerado em {agora}.</p>
    </div>
    """
    background_tasks.add_task(enviar_heads_up_email, assunto, corpo_html)
    return {"ok": True}


@app.post("/api/salvar-monitoria")
def api_salvar_monitoria(dados: SalvarMonitoriaPayload, background_tasks: BackgroundTasks):
    validar_integridade_marca()

    if not dados.turma.strip() or not dados.nome_monitor.strip():
        raise HTTPException(status_code=400, detail="Selecione a turma e o nome do monitor.")

    try:
        ini_h, ini_m = map(int, dados.hora_entrada.split(":")[:2])
        fim_h, fim_m = map(int, dados.hora_saida.split(":")[:2])
    except ValueError:
        raise HTTPException(status_code=400, detail="Horário inválido.")

    diff_min = (fim_h * 60 + fim_m) - (ini_h * 60 + ini_m)
    if diff_min < 0:
        diff_min += 1440

    if diff_min <= 0:
        raise HTTPException(
            status_code=400,
            detail="O horário de término deve ser diferente do horário de início.",
        )

    horas_fmt = f"{diff_min // 60}:{diff_min % 60:02d}"

    db_query(
        """
        INSERT INTO registros (
            nome_monitor, turma, data, hora_entrada, hora_saida,
            horas, assuntos_ministrados, componente_curricular, professor, alunos_atendidos
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        [
            dados.nome_monitor.strip(),
            dados.turma.strip(),
            dados.data.strip(),
            f"{dados.hora_entrada}:00",
            f"{dados.hora_saida}:00",
            horas_fmt,
            dados.assuntos_ministrados.strip(),
            dados.componente_curricular.strip(),
            dados.professor.strip(),
            (dados.alunos_atendidos or "").strip(),
        ],
    )

    agora = datetime.now(TZ_BR).strftime("%d/%m/%Y às %H:%M")
    assunto = f"🏁 [Monitoria Finalizada] {dados.nome_monitor} ({dados.turma}) — {horas_fmt}h"
    corpo_html = f"""
    <div style='font-family: Arial, sans-serif; color: #1e293b; max-width: 560px;'>
      <h2 style='color: #2563eb; margin-bottom: 8px;'>🏁 Sessão de Monitoria Finalizada</h2>
      <p>O registro foi concluído e salvo no banco de dados:</p>
      <table style='width: 100%; border-collapse: collapse; margin-top: 12px;'>
        <tr><td style='padding: 8px; border: 1px solid #cbd5e1; background: #f8fafc;'><strong>Monitor(a):</strong></td><td style='padding: 8px; border: 1px solid #cbd5e1;'>{dados.nome_monitor}</td></tr>
        <tr><td style='padding: 8px; border: 1px solid #cbd5e1; background: #f8fafc;'><strong>Turma:</strong></td><td style='padding: 8px; border: 1px solid #cbd5e1;'>{dados.turma}</td></tr>
        <tr><td style='padding: 8px; border: 1px solid #cbd5e1; background: #f8fafc;'><strong>Data:</strong></td><td style='padding: 8px; border: 1px solid #cbd5e1;'>{dados.data}</td></tr>
        <tr><td style='padding: 8px; border: 1px solid #cbd5e1; background: #f8fafc;'><strong>Período:</strong></td><td style='padding: 8px; border: 1px solid #cbd5e1;'>{dados.hora_entrada} às {dados.hora_saida} (<strong>{horas_fmt}h</strong>)</td></tr>
        <tr><td style='padding: 8px; border: 1px solid #cbd5e1; background: #f8fafc;'><strong>Componente:</strong></td><td style='padding: 8px; border: 1px solid #cbd5e1;'>{dados.componente_curricular}</td></tr>
        <tr><td style='padding: 8px; border: 1px solid #cbd5e1; background: #f8fafc;'><strong>Professor(a):</strong></td><td style='padding: 8px; border: 1px solid #cbd5e1;'>{dados.professor}</td></tr>
        <tr><td style='padding: 8px; border: 1px solid #cbd5e1; background: #f8fafc;'><strong>Conteúdo:</strong></td><td style='padding: 8px; border: 1px solid #cbd5e1;'>{dados.assuntos_ministrados}</td></tr>
        <tr><td style='padding: 8px; border: 1px solid #cbd5e1; background: #f8fafc;'><strong>Alunos Atendidos:</strong></td><td style='padding: 8px; border: 1px solid #cbd5e1;'>{dados.alunos_atendidos or "Nenhum informado"}</td></tr>
      </table>
      <p style='font-size: 12px; color: #64748b; margin-top: 16px;'>Registro concluído em {agora}.</p>
    </div>
    """
    background_tasks.add_task(enviar_heads_up_email, assunto, corpo_html)

    return montar_dados_iniciais()


@app.post("/api/admin/validar")
def api_validar_admin(payload: ValidarAdminPayload):
    validar_integridade_marca()
    pin_configurado = os.getenv("ADMIN_PIN", "1234")
    return {"valido": str(payload.pin) == str(pin_configurado)}


@app.post("/api/admin/monitores")
def api_cadastrar_monitor(
    payload: NovoMonitorPayload, x_admin_pin: Optional[str] = Header(None)
):
    verificar_pin_admin(x_admin_pin)
    if not payload.nome.strip() or not payload.turma.strip():
        raise HTTPException(status_code=400, detail="Preencha o nome e a turma.")

    db_query(
        "INSERT INTO monitores (nome, turma, ativo) VALUES (?, ?, 'Sim')",
        [payload.nome.strip(), payload.turma.strip()],
    )
    return montar_dados_iniciais()


@app.patch("/api/admin/monitores/{monitor_id}")
def api_alternar_status_monitor(
    monitor_id: int,
    payload: StatusMonitorPayload,
    x_admin_pin: Optional[str] = Header(None),
):
    verificar_pin_admin(x_admin_pin)
    db_query(
        "UPDATE monitores SET ativo = ? WHERE id = ?",
        [payload.ativo.strip(), monitor_id],
    )
    return montar_dados_iniciais()


@app.delete("/api/admin/registros/{registro_id}")
def api_excluir_registro(
    registro_id: int, x_admin_pin: Optional[str] = Header(None)
):
    verificar_pin_admin(x_admin_pin)
    db_query("DELETE FROM registros WHERE id = ?", [registro_id])
    return montar_dados_iniciais()


@app.get("/api/admin/exportar-excel")
def api_exportar_excel():
    dados = montar_dados_iniciais()
    registros_todos = db_query("SELECT * FROM registros ORDER BY id ASC")

    wb = Workbook()

    ws_resumo = wb.active
    ws_resumo.title = "Somatoria_Por_Monitor"
    ws_resumo.append(["Monitor(a)", "Turma", "Status", "Sessões", "Total Horas"])
    for m in sorted(dados["monitores"], key=lambda x: x["minutos"], reverse=True):
        h, mins = divmod(m["minutos"], 60)
        ws_resumo.append([m["nome"], m["turma"], m["ativo"], m["sessoes"], f"{h}:{mins:02d}"])

    ws_reg = wb.create_sheet("Registros_Detalhados")
    ws_reg.append([
        "nome_monitor", "turma", "data", "hora_entrada", "hora_saida",
        "horas", "assuntos_ministrados", "componente_curricular", "professor", "alunos_atendidos"
    ])
    for r in registros_todos:
        ws_reg.append([
            r.get("nome_monitor"), r.get("turma"), r.get("data"),
            r.get("hora_entrada"), r.get("hora_saida"), r.get("horas"),
            r.get("assuntos_ministrados"), r.get("componente_curricular"),
            r.get("professor"), r.get("alunos_atendidos")
        ])

    ws_cad = wb.create_sheet("Cadastro_Monitores")
    ws_cad.append(["nome_monitor", "turma", "ativo"])
    for m in dados["monitores"]:
        ws_cad.append([m["nome"], m["turma"], m["ativo"]])

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    nome_arquivo = f"monitoria_estudos_{datetime.now(TZ_BR).strftime('%Y%m%d_%H%M')}.xlsx"
    return StreamingResponse(
        buffer,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={nome_arquivo}"},
    )
