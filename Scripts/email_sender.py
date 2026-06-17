"""
email_sender.py
---------------
Envia (ou simula) o e-mail com o Excel de reconciliacao em anexo.
Configure MODO_SIMULACAO = False e as variaveis de ambiente para envio real.
"""

import smtplib, os, logging
from email.mime.multipart import MIMEMultipart
from email.mime.text      import MIMEText
from email.mime.base      import MIMEBase
from email                import encoders
from datetime             import datetime

logger = logging.getLogger(__name__)

EMAIL_REMETENTE     = os.getenv("EMAIL_REMETENTE", "reconciliacao@empresa.com")
EMAIL_SENHA         = os.getenv("EMAIL_SENHA",      "SUA_SENHA")
SMTP_HOST           = os.getenv("SMTP_HOST",        "smtp.gmail.com")
SMTP_PORT           = int(os.getenv("SMTP_PORT",    "587"))
MODO_SIMULACAO      = True

EMAIL_DESTINATARIOS = [
    "gestor.logistica@empresa.com",
    "cliente@cliente.com",
]


def _html(resumo: dict, data_ref: str) -> str:
    acuracia = resumo["Acuracia (%)"]
    cor_ac   = "#70AD47" if acuracia >= 95 else "#ED7D31" if acuracia >= 80 else "#FF0000"
    semaforo = "VERDE - Dentro do esperado" if acuracia >= 95 else \
               "AMARELO - Requer atencao"   if acuracia >= 80 else \
               "VERMELHO - Requer acao imediata"

    linhas_tabela = [
        ("Total de SKUs analisados",        resumo["Total SKUs analisados"],        None),
        ("SKUs sem divergencia (OK)",        resumo["SKUs sem divergencia (OK)"],   "#70AD47"),
        ("SKUs com divergencia",             resumo["SKUs com divergencia"],         "#ED7D31" if resumo["SKUs com divergencia"] > 0 else None),
        ("SKUs somente no DHL",              resumo["SKUs apenas no DHL"],           "#2E75B6" if resumo["SKUs apenas no DHL"] > 0 else None),
        ("SKUs somente no Cliente",          resumo["SKUs apenas no Cliente"],       "#7030A0" if resumo["SKUs apenas no Cliente"] > 0 else None),
        ("Diferenca total de Saldo Atual",   resumo["Diferenca total Saldo_Atual"],  "#FF0000" if resumo["Diferenca total Saldo_Atual"] != 0 else None),
        ("Erros de Snapshot DHL",            resumo["Erros snapshot DHL"],           "#FF0000" if resumo["Erros snapshot DHL"] > 0 else None),
        ("Erros de Snapshot Cliente",        resumo["Erros snapshot Cliente"],       "#FF0000" if resumo["Erros snapshot Cliente"] > 0 else None),
    ]

    rows_html = ""
    for i, (label, valor, cor) in enumerate(linhas_tabela):
        bg = "#F9F9F9" if i % 2 == 0 else "#FFFFFF"
        estilo_valor = f"color:{cor}; font-weight:bold;" if cor else "font-weight:bold;"
        rows_html += f"""
        <tr style="background:{bg};">
          <td style="padding:9px 12px; border:1px solid #ddd;">{label}</td>
          <td style="padding:9px 12px; border:1px solid #ddd; text-align:center; {estilo_valor}">{valor}</td>
        </tr>"""

    return f"""
    <html><body style="font-family:Calibri,Arial,sans-serif; color:#222; max-width:680px; margin:auto;">
      <div style="background:#1F4E79; padding:22px 28px; border-radius:8px 8px 0 0;">
        <h2 style="color:#fff; margin:0; font-size:20px;">Reconciliacao de Estoque</h2>
        <p  style="color:#BDD7EE; margin:6px 0 0; font-size:13px;">Referencia: {data_ref}</p>
      </div>
      <div style="padding:22px 28px; border:1px solid #ddd; border-top:none; border-radius:0 0 8px 8px;">
        <p>Prezados,</p>
        <p>Segue em anexo o relatorio de <strong>reconciliacao de estoque</strong> entre o sistema DHL e o sistema do cliente.</p>

        <div style="background:#F0F7EE; border-left:4px solid {cor_ac}; padding:12px 16px; border-radius:0 6px 6px 0; margin:16px 0;">
          <strong style="color:{cor_ac}; font-size:16px;">Acuracia: {acuracia}%</strong>
          <span style="color:#555; font-size:13px; margin-left:12px;">{semaforo}</span>
        </div>

        <h3 style="color:#1F4E79; border-bottom:2px solid #BDD7EE; padding-bottom:6px;">Resumo dos Indicadores</h3>
        <table style="border-collapse:collapse; width:100%; font-size:14px;">
          {rows_html}
        </table>

        <p style="color:#555; font-size:13px; margin-top:18px;">
          O arquivo Excel em anexo contem 4 abas:<br>
          <strong>1. Resumo Executivo</strong> -- Indicadores e grafico de status<br>
          <strong>2. Comparativo</strong> -- Linha a linha DHL x Cliente<br>
          <strong>3. Snapshot DHL</strong> -- Validacao interna do nosso sistema<br>
          <strong>4. Snapshot Cliente</strong> -- Validacao interna do sistema do cliente
        </p>
        <p style="color:#999; font-size:11px; border-top:1px solid #eee; padding-top:10px;">
          Gerado automaticamente em {datetime.now().strftime('%d/%m/%Y %H:%M')} |
          Dados fictícios para fins de portfolio
        </p>
      </div>
    </body></html>
    """


def enviar_email(resumo: dict, caminho_excel: str, data_ref: str):
    if MODO_SIMULACAO:
        logger.info("EMAIL [SIMULACAO] -- nao enviado (MODO_SIMULACAO = True)")
        logger.info(f"  De:      {EMAIL_REMETENTE}")
        logger.info(f"  Para:    {', '.join(EMAIL_DESTINATARIOS)}")
        logger.info(f"  Assunto: Reconciliacao de Estoque -- {data_ref}")
        logger.info(f"  Anexo:   {caminho_excel}")
        logger.info("  Para envio real: MODO_SIMULACAO = False + variaveis de ambiente")
        return

    msg            = MIMEMultipart("alternative")
    msg["Subject"] = f"Reconciliacao de Estoque -- {data_ref}"
    msg["From"]    = EMAIL_REMETENTE
    msg["To"]      = ", ".join(EMAIL_DESTINATARIOS)
    msg.attach(MIMEText(_html(resumo, data_ref), "html"))

    with open(caminho_excel, "rb") as f:
        parte = MIMEBase("application", "octet-stream")
        parte.set_payload(f.read())
        encoders.encode_base64(parte)
        parte.add_header("Content-Disposition",
                         f'attachment; filename="{os.path.basename(caminho_excel)}"')
        msg.attach(parte)

    with smtplib.SMTP(SMTP_HOST, SMTP_PORT) as sv:
        sv.starttls()
        sv.login(EMAIL_REMETENTE, EMAIL_SENHA)
        sv.sendmail(EMAIL_REMETENTE, EMAIL_DESTINATARIOS, msg.as_string())

    logger.info(f"Email enviado para: {', '.join(EMAIL_DESTINATARIOS)}")
