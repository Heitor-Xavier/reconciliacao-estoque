"""
=============================================================
RECONCILIACAO DE ESTOQUE -- DHL x Sistema Cliente
=============================================================
Autor   : [Seu Nome]
Contato : [seu@email.com] | github.com/[seu_usuario]
Data    : 2024

Descricao:
    Compara duas bases Excel (DHL vs Cliente), identifica
    divergencias de saldo, entradas e saidas, valida o snapshot
    de cada sistema e gera um Excel formatado enviado por e-mail.

Fluxo:
    Excel DHL + Excel Cliente
        --> Reconciliacao (merge + divergencias + snapshot)
        --> Excel formatado (4 abas)
        --> E-mail com anexo (simulado)

Uso:
    1. python scripts/gerar_dados.py   (apenas na 1a vez)
    2. python main.py
=============================================================
"""

import logging, os, sys
from datetime import datetime

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "scripts"))

from reconciliacao import reconciliar
from gerar_excel   import gerar_excel
from email_sender  import enviar_email

# ── Logging ───────────────────────────────────────────────────
os.makedirs("logs", exist_ok=True)
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(),
        logging.FileHandler(f"logs/reconciliacao_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"),
    ]
)
logger = logging.getLogger(__name__)

# ── Configuracoes ─────────────────────────────────────────────
ARQUIVO_DHL     = "dados/sistema_dhl.xlsx"
ARQUIVO_CLIENTE = "dados/sistema_cliente.xlsx"
DATA_REF        = datetime.now().strftime("%B/%Y")
ARQUIVO_SAIDA   = f"relatorios/reconciliacao_{datetime.now().strftime('%Y%m%d')}.xlsx"


def main():
    logger.info("=" * 55)
    logger.info("  RECONCILIACAO DE ESTOQUE -- DHL x CLIENTE")
    logger.info("=" * 55)

    # Etapa 1: Reconciliar
    logger.info("\nEtapa 1/3 -- Reconciliando bases...")
    resultado = reconciliar(ARQUIVO_DHL, ARQUIVO_CLIENTE)

    resumo = resultado["resumo"]
    logger.info(f"  Acuracia: {resumo['Acuracia (%)']}%")
    logger.info(f"  SKUs OK: {resumo['SKUs sem divergencia (OK)']} | "
                f"Divergentes: {resumo['SKUs com divergencia']} | "
                f"So DHL: {resumo['SKUs apenas no DHL']} | "
                f"So Cliente: {resumo['SKUs apenas no Cliente']}")

    # Etapa 2: Gerar Excel
    logger.info("\nEtapa 2/3 -- Gerando Excel...")
    gerar_excel(resultado, ARQUIVO_SAIDA)

    # Etapa 3: Enviar e-mail
    logger.info("\nEtapa 3/3 -- Enviando e-mail...")
    enviar_email(resumo, ARQUIVO_SAIDA, DATA_REF)

    logger.info("\n" + "=" * 55)
    logger.info("  PROCESSO CONCLUIDO COM SUCESSO!")
    logger.info(f"  Excel: {ARQUIVO_SAIDA}")
    logger.info("=" * 55)


if __name__ == "__main__":
    main()
