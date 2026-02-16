
from openpyxl import load_workbook


def analisar_pagamentos(caminho_arquivo):
    try:
        workbook = load_workbook(caminho_arquivo)
        sheet = workbook.active

        pagos = 0
        pendentes = 0

        for row in range(2, sheet.max_row + 1):
            nome = sheet.cell(row=row, column=1).value
            status = sheet.cell(row=row, column=2).value

            if not nome and not status:
                continue

            if status and status.lower() == "pago":
                pagos += 1
            elif status and status.lower() == "pendente":
                pendentes += 1

        print("\nResumo:")
        print(f"Pagos: {pagos}")
        print(f"Pendentes: {pendentes}")

    except FileNotFoundError:
        print("Erro: Arquivo não encontrado.")
    except Exception as e:
        print(f"Erro inesperado: {e}")
    finally:
        print("Processo finalizado.")


if __name__ == "__main__":
    analisar_pagamentos("clientes.xlsx")
