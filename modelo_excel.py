import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

COLUNAS_EXCEL = [
    "NOME_FAVORECIDO",
    "DOCUMENTO_FAVORECIDO",
    "TIPO_CHAVE_PIX",
    "CHAVE_PIX",
    "BANCO_FAVORECIDO",
    "AGENCIA_FAVORECIDO",
    "CONTA_FAVORECIDO",
    "DAC_FAVORECIDO",
    "TIPO_CONTA",
    "VALOR",
    "DATA_PAGAMENTO",
    "IDENTIFICADOR_PAGTO",
    "MENSAGEM_PIX"
]

EXEMPLOS = [
    {
        "NOME_FAVORECIDO": "JOAO SILVA SANTOS",
        "DOCUMENTO_FAVORECIDO": "123.456.789-09",
        "TIPO_CHAVE_PIX": "CPF_CNPJ",
        "CHAVE_PIX": "12345678909",
        "BANCO_FAVORECIDO": "",
        "AGENCIA_FAVORECIDO": "",
        "CONTA_FAVORECIDO": "",
        "DAC_FAVORECIDO": "",
        "TIPO_CONTA": "",
        "VALOR": 150.75,
        "DATA_PAGAMENTO": "15/10/2026",
        "IDENTIFICADOR_PAGTO": "NF-1025",
        "MENSAGEM_PIX": "PAGAMENTO FORNECEDOR NF 1025"
    },
    {
        "NOME_FAVORECIDO": "MARIA OLIVEIRA LTDA",
        "DOCUMENTO_FAVORECIDO": "12.345.678/0001-95",
        "TIPO_CHAVE_PIX": "EMAIL",
        "CHAVE_PIX": "financeiro@mariaoliveira.com.br",
        "BANCO_FAVORECIDO": "",
        "AGENCIA_FAVORECIDO": "",
        "CONTA_FAVORECIDO": "",
        "DAC_FAVORECIDO": "",
        "TIPO_CONTA": "",
        "VALOR": 3200.00,
        "DATA_PAGAMENTO": "15/10/2026",
        "IDENTIFICADOR_PAGTO": "BOL-5541",
        "MENSAGEM_PIX": "SERVICOS PRESTADOS OUTUBRO"
    },
    {
        "NOME_FAVORECIDO": "CARLOS EDUARDO PEREIRA",
        "DOCUMENTO_FAVORECIDO": "987.654.321-00",
        "TIPO_CHAVE_PIX": "TELEFONE",
        "CHAVE_PIX": "+5511999998888",
        "BANCO_FAVORECIDO": "",
        "AGENCIA_FAVORECIDO": "",
        "CONTA_FAVORECIDO": "",
        "DAC_FAVORECIDO": "",
        "TIPO_CONTA": "",
        "VALOR": 450.00,
        "DATA_PAGAMENTO": "",
        "IDENTIFICADOR_PAGTO": "REC-99",
        "MENSAGEM_PIX": "REEMBOLSO DESPESAS"
    },
    {
        "NOME_FAVORECIDO": "PEDRO ALVES SOUZA",
        "DOCUMENTO_FAVORECIDO": "333.444.555-08",
        "TIPO_CHAVE_PIX": "DADOS_BANCARIOS",
        "CHAVE_PIX": "",
        "BANCO_FAVORECIDO": "341",
        "AGENCIA_FAVORECIDO": "0057",
        "CONTA_FAVORECIDO": "12345",
        "DAC_FAVORECIDO": "6",
        "TIPO_CONTA": "CORRENTE",
        "VALOR": 890.50,
        "DATA_PAGAMENTO": "",
        "IDENTIFICADOR_PAGTO": "DOC-772",
        "MENSAGEM_PIX": "PAGAMENTO PIX DADOS BANCARIOS"
    }
]

def gerar_planilha_modelo(caminho_arquivo, incluir_exemplos=True):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "PAGAMENTOS_PIX"

    # Estilos
    cor_cabecalho = "1E3A8A" # Azul escuro
    fonte_cabecalho = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
    preenchimento_cabecalho = PatternFill(start_color=cor_cabecalho, end_color=cor_cabecalho, fill_type="solid")
    alinhamento_cabecalho = Alignment(horizontal="center", vertical="center", wrap_text=True)

    borda_fina = Border(
        left=Side(style='thin', color='D1D5DB'),
        right=Side(style='thin', color='D1D5DB'),
        top=Side(style='thin', color='D1D5DB'),
        bottom=Side(style='thin', color='D1D5DB')
    )

    # Escrever Cabeçalho
    for col_idx, col_nome in enumerate(COLUNAS_EXCEL, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_nome)
        cell.font = fonte_cabecalho
        cell.fill = preenchimento_cabecalho
        cell.alignment = alinhamento_cabecalho
        cell.border = borda_fina

    ws.row_dimensions[1].height = 28

    # Formatar as colunas e células:
    # A coluna VALOR (coluna 10) é numérica (#,##0.00), as demais são formatadas como Texto (@)
    for col_idx, col_nome in enumerate(COLUNAS_EXCEL, start=1):
        col_letter = get_column_letter(col_idx)
        fmt = '#,##0.00' if col_nome == "VALOR" else '@'
        ws.column_dimensions[col_letter].number_format = fmt

    # Pré-configura as linhas da tabela (até a linha 5000)
    for row_idx in range(2, 5001):
        for col_idx, col_nome in enumerate(COLUNAS_EXCEL, start=1):
            cell = ws.cell(row=row_idx, column=col_idx)
            if col_nome == "VALOR":
                cell.number_format = '#,##0.00'
            else:
                cell.number_format = '@'

    # Listas suspensas (Data Validation) do Excel
    from openpyxl.worksheet.datavalidation import DataValidation

    # 1. Validação para TIPO_CHAVE_PIX (Coluna C: Linhas 2 a 5000)
    dv_chave = DataValidation(
        type="list", 
        formula1='"CPF_CNPJ,EMAIL,TELEFONE,CHAVE_ALEATORIA,DADOS_BANCARIOS"', 
        allow_blank=False,
        showDropDown=True
    )
    dv_chave.error ='Selecione um tipo de chave válido da lista: CPF_CNPJ, EMAIL, TELEFONE, CHAVE_ALEATORIA ou DADOS_BANCARIOS.'
    dv_chave.errorTitle = 'Tipo de Chave Inválido'
    dv_chave.prompt = 'Escolha o tipo da Chave PIX ou DADOS_BANCARIOS.'
    dv_chave.promptTitle = 'Tipo de Chave PIX'
    ws.add_data_validation(dv_chave)
    dv_chave.add("C2:C5000")

    # 2. Validação para TIPO_CONTA (Coluna I: Linhas 2 a 5000)
    dv_conta = DataValidation(
        type="list", 
        formula1='"CORRENTE,POUPANCA,PAGAMENTO"', 
        allow_blank=True,
        showDropDown=True
    )
    dv_conta.error ='Selecione o tipo de conta: CORRENTE, POUPANCA ou PAGAMENTO.'
    dv_conta.errorTitle = 'Tipo de Conta Inválido'
    ws.add_data_validation(dv_conta)
    dv_conta.add("I2:I5000")

    # Escrever Linhas de Exemplo se solicitado
    if incluir_exemplos:
        fonte_dados = Font(name="Segoe UI", size=10)
        alinhamento_padrao = Alignment(vertical="center")
        alinhamento_direita = Alignment(horizontal="right", vertical="center")
        alinhamento_centro = Alignment(horizontal="center", vertical="center")

        for row_idx, item in enumerate(EXEMPLOS, start=2):
            for col_idx, col_nome in enumerate(COLUNAS_EXCEL, start=1):
                val = item.get(col_nome, "")
                cell = ws.cell(row=row_idx, column=col_idx, value=val)
                cell.font = fonte_dados
                cell.border = borda_fina
                if col_nome == "VALOR":
                    cell.number_format = '#,##0.00'
                    cell.alignment = alinhamento_direita
                elif col_nome in ["DATA_PAGAMENTO", "TIPO_CHAVE_PIX", "TIPO_CONTA"]:
                    cell.alignment = alinhamento_centro
                elif col_nome in ["DOCUMENTO_FAVORECIDO", "CHAVE_PIX", "BANCO_FAVORECIDO", "AGENCIA_FAVORECIDO", "CONTA_FAVORECIDO", "DAC_FAVORECIDO"]:
                    cell.number_format = '@'  # Forçar formato Texto para não perder zeros à esquerda
                    cell.alignment = alinhamento_padrao
                else:
                    cell.alignment = alinhamento_padrao
            ws.row_dimensions[row_idx].height = 20

    # Adicionar aba de Instruções
    ws_instrucoes = wb.create_sheet(title="INSTRUCOES_PREENCHIMENTO")
    ws_instrucoes.views.sheetView[0].showGridLines = True
    
    instrucoes = [
        ("CAMPO", "OBRIGATÓRIO?", "OPÇÕES / FORMATO", "DESCRIÇÃO"),
        ("NOME_FAVORECIDO", "SIM", "Texto (até 30 caracteres)", "Nome completo ou Razão Social de quem vai receber."),
        ("DOCUMENTO_FAVORECIDO", "SIM", "CPF (11 dígitos) ou CNPJ (14 dígitos)", "CPF ou CNPJ do recebedor (com ou sem pontuação)."),
        ("TIPO_CHAVE_PIX", "SIM", "CPF_CNPJ, EMAIL, TELEFONE, CHAVE_ALEATORIA ou DADOS_BANCARIOS", "Tipo de chave ou se o envio é por agência e conta."),
        ("CHAVE_PIX", "SE FOR CHAVE", "Texto da chave", "Chave Pix. Para celular use com DDD ex: +5511999998888. Para aleatória use formato UUID."),
        ("BANCO_FAVORECIDO", "SE DADOS_BANCARIOS", "Ex: 341, 001, 260...", "Código de compensação do banco recebedor."),
        ("AGENCIA_FAVORECIDO", "SE DADOS_BANCARIOS", "Ex: 0057 (até 5 dígitos)", "Agência sem dígito."),
        ("CONTA_FAVORECIDO", "SE DADOS_BANCARIOS", "Ex: 12345 (até 12 dígitos)", "Número da conta bancária."),
        ("DAC_FAVORECIDO", "SE DADOS_BANCARIOS", "Ex: 6", "Dígito verificador da conta corrente ou agência."),
        ("TIPO_CONTA", "SE DADOS_BANCARIOS", "CORRENTE, POUPANCA ou PAGAMENTO", "Tipo da conta recebedora."),
        ("VALOR", "SIM", "Ex: 150.50 ou 150,50", "Valor do pagamento a ser transferido."),
        ("DATA_PAGAMENTO", "NÃO", "DD/MM/AAAA", "Data prevista do pagamento. Deixe vazio para pagar na data atual."),
        ("IDENTIFICADOR_PAGTO", "NÃO", "Texto (até 20 caracteres)", "Número do documento ou nota para controle próprio da empresa."),
        ("MENSAGEM_PIX", "NÃO", "Texto (até 65 caracteres)", "Mensagem enviada junto ao PIX que aparece no extrato do recebedor.")
    ]

    fonte_tit_inst = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
    fill_tit_inst = PatternFill(start_color="374151", end_color="374151", fill_type="solid")

    for r_idx, row_data in enumerate(instrucoes, start=1):
        for c_idx, val in enumerate(row_data, start=1):
            cell = ws_instrucoes.cell(row=r_idx, column=c_idx, value=val)
            cell.border = borda_fina
            if r_idx == 1:
                cell.font = fonte_tit_inst
                cell.fill = fill_tit_inst
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.font = Font(name="Segoe UI", size=10)
                cell.alignment = Alignment(vertical="center")
        ws_instrucoes.row_dimensions[r_idx].height = 22

    # Ajustar largura automática de colunas
    for sheet in [ws, ws_instrucoes]:
        for col in sheet.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                val_str = str(cell.value or "")
                if len(val_str) > max_len:
                    max_len = len(val_str)
            sheet.column_dimensions[col_letter].width = max(max_len + 4, 15)

    wb.save(caminho_arquivo)
