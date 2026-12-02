import re
import unicodedata
from datetime import datetime

def is_vazio(valor):
    if valor is None:
        return True
    # Trata nan do float ou string 'nan' gerado pelo pandas ao ler células vazias
    val_str = str(valor).strip().lower()
    return val_str in ["", "nan", "none", "null"]

def remover_acentos(texto):
    if is_vazio(texto):
        return ""
    texto = str(texto)
    nfkd = unicodedata.normalize('NFKD', texto)
    return u"".join([c for c in nfkd if not unicodedata.combining(c)])

def formatar_alfa(texto, tamanho):
    """
    Formata campo alfanumérico (Picture X):
    Alinhado à esquerda com brancos à direita, em maiúsculas, sem acentos.
    Se for vazio ou NaN do pandas, preenche com espaços em branco.
    """
    if is_vazio(texto):
        return " " * tamanho
    txt = remover_acentos(texto).upper()
    txt = txt[:tamanho]
    return txt.ljust(tamanho, ' ')

def formatar_num(numero, tamanho):
    """
    Formata campo numérico (Picture 9):
    Alinhado à direita com zeros à esquerda.
    Se for vazio ou NaN do pandas, preenche com zeros.
    Trata floats vindos do Excel (ex: 9104.0 -> '9104') para não concatenar zeros indevidos.
    """
    if is_vazio(numero):
        return '0' * tamanho
    # Se for float (ex: 9104.0), converte para inteiro primeiro
    if isinstance(numero, float):
        if numero.is_integer():
            numero = int(numero)
        else:
            numero = int(round(numero))
    num_str = str(numero).strip()
    # Se for string terminada com .0 (ex: '9104.0')
    if num_str.endswith('.0'):
        num_str = num_str[:-2]
    # Extrai apenas dígitos
    num_str = re.sub(r'\D', '', num_str)
    num_str = num_str[:tamanho]
    return num_str.zfill(tamanho)

def formatar_valor(valor, tamanho_total=15, decimais=2):
    """
    Formata valor monetário com vírgula assumida (Picture 9(13)V9(2)):
    Alinhado à direita com zeros à esquerda.
    """
    if is_vazio(valor):
        return '0' * tamanho_total
    
    if isinstance(valor, (int, float)):
        val_float = float(valor)
    else:
        # Trata strings como "R$ 1.500,50" ou "1500.50"
        val_str = str(valor).replace("R$", "").replace(" ", "").strip()
        if "," in val_str and "." in val_str:
            val_str = val_str.replace(".", "").replace(",", ".")
        elif "," in val_str:
            val_str = val_str.replace(",", ".")
        try:
            val_float = float(val_str)
        except ValueError:
            val_float = 0.0
            
    val_int = int(round(val_float * (10 ** decimais)))
    return str(val_int).zfill(tamanho_total)

def formatar_data(data_val):
    """
    Retorna data em DDMMAAAA (8 dígitos).
    Se vazio ou inválido, retorna a data de hoje.
    """
    if is_vazio(data_val):
        return datetime.now().strftime("%d%m%Y")
    
    if isinstance(data_val, datetime):
        return data_val.strftime("%d%m%Y")
    
    data_str = str(data_val).strip()
    # Tenta vários formatos
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d%m%Y", "%Y%m%d"):
        try:
            dt = datetime.strptime(data_str[:10], fmt)
            return dt.strftime("%d%m%Y")
        except ValueError:
            pass
            
    return datetime.now().strftime("%d%m%Y")

def pd_is_null(val):
    return is_vazio(val)

def montar_header_arquivo(empresa, data_geracao=None, hora_geracao=None):
    """
    Registro Header de Arquivo (Registro = 0) - Tamanho 240 bytes
    """
    if data_geracao is None:
        data_geracao = datetime.now().strftime("%d%m%Y")
    if hora_geracao is None:
        hora_geracao = datetime.now().strftime("%H%M%S")

    tipo_inscricao = "2" if str(empresa.get("tipo_inscricao", "2")) in ["2", "CNPJ"] else "1"
    cnpj_cpf = formatar_num(empresa.get("documento", ""), 14)
    agencia = formatar_num(empresa.get("agencia", ""), 5)
    conta = formatar_num(empresa.get("conta", ""), 12)
    dac = formatar_alfa(str(empresa.get("dac", "0")), 1)
    nome_empresa = formatar_alfa(empresa.get("razao_social", ""), 30)

    linha = (
        "341"                        # 001 a 003: Código do Banco (341)
        "0000"                       # 004 a 007: Código do Lote (0000)
        "0"                          # 008 a 008: Tipo de Registro (0)
        + (" " * 6)                  # 009 a 014: Brancos Complemento de Registro
        + "080"                      # 015 a 017: Layout de Arquivo (080)
        + tipo_inscricao             # 018 a 018: Empresa - Inscrição (1=CPF, 2=CNPJ)
        + cnpj_cpf                   # 019 a 032: Inscrição Número
        + (" " * 20)                 # 033 a 052: Brancos Complemento de Registro
        + agencia                    # 053 a 057: Agência Debitada
        + " "                        # 058 a 058: Branco
        + conta                      # 059 a 070: Conta Corrente Debitada
        + " "                        # 071 a 071: Branco
        + dac                        # 072 a 072: DAC da Agência/Conta Debitada
        + nome_empresa               # 073 a 102: Nome da Empresa
        + formatar_alfa("BANCO ITAU", 30) # 103 a 132: Nome do Banco
        + (" " * 10)                 # 133 a 142: Brancos
        + "1"                        # 143 a 143: Código Remessa (1)
        + data_geracao               # 144 a 151: Data de Geração (DDMMAAAA)
        + hora_geracao               # 152 a 157: Hora da Geração (HHMMSS)
        + ("0" * 9)                  # 158 a 166: Zeros Complemento de Registro
        + ("0" * 5)                  # 167 a 171: Unidade de Densidade (zeros)
        + (" " * 69)                 # 172 a 240: Brancos Complemento de Registro
    )
    assert len(linha) == 240, f"Header de Arquivo tem tamanho {len(linha)}, esperado 240"
    return linha

def montar_header_lote(empresa, lote_num=1, tipo_pagamento="20"):
    """
    Registro Header de Lote (Registro = 1) - Tamanho 240 bytes
    Forma de Pagamento = 45 (PIX Transferência)
    Layout do Lote = 040
    """
    tipo_inscricao = "2" if str(empresa.get("tipo_inscricao", "2")) in ["2", "CNPJ"] else "1"
    cnpj_cpf = formatar_num(empresa.get("documento", ""), 14)
    agencia = formatar_num(empresa.get("agencia", ""), 5)
    conta = formatar_num(empresa.get("conta", ""), 12)
    dac = formatar_alfa(str(empresa.get("dac", "0")), 1)
    nome_empresa = formatar_alfa(empresa.get("razao_social", ""), 30)

    logradouro = formatar_alfa(empresa.get("endereco", ""), 30)
    numero_loc = formatar_num(empresa.get("numero", "0"), 5)
    compl = formatar_alfa(empresa.get("complemento", ""), 15)
    cidade = formatar_alfa(empresa.get("cidade", ""), 20)
    cep = formatar_num(empresa.get("cep", "0"), 8)
    estado = formatar_alfa(empresa.get("estado", "SP"), 2)

    linha = (
        "341"                        # 001 a 003: Banco 341
        + formatar_num(lote_num, 4)  # 004 a 007: Código do Lote (0001)
        + "1"                        # 008 a 008: Tipo de Registro (1)
        + "C"                        # 009 a 009: Tipo de Operação (C=Crédito)
        + formatar_num(tipo_pagamento, 2) # 010 a 011: Tipo de Pagto (20=Fornecedores)
        + "45"                       # 012 a 013: Forma de Pagamento (45=PIX Transferência)
        + "040"                      # 014 a 016: Versão Layout do Lote (040)
        + " "                        # 017 a 017: Branco
        + tipo_inscricao             # 018 a 018: Inscrição tipo (1/2)
        + cnpj_cpf                   # 019 a 032: CNPJ/CPF Empresa
        + (" " * 4)                  # 033 a 036: Identificação Lançamento Extrato
        + (" " * 16)                 # 037 a 052: Brancos
        + agencia                    # 053 a 057: Agência Debitada
        + " "                        # 058 a 058: Branco
        + conta                      # 059 a 070: Conta Corrente Debitada
        + " "                        # 071 a 071: Branco
        + dac                        # 072 a 072: DAC Agência/Conta Debitada
        + nome_empresa               # 073 a 102: Nome da Empresa
        + (" " * 30)                 # 103 a 132: Finalidade do Lote (brancos se padrão)
        + (" " * 10)                 # 133 a 142: Histórico C/C
        + logradouro                 # 143 a 172: Endereço
        + numero_loc                 # 173 a 177: Número
        + compl                      # 178 a 192: Complemento
        + cidade                     # 193 a 212: Cidade
        + cep                        # 213 a 220: CEP
        + estado                     # 221 a 222: Estado UF
        + (" " * 8)                  # 223 a 230: Brancos
        + (" " * 10)                 # 231 a 240: Ocorrências (retorno)
    )
    assert len(linha) == 240, f"Header de Lote tem tamanho {len(linha)}, esperado 240"
    return linha

def identificar_tipo_chave(tipo_chave):
    """
    Identifica de forma flexível o tipo de chave Pix:
    Retorna: 'TELEFONE', 'EMAIL', 'CPF_CNPJ', 'CHAVE_ALEATORIA' ou 'DADOS_BANCARIOS'
    Aceita variações como:
    - 'e-mail', 'email', 'e_mail', 'e mail' -> 'EMAIL'
    - 'celular', 'fone', 'tel', 'telefone' -> 'TELEFONE'
    - 'cpf', 'cnpj', 'cpf/cnpj', 'cpf_cnpj' -> 'CPF_CNPJ'
    - 'aleatoria', 'chave_aleatoria', 'evp', 'chave aleatoria' -> 'CHAVE_ALEATORIA'
    - 'dados bancarios', 'conta', 'agencia', 'ted', 'bancarios' -> 'DADOS_BANCARIOS'
    """
    t = remover_acentos(str(tipo_chave)).upper().strip()
    t_clean = re.sub(r'[^A-Z0-9]', '', t)

    if any(k in t_clean for k in ["MAIL"]):
        return "EMAIL"
    elif any(k in t_clean for k in ["FONE", "TEL", "CEL", "CELULAR"]):
        return "TELEFONE"
    elif any(k in t_clean for k in ["CPF", "CNPJ"]):
        return "CPF_CNPJ"
    elif any(k in t_clean for k in ["ALEATORIA", "EVP"]):
        return "CHAVE_ALEATORIA"
    elif any(k in t_clean for k in ["BANCO", "CONTA", "AGENCIA", "DADOS"]):
        return "DADOS_BANCARIOS"
    
    # Se já for o código numérico do manual Itaú (01, 02, 03, 04)
    if t_clean == "01":
        return "TELEFONE"
    elif t_clean == "02":
        return "EMAIL"
    elif t_clean == "03":
        return "CPF_CNPJ"
    elif t_clean == "04":
        return "CHAVE_ALEATORIA"

    return t

def normalizar_chave_pix(tipo_chave, chave_pix):
    """
    Normaliza a chave PIX conforme Nota 40 do Itaú:
    - Telefone: +55...
    - Email: string original em minúsculas
    - CPF/CNPJ: apenas números (11 ou 14 dígitos)
    - Aleatória: UUID formatado com hífens
    """
    tipo_norm = identificar_tipo_chave(tipo_chave)
    chave_str = str(chave_pix).strip() if chave_pix is not None else ""

    if tipo_norm == "TELEFONE":
        nums = re.sub(r'\D', '', chave_str)
        if not nums.startswith("55"):
            nums = "55" + nums
        return "+" + nums
    elif tipo_norm == "CPF_CNPJ":
        return re.sub(r'\D', '', chave_str)
    elif tipo_norm == "EMAIL":
        return chave_str.lower()
    elif tipo_norm == "CHAVE_ALEATORIA":
        return chave_str
    return chave_str

def montar_segmento_a(pagto, lote_num=1, seq_lote=1):
    """
    Registro Detalhe - Segmento A (Registro = 3) - Tamanho 240 bytes
    Câmara Centralizadora = 009 (PIX)
    """
    tipo_chave_norm = identificar_tipo_chave(pagto.get("TIPO_CHAVE_PIX", ""))
    is_dados_bancarios = (tipo_chave_norm == "DADOS_BANCARIOS")

    # Se for Chave PIX, posições 113-114 = "04". Se dados bancários: 01 (Corrente), 03 (Poupança), PG (Pagamento)
    if is_dados_bancarios:
        tipo_conta = str(pagto.get("TIPO_CONTA", "")).upper().strip()
        if "POUP" in tipo_conta:
            tipo_transf = "03"
        elif "PAG" in tipo_conta:
            tipo_transf = "PG"
        else:
            tipo_transf = "01"
            
        banco_fav = formatar_num(pagto.get("BANCO_FAVORECIDO", "341"), 3)
        dac_fav = formatar_num(pagto.get("DAC_FAVORECIDO", "0"), 1)

        # Regra do Manual Itaú SISPAG (Nota 11):
        # a) Banco Itaú (341) ou Unibanco (409):
        #    024: 0 (zero fixo)
        #    025-028: Agência (4 dígitos)
        #    029: Branco
        #    030-035: Zeros (6 zeros)
        #    036-041: Conta corrente (6 dígitos)
        #    042: Branco
        #    043: DAC (1 dígito)
        # b) Outros Bancos:
        #    024-028: Agência (5 dígitos)
        #    029: Branco
        #    030-041: Conta (12 dígitos)
        #    042: Branco
        #    043: DAC (1 dígito)
        if banco_fav in ["341", "409"]:
            agencia_fav = formatar_num(pagto.get("AGENCIA_FAVORECIDO", "0"), 4)
            conta_fav = formatar_num(pagto.get("CONTA_FAVORECIDO", "0"), 6)
            agencia_conta_fav = f"0{agencia_fav} 000000{conta_fav} {dac_fav}"
        else:
            agencia_fav = formatar_num(pagto.get("AGENCIA_FAVORECIDO", "0"), 5)
            conta_fav = formatar_num(pagto.get("CONTA_FAVORECIDO", "0"), 12)
            agencia_conta_fav = f"{agencia_fav} {conta_fav} {dac_fav}"
    else:
        tipo_transf = "04"  # Chave Pix
        banco_fav = "000"
        agencia_conta_fav = " " * 20

    nome_fav = formatar_alfa(pagto.get("NOME_FAVORECIDO", ""), 30)
    seu_numero = formatar_alfa(pagto.get("IDENTIFICADOR_PAGTO", ""), 20)
    data_pgto = formatar_data(pagto.get("DATA_PAGAMENTO", ""))
    valor_pgto = formatar_valor(pagto.get("VALOR", 0), 15)

    doc_fav = formatar_num(pagto.get("DOCUMENTO_FAVORECIDO", ""), 14)

    linha = (
        "341"                        # 001 a 003: Banco 341
        + formatar_num(lote_num, 4)  # 004 a 007: Lote de serviço
        + "3"                        # 008 a 008: Tipo de registro (3)
        + formatar_num(seq_lote, 5)  # 009 a 013: Nº sequencial do registro no lote
        + "A"                        # 014 a 014: Código do segmento (A)
        + "000"                      # 015 a 017: Tipo de movimento (000=Inclusão)
        + "009"                      # 018 a 020: Código da Câmara (009 = PIX/SPI)
        + banco_fav                  # 021 a 023: Banco Favorecido
        + agencia_conta_fav          # 024 a 043: Agência/Conta Favorecido
        + nome_fav                   # 044 a 073: Nome do Favorecido
        + seu_numero                 # 074 a 093: Seu Número
        + data_pgto                  # 094 a 101: Data Prevista para Pagamento
        + "REA"                      # 102 a 104: Tipo da Moeda
        + (" " * 8)                  # 105 a 112: Código ISPB (brancos para Pix normal)
        + tipo_transf                # 113 a 114: Identificação Transferência (04=Chave, 01=CC, 03=CP, PG=Conta Pagamento)
        + ("0" * 5)                  # 115 a 119: Zeros complemento
        + valor_pgto                 # 120 a 134: Valor Previsto do Pagamento
        + (" " * 15)                 # 135 a 149: Nosso Número (brancos na remessa)
        + (" " * 5)                  # 150 a 154: Brancos Complemento
        + ("0" * 8)                  # 155 a 162: Data Efetiva (zeros na remessa)
        + ("0" * 15)                 # 163 a 177: Valor Efetivo (zeros na remessa)
        + (" " * 20)                 # 178 a 197: Finalidade Detalhe
        + ("0" * 6)                  # 198 a 203: Nº Documento retorno (zeros na remessa)
        + doc_fav                    # 204 a 217: CPF/CNPJ Favorecido
        + (" " * 2)                  # 218 a 219: Finalidade DOC (brancos)
        + (" " * 5)                  # 220 a 224: Finalidade TED (brancos)
        + (" " * 5)                  # 225 a 229: Brancos
        + "0"                        # 230 a 230: Aviso ao Favorecido (0=Não envia)
        + (" " * 10)                 # 231 a 240: Ocorrências no Retorno (brancos na remessa)
    )
    assert len(linha) == 240, f"Segmento A tem tamanho {len(linha)}, esperado 240"
    return linha

def montar_segmento_b(pagto, lote_num=1, seq_lote=2):
    """
    Registro Detalhe - Segmento B (Registro = 3) - Obrigatório para PIX - Tamanho 240 bytes
    """
    tipo_chave_norm = identificar_tipo_chave(pagto.get("TIPO_CHAVE_PIX", ""))
    doc_fav_limpo = re.sub(r'\D', '', str(pagto.get("DOCUMENTO_FAVORECIDO", "")))

    tipo_inscricao = "2" if len(doc_fav_limpo) > 11 else "1"
    doc_fav = formatar_num(doc_fav_limpo, 14)

    # Identificação do Tipo de Chave PIX (Nota 37 do Itaú SISPAG):
    # 01 - Telefone
    # 02 - E-mail
    # 03 - CPF/CNPJ
    # 04 - Chave Aleatória
    if tipo_chave_norm == "TELEFONE":
        cod_tipo_chave = "01"
    elif tipo_chave_norm == "EMAIL":
        cod_tipo_chave = "02"
    elif tipo_chave_norm == "CPF_CNPJ":
        cod_tipo_chave = "03"
    elif tipo_chave_norm == "CHAVE_ALEATORIA":
        cod_tipo_chave = "04"
    else:
        # Se for transferência por agência/conta bancária
        cod_tipo_chave = "  "

    chave_normalizada = normalizar_chave_pix(tipo_chave_norm, pagto.get("CHAVE_PIX", ""))
    chave_pix_fmt = formatar_alfa(chave_normalizada if cod_tipo_chave != "  " else "", 100)

    mensagem_pix = formatar_alfa(pagto.get("MENSAGEM_PIX", ""), 65)

    linha = (
        "341"                        # 001 a 003: Banco 341
        + formatar_num(lote_num, 4)  # 004 a 007: Lote de serviço
        + "3"                        # 008 a 008: Tipo de registro (3)
        + formatar_num(seq_lote, 5)  # 009 a 013: Nº sequencial do registro no lote
        + "B"                        # 014 a 014: Código do segmento (B)
        + cod_tipo_chave             # 015 a 016: Tipo de Chave PIX (Nota 37)
        + " "                        # 017 a 017: Branco
        + tipo_inscricao             # 018 a 018: Tipo Inscrição Favorecido (1=CPF, 2=CNPJ)
        + doc_fav                    # 019 a 032: Nº Inscrição Favorecido
        + (" " * 30)                 # 033 a 062: Brancos Complemento
        + mensagem_pix               # 063 a 127: Informação Entre Usuários (Mensagem PIX)
        + chave_pix_fmt              # 128 a 227: Chave de Endereçamento PIX (100 posições)
        + (" " * 3)                  # 228 a 230: Brancos Complemento
        + (" " * 10)                 # 231 a 240: Ocorrências no Retorno
    )
    assert len(linha) == 240, f"Segmento B tem tamanho {len(linha)}, esperado 240"
    return linha

def montar_trailer_lote(lote_num, total_registros_lote, soma_valores):
    """
    Registro Trailer de Lote (Registro = 5) - Tamanho 240 bytes
    """
    linha = (
        "341"                                  # 001 a 003: Banco 341
        + formatar_num(lote_num, 4)            # 004 a 007: Código do Lote
        + "5"                                  # 008 a 008: Tipo de Registro (5)
        + (" " * 9)                            # 009 a 017: Brancos Complemento
        + formatar_num(total_registros_lote, 6)# 018 a 023: Quantidade de Registros do Lote
        + formatar_valor(soma_valores, 18)     # 024 a 041: Soma dos Valores dos Pagamentos do Lote
        + ("0" * 18)                           # 042 a 059: Zeros Complemento
        + (" " * 171)                          # 060 a 230: Brancos Complemento
        + (" " * 10)                           # 231 a 240: Ocorrências Retorno
    )
    assert len(linha) == 240, f"Trailer de Lote tem tamanho {len(linha)}, esperado 240"
    return linha

def montar_trailer_arquivo(total_lotes, total_registros_arquivo):
    """
    Registro Trailer de Arquivo (Registro = 9) - Tamanho 240 bytes
    """
    linha = (
        "341"                                    # 001 a 003: Banco 341
        + "9999"                                 # 004 a 007: Lote de serviço (9999)
        + "9"                                    # 008 a 008: Tipo de Registro (9)
        + (" " * 9)                              # 009 a 017: Brancos Complemento
        + formatar_num(total_lotes, 6)           # 018 a 023: Total Qtde de Lotes do Arquivo
        + formatar_num(total_registros_arquivo, 6)# 024 a 029: Total Qtde de Registros do Arquivo
        + (" " * 211)                            # 030 a 240: Brancos Complemento
    )
    assert len(linha) == 240, f"Trailer de Arquivo tem tamanho {len(linha)}, esperado 240"
    return linha

def gerar_cnab240_pix(empresa, lista_pagamentos, caminho_saida):
    """
    Gera o arquivo TXT CNAB 240 completo e salva no caminho_saida.
    Retorna (sucesso: bool, mensagem_ou_info: dict)
    """
    linhas = []

    # 1. Header do Arquivo
    header_arq = montar_header_arquivo(empresa)
    linhas.append(header_arq)

    # 2. Header do Lote
    lote_num = 1
    header_lote = montar_header_lote(empresa, lote_num=lote_num)
    linhas.append(header_lote)

    seq_registro_lote = 1
    soma_valores = 0.0

    for pagto in lista_pagamentos:
        # Segmento A
        seg_a = montar_segmento_a(pagto, lote_num=lote_num, seq_lote=seq_registro_lote)
        linhas.append(seg_a)
        seq_registro_lote += 1

        # Segmento B
        seg_b = montar_segmento_b(pagto, lote_num=lote_num, seq_lote=seq_registro_lote)
        linhas.append(seg_b)
        seq_registro_lote += 1

        # Somar valor
        val = pagto.get("VALOR", 0)
        try:
            val_clean = str(val).replace("R$", "").replace(" ", "").strip()
            if "," in val_clean and "." in val_clean:
                val_clean = val_clean.replace(".", "").replace(",", ".")
            elif "," in val_clean:
                val_clean = val_clean.replace(",", ".")
            soma_valores += float(val_clean)
        except Exception:
            pass

    # 3. Trailer do Lote
    # Quantidade de registros do lote = Header do Lote (1) + Detalhes (seq_registro_lote - 1) + Trailer do Lote (1)
    total_regs_lote = seq_registro_lote + 1
    trailer_lote = montar_trailer_lote(lote_num, total_regs_lote, soma_valores)
    linhas.append(trailer_lote)

    # 4. Trailer do Arquivo
    # Total de registros = Header Arquivo + Linhas do Lote + Trailer Arquivo
    total_linhas_arquivo = len(linhas) + 1
    trailer_arq = montar_trailer_arquivo(total_lotes=1, total_registros_arquivo=total_linhas_arquivo)
    linhas.append(trailer_arq)

    # Salvar arquivo com quebra de linha CRLF padrão FEBRABAN/Windows
    with open(caminho_saida, "w", encoding="ascii", newline="") as f:
        for l in linhas:
            f.write(l + "\r\n")

    return True, {
        "total_pagamentos": len(lista_pagamentos),
        "total_linhas": len(linhas),
        "valor_total": soma_valores,
        "arquivo": caminho_saida
    }
