import re

def limpar_digitos(valor):
    if valor is None:
        return ""
    return re.sub(r'\D', '', str(valor))

def validar_cpf(cpf):
    """
    Valida CPF pelo algoritmo do Módulo 11 oficial da Receita Federal.
    """
    numeros = limpar_digitos(cpf)
    if len(numeros) != 11:
        return False, "CPF deve conter exatamente 11 dígitos."
    
    # Bloqueia sequências repetidas como 111.111.111-11
    if numeros == numeros[0] * 11:
        return False, "CPF não pode ter todos os dígitos iguais."

    # 1º Dígito Verificador
    soma = sum(int(numeros[i]) * (10 - i) for i in range(9))
    resto = soma % 11
    digito1 = 0 if resto < 2 else 11 - resto
    if int(numeros[9]) != digito1:
        return False, f"Primeiro dígito verificador inválido (esperado {digito1})."

    # 2º Dígito Verificador
    soma = sum(int(numeros[i]) * (11 - i) for i in range(10))
    resto = soma % 11
    digito2 = 0 if resto < 2 else 11 - resto
    if int(numeros[10]) != digito2:
        return False, f"Segundo dígito verificador inválido (esperado {digito2})."

    return True, "CPF válido."

def validar_cnpj(cnpj):
    """
    Valida CNPJ pelo algoritmo do Módulo 11 oficial da Receita Federal.
    """
    numeros = limpar_digitos(cnpj)
    if len(numeros) != 14:
        return False, "CNPJ deve conter exatamente 14 dígitos."

    if numeros == numeros[0] * 14:
        return False, "CNPJ não pode ter todos os dígitos iguais."

    # Pesos oficiais para CNPJ
    pesos1 = [5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2]
    pesos2 = [6, 5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2]

    # 1º Dígito Verificador
    soma = sum(int(numeros[i]) * pesos1[i] for i in range(12))
    resto = soma % 11
    digito1 = 0 if resto < 2 else 11 - resto
    if int(numeros[12]) != digito1:
        return False, f"Primeiro dígito verificador inválido (esperado {digito1})."

    # 2º Dígito Verificador
    soma = sum(int(numeros[i]) * pesos2[i] for i in range(13))
    resto = soma % 11
    digito2 = 0 if resto < 2 else 11 - resto
    if int(numeros[13]) != digito2:
        return False, f"Segundo dígito verificador inválido (esperado {digito2})."

    return True, "CNPJ válido."

def validar_documento(doc):
    """
    Identifica se é CPF ou CNPJ pelo tamanho e valida.
    """
    nums = limpar_digitos(doc)
    if len(nums) == 11:
        return validar_cpf(nums)
    elif len(nums) == 14:
        return validar_cnpj(nums)
    elif len(nums) == 0:
        return False, "Documento em branco."
    else:
        return False, f"Quantidade de dígitos inválida ({len(nums)} dígitos). Esperado 11 (CPF) ou 14 (CNPJ)."
