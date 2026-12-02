import os
import sys
import json

def get_base_dir():
    # Se compilado em executável (.exe), usa o diretório onde o .exe está rodando
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    # Se rodando como script Python (.py), usa o diretório do arquivo atual
    return os.path.dirname(os.path.abspath(__file__))

def get_config_file():
    return os.path.join(get_base_dir(), "empresas.json")

def carregar_empresas():
    config_file = get_config_file()
    if not os.path.exists(config_file):
        return {}
    try:
        with open(config_file, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}

def salvar_empresas(empresas):
    config_file = get_config_file()
    with open(config_file, "w", encoding="utf-8") as f:
        json.dump(empresas, f, indent=4, ensure_ascii=False)

def salvar_empresa(id_empresa, dados):
    empresas = carregar_empresas()
    empresas[id_empresa] = dados
    salvar_empresas(empresas)

def excluir_empresa(id_empresa):
    empresas = carregar_empresas()
    if id_empresa in empresas:
        del empresas[id_empresa]
        salvar_empresas(empresas)
