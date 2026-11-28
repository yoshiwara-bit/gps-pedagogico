
import time
import re
import requests
import streamlit as st

@st.cache_data(ttl=60, max_entries=1, show_spinner=False)
def consultar_visitas_lab():

    config = st.secrets["gps_lab"]

    url = str(config["url"]).strip()
    chave = str(config["chave"]).strip()

    url_esperada = (
        "https://script.google.com/macros/s/"
        "AKfycbzoxlwv-fLjmIr8b5nT5Kgc24vRwEAiMc_6hBK2vs0sVW34-VnB8sLKGkuHxGnxPVru/exec"
    )

    def falha(mensagem):
        st.error(mensagem)
        raise ValueError("Falha de validacao LAB.")

    if url != url_esperada:
        falha("D11 - Endereco da API diferente do Colab.")

    if not re.fullmatch(r"[0-9a-f]{64}", chave):
        falha("D12 - Formato da chave privada incorreto.")

    inicio = time.perf_counter()

    resposta = requests.post(
        url,
        json={
            "chave": chave,
            "acao": "consultar_visitas"
        },
        timeout=30
    )

    resposta.raise_for_status()
    dados = resposta.json()

    if not isinstance(dados, dict):
        falha("D01 - Formato de resposta invalido.")

    if dados.get("status") == "NEGADO":

        mensagem = dados.get("mensagem", "")

        if mensagem == "Credencial invalida.":
            falha("D13 - Apps Script recusou a chave.")

        if mensagem == "Acao nao permitida.":
            falha("D14 - Acao nao reconhecida pela API.")

        if mensagem == "Utilize uma consulta autenticada.":
            falha("D15 - API recebeu GET em vez de POST.")

        falha("D16 - Acesso negado por outro motivo.")

    if dados.get("status") != "OK":
        falha("D03 - Apps Script retornou erro.")

    if dados.get("ambiente") != "LAB":
        falha("D04 - Ambiente LAB nao identificado.")

    if dados.get("total") != 1:
        falha("D05 - Total de registros inesperado.")

    registros = dados.get("registros", [])

    if not isinstance(registros, list) or len(registros) != 1:
        falha("D06 - Lista de registros invalida.")

    registro = registros[0]

    if not isinstance(registro, dict):
        falha("D07 - Estrutura do registro invalida.")

    if registro.get("ID_REGISTRO") != "LAB-001":
        falha("D08 - Identificador LAB incorreto.")

    if registro.get("ESCOLA") != "Escola Fictícia Alfa":
        falha("D09 - Escola ficticia nao identificada.")

    campos = [
        "ID_REGISTRO",
        "ESCOLA",
        "PEC",
        "DATA_VISITA",
        "ATIVIDADE",
        "OBJETIVO",
        "ENCAMINHAMENTO"
    ]

    if any(campo not in registro for campo in campos):
        falha("D10 - Campos obrigatorios ausentes.")

    return {
        "registros": [
            {campo: registro[campo] for campo in campos}
        ],
        "tempo_externo": time.perf_counter() - inicio
    }

def limpar_cache_lab():
    consultar_visitas_lab.clear()


# V7.3: teste externo sem publicacao de indicadores.
# Nao armazenar respostas institucionais em cache compartilhado.
def testar_conexao_frequencia():
    inicio = time.perf_counter()
    try:
        url = str(st.secrets['gps_lab']['url']).strip()
        chave = str(st.secrets['gps_frequencia']['chave']).strip()
        url_esperada = ('https://script.google.com/macros/s/'
                        'AKfycbzoxlwv-fLjmIr8b5nT5Kgc24vRwEAiMc_6hBK2vs0sVW34-VnB8sLKGkuHxGnxPVru/exec')
        if url != url_esperada or not re.fullmatch(r'[0-9a-f]{64}', chave):
            return {'status': 'VERIFICAR', 'mensagem': 'Configuracao invalida.'}
        if chave == str(st.secrets['gps_lab']['chave']).strip():
            return {'status': 'VERIFICAR', 'mensagem': 'Credenciais devem ser independentes.'}
        testes = [('Sem chave', None, 'Credencial invalida.'),
                  ('Chave incorreta', 'invalida', 'Credencial invalida.'),
                  ('Chave correta', chave, 'Publicacao bloqueada.')]
        resultados = []
        for nome, credencial, esperado in testes:
            pedido = {'acao': 'consultar_frequencia_v73',
                      'filtro': {'ano': 2026, 'semana': 43, 'escopo': 'URE'}}
            if credencial is not None:
                pedido['chave'] = credencial
            resposta = requests.post(url, json=pedido, timeout=30)
            resposta.raise_for_status()
            dados = resposta.json()
            ok = (isinstance(dados, dict) and dados.get('status') == 'NEGADO'
                  and dados.get('mensagem') == esperado and 'registros' not in dados)
            resultados.append({'teste': nome, 'aprovado': ok})
            if not ok:
                break
        return {'status': 'OK' if len(resultados) == 3 and all(r['aprovado'] for r in resultados) else 'VERIFICAR',
                'testes': resultados, 'tempo_segundos': round(time.perf_counter()-inicio, 3)}
    except Exception:
        return {'status': 'VERIFICAR', 'mensagem': 'Falha de configuracao ou comunicacao externa.'}
