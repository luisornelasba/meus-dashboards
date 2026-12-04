#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ETL — Vouchers 2027 · Gerência de Mercado (Vacinação 2027 e Ação SIPAT 2027)
============================================================================
Lê a planilha "Base_Vouchers_2027_SESI.xlsx" (pasta entrada/) e grava
vouchers/base.json, consumido por vouchers/index.html.

- Roda isolado do scripts/etl.py: não lê nem altera os outros painéis.
- Identifica a planilha pelo CONTEÚDO (abas "Controle Vacinação" e
  "Controle SIPAT"), não pelo nome do arquivo. Usa a mais recente.
- Lê só os campos preenchidos à mão. Status, alertas e prazos são
  recalculados no dashboard, com as mesmas regras da planilha, para não
  depender das fórmulas do Excel.
- Grava primeiro em arquivo temporário, valida e só então substitui o
  base.json. Se algo falhar, o base.json anterior continua no ar.

Rodar local:   python scripts/etl_vouchers.py
"""

import json
import sys
import unicodedata
from datetime import datetime, date, timedelta, timezone
from pathlib import Path

import pandas as pd

RAIZ = Path(__file__).resolve().parent.parent
ENTRADA = RAIZ / 'entrada'
SAIDA = RAIZ / 'vouchers' / 'base.json'
FUSO_BR = timezone(timedelta(hours=-3))
LIMITE_LINHAS = 500  # capacidade máxima de cada controle na planilha


def log(msg):
    print(f'[vouchers] {msg}', flush=True)


def sem_acento(v):
    if v is None:
        return ''
    txt = unicodedata.normalize('NFD', str(v))
    return ''.join(c for c in txt if unicodedata.category(c) != 'Mn').upper().strip()


def vazio(v):
    return v is None or (isinstance(v, float) and pd.isna(v)) or (isinstance(v, str) and not v.strip()) or v is pd.NaT


def texto(v):
    if vazio(v):
        return ''
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def data_iso(v):
    if vazio(v):
        return None
    if isinstance(v, (datetime, pd.Timestamp)):
        return v.strftime('%Y-%m-%d')
    if isinstance(v, date):
        return v.isoformat()
    if isinstance(v, (int, float)):  # número de série do Excel
        return (datetime(1899, 12, 30) + timedelta(days=float(v))).strftime('%Y-%m-%d')
    s = str(v).strip()
    for fmt in ('%d/%m/%Y', '%Y-%m-%d', '%d/%m/%y', '%Y-%m-%d %H:%M:%S'):
        try:
            return datetime.strptime(s, fmt).strftime('%Y-%m-%d')
        except ValueError:
            pass
    return None


def numero(v):
    if vazio(v):
        return None
    if isinstance(v, (int, float)):
        return round(float(v), 2)
    s = str(v).replace('R$', '').replace(' ', '')
    if ',' in s:
        s = s.replace('.', '').replace(',', '.')
    try:
        return round(float(s), 2)
    except ValueError:
        return None


def sim(v):
    return sem_acento(v) == 'SIM'


# ---------------------------------------------------------------- localizar planilha
def encontrar_planilha():
    if not ENTRADA.exists():
        return None
    arqs = [p for p in ENTRADA.iterdir()
            if p.suffix.lower() in ('.xlsx', '.xlsm') and not p.name.startswith('~$')]
    for p in sorted(arqs, key=lambda p: p.stat().st_mtime, reverse=True):
        try:
            abas = pd.ExcelFile(p).sheet_names
        except Exception:
            continue
        nomes = {sem_acento(a): a for a in abas}
        if 'CONTROLE VACINACAO' in nomes and 'CONTROLE SIPAT' in nomes:
            return p, nomes
    return None


# ---------------------------------------------------------------- parâmetros
PARAMS = {  # rótulo (sem acento, contém) -> chave
    'DESCONTO': 'desconto',
    'VACINACAO – LOTE': 'lote_vacinacao',
    'SIPAT – LOTE': 'lote_sipat',
    'UNIDADE': 'unidade',
    'CAMPANHA': 'campanha',
    'ANTECEDENCIA MINIMA': 'antecedencia',
    'ALERTA DE PRAZO': 'alerta_dias',
    'INICIO DO ACOMPANHAMENTO': 'inicio',
    'VALIDADE': 'validade',
}
PADRAO = {'desconto': 0.2, 'lote_vacinacao': 100, 'lote_sipat': 100, 'unidade': 'SESI SIA',
          'campanha': 'Vacinação 2027', 'antecedencia': 45, 'alerta_dias': 15,
          'inicio': '2026-12-01', 'validade': '2027-12-31'}


def ler_parametros(arq, nomes):
    p = dict(PADRAO)
    aba = nomes.get('CONFIGURACOES')
    if not aba:
        log('AVISO: aba Configurações não encontrada; usando parâmetros padrão.')
        return p
    df = pd.read_excel(arq, sheet_name=aba, header=None, dtype=object)
    for _, linha in df.iterrows():
        rot = sem_acento(linha.iloc[0]).replace('-', '–')
        val = linha.iloc[1] if len(linha) > 1 else None
        if vazio(val):
            continue
        for chave_rot, chave in PARAMS.items():
            if chave_rot in rot:
                if chave in ('inicio', 'validade'):
                    p[chave] = data_iso(val) or p[chave]
                elif chave in ('unidade', 'campanha'):
                    p[chave] = texto(val)
                else:
                    n = numero(val)
                    if n is not None:
                        p[chave] = n
                break
    for k in ('lote_vacinacao', 'lote_sipat', 'antecedencia', 'alerta_dias'):
        p[k] = int(p[k])
    p['lote_vacinacao'] = max(1, min(LIMITE_LINHAS, p['lote_vacinacao']))
    p['lote_sipat'] = max(1, min(LIMITE_LINHAS, p['lote_sipat']))
    return p


# ---------------------------------------------------------------- controles
def ler_controle(arq, aba, colunas):
    """Lê a aba a partir do cabeçalho (linha que começa com 'Voucher') e mapeia colunas pelo nome."""
    bruto = pd.read_excel(arq, sheet_name=aba, header=None, dtype=object)
    cab = None
    for i in range(min(15, len(bruto))):
        if sem_acento(bruto.iloc[i, 0]) == 'VOUCHER':
            cab = i
            break
    if cab is None:
        raise ValueError(f'cabeçalho "Voucher" não encontrado na aba {aba}')
    nomes = [sem_acento(c) for c in bruto.iloc[cab].tolist()]
    mapa = {}
    for chave, procura in colunas.items():
        idx = next((j for j, n in enumerate(nomes) if n.startswith(procura)), None)
        if idx is None:
            raise ValueError(f'coluna "{procura}" não encontrada na aba {aba}')
        mapa[chave] = idx
    linhas = bruto.iloc[cab + 1:].reset_index(drop=True)
    return linhas, mapa


COL_VAC = {'ds': 'DATA DE SAIDA', 'emp': 'EMPRESA', 'cnpj': 'CNPJ', 'cons': 'CONSULTOR',
           'prop': 'PROPOSTA', 'ent': 'ENTREGA', 'env': 'ENVIO SESI SIA', 'du': 'DATA DE UTILIZACAO',
           'serv': 'SERVICO CONTRATADO', 'vb': 'VALOR BRUTO', 'canc': 'CANCELADO'}
COL_SIP = {'ds': 'DATA DE SAIDA', 'emp': 'EMPRESA', 'cnpj': 'CNPJ', 'cnae': 'DIVISAO CNAE',
           'cons': 'CONSULTOR', 'prop': 'Nº PROPOSTA', 'ace': 'ACEITE', 'ent': 'ENTREGA', 'tema': 'TEMA',
           'dsip': 'DATA PREVISTA', 'dsol': 'DATA DA SOLICITACAO', 'env': 'ENVIO AREA EXECUTORA',
           'dr': 'DATA DE REALIZACAO', 'canc': 'CANCELADO'}


def montar(linhas, mapa, lote, sufixo, campos_data, campos_num):
    regs = []
    for i in range(lote):
        r = linhas.iloc[i] if i < len(linhas) else None
        reg = {'v': f'{i + 1:03d}/{sufixo}'}
        for k, j in mapa.items():
            val = None if r is None else r.iloc[j]
            if k in campos_data:
                reg[k] = data_iso(val)
            elif k in campos_num:
                reg[k] = numero(val)
            elif k == 'canc':
                reg[k] = sim(val)
            else:
                reg[k] = texto(val)
        regs.append(reg)
    # linhas preenchidas além do lote: avisar (não entram no painel)
    extras = 0
    for i in range(lote, min(len(linhas), LIMITE_LINHAS)):
        r = linhas.iloc[i]
        if any(not vazio(r.iloc[j]) for k, j in mapa.items() if k not in ('canc',)):
            extras += 1
    return regs, extras


def main():
    achado = encontrar_planilha()
    if not achado:
        log('Nenhuma planilha de Vouchers 2027 na pasta entrada/ (abas "Controle Vacinação" e '
            '"Controle SIPAT"). Nada a fazer; o base.json atual foi mantido.')
        return 0
    arq, nomes = achado
    log(f'Planilha: {arq.name}')
    p = ler_parametros(arq, nomes)

    lv, mv = ler_controle(arq, nomes['CONTROLE VACINACAO'], COL_VAC)
    ls, ms = ler_controle(arq, nomes['CONTROLE SIPAT'], COL_SIP)

    vac, ext_v = montar(lv, mv, p['lote_vacinacao'], f"{p['lote_vacinacao']:03d}",
                        {'ds', 'env', 'du'}, {'vb'})
    sip, ext_s = montar(ls, ms, p['lote_sipat'], '2027',
                        {'ds', 'ace', 'dsip', 'dsol', 'env', 'dr'}, {'cnae'})
    for x in sip:
        if x['cnae'] is not None:
            x['cnae'] = int(x['cnae'])

    saida = {
        'gerado_em': datetime.now(FUSO_BR).strftime('%Y-%m-%dT%H:%M:%S'),
        'origem': arq.name,
        'versao': 1,
        'parametros': p,
        'vacinacao': vac,
        'sipat': sip,
    }

    # validação antes de publicar
    assert len(vac) == p['lote_vacinacao'] and len(sip) == p['lote_sipat']
    assert len({x['v'] for x in vac}) == len(vac) and len({x['v'] for x in sip}) == len(sip)
    conteudo = json.dumps(saida, ensure_ascii=False, separators=(',', ':'))
    json.loads(conteudo)

    SAIDA.parent.mkdir(parents=True, exist_ok=True)
    tmp = SAIDA.with_suffix('.json.tmp')
    tmp.write_text(conteudo, encoding='utf-8')
    tmp.replace(SAIDA)

    ent_v = sum(1 for x in vac if x['ds'])
    uso_v = sum(1 for x in vac if x['du'] and not x['canc'])
    ent_s = sum(1 for x in sip if x['ds'])
    rea_s = sum(1 for x in sip if x['dr'] and not x['canc'])
    log('-' * 62)
    log(f'OK  vouchers/base.json gravado ({SAIDA.stat().st_size / 1024:.0f} KB)')
    log(f'    Vacinação: lote {len(vac)} · entregues {ent_v} · utilizados {uso_v}')
    log(f'    SIPAT:     lote {len(sip)} · entregues {ent_s} · realizadas {rea_s}')
    if ext_v or ext_s:
        log(f'AVISO: há linhas preenchidas além do lote (Vacinação {ext_v}, SIPAT {ext_s}). '
            'Aumente o lote na aba Configurações para que entrem no painel.')
    log('-' * 62)
    return 0


if __name__ == '__main__':
    try:
        sys.exit(main())
    except Exception as e:  # nunca derruba o workflow dos outros painéis
        log(f'AVISO: painel de Vouchers não atualizado ({e.__class__.__name__}: {e}). '
            'O base.json anterior foi mantido.')
        sys.exit(0)
