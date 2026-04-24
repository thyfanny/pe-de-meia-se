import pandas as pd

def regionais_co_entidade(planilha):
    df_escolas = pd.read_excel('Escolas/Escolas 2026.xlsx', dtype={'CO_ENTIDADE':str})

    escolas = df_escolas[['DRE', 'CO_ENTIDADE']]

    merge = escolas.merge(planilha, on='CO_ENTIDADE', how='inner')

    return merge

def regionais_cod_inep(planilha):
    df_escolas = pd.read_excel('Escolas/Escolas 2026.xlsx', dtype={'CO_ENTIDADE':str})

    escolas = df_escolas[['DRE', 'CO_ENTIDADE']]

    merge = escolas.merge(
        planilha,
        left_on='CO_ENTIDADE',
        right_on='Código Inep',
        how='left'
    )

    return merge

#função para gerar uma planilha de movimentação
def movimentacao (planilha, codigo, data_fim, destino, titulo):
    df = pd.read_excel(planilha)
    dados_movimentacao = ['ID_SGP_MATRICULA', 'CO_MATRICULA_REDE', 'ESTUDANTE_CPF', 'ESTUDANTE_NU_NIS', 'ESTUDANTE_NOME', 'ESTUDANTE_NOME_SOCIAL', 'CO_ENTIDADE', 'NO_ENTIDADE', 
                   'NU_ANO_MATRICULA', 'ESTUDANTE_ETAPA_DE_ENSINO', 'ESTUDANTE_ANO_PERIODO'
                    ]
    df_movimentacao = df[dados_movimentacao].copy()
    df_movimentacao['MATRICULA_SITUACAO_FINAL'] = codigo
    df_movimentacao['DATA_FIM_OU_APROVACAO'] = data_fim
    df_movimentacao['DATA_CONCLUSAO_ENSINO_MEDIO'] = ''
    
    df_movimentacao.to_excel(f'{destino}/{titulo}.xlsx', index=False)
    print('Planilha de movimentação gerada com sucesso')

#alunos elegíveis com pagamento bloqueado
def bloqueados(pagamentos, status, modalidade, destino):
    df_pagamentos = pd.read_excel(pagamentos, header=1, dtype={'CPF':str, 'Código Inep': str})
    df_status = pd.read_excel(status, header=1, dtype={'CPF':str})
    df_pagamentos = regionais_cod_inep(df_pagamentos)

    df_pagamentos['CPF'] = df_pagamentos['CPF'].astype(str).str.zfill(11)
    df_status['CPF'] = df_status['CPF'].astype(str).str.zfill(11)

    elegiveis = df_status[df_status['Situação'] == 'Elegível']

    pagamento_bloqueado = df_pagamentos[df_pagamentos['Status'] == 'Bloqueado']

    elegiveis_bloqueados = pagamento_bloqueado[pagamento_bloqueado['CPF'].isin(elegiveis['CPF'])]
    elegiveis_bloqueados.to_excel(f'{destino}/Estudantes {modalidade} elegíveis com pagamento bloqueado.xlsx', index=False)
    print(f'Planilha dos pagamentos bloqueados {modalidade} gerada com sucesso!')

#gerando uma planilha pra cada elegibilidade
def elegibilidade(planilha, modalidade, destino):
    #transformando a planilhas em dataframe e colocando a primeira linha como nome das colunas
    status = pd.read_excel(planilha, header=1, dtype={'Código Inep':str, 'CPF':str})

    status = regionais_cod_inep(status)

    elegiveis = status[status['Situação'] == 'Elegível']
    nao_elegiveis = status[status['Situação']=='Não elegível']
    indefinidos = status[status['Situação'] == 'Elegibilidade indefinida']

    elegiveis.to_excel(f'{destino}/Estudantes {modalidade} elegíveis.xlsx', index=False)
    print(f'Planilha de estudantes {modalidade} elegíveis gerada com sucesso!')
    nao_elegiveis.to_excel(f'{destino}/Estudantes {modalidade} não elegíveis.xlsx', index=False)
    print(f'Planilha de estudantes {modalidade} NÃO elegíveis gerada com sucesso!')
    indefinidos.to_excel(f'{destino}/Estudantes {modalidade} com elegibilidade indefinida.xlsx', index=False)
    print(f'Planilha de estudantes {modalidade} com elegibilidade indefinida gerada com sucesso!')

#gera planilhas em relação à frequência
def frequencia(df_frequencia, modalidade, destino):
    df_frequencia = regionais_co_entidade(df_frequencia)
    #criando uma coluna para calcular a frequência
    df_frequencia['Frequência'] = (df_frequencia['HL_PRESENTE_PERIODO']/df_frequencia['HL_OFERTADA_PERIODO'])*100

    #criando os filtros das zeradas e das abaixo de 80
    filtro_zerados = df_frequencia['Frequência'] == 0
    filtro_abaixo = df_frequencia['Frequência'] < 80

    #zeradas, abaixo de 0 e acima de 0
    frequencias_zeradas = df_frequencia[filtro_zerados]
    frequencias_abaixo = df_frequencia[~filtro_zerados & filtro_abaixo]
    frequencias_acima = df_frequencia[~filtro_zerados & ~filtro_abaixo]

    frequencias_zeradas.to_excel(f'{destino}/Estudantes {modalidade} com frequência zerada.xlsx', index=False)
    print(f'Planilha das frequências zeradas {modalidade} gerada com sucesso!')
    frequencias_abaixo.to_excel(f'{destino}/Estudantes {modalidade} com frequência baixa.xlsx', index=False)
    print(f'Planilha das frequências baixas {modalidade} gerada com sucesso!')
    frequencias_acima.to_excel(f'{destino}/Estudantes {modalidade} com frequência acima.xlsx', index=False)
    print(f'Planilha das frequências acima {modalidade} gerada com sucesso!')

def corrigir_cpf(df, coluna_cpf):
        df[coluna_cpf] = (
        df[coluna_cpf]
        .astype(str)
        .str.replace(r'\D', '', regex=True)
        .str.strip()
    )

        df.loc[
            df[coluna_cpf].str.len() == 12,
            coluna_cpf
        ] = df[coluna_cpf].str[:-1]

        df[coluna_cpf] = df[coluna_cpf].str.zfill(11)

        return df

def gerar_planilha_por_dr(df, destino, titulo):
    df_escolas = pd.read_excel('Escolas/Escolas 2026.xlsx')

    escolas = df_escolas[['DRE', 'CO_ENTIDADE']]

    merge = escolas.merge(df, on='CO_ENTIDADE', how='inner')

    for dre, regional in merge.groupby("DRE"):
        regional.to_excel(f"{destino}/{dre} {titulo}.xlsx", index=False)

def csv_para_xslx (planilha, separador, nome):
    df = pd.read_csv(planilha,
                        sep = separador,
                        encoding="utf-8",    
                        on_bad_lines="skip")
    df.to_excel(f'{nome}.xlsx', index=False)

def freq_eja (planilha, ano):
    df = pd.read_excel(planilha, dtype={'CO_ENTIDADE':str})
    df_ano = df[(df['ANO_REFERENCIA'] == ano) & (df['ESTUDANTE_MATRICULA_ATIVA']=='ATIVA')]
    return df_ano

def freq_emr(planilha1, planilha2, planilha3, ano):
    df1 = pd.read_excel(planilha1, dtype={'CO_ENTIDADE':str})
    df2 = pd.read_excel(planilha2, dtype={'CO_ENTIDADE':str})
    df3 = pd.read_excel(planilha3, dtype={'CO_ENTIDADE':str})

    df = pd.concat([df1, df2, df3])

    df_ano = df[(df['ANO_REFERENCIA'] == ano) & (df['ESTUDANTE_MATRICULA_ATIVA']=='ATIVA')]

    return df_ano