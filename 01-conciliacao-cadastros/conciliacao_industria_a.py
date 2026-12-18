import pandas as pd
import os
import sys
import glob
from datetime import datetime
import numpy as np
import re
from difflib import SequenceMatcher

# 0. Liberação de Processos do Sistema (Rigor Operacional)
# No Windows, fecha o Excel para liberar os arquivos de entrada e de saída.
if os.name == "nt":
    os.system('taskkill /F /IM EXCEL.EXE >nul 2>&1')

# 1. Definição de Variáveis e Diretórios
meses = {
    1: 'Janeiro', 2: 'Fevereiro', 3: 'Março', 4: 'Abril', 5: 'Maio', 6: 'Junho',
    7: 'Julho', 8: 'Agosto', 9: 'Setembro', 10: 'Outubro', 11: 'Novembro', 12: 'Dezembro'
}
mes_atual = meses[datetime.now().month]

# Pasta base: dados_exemplo/industria_a ao lado deste arquivo, ou outra pasta passada na linha de comando
caminho_base = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(os.path.abspath(__file__)), "dados_exemplo", "industria_a")
caminho_bi = os.path.join(caminho_base, "BI")
caminho_banco = os.path.join(caminho_base, "Banco de Vendedores")
caminho_site = os.path.join(caminho_base, "Site Industria A")
arquivo_saida = os.path.join(caminho_base, f"Att Industria A ({mes_atual}).xlsx")

# Lista de Bloqueio (Blacklist): Códigos que devem ser integralmente ignorados na automação
codigos_ignorados = ['9000', '9001', '9002']

# 2. Funções Estruturais e de Limpeza
def limpar_codigo(coluna):
    col_limpa = coluna.astype(str).str.strip().str.upper().str.replace(r'\.0$', '', regex=True)
    return col_limpa.replace(['NAN', 'NONE', '', 'NULL'], pd.NA)

def remover_prefixo_operacional(nome):
    if pd.isna(nome):
        return ""
    nome = re.sub(r'\s+', ' ', str(nome)).strip().upper()
    tokens = nome.split()
    idx = 0
    for i, token in enumerate(tokens):
        if ('.' in token) or (any(char.isdigit() for char in token)) or (token in ['SUP', 'GER', 'ATD', 'FTD', 'VAGO']):
            idx = i + 1
        else:
            break
    return " ".join(tokens[idx:])

def calcular_similaridade(str1, str2):
    if not str1 or not str2:
        return 0.0
    return SequenceMatcher(None, str1, str2).ratio()

def carregar_arquivos(diretorio):
    arquivos = glob.glob(os.path.join(diretorio, "*.*"))
    lista_df = []
    for arq in arquivos:
        if not arq.startswith("~") and not os.path.basename(arq).startswith("."):
            try:
                if arq.endswith(('.xlsx', '.xls')):
                    df_bruto = pd.read_excel(arq, header=None)
                elif arq.endswith(('.csv', '.txt')):
                    df_bruto = pd.read_csv(arq, sep=None, engine='python', header=None)
                else:
                    continue
                cabecalho_encontrado = False
                for i, row in df_bruto.head(15).iterrows():
                    linha_str = row.astype(str).str.strip().str.upper().values
                    if 'CPF' in linha_str or 'CODVEND' in linha_str or 'COD_PORTAL' in linha_str or 'COLABORADOR' in linha_str:
                        df_bruto.columns = row.astype(str).str.strip()
                        df = df_bruto.iloc[i+1:].reset_index(drop=True)
                        df = df.loc[:, df.columns.notna() & (df.columns != 'nan') & (df.columns != 'None')]
                        lista_df.append(df)
                        cabecalho_encontrado = True
                        break
                if not cabecalho_encontrado:
                    print(f"Alerta Metodológico: Arquivo ignorado por ausência de cabeçalho: {arq}")
            except Exception as e:
                print(f"Erro na leitura do arquivo {arq}: {e}")
    if not lista_df:
        raise ValueError(f"Erro Crítico: Nenhum arquivo consolidado em: {diretorio}")
    return pd.concat(lista_df, ignore_index=True)

def processar_bi(diretorio):
    arquivos = glob.glob(os.path.join(diretorio, "*.*"))
    for arq in arquivos:
        if not arq.startswith("~") and arq.endswith(('.xlsx', '.xls')):
            try:
                df_bruto = pd.read_excel(arq, sheet_name="Planilha com todos", header=None)
                cabecalho_encontrado = False
                for i, row in df_bruto.head(15).iterrows():
                    linha_str = row.astype(str).str.strip().str.upper().values
                    if 'CÓDIGO VENDEDOR' in linha_str or 'META FABRICANTE VALOR' in linha_str:
                        df_bruto.columns = row.astype(str).str.strip()
                        df = df_bruto.iloc[i+1:].reset_index(drop=True)
                        df = df.loc[:, df.columns.notna() & (df.columns != 'nan') & (df.columns != 'None')]
                        cabecalho_encontrado = True
                        break
                if cabecalho_encontrado:
                    for col in ['Código Vendedor', 'Cod Gerente', 'Sup Código', 'Meta Fabricante Valor']:
                        if col not in df.columns:
                            df[col] = pd.NA
                    df['Código Vendedor'] = limpar_codigo(df['Código Vendedor'])
                    df['Cod Gerente'] = limpar_codigo(df['Cod Gerente'])
                    df['Sup Código'] = limpar_codigo(df['Sup Código'])
                    df['Meta Fabricante Valor'] = pd.to_numeric(df['Meta Fabricante Valor'], errors='coerce').fillna(0)
                    return df[df['Meta Fabricante Valor'] > 0].copy()
            except Exception:
                continue
    raise ValueError(f"Erro Crítico: Não foi possível localizar o BI em: {diretorio}")

# 3. Extração e Tratamento - BI
df_bi_meta = processar_bi(caminho_bi)

# Aplicação da Blacklist: Expurgar códigos ignorados diretamente do BI
df_bi_meta = df_bi_meta[~df_bi_meta['Código Vendedor'].isin(codigos_ignorados)]

cod_vendedores = set(df_bi_meta['Código Vendedor'].dropna())
cod_supervisores = set(df_bi_meta['Sup Código'].dropna())
cod_gerentes = set(df_bi_meta['Cod Gerente'].dropna())
bi_codigos = cod_vendedores | cod_supervisores | cod_gerentes

map_vend = df_bi_meta[['Código Vendedor', 'Cod Gerente', 'Sup Código']].rename(columns={'Código Vendedor': 'CodVend'})
map_sup = df_bi_meta[['Sup Código', 'Cod Gerente']].rename(columns={'Sup Código': 'CodVend'})
map_sup['Sup Código'] = map_sup['CodVend']
map_ger = df_bi_meta[['Cod Gerente']].rename(columns={'Cod Gerente': 'CodVend'})
map_ger['Cod Gerente'] = map_ger['CodVend']
map_ger['Sup Código'] = pd.NA

df_hierarquia = pd.concat([map_vend, map_sup, map_ger], ignore_index=True)
df_hierarquia = df_hierarquia.dropna(subset=['CodVend']).drop_duplicates(subset=['CodVend'])

# 4. Extração e Tratamento - Banco de Vendedores
df_banco = carregar_arquivos(caminho_banco)
df_banco.columns = df_banco.columns.astype(str).str.strip()

if 'CPF' in df_banco.columns:
    df_banco['CPF_Formatado'] = pd.to_numeric(df_banco['CPF'], errors='coerce').fillna(0).astype(int).astype(str).str.zfill(11)
else:
    raise KeyError("Erro Crítico: A coluna 'CPF' não foi encontrada no Banco.")

colunas_necessarias = ['CodVend', 'Vend', 'CPF_Formatado', 'Categ', 'E_mail', 'Gerencia', 'Equipe']
df_banco_padrao = df_banco[colunas_necessarias].copy()
df_banco_padrao.columns = ['CodVend', 'Vend_Banco', 'CPF_Banco', 'Cargo_Banco', 'Email_Banco', 'Gerencia_Banco', 'Equipe_Banco']
df_banco_padrao['CodVend'] = limpar_codigo(df_banco_padrao['CodVend'])

# Aplicação da Blacklist: Expurgar códigos ignorados do Banco de Vendedores
df_banco_padrao = df_banco_padrao[~df_banco_padrao['CodVend'].isin(codigos_ignorados)]

# 5. Validação de Inconformidades
banco_codigos = set(df_banco_padrao['CodVend'].dropna())
codigos_faltantes = list(bi_codigos - banco_codigos)

erros_bi = []
for cod in codigos_faltantes:
    if cod in cod_vendedores: papel = "Vendedor"
    elif cod in cod_supervisores: papel = "Supervisor"
    elif cod in cod_gerentes: papel = "Gerente"
    else: papel = "Desconhecida"
    erros_bi.append({'Cód Faltante': cod, 'Cargo/Nível Hierárquico': papel, 'Erro Sistêmico': f"{papel} vinculado a meta no BI, ausente no Banco de Vendedores."})
df_erros_bi = pd.DataFrame(erros_bi)

df_banco_filtrado = df_banco_padrao[df_banco_padrao['CodVend'].isin(bi_codigos)].copy()

# 6. Extração e Tratamento - Site Industria A
df_site = carregar_arquivos(caminho_site)
df_site.columns = df_site.columns.astype(str).str.strip()
df_site = df_site.dropna(subset=['COD_PORTAL'])
df_site = df_site[['COD_PORTAL', 'Colaborador']].copy()
df_site.columns = ['CodVend', 'Vend_Site']
df_site['CodVend'] = limpar_codigo(df_site['CodVend'])

# Aplicação da Blacklist: Expurgar códigos ignorados do Site Industria A
df_site = df_site[~df_site['CodVend'].isin(codigos_ignorados)]

# 7. Cruzamento Estrutural
df_merge = pd.merge(df_banco_filtrado, df_site, on='CodVend', how='outer', indicator=True)

# 8. Construção das Abas Lógicas
# A. Adicionar no site Industria A
df_adicionar = df_merge[df_merge['_merge'] == 'left_only'].copy()
df_adicionar = pd.merge(df_adicionar, df_hierarquia, on='CodVend', how='left')
df_adicionar = df_adicionar[['CodVend', 'Vend_Banco', 'CPF_Banco', 'Cargo_Banco', 'Email_Banco', 'Gerencia_Banco', 'Cod Gerente', 'Equipe_Banco', 'Sup Código']]
df_adicionar.rename(columns={'CodVend': 'Cód. Portal', 'Vend_Banco': 'Nome Completo', 'CPF_Banco': 'CPF', 'Cargo_Banco': 'Cargo', 'Email_Banco': 'E-mail', 'Gerencia_Banco': 'Gerência Nome', 'Cod Gerente': 'Gerência Cód', 'Equipe_Banco': 'Supervisão Nome', 'Sup Código': 'Supervisão Cód'}, inplace=True)

# B. Remover do site Industria A
df_remover = df_merge[df_merge['_merge'] == 'right_only'].copy()
df_remover['Cargo'] = 'Ausente no Banco'
df_remover = df_remover[['CodVend', 'Vend_Site', 'Cargo']]
df_remover.rename(columns={'CodVend': 'Cód. Portal', 'Vend_Site': 'Nome no Site'}, inplace=True)

# C. Auditoria de Alteração de Nome e Falsos Positivos
df_comum = df_merge[df_merge['_merge'] == 'both'].copy()
df_comum = pd.merge(df_comum, df_hierarquia, on='CodVend', how='left')

df_divergencia = df_comum[df_comum['Vend_Banco'].astype(str).str.strip().str.upper() != df_comum['Vend_Site'].astype(str).str.strip().str.upper()].copy()

df_divergencia['Nome_Base_Limpo'] = df_divergencia['Vend_Banco'].apply(remover_prefixo_operacional)
df_divergencia['Nome_Site_Limpo'] = df_divergencia['Vend_Site'].apply(remover_prefixo_operacional)
df_divergencia['Indice_Similaridade'] = df_divergencia.apply(lambda row: calcular_similaridade(row['Nome_Base_Limpo'], row['Nome_Site_Limpo']), axis=1)

limiar_corte = 0.80

df_alteracao = df_divergencia[df_divergencia['Indice_Similaridade'] < limiar_corte].copy()
df_alteracao = df_alteracao[['CodVend', 'Vend_Site', 'Vend_Banco', 'CPF_Banco', 'Cargo_Banco', 'Email_Banco', 'Gerencia_Banco', 'Cod Gerente', 'Equipe_Banco', 'Sup Código']]
df_alteracao.rename(columns={
    'CodVend': 'Cód. Portal', 
    'Vend_Site': 'Nome Atual (Site)', 
    'Vend_Banco': 'Nome Correto (Banco)',
    'CPF_Banco': 'CPF',
    'Cargo_Banco': 'Cargo',
    'Email_Banco': 'E-mail',
    'Gerencia_Banco': 'Gerência Nome',
    'Cod Gerente': 'Gerência Cód',
    'Equipe_Banco': 'Supervisão Nome',
    'Sup Código': 'Supervisão Cód'
}, inplace=True)

df_falsos_positivos = df_divergencia[df_divergencia['Indice_Similaridade'] >= limiar_corte].copy()
df_falsos_positivos['Indice_Similaridade'] = (df_falsos_positivos['Indice_Similaridade'] * 100).round(1).astype(str) + '%'
df_falsos_positivos = df_falsos_positivos[['CodVend', 'Vend_Site', 'Vend_Banco', 'CPF_Banco', 'Cargo_Banco', 'Email_Banco', 'Gerencia_Banco', 'Cod Gerente', 'Equipe_Banco', 'Sup Código', 'Nome_Site_Limpo', 'Nome_Base_Limpo', 'Indice_Similaridade']]
df_falsos_positivos.rename(columns={
    'CodVend': 'Cód. Portal', 
    'Vend_Site': 'Nome Bruto (Site)',
    'Vend_Banco': 'Nome Bruto (Banco)', 
    'CPF_Banco': 'CPF',
    'Cargo_Banco': 'Cargo',
    'Email_Banco': 'E-mail',
    'Gerencia_Banco': 'Gerência Nome',
    'Cod Gerente': 'Gerência Cód',
    'Equipe_Banco': 'Supervisão Nome',
    'Sup Código': 'Supervisão Cód',
    'Nome_Site_Limpo': 'Entidade Real (Site)',
    'Nome_Base_Limpo': 'Entidade Real (Banco)',
    'Indice_Similaridade': 'Similaridade Matemática'
}, inplace=True)

# 9. Exportação Analítica
with pd.ExcelWriter(arquivo_saida, engine='xlsxwriter') as writer:
    df_adicionar.to_excel(writer, sheet_name='Adicionar no site Industria A', index=False)
    df_remover.to_excel(writer, sheet_name='Remover do site Industria A', index=False)
    df_alteracao.to_excel(writer, sheet_name='Alteração de nome', index=False)
    if not df_falsos_positivos.empty:
        df_falsos_positivos.to_excel(writer, sheet_name='Validação - Falsos Positivos', index=False)
    if not df_erros_bi.empty:
        df_erros_bi.to_excel(writer, sheet_name='Erros de Integração', index=False)

print(f"Conciliação metodológica concluída. Arquivo exportado em: {arquivo_saida}")

# 10. Execução Direta
if hasattr(os, "startfile"):
    os.startfile(arquivo_saida)