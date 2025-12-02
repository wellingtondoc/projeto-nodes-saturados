"""
================================================================================
RELATÓRIO CONSOLIDADO DE CONSUMO DE FIBERNODE
================================================================================

Versão: v2.0
Desenvolvedor: Wellington de Oliveira Carvalho
Data de Criação: 14/10/2025
Última Atualização: 15/10/2025

--------------------------------------------------------------------------------
OBJETIVO
--------------------------------------------------------------------------------
Este script processa e consolida dados de consumo de tráfego de FiberNodes
extraídos do site Intelligence Virtua (http://intelligence.virtua.com.br/scr/).

Gera um relatório unificado em formato Excel com análise de múltiplos períodos,
formatação condicional de cores e identificação automática de nodes que
necessitam de intervenção (ProjetoF).

--------------------------------------------------------------------------------
FONTE DE DADOS
--------------------------------------------------------------------------------
- Origem: http://intelligence.virtua.com.br/scr/
- Arquivos: analitico_3_0_consumo_fibernode_YYYYMM.csv
            analitico_3_1_consumo_fibernode_YYYYMM.csv
- Período: Janeiro a Dezembro de 2025
- Filtro: Grupo SP Interior

--------------------------------------------------------------------------------
FUNCIONALIDADES
--------------------------------------------------------------------------------
1. Leitura e consolidação de múltiplos arquivos CSV (séries 3.0 e 3.1)
2. Sistema de cache para evitar reprocessamento de arquivos já lidos
3. Filtragem por grupo específico (Grupo SP Interior)
4. Tratamento de dados ausentes (preenchimento de NODE_ALIAS)
5. Pivot de dados por período (ANOMES)
6. Cálculo automático da coluna "Ação":
   - ProjetoF: quando os últimos 3 meses >= 80%
   - Sem Ação: demais casos
7. Formatação condicional no Excel:
   - Vermelho: valores >= 80%
   - Verde: valores < 80%
8. Tratamento robusto de erros (arquivos ausentes, corrompidos, etc.)

--------------------------------------------------------------------------------
ARQUIVOS DE SAÍDA
--------------------------------------------------------------------------------
- consolidado_nodes_saturados.csv: Formato CSV para análise em outras ferramentas
- consolidado_nodes_saturados.xlsx: Formato Excel com formatação condicional
- .cache_processados.pkl: Cache dos arquivos já processados (oculto)

--------------------------------------------------------------------------------
COLUNAS PROCESSADAS
--------------------------------------------------------------------------------
- ANOMES: Período de referência (YYYY-MM)
- TIPO_CONSUMO_DE_TRAFEGO: Downstream, Upstream, Downstream-OFDM, etc.
- CLUSTER: Agrupamento regional
- CIDADE_UF: Cidade e Estado
- HUB: Identificação do Hub
- NODE_ALIAS: Alias do Node (preenchido com NODE se vazio)
- CMTS_NAME: Nome do CMTS
- NODE: Identificação do Node
- FAIXA: Faixa de consumo
- MEDIA_PICO_PORTAS_COLETADAS: Média de pico das portas (%)

--------------------------------------------------------------------------------
REQUISITOS
--------------------------------------------------------------------------------
- Python 3.x
- Bibliotecas: pandas, openpyxl, glob, os, pickle, hashlib

--------------------------------------------------------------------------------
REGRA DE NEGÓCIO - COLUNA "AÇÃO"
--------------------------------------------------------------------------------
Baseada na fórmula Excel:
=IF((IF(K>80;1;0)+IF(L>80;1;0)+IF(M>80;1;0))=3;"ProjetoF";"Sem Ação")

Se os últimos 3 meses consecutivos apresentarem média >= 80%, o node é
classificado como "ProjetoF", indicando necessidade de intervenção.

--------------------------------------------------------------------------------
SISTEMA DE CACHE
--------------------------------------------------------------------------------
- Arquivos processados são salvos em cache (.cache_processados.pkl)
- Na próxima execução, apenas arquivos novos ou modificados são processados
- O cache é validado por hash MD5 do arquivo
- Para reprocessar tudo, delete o arquivo .cache_processados.pkl

--------------------------------------------------------------------------------
OBSERVAÇÕES
--------------------------------------------------------------------------------
- O script continua executando mesmo se alguns arquivos estiverem ausentes
- Relatório de processamento detalhado é exibido ao final
- Duplicatas são tratadas mantendo o primeiro registro encontrado
- Valores com vírgula são convertidos para ponto durante cálculos
- Cache é transparente e não afeta o resultado final

================================================================================
"""

import pandas as pd
import glob
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
import os
import pickle
import hashlib

def calcular_hash_arquivo(caminho_arquivo):
    """Calcula o hash MD5 de um arquivo para verificar se foi modificado"""
    hash_md5 = hashlib.md5()
    try:
        with open(caminho_arquivo, "rb") as f:
            for chunk in iter(lambda: f.read(4096), b""):
                hash_md5.update(chunk)
        return hash_md5.hexdigest()
    except:
        return None

def carregar_cache(dir_arquivo):
    """Carrega o cache de arquivos já processados"""
    cache_file = f'{dir_arquivo}/.cache_processados.pkl'
    if os.path.exists(cache_file):
        try:
            with open(cache_file, 'rb') as f:
                cache = pickle.load(f)
                print(f"📦 Cache carregado: {len(cache)} arquivo(s) em cache")
                return cache
        except:
            print("⚠️  Erro ao carregar cache. Iniciando cache novo.")
            return {}
    else:
        print("📦 Nenhum cache encontrado. Processando todos os arquivos.")
        return {}

def salvar_cache(cache, dir_arquivo):
    """Salva o cache de arquivos processados"""
    cache_file = f'{dir_arquivo}/.cache_processados.pkl'
    try:
        with open(cache_file, 'wb') as f:
            pickle.dump(cache, f)
        print(f"💾 Cache salvo: {len(cache)} arquivo(s)")
    except Exception as e:
        print(f"⚠️  Erro ao salvar cache: {str(e)}")

# Diretório dos arquivos
dir_arquivo = '/home/datacenter/automacao/python/projeto_nodes_saturados/arquivos/planilhas'

# Carregar cache
cache = carregar_cache(dir_arquivo)

# Lista para armazenar todos os dataframes
dfs = []

# Lista dos meses
meses = ['202501', '202502', '202503', '202504', '202505', '202506', 
         '202507', '202508', '202509', '202510', '202511', '202512']

# Lista das séries de arquivos
series = ['3_0', '3_1']

# Contadores para estatísticas
arquivos_processados = 0
arquivos_cache = 0
arquivos_nao_encontrados = 0
arquivos_com_erro = 0

# Ler e processar cada arquivo
print("\n" + "="*60)
print("INICIANDO PROCESSAMENTO DE ARQUIVOS")
print("="*60 + "\n")

for serie in series:
    for mes in meses:
        try:
            # Ajuste o caminho do arquivo conforme sua nomenclatura
            arquivo = f'{dir_arquivo}/analitico/analitico_{serie}_consumo_fibernode_{mes}.csv'
            
            # Verificar se o arquivo existe antes de tentar ler
            if not os.path.exists(arquivo):
                arquivos_nao_encontrados += 1
                continue
            
            # Calcular hash do arquivo
            hash_atual = calcular_hash_arquivo(arquivo)
            chave_cache = f"{serie}_{mes}"
            
            # Verificar se está em cache e não foi modificado
            if chave_cache in cache and cache[chave_cache]['hash'] == hash_atual:
                # Carregar do cache
                df = cache[chave_cache]['dataframe']
                arquivos_cache += 1
                print(f"📦 Arquivo {serie} - {mes} carregado do cache ({len(df)} registros)")
                dfs.append(df)
                continue
            
            # Arquivo novo ou modificado - processar
            df = pd.read_csv(arquivo, encoding='latin1', sep=None, engine='python')
            
            # Verificar se o dataframe está vazio
            if df.empty:
                print(f"⚠️  Arquivo {serie} - {mes} está vazio!")
                arquivos_com_erro += 1
                continue
            
            # Verificar se a coluna GRUPO existe
            if 'GRUPO' not in df.columns:
                print(f"⚠️  Arquivo {serie} - {mes} não possui a coluna 'GRUPO'!")
                arquivos_com_erro += 1
                continue
            
            # Filtrar por GRUPO
            df = df[df['GRUPO'] == 'Grupo SP Interior']
            
            # Verificar se há dados após o filtro
            if df.empty:
                print(f"ℹ️  Arquivo {serie} - {mes} não possui registros para 'Grupo SP Interior'")
                continue
            
            # Filtrar apenas as colunas desejadas
            colunas_desejadas = [
                'ANOMES',
                'TIPO_CONSUMO_DE_TRAFEGO',
                'CLUSTER',
                'CIDADE_UF',
                'HUB',
                'NODE_ALIAS',
                'CMTS_NAME',
                'NODE',
                'FAIXA',
                'MEDIA_PICO_PORTAS_COLETADAS'
            ]
            
            # Verificar se todas as colunas necessárias existem
            colunas_faltantes = [col for col in colunas_desejadas if col not in df.columns]
            if colunas_faltantes:
                print(f"⚠️  Arquivo {serie} - {mes} está faltando colunas: {colunas_faltantes}")
                arquivos_com_erro += 1
                continue
            
            df = df[colunas_desejadas]
            
            # Preencher NODE_ALIAS vazio com valores de NODE
            df['NODE_ALIAS'] = df['NODE_ALIAS'].str.lstrip('_').fillna(df['NODE'])
            
            # Substituir ponto por vírgula na coluna MEDIA_PICO_PORTAS_COLETADAS
            df['MEDIA_PICO_PORTAS_COLETADAS'] = df['MEDIA_PICO_PORTAS_COLETADAS'].astype(str).str.replace('.', ',')
            
            # Salvar no cache
            cache[chave_cache] = {
                'hash': hash_atual,
                'dataframe': df.copy()
            }
            
            dfs.append(df)
            arquivos_processados += 1
            print(f"✅ Arquivo {serie} - {mes} processado com sucesso! ({len(df)} registros)")
            
        except FileNotFoundError:
            arquivos_nao_encontrados += 1
        except pd.errors.EmptyDataError:
            print(f"⚠️  Arquivo {serie} - {mes} está vazio ou corrompido!")
            arquivos_com_erro += 1
        except Exception as e:
            print(f"❌ Erro ao processar arquivo {serie} - {mes}: {str(e)}")
            arquivos_com_erro += 1

# Salvar cache atualizado
salvar_cache(cache, dir_arquivo)

# Exibir resumo do processamento
print("\n" + "="*60)
print("RESUMO DO PROCESSAMENTO")
print("="*60)
print(f"✅ Arquivos processados (novos/modificados): {arquivos_processados}")
print(f"📦 Arquivos carregados do cache: {arquivos_cache}")
print(f"⚠️  Arquivos não encontrados: {arquivos_nao_encontrados}")
print(f"❌ Arquivos com erro: {arquivos_com_erro}")
print(f"📊 Total de arquivos tentados: {len(series) * len(meses)}")
print(f"💡 Total de arquivos utilizados: {arquivos_processados + arquivos_cache}")
print("="*60 + "\n")

# Verificar se há dados para processar
if not dfs:
    print("❌ ERRO: Nenhum arquivo foi processado com sucesso!")
    print("Não é possível gerar o relatório sem dados.")
    print("\nVerifique:")
    print(f"1. Se os arquivos existem no diretório '{dir_arquivo}/analitico/'")
    print("2. Se os arquivos têm o formato correto: analitico_{serie}_consumo_fibernode_{mes}.csv")
    print("3. Se os arquivos contêm dados válidos")
else:
    # Concatenar todos os dataframes
    df_final = pd.concat(dfs, ignore_index=True)
    
    print(f"📊 Total de registros consolidados: {len(df_final)}")
    print(f"📋 Colunas: {df_final.columns.tolist()}\n")
    
    try:
        # Agora vamos criar o relatório pivotado (similar à sua planilha)
        # Pivot para ter os meses como colunas
        df_pivot = df_final.pivot_table(
            index=['CIDADE_UF', 'HUB', 'CMTS_NAME', 'NODE_ALIAS', 'TIPO_CONSUMO_DE_TRAFEGO'],
            columns='ANOMES',
            values='MEDIA_PICO_PORTAS_COLETADAS',
            aggfunc='first'
        ).reset_index()
        
        # Converter valores de volta para numérico para calcular a coluna Ação
        # (removendo a vírgula temporariamente)
        meses_colunas = [col for col in df_pivot.columns if col.startswith('2025-')]
        
        if not meses_colunas:
            print("⚠️  AVISO: Nenhuma coluna de meses encontrada no pivot!")
        else:
            # Guardar os valores numéricos para aplicar cores
            df_numeric = df_pivot.copy()
            for col in meses_colunas:
                df_numeric[col] = df_pivot[col].str.replace(',', '.').astype(float)
            
            # Calcular a coluna Ação baseada na fórmula do Excel
            # IF((IF(K>80;1;0)+IF(L>80;1;0)+IF(M>80;1;0))=3;"ProjetoF";"Sem Ação")
            # Vamos considerar os últimos 3 meses
            
            ultimos_3_meses = sorted(meses_colunas)[-3:]
            
            df_pivot['Ação'] = df_numeric.apply(
                lambda row: 'ProjetoF' if sum([1 if row[mes] > 80 else 0 for mes in ultimos_3_meses]) == 3 else 'Sem Ação',
                axis=1
            )
        
        # Salvar o resultado em CSV
        try:
            df_pivot.to_csv(f'{dir_arquivo}/relatorio/consolidado_nodes_saturados.csv', index=False, encoding='latin1')
            print("✅ Arquivo CSV salvo com sucesso: consolidado_nodes_saturados.csv")
        except Exception as e:
            print(f"❌ Erro ao salvar CSV: {str(e)}")
        
        # Salvar em Excel
        arquivo_excel = f'{dir_arquivo}/relatorio/consolidado_nodes_saturados.xlsx'
        try:
            df_pivot.to_excel(arquivo_excel, index=False)
            print("✅ Arquivo Excel salvo com sucesso: consolidado_nodes_saturados.xlsx")
            
            # Aplicar formatação condicional (cores)
            try:
                wb = load_workbook(arquivo_excel)
                ws = wb.active
                
                # Definir cores
                cor_vermelha = PatternFill(start_color='FF0000', end_color='FF0000', fill_type='solid')
                cor_verde = PatternFill(start_color='00FF00', end_color='00FF00', fill_type='solid')
                
                # Encontrar índices das colunas de meses
                header = [cell.value for cell in ws[1]]
                indices_meses = [i + 1 for i, col in enumerate(header) if col and col.startswith('2025-')]
                
                if not indices_meses:
                    print("⚠️  Nenhuma coluna de meses encontrada para aplicar formatação")
                else:
                    # Aplicar cores nas células (começando da linha 2, pois linha 1 é cabeçalho)
                    celulas_formatadas = 0
                    for row_idx in range(2, ws.max_row + 1):
                        for col_idx in indices_meses:
                            cell = ws.cell(row=row_idx, column=col_idx)
                            valor = cell.value
                            
                            if valor is not None:
                                try:
                                    # Converter vírgula para ponto e transformar em float
                                    valor_num = float(str(valor).replace(',', '.'))
                                    
                                    if valor_num >= 80:
                                        cell.fill = cor_vermelha
                                    else:
                                        cell.fill = cor_verde
                                    celulas_formatadas += 1
                                except:
                                    pass
                    
                    # Salvar arquivo com formatação
                    wb.save(arquivo_excel)
                    print(f"✅ Formatação aplicada com sucesso! ({celulas_formatadas} células formatadas)")
                    
            except Exception as e:
                print(f"⚠️  Erro ao aplicar formatação de cores: {str(e)}")
                print("O arquivo Excel foi salvo, mas sem formatação de cores.")
                
        except Exception as e:
            print(f"❌ Erro ao salvar Excel: {str(e)}")
        
        print("\n" + "="*60)
        print("✅ RELATÓRIO GERADO COM SUCESSO!")
        print("="*60)
        print(f"📊 Total de linhas no relatório: {len(df_pivot)}")
        print(f"📅 Meses incluídos: {', '.join(sorted(meses_colunas)) if meses_colunas else 'Nenhum'}")
        print("\nPrimeiras linhas do relatório:")
        print(df_pivot.head())
        
    except Exception as e:
        print(f"❌ ERRO ao gerar relatório: {str(e)}")
        print("Verifique se os dados estão no formato correto.")