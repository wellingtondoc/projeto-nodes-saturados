# Projeto Nodes Saturados

## Descrição
Sistema de processamento e consolidação de dados de consumo de tráfego de FiberNodes extraídos do Intelligence Virtua.

## Versão
**v2.0**

## Desenvolvedor
Wellington de Oliveira Carvalho

## Objetivo
Gerar relatórios consolidados com análise de múltiplos períodos, formatação condicional e identificação automática de nodes que necessitam de intervenção (ProjetoF).

## Fonte de Dados
- **Origem**: http://intelligence.virtua.com.br/scr/
- **Arquivos**: 
  - analitico_3_0_consumo_fibernode_YYYYMM.csv
  - analitico_3_1_consumo_fibernode_YYYYMM.csv
- **Período**: Janeiro a Dezembro de 2025
- **Filtro**: Grupo SP Interior

## Funcionalidades
- ✅ Leitura e consolidação de múltiplos arquivos CSV (séries 3.0 e 3.1)
- 📦 Sistema de cache para evitar reprocessamento
- 🎯 Filtragem por grupo específico
- 🔄 Tratamento de dados ausentes
- 📊 Pivot de dados por período
- 🎨 Formatação condicional no Excel (vermelho/verde)
- 🚨 Identificação automática de nodes ProjetoF
- 🛡️ Tratamento robusto de erros

## Requisitos
```
Python 3.x
pandas
openpyxl
```

## Instalação
```bash
# Criar ambiente virtual
python3 -m venv venv

# Ativar ambiente virtual
source venv/bin/activate  # Linux/Mac
# ou
venv\Scripts\activate  # Windows

# Instalar dependências
pip install pandas openpyxl
```

## Uso
```bash
venv/bin/python3.12 main_nodes_saturados.py
```

## Arquivos de Saída
- `consolidado_nodes_saturados.csv`: Formato CSV
- `consolidado_nodes_saturados.xlsx`: Formato Excel com formatação

## Sistema de Cache
- Arquivos processados são salvos em cache (`.cache_processados.pkl`)
- Na próxima execução, apenas arquivos novos ou modificados são processados
- Para reprocessar tudo: `rm .cache_processados.pkl`

## Regra de Negócio - Coluna "Ação"
```
IF((IF(K>80;1;0)+IF(L>80;1;0)+IF(M>80;1;0))=3;"ProjetoF";"Sem Ação")
```
Se os últimos 3 meses consecutivos apresentarem média >= 80%, o node é classificado como "ProjetoF".

## Estrutura do Projeto
```
projeto_nodes_saturados/
├── main_nodes_saturados.py
├── arquivos/
│   └── planilhas/
│       ├── analitico/
│       └── relatorio/
├── venv/
├── .gitignore
└── README.md
```

## Licença
Uso interno - Virtua

## Contato
Wellington de Oliveira Carvalho
