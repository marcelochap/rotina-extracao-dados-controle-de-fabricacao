# Projeto de Extração de Controles de Fabricação

Este repositório contém o sistema automatizado para extração e validação de dados de planilhas de controle de fabricação de pré-moldados.

## Estrutura do Projeto

Baseado na arquitetura de 3 camadas:
- **Layer 1: Directive** (`directives/`): SOPs e instruções para os agentes.
- **Layer 2: Orchestration** (`AGENTE.md`): Lógica de decisão e roteamento do agente.
- **Layer 3: Execution** (`execution/` e scripts raiz): Scripts determinísticos para processamento de dados.

## Funcionalidades
- Conversão automática de Excel para PDF.
- Extração de dados com suporte a múltiplos layouts (Auto-Annealing).
- Verificação visual assistida por IA.
- Organização automática de arquivos processados.

## Configuração
1. Instale as dependências: `pip install pandas openpyxl pywin32`
2. Configure as variáveis no arquivo `.env` (use o `.env.example` como base).
3. Execute o extrator: `python extrator_fabricacao_local.py --input "sua_pasta/*.xlsx" --output-dir "saida"`

## Segurança
Os dados de produção (pastas de controle) estão no `.gitignore` por se tratarem de segredo industrial.
