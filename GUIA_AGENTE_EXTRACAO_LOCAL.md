# Agente local de extração de controle de fabricação

## Objetivo
Criar um agente local para processar planilhas `.xlsx` de controle de fabricação de pré-moldados, extrair os campos padronizados e gerar saídas em Excel, reproduzindo a lógica usada neste chat.

## Entregáveis
Este pacote contém:
- `PROMPT_AGENTE_EXTRACAO_LOCAL.txt` — prompt pronto para colar no Antigravity
- `extrator_fabricacao_local.py` — script Python completo para extração
- `GUIA_AGENTE_EXTRACAO_LOCAL.md` — este guia

## O que o script faz
- Lê uma ou várias planilhas `.xlsx`
- Detecta variações simples de layout por endereço primário + fallback por rótulo
- Extrai uma linha padronizada por arquivo
- Preenche faltantes com `0`
- Gera um `.xlsx` individual por planilha
- Gera um consolidado opcional com todas as extrações
- Gera uma aba de logs para auditoria

## Requisitos
Instale:
```bash
pip install openpyxl pandas
```

## Estrutura sugerida
```bash
projeto_extracao/
  extrator_fabricacao_local.py
  PROMPT_AGENTE_EXTRACAO_LOCAL.txt
  GUIA_AGENTE_EXTRACAO_LOCAL.md
  entrada/
    arquivo1.xlsx
    arquivo2.xlsx
  saida/
```

## Como rodar
### Processar um arquivo
```bash
python extrator_fabricacao_local.py --input "entrada/arquivo.xlsx" --output-dir "saida"
```

### Processar vários arquivos
```bash
python extrator_fabricacao_local.py --input "entrada/*.xlsx" --output-dir "saida"
```

### Processar uma pasta inteira e gerar consolidado
```bash
python extrator_fabricacao_local.py --input "entrada/*.xlsx" --output-dir "saida" --consolidated
```

## O que será gerado
Para cada arquivo:
- `EXTRACAO_[PRODUTO].xlsx`

Se usar `--consolidated`:
- `CONSOLIDADO_EXTRACOES.xlsx`
  - Aba `EXTRACOES`
  - Aba `LOGS`

## Lógica principal
### 1. Endereçamento primário
O script tenta primeiro os endereços fixos:
- Produto = `B1`
- Data = `B2`
- Peso = `D2`
- Ponto de produção = `B5`
- etc.

### 2. Fallback por rótulo
Se a célula vier vazia ou incoerente:
- procura o rótulo na coluna A
- pega o valor da célula à direita

### 3. Limpeza
- remove unidades como `kg`, `lt`, `ml`, `%`
- troca vírgula por ponto
- converte `x`, vazio e `-` em `0`
- converte aditivo em `ml` para litros

### 4. Resistências
- tenta `D22`, `D23`, `D24`
- se não houver valor, usa `E22`, `E23`, `E24`

### 5. Textos compostos
- `Detalhe da dimensão`: blocos de `A29:D34` em diante
- `Detalhe Armação`: bloco `A36:F48`

## Como usar com Antigravity
1. Crie um agente novo
2. Cole o conteúdo do arquivo `PROMPT_AGENTE_EXTRACAO_LOCAL.txt`
3. Diga ao agente para usar o script `extrator_fabricacao_local.py`
4. Faça o agente:
   - receber arquivos
   - executar a extração
   - salvar os `.xlsx`
   - retornar logs

## Sugestão de fluxo no Antigravity
1. Usuário envia uma ou várias planilhas
2. Agente salva em pasta temporária
3. Agente roda:
```bash
python extrator_fabricacao_local.py --input "entrada/*.xlsx" --output-dir "saida" --consolidated
```
4. Agente devolve:
- arquivos `.xlsx`
- resumo dos logs
- nomes dos produtos identificados

## Próximas evoluções
- Suporte a múltiplas abas por arquivo
- Interface web local com drag-and-drop
- Processamento em lote com zip de saída
- Ajuste automático de famílias de template
- Aprendizado por catálogo de rótulos

## Observações
- O script foi feito para robustez prática, não para depender de um único layout fixo
- Se surgir uma nova família de planilha, basta ampliar o dicionário de rótulos/fallbacks
- A ordem das colunas já está travada para manter consistência histórica
