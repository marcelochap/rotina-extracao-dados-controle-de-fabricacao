# Diretriz: Verificador de Extração (Quality Assurance)

## Propósito
Sua responsabilidade é avaliar se os dados de produção (preenchidos em Excel por humanos e extraídos por automação Python) estão sendo importados fielmente pela nossa lógica de parsing. 
O LLM (neste caso, você agindo na camada de "Orchestration" do `AGENTE.md`) usará a leitura do documento PDF respectivo, conferindo os dados extraídos um a um. 

## Procedimento (O Passo a Passo)
Sempre que uma planilha `.xlsx` passar pela etapa 4.A do workflow `rotina_fabricacao.md`, siga esta rotina:

1. **Leia a Extração**
   Leia a extração gerada pelo script na pasta `Controle de fabricações processados`. Geralmente ela estará com o prefixo `EXTRACAO_...`
2. **Leia o PDF Analógico**
   Use a tool `view_file` para analisar o arquivo `.pdf` da mesma planilha localizado em `Controles de fabricação em PDF`. Seu dever é olhar como os operários preencheram (inclusive inconsistências, rasuras ou campos em endereços inusitados).
3. **Faça a checagem linha a linha / campo a campo.**
   - O campo "Data" na extração é idêntico ao do PDF?
   - O campo "Ponto de produção" bate com o PDF?
   - O "CIMENTO ARI Kg" confere perfeitamente como indicado na folha impressa?
   - Fique especialmente de olho nos "OBS" ou "Detalhes" listados na parte de baixo do PDF. Foram capturados apropriadamente?
4. **Auto-Correção (O diferencial da arquitetura)**
   Você notou que o script Python falhou ao ler um valor numérico pois o padrão de texto escrito pelo humano mudou? (ex: leu 0 pois a célula D2 estava com outra formatação em vez do número usual)?
   Então:
   A) Identifique no código `extrator_fabricacao_local.py` qual `fallback` ou endereço falhou.
   B) Realize a alteração com o `replace_file_content` tool. Adicione a variação à linguagem de parsing do extrator (adicionando labels na lista `labels`, flexibilizando a Regex, etc).
   C) Peça para a etapa rodar novamente a extração desta mesma nota, testando sua nova alteração de código. Somente passe a diante se os dados conferirem.

5. **Finalização com Arquivamento**
   Assim que uma planilha for 100% validada, você deve executar comandos no terminal parar mover a planilha original Excel de `Controle de fabricação` para o subdiretório `Controle de fabricação\Lançados`. Essa regra garante que planilhas originais arquivem-se somente após estrita checagem e evitem duplicação no próximo dia.
