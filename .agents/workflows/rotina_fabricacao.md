---
description: Avalia controle de fabricação e compara a extração com o PDF
---

O objetivo deste workflow é processar as planilhas de controle de fabricação, transformar em PDF, extrair os dados e usar agentes para verificar discrepâncias visualmente, garantindo o auto-aprimoramento (auto-annealing) do script de extração `extrator_fabricacao_local.py`.

// turbo-all
1. Verifique quantos arquivos `.xlsx` existem na pasta `Controle de fabricação` e liste-os para análise. Observe que o arquivo original será mantido.
2. Rode o script de conversão de Excel para PDF:
   `python execution/excel_to_pdf.py --input-dir "Controle de fabricação" --output-dir "Controles de fabricação em PDF"`
   Aguarde a conclusão. Confirme se os PDFs foram gerados na pasta de destino.
3. Leia as instruções do verificador usando: `view_file` no arquivo `directives/verificador_extracao.md`.
4. Para cada arquivo `.xlsx` encontrado na pasta `Controle de fabricação` (excluindo os temporários do excel `~$`), siga rigorosamente os seguintes passos (um arquivo de cada vez!):
   A) Extração: Rode o extrator executando: 
      `python extrator_fabricacao_local.py --input "Controle de fabricação\NOME-DO-ARQUIVO.xlsx" --output-dir "Controle de fabricações processados"`
   B) Confirmação visual (Verificação): O extrator gerou um arquivo Excel consolidado ou um json extraído na pasta `Controle de fabricações processados`. Leia a extração recém-produzida.
   C) Após ler a extração, use as diretrizes lidas do passo 3 para comparar os dados extraídos. Para tal, chame uma view no PDF (`view_file`) de `Controles de fabricação em PDF\NOME-DO-ARQUIVO.pdf`. 
   D) Realize a auditoria campo a campo.
   E) Feedback Loop (Auto-Annealing): 
      I) Se os dados baterem perfeitamente, maravilha, reporte sucesso. Use um comando via terminal para MOVER o arquivo `.xlsx` original (que está em `Controle de fabricação`) e o respectivo `.pdf` gerado, bem como a extração final, para suas respectivas subpastas chamadas `Lançados` (ex: `Controle de fabricação\Lançados`, etc). Passe para o próximo arquivo.
      II) Caso haja QUALQUER ERRO, faça as correções necessárias no `extrator_fabricacao_local.py` imediatamente visando o problema encontrado.
          Refaça o passo 4.A até que a extração deste arquivo seja de **100% de sucesso e fidelidade** perante ao PDF. Lembre-se, erros são oportunidades para aprimorar as regras de fallback.
5. Quando todas as planilhas tiverem passado pelo ciclo de extração e validação, declare que o processo foi concluído e forneça um sumário das correções que foram necessárias.
