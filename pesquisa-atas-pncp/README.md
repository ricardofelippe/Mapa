# Pesquisa de Atas · PNCP

Projeto independente hospedado em subdiretório do repositório `ricardofelippe/Mapa`. Esta pasta não altera notebooks, planilhas ou materiais existentes na raiz.

## Estrutura
- `index.html`: página inicial.
- `oportunidades.html`: painel de triagem, filtros e ordenação; carrega automaticamente `publicacao/atas_priorizadas.json`. Permite selecionar atas individualmente ou entre resultados filtrados, gerar prévia editável de e-mail e copiar texto com identificação, objeto, vigência, validade, adesão e link oficial.
- `pdcc.html`: Plano de Continuidade e Contexto (PDCC), documento mestre.
- `assets/style.css`: identidade visual.
- `docs/`: documentação técnica e versões PDF do PDCC.
- `scripts/`: scripts Python da coleta, preparação, filtragem, identificação de grupos, consulta individual e priorização.
- `scripts/executar_pipeline.py`: coordenador local da cadeia completa; interrompe em caso de erro e valida se todas as atas identificadas foram consultadas antes da priorização.
- `scripts/publicar_resultado.py`: valida o relatório de sucesso e o JSON priorizado e prepara atomicamente o arquivo final em `publicacao/atas_priorizadas.json`.
- `dados/`: dados brutos, checkpoints, cadastros e resultados intermediários locais; permanece excluída do Git pelo `.gitignore`.
- `publicacao/`: somente o JSON final destinado ao GitHub Pages; não colocar dados brutos nem arquivos operacionais.

## Publicação
A publicação prevista é pelo GitHub Pages do repositório Mapa, mantendo o projeto isolado em `/pesquisa-atas-pncp/`. URL esperada: https://ricardofelippe.github.io/Mapa/pesquisa-atas-pncp/ . A disponibilidade depende da configuração atual do Pages e deverá ser verificada após o commit.

## Princípios
1. API oficial do PNCP como fonte primária.
2. Python para coleta e tratamento.
3. Coleta e processamento executados localmente; publicação do resultado final pelo GitHub Desktop.
4. JSON como armazenamento inicial, sem banco de dados até justificativa técnica.
5. O painel consome automaticamente o último JSON enviado à pasta `publicacao/`.
6. Preservar histórico, separar dados brutos dos normalizados e evitar duplicidades.
7. Nunca substituir o último conjunto válido por uma coleta incompleta ou malsucedida.

Consulte `pdcc.html` para decisões, estado, pendências e procedimentos de continuidade.


## Fluxo operacional vigente — arquitetura local

1. Abra o PowerShell na pasta `pesquisa-atas-pncp`.
2. Na primeira coleta, execute `python scripts/executar_pipeline.py --data-inicial AAAAMMDD`; nas seguintes, execute `python scripts/executar_pipeline.py`.
3. Só depois de o pipeline terminar com `status: sucesso`, execute `python scripts/publicar_resultado.py`.
4. Abra o GitHub Desktop, revise a alteração em `publicacao/atas_priorizadas.json`, faça commit e push para `main`.
5. O painel publicado carrega automaticamente o JSON final.

Se qualquer etapa do pipeline falhar, não execute o publicador. Os arquivos de trabalho permanecem em `dados/` no computador e o último resultado publicado no GitHub não é substituído.
