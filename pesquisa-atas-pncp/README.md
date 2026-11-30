# Pesquisa de Atas · PNCP

Projeto independente hospedado em subdiretório do repositório `ricardofelippe/Mapa`. Esta pasta não altera notebooks, planilhas ou materiais existentes na raiz.

## Estrutura
- `index.html`: página inicial.
- `oportunidades.html`: painel de triagem, filtros e ordenação; carrega localmente `dados/atas_priorizadas.json`. Permite selecionar atas individualmente ou entre resultados filtrados, gerar prévia editável de e-mail e copiar texto com identificação, objeto, vigência, validade, adesão e link oficial.
- `pdc.html`: Plano de Continuidade (documento mestre).
- `assets/style.css`: identidade visual.
- `docs/`: documentação técnica e versões PDF do PDC.
- `scripts/`: scripts Python da coleta, preparação, filtragem, identificação de grupos, consulta individual e priorização.
- `scripts/executar_pipeline.py`: coordenador da cadeia completa; interrompe em caso de erro e valida se todas as atas identificadas foram consultadas antes da priorização.
- `dados/`: dados operacionais e resultados locais; permanece excluída do Git pelo `.gitignore`.
- `.github/workflows/`: automação GitHub Actions (ainda não ativada; depende da definição de persistência segura dos dados operacionais).

## Publicação
A publicação prevista é pelo GitHub Pages do repositório Mapa, mantendo o projeto isolado em `/pesquisa-atas-pncp/`. URL esperada: https://ricardofelippe.github.io/Mapa/pesquisa-atas-pncp/ . A disponibilidade depende da configuração atual do Pages e deverá ser verificada após o commit.

## Princípios
1. API oficial do PNCP como fonte primária.
2. Python para coleta e tratamento.
3. Atualização semanal por GitHub Actions, após validação.
4. JSON como armazenamento inicial, sem banco de dados até justificativa técnica.
5. Preservar histórico, separar dados brutos dos normalizados e evitar duplicidades.
6. Nunca substituir o último conjunto válido por uma coleta incompleta ou malsucedida.

Consulte `pdc.html` para decisões, estado, pendências e procedimentos de continuidade.
