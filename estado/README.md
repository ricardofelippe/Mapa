# Dados operacionais — Pesquisa de Atas PNCP

Esta branch é reservada exclusivamente à persistência dos dados operacionais do pipeline. O código-fonte e o painel permanecem na branch `main`.

## Objetivo

Permitir que execuções do GitHub Actions recuperem o estado da execução anterior e salvem o novo estado sem depender dos arquivos locais do computador do usuário.

## Política de armazenamento

O pacote operacional será armazenado em `estado/dados-operacionais.zip`. O pacote deverá conter apenas arquivos necessários para continuidade, recuperação e decisões manuais:

- `atas_brutas.json`: histórico acumulado da coleta;
- `estado_coleta.json`: checkpoint da coleta incremental;
- `cadastro_orgaos.json`: enriquecimento cadastral já processado;
- `classificacoes_atas.json`: vínculos manuais de classificação;
- `pendencias_classificacao.json`: pendências manuais;
- `atas_priorizadas.json`: último resultado consolidado válido para recuperação rápida.

Arquivos intermediários e relatórios derivados serão reconstruídos pelo pipeline. Bases complementares de itens de contratação, arquivos de sugestões volumosos, CSVs e diagnósticos temporários não entram neste pacote nesta primeira versão.

## Regras de segurança e integridade

1. Nunca substituir o pacote persistido antes de a execução completa e as validações finais terminarem com sucesso.
2. Validar a integridade do ZIP e a estrutura JSON dos arquivos obrigatórios antes de restaurar ou persistir.
3. Manter o pacote anterior intacto se a execução falhar.
4. Serializar execuções de produção para impedir gravações concorrentes.
5. Não armazenar tokens, segredos ou credenciais neste branch.
6. O pacote não deve ser publicado no GitHub Pages.

## Estado da implantação

Branch criada a partir de `main`. O pacote inicial ainda não foi carregado. O workflow de recuperação e gravação ainda não está ativo.

## Procedimento inicial

O primeiro pacote será gerado a partir dos arquivos locais validados e enviado para `estado/dados-operacionais.zip`. Depois disso, o workflow de produção poderá restaurar e atualizar esse pacote.
