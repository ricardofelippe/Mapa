# Inventário inicial do repositório Mapa

**Data:** 28/11/2026  
**Escopo:** inventário dos 32 arquivos versionados observados na raiz e no diretório SFA-PR, além do módulo Pesquisa de Atas já existente.

## Critérios
1. Classificação pelo nome e por inspeção parcial do conteúdo textual dos notebooks e scripts.
2. Nenhum arquivo foi descartado.
3. Arquivos semelhantes foram mantidos separados.
4. A reorganização altera caminhos e nomes, não o conteúdo dos arquivos movidos.
5. Notebooks antigos não foram atualizados para APIs atuais nesta etapa.

## Achados
- Três notebooks com prefixo ATAS- apresentam conteúdo predominante sobre despesas públicas federais.
- Dois notebooks com prefixo PortalTransparencia- apresentam conteúdo predominante sobre consultas de atas/documentos do PNCP.
- O notebook SIASG trata de dados abertos de compras governamentais.
- Os materiais da antiga pasta SFA-PR foram separados entre planejamento de contratações e manipulação de PDFs.
- Testes.ipynb e planilhas output.xlsx/output2.xlsx foram preservados no arquivo histórico.
- Planilhas com nomes semelhantes foram mantidas separadas; semelhança de nome ou tamanho não prova duplicidade.
- Imagens relacionadas a atas e numeração PNCP foram agrupadas em referências PNCP.
- O notebook legado PNCP de aproximadamente 1,14 MB foi preservado sem edição.

## Segurança
Foi identificada atribuição de chave literal em sete notebooks. A reorganização não revoga credenciais e não remove segredos do histórico Git. Se a chave ainda for válida, deve ser rotacionada no serviço de origem. Não inserir a nova chave no repositório; usar configuração local ou Secrets.

## Pendências
- Comparar notebooks semelhantes de transparência pública e PNCP.
- Verificar integralmente o notebook legado PNCP e atualizar endpoints/esquemas.
- Inspecionar planilhas para confirmar classificação, período e duplicidades.
- Verificar caminhos relativos, imagens e links após movimentação.
- Revisar scripts de automação gráfica antes de qualquer execução.
- Decidir o destino definitivo de materiais históricos.
