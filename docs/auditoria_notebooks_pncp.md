# Auditoria dos notebooks legados de PNCP

**Data:** 28/11/2026  
**Horário:** 19:52:32 (UTC−3)  
**Repositório:** `ricardofelippe/Mapa`  
**Diretório:** `estudos_e_analises/pncp/`  
**Escopo:** leitura dos três notebooks identificados na pasta. Inspeção estática do conteúdo e da estrutura; nenhum notebook foi executado.

## 1. Conclusão executiva

Os notebooks contêm material útil para responder a uma questão importante do projeto: **é possível consultar uma listagem de Atas de Registro de Preços pela API de Consulta do PNCP e obter dados suficientes para montar uma tabela de pesquisa?** Sim. O material registra uma experiência anterior com o endpoint de consulta de atas, paginação e transformação da resposta em DataFrame.

Entretanto, os notebooks não constituem uma implementação confiável para reaproveitamento direto. São experimentos históricos, com parâmetros e páginas fixos, código repetido, paginação defeituosa em trechos, dependência de um esquema antigo e uma credencial literal armazenada em um notebook.

## 2. Arquivos examinados

| Arquivo | Conteúdo observado | Diagnóstico |
|---|---|---|
| `consulta_atas_pncp_legado.ipynb` | Experimentos de consulta, montagem de DataFrame e extração de documentos | Legado; apresenta problemas estruturais e de execução |
| `consulta_atas_e_documentos_pncp_legado.ipynb` | Conteúdo muito semelhante ao notebook anterior, com variação de URL/parâmetros e saídas | Forte sobreposição; não representa uma solução independente |
| `exploracao_atas_pncp_legado.ipynb` | 58 células, sendo 40 de código; exploração mais extensa de consulta, filtros, paginação, documentos e dados de unidade/órgão | Principal fonte de conhecimento histórico; requer revisão e reconstrução |

### Observação sobre a integridade dos arquivos

Os dois notebooks menores apresentam uma string de configuração de chave com aspas internas sem escape no JSON do arquivo. A leitura JSON convencional falha nesse ponto. Para fins de auditoria, foi possível recuperar o conteúdo das células após corrigir a representação apenas em memória; os arquivos do repositório não foram alterados.

O notebook maior foi lido pelo objeto Git (blob) e teve suas células inspecionadas. Não foi executado.

## 3. O que os notebooks efetivamente respondem

### 3.1. Listagem de atas

O notebook maior registra consultas à rota:

`https://pncp.gov.br/api/consulta/v1/atas`

Com parâmetros observados nos exemplos:
- `dataInicial`
- `dataFinal`
- `pagina`

O código lê a resposta usando as chaves `data` e `totalPaginas`. Isso é evidência de como uma resposta era consumida naquele experimento, não garantia de que o contrato atual permaneça idêntico.

**Resposta que o material permite dar:** há evidência concreta de que a listagem de atas foi consultada pela API de Consulta e de que o retorno foi tratado como um objeto paginado, contendo uma coleção de registros e informação de total de páginas.

### 3.2. Campos que foram usados

Os notebooks tentaram extrair os seguintes campos:
- `dataPublicacaoPncp`
- `numeroControlePNCPAta`
- `numeroControlePNCPCompra`
- `numeroAtaRegistroPreco`
- `anoAta`
- `vigenciaInicio`
- `vigenciaFim`
- `usuario`
- `objetoContratacao`
- `codigoUnidadeOrgao`
- `nomeOrgao`
- `nomeUnidadeOrgao`

O notebook maior também explora informações de UF, Poder e Esfera, além de consultar dados de unidade/órgão e o campo `linkSistemaOrigem) em exemplos pontuais.

**Limite:** esses nomes são campos usados no código antigo. Devem ser confrontados com o schema atual e com respostas reais antes de compor o modelo de dados do novo sistema.

### 3.3. Documentos das atas

Os notebooks tentam derivar CNPJ, ano da compra, sequencial da compra e sequencial da ata a partir de `numeroControlePNCPAta`, e então consultar uma rota antiga de arquivos da ata, assumindo que a resposta seja uma lista e que o primeiro elemento contenha `url`.

Isso é uma pista útil para a investigação dos documentos, mas não prova que a decomposição por posições fixas seja segura para todos os identificadores nem que o formato de resposta seja sempre uma lista não vazia.

### 3.4. Filtros e usos exploratórios

Há filtros por termos como “LIMPEZA”, “OUTSOURCING”, “AR-CONDICIONADO”, “Passagens” e “Vigilância”. Isso mostra um uso exploratório para localizar atas por objeto e apoiar análises temáticas. Não demonstra que o notebook tenha implementado um mecanismo genérico de pesquisa ou monitoramento.

## 4. Problemas técnicos identificados

1. **Parâmetros históricos fixos:** datas entre 2024 e 2025 e números de página como 429, 432, 459, 540 e 745 estão codificados. Não podem ser usados como parâmetros atuais.
2. **URL alterada dentro do laço:** em trechos, o código acrescenta `&pagina=...` repetidamente à mesma variável `url`. A partir da segunda iteração, a URL pode acumular parâmetros de página, causando consulta incorreta.
3. **Paginação frágil:** há laços descendentes com limites fixos e ausência de validação robusta do status HTTP, do JSON, da quantidade retornada e do avanço da página.
4. **Acumulação inconsistente:** há trechos que reinicializam `df_compilado` dentro do laço e outros que concatenam o DataFrame consigo mesmo, o que não equivale a incorporar uma nova página da API.
5. **Dependência de campos obrigatórios:** extrações com `x["campo"]` falham se a propriedade estiver ausente ou nula.
6. **Documentos:** o código presume que a lista de arquivos tenha pelo menos um item e acessa diretamente `temp[0]['url']`.
7. **Identificadores por fatias:** CNPJ e sequenciais são extraídos com posições fixas de uma string. Essa lógica precisa ser validada contra o padrão oficial e casos reais antes de ser reutilizada.
8. **Mistura de assuntos:** existem instruções, links e exemplos do antigo Portal da Transparência misturados com consultas PNCP.
9. **Código exploratório repetido:** diversas células repetem blocos de coleta com pequenas alterações manuais, dificultando saber qual versão é a correta.
10. **Saídas antigas:** resultados gravados no notebook documentam execuções passadas; não representam a situação atual da API nem devem ser tratados como dados atualizados.

## 5. Alerta de segurança — credencial no notebook

Foi encontrada uma credencial literal de API do Portal da Transparência no notebook `exploracao_atas_pncp_legado.ipynb`. O valor não é reproduzido neste relatório.

A credencial deve ser considerada exposta:
1. Revogar ou rotacionar a chave no serviço que a emitiu, se ainda estiver ativa.
2. Remover a chave do conteúdo atual do notebook e substituir por configuração local ou variável de ambiente.
3. Verificar o histórico Git, pois apagar o valor apenas na versão atual não o remove dos commits anteriores.
4. Não reutilizar essa chave para chamadas ao PNCP. O experimento do PNCP não demonstra necessidade dessa credencial para a rota de consulta pública utilizada.

Não inserir chaves, tokens ou senhas em notebooks, células de saída, commits, relatórios ou capturas de tela.

## 6. O que pode ser reaproveitado

- A identificação da rota de consulta de atas `/api/consulta/v1/atas` como ponto de partida para verificar o contrato atual.
- A ideia de tratar o retorno como páginas e converter registros em uma estrutura tabular.
- A lista de campos históricos como checklist para comparar com o schema atual.
- A pista de que a consulta de documentos da ata é uma etapa separada da listagem.
- Os filtros temáticos como exemplos de requisitos de pesquisa que poderão ser implementados no portal, após validação.

## 7. O que não deve ser reaproveitado diretamente

- URLs completas com datas e páginas antigas.
- Loops de paginação existentes.
- Extração de identificadores por posições fixas sem validação.
- Suposição de que todo registro tenha todos os campos.
- Suposição de que a primeira resposta de documentos sempre exista.
- Credenciais gravadas nos arquivos.
- DataFrames montados por listas paralelas e transposição, sem validação de comprimento e tipos.

## 8. Próxima implementação recomendada

1. Consultar o Swagger oficial atual e confirmar parâmetros, paginação, limites e schemas do endpoint de atas.
2. Fazer uma chamada controlada para uma página pequena, sem credenciais desnecessárias, e guardar uma amostra sanitizada da resposta.
3. Comparar os campos atuais com a lista histórica acima.
4. Implementar um cliente HTTP isolado, com timeout, tratamento de status, validação de JSON e parâmetros passados separadamente (sem concatenar strings de URL).
5. Implementar paginação baseada em metadados retornados pela API, sem números de página codificados.
6. Converter cada página diretamente em registros, validar os campos e acumular resultados sem reinicializar o conjunto a cada iteração.
7. Testar duplicidades e estabilidade dos identificadores.
8. Investigar separadamente os endpoints atuais de atas por compra, arquivos e histórico.
9. Só depois iniciar a carga histórica e o agendamento semanal.

## 9. Parecer final

**Os notebooks trazem respostas úteis sobre a abordagem e sobre experimentos anteriores, mas não fornecem uma solução pronta.** O notebook `exploracao_atas_pncp_legado.ipynb` é o mais valioso para recuperar conhecimento. Os dois notebooks menores são muito semelhantes e devem ser tratados como versões redundantes até que uma comparação integral demonstre diferenças relevantes.

A principal conclusão arquitetural é reforçada: primeiro validar a listagem e seus schemas atuais; depois implementar paginação robusta; por fim, enriquecer os registros com documentos e informações complementares em chamadas separadas.
