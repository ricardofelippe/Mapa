# Modelo de dados da taxonomia — PNCP

**Versão:** 1.0  
**Estado:** estrutura técnica proposta para implementação; taxonomia ainda em validação.

## 1. Objetivo

Separar o catálogo original de objetos da taxonomia criada para interpretá-lo. A taxonomia não altera os dados recebidos do PNCP. Ela acrescenta classificações rastreáveis e revisáveis.

## 2. Fontes e campos de origem

A base operacional `dados/atas_classificacao.json` contém uma lista `registros`. Os scripts atuais usam, entre outros, os campos:

- `numeroControlePNCPAta`: identificador da ata e chave para vínculo.
- `objetoContratacao`: descrição original do objeto, que deve ser preservada.

O catálogo gerado em `dados/catalogo_objetos.json` contém `objetos[]`, com:

- `objetoContratacao`: texto original exato.
- `objetoContratacaoChave`: chave normalizada para pesquisa, não substitui o original.
- `quantidadeAtas`: quantidade de atas com aquela descrição exata.

## 3. Entidades do modelo

### 3.1. Família

Agrupamento temático principal.

Campos:
- `id`: identificador estável, por exemplo `F01`.
- `nome`: nome apresentado ao usuário.
- `descricao`: escopo e limites da família.
- `status`: `proposta`, `ativa` ou `inativa`.
- `ordem`: ordem de exibição.

### 3.2. Classificação específica

Representa um tipo identificável de objeto.

Campos:
- `id`: identificador estável, por exemplo `C000001`.
- `nome`: nome canônico.
- `familiaId`: exatamente uma família principal.
- `definicao`: o que pertence e o que não pertence à classificação.
- `status`: `proposta`, `ativa` ou `inativa`.
- `sinonimos`: termos equivalentes para pesquisa; não criam novas classificações.
- `observacoes`: notas de decisão.

Uma classificação não pode pertencer a duas famílias. Se a família mudar, atualiza-se o único campo `familiaId`, preservando o histórico da decisão.

### 3.3. Vínculo de classificação

Relaciona uma ata a uma classificação específica.

Campos:
- `id`: identificador do vínculo.
- `numeroControlePNCPAta`: identificador original da ata.
- `classificacaoId`: classificação atribuída.
- `naturezaId`: natureza principal da contratação, opcional e vinculada ao catálogo `naturezasContratacao`; manter ausente quando não houver evidência suficiente.
- `descricaoOriginal`: cópia de referência do texto original recebido, sem normalização.
- `trechoEvidencia`: trecho que sustenta a classificação.
- `origem`: `manual`, `regra` ou `ia_sugerida`.
- `confianca`: `alta`, `media` ou `baixa`.
- `status`: `sugerido`, `validado` ou `rejeitado`.
- `revisadoEm`: data/hora da validação, quando houver.
- `observacao`: justificativa curta.

Uma ata pode ter vários vínculos quando sua descrição contiver objetos distintos. A mesma combinação ata + classificação não deve ser duplicada.

### 3.4. Pendência

Registra casos que não podem ser classificados com segurança.

Campos:
- `id`.
- `numeroControlePNCPAta`, quando disponível.
- `descricaoOriginal`.
- `motivo`: `generica`, `ambigua`, `mista_sem_detalhamento`, `fora_taxonomia` ou `revisao_necessaria`.
- `detalhe`.
- `status`: `aberta`, `em_revisao`, `resolvida` ou `descartada`.
- `criadaEm`, `resolvidaEm`.

Pendência não é classificação e não deve ser inserida como categoria artificial.

### 3.5. Natureza da contratação

É uma dimensão independente da família e da classificação do objeto. Cada vínculo de classificação poderá receber um campo opcional `naturezaId`, apontando para uma entrada do catálogo `naturezasContratacao` em `configuracao/taxonomia.json`.

Catálogo inicial proposto:
- **N001 — Aquisição/fornecimento:** compra ou fornecimento de bens, inclusive fornecimento contínuo.
- **N002 — Serviço:** atividade ou resultado prestado por terceiro, inclusive instalação, manutenção, limpeza técnica, apoio e serviços especializados.
- **N003 — Obra:** intervenção de engenharia que se enquadre como obra; não confundir com serviço comum ou serviço de engenharia.
- **N004 — Locação:** disponibilização onerosa e temporária de bem móvel ou imóvel.
- **N005 — Licenciamento/direito de uso:** autorização de uso de software, plataforma, conteúdo ou outro direito, quando esse for o objeto principal.
- **N006 — Comodato/cessão de uso:** disponibilização gratuita ou não onerosa de bem/direito, quando expressamente caracterizada.

A natureza deve refletir a prestação principal efetivamente descrita. O campo pode ficar sem preenchimento quando a descrição for insuficiente, ambígua ou composta sem discriminação. Não criar uma natureza artificial “outra” para forçar enquadramento.

Regras práticas:
1. Manutenção de equipamento, mesmo com peças incluídas, é normalmente serviço quando a prestação principal é reparar/manter.
2. Aquisição de equipamento com instalação acessória permanece aquisição/fornecimento; registrar instalação como componente associado somente se a fonte discriminar e o modelo permitir.
3. Locação não transforma o tipo de bem locado: registrar a classificação do bem e N004.
4. Obra exige caracterização de obra; a expressão “serviço de engenharia” isolada não basta.
5. Licença de software não deve ser confundida com aquisição de equipamento ou serviço de desenvolvimento/suporte.
6. Contratação mista só recebe mais de um vínculo/natureza quando os objetos e prestações estiverem identificados separadamente.

### 3.6. Características e finalidade

- **Características:** atributos objetivos expressos na fonte, como material, capacidade, dimensão, modelo e combustível.
- **Finalidade/aplicação:** contexto de uso, como escolar, administrativo ou laboratorial, quando expressamente informado.

Não inferir características ou finalidades ausentes.

## 4. Arquivos e responsabilidades

| Arquivo | Responsabilidade |
|---|---|
| `dados/atas_classificacao.json` | Base operacional original, local e não versionada |
| `dados/catalogo_objetos.json` | Catálogo derivado, local e não versionado |
| `configuracao/taxonomia.json` | Cadastro versionado de famílias e classificações |
| `dados/classificacoes_atas.json` | Vínculos aplicados às atas, local e não versionado |
| `dados/pendencias_classificacao.json` | Pendências de revisão, local e não versionado |

A pasta `dados/` está no `.gitignore`. Portanto, os arquivos operacionais permanecem locais e não serão enviados ao GitHub pelo GitHub Desktop. A pasta `configuracao/` fica fora dessa regra e versiona apenas a estrutura de referência, sem dados pessoais ou bases de atas.

## 5. Regras de integridade

1. IDs são estáveis e nunca reutilizados, mesmo após inativação.
2. Toda classificação ativa aponta para uma única família existente.
2-A. Toda natureza informada em um vínculo deve apontar para um ID existente em `naturezasContratacao`; a natureza pode permanecer ausente quando não for identificável.
3. Não duplicar uma combinação `numeroControlePNCPAta + classificacaoId`.
4. Não substituir nem reescrever `objetoContratacao`.
5. Texto normalizado serve para busca e comparação, nunca como evidência única.
6. Toda classificação sugerida deve guardar trecho de evidência e origem.
7. Sugestões de IA começam como `sugerido`; só passam a `validado` após revisão.
8. Confiança baixa ou descrição genérica/ambígua não gera classificação automática validada.
9. Descrição composta gera mais de um vínculo somente quando os objetos distintos estiverem identificados.
10. A inativação de família/classificação não apaga vínculos históricos.

## 6. Fluxo previsto

1. Carregar o catálogo e a base operacional.
2. Propor classificações para descrições identificáveis.
3. Gerar vínculos sugeridos, mantendo evidência.
4. Separar descrições genéricas e ambíguas em pendências.
5. Validar sugestões por lote/amostra.
6. Gravar vínculos validados e relatórios de cobertura.
7. Permitir revisão posterior sem alterar a fonte original.

## 7. O que ainda não foi executado

Este documento define o modelo lógico. Não foi executada classificação em massa, não foram criados vínculos para atas e não foi alterada a base local. A próxima implementação deve criar os arquivos de configuração e os validadores, depois testar com uma pequena amostra antes de processar toda a base.


## 8. Catálogo inicial de natureza da contratação — v0.1

O catálogo de naturezas é transversal às famílias e classificações. Não substitui a classificação do objeto e não cria novas famílias.

| ID | Natureza | Critério resumido |
|---|---|---|
| N001 | Aquisição/fornecimento | Compra ou fornecimento de bens, inclusive contínuo. |
| N002 | Serviço | Prestação de atividade ou resultado, incluindo instalação, manutenção e apoio. |
| N003 | Obra | Intervenção caracterizada como obra de engenharia. |
| N004 | Locação | Disponibilização onerosa e temporária de bem móvel ou imóvel. |
| N005 | Licenciamento/direito de uso | Autorização de uso de software, plataforma, conteúdo ou direito. |
| N006 | Comodato/cessão de uso | Disponibilização gratuita ou não onerosa, quando expressamente caracterizada. |

**Regras de aplicação:** a natureza principal acompanha a prestação predominante; fornecimento com instalação acessória continua como aquisição; manutenção com peças incluídas continua como serviço; locação mantém a classificação do bem locado; “serviço de engenharia” sem detalhamento não é automaticamente obra. Quando a evidência não permitir distinguir, deixar pendente.

**Estado:** catálogo proposto, sem aplicação aos itens ou atas. A próxima fase poderá revisar as regras de identificação e só então regenerar sugestões.