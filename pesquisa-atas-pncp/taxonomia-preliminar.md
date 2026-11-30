# Taxonomia preliminar de objetos — PNCP

**Versão:** 0.5  
**Data:** 30/11/2026  
**Estado:** esboço inicial para evolução incremental — não é classificação definitiva.

## 1. Objetivo desta versão

Organizar uma primeira visão da taxonomia usando:
- a estrutura já existente de 16 famílias e 38 classificações candidatas;
- a análise dos 136.986 itens de 1.977 contratações;
- os grupos de maior ocorrência e as pendências mais frequentes do esboço analítico.

Esta versão é intencionalmente simples. Serve como mapa de trabalho para testar a organização e orientar melhorias. Não pretende cobrir todos os objetos nem resolver agora todos os limites entre categorias.

## 2. Princípios que permanecem

1. Cada classificação específica pertence a uma única família.
2. Uma ata pode ter mais de uma classificação quando houver objetos distintos identificáveis.
3. A descrição original do PNCP deve ser preservada.
4. Natureza da contratação (fornecimento, serviço, locação, obra etc.) é dimensão separada da classificação do objeto.
5. Finalidade e aplicação são informações contextuais, não categorias duplicadas.
6. Sugestões automáticas permanecem pendentes até validação.
7. Descrições genéricas ou ambíguas não recebem classificação forçada.
8. O filtro de escopo já aprovado permanece válido: não reintroduzir objetos de saúde humana, odontologia ou saúde veterinária.

## 3. Esboço de famílias

| Código | Família de trabalho | Escopo resumido |
|---|---|---|
| F01 | Informática e tecnologia | Computadores, impressão, periféricos, redes, software e serviços digitais. |
| F02 | Máquinas, equipamentos e ferramentas | Equipamentos de uso geral, cozinha, refrigeração, climatização e ferramentas. |
| F03 | Veículos, transporte e componentes | Veículos, pneus, peças e componentes de transporte. |
| F04 | Mobiliário e utensílios | Móveis, utensílios de copa e cozinha e itens de uso institucional. |
| F05 | Expediente, papelaria e consumo | Papelaria, expediente, embalagens e materiais de consumo geral. |
| F06 | Limpeza e conservação | Produtos, utensílios e equipamentos de limpeza. |
| F07 | Construção e infraestrutura | Materiais de construção, instalações elétricas, hidráulicas e prediais. |
| F08 | Laboratórios e ciência | Equipamentos, vidrarias e insumos científicos, respeitadas as regras de escopo. |
| F09 | Agropecuária e recursos naturais | Insumos agrícolas, máquinas, implementos e alimentação animal. |
| F10 | Comunicação, audiovisual e produção gráfica | Materiais gráficos, comunicação visual e equipamentos de áudio e vídeo. |
| F11 | Segurança e proteção | Equipamentos de proteção, segurança patrimonial, detecção e controle de acesso. |
| F13 | Serviços especializados | Serviços profissionais, técnicos, administrativos e de agenciamento ainda não separados. |
| F14 | Outros e pendentes | Área temporária para objetos ainda não identificados ou sem enquadramento seguro. |
| F15 | Vestuário e artigos têxteis | Uniformes, tecidos e artigos de cama, mesa e banho. |
| F16 | Esporte, lazer e acampamento | Materiais esportivos, recreativos e de acampamento. |
| F17 | Acervo bibliográfico e materiais educacionais | Livros, acervos e materiais didáticos identificáveis. |
| — | Grupos transversais de natureza/operação | Engenharia/obras, manutenção técnica e locação são grupos para organizar a natureza da contratação; não são famílias de objetos. |

**Observação:** a taxonomia mantém 16 famílias de objetos. Engenharia/obras, manutenção técnica e locação deixam de ser tratadas como famílias: são grupos transversais para identificar a natureza/operação da contratação. F12 permanece não adotada.

## 4. Classificações específicas: ponto de partida

As 38 classificações C000001–C000038 já existentes permanecem como primeira versão do catálogo específico. Não vamos renomear, excluir ou redistribuir seus identificadores nesta etapa.

Ajustes de limite que merecem atenção na próxima revisão:

- **Refrigeração e climatização (C000009):** classificar o equipamento como bem; peças e acessórios permanecem vinculados ao equipamento quando identificáveis; instalação, limpeza técnica e manutenção são serviços associados; locação é natureza própria.
- **Veículos e máquinas autopropelidas (C000011):** classificar o veículo/máquina como bem; peças e componentes ficam em C000012; manutenção é serviço associado; locação é natureza própria.
- **Equipamentos de cozinha e refeitório (C000016):** classificar somente equipamentos; manutenção preventiva/corretiva, mesmo com fornecimento de peças e mão de obra, é serviço associado e não deve ser sugerida como equipamento.
- **Têxteis:** revisar itens que parecem pertencer a outras famílias, como toalhas de papel.
- **Construção:** evitar associações por palavra isolada quando o material tiver outra finalidade, como cimento odontológico.
- **Laboratórios:** verificar cuidadosamente reagentes e materiais que possam estar relacionados a diagnóstico clínico, respeitando o filtro de escopo.

## 5. O que a análise dos itens indica

A base analisada contém 136.986 itens:
- 25.670 com sugestão de classificação (18,74%);
- 111.316 pendentes (81,26%);
- 25.700 descrições pendentes distintas.

Os grupos mais expressivos entre as sugestões incluem refrigeração/climatização, materiais hidráulicos, pintura/acabamento, materiais elétricos, veículos e mobiliário.

Entre as pendências recorrentes aparecem serviços de engenharia, manutenção/reforma predial, locação de bens, ferramentas e materiais de consumo. Isso justifica testar F18, F19 e F20 antes de ampliar indiscriminadamente as regras automáticas.

Os números são um retrato da execução analisada, não uma medida de qualidade final da taxonomia. Sugestão automática não equivale a classificação validada.

## 6. Dimensões que não devem ser misturadas

Para cada item ou vínculo, manter separadas:

- **Objeto/classificação:** o que está sendo contratado.
- **Natureza:** aquisição/fornecimento, serviço, locação, obra ou outra natureza comprovada.
- **Finalidade/aplicação:** onde ou para que será utilizado, quando informado.
- **Características:** atributos objetivos, como capacidade, material, dimensão ou modelo.
- **Vínculo:** relação rastreável entre item, contratação e ata.

Exemplo simples: um aparelho de ar-condicionado é classificado como equipamento de climatização; a instalação ou manutenção é registrada como serviço associado. A natureza não deve alterar a família do bem.

## 7. Primeiro teste de enquadramento

A tabela abaixo usa descrições recorrentes da base para testar a organização. Os enquadramentos são provisórios e servem para revelar lacunas; não representam classificação aplicada.

| Descrição encontrada | Enquadramento de trabalho | Observação |
|---|---|---|
| Serviço Engenharia | Natureza: serviço de engenharia/obra | Não é família de objeto; classificar o objeto/resultado quando a descrição permitir. |
| Manutenção / Reforma Predial | Natureza: serviço de manutenção/obra | Manter separado dos materiais empregados na execução. |
| Locação bens móveis | Natureza: locação | Registrar também o tipo de bem locado, quando identificado. |
| Manutenção de bombas e moto-bombas | Natureza: serviço de manutenção | Serviço associado ao equipamento; não classificar como material hidráulico. |
| Instalação / Manutenção — Câmara Fria | Natureza: instalação/manutenção | O equipamento permanece em refrigeração; o serviço é vínculo separado. |
| Lixa | F07 — Construção e infraestrutura (provisório) | Confirmar uso e contexto; pode exigir classificação própria de abrasivos se houver volume. |
| Fita adesiva | F05 — Expediente, papelaria e consumo (provisório) | Manter categoria abrangente até haver evidência para subdividir. |
| Parafuso | F07 — Construção e infraestrutura (provisório) | A aplicação pode variar; descrição genérica pode exigir contexto. |
| Sofá | F04 — Mobiliário e utensílios | Enquadramento direto como mobiliário. |
| Módulo Habitacional | Pendente | Pode envolver estrutura, fornecimento, locação ou instalação; não forçar enquadramento sem descrição completa. |
| Cateter periférico / Seringa | Fora do escopo aprovado | Itens de saúde humana não devem ser reintroduzidos na classificação; avaliar exclusão no nível do item. |

### Resultado do teste inicial

- Engenharia/obras, manutenção técnica e locação são dimensões transversais úteis, mas não novas famílias de objetos.
- A natureza da contratação precisa permanecer separada da classificação do bem ou serviço.
- Materiais genéricos como lixa e parafuso podem exigir contexto; não convém criar subclasses apenas pela frequência.
- Itens de saúde exigem aplicação explícita do filtro também no nível do item.
- Módulos habitacionais e outros objetos compostos devem permanecer pendentes até haver informação suficiente.

## 8. Próxima evolução

A evolução será feita em pequenos ciclos:

1. Consolidar a dimensão de natureza da contratação (aquisição/fornecimento, serviço, locação, obra e outras modalidades comprovadas).
2. Ajustar os limites das classificações existentes que misturam bens e serviços.
3. Incorporar novas classificações apenas quando houver grupo recorrente e escopo compreensível.
4. Revisar as sugestões automáticas por amostras e grupos, sem aplicação em massa.
5. Evoluir o JSON operacional sem alterar dados originais nem aplicar classificações automaticamente.

## 9. Salvaguardas

- Esta matriz é um esboço de trabalho, não uma taxonomia definitiva.
- Nenhuma sugestão foi validada ou aplicada por esta revisão.
- Nenhum item, ata ou descrição original foi alterado.
- Não executar nova coleta PNCP para esta etapa.
- Não retomar correções lexicais isoladas antes de revisar a estrutura geral.

**Decisão desta versão:** adotar este esboço como base de discussão e melhoria incremental.

## 10. Revisão dos limites entre bens e serviços — versão 0.4

A revisão foi feita com base nas descrições recorrentes do esboço de 136.986 itens. O objetivo foi corrigir o escopo conceitual das classificações, não validar sugestões individuais.

| Classificação | Evidência observada | Limite consolidado |
|---|---|---|
| C000009 — Equipamentos de refrigeração e climatização | 3.823 sugestões; entre as descrições mais frequentes estão manutenção/limpeza de sistemas (1.814), aparelho de ar-condicionado (849), instalação/montagem (213) e manutenção de sistema central (190). | A classificação representa o bem/equipamento. Instalação, limpeza técnica e manutenção são serviços associados. Locação é natureza própria. Peças e acessórios podem ser vinculados ao equipamento quando identificados. |
| C000011 — Veículos e máquinas autopropelidas | 1.800 sugestões; aparecem manutenção de veículos (387), peças (266 e 122), instalação/manutenção de peças (96), locação (55 e 46) e aquisição/descrição de veículos (51, entre outros). | A classificação representa o veículo ou máquina como bem. Peças e componentes pertencem a C000012. Manutenção é serviço; locação é natureza própria. |
| C000016 — Equipamentos de cozinha e refeitório | 625 sugestões; 592 estão na descrição genérica “Manutenção de Equipamentos de Cozinha Industrial”, com outras descrições extensas da mesma natureza. | A classificação representa equipamentos de cozinha/refeitório. Manutenção preventiva/corretiva, inclusive quando inclui peças, insumos e mão de obra, é serviço associado e não deve ser enquadrada como equipamento. |

### Decisões concluídas nesta revisão

1. Manter os IDs C000009, C000011, C000012 e C000016, sem renumeração.
2. Tratar equipamento/veículo como objeto-bem; manutenção e instalação como serviços associados; locação como natureza da contratação.
3. Quando um serviço incluir fornecimento incidental de peças, classificar a contratação pela prestação principal e registrar peças como componentes associados somente se houver discriminação suficiente. Não transformar automaticamente o serviço em aquisição de equipamento.
4. Em objetos compostos, admitir mais de um vínculo apenas quando os objetos distintos estiverem identificados na descrição.
5. Não aplicar retroativamente as sugestões atuais. A concentração de serviços em C000009 e, sobretudo, C000016 demonstra que as regras de sugestão precisam ser revistas antes de qualquer reprocessamento.
6. Não criar novas classificações nesta rodada. Os casos de serviços serão tratados na dimensão de natureza e, se necessário, em classificações de serviço próprias numa etapa posterior.

**Estado:** revisão conceitual concluída para as três classificações. IDs e dados originais preservados; nenhuma classificação foi validada ou aplicada às atas.


## 11. Natureza da contratação — versão 0.1

A natureza da contratação passa a ser um catálogo transversal, independente da família e da classificação do objeto. O objetivo é identificar como a Administração obtém o objeto, sem confundir o modo de contratação com aquilo que está sendo contratado.

| ID | Natureza | Aplicação |
|---|---|---|
| N001 | Aquisição/fornecimento | Compra ou fornecimento de bens, inclusive contínuo. |
| N002 | Serviço | Atividade ou resultado prestado, incluindo instalação, manutenção, limpeza técnica e apoio. |
| N003 | Obra | Intervenção caracterizada como obra de engenharia. |
| N004 | Locação | Disponibilização onerosa e temporária de bem móvel ou imóvel. |
| N005 | Licenciamento/direito de uso | Direito de uso de software, plataforma, conteúdo ou outro ativo intangível. |
| N006 | Comodato/cessão de uso | Disponibilização gratuita ou não onerosa, quando expressamente caracterizada. |

### Regras de distinção

- **Aquisição com instalação acessória:** permanece N001 quando a prestação principal é entregar o bem.
- **Manutenção com peças incluídas:** permanece N002 quando a prestação principal é reparar ou manter.
- **Locação:** recebe N004 e também a classificação do bem locado, se identificável.
- **Obra x serviço de engenharia:** N003 exige caracterização de obra; a expressão genérica “serviço de engenharia” não basta.
- **Licenciamento x serviço digital:** licença/direito de uso é N005; desenvolvimento, suporte ou operação prestados são N002 quando constituírem a prestação principal.
- **Comodato/cessão:** usar N006 somente quando a condição não onerosa estiver expressa ou comprovada.
- **Contratação mista:** separar vínculos somente quando as prestações/objetos estiverem discriminados; não multiplicar vínculos por inferência.
- **Informação insuficiente:** deixar a natureza pendente/ausente, sem criar uma categoria genérica para forçar a classificação.

### Exemplos do conjunto já analisado

| Descrição | Natureza proposta | Tratamento do objeto |
|---|---|---|
| Manutenção de bombas e moto-bombas | N002 — Serviço | Classificar o equipamento/objeto associado apenas se identificável; não tratar como material hidráulico. |
| Instalação/manutenção de câmara fria | N002 — Serviço | Equipamento de refrigeração é contexto/objeto associado, não aquisição presumida. |
| Locação de bens móveis | N004 — Locação | Identificar o bem locado; se não houver tipo, manter objeto pendente. |
| Serviço de engenharia | N002 provisório ou pendente | Não presumir N003 sem evidência de obra. |
| Manutenção de equipamentos de cozinha industrial | N002 — Serviço | Não enquadrar em C000016 como aquisição de equipamento. |
| Aquisição de aparelho de ar-condicionado | N001 — Aquisição/fornecimento | C000009, quando o equipamento estiver identificado. |

**Decisão:** adotar N001–N006 como catálogo inicial proposto. A natureza é opcional no vínculo e não deve ser inferida quando a descrição não sustentar a escolha. Nenhum item ou ata foi reclassificado nesta etapa.
