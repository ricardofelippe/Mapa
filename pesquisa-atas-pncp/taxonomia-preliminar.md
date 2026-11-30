# Taxonomia preliminar de objetos — PNCP

**Versão:** 0.3  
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
| F18 | Engenharia, obras e manutenção predial | Proposta nova para serviços de engenharia, reformas e manutenção de edificações. |
| F19 | Manutenção técnica de equipamentos e sistemas | Proposta nova para manutenção, instalação e reparo de equipamentos e sistemas. |
| F20 | Locação e disponibilização de bens | Proposta nova para locação de veículos, máquinas, equipamentos e outros bens. |

**Observação:** F18–F20 são propostas de organização. Antes de incorporá-las ao arquivo operacional da taxonomia, seus limites devem ser testados com exemplos reais. F12 permanece não adotada.

## 4. Classificações específicas: ponto de partida

As 38 classificações C000001–C000038 já existentes permanecem como primeira versão do catálogo específico. Não vamos renomear, excluir ou redistribuir seus identificadores nesta etapa.

Ajustes de limite que merecem atenção na próxima revisão:

- **Refrigeração e climatização:** separar o fornecimento do equipamento dos serviços de instalação e manutenção.
- **Veículos:** distinguir aquisição de veículos, peças, manutenção e locação.
- **Equipamentos de cozinha:** distinguir equipamentos e utensílios de serviços de manutenção.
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
| Serviço Engenharia | F18 — Engenharia, obras e manutenção predial | Manter como grupo amplo inicialmente; separar especialidades depois, se necessário. |
| Manutenção / Reforma Predial | F18 — Engenharia, obras e manutenção predial | Abrange manutenção e reforma de edificações. |
| Locação bens móveis | F20 — Locação e disponibilização de bens | Natureza de locação separada da família do bem locado. |
| Manutenção de bombas e moto-bombas | F19 — Manutenção técnica de equipamentos e sistemas | Serviço associado a equipamento; não classificar como material hidráulico. |
| Instalação / Manutenção — Câmara Fria | F19 — Manutenção técnica de equipamentos e sistemas | O equipamento pode continuar em refrigeração; instalação/manutenção é serviço. |
| Lixa | F07 — Construção e infraestrutura (provisório) | Confirmar uso e contexto; pode exigir classificação própria de abrasivos se houver volume. |
| Fita adesiva | F05 — Expediente, papelaria e consumo (provisório) | Manter categoria abrangente até haver evidência para subdividir. |
| Parafuso | F07 — Construção e infraestrutura (provisório) | A aplicação pode variar; descrição genérica pode exigir contexto. |
| Sofá | F04 — Mobiliário e utensílios | Enquadramento direto como mobiliário. |
| Módulo Habitacional | Pendente | Pode envolver estrutura, fornecimento, locação ou instalação; não forçar enquadramento sem descrição completa. |
| Cateter periférico / Seringa | Fora do escopo aprovado | Itens de saúde humana não devem ser reintroduzidos na classificação; avaliar exclusão no nível do item. |

### Resultado do teste inicial

- F18, F19 e F20 parecem úteis como grupos de trabalho e justificam continuar testando sua separação.
- A natureza da contratação precisa permanecer separada da classificação do bem ou serviço.
- Materiais genéricos como lixa e parafuso podem exigir contexto; não convém criar subclasses apenas pela frequência.
- Itens de saúde exigem aplicação explícita do filtro também no nível do item.
- Módulos habitacionais e outros objetos compostos devem permanecer pendentes até haver informação suficiente.

## 8. Próxima evolução

A evolução será feita em pequenos ciclos:

1. Testar as famílias F18–F20 com as descrições recorrentes já identificadas.
2. Ajustar os limites das classificações existentes que misturam bens e serviços.
3. Incorporar novas classificações apenas quando houver grupo recorrente e escopo compreensível.
4. Revisar as sugestões automáticas por amostras e grupos, sem aplicação em massa.
5. Atualizar o arquivo JSON operacional somente depois de estabilizar os primeiros ajustes.

## 9. Salvaguardas

- Esta matriz é um esboço de trabalho, não uma taxonomia definitiva.
- Nenhuma sugestão foi validada ou aplicada por esta revisão.
- Nenhum item, ata ou descrição original foi alterado.
- Não executar nova coleta PNCP para esta etapa.
- Não retomar correções lexicais isoladas antes de revisar a estrutura geral.

**Decisão desta versão:** adotar este esboço como base de discussão e melhoria incremental.