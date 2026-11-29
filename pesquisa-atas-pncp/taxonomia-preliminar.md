# Taxonomia preliminar de objetos — PNCP

**Versão:** 0.2  
**Data:** 29/11/2026  
**Estado:** matriz de trabalho — ainda não é classificação definitiva.

## 1. Base e cautelas

A matriz foi construída a partir de exemplos efetivamente encontrados no arquivo `dados/catalogo_objetos.json`, cuja metainformação registra **5.763 atas analisadas e 1.963 descrições distintas**. O catálogo agrupa somente descrições cujo texto original é exatamente igual.

O arquivo `diagnostico_objetos.json` localizado entre os anexos apresenta metadados de uma execução anterior (7.112 atas e 2.336 descrições). Portanto, seus quantitativos não devem ser combinados com os do catálogo atual nem usados como frequência vigente.

As classificações abaixo são propostas iniciais derivadas dos exemplos visíveis no catálogo. Não representam classificação em massa das 1.963 descrições. A quantidade de atas indicada é a quantidade associada àquela descrição exata, não o total da categoria.

## 2. Regras aprovadas

1. Cada classificação específica pertence a uma única família principal.
2. Uma ata pode se relacionar a várias classificações quando contiver objetos distintos identificáveis.
3. Finalidade e local de uso são atributos contextuais; não criam cópias da classificação.
4. Descrições genéricas ou insuficientes ficam pendentes.
5. Preservar integralmente o texto original do PNCP.
6. Não transformar contexto institucional (hospital, escola, laboratório, quartel etc.) em classificação do objeto.
7. Natureza da contratação (aquisição, serviço, locação, comodato etc.) é dimensão separada.

## 3. Matriz preliminar

| Família | Classificação específica proposta | Evidência textual observada no catálogo | Tratamento inicial |
|---|---|---|---|
| F01 — Informática e tecnologia | Computadores | “computadores de alto desempenho” | Classificável quando explícito |
| F01 — Informática e tecnologia | Impressoras | “04 impressoras coloridas” | Classificável quando explícito |
| F01 — Informática e tecnologia | Cabos e conectividade de rede | “cabos de rede” | Classificável quando explícito |
| F01 — Informática e tecnologia | Licenças de software | Licenças Adobe Acrobat, Creative Cloud e Autodesk | Classificável; registrar software como característica |
| F01 — Informática e tecnologia | Serviços/plataformas digitais licenciadas | Licenças Flickr, Freepik e plataforma digital de apoio pedagógico | Distinguir licença de software de serviço digital quando a descrição permitir |
| F02 — Máquinas, equipamentos e ferramentas | Equipamentos de refrigeração | “aparelhos de ar condicionado”, “geladeiras”, “congeladores” | Classificável; separar climatização de refrigeração doméstica se necessário |
| F02 — Máquinas, equipamentos e ferramentas | Equipamentos de cozinha e processamento | “máquina de café expresso”, equipamentos de processamento de alimentos | Classificável quando o equipamento estiver identificado |
| F02 — Máquinas, equipamentos e ferramentas | Ferramentas | “ferramentas” e “ferramentas elétricas” | Classificável; tipo específico quando informado |
| F02 — Máquinas, equipamentos e ferramentas | Equipamentos de movimentação de carga | “empilhadeiras” | Classificável quando explícito |
| F03 — Veículos e transporte | Peças e componentes de veículos/equipamentos móveis | “filtros destinados aos equipamentos dos navios” | Pendente até identificar o componente e sua aplicação com precisão |
| F04 — Mobiliário e utensílios | Mobiliário de escritório e institucional | “mobiliário para gabinete”, “cadeiras de escritório” | Classificável |
| F04 — Mobiliário e utensílios | Mobiliário escolar | “mobiliário escolar” | Classificável; escola é finalidade/contexto |
| F04 — Mobiliário e utensílios | Utensílios de copa e cozinha | Garfos, facas, colheres, pratos, cestos e utensílios correlatos | Classificável |
| F04 — Mobiliário e utensílios | Purificadores e bebedouros | “purificadores de água”, “bebedouros” | Classificável; não confundir com instalação, que é natureza/serviço separado |
| F05 — Materiais de expediente e consumo | Material de expediente | “material de expediente” | Classificável; itens individuais quando descritos |
| F05 — Materiais de expediente e consumo | Materiais gráficos e personalizados | “materiais gráficos e personalizados”, brindes e itens gráficos | Classificável; comunicação institucional pode ser finalidade |
| F05 — Materiais de expediente e consumo | Embalagens e descartáveis | “embalagem”, “materiais descartáveis” | Classificável quando o tipo estiver claro |
| F06 — Limpeza e conservação | Materiais de limpeza e higiene | “materiais de limpeza e higiene” | Classificável; produtos específicos quando disponíveis |
| F07 — Construção e infraestrutura | Materiais de construção civil | “materiais de construção, marcenaria, alvenaria e pintura” | Classificável em subtipos quando discriminados |
| F07 — Construção e infraestrutura | Materiais elétricos | “material elétrico” | Classificável |
| F07 — Construção e infraestrutura | Materiais hidráulicos | “materiais hidráulicos” | Classificável |
| F07 — Construção e infraestrutura | Divisórias e componentes de ambientes | “confecção, instalação e fornecimento de divisórias” | Classificável; instalação é dimensão de serviço |
| F08 — Laboratórios e ciência | Vidrarias e consumíveis laboratoriais | “vidrarias e demais insumos de consumo” | Classificável quando identificados |
| F08 — Laboratórios e ciência | Equipamentos de laboratório | “equipamentos de laboratório, incluindo instalação e calibração” | Classificável; instalação/calibração como serviços associados |
| F08 — Laboratórios e ciência | Reagentes e insumos laboratoriais | “reagentes”, “insumos laboratoriais” | Classificável se a descrição identificar esse uso; insumos sem especificação ficam pendentes |
| F09 — Agropecuária | Máquinas e implementos agrícolas | Trator agrícola, roçadeiras hidráulicas e pá carregadeira | Classificável por equipamento |
| F09 — Agropecuária | Insumos agrícolas | Fertilizantes e sementes forrageiras | Classificável quando explicitamente descritos |
| F10 — Comunicação e audiovisual | Equipamentos e materiais audiovisuais | Ferramentas de edição de vídeo, imagem e conteúdo audiovisual | Classificar conforme o objeto concreto; “itens de comunicação” isolado fica pendente |
| F11 — Segurança e proteção | Equipamentos de proteção individual | “equipamentos de proteção individual” | Classificável quando o item for identificado |
| F11 — Segurança e proteção | Equipamentos de detecção e controle de acesso | “pórticos detectores de metais e detectores portáteis” | Classificável quando explícito |
| F12 — Saúde e uso assistencial | Materiais assistenciais remanescentes no escopo | Materiais descritos para endoscopia e outros usos assistenciais | Aplicar somente após conferir os filtros de escopo aprovados; não reintroduzir atas excluídas |
| F13 — Serviços especializados | Agenciamento de passagens | “agenciamento de passagens” | Classificável como serviço |
| F13 — Serviços especializados | Apoio técnico-administrativo | “apoio técnico administrativo na gestão de contratos” | Classificável como serviço |
| F14 — Outros e pendentes | Materiais permanentes sem especificação | “materiais permanentes” sem lista dos bens | Pendente |
| F14 — Outros e pendentes | Equipamentos diversos | “equipamentos diversos” sem identificação | Pendente |
| F14 — Outros e pendentes | Materiais e insumos para oficinas | “materiais e insumos para oficinas” sem discriminação | Pendente até examinar itens |
| F14 — Outros e pendentes | Atendimento a unidades sem objeto descrito | “para atendimento das demandas das unidades” | Pendente; não identifica objeto |

## 4. Descrições compostas: regra de decomposição

Quando a descrição enumera objetos identificáveis, criar um vínculo por classificação específica. Exemplos observados:

- A descrição de impressoras e computadores deve gerar dois vínculos: **Impressoras** e **Computadores**.
- A descrição com materiais de limpeza, material de expediente, totem carregador e máquina de café deve gerar vínculos separados para cada objeto identificável.
- A descrição com mobiliário, equipamentos e utensílios de cozinha deve ser decomposta conforme os itens efetivamente identificados; “equipamentos” sem especificação não autoriza inventar subtipos.
- A descrição de licenças Adobe, Acrobat e Autodesk pode gerar classificações de licença de software, com os produtos registrados como atributos.

Não decompor uma descrição apenas porque ela cita setores, unidades, locais de entrega ou finalidades.

## 5. Fila inicial de pendências

Priorizar revisão documental (termo de referência/itens da ata) para:

1. “Materiais e insumos para oficinas”.
2. “Material permanente” sem discriminação.
3. “Equipamentos diversos”.
4. “Materiais e equipamentos diversos”.
5. “Insumos laboratoriais e hospitalares” sem relação de itens.
6. “Materiais para atendimento das demandas das unidades” sem objeto identificado.

O texto genérico permanece pendente até que outra fonte vinculada à própria contratação permita identificar os itens. A consulta ao documento complementar deve preservar a rastreabilidade da evidência.

## 6. Próxima etapa operacional

1. Revisar esta matriz e ajustar nomes/limites das famílias.
2. Expandir a matriz com as descrições mais frequentes do catálogo atual, sem usar as frequências do diagnóstico antigo.
3. Definir identificadores estáveis para famílias e classificações.
4. Criar arquivo de taxonomia separado do catálogo original.
5. Só então iniciar a atribuição assistida de classificações e vínculos às atas, com estado e nível de confiança.

**Importante:** esta matriz é uma proposta de trabalho. Nenhuma classificação foi aplicada em massa e nenhuma descrição original foi alterada.


## 7. Revisão das famílias após ampliação da amostra do catálogo

A consulta a exemplos adicionais do catálogo atual mostrou objetos que não estavam adequadamente representados na primeira proposta. A estrutura fica ajustada da seguinte forma para a próxima validação:

| Código | Família proposta | Limite e exemplos observados |
|---|---|---|
| F01 | Informática e tecnologia | Computadores, impressoras, periféricos, material de consumo de informática, rede, no-breaks e licenças de software. |
| F02 | Máquinas, equipamentos e ferramentas | Máquinas de uso geral, equipamentos de cozinha, refrigeração, climatização, ferramentas, empilhadeiras e equipamentos operacionais. Equipamento agrícola identificado permanece em F09. |
| F03 | Veículos, transporte e componentes | Veículos, peças e componentes veiculares ou navais quando identificados. Não classificar aqui equipamentos apenas porque são usados em navios. |
| F04 | Mobiliário e utensílios | Mobiliário de escritório/escolar/institucional, utensílios de copa e cozinha, estantes, armários, mesas e cadeiras. |
| F05 | Materiais de expediente e consumo | Papelaria, expediente, impressos, embalagens, acondicionamento e materiais de consumo sem família técnica mais específica. |
| F06 | Limpeza e conservação | Materiais, produtos e equipamentos cuja função principal seja limpeza ou higienização. |
| F07 | Construção e infraestrutura | Materiais de alvenaria, pintura, marcenaria, carpintaria, materiais elétricos e hidráulicos, divisórias e componentes de instalações. |
| F08 | Laboratórios e ciência | Equipamentos científicos, vidrarias, reagentes e consumíveis de laboratório, desde que não sejam objetos de saúde humana/veterinária abrangidos pelos filtros. |
| F09 | Agropecuária e recursos naturais | Máquinas e implementos agrícolas, sementes, fertilizantes, insumos agropecuários e alimentação animal mantida no escopo. |
| F10 | Comunicação, audiovisual e produção gráfica | Microfones, caixas de som, intercomunicadores, equipamentos audiovisuais, materiais gráficos e itens de comunicação quando identificados. |
| F11 | Segurança e proteção | EPI, alarmes, detectores de metais, CFTV, controle de acesso e equipamentos de busca e salvamento, conforme o objeto concreto. |
| F12 | **Não adotada nesta versão** | A família genérica “Saúde e uso assistencial” foi retirada da proposta. O filtro aprovado exclui objetos de saúde humana, odontologia e saúde veterinária. Eventual registro residual não autoriza reintrodução automática; deve ser avaliado conforme as regras de escopo. |
| F13 | Serviços especializados | Agenciamento de passagens, apoio técnico-administrativo e outros serviços identificáveis. Serviço é classificado pela atividade contratada, não pelo órgão usuário. |
| F14 | Outros e pendentes | Descrições genéricas, insuficientes ou ainda sem família adequada. Não é uma categoria definitiva para esconder dúvidas: manter motivo da pendência. |
| F15 | Vestuário, uniformes e artigos têxteis | Uniformes, artigos de cama, mesa e banho e outros têxteis, quando identificados. |
| F16 | Esporte, lazer e acampamento | Materiais esportivos e materiais de acampamento identificáveis. Não presumir que “materiais de campanha” sejam artigos de acampamento sem evidência. |
| F17 | Acervo bibliográfico e materiais educacionais | Livros, acervo bibliográfico e materiais didáticos identificáveis. Licenças de plataformas educacionais continuam em F01 quando o objeto for licença/software. |

### 7.1. Exemplos adicionais que sustentam a revisão

Foram localizadas no catálogo descrições como “materiais esportivos”; “materiais de acampamento”; “artigos de cama, mesa e banho”; “uniformes”; “aquisição de acervo bibliográfico”; “caixas de som e intercomunicadores”; “microfones sem fio e caixas de som amplificadas”; além de descrições de materiais de expediente, no-breaks, equipamentos de climatização e refrigeração, controle de acesso biométrico e CFTV, materiais elétricos e hidráulicos. A existência desses exemplos justifica contemplar as famílias, mas não significa que todos os itens do catálogo já tenham sido classificados.

### 7.2. Limites entre famílias

- Classificar pelo objeto concreto, não pelo setor ou instituição destinatária.
- A finalidade escolar, militar, hospitalar, laboratorial ou administrativa é atributo contextual, não família por si só.
- Materiais gráficos e equipamentos audiovisuais ficam em F10 quando sua função principal for comunicação/produção gráfica; papelaria comum permanece em F05.
- Materiais de informática permanecem em F01, ainda que sejam descritos como material de consumo.
- Componentes elétricos e hidráulicos de instalações prediais ficam em F07; componentes eletrônicos de informática ficam em F01 quando identificáveis.
- A natureza “serviço”, “instalação”, “calibração”, “comodato” ou “licenciamento” deve ser registrada em dimensão própria, sem substituir a classificação do objeto.
- Descrições com múltiplos objetos identificáveis geram múltiplos vínculos; itens vagos dentro de uma descrição composta permanecem pendentes individualmente quando não puderem ser identificados.

**Estado da revisão:** famílias F01–F11 e F13–F17 propostas para validação; F12 não adotada nesta versão. A estrutura ainda não deve ser aplicada em massa.
