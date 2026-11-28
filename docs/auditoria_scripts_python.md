# Auditoria inicial dos scripts Python

**Data:** 28/11/2026  
**Horário:** 19:42 (UTC−3)  
**Escopo:** dois arquivos `.py` localizados no repositório.  
**Natureza:** inspeção estática e verificação sintática. Nenhum script foi executado contra arquivos do usuário ou sistemas externos.

## Resultado executivo

| Script | Sintaxe | Funcionalidade atual | Recomendação |
|---|---|---|---|
| `automacoes/documentos_pdf/dividir_arquivo_pdf.py` | Compila | Não pronto para uso: depende de PDF externo, pasta de saída inexistente e versão compatível de PyPDF2 | Refatoração pequena e teste com PDF sintético |
| `automacoes/planejamento_contratacoes/automacao_pgc_2023_2024.py` | Compila | Não deve ser executado no estado atual: automação gráfica com efeitos em sistema administrativo, coordenadas fixas e dados históricos codificados | Reprojeto por etapas, começando por especificação e modo de simulação |

## 1. Divisor de PDF

**Arquivo:** `automacoes/documentos_pdf/dividir_arquivo_pdf.py`

### Achados

- O nome do PDF de entrada está fixado no código e o arquivo não acompanha o script no repositório.
- A pasta `Output` é presumida, mas não é criada. A gravação falha se ela não existir.
- O código usa `PdfFileReader`, `PdfFileWriter` e `numPages`, interface antiga do PyPDF2. Em versões recentes, deve-se migrar para `PdfReader` e `PdfWriter`.
- O script não verifica se o arquivo existe, se é um PDF válido, se está protegido por senha ou se contém páginas.
- Não trata exceções nem registra quais páginas foram processadas.
- Há imports não utilizados (`shutil`, `Path`, `sleep`) e fechamento manual redundante do arquivo dentro de um bloco `with`.

### Diagnóstico

A lógica central — ler cada página e gravá-la em um PDF separado — é simples e recuperável. A sintaxe foi verificada com `py_compile`, mas não houve teste funcional com PyPDF2 porque essa biblioteca não está instalada no ambiente de auditoria. Também não foi fornecido o PDF de entrada.

### Correções recomendadas

1. Tornar entrada e pasta de saída parâmetros configuráveis.
2. Criar a pasta de saída automaticamente.
3. Migrar para a API atual do PyPDF2 ou avaliar a biblioteca `pypdf` e fixar versão suportada.
4. Validar existência, leitura e integridade do PDF antes de processar.
5. Gerar nomes previsíveis e evitar sobrescrever arquivos sem confirmação.
6. Tratar erros por arquivo/página e apresentar resumo final.
7. Criar teste automatizado com PDF sintético de duas ou três páginas; confirmar quantidade, abertura e conteúdo dos PDFs gerados.

**Prioridade:** alta facilidade de recuperação; baixo risco após implementação de validações e testes locais.

## 2. Automação do PGC 2023–2024

**Arquivo:** `automacoes/planejamento_contratacoes/automacao_pgc_2023_2024.py`

### Achados

- A sintaxe Python foi verificada com `py_compile`; isso não demonstra que a automação funciona no sistema de destino.
- Há importação duplicada de `schedule`; no ambiente de auditoria, `schedule` não está instalado. O script não usa efetivamente o agendador.
- O script chama `job()` no nível global. Portanto, importar o arquivo também inicia a automação.
- A rotina usa `pyautogui` para clicar em coordenadas fixas, digitar e confirmar operações em interface gráfica. As coordenadas dependem de resolução, escala, posição da janela, estado da tela e versão do sistema.
- Há referências a exercícios de 2022 e data de 2024, indicando contexto temporal antigo que precisa ser confirmado antes de qualquer reaproveitamento.
- A lista de registros a processar e as exceções estão codificadas diretamente no arquivo.
- Há dados pessoais inseridos diretamente no código. Foram omitidos deste relatório; não os copiar para documentação, logs ou novos arquivos.
- As caixas de confirmação não verificam se a tela ou o registro esperado realmente está aberto. Uma confirmação humana não substitui validação de estado.
- Não há modo de simulação, registro estruturado de execução, recuperação segura, validação posterior do resultado ou tratamento robusto de falhas.
- A rotina pode criar/alterar registros no sistema administrativo. Por esse motivo, não foi executada.

### Diagnóstico

O arquivo é um registro de uma automação histórica, não uma solução operacional confiável para execução direta. Mesmo que as bibliotecas estejam instaladas, o comportamento depende de uma interface externa e pode produzir alterações incorretas.

### Caminho recomendado

1. **Não executar o arquivo atual.** Remover a chamada global `job()` e impedir execução automática na importação.
2. Recuperar a especificação do processo: objetivo, telas, campos, regras, registros válidos, aprovações e resultado esperado.
3. Substituir dados pessoais e listas fixas por configuração externa protegida, somente quando estritamente necessário.
4. Separar lógica de negócio da camada de interface.
5. Implementar primeiro um modo de simulação que apenas gere uma lista de ações, sem clicar ou gravar.
6. Se houver API oficial ou mecanismo de importação suportado pelo sistema, avaliar essa alternativa antes de automação por mouse.
7. Se a interface gráfica for inevitável, implementar reconhecimento/validação de tela e campos, pausas seguras, botão de interrupção, logs sem dados pessoais e confirmação do resultado após cada registro.
8. Testar em ambiente de homologação ou com registros fictícios autorizados, nunca diretamente em produção como primeiro teste.

**Prioridade:** alta para revisão, mas não para execução. Reaproveitar somente após reconstituir o processo e validar o ambiente atual.

## 3. Verificações executadas

- Inventário do repositório: encontrados dois arquivos Python.
- Compilação sintática com `python -m py_compile`: ambos passaram.
- Verificação de disponibilidade de bibliotecas no ambiente de auditoria: `PyPDF2` e `schedule` não estavam instalados; `pyautogui` e `pyperclip` estavam disponíveis.
- Não foram instaladas dependências, não foi executada automação gráfica e não houve acesso a sistemas administrativos.
- A ausência de biblioteca neste ambiente não prova que ela esteja ausente no computador do usuário.

## 4. Próxima etapa sugerida

Começar pelo divisor de PDF: refatorar, criar teste automatizado com PDF sintético e só então testar com cópia de um documento não sensível. Em paralelo, manter a automação do PGC em quarentena até recuperar e validar os requisitos do processo.

**Conclusão:** nenhum dos dois scripts deve ser classificado como plenamente funcional com as evidências atuais. O divisor de PDF é recuperável com esforço pequeno. A automação do PGC precisa de reprojeto e validação do processo antes de voltar a ser considerada.
