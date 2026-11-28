# Proteção de credenciais — notebooks legados PNCP

## Objetivo

Este guia explica como usar, sem gravar no código, a credencial antiga do Portal da Transparência que alguns notebooks legados esperam no cabeçalho HTTP.

**Importante:** a API pública de consulta do PNCP não deve depender dessa credencial do Portal da Transparência. Não configure esta chave para o coletor novo do PNCP, salvo se uma operação específica e documentada realmente a exigir.

## Execução local (Jupyter / Colab)

1. Abra o notebook `exploracao_atas_pncp_legado.ipynb`.
2. Execute a célula de configuração da credencial.
3. Se a variável de ambiente não estiver definida, o notebook solicitará a chave com entrada oculta.
4. Cole a chave no campo de entrada oculto e confirme.
5. Não execute `print(minha_chave)`, `print(chave)` nem grave a variável em arquivos ou saídas do notebook.

A célula também aceita a variável de ambiente `PORTAL_TRANSPARENCIA_API_KEY`.

## GitHub Actions (quando houver workflow que execute este notebook)

No repositório `ricardofelippe/Mapa`:

1. Abra **Settings**.
2. Em **Security**, abra **Secrets and variables → Actions**.
3. Na aba **Secrets**, selecione **New repository secret**.
4. Em **Name**, informe exatamente `PORTAL_TRANSPARENCIA_API_KEY`.
5. Em **Secret**, cole a chave diretamente no GitHub.
6. Selecione **Add secret**.

No workflow que efetivamente precisar da credencial, disponibilize-a somente para o passo necessário:

```yaml
- name: Executar rotina legada
  run: python caminho/do_script.py
  env:
    PORTAL_TRANSPARENCIA_API_KEY: ${{ secrets.PORTAL_TRANSPARENCIA_API_KEY }}
```

Não existe ainda, por esta alteração, um workflow de execução deste notebook. O trecho acima é um modelo para uso futuro; não adicione um workflow sem antes definir e testar o processo.

## Regras obrigatórias

- Nunca colocar a chave em arquivos `.py`, `.ipynb`, `.json`, `.yaml`, `.yml`, `.md` ou no histórico Git.
- Nunca enviar a chave por chat, e-mail, captura de tela ou issue.
- Nunca imprimir a chave em logs.
- Não usar a chave antiga se já foi exposta; revogue-a/rotacione-a no serviço emissor.
- O arquivo `.env` e arquivos de ambiente locais estão ignorados pelo `.gitignore`.
- Secrets do GitHub ficam disponíveis somente aos workflows que os referenciam explicitamente. Evite disponibilizá-los em jobs ou etapas que não precisam deles.

## Estado desta alteração

- Notebook legado alterado para ler a variável de ambiente e, localmente, solicitar a chave com entrada oculta.
- `.gitignore` atualizado para ignorar `.env` e arquivos temporários Python.
- A credencial anteriormente gravada foi removida da versão atual do notebook.
- **Pendente:** revogar/rotacionar a credencial exposta e avaliar a limpeza do histórico Git. A remoção da versão atual não apaga cópias presentes em commits antigos.
