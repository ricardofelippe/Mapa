# Publicação do painel

Esta pasta contém somente o resultado final destinado ao GitHub Pages.

O arquivo `atas_priorizadas.json` é gerado localmente depois da execução bem-sucedida do pipeline:

```powershell
python scripts/publicar_resultado.py
```

Depois, revise as alterações no GitHub Desktop e faça commit/push para a branch `main`.

Não copie dados brutos, checkpoints, cadastro de órgãos, diagnósticos intermediários ou arquivos operacionais para esta pasta. Se o pipeline falhar, o script de publicação recusa a preparação de um novo resultado e o último JSON publicado permanece intacto.

O JSON é público porque o GitHub Pages é público. Publique somente os campos e dados que podem ser disponibilizados publicamente.
