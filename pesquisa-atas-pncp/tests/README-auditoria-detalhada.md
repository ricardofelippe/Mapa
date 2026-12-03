# Auditoria detalhada de vínculos compra–ata

O teste automatizado correspondente está em `test_auditar_detalhadamente_vinculos.py`.

A auditoria real deve ser executada localmente a partir da pasta `pesquisa-atas-pncp`:

```powershell
python scripts/auditar_detalhadamente_vinculos.py
```

O resultado padrão é `dados/auditoria_detalhada_vinculos.json`. Esse arquivo contém identificadores de compras e atas e deve permanecer local, fora do Git e do GitHub Pages. Não encaminhar a base bruta nem o relatório a repositórios públicos.

A validação de `numeroItem` verifica presença e unicidade dentro de cada contratação. Isso não comprova, isoladamente, a associação semântica de cada item a uma ata.
