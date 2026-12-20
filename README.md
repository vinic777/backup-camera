# Backup da câmera

Scripts em Python para fazer backup dos vídeos do cartão SD de uma câmera (`D:\DCIM\VIDEO`) para uma pasta no PC/OneDrive, conferindo cada cópia byte a byte (SHA-256).

Não precisam de bibliotecas extras. O `camera_backup.py` instala sozinho o `openpyxl`, só para gerar a planilha Excel.

## Scripts (em ordem de evolução)

| Script | O que faz |
|---|---|
| `comparar_backup.py` | Compara o cartão com o backup e lista o que falta, o que está diferente e o que existe só no backup. Gera um CSV e pode copiar o que falta (`--copiar`). |
| `backup_camera.py` | Copia o que falta, confirma cada cópia (SHA-256) e gera um relatório CSV. Mostra a porcentagem. Reconhece vídeos renomeados pela parte final do nome (`AAAAMMDD_HHMMSS_NNNN.ext`). |
| `renomeados_cartao.py` | Acerta os nomes das cópias: dá às cópias o nome que o vídeo tem no cartão ou tira o prefixo `NOR_2026VIN_202611_`. Também separa as cópias duplicadas. |
| `camera_backup.py` | **Versão mais completa, em 2 etapas.** Etapa 1: copiar, conferir e gerar uma planilha Excel, mostrando % do total, velocidade e tempo restante. Etapa 2, depois de conferir: tirar do cartão só o que foi confirmado. |

## Uso rápido (Windows)

```
py camera_backup.py            # abre o menu
py camera_backup.py copiar     # etapa 1
py camera_backup.py mover      # etapa 2 (pede para digitar SIM)
```

Os caminhos ficam na seção **CONFIGURAÇÃO**, no começo de cada script. Por padrão:

- cartão: `D:\DCIM` (ou `D:\DCIM\VIDEO` no `camera_backup.py`)
- backup: `OneDrive\Pictures\Camera imports`, dentro da pasta do usuário que estiver usando o Windows (o `camera_backup.py` copia para a subpasta `Backup camera`)

Se o cartão tiver outra letra ou o backup ficar em outro lugar, troque os caminhos na CONFIGURAÇÃO ou use `--origem` e `--destino`/`--backup`. Os outros scripts aceitam `--help`.

## Segurança

- Nenhum script sobrescreve arquivos no backup.
- Só o `camera_backup.py mover` apaga arquivos do cartão, e só depois de conferir e de você confirmar.
