#!/usr/bin/env python3
"""
Compara os arquivos da câmera (cartão SD / pasta de origem) com a pasta de backup.

Mostra:
  - arquivos que ainda NÃO têm backup
  - arquivos com backup, mas DIFERENTES (tamanho ou conteúdo)
  - arquivos que só existem no backup
e gera um relatório CSV.

Uso:
  python comparar_backup.py ORIGEM BACKUP [--hash] [--copiar] [--por-nome]

Exemplos (Windows):
  python comparar_backup.py E:\\DCIM D:\\Backup\\Camera
  python comparar_backup.py E:\\DCIM D:\\Backup\\Camera --hash --copiar

Opções:
  --hash      confere o conteúdo (SHA-256). Mais lento, mas garante que a cópia está íntegra.
  --copiar    copia para o backup os arquivos que estão faltando ou diferentes.
  --por-nome  compara só pelo nome do arquivo, ignorando subpastas
              (útil se o backup foi organizado em pastas diferentes da câmera).
"""
import argparse
import csv
import hashlib
import shutil
import sys
from datetime import datetime
from pathlib import Path

EXTENSOES = {
    ".jpg", ".jpeg", ".png", ".heic", ".raw", ".cr2", ".cr3", ".nef", ".arw", ".dng", ".orf", ".rw2",
    ".mp4", ".mov", ".avi", ".mts", ".m2ts", ".mkv", ".3gp", ".insv", ".lrv", ".thm", ".wav",
}


def sha256(caminho: Path, bloco: int = 1024 * 1024) -> str:
    h = hashlib.sha256()
    with open(caminho, "rb") as f:
        while chunk := f.read(bloco):
            h.update(chunk)
    return h.hexdigest()


def listar(pasta: Path, por_nome: bool, todos: bool) -> dict:
    arquivos = {}
    for p in pasta.rglob("*"):
        if not p.is_file():
            continue
        if not todos and p.suffix.lower() not in EXTENSOES:
            continue
        chave = p.name.lower() if por_nome else str(p.relative_to(pasta)).lower()
        if chave in arquivos and por_nome:
            # nome repetido em pastas diferentes: guarda todos
            arquivos.setdefault(chave + "|dup", []).append(p)
            continue
        arquivos[chave] = p
    return {k: v for k, v in arquivos.items() if not k.endswith("|dup")}


def main():
    ap = argparse.ArgumentParser(description="Compara arquivos da câmera com o backup.")
    ap.add_argument("origem", type=Path, help="pasta da câmera / cartão SD")
    ap.add_argument("backup", type=Path, help="pasta de backup")
    ap.add_argument("--hash", action="store_true", help="comparar conteúdo (SHA-256)")
    ap.add_argument("--copiar", action="store_true", help="copiar os que faltam para o backup")
    ap.add_argument("--por-nome", action="store_true", help="comparar só pelo nome do arquivo")
    ap.add_argument("--todos", action="store_true", help="incluir qualquer tipo de arquivo, não só foto/vídeo")
    ap.add_argument("--relatorio", type=Path, default=None, help="caminho do CSV (padrão: na pasta atual)")
    a = ap.parse_args()

    for pasta in (a.origem, a.backup):
        if not pasta.is_dir():
            sys.exit(f"Pasta não encontrada: {pasta}")

    print(f"Lendo origem: {a.origem}")
    origem = listar(a.origem, a.por_nome, a.todos)
    print(f"Lendo backup: {a.backup}")
    backup = listar(a.backup, a.por_nome, a.todos)
    print(f"{len(origem)} arquivos na origem, {len(backup)} no backup.\n")

    linhas = []
    faltando, diferentes, ok = [], [], 0

    for i, (chave, p_orig) in enumerate(sorted(origem.items()), 1):
        p_bkp = backup.get(chave)
        if p_bkp is None:
            status = "FALTANDO NO BACKUP"
            faltando.append(p_orig)
        elif p_orig.stat().st_size != p_bkp.stat().st_size:
            status = "DIFERENTE (tamanho)"
            diferentes.append(p_orig)
        elif a.hash and sha256(p_orig) != sha256(p_bkp):
            status = "DIFERENTE (conteúdo)"
            diferentes.append(p_orig)
        else:
            status = "OK"
            ok += 1
        if a.hash:
            print(f"\r  conferindo {i}/{len(origem)}...", end="", flush=True)
        linhas.append([status, str(p_orig), str(p_bkp or ""), p_orig.stat().st_size])

    so_backup = [backup[k] for k in sorted(backup.keys() - origem.keys())]
    for p in so_backup:
        linhas.append(["SÓ NO BACKUP", "", str(p), p.stat().st_size])
    if a.hash:
        print()

    # Resumo
    print("=" * 50)
    print(f"  OK (já têm backup):       {ok}")
    print(f"  Faltando no backup:       {len(faltando)}")
    print(f"  Diferentes:               {len(diferentes)}")
    print(f"  Só existem no backup:     {len(so_backup)}")
    print("=" * 50)
    for p in faltando[:20]:
        print(f"  [FALTA] {p}")
    if len(faltando) > 20:
        print(f"  ... e mais {len(faltando) - 20} (veja o relatório)")
    for p in diferentes[:20]:
        print(f"  [DIFERENTE] {p}")

    # Relatório CSV (abre direto no Excel)
    rel = a.relatorio or Path(f"relatorio_backup_{datetime.now():%Y%m%d_%H%M%S}.csv")
    with open(rel, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["Status", "Arquivo na câmera", "Arquivo no backup", "Tamanho (bytes)"])
        w.writerows(linhas)
    print(f"\nRelatório salvo em: {rel.resolve()}")

    # Cópia opcional
    if a.copiar and (faltando or diferentes):
        print(f"\nCopiando {len(faltando) + len(diferentes)} arquivo(s) para o backup...")
        for p in faltando + diferentes:
            if a.por_nome:
                destino = a.backup / p.name
            else:
                destino = a.backup / p.relative_to(a.origem)
            if destino.exists():  # não sobrescreve: salva com outro nome
                destino = destino.with_name(f"{destino.stem}_copia{destino.suffix}")
            destino.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(p, destino)
            print(f"  copiado: {destino}")
        print("Cópia concluída.")


if __name__ == "__main__":
    main()
