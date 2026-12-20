#!/usr/bin/env python3
r"""
Acerta os nomes das cópias no OneDrive com base no cartão da câmera.

Para cada arquivo que AINDA ESTÁ NO CARTÃO e JÁ TEM CÓPIA no OneDrive
(a cópia é achada pela parte final AAAAMMDD_HHMMSS_NNNN.ext + tamanho):

  - Renomeado no cartão (ex.: "NA MINHA MÃE_20261207_210246_0338.MOV")
        -> a cópia recebe o MESMO nome do cartão
  - Não renomeado (ex.: "NOR_2026VIN_202611_20261207_200528_0333.MOV")
        -> a cópia perde só o começo "NOR_2026VIN_202611_"
           e fica "20261207_200528_0333.MOV"

Se a cópia no OneDrive já tinha um nome de evento dado por você, ela é mantida.
Cópias repetidas (idênticas) vão para a pasta _duplicados. Nada é apagado.
Só mexe nas cópias do OneDrive: os arquivos do cartão não são alterados.

Por padrão SÓ MOSTRA o que faria. Para fazer de verdade, use --aplicar.

Uso:
  py renomeados_cartao.py              mostra o que vai mudar
  py renomeados_cartao.py --aplicar    renomeia de verdade

Opções:
  --origem CAMINHO     pasta do cartão (padrão: D:\DCIM)
  --backup CAMINHO     pasta do backup (padrão: ...\OneDrive\Pictures\Camera imports, com todas as subpastas)
  --incluir-antigos    também tira o "NOR_..._" das cópias que já não estão mais no cartão
"""
import argparse
import csv
import hashlib
import re
import shutil
import sys
from datetime import datetime
from pathlib import Path

# ===== CONFIGURAÇÃO PADRÃO =====
ORIGEM_PADRAO = r"D:\DCIM"
# padrão: pasta do usuário atual -> OneDrive\Pictures\Camera imports
BACKUP_PADRAO = str(Path.home() / "OneDrive" / "Pictures" / "Camera imports")
# ===============================

EXTENSOES = {".jpg", ".jpeg", ".png", ".heic", ".mp4", ".mov", ".avi", ".mts", ".mkv", ".3gp", ".wav"}
PADRAO_FINAL = re.compile(r"(\d{8}_\d{6}_\d{4}\.\w+)$", re.IGNORECASE)
# Começo automático da câmera: NOR_2026VIN_202611_  (ou NOR_0000000_000000_ nos áudios)
PREFIXO_CAMERA = re.compile(r"^NOR_[A-Za-z0-9]+_[0-9]+_", re.IGNORECASE)


def chave(p: Path) -> str:
    m = PADRAO_FINAL.search(p.name)
    return (m.group(1) if m else p.name).lower()


def tem_prefixo_camera(nome: str) -> bool:
    return bool(PREFIXO_CAMERA.match(nome)) and bool(PADRAO_FINAL.search(nome))


def sem_prefixo(nome: str) -> str:
    return PREFIXO_CAMERA.sub("", nome, count=1)


def listar(pasta: Path) -> list[Path]:
    return sorted(p for p in pasta.rglob("*")
                  if p.is_file() and p.suffix.lower() in EXTENSOES and "_duplicados" not in p.parts)


def sha256(p: Path) -> str:
    h = hashlib.sha256()
    with open(p, "rb") as f:
        while c := f.read(8 * 1024 * 1024):
            h.update(c)
    return h.hexdigest()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--origem", type=Path, default=Path(ORIGEM_PADRAO))
    ap.add_argument("--backup", type=Path, default=Path(BACKUP_PADRAO))
    ap.add_argument("--aplicar", action="store_true")
    ap.add_argument("--incluir-antigos", action="store_true")
    a = ap.parse_args()

    for pasta, nome in ((a.origem, "cartão"), (a.backup, "backup")):
        if not pasta.is_dir():
            sys.exit(f"ERRO: pasta do {nome} não encontrada: {pasta}")

    print(f"Cartão: {a.origem}\nBackup: {a.backup}\n")
    cartao = listar(a.origem)
    backup: dict[str, list[Path]] = {}
    for p in listar(a.backup):
        backup.setdefault(chave(p), []).append(p)
    print(f"{len(cartao)} arquivos no cartão | {sum(map(len, backup.values()))} no backup\n")

    planos = []      # (cópia, novo_nome, motivo, nome_no_cartão)
    duplicados = []  # (cópia_extra, cópia_principal)
    linhas = []
    sem_backup = []
    usados = set()

    for p in cartao:
        tam = p.stat().st_size
        copias = [c for c in backup.get(chave(p), []) if c.stat().st_size == tam]
        usados.add(chave(p))
        if not copias:
            sem_backup.append(p)
            linhas.append(["SEM BACKUP", p.name, "", "", str(p)])
            continue

        renomeado_cartao = not tem_prefixo_camera(p.name)
        if renomeado_cartao:
            alvo, motivo = p.name, "renomeado no cartão"
        else:
            # se você já deu nome de evento à cópia no OneDrive, mantém
            com_evento = next((c for c in copias if not tem_prefixo_camera(c.name)
                               and c.name.lower() != sem_prefixo(p.name).lower()), None)
            alvo, motivo = (com_evento.name, "nome dado no OneDrive (mantido)") if com_evento \
                else (sem_prefixo(p.name), "tirar NOR_..._")

        principal = next((c for c in copias if c.name == alvo), copias[0])
        for extra in copias:
            if extra != principal:
                duplicados.append((extra, principal))
        if principal.name == alvo:
            linhas.append(["JÁ ESTÁ CERTO", p.name, principal.name, alvo, str(principal)])
        else:
            planos.append((principal, alvo, motivo, p.name))
            linhas.append(["RENOMEAR", p.name, principal.name, alvo, str(principal)])

    if a.incluir_antigos:
        for k, copias in backup.items():
            if k in usados:
                continue
            for c in copias:
                if tem_prefixo_camera(c.name):
                    planos.append((c, sem_prefixo(c.name), "antigo (fora do cartão)", ""))
                    linhas.append(["RENOMEAR (ANTIGO)", "", c.name, sem_prefixo(c.name), str(c)])

    # ---- Mostrar
    print("=" * 72)
    print(f"  CÓPIAS A RENOMEAR: {len(planos)}")
    print("=" * 72)
    for c, alvo, motivo, _ in planos:
        print(f"  {c.name}\n    -> {alvo}   ({motivo})")
    if duplicados:
        print(f"\n  CÓPIAS REPETIDAS (vão para _duplicados se forem idênticas): {len(duplicados)}")
        for e, pr in duplicados:
            print(f"    {e.name}   (igual a {pr.name})")
    if sem_backup:
        print(f"\n  NO CARTÃO SEM CÓPIA NO ONEDRIVE: {len(sem_backup)}  -> rode o backup_camera.py antes")
        for p in sem_backup:
            print(f"    {p.name}")
    print()

    # ---- Aplicar
    if a.aplicar:
        for e, pr in duplicados:
            if e.exists() and pr.exists() and sha256(e) == sha256(pr):
                destino = e.parent / "_duplicados" / e.name
                destino.parent.mkdir(exist_ok=True)
                shutil.move(str(e), str(destino))
                print(f"  repetido movido para _duplicados: {e.name}")
            else:
                print(f"  MANTIDO (conteúdo diferente, confira): {e.name}")
        for c, alvo, motivo, _ in planos:
            novo = c.with_name(alvo)
            if not c.exists():
                continue
            if novo.exists():
                print(f"  PULADO (já existe um arquivo com esse nome): {alvo}")
                continue
            c.rename(novo)
            print(f"  {c.name}  ->  {alvo}")
            for l in linhas:
                if l[4] == str(c):
                    l[0], l[4] = "RENOMEADO", str(novo)
        print()

    rel = a.backup / f"relatorio_nomes_{datetime.now():%Y%m%d_%H%M%S}.csv"
    with open(rel, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["Status", "Nome no cartão", "Nome antigo no OneDrive", "Nome final", "Caminho"])
        w.writerows(linhas)

    if not a.aplicar and (planos or duplicados):
        print("Nada foi alterado ainda. Se a lista estiver certa, rode de novo com --aplicar")
    print(f"Relatório: {rel}")


if __name__ == "__main__":
    main()
