#!/usr/bin/env python3
r"""
Backup da câmera: COPIA -> CONFIRMA -> RELATÓRIO

1. Lê os arquivos do cartão da câmera (ORIGEM).
2. Procura cada um no backup (BACKUP, incluindo todas as subpastas de data),
   pela parte final do nome (AAAAMMDD_HHMMSS_NNNN.ext) e pelo tamanho.
   Pode renomear o começo das cópias (ex.: "Viagem praia_20261210_133711_0357.MOV").
3. Copia os que ainda não têm backup para BACKUP\AAAA-MM-DD (data de hoje).
4. Confirma cada cópia comparando o conteúdo (SHA-256) do original com o da cópia.
5. Gera um relatório CSV (abre no Excel) e mostra um resumo na tela.

Nunca apaga nada e nunca sobrescreve arquivos que já existem.

Uso (é só rodar, os caminhos já estão configurados abaixo):
  py backup_camera.py

Opções:
  --origem CAMINHO     outra pasta de origem (padrão: D:\DCIM)
  --backup CAMINHO     outra pasta de backup
  --verificar-todos    também confere o conteúdo dos arquivos que JÁ estavam no backup
                       (mais lento; o OneDrive pode precisar baixar os arquivos)
  --simular            só mostra o que seria copiado, sem copiar nada
"""
import argparse
import csv
import hashlib
import re
import shutil
import sys
import time
from datetime import datetime
from pathlib import Path

# ===== CONFIGURAÇÃO PADRÃO =====
ORIGEM_PADRAO = r"D:\DCIM"
# padrão: pasta do usuário atual -> OneDrive\Pictures\Camera imports
BACKUP_PADRAO = str(Path.home() / "OneDrive" / "Pictures" / "Camera imports")
# ===============================

EXTENSOES = {
    ".jpg", ".jpeg", ".png", ".heic", ".raw", ".cr2", ".cr3", ".nef", ".arw", ".dng",
    ".mp4", ".mov", ".avi", ".mts", ".m2ts", ".mkv", ".3gp", ".insv", ".lrv", ".thm", ".wav",
}


def sha256(caminho: Path) -> str:
    h = hashlib.sha256()
    with open(caminho, "rb") as f:
        while chunk := f.read(4 * 1024 * 1024):
            h.update(chunk)
    return h.hexdigest()


BLOCO = 8 * 1024 * 1024


def barra(pct: float, largura: int = 20) -> str:
    cheio = int(pct / 100 * largura)
    return "█" * cheio + "░" * (largura - cheio)


def copiar_com_progresso(orig: Path, dest: Path, prefixo: str, feito_antes: int, total_geral: int) -> str:
    """Copia mostrando % do arquivo e % total. Devolve o SHA-256 do original (calculado durante a cópia)."""
    tam = orig.stat().st_size or 1
    h = hashlib.sha256()
    copiado = 0
    t0 = time.time()
    with open(orig, "rb") as fi, open(dest, "wb") as fo:
        while chunk := fi.read(BLOCO):
            fo.write(chunk)
            h.update(chunk)
            copiado += len(chunk)
            pct = copiado / tam * 100
            pct_total = (feito_antes + copiado) / (total_geral or 1) * 100
            vel = copiado / max(time.time() - t0, 0.001) / 1024 / 1024
            print(f"\r{prefixo} copiando {barra(pct)} {pct:5.1f}%  | total {pct_total:5.1f}%  ({vel:.0f} MB/s) ",
                  end="", flush=True)
    shutil.copystat(orig, dest)
    return h.hexdigest()


def hash_com_progresso(caminho: Path, prefixo: str) -> str:
    tam = caminho.stat().st_size or 1
    h = hashlib.sha256()
    lido = 0
    with open(caminho, "rb") as f:
        while chunk := f.read(BLOCO):
            h.update(chunk)
            lido += len(chunk)
            pct = lido / tam * 100
            print(f"\r{prefixo} conferindo {barra(pct)} {pct:5.1f}%".ljust(100), end="", flush=True)
    return h.hexdigest()


def tamanho_legivel(n: int) -> str:
    for unidade in ("B", "KB", "MB", "GB"):
        if n < 1024:
            return f"{n:.1f} {unidade}"
        n /= 1024
    return f"{n:.1f} TB"


# Parte final do nome que a câmera gera: AAAAMMDD_HHMMSS_NNNN.ext
# Ex.: "Aniversario da Ana_20261210_133711_0357.MOV" -> "20261210_133711_0357.mov"
PADRAO_FINAL = re.compile(r"(\d{8}_\d{6}_\d{4}\.\w+)$", re.IGNORECASE)


def chave(p: Path) -> str:
    """Identifica o arquivo pela parte final (data_hora_número). Assim, renomear o começo não atrapalha."""
    m = PADRAO_FINAL.search(p.name)
    return (m.group(1) if m else p.name).lower()


def listar_midias(pasta: Path) -> list[Path]:
    return sorted(p for p in pasta.rglob("*") if p.is_file() and p.suffix.lower() in EXTENSOES)


def main():
    ap = argparse.ArgumentParser(description="Copia, confirma e gera relatório do backup da câmera.")
    ap.add_argument("--origem", type=Path, default=Path(ORIGEM_PADRAO))
    ap.add_argument("--backup", type=Path, default=Path(BACKUP_PADRAO))
    ap.add_argument("--verificar-todos", action="store_true")
    ap.add_argument("--simular", action="store_true")
    a = ap.parse_args()

    if not a.origem.is_dir():
        sys.exit(f"ERRO: pasta da câmera não encontrada: {a.origem}\nO cartão está conectado?")
    a.backup.mkdir(parents=True, exist_ok=True)

    inicio = time.time()
    hoje = datetime.now()
    pasta_destino = a.backup / hoje.strftime("%Y-%m-%d")

    print(f"Câmera: {a.origem}")
    print(f"Backup: {a.backup}\n")

    # 1. Ler arquivos
    origem = listar_midias(a.origem)
    backup_por_nome: dict[str, list[Path]] = {}
    for p in listar_midias(a.backup):
        backup_por_nome.setdefault(chave(p), []).append(p)
    print(f"{len(origem)} arquivos no cartão | {sum(map(len, backup_por_nome.values()))} no backup\n")

    # 2. Separar o que já tem backup do que precisa copiar
    a_copiar, ja_tem = [], []
    for p in origem:
        candidatos = backup_por_nome.get(chave(p), [])
        igual = next((c for c in candidatos if c.stat().st_size == p.stat().st_size), None)
        if igual:
            ja_tem.append((p, igual))
        else:
            a_copiar.append(p)

    total_bytes = sum(p.stat().st_size for p in a_copiar)
    print(f"Já têm backup: {len(ja_tem)}")
    print(f"Para copiar:   {len(a_copiar)} ({tamanho_legivel(total_bytes)})\n")

    linhas = []  # [status, original, cópia, tamanho, hash original, hash cópia, observação]

    # 3. Copiar + 4. Confirmar
    if a.simular:
        for p in a_copiar:
            print(f"  [SIMULAÇÃO] copiaria: {p.name}")
            linhas.append(["SERIA COPIADO", str(p), "", p.stat().st_size, "", "", "modo simulação"])
    elif a_copiar:
        pasta_destino.mkdir(parents=True, exist_ok=True)
        print(f"Copiando para: {pasta_destino}\n")
        feito = 0
        for i, p in enumerate(a_copiar, 1):
            destino = pasta_destino / p.name
            n = 1
            while destino.exists():  # nunca sobrescreve
                destino = pasta_destino / f"{p.stem}_{n}{p.suffix}"
                n += 1
            tam = p.stat().st_size
            print(f"  [{i}/{len(a_copiar)}] {p.name} ({tamanho_legivel(tam)})")
            prefixo = "        "
            try:
                h_orig = copiar_com_progresso(p, destino, prefixo, feito, total_bytes)
                h_copia = hash_com_progresso(destino, prefixo)
                if h_orig == h_copia:
                    status, obs = "COPIADO E CONFIRMADO", ""
                    print(f"\r{prefixo} OK - cópia confirmada".ljust(100))
                else:
                    status, obs = "ERRO NA CÓPIA", "conteúdo diferente do original"
                    print(f"\r{prefixo} ERRO: cópia diferente do original!".ljust(100))
            except Exception as e:
                h_orig = h_copia = ""
                status, obs = "ERRO NA CÓPIA", str(e)
                print(f"\r{prefixo} ERRO: {e}".ljust(100))
            feito += tam
            print(f"{prefixo} Progresso total: {barra(feito / (total_bytes or 1) * 100, 30)} "
                  f"{feito / (total_bytes or 1) * 100:5.1f}%  ({tamanho_legivel(feito)} de {tamanho_legivel(total_bytes)})\n")
            linhas.append([status, str(p), str(destino), tam, h_orig, h_copia, obs])

    # Arquivos que já estavam no backup
    if a.verificar_todos and ja_tem:
        print(f"\nConferindo o conteúdo dos {len(ja_tem)} arquivos que já estavam no backup...")
    for i, (p, c) in enumerate(ja_tem, 1):
        if a.verificar_todos:
            print(f"\r  [{i}/{len(ja_tem)}] {p.name}".ljust(70), end="", flush=True)
            h_orig, h_copia = sha256(p), sha256(c)
            if h_orig == h_copia:
                status, obs = "JÁ TINHA BACKUP (CONFIRMADO)", ""
            else:
                status, obs = "BACKUP DIFERENTE DO ORIGINAL", "conteúdo diferente; recopie este arquivo"
        else:
            h_orig = h_copia = ""
            status, obs = "JÁ TINHA BACKUP", "conferido por nome e tamanho"
        linhas.append([status, str(p), str(c), p.stat().st_size, h_orig, h_copia, obs])
    if a.verificar_todos and ja_tem:
        print()

    # 5. Relatório
    rel = a.backup / f"relatorio_backup_{hoje:%Y%m%d_%H%M%S}.csv"
    with open(rel, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow([f"Backup da câmera - {hoje:%d/%m/%Y %H:%M}"])
        w.writerow([f"Origem: {a.origem}", f"Backup: {a.backup}"])
        w.writerow([])
        w.writerow(["Status", "Arquivo original", "Arquivo no backup", "Tamanho (bytes)",
                    "SHA-256 original", "SHA-256 backup", "Observação"])
        w.writerows(linhas)

    contagem: dict[str, int] = {}
    for l in linhas:
        contagem[l[0]] = contagem.get(l[0], 0) + 1
    erros = contagem.get("ERRO NA CÓPIA", 0) + contagem.get("BACKUP DIFERENTE DO ORIGINAL", 0)

    print("\n" + "=" * 55)
    print("  RESUMO")
    print("=" * 55)
    for status, qtd in contagem.items():
        print(f"  {status:<32} {qtd}")
    print(f"  Tempo: {time.time() - inicio:.0f} s")
    print("=" * 55)
    if erros:
        print("  ATENÇÃO: há arquivos com erro. NÃO apague o cartão.")
        for l in linhas:
            if l[0] in ("ERRO NA CÓPIA", "BACKUP DIFERENTE DO ORIGINAL"):
                print(f"    - {l[1]}  ({l[6]})")
    elif a.simular:
        print("  Modo simulação: nada foi copiado.")
    else:
        print("  Tudo certo: todos os arquivos do cartão estão no backup.")
    print(f"\nRelatório: {rel}")


if __name__ == "__main__":
    main()
