#!/usr/bin/env python3
r"""
BACKUP DA CÂMERA EM 2 ETAPAS

  ETAPA 1 - COPIAR
    Copia os vídeos do cartão para o backup, confere cada cópia (SHA-256)
    e gera uma PLANILHA EXCEL para conferência.
    Mostra % do total, velocidade e tempo restante.

  ETAPA 2 - MOVER (pode ser feita depois, em outro dia)
    Tira do cartão SOMENTE os arquivos que a etapa 1 confirmou que estão no backup.
    Antes de apagar, confere de novo cada arquivo e pede confirmação (digitar SIM).

Uso:
  py camera_backup.py            abre o menu
  py camera_backup.py copiar     etapa 1
  py camera_backup.py mover      etapa 2

Os caminhos estão na CONFIGURAÇÃO logo abaixo.
"""
import argparse
import hashlib
import json
import os
import re
import shutil
import stat
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path

# ======================= CONFIGURAÇÃO =======================
ORIGEM = r"D:\DCIM\VIDEO"
# Pasta de backup (padrão: pasta do usuário atual -> OneDrive\Pictures\Camera imports\Backup camera)
DESTINO = str(Path.home() / "OneDrive" / "Pictures" / "Camera imports" / "Backup camera")
# Pasta onde procurar cópias já existentes (inclui todas as subpastas de data)
PROCURAR_EM = str(Path.home() / "OneDrive" / "Pictures" / "Camera imports")
# ============================================================

EXTENSOES = {".mov", ".mp4", ".avi", ".mts", ".mkv", ".3gp", ".jpg", ".jpeg", ".png", ".wav"}
PADRAO_FINAL = re.compile(r"(\d{8})_(\d{6})_(\d{4})\.\w+$", re.IGNORECASE)
BLOCO = 8 * 1024 * 1024
CONTROLE = "_controle_backup_camera.json"

CONFIRMADOS = {"COPIADO E CONFIRMADO", "JÁ ESTAVA NO BACKUP (CONFIRMADO)",
               "JÁ ESTAVA NO BACKUP (NA NUVEM)"}


# ------------------------------------------------------------ utilidades
def chave(p: Path) -> str:
    m = PADRAO_FINAL.search(p.name)
    return m.group(0).lower() if m else p.name.lower()


def data_gravacao(nome: str) -> str:
    m = PADRAO_FINAL.search(nome)
    if not m:
        return ""
    d, h = m.group(1), m.group(2)
    return f"{d[6:8]}/{d[4:6]}/{d[0:4]} {h[0:2]}:{h[2:4]}:{h[4:6]}"


def legivel(n: float) -> str:
    for u in ("B", "KB", "MB", "GB"):
        if n < 1024:
            return f"{n:.1f} {u}"
        n /= 1024
    return f"{n:.1f} TB"


def tempo(seg: float) -> str:
    seg = int(max(seg, 0))
    h, r = divmod(seg, 3600)
    m, s = divmod(r, 60)
    return f"{h:d}:{m:02d}:{s:02d}" if h else f"{m:02d}:{s:02d}"


def barra(pct: float, larg: int = 25) -> str:
    n = int(pct / 100 * larg)
    return "█" * n + "░" * (larg - n)


def so_na_nuvem(p: Path) -> bool:
    """True se o arquivo do OneDrive está só na nuvem (lê-lo forçaria o download)."""
    attrs = getattr(p.stat(), "st_file_attributes", 0)
    return bool(attrs & (0x400000 | getattr(stat, "FILE_ATTRIBUTE_OFFLINE", 0x1000)))


def listar(pasta: Path) -> list[Path]:
    return sorted(p for p in pasta.rglob("*")
                  if p.is_file() and p.suffix.lower() in EXTENSOES and "_duplicados" not in p.parts)


class Progresso:
    """Mostra % total, velocidade média, tempo restante e % do arquivo atual."""

    def __init__(self, total: int, rotulo: str):
        self.total = max(total, 1)
        self.feito = 0
        self.rotulo = rotulo
        self.inicio = time.time()
        self.ultimo = 0.0

    def mostrar(self, extra_atual: int, tam_atual: int, i: int, n: int, forcar=False):
        agora = time.time()
        if not forcar and agora - self.ultimo < 0.25:
            return
        self.ultimo = agora
        feito = self.feito + extra_atual
        pct = feito / self.total * 100
        dec = max(agora - self.inicio, 0.001)
        vel = feito / dec
        resta = (self.total - feito) / vel if vel > 0 else 0
        pct_arq = 100 if tam_atual == 0 else extra_atual / tam_atual * 100
        print(f"\r  {self.rotulo} {barra(pct)} {pct:5.1f}% | {legivel(feito)} de {legivel(self.total)} | "
              f"{legivel(vel)}/s | resta {tempo(resta)} | arquivo {i}/{n}: {pct_arq:3.0f}%   ",
              end="", flush=True)


def ler_hash(p: Path, prog: Progresso, i: int, n: int) -> str:
    h = hashlib.sha256()
    lido, tam = 0, p.stat().st_size
    with open(p, "rb") as f:
        while c := f.read(BLOCO):
            h.update(c)
            lido += len(c)
            prog.mostrar(lido, tam, i, n)
    return h.hexdigest()


def copiar_com_hash(orig: Path, dest: Path, prog: Progresso, i: int, n: int) -> str:
    h = hashlib.sha256()
    feito, tam = 0, orig.stat().st_size
    with open(orig, "rb") as fi, open(dest, "wb") as fo:
        while c := fi.read(BLOCO):
            fo.write(c)
            h.update(c)
            feito += len(c)
            prog.mostrar(feito, tam, i, n)
    shutil.copystat(orig, dest)
    return h.hexdigest()


def hash_simples(p: Path) -> str:
    h = hashlib.sha256()
    with open(p, "rb") as f:
        while c := f.read(BLOCO):
            h.update(c)
    return h.hexdigest()


# ------------------------------------------------------------ controle (liga etapa 1 e 2)
def carregar_controle(destino: Path) -> dict:
    arq = destino / CONTROLE
    if arq.exists():
        try:
            return json.loads(arq.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {"arquivos": {}}


def salvar_controle(destino: Path, ctrl: dict):
    arq = destino / CONTROLE
    arq.write_text(json.dumps(ctrl, ensure_ascii=False, indent=1), encoding="utf-8")


# ------------------------------------------------------------ Excel
def garantir_openpyxl():
    try:
        import openpyxl  # noqa: F401
        return True
    except ImportError:
        print("\nInstalando o módulo openpyxl (necessário para gerar o Excel)...")
        r = subprocess.run([sys.executable, "-m", "pip", "install", "--quiet", "openpyxl"])
        if r.returncode == 0:
            return True
        print("Não foi possível instalar o openpyxl. O relatório será salvo em CSV.")
        return False


def gerar_planilha(caminho: Path, linhas: list[dict], resumo: list[tuple], titulo: str) -> Path:
    colunas = ["Nº", "Nome do arquivo", "Data da gravação", "Tamanho (MB)", "Status",
               "Arquivo no backup", "SHA-256 (cartão)", "Situação no cartão", "Conferido? (marque)"]
    if not garantir_openpyxl():
        import csv
        caminho = caminho.with_suffix(".csv")
        with open(caminho, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f, delimiter=";")
            w.writerow(colunas)
            for i, l in enumerate(linhas, 1):
                w.writerow([i, l["nome"], data_gravacao(l["nome"]), round(l["tamanho"] / 1048576, 1),
                            l["status"], l["destino"], l["hash"], l["cartao"], ""])
        return caminho

    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    azul = PatternFill("solid", fgColor="1F4E78")
    verde = PatternFill("solid", fgColor="E2EFDA")
    amarelo = PatternFill("solid", fgColor="FFF2CC")
    vermelho = PatternFill("solid", fgColor="F8CBAD")
    fino = Side(style="thin", color="BFBFBF")
    borda = Border(left=fino, right=fino, top=fino, bottom=fino)

    wb = Workbook()
    ws = wb.active
    ws.title = "Arquivos"
    ws.append([titulo])
    ws["A1"].font = Font(bold=True, size=14, color="1F4E78")
    ws.append([f"Gerado em {datetime.now():%d/%m/%Y %H:%M}"])
    ws.append([])
    ws.append(colunas)
    for c in ws[4]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = azul
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = borda

    for i, l in enumerate(linhas, 1):
        ws.append([i, l["nome"], data_gravacao(l["nome"]), round(l["tamanho"] / 1048576, 1),
                   l["status"], l["destino"], l["hash"], l["cartao"], ""])
        st = l["status"]
        cor = verde if st in CONFIRMADOS or st == "REMOVIDO DO CARTÃO" else \
            vermelho if "ERRO" in st or "DIFERENTE" in st else amarelo
        for c in ws[ws.max_row]:
            c.border = borda
        ws.cell(ws.max_row, 5).fill = cor

    for col, larg in zip("ABCDEFGHI", (5, 48, 19, 13, 34, 60, 30, 22, 16)):
        ws.column_dimensions[col].width = larg
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = f"A4:I{ws.max_row}"

    wr = wb.create_sheet("Resumo")
    wr.append([titulo])
    wr["A1"].font = Font(bold=True, size=14, color="1F4E78")
    wr.append([])
    for k, v in resumo:
        wr.append([k, v])
        wr.cell(wr.max_row, 1).font = Font(bold=True)
    wr.column_dimensions["A"].width = 40
    wr.column_dimensions["B"].width = 70

    wb.save(caminho)
    return caminho


# ------------------------------------------------------------ ETAPA 1
def etapa_copiar(origem: Path, destino: Path, procurar: Path):
    print("\n=== ETAPA 1: COPIAR E CONFERIR ===\n")
    if not origem.is_dir():
        sys.exit(f"ERRO: pasta do cartão não encontrada: {origem}\nO cartão está conectado?")
    destino.mkdir(parents=True, exist_ok=True)
    procurar = procurar if procurar.is_dir() else destino
    inicio = time.time()

    cartao = listar(origem)
    existentes: dict[str, list[Path]] = {}
    for p in listar(procurar):
        existentes.setdefault(chave(p), []).append(p)
    print(f"Cartão:  {origem}  ({len(cartao)} arquivos)")
    print(f"Destino: {destino}\n")

    a_copiar, ja_tem = [], []
    for p in cartao:
        tam = p.stat().st_size
        copia = next((c for c in existentes.get(chave(p), []) if c.stat().st_size == tam), None)
        (ja_tem.append((p, copia)) if copia else a_copiar.append(p))

    # conferir o conteúdo só das cópias que estão no PC (as que estão só na nuvem não são baixadas)
    conferir = [(p, c) for p, c in ja_tem if not so_na_nuvem(c)]
    total_copia = sum(p.stat().st_size for p in a_copiar)
    total_conf = sum(p.stat().st_size * 2 for p, _ in conferir)
    print(f"Para copiar:            {len(a_copiar)} ({legivel(total_copia)})")
    print(f"Já estavam no backup:   {len(ja_tem)}\n")

    ctrl = carregar_controle(destino)
    linhas = []

    # --- cópia
    if a_copiar:
        print("Copiando e conferindo:")
        prog = Progresso(total_copia * 2, "")  # *2 = copiar + conferir a cópia
        for i, p in enumerate(a_copiar, 1):
            tam = p.stat().st_size
            dest = destino / p.name
            n = 1
            while dest.exists():
                dest = destino / f"{p.stem}_{n}{p.suffix}"
                n += 1
            try:
                prog.rotulo = "copiando  "
                h_orig = copiar_com_hash(p, dest, prog, i, len(a_copiar))
                prog.feito += tam
                prog.rotulo = "conferindo"
                h_copia = ler_hash(dest, prog, i, len(a_copiar))
                prog.feito += tam
                status = "COPIADO E CONFIRMADO" if h_orig == h_copia else "ERRO: CÓPIA DIFERENTE"
            except Exception as e:
                h_orig, status = "", f"ERRO: {e}"
                prog.feito += 2 * tam
            prog.mostrar(0, 0, i, len(a_copiar), forcar=True)
            linhas.append({"nome": p.name, "tamanho": tam, "status": status, "destino": str(dest),
                           "hash": h_orig, "cartao": "no cartão", "origem": str(p)})
        print("\n")

    # --- conferir os que já existiam
    if conferir:
        print("Conferindo o conteúdo dos que já estavam no backup (só os que estão no PC):")
        prog = Progresso(total_conf, "conferindo")
        for i, (p, c) in enumerate(conferir, 1):
            tam = p.stat().st_size
            h1 = ler_hash(p, prog, i, len(conferir))
            prog.feito += tam
            h2 = ler_hash(c, prog, i, len(conferir))
            prog.feito += tam
            st = "JÁ ESTAVA NO BACKUP (CONFIRMADO)" if h1 == h2 else "DIFERENTE DO BACKUP"
            linhas.append({"nome": p.name, "tamanho": tam, "status": st, "destino": str(c),
                           "hash": h1, "cartao": "no cartão", "origem": str(p)})
        prog.mostrar(0, 0, len(conferir), len(conferir), forcar=True)
        print("\n")
    for p, c in ja_tem:
        if (p, c) not in conferir:
            linhas.append({"nome": p.name, "tamanho": p.stat().st_size,
                           "status": "JÁ ESTAVA NO BACKUP (NA NUVEM)", "destino": str(c),
                           "hash": "", "cartao": "no cartão", "origem": str(p)})

    linhas.sort(key=lambda l: chave(Path(l["nome"])))
    for l in linhas:
        ctrl["arquivos"][l["origem"]] = {k: l[k] for k in ("nome", "tamanho", "status", "destino", "hash")}
    ctrl["ultima_copia"] = datetime.now().isoformat(timespec="seconds")
    salvar_controle(destino, ctrl)

    ok = sum(1 for l in linhas if l["status"] in CONFIRMADOS)
    erros = [l for l in linhas if l["status"] not in CONFIRMADOS]
    resumo = [("Cartão (origem)", str(origem)), ("Backup (destino)", str(destino)),
              ("Arquivos no cartão", len(cartao)),
              ("Copiados e confirmados", sum(l["status"] == "COPIADO E CONFIRMADO" for l in linhas)),
              ("Já estavam no backup", len(ja_tem)),
              ("Com erro / diferentes", len(erros)),
              ("Tamanho copiado", legivel(total_copia)),
              ("Tempo total", tempo(time.time() - inicio)),
              ("Próximo passo", "Conferir a planilha e depois rodar a ETAPA 2 (mover)")]
    xlsx = gerar_planilha(destino / f"Backup camera {datetime.now():%Y-%m-%d %H%M}.xlsx",
                          linhas, resumo, "Backup da câmera - Etapa 1 (cópia)")

    print("=" * 60)
    print(f"  Confirmados no backup: {ok} de {len(cartao)}")
    print(f"  Com problema:          {len(erros)}")
    print(f"  Tempo total:           {tempo(time.time() - inicio)}")
    print("=" * 60)
    for l in erros:
        print(f"  PROBLEMA: {l['nome']}  ->  {l['status']}")
    print(f"\nPlanilha para conferência: {xlsx}")
    if not erros:
        print("Tudo certo. Depois de conferir a planilha, rode a ETAPA 2 (mover).")
    else:
        print("ATENÇÃO: os arquivos com problema NÃO serão tirados do cartão na etapa 2.")


# ------------------------------------------------------------ ETAPA 2
def etapa_mover(origem: Path, destino: Path, sim: bool = False):
    print("\n=== ETAPA 2: MOVER (tirar do cartão o que já está no backup) ===\n")
    if not origem.is_dir():
        sys.exit(f"ERRO: pasta do cartão não encontrada: {origem}\nO cartão está conectado?")
    ctrl = carregar_controle(destino)
    if not ctrl["arquivos"]:
        sys.exit("Nenhuma cópia registrada. Rode primeiro a ETAPA 1 (copiar).")
    print(f"Última cópia (etapa 1): {ctrl.get('ultima_copia', '?')}")

    cartao = listar(origem)
    aptos, nao_aptos = [], []
    for p in cartao:
        reg = ctrl["arquivos"].get(str(p))
        if not reg or reg["status"] not in CONFIRMADOS:
            nao_aptos.append((p, "não confirmado na etapa 1 (rode a etapa 1 de novo)"))
            continue
        d = Path(reg["destino"])
        if p.stat().st_size != reg["tamanho"]:
            nao_aptos.append((p, "o arquivo do cartão mudou depois da cópia"))
        elif not d.exists() or d.stat().st_size != reg["tamanho"]:
            nao_aptos.append((p, "cópia não encontrada no backup"))
        else:
            aptos.append((p, reg))

    total = sum(p.stat().st_size for p, _ in aptos)
    print(f"\nPodem sair do cartão: {len(aptos)} arquivos ({legivel(total)})")
    print(f"Ficam no cartão:      {len(nao_aptos)}")
    for p, motivo in nao_aptos:
        print(f"  fica: {p.name}  ({motivo})")
    if not aptos:
        print("\nNada para mover.")
        return

    if not sim:
        resp = input(f"\nTirar {len(aptos)} arquivos do cartão? Eles continuam no backup. Digite SIM para confirmar: ")
        if resp.strip().upper() != "SIM":
            print("Cancelado. Nada foi alterado.")
            return

    print("\nConferindo cada arquivo uma última vez e removendo do cartão:")
    prog = Progresso(total, "conferindo")
    linhas = []
    for i, (p, reg) in enumerate(aptos, 1):
        tam = p.stat().st_size
        # se tiver o hash da etapa 1, confere o cartão contra ele antes de apagar
        ok = True
        if reg["hash"]:
            ok = ler_hash(p, prog, i, len(aptos)) == reg["hash"]
        prog.feito += tam
        prog.mostrar(0, 0, i, len(aptos), forcar=True)
        if ok:
            try:
                os.chmod(p, stat.S_IWRITE)
                p.unlink()
                st = "REMOVIDO DO CARTÃO"
            except Exception as e:
                st = f"ERRO AO REMOVER: {e}"
        else:
            st = "NÃO REMOVIDO: DIFERENTE DA ETAPA 1"
        reg["cartao"] = st
        linhas.append({"nome": p.name, "tamanho": tam, "status": st, "destino": reg["destino"],
                       "hash": reg["hash"], "cartao": "removido" if st == "REMOVIDO DO CARTÃO" else "no cartão"})
        if st == "REMOVIDO DO CARTÃO":
            ctrl["arquivos"].pop(str(p), None)
    print("\n")
    for p, motivo in nao_aptos:
        linhas.append({"nome": p.name, "tamanho": p.stat().st_size, "status": "FICOU NO CARTÃO",
                       "destino": "", "hash": "", "cartao": motivo})
    salvar_controle(destino, ctrl)

    removidos = sum(l["status"] == "REMOVIDO DO CARTÃO" for l in linhas)
    resumo = [("Cartão", str(origem)), ("Backup", str(destino)),
              ("Removidos do cartão", removidos), ("Ficaram no cartão", len(linhas) - removidos)]
    xlsx = gerar_planilha(destino / f"Movidos do cartao {datetime.now():%Y-%m-%d %H%M}.xlsx",
                          linhas, resumo, "Backup da câmera - Etapa 2 (mover)")
    print("=" * 60)
    print(f"  Removidos do cartão: {removidos}")
    print(f"  Ficaram no cartão:   {len(linhas) - removidos}")
    print("=" * 60)
    print(f"\nPlanilha: {xlsx}")


# ------------------------------------------------------------ menu
def main():
    ap = argparse.ArgumentParser(description="Backup da câmera em 2 etapas")
    ap.add_argument("etapa", nargs="?", choices=["copiar", "mover"])
    ap.add_argument("--origem", type=Path, default=Path(ORIGEM))
    ap.add_argument("--destino", type=Path, default=Path(DESTINO))
    ap.add_argument("--procurar-em", type=Path, default=Path(PROCURAR_EM))
    ap.add_argument("--sim", action="store_true", help=argparse.SUPPRESS)  # pular confirmação (testes)
    a = ap.parse_args()

    etapa = a.etapa
    if not etapa:
        print("BACKUP DA CÂMERA\n")
        print(f"  Cartão:  {a.origem}\n  Backup:  {a.destino}\n")
        print("  1 - ETAPA 1: copiar, conferir e gerar planilha")
        print("  2 - ETAPA 2: mover (tirar do cartão o que já foi conferido)")
        print("  0 - Sair")
        etapa = {"1": "copiar", "2": "mover"}.get(input("\nEscolha: ").strip())
        if not etapa:
            return
    if etapa == "copiar":
        etapa_copiar(a.origem, a.destino, a.procurar_em)
    else:
        etapa_mover(a.origem, a.destino, a.sim)


if __name__ == "__main__":
    main()
