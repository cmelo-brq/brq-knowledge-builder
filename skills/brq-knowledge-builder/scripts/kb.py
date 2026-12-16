#!/usr/bin/env python3
"""BRQ Knowledge Builder — ferramenta da base de conhecimento versionada e imutável.

Python 3.8+. Bibliotecas opcionais (recomendadas): openpyxl (Excel), pypdf (PDF).
Ferramentas opcionais: pdftotext/pdftoppm (Poppler), soffice (LibreOffice, para .doc/.xls/.ppt e renderização).

Uso (sempre com --base apontando para a pasta kb-<nome>):
  kb.py iniciar     <origem> --base <pasta> [--origem-url URL] [--do-zero]
  kb.py extrair     --base <pasta> [--todos] [--fonte FNT-001 ...]
  kb.py renderizar  --base <pasta> --fonte FNT-003 [--paginas 1-5]
  kb.py tabela      --base <pasta> --csv arq.csv --id TAB-001 --titulo "..." --fonte FNT-003 --local "..." [--texto]
  kb.py consolidar  --base <pasta>
  kb.py cobertura   --base <pasta>
  kb.py selar       --base <pasta> [--nota "..."]
  kb.py verificar   --base <pasta> [--versao v001]
  kb.py proteger    --base <pasta> [--versao v001]
  kb.py mosaico     --base <pasta> [--fonte FNT-001 ...]
  kb.py status      --base <pasta>
  kb.py descartar   --base <pasta> --confirmar

Fluxo: iniciar → extrair (gera a base) → Claude escreve 02-temas.md → cobertura → selar → verificar.

O extrair converte cada fonte em fontes/FNT-xxx-<nome>.md (texto literal, títulos, listas, tabelas em Markdown,
imagens linkadas e diagramas com estrutura em Mermaid) e gera 00-LEIA-PRIMEIRO, 01-fontes, 07-tabelas,
08-imagens-e-diagramas e 10-bases-importadas. Para o Claude fica só o 02-temas.md, escrito a partir de
_trabalho/sumario.md (títulos e começo de cada fonte), sem ler os documentos inteiros.

Garantia de não perda: o extrair guarda de forma permanente o .md de cada fonte, todas as tabelas em CSV completo
(fontes/tabelas/), as páginas sem texto como imagem (fontes/paginas/) e as imagens (midia/), com o SHA-256 de cada
arquivo em _apoio/extracao.json. O cobertura (e o selar) bloqueiam se algum desses arquivos sumiu ou foi alterado,
ou se uma fonte não teve o conteúdo guardado pelo script e não tem lacuna LAC declarada.
"""
import argparse
import base64
import csv
import datetime as dt
import email
import email.policy
import hashlib
import html
import io
import json
import os
import re
import shutil
import stat
import subprocess
import sys
import unicodedata
import urllib.parse
import zipfile
import zlib
from html.parser import HTMLParser
from pathlib import Path
import xml.etree.ElementTree as ET

CONTRATO = "1.1"
try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
except Exception:
    pass

# ---------------------------------------------------------------- classificação
IGNORAR_ARQ = re.compile(r"^(~\$.*|\.~lock\..*|thumbs\.db|desktop\.ini|\.ds_store|.*\.tmp|.*\.crdownload|.*\.partial)$", re.I)
IGNORAR_PASTAS = {".git", ".svn", ".hg", "__pycache__", "node_modules", ".venv", "venv", "$recycle.bin", ".trash", ".trashes"}

TIPOS = {}
for _t, _exts in {
    "texto": ".txt .md .markdown .rst .adoc .log .ini .cfg .conf .yaml .yml .toml .properties",
    "csv": ".csv .tsv",
    "json": ".json .jsonl",
    "xml": ".xml",
    "html": ".html .htm .xhtml .mht",
    "word": ".docx .docm .dotx",
    "excel": ".xlsx .xlsm .xltx",
    "powerpoint": ".pptx .pptm .ppsx .potx",
    "pdf": ".pdf",
    "odf": ".odt .ods .odp",
    "office-antigo": ".doc .xls .ppt .pps",
    "rtf": ".rtf",
    "email": ".eml",
    "email-outlook": ".msg",
    "imagem": ".png .jpg .jpeg .gif .bmp .tif .tiff .webp .heic",
    "svg": ".svg",
    "visio": ".vsdx",
    "drawio": ".drawio .dio",
    "compactado": ".zip",
    "compactado-outro": ".rar .7z .tar .gz .tgz .bz2",
    "audio-video": ".mp3 .wav .m4a .ogg .mp4 .mov .avi .mkv .webm .wmv",
}.items():
    for _e in _exts.split():
        TIPOS[_e] = _t

ID_RE = r"(?:FNT|TEM|ENT|TER|NUM|EVT|TAB|IMG|DGR|CNF|BXI|LAC)-\d{3,4}"
DONOS = {
    "FNT": "01-fontes", "TEM": "02-temas", "ENT": "03-entidades", "TER": "04-glossario",
    "NUM": "05-numeros", "EVT": "06-cronologia", "TAB": "07-tabelas", "IMG": "08-imagens-e-diagramas",
    "DGR": "08-imagens-e-diagramas", "CNF": "09-conflitos", "BXI": "10-bases-importadas", "LAC": "99-cobertura",
}
ABAS = [("01-fontes", "Fontes"), ("02-temas", "Temas"), ("03-entidades", "Entidades"), ("04-glossario", "Glossario"),
        ("05-numeros", "Numeros"), ("06-cronologia", "Cronologia"), ("07-tabelas", "Tabelas"),
        ("08-imagens-e-diagramas", "Imagens e diagramas"), ("09-conflitos", "Conflitos"),
        ("10-bases-importadas", "Bases importadas"), ("99-cobertura", "Lacunas")]


def agora():
    return dt.datetime.now().replace(microsecond=0).isoformat()


def hoje():
    return dt.date.today().isoformat()


def sha256_arquivo(p):
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for b in iter(lambda: f.read(1 << 20), b""):
            h.update(b)
    return h.hexdigest()


def slug(s, n=50):
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode()
    s = re.sub(r"[^a-zA-Z0-9]+", "-", s).strip("-").lower()
    return (s[:n].strip("-")) or "sem-nome"


def ler_json(p, padrao=None):
    p = Path(p)
    if p.exists():
        return json.loads(p.read_text(encoding="utf-8"))
    return padrao


def gravar_json(p, obj):
    p = Path(p)
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(obj, ensure_ascii=False, indent=2), encoding="utf-8")


def erro(msg):
    print("ERRO: " + msg, file=sys.stderr)
    sys.exit(2)


def tornar_gravavel(raiz):
    for d, ds, fs in os.walk(raiz):
        os.chmod(d, os.stat(d).st_mode | stat.S_IWRITE | stat.S_IREAD | stat.S_IEXEC)
        for f in fs:
            p = os.path.join(d, f)
            os.chmod(p, os.stat(p).st_mode | stat.S_IWRITE)


def somente_leitura(raiz):
    for d, ds, fs in os.walk(raiz, topdown=False):
        for f in fs:
            p = os.path.join(d, f)
            os.chmod(p, stat.S_IREAD | stat.S_IRGRP | stat.S_IROTH)
        if os.name != "nt":
            os.chmod(d, stat.S_IREAD | stat.S_IEXEC | stat.S_IRGRP | stat.S_IXGRP | stat.S_IROTH | stat.S_IXOTH)


def decodificar(b):
    for enc in ("utf-8-sig", "utf-16" if b[:2] in (b"\xff\xfe", b"\xfe\xff") else "utf-8", "cp1252", "latin-1"):
        try:
            return b.decode(enc)
        except Exception:
            continue
    return b.decode("utf-8", "replace")


def detectar_delim(txt, padrao=","):
    try:
        return csv.Sniffer().sniff(txt[:5000], ",;\t|").delimiter
    except Exception:
        return padrao


# ---------------------------------------------------------------- pastas da base
class KB:
    def __init__(self, pasta):
        self.raiz = Path(pasta).expanduser().resolve()
        self.nome = self.raiz.name
        self.reg_path = self.raiz / "versoes.json"

    def registro(self):
        return ler_json(self.reg_path, {"base": self.nome, "contrato": CONTRATO, "atual": None, "versoes": []})

    def seladas(self):
        if not self.raiz.exists():
            return []
        return sorted(d.name for d in self.raiz.iterdir() if d.is_dir() and re.fullmatch(r"v\d{3,4}", d.name))

    def rascunho(self):
        if not self.raiz.exists():
            return None
        r = [d for d in self.raiz.iterdir() if d.is_dir() and re.fullmatch(r"_rascunho-v\d{3,4}", d.name)]
        if len(r) > 1:
            erro("há mais de um rascunho em " + str(self.raiz))
        return r[0] if r else None

    def exigir_rascunho(self):
        r = self.rascunho()
        if not r:
            erro("não há rascunho aberto. Rode primeiro: kb.py iniciar <origem> --base " + str(self.raiz))
        return r

    def versao_rascunho(self):
        return self.exigir_rascunho().name.replace("_rascunho-", "")


ESTRUTURA = ["fontes", "temas", "dados", "midia", "importadas", "_apoio", "_trabalho"]


# ---------------------------------------------------------------- inventário
def eh_base(p):
    """Detecta base X-Ray dentro da origem. Retorna (tipo, pasta_a_importar) ou None."""
    leia = p / "00-LEIA-PRIMEIRO.md"
    if leia.exists():
        cab = leia.read_text(encoding="utf-8", errors="replace")[:2000]
        if "xray_versao" in cab:
            return ("base-xray", p)
        if "kb_versao" in cab:
            return ("base-kb", p)
    reg = p / "versoes.json"
    if reg.exists() and p.name.startswith("kb-"):
        try:
            atual = json.loads(reg.read_text(encoding="utf-8")).get("atual")
            if atual and (p / atual).is_dir():
                return ("base-kb", p / atual)
        except Exception:
            pass
    return None


def hash_pasta(p):
    h = hashlib.sha256()
    n = 0
    total = 0
    for f in sorted(x for x in p.rglob("*") if x.is_file()):
        h.update(f.relative_to(p).as_posix().encode())
        h.update(sha256_arquivo(f).encode())
        n += 1
        total += f.stat().st_size
    return h.hexdigest(), n, total


def extrair_conteiner(arq, tipo, destino):
    """Abre .zip e e-mails; devolve a pasta com os arquivos internos ou None."""
    destino.mkdir(parents=True, exist_ok=True)
    try:
        if tipo == "compactado":
            with zipfile.ZipFile(arq) as z:
                for m in z.infolist():
                    if m.is_dir():
                        continue
                    nome = m.filename
                    if m.flag_bits & 0x800 == 0:
                        try:
                            nome = m.filename.encode("cp437").decode("utf-8")
                        except Exception:
                            pass
                    alvo = (destino / nome).resolve()
                    if not str(alvo).startswith(str(destino.resolve())):
                        continue  # caminho perigoso dentro do zip
                    alvo.parent.mkdir(parents=True, exist_ok=True)
                    with z.open(m) as src, open(alvo, "wb") as dst:
                        shutil.copyfileobj(src, dst)
            return destino
        if tipo == "email":
            msg = email.message_from_bytes(Path(arq).read_bytes(), policy=email.policy.default)
            n = 0
            for parte in msg.iter_attachments():
                nome = parte.get_filename() or "anexo-%d" % (n + 1)
                dados = parte.get_payload(decode=True)
                if dados is None:
                    continue
                n += 1
                (destino / ("%02d-%s" % (n, re.sub(r'[\\/:*?"<>|]', "_", nome)))).write_bytes(dados)
            return destino if n else None
        if tipo == "email-outlook":
            try:
                import extract_msg  # type: ignore
            except ImportError:
                return None
            m = extract_msg.Message(str(arq))
            n = 0
            for a in m.attachments:
                dados = getattr(a, "data", None)
                if not isinstance(dados, (bytes, bytearray)):
                    continue
                n += 1
                nome = a.longFilename or a.shortFilename or "anexo-%d" % n
                (destino / ("%02d-%s" % (n, re.sub(r'[\\/:*?"<>|]', "_", nome)))).write_bytes(dados)
            return destino if n else None
    except Exception as e:
        print("  aviso: não foi possível abrir %s (%s)" % (arq, e))
    return None


def varrer(origem, kb_raiz, trabalho):
    """Lista todas as fontes. Retorna lista de dicts (sem IDs)."""
    itens = []

    def add_arquivo(f, rel, prof):
        ext = f.suffix.lower()
        tipo = TIPOS.get(ext, "outro")
        st = f.stat()
        it = {"caminho": rel, "tipo": tipo, "ext": ext, "bytes": st.st_size, "sha256": sha256_arquivo(f),
              "modificado": dt.datetime.fromtimestamp(st.st_mtime).replace(microsecond=0).isoformat(),
              "_local": str(f)}
        itens.append(it)
        if tipo in ("compactado", "email", "email-outlook") and prof < 3:
            dest = trabalho / "conteineres" / it["sha256"][:16]
            pasta = extrair_conteiner(f, tipo, dest)
            if pasta:
                # um .zip que contém uma base X-Ray inteira é importado como base, não arquivo por arquivo
                filhos = [c for c in pasta.iterdir()]
                cand = [pasta] + ([filhos[0]] if len(filhos) == 1 and filhos[0].is_dir() else [])
                base_zip = next((eh_base(c) for c in cand if eh_base(c)), None)
                if base_zip:
                    it["tipo"] = base_zip[0]
                    it["_local"] = str(base_zip[1])
                    it["arquivos_internos"] = sum(1 for q in base_zip[1].rglob("*") if q.is_file())
                    it["zip_original"] = True
                    return
                it["conteiner"] = True
                andar(pasta, rel + "!", prof + 1)

    def andar(base, prefixo, prof):
        for d, ds, fs in os.walk(base):
            dp = Path(d)
            ds[:] = sorted(x for x in ds if x.lower() not in IGNORAR_PASTAS and not x.startswith("_rascunho-"))
            # não ler a própria base nem bases dentro da origem como arquivos soltos
            manter = []
            for x in ds:
                sub = dp / x
                try:
                    if sub.resolve() == kb_raiz or kb_raiz in sub.resolve().parents:
                        continue
                except Exception:
                    pass
                b = eh_base(sub)
                if b:
                    tipo, pasta = b
                    hsh, n, total = hash_pasta(pasta)
                    rel = prefixo + "/" + sub.relative_to(base).as_posix() if prefixo else sub.relative_to(base).as_posix()
                    itens.append({"caminho": rel + "/", "tipo": tipo, "ext": "", "bytes": total, "sha256": hsh,
                                  "arquivos_internos": n, "modificado": None, "_local": str(pasta)})
                    continue
                manter.append(x)
            ds[:] = manter
            for f in sorted(fs):
                if IGNORAR_ARQ.match(f):
                    continue
                fp = dp / f
                if not fp.is_file():
                    continue
                r = fp.relative_to(base).as_posix()
                add_arquivo(fp, (prefixo + "/" + r) if prefixo else r, prof)

    origem = Path(origem)
    if origem.is_file():
        add_arquivo(origem, origem.name, 0)
    else:
        b = eh_base(origem)
        if b:
            hsh, n, total = hash_pasta(b[1])
            itens.append({"caminho": origem.name + "/", "tipo": b[0], "ext": "", "bytes": total, "sha256": hsh,
                          "arquivos_internos": n, "modificado": None, "_local": str(b[1])})
        else:
            andar(origem, "", 0)
    return itens


def atribuir_ids(itens, anterior):
    """IDs FNT estáveis entre versões: mesmo caminho → mesmo ID; mesmo conteúdo em outro caminho → mesmo ID (movida)."""
    ant = [f for f in (anterior or []) if f.get("situacao") != "removida"]
    por_caminho = {f["caminho"]: f for f in ant}
    usados = set()
    maior = max([int(f["id"][4:]) for f in (anterior or [])] + [0])
    pend = []
    for it in itens:
        a = por_caminho.get(it["caminho"])
        if a and a["id"] not in usados:
            it["id"] = a["id"]
            usados.add(a["id"])
            it["situacao"] = "inalterada" if a["sha256"] == it["sha256"] else "alterada"
        else:
            pend.append(it)
    por_hash = {}
    for f in ant:
        if f["id"] not in usados:
            por_hash.setdefault(f["sha256"], []).append(f)
    for it in pend:
        cand = por_hash.get(it["sha256"])
        if cand:
            a = cand.pop(0)
            it["id"] = a["id"]
            usados.add(a["id"])
            it["situacao"] = "movida"
            it["caminho_anterior"] = a["caminho"]
        else:
            maior += 1
            it["id"] = "FNT-%03d" % maior
            it["situacao"] = "nova"
    removidas = []
    for f in ant:
        if f["id"] not in usados:
            r = {k: v for k, v in f.items() if not k.startswith("_")}
            r["situacao"] = "removida"
            removidas.append(r)
    return sorted(itens + removidas, key=lambda x: x["id"])


def atualizar_versao_textos(rasc, base, v_ant, v_nova):
    for f in rasc.rglob("*.md"):
        if "importadas" in f.relative_to(rasc).parts:
            continue
        t = f.read_text(encoding="utf-8")
        t2 = re.sub(r'(?m)^versao:\s*"?v\d+"?\s*$', 'versao: "%s"' % v_nova, t, count=1)
        t2 = re.sub(r'(?m)^gerado_em:\s*"?[\d-]+"?\s*$', 'gerado_em: "%s"' % hoje(), t2, count=1)
        t2 = t2.replace("%s@%s" % (base, v_ant), "%s@%s" % (base, v_nova))
        if t2 != t:
            f.write_text(t2, encoding="utf-8")


def cmd_iniciar(a):
    kb = KB(a.base)
    if not re.fullmatch(r"kb-[a-z0-9]+(-[a-z0-9]+)*", kb.nome):
        erro("o nome da pasta deve seguir o padrão kb-<nome> (minúsculas, números e hífens): " + kb.nome)
    origem = Path(a.origem).expanduser().resolve()
    if not origem.exists():
        erro("origem não encontrada: " + str(origem))
    if origem == kb.raiz or kb.raiz in origem.parents:
        erro("a origem não pode ser a própria base nem estar dentro dela")
    kb.raiz.mkdir(parents=True, exist_ok=True)
    reg = kb.registro()
    seladas = kb.seladas()
    ant = reg.get("atual") or (seladas[-1] if seladas else None)
    rasc = kb.rascunho()
    if rasc:
        print("Retomando rascunho existente: %s" % rasc.name)
        info = ler_json(rasc / "_apoio" / "rascunho.json", {})
        ant = info.get("anterior")
        do_zero = info.get("do_zero", False)
    else:
        num = (int(seladas[-1][1:]) if seladas else 0) + 1
        nova = "v%03d" % num
        rasc = kb.raiz / ("_rascunho-" + nova)
        formato_antigo = bool(ant) and (kb.raiz / ant / "fontes" / "integral").exists()
        do_zero = bool(a.do_zero) or not ant or formato_antigo
        if ant and not do_zero:
            shutil.copytree(kb.raiz / ant, rasc, ignore=shutil.ignore_patterns("SELO.json", "manifesto.json"))
            tornar_gravavel(rasc)
            atualizar_versao_textos(rasc, kb.nome, ant, nova)
            # os .md gerados pelo script mudaram só no número da versão: os hashes de conferência são refeitos
            ex = ler_json(rasc / "_apoio" / "extracao.json", {})
            for e in ex.values():
                for rel in list(e.get("guardado", {})):
                    if (rasc / rel).exists():
                        e["guardado"][rel] = sha256_arquivo(rasc / rel)
            gravar_json(rasc / "_apoio" / "extracao.json", ex)
            print("Rascunho %s criado como cópia de %s (só o que mudou precisa ser refeito)." % (nova, ant))
        else:
            rasc.mkdir(parents=True)
            if formato_antigo and not a.do_zero:
                print("A versão %s foi feita por uma versão anterior do Builder: a %s começa do zero "
                      "(os IDs das fontes continuam os mesmos)." % (ant, nova))
            print("Rascunho %s criado do zero." % nova)
        for s in ESTRUTURA:
            (rasc / s).mkdir(parents=True, exist_ok=True)
        gravar_json(rasc / "_apoio" / "rascunho.json", {
            "base": kb.nome, "versao": nova, "anterior": ant, "do_zero": do_zero, "iniciado_em": agora(),
            "origem": str(origem), "origem_url": a.origem_url})
    versao = rasc.name.replace("_rascunho-", "")
    trabalho = rasc / "_trabalho"
    shutil.rmtree(trabalho / "conteineres", ignore_errors=True)
    print("Lendo a origem: %s" % origem)
    itens = varrer(origem, kb.raiz, trabalho)
    inv_ant = ler_json(kb.raiz / ant / "_apoio" / "inventario.json", {}).get("fontes") if ant else None
    fontes = atribuir_ids(itens, inv_ant)
    info = ler_json(rasc / "_apoio" / "rascunho.json", {})
    info.update({"origem": str(origem), "origem_url": a.origem_url or info.get("origem_url")})
    gravar_json(rasc / "_apoio" / "rascunho.json", info)
    gravar_json(rasc / "_apoio" / "inventario.json", {
        "base": kb.nome, "versao": versao, "anterior": ant, "origem": str(origem),
        "origem_url": info.get("origem_url"), "gerado_em": agora(), "fontes": fontes})
    resumo_inventario(fontes, versao, ant, do_zero)


def resumo_inventario(fontes, versao, ant, do_zero):
    from collections import Counter
    ativas = [f for f in fontes if f["situacao"] != "removida"]
    print("\n== Inventário %s (anterior: %s) ==" % (versao, ant or "nenhuma"))
    print("Fontes ativas: %d  |  tamanho: %.1f MB" % (len(ativas), sum(f["bytes"] or 0 for f in ativas) / 1e6))
    print("Por tipo: " + ", ".join("%s=%d" % kv for kv in Counter(f["tipo"] for f in ativas).most_common()))
    print("Situação: " + ", ".join("%s=%d" % kv for kv in Counter(f["situacao"] for f in fontes).most_common()))
    for s in ("nova", "alterada", "movida", "removida"):
        l = [f for f in fontes if f["situacao"] == s]
        if l and ant:
            print("\n%s (%d):" % (s.upper(), len(l)))
            for f in l[:40]:
                print("  %s  %s%s" % (f["id"], f["caminho"], ("  (antes: %s)" % f["caminho_anterior"]) if s == "movida" else ""))
            if len(l) > 40:
                print("  ... e mais %d" % (len(l) - 40))
    bases = [f for f in ativas if f["tipo"].startswith("base-")]
    if bases:
        print("\nBases estruturadas encontradas (serão importadas inteiras): " + ", ".join("%s %s" % (f["id"], f["caminho"]) for f in bases))
    sem = [f for f in ativas if f["tipo"] in ("audio-video", "compactado-outro", "outro")]
    if sem:
        print("\nSem extração automática (%d): leitura manual ou lacuna LAC." % len(sem))
    print("\nPróximo passo: kb.py extrair --base <pasta>%s" % ("" if not ant or do_zero else "  (só novas/alteradas; --todos para tudo)"))


# ---------------------------------------------------------------- extração
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
V = "{urn:schemas-microsoft-com:vml}"
RELNS = "{http://schemas.openxmlformats.org/package/2006/relationships}"


def ler_rels(z, caminho_rels, base_dir):
    rels = {}
    if caminho_rels not in z.namelist():
        return rels
    for r in ET.fromstring(z.read(caminho_rels)).iter(RELNS + "Relationship"):
        alvo = r.get("Target", "")
        if r.get("TargetMode") == "External":
            rels[r.get("Id")] = ("externo", alvo)
            continue
        rels[r.get("Id")] = ("interno", os.path.normpath(os.path.join(base_dir, alvo)).replace("\\", "/").lstrip("/"))
    return rels


LIMITE_LINHAS_MD = 400   # linhas de cada tabela mostradas no .md; o CSV guarda todas


def celula_md(c):
    return str(c if c is not None else "").replace("\r", "").replace("|", "\\|").replace("\n", "<br>").strip()


def cerca(texto, linguagem=""):
    """Bloco de código Markdown que não quebra com crases dentro do texto."""
    f = "```"
    while f in texto:
        f += "`"
    return "%s%s\n%s\n%s" % (f, linguagem, texto.rstrip("\n"), f)


def rotulo_mermaid(s):
    s = " ".join((s or "").split())
    if len(s) > 200:
        s = s[:199] + "…"
    for a, b in (("#", "#35;"), ('"', "#quot;"), ("<", "#lt;"), (">", "#gt;")):
        s = s.replace(a, b)
    return s or " "


def mermaid(nos, ligs, direcao="TD"):
    ids = {k: "n%d" % i for i, k in enumerate(nos, 1)}
    out = ["```mermaid", "flowchart " + direcao]
    out += ['    %s["%s"]' % (ids[k], rotulo_mermaid(v)) for k, v in nos.items()]
    for a, b, r in ligs:
        r = " ".join((r or "").split())
        out.append('    %s -->%s %s' % (ids[a], ('|"%s"|' % rotulo_mermaid(r)) if r else "", ids[b]))
    out.append("```")
    return "\n".join(out)


class Extr:
    def __init__(self):
        self.texto = []
        self.tabelas = []     # (nome, linhas)
        self.imagens = []     # (chave, nome, bytes)
        self.alertas = []
        self.paginas = None
        self.visual = []      # páginas/slides que precisam de leitura visual
        self.paginas_imagem = []  # páginas que são uma imagem inteira (slide exportado)
        self.paginas_sem_texto = []    # páginas de PDF sem texto (digitalizadas)
        self.paginas_guardadas = []    # dessas, as que foram guardadas como imagem em fontes/paginas/
        self.importada = None          # base importada: {"pasta": ..., "arquivos": n}
        self.diagramas = []            # (local, nos, ligacoes) → Mermaid
        self.status = "ok"

    def img(self, chave, nome, dados):
        self.imagens.append((chave, nome, dados))
        return "{{IMG:%s}}" % chave

    def tabela(self, nome, linhas):
        linhas = [[("" if c is None else str(c)) for c in l] for l in linhas]
        while linhas and not any(x.strip() for x in linhas[-1]):
            linhas.pop()
        if not linhas:
            return ""
        self.tabelas.append((nome, linhas))
        n = len(self.tabelas)
        ncol = max(len(l) for l in linhas)
        if not ncol:
            return ""
        def fila(l):
            return "| " + " | ".join(celula_md(c) or " " for c in l + [""] * (ncol - len(l))) + " |"
        out = ["", "**Tabela %d — %s** (%d linhas × %d colunas · [CSV completo]({{CSV:%d}}))" % (n, celula_md(nome), len(linhas), ncol, n), "",
               fila(linhas[0]), "|" + "---|" * ncol]
        out += [fila(l) for l in linhas[1:LIMITE_LINHAS_MD + 1]]
        if len(linhas) > LIMITE_LINHAS_MD + 1:
            out += ["", "*… %d linhas no total: as demais estão no [CSV completo]({{CSV:%d}}).*" % (len(linhas), n)]
        return "\n".join(out + [""])

    def diagrama(self, local, nos, ligs):
        """Registra um diagrama com estrutura (formas e ligações) para virar Mermaid. Devolve o marcador."""
        ligs = [(a, b, r) for a, b, r in ligs if a in nos and b in nos]
        if not ligs:
            return ""
        usados = {a for a, _, _ in ligs} | {b for _, b, _ in ligs}
        self.diagramas.append((local, {k: v for k, v in nos.items() if k in usados}, ligs))
        return "{{DGR:%d}}" % len(self.diagramas)


def ext_docx(path, x):
    with zipfile.ZipFile(path) as z:
        rels = ler_rels(z, "word/_rels/document.xml.rels", "word")

        def par_texto(p):
            partes = []
            for el in p.iter():
                if el.tag == W + "t":
                    partes.append(el.text or "")
                elif el.tag == W + "tab":
                    partes.append("\t")
                elif el.tag in (W + "br", W + "cr"):
                    partes.append("\n")
                elif el.tag == A + "blip" or el.tag == V + "imagedata":
                    rid = el.get(R + "embed") or el.get(R + "id")
                    r = rels.get(rid)
                    if r and r[0] == "interno" and r[1] in z.namelist():
                        partes.append(" " + x.img(r[1], os.path.basename(r[1]), z.read(r[1])) + " ")
            return "".join(partes)

        def estilo(p):
            ps = p.find(W + "pPr/" + W + "pStyle")
            v = ps.get(W + "val") if ps is not None else ""
            m = re.search(r"(?:heading|ttulo|titulo|título|titre|berschrift)\s*(\d)", v or "", re.I)
            if m:
                return "#" * min(int(m.group(1)) + 1, 6) + " "
            if re.search(r"^(title|ttulo|titulo)$", v or "", re.I):
                return "## "
            if p.find(W + "pPr/" + W + "numPr") is not None or re.search(r"^(list|lista)", v or "", re.I):
                return "- "
            return ""

        def tabela(tbl, n):
            linhas = []
            for tr in tbl.findall(W + "tr"):
                linha = []
                for tc in tr.findall(W + "tc"):
                    linha.append(" / ".join(t for t in (par_texto(p).strip() for p in tc.iter(W + "p")) if t))
                linhas.append(linha)
            return x.tabela("tabela %d do documento" % n, linhas)

        def corpo(xml_nome, titulo=None):
            if xml_nome not in z.namelist():
                return
            raiz = ET.fromstring(z.read(xml_nome))
            body = raiz.find(W + "body")
            if body is None:
                body = raiz
            blocos = []
            nt = 0
            for el in body:
                if el.tag == W + "p":
                    t = par_texto(el)
                    if t.strip():
                        blocos.append(estilo(el) + t)
                elif el.tag == W + "tbl":
                    nt += 1
                    blocos.append(tabela(el, nt))
                elif el.tag == W + "sdt":
                    for p in el.iter(W + "p"):
                        t = par_texto(p)
                        if t.strip():
                            blocos.append(t)
            if blocos:
                if titulo:
                    x.texto.append("\n## " + titulo)
                x.texto.append("\n\n".join(blocos))

        corpo("word/document.xml")
        for nome in sorted(n for n in z.namelist() if re.match(r"word/(header|footer)\d*\.xml", n)):
            corpo(nome, "Cabeçalho/rodapé (%s)" % os.path.basename(nome))
        for nome, tit in (("word/footnotes.xml", "Notas de rodapé"), ("word/endnotes.xml", "Notas de fim")):
            if nome in z.namelist():
                ts = [par_texto(p) for p in ET.fromstring(z.read(nome)).iter(W + "p")]
                ts = [t for t in ts if t.strip()]
                if ts:
                    x.texto.append("\n## %s\n" % tit + "\n".join(ts))
        if "word/comments.xml" in z.namelist():
            out = []
            for c in ET.fromstring(z.read("word/comments.xml")).iter(W + "comment"):
                t = " ".join(par_texto(p) for p in c.iter(W + "p")).strip()
                out.append("- [%s, %s] %s" % (c.get(W + "author", "?"), (c.get(W + "date") or "")[:10], t))
            if out:
                x.texto.append("\n## Comentários do documento\n" + "\n".join(out))
        core = "docProps/core.xml"
        if core in z.namelist():
            meta = {el.tag.split("}")[1]: (el.text or "") for el in ET.fromstring(z.read(core))}
            m = "; ".join("%s: %s" % (k, v) for k, v in meta.items() if v.strip())
            if m:
                x.texto.insert(0, "> **Metadados do arquivo:** " + celula_md(m) + "\n")


def ext_pptx(path, x):
    with zipfile.ZipFile(path) as z:
        nomes = z.namelist()
        prel = ler_rels(z, "ppt/_rels/presentation.xml.rels", "ppt")
        pres = ET.fromstring(z.read("ppt/presentation.xml"))
        slides = []
        for s in pres.iter(P + "sldId"):
            r = prel.get(s.get(R + "id"))
            if r:
                slides.append((r[1], s.get("show") == "0"))
        if not slides:
            slides = [(n, False) for n in sorted((n for n in nomes if re.match(r"ppt/slides/slide\d+\.xml$", n)),
                                                 key=lambda n: int(re.findall(r"\d+", n)[-1]))]
        x.paginas = len(slides)
        for i, (sp, oculto) in enumerate(slides, 1):
            rels = ler_rels(z, os.path.dirname(sp) + "/_rels/" + os.path.basename(sp) + ".rels", os.path.dirname(sp))
            raiz = ET.fromstring(z.read(sp))
            titulo = ""
            linhas = []
            formas = 0
            nos_slide = {}
            ligs_slide = []

            def andar(el):
                nonlocal titulo, formas
                if el.tag == A + "tbl":
                    rows = [[" ".join((t.text or "") for t in tc.iter(A + "t")).strip() for tc in tr.findall(A + "tc")]
                            for tr in el.findall(A + "tr")]
                    linhas.append(x.tabela("slide %d" % i, rows))
                    return
                if el.tag == P + "sp":
                    formas += 1
                    ph = el.find(".//" + P + "ph")
                    tx = el.find(P + "txBody")
                    cnv = el.find("*/" + P + "cNvPr")
                    ps = []
                    if tx is not None:
                        for p in tx.findall(A + "p"):
                            t = "".join((r.text or "") for r in p.iter(A + "t"))
                            if t.strip():
                                nivel = p.find(A + "pPr")
                                lvl = int(nivel.get("lvl", "0")) if nivel is not None else 0
                                ps.append((lvl, t))
                    if cnv is not None:
                        nos_slide[cnv.get("id")] = " ".join(t for _, t in ps)
                    if ps:
                        if ph is not None and ph.get("type") in ("title", "ctrTitle") and not titulo:
                            titulo = " ".join(t for _, t in ps).strip()
                        else:
                            linhas.append("\n".join("  " * lvl + "- " + t.strip() for lvl, t in ps))
                    return
                if el.tag == P + "pic":
                    cnv = el.find("*/" + P + "cNvPr")
                    if cnv is not None:
                        nos_slide[cnv.get("id")] = "[imagem] " + (cnv.get("descr") or cnv.get("name") or "")
                if el.tag == A + "blip":
                    r = rels.get(el.get(R + "embed"))
                    if r and r[0] == "interno" and r[1] in nomes:
                        linhas.append(x.img(r[1], os.path.basename(r[1]), z.read(r[1])))
                    return
                if el.tag == P + "cxnSp":
                    formas += 1
                    cc = el.find("*/" + P + "cNvCxnSpPr")
                    st = cc.find(A + "stCxn") if cc is not None else None
                    en = cc.find(A + "endCxn") if cc is not None else None
                    if st is not None and en is not None:
                        ligs_slide.append((st.get("id"), en.get("id"), " ".join((t.text or "") for t in el.iter(A + "t"))))
                for c in el:
                    andar(c)

            andar(raiz)
            linhas.append(x.diagrama("slide %d" % i, nos_slide, ligs_slide))
            for r in rels.values():
                if r[0] == "interno" and "/charts/" in r[1] and r[1] in nomes:
                    ts = [t.text for t in ET.fromstring(z.read(r[1])).iter() if t.tag.endswith("}v") or t.tag.endswith("}t")]
                    linhas.append("> **Gráfico no slide** — valores e rótulos: %s" % celula_md("; ".join(t for t in ts if t)))
                    x.visual.append("slide %d (gráfico)" % i)
                if r[0] == "interno" and "/diagrams/data" in r[1] and r[1] in nomes:
                    ts = [t.text for t in ET.fromstring(z.read(r[1])).iter(A + "t") if t.text]
                    linhas.append("> **SmartArt no slide:** %s" % celula_md(" | ".join(ts)))
                    linhas.append(x.diagrama("slide %d (SmartArt)" % i, *smartart(z.read(r[1]))))
                    x.visual.append("slide %d (SmartArt)" % i)
            if formas >= 6:
                x.visual.append("slide %d (%d formas — possível diagrama)" % (i, formas))
            x.texto.append("\n## Slide %d%s%s\n%s" % (i, " — " + titulo if titulo else "", " (oculto)" if oculto else "",
                                                      "\n\n".join(l for l in linhas if l)))
            notas = [r[1] for r in rels.values() if r[0] == "interno" and "notesSlide" in r[1]]
            for n in notas:
                if n in nomes:
                    ts = []
                    for sp_ in ET.fromstring(z.read(n)).iter(P + "sp"):
                        ph = sp_.find(".//" + P + "ph")
                        if ph is not None and ph.get("type") in ("sldNum", "sldImg"):
                            continue
                        for p in sp_.iter(A + "p"):
                            t = "".join((r.text or "") for r in p.iter(A + "t"))
                            if t.strip():
                                ts.append(t)
                    if ts:
                        x.texto.append("### Notas do slide %d\n%s" % (i, "\n".join(ts)))


DGM = "{http://schemas.openxmlformats.org/drawingml/2006/diagram}"


def smartart(dados):
    """Árvore de um SmartArt (modelo de dados): nós com texto e ligações pai → filho."""
    raiz = ET.fromstring(dados)
    nos = {}
    for pt in raiz.iter(DGM + "pt"):
        if (pt.get("type") or "node") == "node":
            nos[pt.get("modelId")] = " ".join("".join((t.text or "") for t in pt.iter(A + "t")).split())
    ligs = [(c.get("srcId"), c.get("destId"), "") for c in raiz.iter(DGM + "cxn")
            if (c.get("type") or "parOf") == "parOf" and c.get("srcId") in nos and c.get("destId") in nos]
    return nos, ligs


def fmt_valor(v):
    if v is None:
        return ""
    if isinstance(v, bool):
        return "VERDADEIRO" if v else "FALSO"
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() and abs(v) < 1e15 else repr(v)
    if isinstance(v, (dt.datetime, dt.date, dt.time)):
        s = v.isoformat()
        return s[:-9] if s.endswith("T00:00:00") else s
    return str(v)


def ext_xlsx(path, x):
    try:
        import openpyxl  # type: ignore
    except ImportError:
        x.status = "falhou"
        x.alertas.append("openpyxl não instalado (pip install openpyxl)")
        return
    wb = openpyxl.load_workbook(path, data_only=True, read_only=False)
    wf = None
    try:
        if os.path.getsize(path) < 30e6:
            wf = openpyxl.load_workbook(path, data_only=False, read_only=False)
    except Exception:
        wf = None
    x.paginas = len(wb.sheetnames)
    for ws in wb.worksheets:
        est = " (%s)" % ("oculta" if ws.sheet_state != "visible" else "") if ws.sheet_state != "visible" else ""
        wsf = wf[ws.title] if wf is not None and ws.title in wf.sheetnames else None
        linhas = [[fmt_valor(c) for c in r] for r in ws.iter_rows(values_only=True)]
        if wsf is not None:
            # fórmula sem valor calculado guardado no arquivo: mostra a fórmula para não perder a informação
            for r_i, r in enumerate(wsf.iter_rows(values_only=True)):
                for c_i, v in enumerate(r):
                    if isinstance(v, str) and v.startswith("=") and r_i < len(linhas) and c_i < len(linhas[r_i]) and linhas[r_i][c_i] == "":
                        linhas[r_i][c_i] = v
        while linhas and not any(linhas[-1]):
            linhas.pop()
        if linhas:
            ncol = max((max((i + 1 for i, c in enumerate(l) if c), default=0) for l in linhas), default=0)
            linhas = [l[:ncol] for l in linhas]
        cab = "\n## Aba \"%s\"%s — dimensão %s" % (ws.title, est, ws.dimensions)
        x.texto.append(cab)
        if ws.merged_cells.ranges:
            x.texto.append("Células mescladas: " + ", ".join(str(r) for r in list(ws.merged_cells.ranges)) + "\n")
        if linhas:
            x.texto.append(x.tabela("aba %s" % ws.title, linhas))
        else:
            x.texto.append("*(aba vazia)*")
        coms = []
        formulas = []
        for row in ws.iter_rows():
            for c in row:
                if c.comment:
                    coms.append("- %s: %s" % (c.coordinate, c.comment.text.strip()))
        if wsf is not None:
            for row in wsf.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and c.value.startswith("="):
                        formulas.append([c.coordinate, c.value, fmt_valor(ws[c.coordinate].value)])
        if coms:
            x.texto.append("Comentários de células:\n\n" + "\n".join(coms))
        if formulas:
            x.tabela("fórmulas da aba %s" % ws.title, [["celula", "formula", "valor_calculado"]] + formulas)
            x.texto.append("%d fórmulas nesta aba ([lista completa]({{CSV:%d}})):\n" % (len(formulas), len(x.tabelas)))
            for f in formulas[:60]:
                x.texto.append("- `%s` = `%s` → %s" % (f[0], f[1].replace("`", "'"), celula_md(f[2])))
    with zipfile.ZipFile(path) as z:
        for n in z.namelist():
            if n.startswith("xl/media/"):
                x.texto.append("\nImagem na pasta de trabalho: " + x.img(n, os.path.basename(n), z.read(n)))
            if re.match(r"xl/charts/chart\d+\.xml", n):
                ts = [t.text for t in ET.fromstring(z.read(n)).iter() if (t.tag.endswith("}t") or t.tag.endswith("}f")) and t.text]
                x.texto.append("\n> **Gráfico %s** — títulos e referências: %s" % (os.path.basename(n), celula_md("; ".join(ts))))
                x.visual.append("gráfico %s" % os.path.basename(n))


def ext_pdf(path, x, paginas_dest, fid):
    textos = None
    try:
        from pypdf import PdfReader  # type: ignore
        rd = PdfReader(str(path))
        if rd.is_encrypted:
            try:
                rd.decrypt("")
            except Exception:
                x.status = "falhou"
                x.alertas.append("PDF protegido por senha")
                return
        textos = []
        for i, pg in enumerate(rd.pages, 1):
            try:
                textos.append(pg.extract_text() or "")
            except Exception as e:
                textos.append("")
                x.alertas.append("p.%d: %s" % (i, e))
            try:
                imgs = list(pg.images)
                try:
                    pw, ph = float(pg.mediabox.width), float(pg.mediabox.height)
                except Exception:
                    pw = ph = 0
                for im in imgs:
                    chave = "p%d-%s" % (i, im.name)
                    marca = x.img(chave, "p%d-%s" % (i, im.name), im.data)
                    inteira = False
                    try:
                        iw, ih = im.image.size
                        inteira = (len(imgs) == 1 and pw and ph and iw >= 800
                                   and abs((iw / ih) - (pw / ph)) <= 0.03 * (pw / ph))
                    except Exception:
                        pass
                    if inteira:
                        x.paginas_imagem.append(i)
                        marca = marca.replace("}}", "|PAGINA}}")
                    textos[-1] += "\n" + marca
            except Exception:
                pass
    except ImportError:
        pass
    except Exception as e:
        x.alertas.append("pypdf: %s" % e)
    if textos is None and shutil.which("pdftotext"):
        out = subprocess.run(["pdftotext", "-layout", str(path), "-"], capture_output=True)
        textos = decodificar(out.stdout).split("\f")
        if textos and not textos[-1].strip():
            textos.pop()
    if textos is None:
        x.status = "falhou"
        x.alertas.append("sem leitor de PDF (pip install pypdf, ou instale Poppler)")
        return
    x.paginas = len(textos)
    inicio = len(x.texto)
    for i, t in enumerate(textos, 1):
        limpo = re.sub(r"\{\{IMG:[^}]+\}\}", "", t).strip()
        if len(limpo) < 40:
            x.visual.append("p.%d (pouco ou nenhum texto — digitalizada ou só imagem)" % i)
            x.paginas_sem_texto.append(i)
        x.texto.append("\n## Página %d\n%s" % (i, t.strip()))
    if x.paginas_sem_texto:
        # Garantia de não perda: toda página sem texto é guardada como imagem, de forma permanente.
        shutil.rmtree(paginas_dest, ignore_errors=True)
        feitos = renderizar_pdf(path, paginas_dest, x.paginas_sem_texto)
        x.paginas_guardadas = sorted(int(re.search(r"p-(\d+)", q.stem).group(1)) for q in feitos)
        for i in x.paginas_sem_texto:
            if i in x.paginas_guardadas:
                x.texto[inicio + i - 1] += "\n\n![Página %d sem texto (imagem da página)](paginas/%s/p-%03d.png)" % (i, fid, i)
            else:
                x.texto[inicio + i - 1] += "\n\n*Página sem texto: não foi possível guardar a imagem desta página.*"
        if len(x.paginas_guardadas) < len(x.paginas_sem_texto):
            x.alertas.append("páginas sem texto não guardadas (instale Poppler/pdftoppm ou pypdfium2): %s" % ", ".join(
                str(i) for i in x.paginas_sem_texto if i not in x.paginas_guardadas))


def renderizar_pdf(pdf, dest, paginas):
    dest.mkdir(parents=True, exist_ok=True)
    feitos = []
    if shutil.which("pdftoppm"):
        for p in paginas:
            pref = dest / ("p-%03d" % p)
            subprocess.run(["pdftoppm", "-r", "110", "-png", "-singlefile", "-f", str(p), "-l", str(p), str(pdf), str(pref)],
                           capture_output=True)
            if pref.with_suffix(".png").exists():
                feitos.append(pref.with_suffix(".png"))
        return feitos
    try:
        import pypdfium2 as pdfium  # type: ignore
        doc = pdfium.PdfDocument(str(pdf))
        for p in paginas:
            if 1 <= p <= len(doc):
                img = doc[p - 1].render(scale=110 / 72).to_pil()
                alvo = dest / ("p-%03d.png" % p)
                img.save(alvo)
                feitos.append(alvo)
    except Exception:
        pass
    return feitos


def ext_odf(path, x):
    TX = "{urn:oasis:names:tc:opendocument:xmlns:text:1.0}"
    TB = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
    DR = "{urn:oasis:names:tc:opendocument:xmlns:drawing:1.0}"
    XL = "{http://www.w3.org/1999/xlink}"
    with zipfile.ZipFile(path) as z:
        raiz = ET.fromstring(z.read("content.xml"))

        def texto(el):
            return "".join(el.itertext()).strip()

        def andar(el):
            for c in el:
                if c.tag == TX + "h":
                    x.texto.append("#" * min(int(c.get(TX + "outline-level", "1")) + 1, 6) + " " + texto(c))
                elif c.tag == TX + "p":
                    t = texto(c)
                    if t:
                        x.texto.append(t)
                    for im in c.iter(DR + "image"):
                        h = im.get(XL + "href", "")
                        if h in z.namelist():
                            x.texto.append(x.img(h, os.path.basename(h), z.read(h)))
                elif c.tag == TB + "table":
                    linhas = []
                    for tr in c.iter(TB + "table-row"):
                        rep = min(int(tr.get(TB + "number-rows-repeated", "1")), 50)
                        linha = []
                        for tc in tr:
                            if tc.tag in (TB + "table-cell", TB + "covered-table-cell"):
                                n = min(int(tc.get(TB + "number-columns-repeated", "1")), 50)
                                linha += [texto(tc)] * n
                        while linha and not linha[-1]:
                            linha.pop()
                        linhas += [linha] * rep if linha else []
                    x.texto.append("\n### Tabela/aba \"%s\"\n" % c.get(TB + "name", "") + x.tabela("tabela %s" % c.get(TB + "name", ""), linhas))
                elif c.tag == DR + "page":
                    x.texto.append("\n## Slide \"%s\"" % c.get(DR + "name", ""))
                    andar(c)
                else:
                    andar(c)

        andar(raiz)


def converter_soffice(path, trabalho, formato):
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        for cand in (r"C:\Program Files\LibreOffice\program\soffice.exe", r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
                     "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
            if os.path.exists(cand):
                exe = cand
    if not exe:
        return None
    dest = trabalho / "convertidos"
    dest.mkdir(parents=True, exist_ok=True)
    subprocess.run([exe, "--headless", "--convert-to", formato, "--outdir", str(dest), str(path)], capture_output=True, timeout=300)
    alvo = dest / (Path(path).stem + "." + formato.split(":")[0])
    return alvo if alvo.exists() else None


class HTMLTexto(HTMLParser):
    def __init__(self, x):
        super().__init__(convert_charrefs=True)
        self.x = x
        self.out = []
        self.pular = 0
        self.tab = None
        self.linha = None
        self.cel = None

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        if tag in ("script", "style", "noscript"):
            self.pular += 1
        elif re.fullmatch(r"h[1-6]", tag):
            self.out.append("\n" + "#" * min(int(tag[1]) + 1, 6) + " ")
        elif tag in ("p", "div", "br", "li", "tr", "section", "article"):
            self.out.append("\n- " if tag == "li" else "\n")
        elif tag == "table":
            self.tab = []
        elif tag == "tr" and self.tab is not None:
            self.linha = []
        elif tag in ("td", "th") and self.linha is not None:
            self.cel = []
        elif tag == "img":
            self.out.append(" [imagem: %s%s] " % (a.get("alt") or "", (" src=" + a["src"][:120]) if a.get("src") else ""))
        elif tag == "a" and a.get("href"):
            self.href = a["href"]

    def handle_endtag(self, tag):
        if tag in ("script", "style", "noscript"):
            self.pular = max(0, self.pular - 1)
        elif tag in ("td", "th") and self.cel is not None and self.linha is not None:
            self.linha.append(" ".join("".join(self.cel).split()))
            self.cel = None
        elif tag == "tr" and self.linha is not None and self.tab is not None:
            self.tab.append(self.linha)
            self.linha = None
        elif tag == "table" and self.tab is not None:
            self.out.append("\n" + self.x.tabela("tabela HTML", self.tab) + "\n")
            self.tab = None

    def handle_data(self, d):
        if self.pular:
            return
        if self.cel is not None:
            self.cel.append(d)
        elif self.tab is None:
            self.out.append(d)


def ext_html(texto, x):
    h = HTMLTexto(x)
    h.feed(texto)
    t = "".join(h.out)
    x.texto.append(re.sub(r"\n\s*\n+", "\n\n", t).strip())


def ext_email(path, x):
    msg = email.message_from_bytes(Path(path).read_bytes(), policy=email.policy.default)
    for k in ("From", "To", "Cc", "Date", "Subject"):
        if msg.get(k):
            x.texto.append("- **%s:** %s" % (k, celula_md(msg.get(k))))
    corpo = msg.get_body(preferencelist=("plain", "html"))
    if corpo is not None:
        c = corpo.get_content()
        if corpo.get_content_type() == "text/html":
            ext_html(c, x)
        else:
            x.texto.append("\n" + c)
    anexos = [p.get_filename() for p in msg.iter_attachments()]
    if anexos:
        x.texto.append("\nAnexos (inventariados como fontes próprias '<este arquivo>!/...'): " + "; ".join(a or "?" for a in anexos))


def ext_msg(path, x):
    try:
        import extract_msg  # type: ignore
    except ImportError:
        x.status = "falhou"
        x.alertas.append("e-mail .msg exige 'pip install extract-msg'")
        return
    m = extract_msg.Message(str(path))
    for k, v in (("From", m.sender), ("To", m.to), ("Cc", m.cc), ("Date", m.date), ("Subject", m.subject)):
        if v:
            x.texto.append("- **%s:** %s" % (k, celula_md(v)))
    x.texto.append("\n" + (m.body or ""))


def ext_vsdx(path, x):
    with zipfile.ZipFile(path) as z:
        paginas = sorted(n for n in z.namelist() if re.match(r"visio/pages/page\d+\.xml$", n))
        x.paginas = len(paginas)
        for n in paginas:
            raiz = ET.fromstring(z.read(n))
            textos = {}
            pontas = {}
            for el in raiz.iter():
                if el.tag.endswith("}Shape"):
                    textos[el.get("ID")] = " ".join("".join(tt for c in el if c.tag.endswith("}Text") for tt in c.itertext()).split())
                if el.tag.endswith("}Connect"):
                    lado = "ini" if (el.get("FromCell") or "").startswith("Begin") else "fim"
                    pontas.setdefault(el.get("FromSheet"), {})[lado] = el.get("ToSheet")
            ligs = [(p["ini"], p["fim"], textos.get(c, "")) for c, p in pontas.items() if "ini" in p and "fim" in p]
            nos = {k: v for k, v in textos.items() if k not in pontas}
            num = re.findall(r"\d+", n)[-1]
            marca = x.diagrama("página %s" % num, nos, ligs)
            soltos = [v for k, v in nos.items() if v and not any(k in (a, b) for a, b, _ in ligs)]
            x.texto.append("\n## Página %s\n%s%s" % (num, marca, ("\n\nOutros textos da página:\n\n" + "\n".join("- " + t for t in soltos)) if soltos else ""))
            x.visual.append("página %s (diagrama Visio)" % re.findall(r"\d+", n)[-1])
        for m in z.namelist():
            if m.startswith("visio/media/"):
                x.texto.append(x.img(m, os.path.basename(m), z.read(m)))


def ext_drawio(path, x):
    raiz = ET.fromstring(Path(path).read_bytes())
    diagramas = list(raiz.iter("diagram"))
    if not diagramas and raiz.tag == "mxGraphModel":
        d0 = ET.Element("diagram", {"name": "único"})
        d0.append(raiz)
        diagramas = [d0]
    if not diagramas:
        x.texto.append(" ".join("".join(raiz.itertext()).split()))
    for i, d in enumerate(diagramas, 1):
        modelo = d.find("mxGraphModel")
        if modelo is None and (d.text or "").strip():
            try:
                bruto = zlib.decompress(base64.b64decode(d.text.strip()), -15)
                modelo = ET.fromstring(urllib.parse.unquote(bruto.decode("utf-8")))
            except Exception:
                x.alertas.append("diagrama %d compactado não pôde ser lido" % i)
                continue
        if modelo is None:
            continue
        nos = {}
        ligs = []
        for c in modelo.iter("mxCell"):
            val = re.sub(r"<[^>]+>", " ", html.unescape(c.get("value") or "")).strip()
            if c.get("edge") == "1":
                ligs.append((c.get("source"), c.get("target"), val))
            elif c.get("vertex") == "1":
                nos[c.get("id")] = " ".join(val.split())
        marca = x.diagrama("diagrama %d (%s)" % (i, d.get("name", "")), nos, ligs)
        soltos = [v for k, v in nos.items() if v and not any(k in (a, b) for a, b, _ in ligs)]
        x.texto.append("\n## Diagrama %d — %s\n%s%s" % (i, d.get("name", ""), marca,
                       ("\n\nOutros textos do diagrama:\n\n" + "\n".join("- " + t for t in soltos)) if soltos else ""))


def extrair_fonte(f, rasc, trabalho):
    x = Extr()
    p = Path(f["_local"])
    t = f["tipo"]
    try:
        if t == "word":
            ext_docx(p, x)
        elif t == "powerpoint":
            ext_pptx(p, x)
        elif t == "excel":
            ext_xlsx(p, x)
        elif t == "pdf":
            ext_pdf(p, x, rasc / "fontes" / "paginas" / f["id"], f["id"])
        elif t == "odf":
            ext_odf(p, x)
        elif t in ("office-antigo", "rtf"):
            alvo_fmt = {".doc": "docx", ".rtf": "docx", ".xls": "xlsx", ".ppt": "pptx", ".pps": "pptx"}[f["ext"]]
            conv = converter_soffice(p, trabalho, alvo_fmt)
            if conv:
                {"docx": ext_docx, "xlsx": ext_xlsx, "pptx": ext_pptx}[alvo_fmt](conv, x)
                x.alertas.append("convertido com LibreOffice")
            elif t == "rtf":
                bruto = decodificar(p.read_bytes())
                bruto = re.sub(r"\\'([0-9a-f]{2})", lambda m: bytes([int(m.group(1), 16)]).decode("cp1252"), bruto)
                x.texto.append(re.sub(r"[{}]|\\[a-z]+-?\d* ?", "", bruto))
                x.status = "parcial"
                x.alertas.append("RTF lido sem LibreOffice: formatação e tabelas perdidas")
            else:
                x.status = "falhou"
                x.alertas.append("formato antigo do Office exige LibreOffice (soffice) para extração")
        elif t in ("texto", "json", "xml"):
            conteudo = decodificar(p.read_bytes())
            if f["ext"] in (".md", ".markdown", ".txt", ".rst", ".adoc"):
                x.texto.append(conteudo)
            else:
                ling = {".json": "json", ".jsonl": "json", ".xml": "xml", ".yaml": "yaml", ".yml": "yaml", ".toml": "toml",
                        ".ini": "ini", ".cfg": "ini", ".conf": "ini", ".properties": "properties"}.get(f["ext"], "text")
                x.texto.append(cerca(conteudo, ling))
        elif t == "csv":
            txt = decodificar(p.read_bytes())
            dial = "\t" if f["ext"] == ".tsv" else detectar_delim(txt)
            x.texto.append(x.tabela(p.name, list(csv.reader(io.StringIO(txt), delimiter=dial))))
        elif t == "html":
            ext_html(decodificar(p.read_bytes()), x)
        elif t == "email":
            ext_email(p, x)
        elif t == "email-outlook":
            ext_msg(p, x)
        elif t == "visio":
            ext_vsdx(p, x)
        elif t == "drawio":
            ext_drawio(p, x)
        elif t in ("imagem", "svg"):
            x.texto.append("Imagem: " + x.img("arquivo", p.name, p.read_bytes()))
            if t == "svg":
                txts = [" ".join("".join(e.itertext()).split()) for e in ET.fromstring(p.read_bytes()).iter() if e.tag.endswith("}text")]
                if txts:
                    x.texto.append("Textos no SVG: " + " | ".join(tt for tt in txts if tt))
            x.visual.append("imagem inteira")
            x.status = "visual"
        elif t == "compactado":
            with zipfile.ZipFile(p) as z:
                x.texto.append("Arquivo compactado com %d itens; cada item é uma fonte própria ('%s!/...').\n" % (len(z.namelist()), f["caminho"])
                               + "\n".join("- " + n for n in z.namelist()))
        elif t in ("base-xray", "base-kb"):
            dest = rasc / "importadas" / slug(re.sub(r"\.zip$", "", Path(f["caminho"].rstrip("/")).name, flags=re.I))
            if dest.exists():
                shutil.rmtree(dest)
            shutil.copytree(p, dest, ignore=shutil.ignore_patterns("_rascunho-*"))
            arqs = sorted(q.relative_to(dest).as_posix() for q in dest.rglob("*") if q.is_file())
            x.importada = {"pasta": dest.relative_to(rasc).as_posix(), "arquivos": len(arqs)}
            x.texto.append("Base %s importada integralmente em importadas/%s/ (%d arquivos):\n" % (t, dest.name, len(arqs))
                           + "\n".join("- " + a for a in arqs))
            leia = dest / "00-LEIA-PRIMEIRO.md"
            if leia.exists():
                x.texto.append("\n## 00-LEIA-PRIMEIRO da base importada\n\n" + cerca(leia.read_text(encoding="utf-8", errors="replace"), "markdown"))
            x.alertas.append("registrar como BXI em 10-bases-importadas.md")
        else:
            x.status = "falhou"
            x.alertas.append("formato sem extração automática (%s)" % (f["ext"] or t))
    except Exception as e:
        x.status = "falhou"
        x.alertas.append("erro na extração: %s: %s" % (type(e).__name__, e))
    if x.status == "ok" and x.visual:
        x.status = "ok+visual"
    return x


def faltas_da_extracao(f, x, texto):
    """O que o script NÃO conseguiu guardar desta fonte. Lista vazia = conteúdo guardado por inteiro."""
    t = f["tipo"]
    if t == "compactado":
        return []          # cada item do .zip é uma fonte própria
    if t.startswith("base-"):
        return [] if x.importada and x.importada["arquivos"] else ["base importada sem arquivos copiados"]
    faltas = []
    if x.status == "falhou":
        faltas.append("extração falhou: " + ("; ".join(x.alertas) or "motivo desconhecido"))
    elif x.status == "parcial":
        faltas.append("extração parcial: " + ("; ".join(x.alertas) or "motivo desconhecido"))
    nao = [i for i in x.paginas_sem_texto if i not in x.paginas_guardadas]
    if nao:
        faltas.append("páginas sem texto não guardadas como imagem: " + ", ".join(str(i) for i in nao))
    if x.status != "falhou" and not texto.strip() and not x.imagens and not x.tabelas:
        faltas.append("nenhum conteúdo extraído (arquivo vazio ou conteúdo não reconhecido)")
    return faltas


def cmd_extrair(a):
    kb = KB(a.base)
    rasc = kb.exigir_rascunho()
    info = ler_json(rasc / "_apoio" / "rascunho.json", {})
    inv = ler_json(rasc / "_apoio" / "inventario.json")
    if not inv:
        erro("inventário não encontrado; rode kb.py iniciar")
    trabalho = rasc / "_trabalho"
    midia_reg = ler_json(rasc / "_apoio" / "midia.json", {})
    extr_reg = ler_json(rasc / "_apoio" / "extracao.json", {})
    dgr_reg = ler_json(rasc / "_apoio" / "diagramas.json", {})
    versao = rasc.name.replace("_rascunho-", "")
    todos = a.todos or info.get("do_zero")
    alvos = [f for f in inv["fontes"] if f["situacao"] != "removida" and
             (todos or f["situacao"] in ("nova", "alterada") or "md" not in extr_reg.get(f["id"], {}))]
    if a.fonte:
        alvos = [f for f in inv["fontes"] if f["id"] in a.fonte]
    limpar = {f["id"] for f in alvos} | {f["id"] for f in inv["fontes"] if f["situacao"] == "removida"}
    for v in midia_reg.values():
        v["fontes"] = [x for x in v["fontes"] if x not in limpar]
    for f in alvos:
        if "_local" not in f or not Path(f["_local"]).exists():
            print("  %s: arquivo local indisponível; rode kb.py iniciar de novo" % f["id"])
            continue
        print("Extraindo %s  %s" % (f["id"], f["caminho"]))
        x = extrair_fonte(f, rasc, trabalho)
        # imagens: deduplicar por hash e manter IDs entre versões
        maior = max([int(v["id"][4:]) for v in midia_reg.values()] + [0])
        mapa = {}
        for chave, nome, dados in x.imagens:
            h = hashlib.sha256(dados).hexdigest()
            if h not in midia_reg:
                maior += 1
                ext = (Path(nome).suffix or ".bin").lower()
                if ext in (".emf", ".wmf"):
                    x.alertas.append("imagem %s em formato %s (pode exigir conversão para visualizar)" % (nome, ext))
                arq = "IMG-%03d-%s-%s%s" % (maior, f["id"].lower(), slug(Path(nome).stem, 30), ext)
                (rasc / "midia" / arq).write_bytes(dados)
                midia_reg[h] = {"id": "IMG-%03d" % maior, "arquivo": "midia/" + arq, "bytes": len(dados), "fontes": []}
            if f["id"] not in midia_reg[h]["fontes"]:
                midia_reg[h]["fontes"].append(f["id"])
            mapa[chave] = midia_reg[h]["id"]
        arq_img = {v["id"]: v["arquivo"] for v in midia_reg.values()}
        texto = "\n".join(x.texto)
        def _marca(m):
            chave, _, tipo = m.group(1).partition("|")
            iid = mapa.get(chave, "?")
            return "![%s%s](../%s)" % (iid, " — imagem da página inteira" if tipo == "PAGINA" else "", arq_img.get(iid, ""))
        texto = re.sub(r"\{\{IMG:([^}]+)\}\}", _marca, texto)
        # diagramas com estrutura → Mermaid, com IDs DGR estáveis entre versões (fonte + local)
        meus = {v["local"]: k for k, v in dgr_reg.items() if v["fonte"] == f["id"]}
        maior_d = max([int(v["id"][4:]) for v in dgr_reg.values()] + [0])
        novos = {}
        for n_d, (local, nos, ligs) in enumerate(x.diagramas, 1):
            chave = "%s|%s" % (f["id"], local)
            if chave in dgr_reg:
                did = dgr_reg[chave]["id"]
            else:
                maior_d += 1
                did = "DGR-%03d" % maior_d
            novos[chave] = {"id": did, "fonte": f["id"], "local": local, "nos": len(nos), "ligacoes": len(ligs)}
            bloco = "\n**Diagrama %s — %s** (Mermaid gerado do arquivo: %d elementos, %d ligações)\n\n%s\n" % (
                did, local, len(nos), len(ligs), mermaid(nos, ligs))
            texto = texto.replace("{{DGR:%d}}" % n_d, bloco)
        for k in meus.values():
            dgr_reg.pop(k, None)
        dgr_reg.update(novos)
        # tabelas: guardadas por inteiro e de forma permanente em fontes/tabelas/FNT-xxx/ (o integral pode resumir)
        tdir = rasc / "fontes" / "tabelas" / f["id"]
        shutil.rmtree(tdir, ignore_errors=True)
        csvs = []
        for i, (nome, linhas) in enumerate(x.tabelas, 1):
            tdir.mkdir(parents=True, exist_ok=True)
            arq = tdir / ("%02d-%s.csv" % (i, slug(nome, 40)))
            with open(arq, "w", encoding="utf-8-sig", newline="") as fh:
                csv.writer(fh).writerows(linhas)
            csvs.append({"n": i, "nome": nome, "linhas": len(linhas), "csv": arq.relative_to(rasc).as_posix()})
        por_n = {c["n"]: c["csv"] for c in csvs}
        texto = re.sub(r"\{\{CSV:(\d+)\}\}", lambda m: por_n.get(int(m.group(1)), "?").replace("fontes/", "", 1), texto)
        texto = re.sub(r"\n{3,}", "\n\n", texto).strip()
        # o .md da fonte: gerado pelo script, literal, com frontmatter do contrato
        for q in (rasc / "fontes").glob(f["id"] + "-*.md"):
            q.unlink()
        antigo = rasc / "fontes" / "integral" / ("%s.txt" % f["id"])
        if antigo.exists():
            antigo.unlink()
        nome = f["caminho"].rstrip("/").split("!/")[-1].split("/")[-1]
        md_arq = rasc / "fontes" / ("%s-%s.md" % (f["id"], slug(Path(nome).stem, 50) or "fonte"))
        ids_md = [f["id"]] + sorted(set(mapa.values())) + sorted(v["id"] for v in novos.values())
        tam = {"powerpoint": "slide", "excel": "aba"}.get(f["tipo"], "página") + ("s" if (x.paginas or 0) > 1 else "")
        cab = frontmatter(kb.nome, versao, md_arq.stem, nome, ids_md, "Conteúdo de %s convertido para Markdown pelo kb.py (literal, sem interpretação)." % nome, [f["id"]])
        cab += "# %s — %s\n\n" % (f["id"], nome)
        cab += "Fonte **%s** da base **%s@%s** · `%s` · %s%s · modificado em %s · SHA-256 `%s`.\n" % (
            f["id"], kb.nome, versao, f["caminho"], f["tipo"], (" · %d %s" % (x.paginas, tam)) if x.paginas else "",
            (f.get("modificado") or "—")[:10], f["sha256"][:16])
        cab += "Convertido automaticamente pelo `kb.py`: o conteúdo é literal, sem interpretação%s.\n\n" % (
            ("; tabelas completas em `tabelas/%s/`" % f["id"]) if csvs else "")
        if x.alertas:
            cab += "> **Avisos da conversão:** %s\n\n" % celula_md("; ".join(x.alertas))
        md_arq.write_text(cab + texto + "\n", encoding="utf-8")
        pdir = rasc / "fontes" / "paginas" / f["id"]
        if not x.paginas_sem_texto:
            shutil.rmtree(pdir, ignore_errors=True)   # fonte alterada que deixou de ter páginas sem texto
        pags = sorted(pdir.glob("*.png")) if pdir.exists() else []
        guardado = {q.relative_to(rasc).as_posix(): sha256_arquivo(q)
                    for q in [md_arq] + [rasc / c["csv"] for c in csvs] + pags}
        faltas = faltas_da_extracao(f, x, texto)
        extr_reg[f["id"]] = {"caminho": f["caminho"], "tipo": f["tipo"], "status": x.status, "caracteres": len(texto),
                             "paginas": x.paginas, "tabelas": csvs, "imagens": sorted(set(mapa.values())),
                             "leitura_visual": x.visual, "paginas_sem_texto": x.paginas_sem_texto,
                             "paginas_renderizadas": [q.relative_to(rasc).as_posix() for q in pags],
                             "paginas_imagem_inteira": x.paginas_imagem, "importada": x.importada,
                             "md": md_arq.relative_to(rasc).as_posix(), "diagramas": sorted(v["id"] for v in novos.values()),
                             "guardado": guardado, "faltas": faltas,
                             "alertas": x.alertas, "extraido_em": agora()}
        if x.paginas and x.paginas_imagem and len(x.paginas_imagem) >= 0.8 * x.paginas:
            x.alertas.append("%d de %d páginas são a imagem do slide inteiro com o texto por cima (apresentação exportada): "
                             "o texto já está no .md" % (len(x.paginas_imagem), x.paginas))
            extr_reg[f["id"]]["alertas"] = x.alertas
        print("   %s | %d caracteres | %d tabelas | %d imagens | %d diagramas Mermaid%s | %s" % (
            x.status, len(texto), len(csvs), len(set(mapa.values())), len(novos),
            (" | ALERTAS: " + "; ".join(x.alertas)) if x.alertas else "",
            ("NÃO GUARDADO: " + "; ".join(faltas)) if faltas else "conteúdo guardado por inteiro"))
    # fontes removidas: o que precisa ser limpo
    removidas = [f for f in inv["fontes"] if f["situacao"] == "removida"]
    for f in removidas:
        extr_reg.pop(f["id"], None)
        # o que o script gerou para a fonte removida sai do rascunho (continua na versão anterior, selada)
        for q in [rasc / "fontes" / "integral" / ("%s.txt" % f["id"])] + list((rasc / "fontes").glob(f["id"] + "-*.md")):
            if q.exists():
                q.unlink()
        for d in ("tabelas", "paginas"):
            shutil.rmtree(rasc / "fontes" / d / f["id"], ignore_errors=True)
        for k in [k for k, v in dgr_reg.items() if v["fonte"] == f["id"]]:
            dgr_reg.pop(k)
        citam = [q.relative_to(rasc).as_posix() for q in rasc.rglob("*.md")
                 if not {"importadas", "fontes"} & set(q.relative_to(rasc).parts) and q.name not in ARQUIVOS_DO_SCRIPT
                 and re.search(r"\b%s\b" % f["id"], q.read_text(encoding="utf-8"))]
        print("REMOVIDA %s %s — citada em: %s" % (f["id"], f["caminho"], ", ".join(citam) or "nenhum arquivo"))
    for h in [h for h, v in midia_reg.items() if not v["fontes"]]:
        v = midia_reg.pop(h)
        q = rasc / v["arquivo"]
        if q.exists():
            q.unlink()
        print("IMAGEM %s não aparece mais em nenhuma fonte: arquivo apagado" % v["id"])
    gravar_json(rasc / "_apoio" / "midia.json", midia_reg)
    gravar_json(rasc / "_apoio" / "extracao.json", extr_reg)
    gravar_json(rasc / "_apoio" / "diagramas.json", dgr_reg)
    gerar_catalogos(kb, rasc)
    tam_sum = gerar_sumario(rasc)
    nao = [k for k, v in extr_reg.items() if v.get("faltas")]
    print("\nResumo: %d fontes convertidas nesta execução | %d diagramas Mermaid na base" % (len(alvos), len(dgr_reg)))
    print("Gerados pelo script: fontes/FNT-xxx-*.md, 00-LEIA-PRIMEIRO, 01-fontes, 07-tabelas, 08-imagens-e-diagramas, 10-bases-importadas.")
    print("Conteúdo NÃO guardado (declare uma lacuna LAC em 99-cobertura.md): %s" % (", ".join(nao) or "nenhuma fonte"))
    print("Próximo passo: ler _trabalho/sumario.md (%d KB) e escrever 02-temas.md." % max(1, tam_sum // 1024))


ARQUIVOS_DO_SCRIPT = {"00-LEIA-PRIMEIRO.md", "01-fontes.md", "07-tabelas.md", "08-imagens-e-diagramas.md",
                      "10-bases-importadas.md", "99-cobertura.md"}


def frontmatter(base, versao, documento, titulo, ids, resumo, fontes="todas"):
    return ('---\nkb_versao: "%s"\nbase: "%s"\nversao: "%s"\ndocumento: "%s"\ntitulo: "%s"\ngerado_em: "%s"\n'
            'fontes: %s\nids: %s\nresumo: "%s"\n---\n\n' % (
                CONTRATO, base, versao, documento, titulo.replace('"', "'"), hoje(),
                json.dumps(fontes, ensure_ascii=False) if isinstance(fontes, list) else '"todas"',
                json.dumps(ids, ensure_ascii=False), resumo.replace('"', "'")))


def ler_lacunas(rasc):
    """Lacunas declaradas em 99-cobertura.md: texto da seção e {LAC: linha}."""
    arq = rasc / "99-cobertura.md"
    txt = ""
    if arq.exists():
        m = re.search(r"(?ms)^## Lacunas declaradas\s*\n(.*?)(?=^## |\Z)", arq.read_text(encoding="utf-8"))
        if m:
            txt = m.group(1).strip()
    linhas = {}
    for ln in txt.splitlines():
        m = re.search(r"LAC-\d{3,4}", ln)
        if m and ln.strip().startswith("|"):      # só linhas da tabela (o comentário com o formato não conta)
            linhas[m.group(0)] = (linhas.get(m.group(0), "") + " " + ln).strip()
    return txt, linhas


def gerar_catalogos(kb, rasc):
    """00, 01, 07, 08 e 10 são gerados pelo script a partir do inventário e da extração (sem gastar token)."""
    versao = rasc.name.replace("_rascunho-", "")
    info = ler_json(rasc / "_apoio" / "rascunho.json", {})
    inv = ler_json(rasc / "_apoio" / "inventario.json", {"fontes": []})
    extr = ler_json(rasc / "_apoio" / "extracao.json", {})
    midia = ler_json(rasc / "_apoio" / "midia.json", {})
    dgr = ler_json(rasc / "_apoio" / "diagramas.json", {})
    _, lacunas = ler_lacunas(rasc)
    ativas = [f for f in inv["fontes"] if f["situacao"] != "removida"]
    nome_de = {f["id"]: f["caminho"].rstrip("/").split("!/")[-1].split("/")[-1] for f in inv["fontes"]}
    md_de = {fid: e.get("md") for fid, e in extr.items() if e.get("md")}
    def link_fonte(fid):
        return "[%s](%s)" % (celula_md(nome_de.get(fid, fid)), md_de[fid]) if md_de.get(fid) else celula_md(nome_de.get(fid, fid))
    def escreve(nome, titulo, ids, resumo, corpo):
        (rasc / (nome + ".md")).write_text(frontmatter(kb.nome, versao, nome, titulo, ids, resumo) + corpo, encoding="utf-8")
    # 01-fontes
    linhas = []
    for f in ativas:
        e = extr.get(f["id"], {})
        lac = [l for l, t in lacunas.items() if re.search(r"\b%s\b" % f["id"], t)]
        if e.get("faltas"):
            cont = "não guardado: %s%s" % ("; ".join(e["faltas"]), (" (%s)" % ", ".join(lac)) if lac else " — PENDENTE: declarar lacuna")
        else:
            cont = "completo" if e else "não extraída"
        linhas.append("| %s | %s | `%s` | %s | %s | %d | %d | %d | %s | %s |" % (
            f["id"], link_fonte(f["id"]), celula_md(f["caminho"]), f["tipo"], e.get("paginas") or "—", len(e.get("tabelas", [])),
            len(e.get("imagens", [])), len(e.get("diagramas", [])), f["situacao"], celula_md(cont)))
    mud = {k: [f for f in inv["fontes"] if f["situacao"] == k] for k in ("nova", "alterada", "movida", "removida")}
    corpo = "Catálogo das fontes da base **%s@%s** (origem: `%s`). Gerado pelo `kb.py`; cada documento está convertido em `fontes/`.\n\n" % (
        kb.nome, versao, info.get("origem_url") or info.get("origem") or inv.get("origem", ""))
    corpo += "## Fontes\n| ID | Documento | Caminho na origem | Tipo | Págs./slides/abas | Tabelas | Imagens | Diagramas | Situação | Conteúdo |\n|---|---|---|---|---|---|---|---|---|---|\n"
    corpo += "\n".join(linhas) + "\n\n## O que mudou nesta versão\n"
    if info.get("anterior"):
        for k, rot in (("nova", "Novas"), ("alterada", "Alteradas"), ("movida", "Movidas"), ("removida", "Removidas (continuam na versão anterior)")):
            corpo += "- **%s:** %s\n" % (rot, ", ".join("%s `%s`" % (f["id"], celula_md(f["caminho"])) for f in mud[k]) or "nenhuma")
    else:
        corpo += "Primeira versão da base.\n"
    escreve("01-fontes", "Fontes", [f["id"] for f in ativas], "Catálogo de todas as fontes, com link para o Markdown de cada uma.", corpo)
    # 07-tabelas
    tl = []
    for f in ativas:
        for c in extr.get(f["id"], {}).get("tabelas", []):
            tl.append("| %s | %d | %s | %d | [CSV](%s) |" % (f["id"], c["n"], celula_md(c["nome"]), c["linhas"], c["csv"]))
    tabs = []
    for q in sorted((rasc / "dados").glob("TAB-*.xlsx")):
        meta = {}
        try:
            import openpyxl  # type: ignore
            wb = openpyxl.load_workbook(q, read_only=True)
            if "_origem" in wb.sheetnames:
                meta = {str(r[0]): r[1] for r in wb["_origem"].iter_rows(values_only=True) if r and r[0]}
        except Exception:
            pass
        tid = re.match(r"(TAB-\d{3,4})", q.name).group(1)
        tabs.append("| %s | %s | %s | %s | [%s](dados/%s) |" % (tid, celula_md(meta.get("titulo", "")), celula_md(meta.get("fonte", "")),
                                                            celula_md(meta.get("local na fonte", "")), q.name, q.name))
    corpo = "Tabelas da base **%s@%s**. Cada tabela de cada fonte está completa em CSV (também aparece no `.md` da fonte).\n\n" % (kb.nome, versao)
    corpo += "## Tabelas das fontes\n| Fonte | Nº | Tabela | Linhas | Arquivo |\n|---|---|---|---|---|\n" + ("\n".join(tl) or "| — | — | Nenhuma tabela nas fontes. | — | — |")
    if tabs:
        corpo += "\n\n## Tabelas em Excel (TAB)\n| ID | Título | Fonte | Local na fonte | Arquivo |\n|---|---|---|---|---|\n" + "\n".join(tabs)
    escreve("07-tabelas", "Tabelas", [re.match(r"(TAB-\d{3,4})", q.name).group(1) for q in sorted((rasc / "dados").glob("TAB-*.xlsx"))],
            "Catálogo das tabelas das fontes (CSV completos) e das tabelas em Excel.", corpo + "\n")
    # 08-imagens-e-diagramas
    ativas_ids = {f["id"] for f in ativas}
    dl = ["| %s | %s | %s | %d | %d | %s |" % (v["id"], v["fonte"], celula_md(v["local"]), v["nos"], v["ligacoes"], link_fonte(v["fonte"]))
          for v in sorted(dgr.values(), key=lambda v: v["id"]) if v["fonte"] in ativas_ids]
    il = ["| %s | [%s](%s) | %s | %d KB |" % (v["id"], v["arquivo"].split("/")[-1], v["arquivo"],
                                                    ", ".join(x for x in v["fontes"] if x in ativas_ids), max(1, v["bytes"] // 1024))
          for v in sorted(midia.values(), key=lambda v: v["id"]) if ativas_ids & set(v["fontes"])]
    corpo = ("Imagens e diagramas da base **%s@%s**. Os diagramas que têm estrutura no arquivo (draw.io, Visio, conectores e "
             "SmartArt do PowerPoint) foram convertidos em Mermaid dentro do `.md` da fonte. As imagens ficam em `midia/`.\n\n" % (kb.nome, versao))
    corpo += "## Diagramas (Mermaid)\n| ID | Fonte | Onde | Elementos | Ligações | Ver em |\n|---|---|---|---|---|---|\n" + ("\n".join(dl) or "| — | — | Nenhum diagrama com estrutura nas fontes. | — | — | — |")
    corpo += "\n\n## Imagens\n| ID | Imagem | Fontes | Tamanho |\n|---|---|---|---|\n" + ("\n".join(il) or "| — | Nenhuma imagem nas fontes. | — | — |")
    escreve("08-imagens-e-diagramas", "Imagens e diagramas", [v["id"] for v in dgr.values()] + [v["id"] for v in midia.values()],
            "Catálogo dos diagramas em Mermaid e das imagens das fontes.", corpo + "\n")
    # 10-bases-importadas
    bases = [f for f in ativas if f["tipo"].startswith("base-")]
    bl = ["| BXI-%03d | %s | %s | `%s` | %s |" % (i, f["tipo"], f["id"], (extr.get(f["id"], {}).get("importada") or {}).get("pasta", "—"),
                                                (extr.get(f["id"], {}).get("importada") or {}).get("arquivos", "—")) for i, f in enumerate(bases, 1)]
    corpo = "Bases estruturadas encontradas na origem e incluídas inteiras na base **%s@%s**, em `importadas/`.\n\n" % (kb.nome, versao)
    corpo += "| ID | Tipo | Fonte | Pasta | Arquivos |\n|---|---|---|---|---|\n" + ("\n".join(bl) or "| — | — | — | Nenhuma base importada. | — |")
    escreve("10-bases-importadas", "Bases importadas", ["BXI-%03d" % i for i in range(1, len(bases) + 1)],
            "Bases do Software X-Ray ou outras bases kb encontradas na origem.", corpo + "\n")
    # 00-LEIA-PRIMEIRO
    opc = [n for n in ("03-entidades", "04-glossario", "05-numeros", "06-cronologia", "09-conflitos") if (rasc / (n + ".md")).exists()]
    corpo = "Base de conhecimento **%s@%s**, gerada em %s a partir de `%s`.\n\n" % (
        kb.nome, versao, hoje(), info.get("origem_url") or info.get("origem") or inv.get("origem", ""))
    corpo += "# %s — base de conhecimento (%s)\n\n" % (kb.nome, versao)
    corpo += ("Cada documento da origem está convertido em Markdown em `fontes/`, com o texto literal, as tabelas, as imagens "
              "e os diagramas em Mermaid. Nada foi criado nem deduzido: o conteúdo é o das fontes, e cada arquivo diz de onde veio.\n\n")
    corpo += "## Nesta versão\n- Documentos: %d (novos: %d, alterados: %d, removidos: %d)\n- Tabelas: %d · Imagens: %d · Diagramas Mermaid: %d\n\n" % (
        len(ativas), len(mud["nova"]), len(mud["alterada"]), len(mud["removida"]), len(tl), len(il), len(dl))
    corpo += ("## Como consultar\n| Para… | Use |\n|---|---|\n"
              "| Visão geral e mapa dos assuntos | `02-temas.md` |\n"
              "| Lista dos documentos, com link para cada um | `01-fontes.md` |\n"
              "| Ler um documento | `fontes/FNT-xxx-*.md` |\n"
              "| Tabelas completas | `07-tabelas.md` e `fontes/tabelas/` |\n"
              "| Diagramas e imagens | `08-imagens-e-diagramas.md` e `midia/` |\n"
              "| Bases incluídas (Software X-Ray, outras kb) | `10-bases-importadas.md` e `importadas/` |\n"
              "| O que não deu para ler | `99-cobertura.md` |\n"
              "| Todos os IDs em formato de máquina | `_apoio/indice.json` |\n")
    corpo += "".join("| Registros: %s | `%s.md` |\n" % (n[3:], n) for n in opc)
    corpo += ("\n## Regras\n- Ao usar esta base, cite `%s@%s` e os IDs (ex.: `[FNT-004 slide 3]`).\n"
              "- Esta versão é selada e somente leitura; as versões estão em `../VERSOES.md`.\n" % (kb.nome, versao))
    escreve("00-LEIA-PRIMEIRO", "Leia primeiro", [], "Porta de entrada da base: o que ela contém e como consultar.", corpo)


def gerar_sumario(rasc):
    """Sumário curto de cada fonte (títulos e começo do texto) para o Claude escrever 02-temas.md sem ler tudo."""
    inv = ler_json(rasc / "_apoio" / "inventario.json", {"fontes": []})
    extr = ler_json(rasc / "_apoio" / "extracao.json", {})
    partes = ["# Sumário das fontes (para escrever 02-temas.md)", "",
              "Para cada fonte: títulos das seções e o começo do texto. O conteúdo completo está no .md indicado.", ""]
    for f in inv["fontes"]:
        e = extr.get(f["id"], {})
        if f["situacao"] == "removida" or not e.get("md") or not (rasc / e["md"]).exists():
            continue
        t = sem_frontmatter((rasc / e["md"]).read_text(encoding="utf-8"))
        i = t.find("\nConvertido automaticamente")
        corpo = t[t.find("\n", i + 1) + 1:] if i >= 0 else t
        tits = [l.strip() for l in corpo.splitlines() if re.match(r"#{2,3} ", l) and not re.match(r"#{2,3} (Página \d+|Notas do slide \d+)\s*$", l.strip())]
        partes.append("## %s — `%s` (%s, %s) — %s" % (f["id"], f["caminho"], f["tipo"], e.get("md"), f["situacao"]))
        if len(tits) > 40:
            tits = tits[:40] + ["… e mais %d títulos" % (len(tits) - 40)]
        partes += ["- " + l.lstrip("#").strip() for l in tits]
        limpo = re.sub(r"(`{3,})[^\n]*\n[\s\S]*?\n\1`*|!\[[^\]]*\]\([^)]*\)", " ", corpo)
        limpo = [l for l in limpo.splitlines() if l.strip() and not re.match(r"\s*(#|\||>|\*\*Tabela|\*\*Diagrama)", l)]
        trecho = " ".join(" ".join(limpo).split())[:300]
        if trecho:
            partes.append("> " + trecho + ("…" if len(trecho) == 300 else ""))
        partes.append("")
    (rasc / "_trabalho").mkdir(exist_ok=True)
    arq = rasc / "_trabalho" / "sumario.md"
    arq.write_text("\n".join(partes), encoding="utf-8")
    return arq.stat().st_size


def cmd_renderizar(a):
    kb = KB(a.base)
    rasc = kb.exigir_rascunho()
    inv = {f["id"]: f for f in ler_json(rasc / "_apoio" / "inventario.json")["fontes"]}
    f = inv.get(a.fonte) or erro("fonte não encontrada: " + a.fonte)
    trabalho = rasc / "_trabalho"
    p = Path(f["_local"])
    pdf = p
    if f["tipo"] != "pdf":
        pdf = converter_soffice(p, trabalho, "pdf")
        if not pdf:
            erro("renderizar %s exige LibreOffice (soffice). Sem ele, peça ao usuário um PDF ou print." % f["tipo"])
    paginas = []
    if a.paginas:
        for parte in a.paginas.split(","):
            if "-" in parte:
                i, j = parte.split("-")
                paginas += list(range(int(i), int(j) + 1))
            else:
                paginas.append(int(parte))
    else:
        try:
            from pypdf import PdfReader  # type: ignore
            paginas = list(range(1, len(PdfReader(str(pdf)).pages) + 1))
        except Exception:
            paginas = list(range(1, 31))
    feitos = renderizar_pdf(pdf, trabalho / "paginas" / f["id"], paginas)
    if not feitos:
        erro("não foi possível renderizar (instale Poppler/pdftoppm ou pypdfium2)")
    for q in feitos:
        print(q)


def cmd_mosaico(a):
    """Junta as imagens de uma ou mais fontes em folhas 2x2 para conferência visual rápida."""
    try:
        from PIL import Image, ImageDraw  # type: ignore
    except ImportError:
        erro("o mosaico exige Pillow: pip install pillow")
    kb = KB(a.base)
    rasc = kb.exigir_rascunho()
    midia = ler_json(rasc / "_apoio" / "midia.json", {})
    extr = ler_json(rasc / "_apoio" / "extracao.json", {})
    alvos = a.fonte or sorted(extr)
    ids = []
    for fid in alvos:
        ids += extr.get(fid, {}).get("imagens", [])
    arquivos = []
    por_id = {v["id"]: v["arquivo"] for v in midia.values()}
    for i in dict.fromkeys(ids):
        if i in por_id:
            arquivos.append((i, rasc / por_id[i]))
    for fid in alvos:
        vistos = set()
        for pasta in (rasc / "fontes" / "paginas" / fid, rasc / "_trabalho" / "paginas" / fid):
            if pasta.exists():
                for q in sorted(pasta.glob("*.png")):
                    if q.name not in vistos:
                        vistos.add(q.name)
                        arquivos.append(("%s %s" % (fid, q.stem), q))
    if not arquivos:
        erro("nenhuma imagem para montar o mosaico")
    dest = rasc / "_trabalho" / "mosaicos"
    shutil.rmtree(dest, ignore_errors=True)
    dest.mkdir(parents=True)
    W, H = 800, 450
    for n in range(0, len(arquivos), 4):
        folha = Image.new("RGB", (W * 2, H * 2), "white")
        d = ImageDraw.Draw(folha)
        for j, (rot, q) in enumerate(arquivos[n:n + 4]):
            try:
                im = Image.open(q).convert("RGB")
            except Exception:
                continue
            im.thumbnail((W, H))
            x0, y0 = (j % 2) * W, (j // 2) * H
            folha.paste(im, (x0, y0))
            d.rectangle([x0, y0, x0 + 9 * len(rot) + 10, y0 + 22], fill="yellow")
            d.text((x0 + 5, y0 + 5), rot, fill="black")
        alvo = dest / ("mosaico-%02d.jpg" % (n // 4 + 1))
        folha.save(alvo, quality=80)
        print(alvo)
    print("%d imagens em %d folhas. Abra cada folha com a leitura de imagens; amplie a imagem original quando houver detalhe pequeno." % (
        len(arquivos), (len(arquivos) + 3) // 4))


# ---------------------------------------------------------------- tabelas Excel
NUM_INT = re.compile(r"^-?\d{1,15}$")
NUM_FLT = re.compile(r"^-?\d+\.\d+(e[-+]?\d+)?$", re.I)
DATA_ISO = re.compile(r"^\d{4}-\d{2}-\d{2}(T\d{2}:\d{2}(:\d{2})?)?$")


def cmd_tabela(a):
    try:
        import openpyxl  # type: ignore
        from openpyxl.styles import Font, PatternFill
        from openpyxl.utils import get_column_letter
    except ImportError:
        erro("openpyxl não instalado: pip install openpyxl")
    kb = KB(a.base)
    rasc = kb.exigir_rascunho()
    versao = kb.versao_rascunho()
    if not re.fullmatch(r"TAB-\d{3,4}", a.id):
        erro("ID inválido (use TAB-001)")
    inv = {f["id"]: f for f in ler_json(rasc / "_apoio" / "inventario.json")["fontes"]}
    fontes = [s.strip() for s in a.fonte.split(",")]
    for s in fontes:
        if s not in inv:
            erro("fonte desconhecida: " + s)
    txt = decodificar(Path(a.csv).read_bytes())
    delim = detectar_delim(txt)
    linhas = list(csv.reader(io.StringIO(txt), delimiter=delim))
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "dados"
    for r, linha in enumerate(linhas, 1):
        for c, v in enumerate(linha, 1):
            val = v
            if not a.texto and r > 1:
                s = v.strip()
                if NUM_INT.match(s) and not (len(s) > 1 and s.startswith("0")):
                    val = int(s)
                elif NUM_FLT.match(s):
                    val = float(s)
                elif DATA_ISO.match(s):
                    try:
                        val = dt.datetime.fromisoformat(s)
                    except ValueError:
                        pass
            cel = ws.cell(row=r, column=c, value=val)
            if isinstance(val, str) and val.startswith("="):
                cel.data_type = "s"  # fórmula da fonte guardada como texto: a base não recalcula nada
                cel.quotePrefix = True
    if linhas:
        for c in range(1, len(linhas[0]) + 1):
            ws.cell(row=1, column=c).font = Font(bold=True)
            ws.cell(row=1, column=c).fill = PatternFill("solid", fgColor="DDEBF7")
            larg = max((len(str(l[c - 1])) for l in linhas[:200] if len(l) >= c), default=8)
            ws.column_dimensions[get_column_letter(c)].width = min(max(10, larg + 2), 60)
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
    o = wb.create_sheet("_origem")
    meta = [("base", "%s@%s" % (kb.nome, versao)), ("tabela", a.id), ("titulo", a.titulo), ("fonte", ", ".join(fontes)),
            ("caminho da fonte", "; ".join(inv[s]["caminho"] for s in fontes)), ("local na fonte", a.local),
            ("linhas (com cabeçalho)", len(linhas)), ("colunas", max((len(l) for l in linhas), default=0)),
            ("gerado_em", agora()), ("regra", "valores copiados da fonte sem cálculo nem correção"),
            ("observacao", a.obs or "")]
    for k, v in meta:
        o.append([k, v])
    o.column_dimensions["A"].width = 24
    o.column_dimensions["B"].width = 90
    for antigo in (rasc / "dados").glob(a.id + "-*.xlsx"):
        antigo.unlink()
    alvo = rasc / "dados" / ("%s-%s.xlsx" % (a.id, slug(a.titulo, 50)))
    wb.save(alvo)
    print("%s → %s (%d linhas)" % (a.id, alvo.relative_to(rasc).as_posix(), len(linhas)))


# ---------------------------------------------------------------- consolidação e cobertura
def ler_tabelas_md(texto):
    """Devolve lista de (cabecalho, linhas) das tabelas Markdown do texto."""
    tabelas = []
    bloco = []
    for ln in texto.splitlines() + [""]:
        if ln.strip().startswith("|"):
            bloco.append(ln.strip())
        else:
            if len(bloco) >= 2 and re.fullmatch(r"\|?[\s:\-|]+\|?", bloco[1]):
                def cel(l):
                    l = l.strip().strip("|")
                    return [c.strip().replace("\\|", "|") for c in re.split(r"(?<!\\)\|", l)]
                tabelas.append((cel(bloco[0]), [cel(l) for l in bloco[2:]]))
            bloco = []
    return tabelas


def sem_frontmatter(t):
    if t.startswith("---"):
        fim = t.find("\n---", 3)
        if fim > 0:
            return t[fim + 4:]
    return t


def coletar_definicoes(rasc):
    defs = []   # (id, titulo, arquivo, linha_dict, fontes_citadas)
    tabelas_por_doc = {}
    for doc, _ in ABAS:
        arq = rasc / (doc + ".md")
        partes = [arq] + sorted(rasc.glob(doc + "-*.md"))
        for q in partes:
            if not q.exists():
                continue
            t = sem_frontmatter(q.read_text(encoding="utf-8"))
            for cab, linhas in ler_tabelas_md(t):
                if not cab or cab[0].strip().upper() != "ID":
                    continue  # só tabelas cuja primeira coluna se chama "ID" definem IDs
                for l in linhas:
                    if l and re.fullmatch(ID_RE, l[0]):
                        pref = l[0][:3]
                        if DONOS.get(pref) != doc:
                            continue
                        fontes = sorted(set(re.findall(r"FNT-\d{3,4}", " ".join(l[1:]))))
                        defs.append((l[0], l[1] if len(l) > 1 else "", q.relative_to(rasc).as_posix(), fontes))
                        grupos = tabelas_por_doc.setdefault(doc, [])
                        g = next((g for g in grupos if g["cab"] == cab), None)
                        if g is None:
                            g = {"cab": cab, "linhas": []}
                            grupos.append(g)
                        g["linhas"].append(l)
    for pasta, pref in (("fontes", "FNT"), ("temas", "TEM")):
        for q in sorted((rasc / pasta).glob("%s-*.md" % pref)):
            t = sem_frontmatter(q.read_text(encoding="utf-8"))
            m = re.search(r"(?m)^#\s+(%s-\d{3,4})\s*[—–-]\s*(.+)$" % pref, t)
            if m:
                defs.append((m.group(1), m.group(2).strip(), q.relative_to(rasc).as_posix() + "#detalhe", []))
    return defs, tabelas_por_doc


def cmd_consolidar(a, silencioso=False):
    kb = KB(a.base)
    rasc = kb.exigir_rascunho()
    versao = kb.versao_rascunho()
    defs, tabs = coletar_definicoes(rasc)
    indice = {}
    for i, tit, arq, fontes in defs:
        e = indice.setdefault(i, {"id": i, "tipo": i[:3], "titulo": tit, "arquivo": None, "detalhe": None, "fontes": fontes})
        if arq.endswith("#detalhe"):
            e["detalhe"] = arq[:-8]
            if not e["titulo"]:
                e["titulo"] = tit
        else:
            e["arquivo"] = arq
            e["titulo"] = tit or e["titulo"]
            e["fontes"] = fontes
    midia = ler_json(rasc / "_apoio" / "midia.json", {})
    for v in midia.values():
        if v["id"] in indice:
            indice[v["id"]]["midia"] = v["arquivo"]
    for x in sorted((rasc / "dados").glob("TAB-*.xlsx")):
        tid = re.match(r"(TAB-\d{3,4})", x.name).group(1)
        if tid in indice:
            indice[tid]["xlsx"] = "dados/" + x.name
    gravar_json(rasc / "_apoio" / "indice.json", {"base": kb.nome, "versao": versao, "gerado_em": agora(),
                                                     "itens": sorted(indice.values(), key=lambda e: e["id"])})
    try:
        import openpyxl  # type: ignore
        from openpyxl.styles import Font, PatternFill
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        for doc, aba in ABAS:
            for gi, g in enumerate(tabs.get(doc, []), 1):
              ws = wb.create_sheet(aba if gi == 1 else "%s %d" % (aba, gi))
              ws.append(g["cab"])
              for c in ws[1]:
                  c.font = Font(bold=True)
                  c.fill = PatternFill("solid", fgColor="DDEBF7")
              for l in g["linhas"]:
                  ws.append(l)
              ws.freeze_panes = "A2"
              ws.auto_filter.ref = ws.dimensions
              for col in ws.columns:
                  ws.column_dimensions[col[0].column_letter].width = min(60, max(10, max(len(str(c.value or "")) for c in col[:200]) + 2))
        info = wb.create_sheet("_origem")
        for k, v in (("base", "%s@%s" % (kb.nome, versao)), ("conteudo", "registros das tabelas Markdown da base (fonte da verdade: os .md)"),
                     ("gerado_em", agora())):
            info.append([k, v])
        wb.save(rasc / "dados" / "registros.xlsx")
    except ImportError:
        print("aviso: openpyxl ausente; dados/registros.xlsx não gerado")
    if not silencioso:
        from collections import Counter
        print("Índice: %d IDs (%s)" % (len(indice), ", ".join("%s=%d" % kv for kv in sorted(Counter(e["tipo"] for e in indice.values()).items()))))
        print("Gerados: _apoio/indice.json e dados/registros.xlsx")
    return indice


def cmd_cobertura(a):
    kb = KB(a.base)
    rasc = kb.exigir_rascunho()
    versao = kb.versao_rascunho()
    gerar_catalogos(kb, rasc)
    indice = cmd_consolidar(a, silencioso=True)
    inv = ler_json(rasc / "_apoio" / "inventario.json")
    extr = ler_json(rasc / "_apoio" / "extracao.json", {})
    midia = ler_json(rasc / "_apoio" / "midia.json", {})
    pend = []
    arq99 = rasc / "99-cobertura.md"
    lacunas_txt, lacunas_linhas = ler_lacunas(rasc)
    lacunas = set(lacunas_linhas)
    for l in lacunas:
        indice.setdefault(l, {"id": l, "tipo": "LAC", "arquivo": "99-cobertura.md"})
    # textos para busca de citações
    mds = [q for q in rasc.rglob("*.md") if not {"importadas", "_trabalho"} & set(q.relative_to(rasc).parts)]
    textos = {q.relative_to(rasc).as_posix(): q.read_text(encoding="utf-8") for q in mds}
    # o conteúdo das fontes (fontes/*.md) é literal: um código parecido com um ID dentro de um documento não é citação
    tudo = "\n".join(re.sub(r"BXI-\d{3,4}\s*[:\s]\s*[A-Z]{2,4}-\d{3,4}", "", t) for k, t in textos.items()
                     if k != "99-cobertura.md" and not k.startswith("fontes/"))
    linhas_fontes = {}
    for k in textos:
        if k == "01-fontes.md" or re.match(r"01-fontes-.*\.md$", k):
            for cab, ls in ler_tabelas_md(sem_frontmatter(textos[k])):
                for l in ls:
                    if l and re.fullmatch(r"FNT-\d{3,4}", l[0]):
                        linhas_fontes[l[0]] = " ".join(l)
    linhas_tab = []
    from collections import Counter
    sit = Counter()
    for f in inv["fontes"]:
        fid = f["id"]
        sit[f["situacao"]] += 1
        detalhe = sorted((rasc / "fontes").glob(fid + "-*.md"))
        integral = (rasc / "fontes" / "integral" / (fid + ".txt")).exists()
        e = extr.get(fid, {})
        if f["situacao"] == "removida":
            if detalhe or integral or any((rasc / "fontes" / d / fid).exists() for d in ("tabelas", "paginas")):
                pend.append("%s foi removida da origem, mas ainda tem arquivos em fontes/ (rode kb.py extrair)" % fid)
            outros = [k for k, t in textos.items() if Path(k).name not in ARQUIVOS_DO_SCRIPT and not k.startswith("fontes/")
                      and re.search(r"\b%s\b" % fid, t)]
            if outros:
                pend.append("%s foi removida da origem, mas ainda é citada em: %s" % (fid, ", ".join(outros)))
            linhas_tab.append("| %s | %s | removida | — | — |" % (fid, f["caminho"]))
            continue
        lac = sorted(l for l, t in lacunas_linhas.items() if re.search(r"\b%s\b" % fid, t))
        ok = True
        if fid not in linhas_fontes:
            pend.append("%s (%s) não está em 01-fontes.md" % (fid, f["caminho"]))
            ok = False
        # Garantia de não perda: tudo o que o script guardou desta fonte continua lá, sem alteração,
        # e o que ele não conseguiu guardar foi transcrito (fontes/FNT-xxx-*.md) ou declarado como lacuna (LAC).
        if not e:
            pend.append("%s (%s) sem extração (rode kb.py extrair)" % (fid, f["caminho"]))
            ok = False
        elif "guardado" not in e or "md" not in e:
            pend.append("%s extraída por uma versão antiga do script (rode kb.py extrair --fonte %s)" % (fid, fid))
            ok = False
        else:
            for rel, h in sorted(e["guardado"].items()):
                q = rasc / rel
                if not q.exists():
                    pend.append("%s: arquivo guardado pelo script sumiu: %s (rode kb.py extrair --fonte %s)" % (fid, rel, fid))
                    ok = False
                elif sha256_arquivo(q) != h:
                    pend.append("%s: arquivo guardado pelo script foi alterado: %s (rode kb.py extrair --fonte %s)" % (fid, rel, fid))
                    ok = False
            imp = e.get("importada")
            if imp:
                pasta = rasc / imp["pasta"]
                n = sum(1 for q in pasta.rglob("*") if q.is_file()) if pasta.exists() else 0
                if n < imp["arquivos"]:
                    pend.append("%s: base importada incompleta em %s (%d de %d arquivos; rode kb.py extrair --fonte %s)" % (
                        fid, imp["pasta"], n, imp["arquivos"], fid))
                    ok = False
            if e.get("faltas") and not lac:
                pend.append("%s (%s): o script não conseguiu guardar todo o conteúdo (%s) — declare uma lacuna em "
                            "99-cobertura.md (| LAC-xxx | o que faltou | %s | motivo |)" % (fid, f["caminho"], "; ".join(e["faltas"]), fid))
                ok = False
        if f["tipo"].startswith("base-") and not re.search(r"BXI-\d{3}[^\n]*%s|%s[^\n]*BXI-\d{3}" % (fid, fid), textos.get("10-bases-importadas.md", "")):
            pend.append("%s é uma base importada e não está registrada em 10-bases-importadas.md (BXI)" % fid)
            ok = False
        cit = len(re.findall(r"\b%s\b" % fid, tudo))
        linhas_tab.append("| %s | %s | %s | %s | %s |" % (fid, f["caminho"], f["situacao"], e.get("status", "—"),
                                                          ("coberta" if ok else "PENDENTE") + (" (%s)" % ", ".join(lac) if lac else "") + " · %d citações" % cit))
    # imagens: todas ficam guardadas em midia/ e listadas em 08 pelo script (garantia de não perda)
    ativas_ids = {f["id"] for f in inv["fontes"] if f["situacao"] != "removida"}
    ids_midia = set()
    for h, v in midia.items():
        if not ativas_ids & set(v["fontes"]):
            continue
        ids_midia.add(v["id"])
        q = rasc / v["arquivo"]
        if not q.exists():
            pend.append("imagem guardada pelo script sumiu: %s (rode kb.py extrair --fonte %s)" % (v["arquivo"], " ".join(v["fontes"])))
        elif sha256_arquivo(q) != h:
            pend.append("imagem guardada pelo script foi alterada: %s (rode kb.py extrair --fonte %s)" % (v["arquivo"], " ".join(v["fontes"])))
    for q in (rasc / "midia").glob("*"):
        mid = re.match(r"((?:IMG|DGR)-\d{3,4})", q.name)
        if mid and mid.group(1).startswith("IMG-") and mid.group(1) not in ids_midia:
            pend.append("arquivo midia/%s não veio do kb.py extrair (IDs IMG são do script; diagramas usam DGR)" % q.name)
        if mid and mid.group(1).startswith("DGR-") and mid.group(1) not in indice:
            pend.append("arquivo midia/%s sem registro em 08-imagens-e-diagramas.md" % q.name)
    arquivos_midia = {re.match(r"((?:IMG|DGR)-\d{3,4})", q.name).group(1) for q in (rasc / "midia").glob("*")
                      if re.match(r"(?:IMG|DGR)-\d{3,4}", q.name)}
    for i, e in indice.items():
        if i.startswith("IMG-") and e.get("arquivo") and i not in arquivos_midia:
            pend.append("%s está em 08-imagens-e-diagramas.md mas o arquivo não existe em midia/ (remova a linha)" % i)
    for i, e in indice.items():
        if i.startswith("TAB-") and e.get("arquivo") and not e.get("xlsx"):
            pend.append("%s definida em 07-tabelas.md sem dados/%s-*.xlsx (use kb.py tabela)" % (i, i))
    for q in (rasc / "dados").glob("TAB-*.xlsx"):
        tid = re.match(r"(TAB-\d{3,4})", q.name).group(1)
        if tid not in indice:
            pend.append("dados/%s sem linha em 07-tabelas.md" % q.name)
    # citações a IDs inexistentes
    citados = set(re.findall(r"\b" + ID_RE + r"\b", tudo))
    for c in sorted(citados - set(indice) - ids_midia):
        if c.startswith("FNT-") and c in {f["id"] for f in inv["fontes"]}:
            continue
        pend.append("ID citado mas não definido: %s" % c)
    # definições duplicadas
    defs, _ = coletar_definicoes(rasc)
    cont = Counter(d[0] for d in defs if not d[2].endswith("#detalhe"))
    for i, n in cont.items():
        if n > 1:
            pend.append("ID definido %d vezes: %s" % (n, i))
    # frontmatter
    for k, t in textos.items():
        if k == "99-cobertura.md":
            continue
        if not t.startswith("---") or "kb_versao:" not in t[:600]:
            pend.append("%s sem frontmatter do contrato" % k)
        elif not re.search(r'(?m)^versao:\s*"?%s"?\s*$' % versao, t[:800]):
            pend.append("%s com 'versao' diferente de %s no frontmatter" % (k, versao))
    obrig = ["00-LEIA-PRIMEIRO", "01-fontes", "02-temas", "07-tabelas", "08-imagens-e-diagramas", "10-bases-importadas"]
    for o in obrig:
        if o + ".md" not in textos:
            pend.append("arquivo obrigatório ausente: %s.md%s" % (o, " (escrito pelo Claude a partir de _trabalho/sumario.md)" if o == "02-temas" else ""))
    ativas = [f for f in inv["fontes"] if f["situacao"] != "removida"]
    cobertas = sum(1 for l in linhas_tab if "| coberta" in l)
    corpo = """---
kb_versao: "%s"
base: "%s"
versao: "%s"
documento: "99-cobertura"
titulo: "Cobertura"
gerado_em: "%s"
fontes: "todas"
ids: %s
resumo: "Quais fontes foram cobertas, o que ficou pendente e as lacunas declaradas."
---

Cobertura da base **%s@%s** (gerado por `kb.py cobertura` em %s; a seção "Lacunas declaradas" é mantida entre execuções).

## Resumo
- Fontes ativas: %d (cobertas: %d)
- Situação em relação à versão anterior: %s
- IDs na base: %d
- Pendências: %d

## Fontes
| Fonte | Caminho | Situação | Extração | Cobertura |
|---|---|---|---|---|
%s

## Pendências
%s

## Lacunas declaradas
%s
""" % (CONTRATO, kb.nome, versao, hoje(), json.dumps(sorted(lacunas)), kb.nome, versao, agora(), len(ativas), cobertas,
       ", ".join("%s=%d" % kv for kv in sit.items()), len(indice), len(pend), "\n".join(linhas_tab),
       "\n".join("- PENDENTE: " + p for p in pend) or "Nenhuma.",
       lacunas_txt or "Nenhuma.\n\n<!-- Formato: | LAC-001 | O que não pôde ser lido | Fonte | Motivo | -->")
    arq99.write_text(corpo, encoding="utf-8")
    print("Cobertura %s: %d/%d fontes ativas cobertas | %d pendências" % (versao, cobertas, len(ativas), len(pend)))
    for p in pend[:80]:
        print("  - " + p)
    if len(pend) > 80:
        print("  ... e mais %d (ver 99-cobertura.md)" % (len(pend) - 80))
    return pend


# ---------------------------------------------------------------- selo e verificação
def gerar_versoes_md(kb, reg):
    linhas = ["# Versões de %s" % kb.nome, "",
              "Registro de todas as versões seladas. Cada versão é completa e imutável. Versão atual: **%s**." % reg.get("atual"), "",
              "| Versão | Selada em | Anterior | Fontes | Novas | Alteradas | Removidas | IDs | Hash do manifesto | Nota |",
              "|---|---|---|---|---|---|---|---|---|---|"]
    for v in reg["versoes"]:
        s = v.get("situacao_fontes", {})
        linhas.append("| %s | %s | %s | %d | %d | %d | %d | %d | `%s` | %s |" % (
            v["versao"], v["selada_em"], v.get("anterior") or "—", v.get("fontes_ativas", 0), s.get("nova", 0),
            s.get("alterada", 0), s.get("removida", 0), v.get("ids", 0), v["hash_manifesto"][:16], (v.get("nota") or "").replace("|", "/")))
    linhas += ["", "Para conferir a integridade: `python kb.py verificar --base <esta pasta>`."]
    (kb.raiz / "VERSOES.md").write_text("\n".join(linhas) + "\n", encoding="utf-8")


def cmd_selar(a):
    kb = KB(a.base)
    rasc = kb.exigir_rascunho()
    versao = kb.versao_rascunho()
    if (kb.raiz / versao).exists():
        erro("%s já existe e é imutável" % versao)
    pend = cmd_cobertura(a)
    if pend:
        erro("há %d pendências; resolva-as ou declare lacunas (LAC) antes de selar" % len(pend))
    indice = cmd_consolidar(a, silencioso=True)
    info = ler_json(rasc / "_apoio" / "rascunho.json", {})
    inv = ler_json(rasc / "_apoio" / "inventario.json")
    for f in inv["fontes"]:
        f.pop("_local", None)
    gravar_json(rasc / "_apoio" / "inventario.json", inv)
    shutil.rmtree(rasc / "_trabalho", ignore_errors=True)
    if (rasc / "_apoio" / "rascunho.json").exists():
        (rasc / "_apoio" / "rascunho.json").unlink()
    arquivos = []
    for q in sorted(x for x in rasc.rglob("*") if x.is_file()):
        rel = q.relative_to(rasc).as_posix()
        if rel in ("SELO.json", "_apoio/manifesto.json"):
            continue
        arquivos.append({"arquivo": rel, "bytes": q.stat().st_size, "sha256": sha256_arquivo(q)})
    man = {"base": kb.nome, "versao": versao, "arquivos": arquivos}
    gravar_json(rasc / "_apoio" / "manifesto.json", man)
    h_man = sha256_arquivo(rasc / "_apoio" / "manifesto.json")
    from collections import Counter
    sit = dict(Counter(f["situacao"] for f in inv["fontes"]))
    selo = {"base": kb.nome, "versao": versao, "identificador": "%s@%s" % (kb.nome, versao), "contrato": CONTRATO,
            "selada_em": agora(), "anterior": info.get("anterior"), "origem": info.get("origem"), "origem_url": info.get("origem_url"),
            "arquivos": len(arquivos), "hash_manifesto": h_man, "situacao_fontes": sit,
            "fontes_ativas": sum(1 for f in inv["fontes"] if f["situacao"] != "removida"),
            "ids": dict(Counter(e["tipo"] for e in indice.values())), "nota": a.nota}
    gravar_json(rasc / "SELO.json", selo)
    destino = kb.raiz / versao
    os.replace(rasc, destino)
    somente_leitura(destino)
    reg = kb.registro()
    reg["versoes"].append({"versao": versao, "selada_em": selo["selada_em"], "anterior": selo["anterior"],
                           "hash_manifesto": h_man, "arquivos": len(arquivos), "fontes_ativas": selo["fontes_ativas"],
                           "situacao_fontes": sit, "ids": len(indice), "origem": selo["origem"], "origem_url": selo["origem_url"],
                           "nota": a.nota})
    reg["atual"] = versao
    gravar_json(kb.reg_path, reg)
    gerar_versoes_md(kb, reg)
    print("\nSELADA: %s@%s | %d arquivos | manifesto %s" % (kb.nome, versao, len(arquivos), h_man[:16]))
    print("Pasta: %s (somente leitura). Registro atualizado em versoes.json e VERSOES.md." % destino)


def cmd_verificar(a):
    kb = KB(a.base)
    alvos = [a.versao] if a.versao else kb.seladas()
    if not alvos:
        erro("nenhuma versão selada em " + str(kb.raiz))
    reg = {v["versao"]: v for v in kb.registro()["versoes"]}
    problemas = 0
    for v in alvos:
        d = kb.raiz / v
        selo = ler_json(d / "SELO.json")
        man_p = d / "_apoio" / "manifesto.json"
        if not selo or not man_p.exists():
            print("%s: SEM SELO" % v)
            problemas += 1
            continue
        erros = []
        h = sha256_arquivo(man_p)
        if h != selo["hash_manifesto"]:
            erros.append("manifesto alterado")
        if v in reg and reg[v]["hash_manifesto"] != selo["hash_manifesto"]:
            erros.append("SELO.json diverge de versoes.json")
        man = ler_json(man_p)
        listados = set()
        for e in man["arquivos"]:
            q = d / e["arquivo"]
            listados.add(e["arquivo"])
            if not q.exists():
                erros.append("faltando: " + e["arquivo"])
            elif sha256_arquivo(q) != e["sha256"]:
                erros.append("alterado: " + e["arquivo"])
        for q in d.rglob("*"):
            if q.is_file():
                rel = q.relative_to(d).as_posix()
                if rel not in listados and rel not in ("SELO.json", "_apoio/manifesto.json"):
                    erros.append("arquivo extra: " + rel)
        print("%s: %s" % (v, "ÍNTEGRA (%d arquivos)" % len(man["arquivos"]) if not erros else "VIOLADA"))
        gravaveis = [e["arquivo"] for e in man["arquivos"] if (d / e["arquivo"]).exists() and arquivo_gravavel(d / e["arquivo"])]
        if gravaveis:
            print("   aviso: %d arquivos sem proteção de escrita (comum depois de copiar a base). "
                  "Para proteger: kb.py proteger --base <pasta> --versao %s" % (len(gravaveis), v))
        for e in erros[:50]:
            print("   - " + e)
        problemas += bool(erros)
    sys.exit(1 if problemas else 0)


def arquivo_gravavel(p):
    return bool(os.stat(p).st_mode & stat.S_IWRITE)


def cmd_proteger(a):
    """Reaplica somente leitura numa versão selada (útil depois de copiar a base para outro computador)."""
    kb = KB(a.base)
    alvos = [a.versao] if a.versao else kb.seladas()
    for v in alvos:
        d = kb.raiz / v
        if not (d / "SELO.json").exists():
            print("%s: sem selo, ignorada" % v)
            continue
        somente_leitura(d)
        print("%s: protegida (somente leitura)" % v)


def cmd_status(a):
    kb = KB(a.base)
    reg = kb.registro()
    print("Base: %s  (%s)" % (kb.nome, kb.raiz))
    print("Versões seladas: %s | atual: %s" % (", ".join(kb.seladas()) or "nenhuma", reg.get("atual")))
    r = kb.rascunho()
    if r:
        inv = ler_json(r / "_apoio" / "inventario.json", {"fontes": []})
        ex = ler_json(r / "_apoio" / "extracao.json", {})
        from collections import Counter
        print("Rascunho aberto: %s | fontes: %s | extraídas: %d" % (
            r.name, dict(Counter(f["situacao"] for f in inv["fontes"])), len(ex)))
    else:
        print("Nenhum rascunho aberto.")


def cmd_descartar(a):
    kb = KB(a.base)
    r = kb.exigir_rascunho()
    if not a.confirmar:
        erro("use --confirmar para apagar o rascunho %s" % r.name)
    tornar_gravavel(r)
    shutil.rmtree(r)
    print("Rascunho %s descartado. Versões seladas intactas." % r.name)


def main():
    ap = argparse.ArgumentParser(description="BRQ Knowledge Builder — base de conhecimento versionada")
    sp = ap.add_subparsers(dest="cmd", required=True)
    p = sp.add_parser("iniciar"); p.add_argument("origem"); p.add_argument("--base", required=True)
    p.add_argument("--origem-url"); p.add_argument("--do-zero", action="store_true")
    p = sp.add_parser("extrair"); p.add_argument("--base", required=True); p.add_argument("--todos", action="store_true")
    p.add_argument("--fonte", nargs="*")
    p = sp.add_parser("renderizar"); p.add_argument("--base", required=True); p.add_argument("--fonte", required=True); p.add_argument("--paginas")
    p = sp.add_parser("tabela"); p.add_argument("--base", required=True); p.add_argument("--csv", required=True)
    p.add_argument("--id", required=True); p.add_argument("--titulo", required=True); p.add_argument("--fonte", required=True)
    p.add_argument("--local", required=True); p.add_argument("--obs"); p.add_argument("--texto", action="store_true")
    for n in ("consolidar", "cobertura", "status"):
        p = sp.add_parser(n); p.add_argument("--base", required=True)
    p = sp.add_parser("selar"); p.add_argument("--base", required=True); p.add_argument("--nota", default="")
    p = sp.add_parser("verificar"); p.add_argument("--base", required=True); p.add_argument("--versao")
    p = sp.add_parser("proteger"); p.add_argument("--base", required=True); p.add_argument("--versao")
    p = sp.add_parser("mosaico"); p.add_argument("--base", required=True); p.add_argument("--fonte", nargs="*")
    p = sp.add_parser("descartar"); p.add_argument("--base", required=True); p.add_argument("--confirmar", action="store_true")
    a = ap.parse_args()
    {"iniciar": cmd_iniciar, "extrair": cmd_extrair, "renderizar": cmd_renderizar, "tabela": cmd_tabela,
     "consolidar": cmd_consolidar, "cobertura": lambda x: sys.exit(1 if cmd_cobertura(x) else 0), "selar": cmd_selar,
     "verificar": cmd_verificar, "proteger": cmd_proteger, "mosaico": cmd_mosaico, "status": cmd_status, "descartar": cmd_descartar}[a.cmd](a)


if __name__ == "__main__":
    main()
