#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
RELOGIOS EXCEL + AFD  (arquivo unico)
Janela com botoes para:
  - ler NOME, CPF e FOTO de uma planilha Excel e cadastrar nos relogios (com foto);
  - baixar o AFD de cada relogio e salvar em pasta (pasta AFD, uma subpasta por relogio).
Relogios: Control iD (fcgi), Intelbras/Dahua (RPC2), EVO/AiFace (/api).
Rodar:  python RelogiosExcelAFD.py      (precisa: pip install requests openpyxl pillow)
Gerar .exe:  GERAR_EXE.bat
"""
import os
import re
import json
import base64
import hashlib
from datetime import datetime, timedelta, timezone

import requests
import urllib3
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

SAIDA = os.path.join(os.path.dirname(os.path.abspath(__file__)), "AFD")
TIMEOUT = (6, 60)
HEADERS = {"ngrok-skip-browser-warning": "true", "User-Agent": "DimastecSync/1.0"}
UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"

# ====================================================================
# CRC-16 Modbus + geração de AFD 671 (para o ponto do AiFace)
# ====================================================================
def crc16_modbus(data: bytes) -> int:
    crc = 0xFFFF
    for b in data:
        crc ^= b
        for _ in range(8):
            crc = (crc >> 1) ^ 0xA001 if crc & 1 else crc >> 1
    return crc & 0xFFFF


def crc_hex(payload: str) -> str:
    return format(crc16_modbus(payload.encode("latin-1")), "04X")


def crc16_kermit(data: bytes) -> int:
    """CRC-16/KERMIT (CCITT-TRUE), exigido pela Portaria 671. '123456789' -> 0x2189."""
    crc = 0x0000
    for b in data:
        crc ^= b
        for _ in range(8):
            crc = (crc >> 1) ^ 0x8408 if crc & 1 else crc >> 1
    return crc & 0xFFFF


def crc_hex_671(payload: str) -> str:
    return format(crc16_kermit(payload.encode("latin-1")), "04X")


def _dh_671(dt):
    """Campo DH (24 chars): AAAA-MM-ddThh:mm:00-0300 (fuso sem dois-pontos)."""
    return dt.strftime("%Y-%m-%dT%H:%M:00") + "-0300"


# Prefixo fixo do cabeçalho 1510 (extraído de um AFD real do REP_01: NSR+tipo+
# empregador zerado + "ControliD" + serial). Formato que o .exe importa com sucesso.
HEADER1510_PREFIXO = ("0000000001100000000000000000000000000ControliD"
                      + " " * 141 + "06613665520293897")   # 204 chars


def montar_header_1510(data_ini_ddmmaaaa, data_fim_ddmmaaaa):
    """Cabeçalho tipo 1 (Portaria 1510)."""
    ger = datetime.now().strftime("%d%m%Y")
    hora = datetime.now().strftime("%H%M")
    h = HEADER1510_PREFIXO + data_ini_ddmmaaaa + data_fim_ddmmaaaa + ger + hora
    return h + crc_hex(h)


def montar_trailer_1510(qtd_tipo3):
    """Trailer tipo 9 (Portaria 1510): NSR + 5 contadores(9) + '9'."""
    return "999999999" + "000000000" + f"{qtd_tipo3:09d}" + "000000000" * 3 + "9"


def linha_tipo3_1510(nsr, dt, ident):
    """Marcação tipo 3 (1510): NSR(9)+3+DDMMAAAA(8)+HHMM(4)+PIS(12)+CRC(4)."""
    payload = (f"{nsr:09d}3{dt.strftime('%d%m%Y')}{dt.strftime('%H%M')}"
               f"{str(ident)[-12:].rjust(12, '0')}")
    return payload + crc_hex(payload)


def gerar_afd_1510(punches, desc):
    """Gera AFD no formato Portaria 1510 (o que o MyDhas/.exe aceita)."""
    punches = sorted(punches, key=lambda p: p[0])
    if not punches:
        return None, 0
    d_ini = punches[0][0].strftime("%d%m%Y")
    d_fim = punches[-1][0].strftime("%d%m%Y")
    linhas = [montar_header_1510(d_ini, d_fim)]
    for i, (dt, ident) in enumerate(punches, 1):
        linhas.append(linha_tipo3_1510(i, dt, ident))
    linhas.append(montar_trailer_1510(len(punches)))
    nome = os.path.join(SAIDA, f"AFD_{desc}_{datetime.now():%Y%m%d_%H%M%S}.txt")
    # newline="" evita a tradução automática de \n -> \r\n (que geraria \r\r\n
    # e faz o MyDhas recusar o arquivo com "Failed to import clocking").
    with open(nome, "w", encoding="latin-1", newline="") as f:
        f.write("\r\n".join(linhas) + "\r\n")
    return nome, len(punches)


# ====================================================================
# AFD Portaria 671/2021  (leiaute "004") — formato que o MyDhas aceita
# ====================================================================
def montar_header_671(d_ini, d_fim, emp=None):
    """Cabeçalho tipo 1 (671). 302 chars (298 + CRC-16/KERMIT)."""
    emp = emp or {}
    cnpj = re.sub(r"[^0-9]", "", str(emp.get("cnpj", "")))[:14].rjust(14, "0")
    razao = str(emp.get("razao", "EMPREGADOR"))[:150].ljust(150)
    serial = re.sub(r"[^0-9]", "", str(emp.get("serial", "")))[:17].rjust(17, "0")
    fab = re.sub(r"[^0-9]", "", str(emp.get("fab_cnpj", "")))[:14].rjust(14, "0")
    modelo = str(emp.get("modelo", "REP_C"))[:30].ljust(30)
    corpo = (
        "000000000"            # 1  NSR
        "1"                    # 2  tipo
        "1"                    # 3  id empregador = CNPJ
        + cnpj                 # 4  CNPJ (14)
        + "00000000000000"     # 5  CNO/CAEPF (14)
        + razao                # 6  razão social (150)
        + serial               # 7  nº fabricação REP-C (17)
        + d_ini                # 8  data inicial (10, AAAA-MM-dd)
        + d_fim                # 9  data final (10)
        + _dh_671(datetime.now())  # 10 data/hora geração (24)
        + "004"                # 11 versão do leiaute
        + "1"                  # 12 id fabricante = CNPJ
        + fab                  # 13 CNPJ fabricante (14)
        + modelo               # 14 modelo (30)
    )
    return corpo + crc_hex_671(corpo)


def linha_tipo3_671(nsr, dt, ident):
    """Marcação tipo 3 (671): NSR(9)+'3'+DH(24)+CPF(12)+CRC(4) = 50 chars."""
    cpf12 = re.sub(r"[^0-9]", "", str(ident))[-12:].rjust(12, "0")
    corpo = f"{nsr:09d}3{_dh_671(dt)}{cpf12}"
    return corpo + crc_hex_671(corpo)


def montar_trailer_671(qtd3):
    """Trailer tipo 9 (671): 999999999 + contadores tipos 2,3,4,5,6,7 + '9' = 64."""
    return "999999999" + "000000000" + f"{qtd3:09d}" + "000000000" * 4 + "9"


def gerar_afd_671(punches, desc, emp=None):
    """Gera AFD no formato Portaria 671 (leiaute 004) a partir das batidas."""
    punches = sorted(punches, key=lambda p: p[0])
    if not punches:
        return None, 0
    d_ini = punches[0][0].strftime("%Y-%m-%d")
    d_fim = punches[-1][0].strftime("%Y-%m-%d")
    linhas = [montar_header_671(d_ini, d_fim, emp)]
    for i, (dt, ident) in enumerate(punches, 1):
        linhas.append(linha_tipo3_671(i, dt, ident))
    linhas.append(montar_trailer_671(len(punches)))
    nome = os.path.join(SAIDA, f"AFD_{desc}_{datetime.now():%Y%m%d_%H%M%S}.txt")
    with open(nome, "w", encoding="latin-1", newline="") as f:
        f.write("\r\n".join(linhas) + "\r\n")
    return nome, len(punches)


def preparar_foto_aiface(jpeg, max_bytes=200000, max_dim=800):
    """Prepara a foto para o EVO. Se já cabe, manda a ORIGINAL sem recomprimir
    (recompressão agressiva degradava o rosto e o detector de face recusava).
    Só redimensiona/comprime quando a imagem é realmente grande."""
    try:
        from PIL import Image
        from io import BytesIO
    except ImportError:
        return jpeg, False  # sem Pillow: manda original
    try:
        im = Image.open(BytesIO(jpeg))
        w, h = im.size
        if max(w, h) <= max_dim and len(jpeg) <= max_bytes:
            return jpeg, True          # já está boa: preserva qualidade total
        im = im.convert("RGB")
        if max(w, h) > max_dim:
            r = max_dim / max(w, h)
            im = im.resize((max(1, int(w * r)), max(1, int(h * r))))
        q = 92
        buf = BytesIO()
        while q >= 40:
            buf = BytesIO()
            im.save(buf, "JPEG", quality=q)
            if buf.tell() <= max_bytes:
                break
            q -= 8
        return buf.getvalue(), True
    except Exception:
        return jpeg, False


def parece_html(resp):
    ct = resp.headers.get("Content-Type", "").lower()
    ini = resp.content[:200].lstrip().lower()
    return "text/html" in ct or ini.startswith(b"<!doctype html") or ini.startswith(b"<html")


def ids_do_afd(texto):
    ids = set()
    for l in texto.splitlines():
        l = l.strip()
        if len(l) < 20 or l[9:10] != "3":
            continue
        e671 = len(l) >= 50 and l[20:21] == "T"
        ids.add((l[34:46] if e671 else l[22:34]).lstrip("0") or "0")
    return sorted(i for i in ids if i.isdigit())


def datas_do_afd(texto):
    """Menor e maior data das marcações (para startDate/endDate do import)."""
    datas = []
    for l in texto.splitlines():
        l = l.strip()
        if len(l) < 20 or l[9:10] != "3":
            continue
        try:
            if len(l) >= 50 and l[20:21] == "T":     # 671: ISO em [10:29]
                datas.append(datetime.strptime(l[10:29], "%Y-%m-%dT%H:%M:%S"))
            else:                                    # 1510: DDMMAAAA[10:18]+HHMM[18:22]
                datas.append(datetime.strptime(l[10:22], "%d%m%Y%H%M"))
        except ValueError:
            continue
    if not datas:
        return None, None
    return (min(datas).strftime("%Y-%m-%dT00:00:00"),
            max(datas).strftime("%Y-%m-%dT23:59:59"))


def novo_http():
    s = requests.Session(); s.headers.update(HEADERS); s.verify = False
    return s


# ====================================================================
# ENVIO DE CADASTROS + FOTOS  (MyDhas -> equipamento)
# ====================================================================
def _detectar_tipo(device, log):
    tipo = str(device.get("tipo", "controlid")).lower()
    if tipo != "auto":
        return tipo
    base = str(device.get("ip", "")).rstrip("/")
    user = device.get("user", "admin"); pw = device.get("password", "admin")
    # 1) Control iD (login.fcgi)
    try:
        r = novo_http().post(f"{base}/login.fcgi",
                             json={"login": user, "password": pw}, timeout=TIMEOUT)
        if r.status_code == 200 and not parece_html(r) and r.json().get("session"):
            return "controlid"
    except Exception:
        pass
    # 2) RPC2 (Intelbras/Dahua)
    try:
        if RPC2(base, log).login(user, pw):
            return "rpc2"
    except Exception:
        pass
    # 3) AiFace (EVO) por padrão
    return "aiface"


def enviar_cadastros(device, usuarios, mydhas, log):
    desc = device.get("description", device.get("id", "?"))
    base = str(device.get("ip", "")).rstrip("/")
    tipo = _detectar_tipo(device, log)
    log(f"   tipo detectado: {tipo}")
    if tipo in ("aiface", "evo", "facial"):
        return _enviar_aiface(base, device, usuarios, mydhas, log)
    if tipo in ("rpc2", "intelbras", "dahua"):
        return _enviar_rpc2(base, device, usuarios, mydhas, log)
    return _enviar_controlid(base, device, usuarios, mydhas, log)


def _enviar_controlid(base, device, usuarios, mydhas, log):
    s = novo_http()
    r = s.post(f"{base}/login.fcgi", json={"login": device.get("user", "admin"),
               "password": device.get("password", "admin")}, timeout=TIMEOUT)
    session = (r.json() or {}).get("session")
    if not session:
        raise RuntimeError("login.fcgi sem session")
    P = {"session": session}
    ok = fotos = 0
    for u in usuarios:
        if not u["cpf"]:
            continue
        uid = int(u["cpf"])
        try:
            # cria o usuário; se já existir (create falha), atualiza via modify_objects.
            rc = s.post(f"{base}/create_objects.fcgi", params=P,
                        json={"object": "users", "values": [{"id": uid, "name": u["nome"],
                              "registration": u["cpf"]}]}, timeout=TIMEOUT)
            if rc.status_code != 200:
                s.post(f"{base}/modify_objects.fcgi", params=P,
                       json={"object": "users",
                             "values": {"name": u["nome"], "registration": u["cpf"]},
                             "where": {"users": {"id": uid}}}, timeout=TIMEOUT)
            # vínculo c_users (CPF); ignora se já existir
            s.post(f"{base}/create_objects.fcgi", params=P,
                   json={"object": "c_users", "values": [{"user_id": uid, "cpf": u["cpf"]}]},
                   timeout=TIMEOUT)
            ok += 1
        except Exception as e:
            log(f"   ❌ {u['nome'][:25]}: {e}"); continue
        foto = mydhas.baixar_foto(u.get("imagePath"))
        if foto:
            try:
                rf = s.post(f"{base}/user_set_image.fcgi",
                            params={**P, "user_id": uid,
                                    "timestamp": int(datetime.now().timestamp()), "match": 0},
                            data=foto,
                            headers={"Content-Type": "application/octet-stream", "User-Agent": UA},
                            timeout=TIMEOUT)
                j = rf.json() if rf.text.strip().startswith("{") else {}
                if rf.status_code == 200 and j.get("success", True):
                    fotos += 1
                else:
                    log(f"   ⚠️ foto {u['nome'][:20]}: {rf.text[:80]}")
            except Exception as e:
                log(f"   ⚠️ foto {u['nome'][:20]}: {e}")
    log(f"   ✅ {ok} cadastro(s), {fotos} foto(s).")
    return ok, fotos


def _enviar_aiface(base, device, usuarios, mydhas, log):
    """EVO/AiFace. NUNCA apaga ninguém: quem já existe no relógio é ATUALIZADO
    (setuserinfo no mesmo enrollid = CPF); quem não existe é CRIADO já com a foto."""
    s = novo_http(); s.headers["Content-Type"] = "application/json"
    api = f"{base}/api"; pw = device.get("password", "12345")

    def cmd(p, tentativas=3):
        ult = None
        for _ in range(tentativas):
            r = s.post(api, data=json.dumps(p), timeout=(6, 120))
            if parece_html(r):            # aviso do ngrok / resposta intermitente -> repete
                ult = "resposta HTML (túnel/ngrok)"; continue
            return r.json()
        raise RuntimeError(ult or "falha repetida")

    d = cmd({"cmd": "login", "username": device.get("user", "admin"),
             "password": pw, "rememberMe": False})
    if not d.get("result"):
        raise RuntimeError(f"login recusado: {d}")

    # quem já está cadastrado no EVO (para saber se é atualização ou cadastro novo)
    existentes = set()
    try:
        stn = 1
        for _ in range(1000):
            d = cmd({"cmd": "getuserlist", "password": pw, "stn": stn})
            if not d.get("result"):
                break
            recs = d.get("record", []) or []
            for r in recs:
                existentes.add(str(r.get("id", r.get("enrollid", ""))).lstrip("0"))
            to, count = d.get("to"), d.get("count")
            if not recs or (to and count and to >= count):
                break
            stn = (to or stn + len(recs)) + 1
    except Exception as e:
        log(f"   ⚠️ não consegui listar os usuários do EVO ({str(e)[:60]}); sigo atualizando/criando.")
    log(f"   {len(existentes)} usuário(s) já cadastrado(s) no EVO.")

    sem_pil_avisado = False
    criados = atualizados = fotos = 0
    for u in usuarios:
        if not u.get("cpf"):
            log(f"   ❌ {u['nome'][:25]}: sem CPF, pulado.")
            continue
        enrollid = int(u["cpf"])
        existe = str(enrollid) in existentes
        base_payload = {"password": pw, "cmd": "setuserinfo", "enrollid": enrollid,
                        "name": u["nome"], "departmant": "1", "shiftid": 0, "admin": 0,
                        "pwd": 0, "card": 0, "zoneid": 0, "groupid": 0, "verifymode": 0}
        foto = mydhas.baixar_foto(u.get("imagePath"))
        face_b64 = None
        if foto:
            foto2, reduzida = preparar_foto_aiface(foto)
            if not reduzida and not sem_pil_avisado:
                log("   ⚠️ Pillow não instalado — fotos grandes podem ser recusadas.")
                sem_pil_avisado = True
            face_b64 = base64.b64encode(foto2).decode("ascii")
        try:
            payload = dict(base_payload)
            if face_b64:
                payload["face"] = face_b64
            r = cmd(payload)
            face_ok = bool(r.get("result")) and bool(face_b64)
            if not r.get("result") and r.get("msg") == "file is too big" and face_b64:
                log(f"   ⚠️ {u['nome'][:25]}: foto grande demais; enviando só o cadastro.")
                r = cmd(base_payload)
                face_ok = False
            if not r.get("result"):
                log(f"   ❌ {u['nome'][:25]}: {r}")
                continue
            if existe:
                atualizados += 1
                log(f"   🔄 {u['nome'][:30]} atualizado{' (com foto)' if face_ok else ''}")
            else:
                criados += 1
                existentes.add(str(enrollid))
                log(f"   ➕ {u['nome'][:30]} cadastrado{' (com foto)' if face_ok else ''}")
            if face_ok:
                fotos += 1
        except Exception as e:
            log(f"   ❌ {u['nome'][:25]}: {str(e)[:80]}")

    log(f"   ✅ EVO: {criados} novo(s), {atualizados} atualizado(s), {fotos} foto(s) enviada(s). "
        "Ninguém foi apagado.")
    return criados + atualizados, fotos


# ====================================================================
# INTELBRAS / DAHUA  (protocolo RPC2)
# ====================================================================
def _md5u(s):
    return hashlib.md5(s.encode("utf-8")).hexdigest().upper()


class RPC2:
    """Cliente mínimo do RPC2 (Intelbras/Dahua) com login por desafio MD5."""
    def __init__(self, base, log):
        self.base = base.rstrip("/")
        self.log = log
        self.s = novo_http()
        self.s.headers["Content-Type"] = "application/json"
        self.session = None
        self._id = 0

    def _call(self, method, params=None, object_=None, url=None):
        self._id += 1
        payload = {"method": method, "params": params, "id": self._id}
        if self.session is not None:
            payload["session"] = self.session
        if object_ is not None:
            payload["object"] = object_
        r = self.s.post(url or f"{self.base}/RPC2", data=json.dumps(payload), timeout=TIMEOUT)
        if parece_html(r):
            raise RuntimeError("resposta HTML (túnel/destino errado)")
        return r.json()

    def login(self, user, pw):
        # passo 1 — pega realm/random
        d = self._call("global.login",
                       {"userName": user, "password": "", "clientType": "Web3.0",
                        "loginType": "Direct", "authorityType": "Default"},
                       url=f"{self.base}/RPC2_Login")
        self.session = d.get("session")
        p = d.get("params", {}) or {}
        realm, random = p.get("realm", ""), p.get("random", "")
        enc = p.get("encryption", "Default")
        # passo 2 — hash do desafio
        a1 = _md5u(f"{user}:{realm}:{pw}")
        hash_ = _md5u(f"{user}:{random}:{a1}")
        d2 = self._call("global.login",
                        {"userName": user, "password": hash_, "clientType": "Web3.0",
                         "loginType": "Direct", "authorityType": "Default",
                         "passwordType": enc},
                        url=f"{self.base}/RPC2_Login")
        if not d2.get("result"):
            raise RuntimeError(f"login RPC2 recusado: {d2.get('error', d2)}")
        self.session = d2.get("session", self.session)
        return True

    def buscar_registros(self, dias=60):
        """Lê AccessControlCardRec (batidas) dos últimos N dias."""
        fim = datetime.now(timezone.utc).replace(tzinfo=None)
        ini = fim - timedelta(days=dias)
        di = ini.strftime("%Y-%m-%dT%H:%M:%SZ")
        dfim = fim.strftime("%Y-%m-%dT%H:%M:%SZ")

        obj = self._call("RecordFinder.factory.create",
                         {"name": "AccessControlCardRec"}).get("result")
        if not obj:
            raise RuntimeError("não criou RecordFinder")
        self._call("RecordFinder.startFind",
                   {"condition": {"Order": "Descent",
                                  "StartTimeRealUTC": di, "EndTimeRealUTC": dfim}},
                   object_=obj)
        szp = self._call("RecordFinder.getQuerySize", None, object_=obj).get("params", {})
        total = szp.get("count", szp.get("Size", 0)) or 0
        self.log(f"   registros no período: {total}")

        regs, buscados = [], 0
        while buscados < total:
            d = self._call("RecordFinder.doFind", {"count": 100}, object_=obj)
            pr = d.get("params", {}) or {}
            itens = pr.get("records") or pr.get("items") or []
            if not itens:
                # fallback doSeekFind
                d = self._call("RecordFinder.doSeekFind",
                               {"offset": buscados, "count": 100}, object_=obj)
                pr = d.get("params", {}) or {}
                itens = pr.get("records") or pr.get("items") or []
            if not itens:
                break
            regs.extend(itens)
            buscados += len(itens)
        try:
            self._call("RecordFinder.stopFind", None, object_=obj)
        except Exception:
            pass
        return regs


def _ponto_rpc2(base, user, pw, desc, log):
    cli = RPC2(base, log)
    log("🔑 RPC2 global.login ...")
    cli.login(user, pw)
    log("✅ login OK, lendo batidas (AccessControlCardRec)...")
    registros = cli.buscar_registros(dias=60)
    if registros:
        log(f"   (1º registro cru: {registros[0]})")

    punches, ignorados = [], 0
    for r in registros:
        ident = _primeiro(r, ("UserID", "CardNo", "CardName", "UserId"))
        # tempo: epoch (CreateTime) ou string (Time) ou UTC
        t = None
        if r.get("CreateTime"):
            try:
                t = datetime.fromtimestamp(int(r["CreateTime"]))
            except Exception:
                t = None
        if t is None:
            ts = _primeiro(r, ("Time", "TimeLocal", "CreateTimeLocal", "TimeRealUTC"))
            t = _parse_dt(str(ts)) if ts else None
        if ident is None or t is None:
            ignorados += 1
            continue
        sident = re.sub(r"[^0-9]", "", str(ident))
        if not sident:
            ignorados += 1
            continue
        ident_afd = sident.zfill(11) if len(sident) <= 11 else sident
        punches.append((t, ident_afd))

    if ignorados:
        log(f"   ⚠️ {ignorados} registro(s) sem id/hora válidos.")
    if not punches:
        raise RuntimeError("login OK, mas nenhuma batida válida no período.")
    nome, qtd = gerar_afd_671(punches, desc)
    log(f"✅ AFD gerado: {qtd} batida(s) de {len(registros)} registro(s).")
    return nome, open(nome, encoding="latin-1").read()


# ====================================================================
# EXTRAÇÃO DE PONTO  (equipamento -> AFD)
# ====================================================================
def extrair_ponto(device, log):
    desc = device.get("description", device.get("id", "?"))
    base = str(device.get("ip", "")).rstrip("/")
    tipo = str(device.get("tipo", "controlid")).lower()
    user = device.get("user", "admin"); pw = device.get("password", "admin")
    if tipo == "auto":
        tipo = _detectar_tipo(device, log)
        log(f"   tipo detectado: {tipo}")
    if tipo in ("aiface", "evo", "facial"):
        return _ponto_aiface(base, user, pw, desc, log)
    if tipo in ("rpc2", "intelbras", "dahua"):
        return _ponto_rpc2(base, user, pw, desc, log)
    return _ponto_controlid(base, user, pw, desc, log)


def _ponto_controlid(base, user, pw, desc, log):
    s = novo_http()
    log("🔑 login.fcgi ...")
    r = s.post(f"{base}/login.fcgi", json={"login": user, "password": pw}, timeout=TIMEOUT)
    if r.status_code == 404 or parece_html(r):
        raise RuntimeError("não é protocolo Control iD (404/HTML)")
    session = (r.json() or {}).get("session")
    if not session:
        raise RuntimeError("login sem session")
    log("✅ login OK, export_afd.fcgi ...")
    r = s.post(f"{base}/export_afd.fcgi", params={"session": session}, json={}, timeout=TIMEOUT)
    if r.status_code != 200 or not r.content or parece_html(r):
        raise RuntimeError(f"export_afd falhou ({r.status_code})")
    nome = os.path.join(SAIDA, f"AFD_{desc}_{datetime.now():%Y%m%d_%H%M%S}.txt")
    with open(nome, "wb") as f:
        f.write(r.content)
    return nome, r.content.decode("latin-1", "replace")


def _ponto_aiface(base, user, pw, desc, log):
    s = novo_http(); s.headers["Content-Type"] = "application/json"
    api = f"{base}/api"

    def cmd(p):
        r = s.post(api, data=json.dumps(p), timeout=TIMEOUT)
        if parece_html(r):
            raise RuntimeError("resposta HTML (túnel/destino errado)")
        return r.json()

    log("🔑 /api cmd=login ...")
    if not cmd({"cmd": "login", "username": user, "password": pw, "rememberMe": False}).get("result"):
        raise RuntimeError("login recusado")
    log("✅ login OK, baixando batidas...")

    registros = _coletar_logs_aiface(cmd, pw, log)
    if registros:
        log(f"   (1º registro cru: {registros[0]})")

    # TODAS as batidas vão para o AFD. IDs com <11 díg. ganham zeros à esquerda
    # (recupera CPF que começa com 0). O que não tiver id/hora válidos é listado.
    punches = []
    ignorados = []
    for r in registros:
        ident = _primeiro(r, ("enrollid", "userid", "id", "user", "pin"))
        t = _primeiro(r, ("time", "datetime", "logtime", "clock", "checktime", "date"))
        if ident is None or not t:
            ignorados.append((ident, r.get("name", ""), t, "sem id/hora"))
            continue
        sident = str(ident).strip()
        if not sident.isdigit():
            ignorados.append((ident, r.get("name", ""), t, "ID não numérico"))
            continue
        dt = _parse_dt(str(t))
        if not dt:
            ignorados.append((ident, r.get("name", ""), t, "data inválida"))
            continue
        ident_afd = sident.zfill(11) if len(sident) <= 11 else sident
        punches.append((dt, ident_afd))

    if ignorados:
        log(f"   ⚠️ {len(ignorados)} registro(s) sem id/hora válidos (fora do AFD):")
        for idd, nome_u, hora, motivo in ignorados:
            log(f"      - id={idd} nome='{nome_u}' hora={hora}  → {motivo}")
    if not punches:
        raise RuntimeError("nenhuma batida com id/data válidos retornada pelo equipamento.")
    nome, qtd = gerar_afd_671(punches, desc)
    log(f"✅ AFD gerado: {qtd} batida(s) de {len(registros)} registro(s).")
    return nome, open(nome, encoding="latin-1").read()


def _enviar_rpc2(base, device, usuarios, mydhas, log):
    """Intelbras/Dahua (RPC2). Tenta inserir; se a pessoa já existe, ATUALIZA
    (updateMulti) — o mesmo vale para a foto. Nunca apaga ninguém."""
    cli = RPC2(base, log)
    cli.login(device.get("user", "admin"), device.get("password", ""))

    criados = atualizados = fotos = 0
    for u in usuarios:
        if not u.get("cpf"):
            continue
        uid = u["cpf"]                      # UserID = CPF (casa com o ponto)
        info = {"UserID": uid, "UserName": u["nome"], "CitizenIDNo": u["cpf"],
                "UserType": 0, "Authority": 2, "Doors": [0], "TimeSections": [255],
                "ValidFrom": "2020-01-01 00:00:00", "ValidTo": "2037-12-31 23:59:59"}
        try:
            d = cli._call("AccessUser.insertMulti", {"UserList": [info]})
            if d.get("result"):
                criados += 1; acao = "➕ cadastrado"
            else:
                d2 = cli._call("AccessUser.updateMulti", {"UserList": [info]})
                if not d2.get("result"):
                    log(f"   ❌ {u['nome'][:25]}: {d2.get('error') or d.get('error') or d2}")
                    continue
                atualizados += 1; acao = "🔄 atualizado"
        except Exception as e:
            log(f"   ❌ {u['nome'][:25]}: {str(e)[:70]}"); continue
        foto = mydhas.baixar_foto(u.get("imagePath"))
        com_foto = False
        if foto:
            foto2, _ = preparar_foto_aiface(foto)
            face = {"FaceList": [{"UserID": uid, "PhotoData": [base64.b64encode(foto2).decode("ascii")]}]}
            try:
                rf = cli._call("AccessFace.insertMulti", face)
                if not rf.get("result"):
                    rf = cli._call("AccessFace.updateMulti", face)
                if rf.get("result"):
                    fotos += 1; com_foto = True
                else:
                    log(f"   ⚠️ foto {u['nome'][:20]}: {rf.get('error') or rf}")
            except Exception as e:
                log(f"   ⚠️ foto {u['nome'][:20]}: {str(e)[:60]}")
        log(f"   {acao}: {u['nome'][:30]}{' (com foto)' if com_foto else ''}")
    log(f"   ✅ Intelbras: {criados} novo(s), {atualizados} atualizado(s), {fotos} foto(s). "
        "Ninguém foi apagado.")
    return criados + atualizados, fotos


def _primeiro(d, chaves):
    for k in chaves:
        if k in d and d[k] not in (None, ""):
            return d[k]
    return None


def _parse_dt(t):
    t = str(t).strip().replace("T", " ")
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y/%m/%d %H:%M:%S",
                "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M"):
        try:
            return datetime.strptime(t[:19], fmt)
        except ValueError:
            continue
    # epoch (segundos)
    if t.isdigit() and len(t) >= 10:
        try:
            return datetime.fromtimestamp(int(t[:10]))
        except Exception:
            return None
    return None


def _coletar_logs_aiface(cmd, pw, log):
    """Busca o histórico de batidas do AiFace. Comando confirmado: getlog (index)."""
    # 1) getlog — paginado por 'index' (histórico armazenado) — CONFIRMADO
    regs, index, vistos = [], 0, set()
    for _ in range(5000):
        d = cmd({"cmd": "getlog", "password": pw, "index": index})
        if not d.get("result"):
            break
        recs = d.get("record", []) or []
        if not recs:
            break
        regs.extend(recs)
        count, to = d.get("count"), d.get("to")
        if count is not None and to is not None and to >= count:
            break
        novo = (to if to is not None else index + len(recs))
        if novo in vistos:        # trava anti-loop
            break
        vistos.add(novo); index = novo
    if regs:
        log(f"   getlog: {len(regs)} registro(s).")
        return regs

    # 2) fallbacks (firmwares diferentes): getalllog / getnewlog por 'stn'
    for base_cmd in ("getalllog", "getnewlog"):
        regs, stn, ok = [], 1, False
        for _ in range(5000):
            d = cmd({"cmd": base_cmd, "password": pw, "stn": stn})
            if not d.get("result"):
                break
            ok = True
            recs = d.get("record", []) or []
            regs.extend(recs)
            to, count = d.get("to"), d.get("count")
            if not recs or (to and count and to >= count):
                break
            stn = (to or stn + len(recs)) + 1
        if ok and regs:
            log(f"   {base_cmd}: {len(regs)} registro(s).")
            return regs
    return []


# ====================================================================
# ====================================================================
#   JANELA  (Excel -> relogios  /  relogios -> AFD)
# ====================================================================
# ====================================================================
import sys
import queue
import threading
import unicodedata
from io import BytesIO
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from tkinter.scrolledtext import ScrolledText
import subprocess

APP_NOME = "Relógios Excel + AFD"
APP_DIR = os.path.dirname(os.path.abspath(sys.executable if getattr(sys, "frozen", False) else __file__))
CONFIG_PATH = os.path.join(APP_DIR, "config.json")
CONFIG_PADRAO = {
    "excel": "",
    "pasta_fotos": "",
    "pasta_afd": os.path.join(APP_DIR, "AFD"),
    "devices": [],
}
TIPOS = {"controlid": "Control iD", "rpc2": "Intelbras", "aiface": "EVO Facial", "auto": "Automático"}
TIPO_POR_NOME = {v: k for k, v in TIPOS.items()}
EXT_FOTO = (".jpg", ".jpeg", ".png", ".bmp", ".webp")

AZUL, AZUL_ESC, VERDE, LARANJA, CINZA = "#1F4E78", "#163A5A", "#2E7D32", "#E07B00", "#F3F6F9"


def carregar_config():
    if os.path.exists(CONFIG_PATH):
        try:
            cfg = json.load(open(CONFIG_PATH, encoding="utf-8"))
            for k, v in CONFIG_PADRAO.items():
                cfg.setdefault(k, v)
            return cfg
        except Exception:
            pass
    return json.loads(json.dumps(CONFIG_PADRAO))


def salvar_config(cfg):
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(cfg, f, indent=2, ensure_ascii=False)


def normalizar_endereco(ip):
    ip = str(ip or "").strip().rstrip("/")
    if ip and not ip.lower().startswith(("http://", "https://")):
        ip = "http://" + ip
    return ip


def abrir(caminho):
    try:
        os.startfile(caminho)
    except Exception as e:
        messagebox.showerror(APP_NOME, f"Não consegui abrir:\n{caminho}\n\n{e}")


# ---------------------------------------------------------------- fotos
def para_jpeg(dados):
    """Os relógios só aceitam JPEG: converte PNG/BMP/WEBP."""
    if not dados:
        return None
    if dados.startswith(b"\xff\xd8\xff"):
        return dados
    try:
        from PIL import Image
        im = Image.open(BytesIO(dados)).convert("RGB")
        buf = BytesIO()
        im.save(buf, "JPEG", quality=92)
        return buf.getvalue()
    except Exception:
        return None


class FotosLocais:
    """Faz o papel do MyDhasAPI para o motor: baixar_foto(chave) -> bytes JPEG."""

    def __init__(self):
        self.cache = {}

    def guardar(self, chave, dados):
        jpg = para_jpeg(dados)
        if jpg:
            self.cache[chave] = jpg
            return chave
        return None

    def baixar_foto(self, chave):
        return self.cache.get(chave) if chave else None


# ---------------------------------------------------------------- Excel
def _norm(txt):
    txt = unicodedata.normalize("NFKD", str(txt or "")).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]", "", txt.lower())


COLS = {
    "nome": ("nome", "nomecompleto", "funcionario", "colaborador", "name"),
    "cpf": ("cpf", "cpfdofuncionario", "documento"),
    "foto": ("foto", "fotos", "imagem", "arquivo", "arquivofoto", "photo", "caminhofoto"),
}


def _cpf(valor):
    if valor is None:
        return ""
    if isinstance(valor, float):
        valor = int(valor)
    d = re.sub(r"[^0-9]", "", str(valor))
    return d.zfill(11) if 0 < len(d) <= 11 else ""   # o Excel come o zero à esquerda


def cpf_valido(c):
    if len(c) != 11 or c == c[0] * 11:
        return False
    for n in (9, 10):
        s = sum(int(c[i]) * (n + 1 - i) for i in range(n))
        if (s * 10 % 11) % 10 != int(c[n]):
            return False
    return True


def cpf_fmt(c):
    return f"{c[:3]}.{c[3:6]}.{c[6:9]}-{c[9:]}" if len(c) == 11 else c


def _imagens_por_linha(ws):
    """Imagens coladas na planilha -> {linha: bytes}."""
    from openpyxl.utils.cell import coordinate_from_string
    res = {}
    for img in getattr(ws, "_images", []):
        try:
            anc = img.anchor
            if isinstance(anc, str):
                linha = coordinate_from_string(anc)[1]
            else:
                linha = anc._from.row + 1
            dados = img._data()
            if dados:
                res.setdefault(linha, dados)
        except Exception:
            continue
    return res


def _achar_foto_arquivo(valor, cpf, pasta):
    cands = []
    if valor:
        v = str(valor).strip().strip('"')
        cands.append(v if os.path.isabs(v) else os.path.join(pasta, v))
        if not os.path.splitext(v)[1]:
            cands += [os.path.join(pasta, v + e) for e in EXT_FOTO]
    if cpf:
        for nome in (cpf, cpf.lstrip("0"), cpf_fmt(cpf)):
            cands += [os.path.join(pasta, nome + e) for e in EXT_FOTO]
    for c in cands:
        if os.path.isfile(c):
            return c
    return None


def ler_excel(arq, pasta_fotos, fotos):
    """Devolve (usuarios, avisos_gerais). Cada usuário tem 'aviso' próprio."""
    import openpyxl
    if not arq or not os.path.exists(arq):
        raise FileNotFoundError("Escolha a planilha do Excel primeiro.")
    pasta_fotos = pasta_fotos or os.path.join(os.path.dirname(arq), "fotos")
    wb = openpyxl.load_workbook(arq, data_only=True)

    ws, idx, linha_cab = None, {}, None
    for aba in wb.worksheets:                      # procura em todas as abas
        for r in range(1, min(aba.max_row, 10) + 1):
            vals = [_norm(c.value) for c in aba[r]]
            achou = {}
            for campo, nomes in COLS.items():
                for i, v in enumerate(vals):
                    if v in nomes:
                        achou[campo] = i
                        break
            if "nome" in achou and "cpf" in achou:
                ws, idx, linha_cab = aba, achou, r
                break
        if ws:
            break
    if not ws:
        raise ValueError("Não achei as colunas NOME e CPF na planilha.\n"
                         "Use o botão 'Criar planilha modelo' para ver o formato.")

    imgs = _imagens_por_linha(ws)
    usuarios, por_cpf = [], {}
    for r in range(linha_cab + 1, ws.max_row + 1):
        row = ws[r]
        nome = str(row[idx["nome"]].value or "").strip()
        cpf = _cpf(row[idx["cpf"]].value)
        if not nome and not cpf:
            continue
        avisos = []
        if not nome:
            avisos.append("sem nome")
        if not cpf:
            avisos.append("sem CPF")
        elif not cpf_valido(cpf):
            avisos.append("CPF inválido")
        val_foto = row[idx["foto"]].value if "foto" in idx else None
        chave, origem = None, ""
        if r in imgs:
            chave = fotos.guardar(f"xl:{r}", imgs[r]); origem = "colada no Excel"
        if not chave:
            arqf = _achar_foto_arquivo(val_foto, cpf, pasta_fotos)
            if arqf:
                chave = fotos.guardar(arqf, open(arqf, "rb").read()); origem = os.path.basename(arqf)
            elif val_foto:
                avisos.append(f"foto '{val_foto}' não encontrada")
        if not chave and not any(a.startswith("foto") for a in avisos):
            avisos.append("sem foto")
        u = {"id": int(cpf) if cpf else 0, "nome": nome[:60], "cpf": cpf, "imagePath": chave,
             "origem": origem, "linha": r, "aviso": ", ".join(avisos),
             "enviavel": bool(nome and cpf)}
        if cpf and cpf in por_cpf:
            ant = por_cpf[cpf]
            ant["enviavel"] = False
            ant["aviso"] = (ant["aviso"] + ", " if ant["aviso"] else "") + f"CPF repetido (vale a linha {r})"
        if cpf:
            por_cpf[cpf] = u
        usuarios.append(u)
    return usuarios, ws.title, pasta_fotos


def criar_modelo(caminho):
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Funcionarios"
    ws.append(["NOME", "CPF", "FOTO"])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF", size=12)
        c.fill = PatternFill("solid", fgColor="1F4E78")
        c.alignment = Alignment(horizontal="center")
    ws.append(["MARIA DA SILVA (exemplo - apague esta linha)", "123.456.789-09", "maria.jpg"])
    ws.column_dimensions["A"].width = 45
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 30
    for r in range(2, 2000):
        ws.cell(r, 2).number_format = "@"
    ws["E1"] = "COMO PREENCHER"
    ws["E1"].font = Font(bold=True)
    dicas = ["NOME: nome completo do funcionário.",
             "CPF: com ou sem pontos.",
             "FOTO: nome do arquivo da foto, que deve ficar na pasta 'fotos' ao lado desta planilha.",
             "   - ou cole a foto direto na célula da coluna FOTO;",
             "   - ou salve a foto na pasta 'fotos' com o CPF como nome (ex.: 12345678909.jpg).",
             "Foto: de frente, rosto bem iluminado, sem óculos escuros/boné."]
    for i, t in enumerate(dicas, 2):
        ws.cell(i, 5, t)
    ws.column_dimensions["E"].width = 90
    wb.save(caminho)
    os.makedirs(os.path.join(os.path.dirname(caminho), "fotos"), exist_ok=True)


# ---------------------------------------------------------------- ícone
def desenhar_icone(tam=64):
    from PIL import Image, ImageDraw
    im = Image.new("RGBA", (tam, tam), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    m = tam // 16
    d.ellipse([m, m, tam - m, tam - m], fill=AZUL, outline="white", width=max(2, tam // 20))
    c = tam // 2
    d.line([c, c, c, tam // 4], fill="white", width=max(2, tam // 12))
    d.line([c, c, int(tam * 0.70), int(tam * 0.60)], fill="white", width=max(2, tam // 12))
    d.ellipse([c - tam // 16, c - tam // 16, c + tam // 16, c + tam // 16], fill=LARANJA)
    return im


# ---------------------------------------------------------------- diálogo relógio
class DialogoRelogio(tk.Toplevel):
    def __init__(self, pai, dev=None):
        super().__init__(pai)
        self.title("Relógio")
        self.resizable(False, False)
        self.transient(pai)
        self.configure(bg="white", padx=18, pady=14)
        self.resultado = None
        dev = dev or {"description": "", "tipo": "auto", "ip": "", "user": "admin",
                      "password": "", "ativo": True}
        self.v = {
            "description": tk.StringVar(value=dev.get("description", "")),
            "tipo": tk.StringVar(value=TIPOS.get(dev.get("tipo", "auto"), "Automático")),
            "ip": tk.StringVar(value=str(dev.get("ip", "")).replace("http://", "")),
            "user": tk.StringVar(value=dev.get("user", "admin")),
            "password": tk.StringVar(value=dev.get("password", "")),
            "ativo": tk.BooleanVar(value=dev.get("ativo", True)),
        }
        linhas = [("Nome do relógio", "description", "ex.: PORTARIA, RECEPCAO"),
                  ("Marca", "tipo", "Automático descobre sozinho"),
                  ("Endereço (IP)", "ip", "ex.: 192.168.0.150  ou  192.168.0.150:3500"),
                  ("Usuário", "user", ""),
                  ("Senha", "password", "")]
        for i, (rot, k, dica) in enumerate(linhas):
            tk.Label(self, text=rot, bg="white", font=("Segoe UI", 10, "bold")).grid(row=i * 2, column=0, sticky="w", pady=(6, 0))
            if k == "tipo":
                w = ttk.Combobox(self, textvariable=self.v[k], values=list(TIPOS.values()),
                                 state="readonly", width=34, font=("Segoe UI", 10))
            else:
                w = ttk.Entry(self, textvariable=self.v[k], width=36, font=("Segoe UI", 10),
                              show="•" if k == "password" else "")
            w.grid(row=i * 2, column=1, sticky="w", padx=(10, 0), pady=(6, 0))
            if dica:
                tk.Label(self, text=dica, bg="white", fg="#777", font=("Segoe UI", 8)).grid(
                    row=i * 2 + 1, column=1, sticky="w", padx=(10, 0))
            if i == 0:
                w.focus_set()
        ttk.Checkbutton(self, text="Usar este relógio", variable=self.v["ativo"]).grid(
            row=20, column=1, sticky="w", padx=(10, 0), pady=8)
        bt = tk.Frame(self, bg="white")
        bt.grid(row=21, column=0, columnspan=2, sticky="e", pady=(6, 0))
        ttk.Button(bt, text="Cancelar", command=self.destroy).pack(side="right", padx=4)
        ttk.Button(bt, text="💾 Salvar", style="Acento.TButton", command=self._ok).pack(side="right")
        self.bind("<Return>", lambda e: self._ok())
        self.bind("<Escape>", lambda e: self.destroy())
        self.grab_set()
        self.update_idletasks()
        x = pai.winfo_rootx() + (pai.winfo_width() - self.winfo_width()) // 2
        y = pai.winfo_rooty() + (pai.winfo_height() - self.winfo_height()) // 3
        self.geometry(f"+{max(0, x)}+{max(0, y)}")
        self.wait_window()

    def _ok(self):
        nome = re.sub(r'[\\/:*?"<>|]', "_", self.v["description"].get().strip())
        ip = self.v["ip"].get().strip()
        if not nome or not ip:
            messagebox.showwarning(APP_NOME, "Preencha o nome e o endereço do relógio.", parent=self)
            return
        self.resultado = {"description": nome,
                          "tipo": TIPO_POR_NOME.get(self.v["tipo"].get(), "auto"),
                          "ip": normalizar_endereco(ip),
                          "user": self.v["user"].get().strip() or "admin",
                          "password": self.v["password"].get(),
                          "ativo": self.v["ativo"].get()}
        self.destroy()


# ---------------------------------------------------------------- janela principal
class App:
    def __init__(self, root):
        self.root = root
        self.cfg = carregar_config()
        self.q = queue.Queue()
        self.fotos = FotosLocais()
        self.usuarios = []
        self.status_dev = {}
        self.ocupado = False
        self._thumb = None
        os.makedirs(os.path.join(APP_DIR, "logs"), exist_ok=True)
        self.log_arq = os.path.join(APP_DIR, "logs", f"historico_{datetime.now():%Y%m}.txt")

        root.title(APP_NOME)
        root.geometry("1100x700")
        root.minsize(900, 600)
        root.configure(bg=CINZA)
        try:
            from PIL import ImageTk
            self._icone = ImageTk.PhotoImage(desenhar_icone(64))
            root.iconphoto(True, self._icone)
        except Exception:
            pass
        self._estilos()
        self._montar()
        self._carregar_relogios()
        if self.cfg.get("excel") and os.path.exists(self.cfg["excel"]):
            self.root.after(300, self.carregar_excel)
        if not self.cfg.get("devices"):
            self.nb.select(1)
        root.after(100, self._poll)

    # ---------- visual
    def _estilos(self):
        s = ttk.Style()
        try:
            s.theme_use("clam")
        except Exception:
            pass
        f = ("Segoe UI", 10)
        s.configure(".", font=f, background=CINZA)
        s.configure("TFrame", background=CINZA)
        s.configure("Card.TFrame", background="white")
        s.configure("TLabel", background=CINZA)
        s.configure("Card.TLabel", background="white")
        s.configure("TNotebook", background=CINZA, borderwidth=0)
        s.configure("TNotebook.Tab", font=("Segoe UI", 11, "bold"), padding=(18, 8))
        s.map("TNotebook.Tab", background=[("selected", "white")], foreground=[("selected", AZUL)])
        s.configure("Treeview", rowheight=28, font=("Segoe UI", 10), fieldbackground="white")
        s.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"), background="#DDE6EF")
        s.configure("TButton", padding=(10, 6))
        s.configure("Acento.TButton", background=AZUL, foreground="white")
        s.map("Acento.TButton", background=[("active", AZUL_ESC), ("disabled", "#9AB")])
        for nome, cor, ativo in (("Enviar", VERDE, "#1B5E20"), ("Afd", AZUL, AZUL_ESC),
                                 ("Neutro", "#546E7A", "#37474F")):
            s.configure(f"{nome}.TButton", background=cor, foreground="white",
                        font=("Segoe UI", 12, "bold"), padding=(18, 12), borderwidth=0)
            s.map(f"{nome}.TButton", background=[("active", ativo), ("disabled", "#B0BEC5")])

    def _montar(self):
        # topo
        topo = tk.Frame(self.root, bg=AZUL, height=70)
        topo.pack(fill="x")
        tk.Label(topo, text="🕒  " + APP_NOME, bg=AZUL, fg="white",
                 font=("Segoe UI", 18, "bold")).pack(side="left", padx=20, pady=12)
        tk.Label(topo, text="Cadastre funcionários com foto nos relógios e baixe o ponto (AFD)",
                 bg=AZUL, fg="#CFE0F0", font=("Segoe UI", 10)).pack(side="left", pady=(8, 0))

        # rodapé com os botões grandes
        rod = ttk.Frame(self.root, padding=(16, 10))
        rod.pack(fill="x", side="bottom")
        self.bt_enviar = ttk.Button(rod, text="📤  Enviar funcionários para os relógios",
                                    style="Enviar.TButton", command=self.enviar)
        self.bt_enviar.pack(side="left")
        self.bt_afd = ttk.Button(rod, text="📥  Baixar AFD dos relógios",
                                 style="Afd.TButton", command=self.baixar_afd)
        self.bt_afd.pack(side="left", padx=10)
        ttk.Button(rod, text="📂  Abrir pasta do AFD", style="Neutro.TButton",
                   command=self.abrir_afd).pack(side="left")
        self.prog = ttk.Progressbar(rod, mode="indeterminate", length=160)
        self.prog.pack(side="right")
        self.lb_status = ttk.Label(rod, text="Pronto.", font=("Segoe UI", 10, "italic"))
        self.lb_status.pack(side="right", padx=10)

        self.nb = ttk.Notebook(self.root)
        self.nb.pack(fill="both", expand=True, padx=12, pady=(10, 0))
        self.nb.add(self._aba_funcionarios(), text="👥  Funcionários")
        self.nb.add(self._aba_relogios(), text="⏰  Relógios")
        self.nb.add(self._aba_historico(), text="📝  Histórico")
        self.nb.add(self._aba_auto(), text="⚙️  Automático")

    def _aba_funcionarios(self):
        f = ttk.Frame(self.nb, style="Card.TFrame", padding=12)
        # linha 1: planilha
        l1 = ttk.Frame(f, style="Card.TFrame")
        l1.pack(fill="x")
        ttk.Button(l1, text="📊  Escolher planilha", style="Acento.TButton",
                   command=self.escolher_excel).pack(side="left")
        ttk.Button(l1, text="🔄  Recarregar", command=self.carregar_excel).pack(side="left", padx=6)
        ttk.Button(l1, text="📄  Criar planilha modelo", command=self.criar_modelo).pack(side="left")
        ttk.Button(l1, text="✏️  Abrir no Excel", command=lambda: self.cfg.get("excel") and abrir(self.cfg["excel"])).pack(side="left", padx=6)
        self.lb_excel = ttk.Label(l1, text="Nenhuma planilha escolhida", style="Card.TLabel", foreground="#777")
        self.lb_excel.pack(side="left", padx=10)
        # linha 2: fotos
        l2 = ttk.Frame(f, style="Card.TFrame")
        l2.pack(fill="x", pady=(8, 0))
        ttk.Button(l2, text="🖼️  Pasta das fotos", command=self.escolher_fotos).pack(side="left")
        self.lb_fotos = ttk.Label(l2, text="", style="Card.TLabel", foreground="#777")
        self.lb_fotos.pack(side="left", padx=10)
        self._atualiza_rotulos()
        # resumo
        self.lb_resumo = tk.Label(f, text="", bg="white", font=("Segoe UI", 11, "bold"), fg=AZUL, anchor="w")
        self.lb_resumo.pack(fill="x", pady=(10, 4))

        corpo = ttk.Frame(f, style="Card.TFrame")
        corpo.pack(fill="both", expand=True)
        cols = ("nome", "cpf", "foto", "aviso")
        self.tv_func = ttk.Treeview(corpo, columns=cols, show="headings", selectmode="extended")
        for c, t, w in (("nome", "Nome", 330), ("cpf", "CPF", 130), ("foto", "Foto", 160), ("aviso", "Atenção", 260)):
            self.tv_func.heading(c, text=t)
            self.tv_func.column(c, width=w, anchor="w")
        self.tv_func.tag_configure("ok", background="white")
        self.tv_func.tag_configure("aviso", background="#FFF6D6")
        self.tv_func.tag_configure("erro", background="#FDE2E2")
        sb = ttk.Scrollbar(corpo, orient="vertical", command=self.tv_func.yview)
        self.tv_func.configure(yscrollcommand=sb.set)
        self.tv_func.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")
        self.tv_func.bind("<<TreeviewSelect>>", self._mostrar_foto)

        lado = tk.Frame(corpo, bg="white", width=220)
        lado.pack(side="left", fill="y", padx=(12, 0))
        lado.pack_propagate(False)
        self.lb_foto = tk.Label(lado, text="Clique em um\nfuncionário para\nver a foto", bg="#EEF2F6",
                                fg="#889", width=200, height=200, font=("Segoe UI", 10))
        self.lb_foto.pack(pady=(0, 8))
        self.lb_foto_nome = tk.Label(lado, text="", bg="white", font=("Segoe UI", 10, "bold"),
                                     wraplength=200, justify="center")
        self.lb_foto_nome.pack()
        tk.Label(lado, text="💡 Selecione alguns nomes\npara enviar só eles.\nSem seleção, envia todos.",
                 bg="white", fg="#666", font=("Segoe UI", 9), justify="center").pack(side="bottom", pady=6)
        return f

    def _aba_relogios(self):
        f = ttk.Frame(self.nb, style="Card.TFrame", padding=12)
        l1 = ttk.Frame(f, style="Card.TFrame")
        l1.pack(fill="x")
        ttk.Button(l1, text="➕  Adicionar relógio", style="Acento.TButton", command=self.dev_add).pack(side="left")
        ttk.Button(l1, text="✏️  Editar", command=self.dev_edit).pack(side="left", padx=6)
        ttk.Button(l1, text="🗑️  Remover", command=self.dev_del).pack(side="left")
        self.bt_testar = ttk.Button(l1, text="🔌  Testar conexão", command=self.testar)
        self.bt_testar.pack(side="left", padx=6)

        cols = ("nome", "tipo", "ip", "ativo", "status")
        self.tv_dev = ttk.Treeview(f, columns=cols, show="headings", selectmode="browse", height=8)
        for c, t, w in (("nome", "Nome", 160), ("tipo", "Marca", 120), ("ip", "Endereço", 230),
                        ("ativo", "Em uso", 80), ("status", "Situação", 360)):
            self.tv_dev.heading(c, text=t)
            self.tv_dev.column(c, width=w, anchor="w")
        self.tv_dev.tag_configure("off", foreground="#999")
        self.tv_dev.tag_configure("verde", foreground="#2E7D32")
        self.tv_dev.tag_configure("vermelho", foreground="#C62828")
        self.tv_dev.pack(fill="both", expand=True, pady=10)
        self.tv_dev.bind("<Double-1>", lambda e: self.dev_edit())

        l2 = ttk.Frame(f, style="Card.TFrame")
        l2.pack(fill="x")
        ttk.Label(l2, text="📁 O AFD é salvo em:", style="Card.TLabel", font=("Segoe UI", 10, "bold")).pack(side="left")
        self.lb_afd = ttk.Label(l2, text="", style="Card.TLabel")
        self.lb_afd.pack(side="left", padx=8)
        ttk.Button(l2, text="Alterar pasta", command=self.escolher_afd).pack(side="left")
        self._atualiza_rotulos()
        tk.Label(f, text="💡 Dê dois cliques num relógio para editar.  "
                         "Marcas: Control iD, Intelbras, EVO Facial ou Automático (descobre sozinho).",
                 bg="white", fg="#666", font=("Segoe UI", 9), anchor="w").pack(fill="x", pady=(8, 0))
        return f

    def _aba_historico(self):
        f = ttk.Frame(self.nb, style="Card.TFrame", padding=12)
        self.txt = ScrolledText(f, font=("Consolas", 10), bg="#1E1E1E", fg="#E0E0E0",
                                insertbackground="white", state="disabled", wrap="word")
        self.txt.pack(fill="both", expand=True)
        self.txt.tag_configure("ok", foreground="#7CFC9A")
        self.txt.tag_configure("erro", foreground="#FF7B7B")
        self.txt.tag_configure("titulo", foreground="#6CB6FF", font=("Consolas", 10, "bold"))
        l = ttk.Frame(f, style="Card.TFrame")
        l.pack(fill="x", pady=(8, 0))
        ttk.Button(l, text="🧹  Limpar tela", command=self._limpar_log).pack(side="left")
        ttk.Button(l, text="📂  Abrir arquivo do histórico", command=lambda: abrir(self.log_arq)
                   if os.path.exists(self.log_arq) else None).pack(side="left", padx=6)
        return f

    # ---------- log / fila (thread-safe)
    def log(self, msg, tag=""):
        self.q.put(("log", str(msg), tag))

    def _escreve_log(self, msg, tag):
        linha = f"[{datetime.now():%d/%m %H:%M:%S}] {msg}"
        if not tag:
            if any(x in msg for x in ("❌", "✖", "ERRO", "Falha", "FALHA", "Sem resposta")):
                tag = "erro"
            elif any(x in msg for x in ("✅", "✔", "salvo", "OK")):
                tag = "ok"
            elif msg.startswith(("━", "=")):
                tag = "titulo"
        self.txt.configure(state="normal")
        self.txt.insert("end", linha + "\n", tag)
        self.txt.see("end")
        self.txt.configure(state="disabled")
        try:
            with open(self.log_arq, "a", encoding="utf-8") as fh:
                fh.write(linha + "\n")
        except Exception:
            pass

    def _poll(self):
        try:
            while True:
                item = self.q.get_nowait()
                tipo = item[0]
                if tipo == "log":
                    self._escreve_log(item[1], item[2])
                elif tipo == "status":
                    self.lb_status.configure(text=item[1])
                elif tipo == "dev":
                    self.status_dev[item[1]] = item[2]
                    self._carregar_relogios()
                elif tipo == "call":
                    item[1]()
        except queue.Empty:
            pass
        self.root.after(100, self._poll)

    def _limpar_log(self):
        self.txt.configure(state="normal")
        self.txt.delete("1.0", "end")
        self.txt.configure(state="disabled")

    def _rodar(self, titulo, func, ao_fim=None):
        if self.ocupado:
            messagebox.showinfo(APP_NOME, "Aguarde terminar a tarefa em andamento.")
            return
        self.ocupado = True
        for b in (self.bt_enviar, self.bt_afd, self.bt_testar):
            b.state(["disabled"])
        self.prog.start(12)
        self.lb_status.configure(text=titulo + "...")

        def trabalho():
            res, erro = None, None
            try:
                res = func()
            except Exception as e:
                erro = e
                self.log(f"❌ ERRO: {e}")

            def fim():
                self.ocupado = False
                for b in (self.bt_enviar, self.bt_afd, self.bt_testar):
                    b.state(["!disabled"])
                self.prog.stop()
                self.lb_status.configure(text="Pronto." if not erro else "Terminou com erro.")
                if ao_fim:
                    ao_fim(res, erro)
            self.q.put(("call", fim))
        threading.Thread(target=trabalho, daemon=True).start()

    # ---------- caminhos
    def _atualiza_rotulos(self):
        if hasattr(self, "lb_excel"):
            ex = self.cfg.get("excel")
            self.lb_excel.configure(text=ex if ex else "Nenhuma planilha escolhida",
                                    foreground="black" if ex else "#777")
        if hasattr(self, "lb_fotos"):
            pf = self.cfg.get("pasta_fotos")
            if not pf and self.cfg.get("excel"):
                pf_txt = os.path.join(os.path.dirname(self.cfg["excel"]), "fotos") + "   (padrão: ao lado da planilha)"
            else:
                pf_txt = pf or "padrão: pasta 'fotos' ao lado da planilha"
            self.lb_fotos.configure(text=pf_txt)
        if hasattr(self, "lb_afd"):
            self.lb_afd.configure(text=self.pasta_afd())

    def pasta_afd(self):
        return self.cfg.get("pasta_afd") or os.path.join(APP_DIR, "AFD")

    def escolher_excel(self):
        arq = filedialog.askopenfilename(title="Escolha a planilha dos funcionários",
                                         filetypes=[("Excel", "*.xlsx *.xlsm"), ("Todos", "*.*")])
        if arq:
            self.cfg["excel"] = os.path.normpath(arq)
            salvar_config(self.cfg)
            self._atualiza_rotulos()
            self.carregar_excel()

    def escolher_fotos(self):
        p = filedialog.askdirectory(title="Pasta onde estão as fotos")
        if p:
            self.cfg["pasta_fotos"] = os.path.normpath(p)
            salvar_config(self.cfg)
            self._atualiza_rotulos()
            self.carregar_excel()

    def escolher_afd(self):
        p = filedialog.askdirectory(title="Pasta onde salvar os AFDs")
        if p:
            self.cfg["pasta_afd"] = os.path.normpath(p)
            salvar_config(self.cfg)
            self._atualiza_rotulos()

    def abrir_afd(self):
        p = self.pasta_afd()
        os.makedirs(p, exist_ok=True)
        abrir(p)

    def criar_modelo(self):
        arq = filedialog.asksaveasfilename(title="Salvar planilha modelo", defaultextension=".xlsx",
                                           initialfile="funcionarios.xlsx", filetypes=[("Excel", "*.xlsx")])
        if not arq:
            return
        try:
            criar_modelo(arq)
        except Exception as e:
            messagebox.showerror(APP_NOME, f"Não consegui criar a planilha:\n{e}")
            return
        self.cfg["excel"] = os.path.normpath(arq)
        salvar_config(self.cfg)
        self._atualiza_rotulos()
        if messagebox.askyesno(APP_NOME, "Planilha criada! Junto dela foi criada a pasta 'fotos'.\n\n"
                                         "Quer abrir a planilha agora para preencher?"):
            abrir(arq)

    # ---------- funcionários
    def carregar_excel(self):
        if not self.cfg.get("excel"):
            messagebox.showinfo(APP_NOME, "Escolha a planilha primeiro (botão 📊 Escolher planilha).")
            return
        self.fotos = FotosLocais()
        fotos = self.fotos

        def tarefa():
            self.log("━━━ Lendo planilha ━━━")
            return ler_excel(self.cfg["excel"], self.cfg.get("pasta_fotos"), fotos)

        def fim(res, erro):
            if erro:
                messagebox.showerror(APP_NOME, str(erro))
                return
            usuarios, aba, _ = res
            self.usuarios = usuarios
            self.tv_func.delete(*self.tv_func.get_children())
            for i, u in enumerate(usuarios):
                foto = f"✅ {u['origem']}" if u["imagePath"] else "❌ sem foto"
                tag = "erro" if not u["enviavel"] else ("aviso" if u["aviso"] else "ok")
                self.tv_func.insert("", "end", iid=str(i), tags=(tag,),
                                    values=(u["nome"], cpf_fmt(u["cpf"]), foto, u["aviso"]))
            tot = len(usuarios)
            cf = sum(1 for u in usuarios if u["imagePath"])
            av = sum(1 for u in usuarios if u["aviso"])
            self.lb_resumo.configure(
                text=f"👥 {tot} funcionário(s)     📸 {cf} com foto     ⚠️ {av} com atenção")
            self.log(f"✅ {tot} funcionário(s) lidos da aba '{aba}', {cf} com foto, {av} com atenção.")
            self.lb_foto.configure(image="", text="Clique em um\nfuncionário para\nver a foto")
            self.lb_foto_nome.configure(text="")
        self._rodar("Lendo planilha", tarefa, fim)

    def _mostrar_foto(self, _e=None):
        sel = self.tv_func.selection()
        if not sel:
            return
        u = self.usuarios[int(sel[0])]
        self.lb_foto_nome.configure(text=f"{u['nome']}\n{cpf_fmt(u['cpf'])}")
        dados = self.fotos.baixar_foto(u["imagePath"])
        if not dados:
            self._thumb = None
            self.lb_foto.configure(image="", text="sem foto")
            return
        try:
            from PIL import Image, ImageTk
            im = Image.open(BytesIO(dados))
            im.thumbnail((200, 200))
            self._thumb = ImageTk.PhotoImage(im)
            self.lb_foto.configure(image=self._thumb, text="")
        except Exception:
            self.lb_foto.configure(image="", text="foto inválida")

    # ---------- relógios
    def _carregar_relogios(self):
        sel = self.tv_dev.selection()
        self.tv_dev.delete(*self.tv_dev.get_children())
        for i, d in enumerate(self.cfg.get("devices", [])):
            ativo = d.get("ativo", True)
            st = self.status_dev.get(d.get("description"), "")
            tag = "off" if not ativo else ("verde" if st.startswith("✔") else ("vermelho" if st.startswith("✖") else ""))
            self.tv_dev.insert("", "end", iid=str(i), tags=((tag,) if tag else ()),
                               values=(d.get("description", ""), TIPOS.get(d.get("tipo"), d.get("tipo")),
                                       str(d.get("ip", "")).replace("http://", ""),
                                       "✅ Sim" if ativo else "⏸️ Não",
                                       self.status_dev.get(d.get("description"), "○ não testado")))
        if sel and self.tv_dev.exists(sel[0]):
            self.tv_dev.selection_set(sel[0])

    def _dev_sel(self):
        sel = self.tv_dev.selection()
        if not sel:
            messagebox.showinfo(APP_NOME, "Clique em um relógio da lista primeiro.")
            return None
        return int(sel[0])

    def dev_add(self):
        d = DialogoRelogio(self.root).resultado
        if d:
            self.cfg.setdefault("devices", []).append(d)
            salvar_config(self.cfg)
            self._carregar_relogios()

    def dev_edit(self):
        i = self._dev_sel()
        if i is None:
            return
        d = DialogoRelogio(self.root, self.cfg["devices"][i]).resultado
        if d:
            self.cfg["devices"][i] = d
            salvar_config(self.cfg)
            self._carregar_relogios()

    def dev_del(self):
        i = self._dev_sel()
        if i is None:
            return
        nome = self.cfg["devices"][i].get("description")
        if messagebox.askyesno(APP_NOME, f"Remover o relógio '{nome}' da lista?\n"
                                         "(Nada é apagado no relógio.)"):
            del self.cfg["devices"][i]
            salvar_config(self.cfg)
            self._carregar_relogios()

    def _ativos(self):
        ativos = [d for d in self.cfg.get("devices", []) if d.get("ativo", True)]
        if not ativos:
            messagebox.showinfo(APP_NOME, "Nenhum relógio cadastrado/em uso.\n"
                                          "Vá na aba ⏰ Relógios e clique em ➕ Adicionar relógio.")
            self.nb.select(1)
        return ativos

    def _dev_status(self, d, txt):
        self.q.put(("dev", d.get("description"), txt))

    def testar(self):
        ativos = self._ativos()
        if not ativos:
            return
        self.nb.select(1)

        def tarefa():
            self.log("━━━ Testando conexão ━━━")
            for d in ativos:
                self._dev_status(d, "⏳ testando...")
                try:
                    ok, tipo = testar_relogio(d, self.log)
                    txt = f"✔ Online ({TIPOS.get(tipo, tipo)})" if ok else "✖ Recusou usuário/senha"
                except Exception as e:
                    txt = "✖ Sem resposta — " + _erro_amigavel(e)
                self._dev_status(d, txt)
                self.log(f"{d.get('description')}: {txt}")
        self._rodar("Testando relógios", tarefa)

    # ---------- ações principais
    def enviar(self):
        if not self.usuarios:
            if self.cfg.get("excel"):
                messagebox.showinfo(APP_NOME, "Carregue a planilha primeiro (botão 🔄 Recarregar).")
            else:
                messagebox.showinfo(APP_NOME, "Escolha a planilha primeiro (botão 📊 Escolher planilha).")
            self.nb.select(0)
            return
        ativos = self._ativos()
        if not ativos:
            return
        sel = self.tv_func.selection()
        base = [self.usuarios[int(i)] for i in sel] if sel else self.usuarios
        lista = [u for u in base if u["enviavel"]]
        fora = len(base) - len(lista)
        if not lista:
            messagebox.showwarning(APP_NOME, "Nenhum funcionário válido para enviar (veja a coluna Atenção).")
            return
        cf = sum(1 for u in lista if u["imagePath"])
        msg = (f"Enviar {len(lista)} funcionário(s) ({cf} com foto)"
               f"{' — só os selecionados' if sel else ''}\n\npara: "
               + ", ".join(d["description"] for d in ativos) + " ?")
        if fora:
            msg += f"\n\n⚠️ {fora} linha(s) com problema ficam de fora."
        msg += "\n\nℹ️ Quem já está no relógio é atualizado; ninguém é apagado."
        if not messagebox.askyesno(APP_NOME, msg):
            return
        self.nb.select(2)
        fotos = self.fotos

        def tarefa():
            return enviar_para(ativos, lista, fotos, self.log,
                               lambda d, t: self._dev_status(d, t), so_novos=False)

        def fim(res, erro):
            if res:
                messagebox.showinfo(APP_NOME, "Envio terminado:\n\n" +
                                    "\n".join(f"{k}: {v}" for k, v in res.items()))
        self._rodar("Enviando para os relógios", tarefa, fim)

    def baixar_afd(self):
        ativos = self._ativos()
        if not ativos:
            return
        self.nb.select(2)
        base_afd = self.pasta_afd()

        def tarefa():
            return baixar_afds(ativos, base_afd, self.log, lambda d, t: self._dev_status(d, t))

        def fim(res, erro):
            if not res:
                return
            ok = sum(1 for _, a in res.values() if a)
            txt = "\n".join(f"{k}: {v[0]}" for k, v in res.items())
            if ok and messagebox.askyesno(APP_NOME, f"{ok} AFD(s) salvo(s):\n\n{txt}\n\nAbrir a pasta?"):
                abrir(base_afd)
            elif not ok:
                messagebox.showwarning(APP_NOME, f"Nenhum AFD baixado:\n\n{txt}")
        self._rodar("Baixando AFD", tarefa, fim)

    # ---------- aba Automático (serviço)
    def _aba_auto(self):
        f = ttk.Frame(self.nb, style="Card.TFrame", padding=18)
        a = self.cfg.setdefault("auto", dict(AUTO_PADRAO))
        for k, v in AUTO_PADRAO.items():
            a.setdefault(k, v)
        self.va_afd = tk.BooleanVar(value=a["afd"])
        self.va_env = tk.BooleanVar(value=a["enviar"])
        self.va_modo = tk.StringVar(value=a["modo"])
        self.va_min = tk.StringVar(value=str(a["minutos"]))
        self.va_hor = tk.StringVar(value=a["horarios"])

        def titulo(txt):
            tk.Label(f, text=txt, bg="white", fg=AZUL, font=("Segoe UI", 12, "bold"),
                     anchor="w").pack(fill="x", pady=(10, 4))

        def check(txt, var):
            tk.Checkbutton(f, text=txt, variable=var, bg="white", activebackground="white",
                           font=("Segoe UI", 11), anchor="w").pack(fill="x", padx=14)

        titulo("1.  O que o serviço faz sozinho")
        check("📥  Baixar o AFD de todos os relógios (salva na pasta do AFD)", self.va_afd)
        check("📤  Enviar para os relógios os funcionários NOVOS ou ALTERADOS da planilha", self.va_env)
        tk.Label(f, text="      (compara nome, CPF e foto com o último envio — quem não mudou não é reenviado)",
                 bg="white", fg="#777", font=("Segoe UI", 9), anchor="w").pack(fill="x", padx=14)

        titulo("2.  Quando")
        l1 = tk.Frame(f, bg="white"); l1.pack(fill="x", padx=14, pady=2)
        tk.Radiobutton(l1, text="A cada", variable=self.va_modo, value="intervalo", bg="white",
                       activebackground="white", font=("Segoe UI", 11)).pack(side="left")
        ttk.Combobox(l1, textvariable=self.va_min, width=6, font=("Segoe UI", 11),
                     values=["15", "30", "60", "120", "180", "240", "360", "480", "720"]).pack(side="left", padx=6)
        tk.Label(l1, text="minutos   (pode digitar outro valor, de 5 a 1439)", bg="white",
                 font=("Segoe UI", 11)).pack(side="left")
        l2 = tk.Frame(f, bg="white"); l2.pack(fill="x", padx=14, pady=2)
        tk.Radiobutton(l2, text="Todo dia nos horários", variable=self.va_modo, value="horario", bg="white",
                       activebackground="white", font=("Segoe UI", 11)).pack(side="left")
        ttk.Entry(l2, textvariable=self.va_hor, width=28, font=("Segoe UI", 11)).pack(side="left", padx=6)
        tk.Label(l2, text="ex.: 07:00, 12:00, 18:00", bg="white", fg="#777",
                 font=("Segoe UI", 9)).pack(side="left")

        titulo("3.  Serviço")
        self.lb_serv = tk.Label(f, text="", bg="white", font=("Segoe UI", 12, "bold"), anchor="w")
        self.lb_serv.pack(fill="x", padx=14)
        self.lb_ult = tk.Label(f, text="", bg="white", fg="#555", font=("Segoe UI", 10), anchor="w")
        self.lb_ult.pack(fill="x", padx=14)
        bt = tk.Frame(f, bg="white"); bt.pack(fill="x", padx=14, pady=10)
        ttk.Button(bt, text="✅  Instalar / atualizar serviço", style="Enviar.TButton",
                   command=self.instalar_servico).pack(side="left")
        ttk.Button(bt, text="🗑️  Remover serviço", command=self.remover_servico).pack(side="left", padx=10)
        ttk.Button(bt, text="▶️  Rodar agora (teste)", command=self.rodar_agora).pack(side="left")
        tk.Label(f, text="ℹ️  O serviço roda escondido, sem abrir janela, pelo Agendador de Tarefas do Windows.\n"
                         "      O computador precisa estar ligado e com este usuário conectado.\n"
                         "      O que ele faz fica no histórico (aba 📝 Histórico → Abrir arquivo do histórico).",
                 bg="white", fg="#555", font=("Segoe UI", 9), justify="left", anchor="w").pack(fill="x", padx=14, pady=(6, 0))
        self.root.after(500, self._atualiza_servico)
        return f

    def _auto_da_tela(self):
        a = {"afd": self.va_afd.get(), "enviar": self.va_env.get(), "modo": self.va_modo.get(),
             "minutos": self.va_min.get().strip(), "horarios": self.va_hor.get().strip()}
        if not (a["afd"] or a["enviar"]):
            raise ValueError("Marque pelo menos uma tarefa (baixar AFD e/ou enviar funcionários).")
        if a["modo"] == "intervalo":
            if not a["minutos"].isdigit() or not 5 <= int(a["minutos"]) <= 1439:
                raise ValueError("Intervalo inválido: use de 5 a 1439 minutos.")
            a["minutos"] = int(a["minutos"])
        else:
            hs = horarios_validos(a["horarios"])
            if not hs:
                raise ValueError("Horários inválidos. Exemplo: 07:00, 12:00, 18:00")
            a["horarios"] = ", ".join(hs)
        if a["enviar"] and not self.cfg.get("excel"):
            raise ValueError("Para enviar funcionários sozinho, escolha a planilha na aba 👥 Funcionários.")
        return a

    def _atualiza_servico(self):
        tarefas = listar_tarefas()
        if tarefas:
            a = self.cfg.get("auto", {})
            quando = (f"a cada {a.get('minutos')} min" if a.get("modo") == "intervalo"
                      else f"todo dia às {a.get('horarios')}")
            faz = " + ".join(x for x, k in (("baixa AFD", "afd"), ("envia funcionários", "enviar")) if a.get(k))
            self.lb_serv.configure(text=f"✔  Serviço INSTALADO — {quando} ({faz})", fg=VERDE)
        else:
            self.lb_serv.configure(text="✖  Serviço não instalado", fg="#C62828")
        self.lb_ult.configure(text="Última execução automática: " + ultima_execucao())

    def instalar_servico(self):
        try:
            a = self._auto_da_tela()
        except ValueError as e:
            messagebox.showwarning(APP_NOME, str(e)); return
        if not [d for d in self.cfg.get("devices", []) if d.get("ativo", True)]:
            messagebox.showwarning(APP_NOME, "Cadastre pelo menos um relógio na aba ⏰ Relógios."); return
        self.cfg["auto"] = a
        salvar_config(self.cfg)
        ok, erro = instalar_tarefas(a)
        self._atualiza_servico()
        if ok:
            self.log("✅ Serviço automático instalado/atualizado.")
            messagebox.showinfo(APP_NOME, "Pronto! O serviço foi instalado e vai rodar sozinho.\n\n"
                                          "Pode fechar este programa — o serviço continua funcionando.")
        else:
            messagebox.showerror(APP_NOME, "Não consegui instalar o serviço.\n"
                                           "Tente abrir o programa como Administrador.\n\n" + erro)

    def remover_servico(self):
        if not listar_tarefas():
            messagebox.showinfo(APP_NOME, "O serviço não está instalado."); return
        if messagebox.askyesno(APP_NOME, "Remover o serviço automático?"):
            remover_tarefas()
            self._atualiza_servico()
            self.log("🗑️ Serviço automático removido.")

    def rodar_agora(self):
        try:
            a = self._auto_da_tela()
        except ValueError as e:
            messagebox.showwarning(APP_NOME, str(e)); return
        self.cfg["auto"] = a
        salvar_config(self.cfg)
        self.nb.select(2)

        def tarefa():
            ciclo_auto(self.log, lambda d, t: self._dev_status(d, t))
        self._rodar("Rodando o automático", tarefa, lambda r, e: self._atualiza_servico())


# ====================================================================
# TAREFAS COMPARTILHADAS (janela e serviço automático)
# ====================================================================
TAREFA = "RelogiosExcelAFD"
AUTO_PADRAO = {"afd": True, "enviar": False, "modo": "intervalo", "minutos": 60,
               "horarios": "07:00, 12:00, 18:00"}
SEM_JANELA = 0x08000000   # CREATE_NO_WINDOW


def _pasta_dados():
    p = os.path.join(APP_DIR, "logs")
    os.makedirs(p, exist_ok=True)
    return p


def log_arquivo(msg, tag=""):
    """Log do serviço (sem janela): vai direto para o arquivo do histórico."""
    try:
        with open(os.path.join(_pasta_dados(), f"historico_{datetime.now():%Y%m}.txt"),
                  "a", encoding="utf-8") as fh:
            fh.write(f"[{datetime.now():%d/%m %H:%M:%S}] [AUTO] {msg}\n")
    except Exception:
        pass


def _assinatura(u, fotos):
    foto = fotos.baixar_foto(u.get("imagePath")) or b""
    return hashlib.sha1(f"{u['nome']}|{u['cpf']}|".encode("utf-8")
                        + hashlib.sha1(foto).digest()).hexdigest()


def _arq_enviados():
    return os.path.join(_pasta_dados(), "enviados.json")


def _carregar_enviados():
    try:
        with open(_arq_enviados(), encoding="utf-8") as fh:
            return json.load(fh)
    except Exception:
        return {}


def _registrar_enviados(desc, lista, fotos):
    env = _carregar_enviados()
    reg = env.setdefault(desc, {})
    for u in lista:
        reg[u["cpf"]] = _assinatura(u, fotos)
    with open(_arq_enviados(), "w", encoding="utf-8") as fh:
        json.dump(env, fh)


def enviar_para(devices, lista, fotos, log, status=None, so_novos=False):
    """Envia a lista para cada relógio. Retorna {relógio: texto do resultado}."""
    status = status or (lambda d, t: None)
    env = _carregar_enviados() if so_novos else {}
    tot = {}
    for d in devices:
        desc = d["description"]
        alvo = lista
        if so_novos:
            ja = env.get(desc, {})
            alvo = [u for u in lista if ja.get(u["cpf"]) != _assinatura(u, fotos)]
            if not alvo:
                log(f"{desc}: nenhum funcionário novo ou alterado.")
                tot[desc] = "✔ nada novo para enviar"
                status(d, tot[desc])
                continue
        log(f"━━━ Enviando {len(alvo)} funcionário(s) para {desc} ({d['ip']}) ━━━")
        status(d, "⏳ enviando...")
        try:
            ok, ft = enviar_cadastros(dict(d), alvo, fotos, log)
            txt = f"✔ {ok} cadastrado(s), {ft} foto(s)"
            if ok:
                _registrar_enviados(desc, alvo, fotos)
        except Exception as e:
            txt = "✖ Falhou — " + _erro_amigavel(e)
            log(f"❌ {desc}: {e}")
        status(d, txt)
        tot[desc] = txt
    return tot


def baixar_afds(devices, base_afd, log, status=None):
    """Baixa o AFD de cada relógio para base_afd/<relógio>. Retorna {relógio: (texto, arquivo)}."""
    global SAIDA
    status = status or (lambda d, t: None)
    res = {}
    for d in devices:
        nome = re.sub(r'[\\/:*?"<>|]', "_", d.get("description", "relogio"))
        SAIDA = os.path.join(base_afd, nome)
        os.makedirs(SAIDA, exist_ok=True)
        log(f"━━━ Baixando AFD de {nome} ({d['ip']}) ━━━")
        status(d, "⏳ baixando AFD...")
        try:
            arq, texto = extrair_ponto(dict(d), log)
            n = len(ids_do_afd(texto))
            ini, fim = datas_do_afd(texto)
            periodo = ""
            if ini:
                periodo = (f" de {datetime.strptime(ini[:10], '%Y-%m-%d'):%d/%m/%Y}"
                           f" a {datetime.strptime(fim[:10], '%Y-%m-%d'):%d/%m/%Y}")
            txt = f"✔ AFD baixado: {n} funcionário(s){periodo}"
            log(f"✅ salvo em {arq}")
            res[nome] = (txt, arq)
        except Exception as e:
            txt = "✖ Falhou — " + _erro_amigavel(e)
            log(f"❌ {nome}: {e}")
            res[nome] = (txt, None)
        status(d, txt)
    return res


def ultima_execucao():
    try:
        with open(os.path.join(_pasta_dados(), "ultima_execucao.txt"), encoding="utf-8") as fh:
            return fh.read().strip()
    except Exception:
        return "nunca"


def ciclo_auto(log=log_arquivo, status=None):
    """Uma rodada do serviço: envia novos/alterados (se marcado) e baixa os AFDs (se marcado)."""
    trava = os.path.join(_pasta_dados(), "auto.lock")
    if os.path.exists(trava) and (datetime.now().timestamp() - os.path.getmtime(trava)) < 3 * 3600:
        log("⏭️ Outra execução ainda está rodando; pulando esta.")
        return
    open(trava, "w").close()
    resumo = []
    try:
        cfg = carregar_config()
        a = {**AUTO_PADRAO, **cfg.get("auto", {})}
        ativos = [d for d in cfg.get("devices", []) if d.get("ativo", True)]
        log("━━━ Execução automática ━━━")
        if not ativos:
            log("❌ Nenhum relógio em uso no config.")
            resumo.append("nenhum relógio em uso")
            return
        if a.get("enviar"):
            try:
                fotos = FotosLocais()
                usuarios, _, _ = ler_excel(cfg.get("excel"), cfg.get("pasta_fotos"), fotos)
                lista = [u for u in usuarios if u["enviavel"]]
                r = enviar_para(ativos, lista, fotos, log, status, so_novos=True)
                resumo += [f"{k}: {v}" for k, v in r.items()]
            except Exception as e:
                log(f"❌ Envio automático: {e}")
                resumo.append(f"envio falhou: {e}")
        if a.get("afd"):
            base = cfg.get("pasta_afd") or os.path.join(APP_DIR, "AFD")
            r = baixar_afds(ativos, base, log, status)
            ok = sum(1 for _, arq in r.values() if arq)
            resumo.append(f"{ok} de {len(r)} AFD(s) baixado(s)")
    finally:
        try:
            os.remove(trava)
        except Exception:
            pass
        try:
            with open(os.path.join(_pasta_dados(), "ultima_execucao.txt"), "w", encoding="utf-8") as fh:
                fh.write(f"{datetime.now():%d/%m/%Y %H:%M} — " + ("; ".join(resumo) or "sem resultado"))
        except Exception:
            pass


# ---------- Agendador de Tarefas do Windows
def horarios_validos(txt):
    hs = []
    for h in re.split(r"[,;\s]+", str(txt or "")):
        m = re.fullmatch(r"(\d{1,2})[:h]?(\d{2})?", h.strip())
        if m:
            hh, mm = int(m.group(1)), int(m.group(2) or 0)
            if hh < 24 and mm < 60:
                hs.append(f"{hh:02d}:{mm:02d}")
    return sorted(set(hs))


def comando_auto():
    if getattr(sys, "frozen", False):
        return f'"{sys.executable}" --auto'
    pyw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
    if not os.path.exists(pyw):
        pyw = sys.executable
    return f'"{pyw}" "{os.path.abspath(__file__)}" --auto'


def _schtasks(*args):
    return subprocess.run(["schtasks", *args], capture_output=True, text=True,
                          errors="replace", creationflags=SEM_JANELA)


def listar_tarefas():
    try:
        r = _schtasks("/Query", "/FO", "CSV", "/NH")
    except Exception:
        return []
    nomes = set()
    for linha in r.stdout.splitlines():
        n = linha.split(",")[0].strip('"').lstrip("\\")
        if n == TAREFA or n.startswith(TAREFA + "_"):
            nomes.add(n)
    return sorted(nomes)


def remover_tarefas():
    for n in listar_tarefas():
        _schtasks("/Delete", "/TN", n, "/F")


def instalar_tarefas(a):
    remover_tarefas()
    cmd = comando_auto()
    if a.get("modo") == "intervalo":
        criar = [(TAREFA, ["/SC", "MINUTE", "/MO", str(int(a["minutos"]))])]
    else:
        criar = [(f"{TAREFA}_{h.replace(':', '')}", ["/SC", "DAILY", "/ST", h])
                 for h in horarios_validos(a.get("horarios"))]
    erros = []
    for nome, sc in criar:
        r = _schtasks("/Create", "/TN", nome, "/TR", cmd, *sc, "/RL", "LIMITED", "/F")
        if r.returncode != 0:
            erros.append((r.stderr or r.stdout).strip()[:200])
    return not erros, "\n".join(erros)


def _erro_amigavel(e):
    s = str(e)
    if "timed out" in s or "ConnectTimeout" in s or "Max retries" in s or "10060" in s:
        return "relógio desligado, fora da rede ou IP errado"
    if "refused" in s.lower() or "10061" in s:
        return "endereço/porta errados"
    if "login" in s.lower() or "recusad" in s.lower():
        return "usuário ou senha errados"
    return s[:90]


def testar_relogio(d, log):
    tipo = _detectar_tipo(dict(d), log)
    base = str(d.get("ip", "")).rstrip("/")
    if tipo == "controlid":
        r = novo_http().post(f"{base}/login.fcgi", json={"login": d.get("user"),
                             "password": d.get("password")}, timeout=TIMEOUT)
        return bool((r.json() or {}).get("session")), tipo
    if tipo in ("rpc2", "intelbras", "dahua"):
        return bool(RPC2(base, log).login(d.get("user"), d.get("password"))), tipo
    r = novo_http().post(f"{base}/api", json={"cmd": "login", "username": d.get("user"),
                         "password": d.get("password"), "rememberMe": False}, timeout=TIMEOUT)
    return bool(r.json().get("result")), tipo


def main():
    if "--auto" in sys.argv:          # chamado pelo Agendador de Tarefas: sem janela
        ciclo_auto()
        return
    if "--icone" in sys.argv:         # usado pelo GERAR_EXE.bat para criar o icone do .exe
        desenhar_icone(256).save(sys.argv[sys.argv.index("--icone") + 1],
                                 sizes=[(16, 16), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)])
        return
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)   # letras nítidas no Windows
    except Exception:
        pass
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
