import os
import re
import io
import csv
import json
import ssl
import base64
import datetime
import unicodedata
import time
import hashlib
import functools
import urllib.parse
import urllib.request
from collections import defaultdict
from flask import Flask, render_template, request, jsonify
import openpyxl
from pypdf import PdfReader

app = Flask(__name__)
# SEGURANÇA: arquivo enviado de no máximo 25 MB (evita derrubar o servidor com upload gigante)
app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024


DRIVE_APPS_SCRIPT_URL = "https://script.google.com/macros/s/AKfycbxannlE00ind3R4pjqSfkAonVfo38D2jSmK_7q3RScaYGNxbgVh3vB34ikp9dbm2_hy/exec"
# SEGURANÇA: a senha do Apps Script do Drive fica na variável de ambiente DRIVE_TOKEN do Vercel
# (Settings > Environment Variables). O valor antigo só fica como reserva até você cadastrar a variável.
DRIVE_TOKEN = os.environ.get("DRIVE_TOKEN", "fiscal2026")

# Web App FISCAL: confere o token de login do site (o mesmo código de 6 dígitos)
FISCAL_WEBAPP_URL = "https://script.google.com/macros/s/AKfycbxFae1FnWxiULCK0LKvXN61W__D1ImiDGOfTHFUmO7sujfkgPkapsrcIDtcM_LrLJAYeg/exec"


def _contexto_ssl():
    """Conexão HTTPS com certificado verificado (antes estava desligado, o que permitia interceptação)."""
    try:
        import certifi
        return ssl.create_default_context(cafile=certifi.where())
    except Exception:
        return ssl.create_default_context()


_cache_sessoes = {}


def _email_da_sessao(token):
    """Devolve o e-mail dono do token de login (validado no Web App Fiscal) ou '' se não vale."""
    token = str(token or "").strip()
    if len(token) < 20 or len(token) > 200:
        return ""
    chave = hashlib.sha256(token.encode("utf-8")).hexdigest()
    agora = time.time()
    salvo = _cache_sessoes.get(chave)
    if salvo and salvo[1] > agora:
        return salvo[0]
    email = ""
    try:
        url = FISCAL_WEBAPP_URL + "?action=validar_sessao&token=" + urllib.parse.quote(token)
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=20, context=_contexto_ssl()) as resp:
            dados = json.loads(resp.read().decode("utf-8") or "{}")
            if dados.get("ok") and dados.get("email"):
                email = str(dados["email"]).strip().lower()
    except Exception:
        email = ""
    _cache_sessoes[chave] = (email, agora + (600 if email else 60))
    return email


def exige_login(func):
    """Só deixa usar a rota quem está logado no site (token no cabeçalho X-Token, no JSON ou no formulário)."""
    @functools.wraps(func)
    def envolta(*args, **kwargs):
        corpo = request.get_json(silent=True) or {}
        token = (request.headers.get("X-Token") or corpo.get("token") or request.form.get("token") or "")
        if not _email_da_sessao(token):
            return jsonify({"sucesso": False, "authError": True,
                            "erro": "Sessão expirada ou não autenticada. Entre de novo no site."}), 401
        return func(*args, **kwargs)
    return envolta


@app.after_request
def cabecalhos_seguranca(resp):
    """Cabeçalhos de segurança em todas as respostas."""
    resp.headers["Strict-Transport-Security"] = "max-age=31536000; includeSubDomains"
    resp.headers["X-Frame-Options"] = "DENY"
    resp.headers["X-Content-Type-Options"] = "nosniff"
    resp.headers["Referrer-Policy"] = "no-referrer"
    resp.headers["Permissions-Policy"] = "camera=(), microphone=(), geolocation=(), payment=(), usb=()"
    resp.headers["Cross-Origin-Opener-Policy"] = "same-origin"
    resp.headers["Content-Security-Policy"] = "frame-ancestors 'none'; object-src 'none'; base-uri 'self'"
    if request.path.startswith("/api/"):
        resp.headers["Cache-Control"] = "no-store"
    return resp


@app.errorhandler(413)
def arquivo_grande(_e):
    return jsonify({"sucesso": False, "erro": "Arquivo maior que 25 MB."}), 413


def normalizar_texto(txt):
    if txt is None:
        return ""
    s = unicodedata.normalize("NFD", str(txt))
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", s.upper()).strip()


def limpar_numero_nota(val):
    if val is None:
        return ""
    if isinstance(val, (int, float)):
        if isinstance(val, float) and val.is_integer():
            return str(int(val))
        return str(int(val))
    s = str(val).strip()
    if not s or s == "-":
        return ""
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".")[0]
    digits = re.sub(r"\D", "", s).lstrip("0")
    return digits


def limpar_cfop(val):
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        s = str(int(val))
    else:
        s = str(val).strip()
    digits = re.sub(r"\D", "", s)
    return digits[:4] if len(digits) >= 4 else digits


def parse_valor_br(val):
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        num = round(float(val), 2)
        return 0.0 if abs(num) > 100_000_000 else num
    s = str(val).strip()
    if not s or s == "-":
        return 0.0

    # Ignora chaves de acesso (ex.: 44 dígitos sem separador decimal)
    apenas_digitos = re.sub(r"\D", "", s)
    if "," not in s and "." not in s and len(apenas_digitos) >= 12:
        return 0.0

    s = re.sub(r"[^\d,.-]", "", s)
    if not s:
        return 0.0

    # Trata tanto formato BR (1.234,56) quanto US (1,234.56)
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        if re.search(r",\d{2}$", s):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "." in s:
        if not re.search(r"\.\d{2}$", s):
            s = s.replace(".", "")

    try:
        num = round(float(s), 2)
        return 0.0 if abs(num) > 100_000_000 else num
    except ValueError:
        return 0.0


def formatar_data_str(val):
    if val is None:
        return "-"
    if isinstance(val, (datetime.datetime, datetime.date)):
        return val.strftime("%d/%m/%Y")
    s = str(val).strip()
    if not s or s.lower() in ("nan", "nat", "none"):
        return "-"
    m_iso = re.match(r"^(\d{4})[-/](\d{1,2})[-/](\d{1,2})", s)
    if m_iso:
        return f"{int(m_iso.group(3)):02d}/{int(m_iso.group(2)):02d}/{m_iso.group(1)}"
    m_br = re.match(r"^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})", s)
    if m_br:
        ano = m_br.group(3)
        if len(ano) == 2:
            ano = "20" + ano
        return f"{int(m_br.group(1)):02d}/{int(m_br.group(2)):02d}/{ano}"
    return s


def extrair_cnpj_e_empresa(texto):
    if not texto:
        return "", "", ""
    m_cnpj = re.search(r"(\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2})", texto)
    cnpj_fmt = m_cnpj.group(1) if m_cnpj else ""
    cnpj_limpo = re.sub(r"\D", "", cnpj_fmt)

    empresa_det = ""
    for linha in texto.splitlines()[:30]:
        l_norm = normalizar_texto(linha)
        if any(
            k in l_norm
            for k in [
                "LTDA", "EIRELI", "S/A", "S.A", "ME", "EPP",
                "COMERCIO", "INDUSTRIA", "SERVICOS", "HOSPITALAR", "MEDICO", "MEDICOS"
            ]
        ):
            empresa_det = l_norm
            break

    return cnpj_limpo, cnpj_fmt, empresa_det


def extrair_chave_e_numero(row):
    for cell in row:
        if cell is None:
            continue
        digits = re.sub(r"\D", "", str(cell))
        if len(digits) == 44:
            num_chave = digits[25:34].lstrip("0")
            return digits, num_chave
    return "", ""


# ==============================================================================
# EXTRAÇÃO DE LIVRO FISCAL (PDF) USANDO PYPDF
# ==============================================================================
def processar_pdf_livro(file_bytes, modo_operacao="notas"):
    registros = []
    texto_cabecalho = ""
    ufs = r"(?:AC|AL|AP|AM|BA|CE|DF|ES|GO|MA|MT|MS|MG|PA|PB|PR|PE|PI|RJ|RN|RS|RO|RR|SC|SE|SP|TO)"

    reader = PdfReader(io.BytesIO(file_bytes))
    for idx, page in enumerate(reader.pages):
        txt = page.extract_text() or ""
        if idx < 2:
            texto_cabecalho += txt + "\n"

        if modo_operacao == "resumo_cfop":
            for linha in txt.splitlines():
                l_clean = linha.strip()
                m_cfop = re.match(r"^([123567][.\-]?\d{3})\b(.*)$", l_clean)
                if m_cfop:
                    cfop = limpar_cfop(m_cfop.group(1))
                    valores = re.findall(r"\d{1,3}(?:\.\d{3})*,\d{2}", m_cfop.group(2))
                    if valores:
                        val_contabil = parse_valor_br(valores[0])
                        if val_contabil > 0:
                            registros.append({
                                "data": "-",
                                "data_emissao": "-",
                                "nota": "RESUMO",
                                "cfop": cfop,
                                "valor": val_contabil
                            })
            continue

        for linha in txt.splitlines():
            l_clean = re.sub(r"\s+", " ", linha).strip()
            if not l_clean:
                continue

            l_up = normalizar_texto(l_clean)
            if l_up.startswith("OBS") or any(
                p in l_up for p in ["TOTAL", "SUBTOTAL", "TRANSPORTE", "RESUMO", "PAGINA", "FOLHA"]
            ):
                continue

            m_linha = re.match(
                rf"^(\d{{2}}/\d{{2}}/\d{{4}})\s*(Nota\s*1|NF\s*de)\s+(.*?)"
                rf"(\d{{2}}/\d{{2}}/\d{{4}})\s+({ufs})\s+([\d.]+,\d{{2}})(.*)$",
                l_clean,
                flags=re.IGNORECASE
            )

            if m_linha:
                dt_entrada, _, prefixo, dt_emissao, uf, val_cont_str, sufixo = m_linha.groups()
                val_contabil = parse_valor_br(val_cont_str)

                m_cfop = re.search(r"(?<![\d.,])([123567])[.\-](\d{3})(?![\d.,])", sufixo)
                cfop = limpar_cfop(m_cfop.group(0)) if m_cfop else ""

                m_fim = re.search(r"(\d{1,9})$", sufixo.strip())
                nota = m_fim.group(1).lstrip("0") if m_fim else ""

                if not nota:
                    nums_prefixo = re.findall(r"\d+", prefixo)
                    nota = (nums_prefixo[-1] if nums_prefixo else "").lstrip("0")

                if nota and val_contabil > 0:
                    registros.append({
                        "data": dt_entrada,
                        "data_emissao": dt_emissao,
                        "nota": nota,
                        "cfop": cfop,
                        "valor": val_contabil
                    })

    cnpj_limpo, cnpj_fmt, empresa_det = extrair_cnpj_e_empresa(texto_cabecalho)
    return {
        "sucesso": True,
        "cnpj": cnpj_limpo,
        "cnpj_formatado": cnpj_fmt,
        "empresa_detectada": empresa_det,
        "cabecalho_texto": texto_cabecalho[:2500],
        "registros": registros
    }


# ==============================================================================
# EXTRAÇÃO DE PLANILHA (.XLSX, .CSV, .ODS)
# ==============================================================================
def encontrar_cabecalho_linhas(linhas):
    palavras_chave = [
        "NOTA", "NFE", "NF-E", "NF", "NUMERO", "DOCUMENTO", "DOC",
        "CFOP", "VALOR", "VLR", "TOTAL", "CONTABIL", "DATA", "DT", "ENTRADA", "EMISSAO"
    ]
    melhor_idx = 0
    melhor_score = -1

    for idx in range(min(50, len(linhas))):
        vals = [normalizar_texto(v) for v in linhas[idx] if v is not None and str(v).strip() != ""]
        if not vals:
            continue
        score = sum(
            1 for v in vals
            if any(re.search(r"\b" + re.escape(k) + r"\b", v) or k in v for k in palavras_chave)
        )
        if score > melhor_score:
            melhor_score = score
            melhor_idx = idx

    return melhor_idx if melhor_score >= 1 else 0


def mapear_indices_colunas(headers):
    idx_nota = None
    idx_cfop = None
    idx_valor = None
    idx_data = None
    idx_emissao = None

    for i, c in enumerate(headers):
        cn = normalizar_texto(c)
        if not cn:
            continue

        if idx_nota is None and any(
            k in cn for k in ["NOTA", "NFE", "NF-E", "NUM DOC", "N DOC", "NUMERO", "DOCUMENTO", "DOC"]
        ):
            if not any(x in cn for x in ["CHAVE", "SERIE", "DATA", "DT", "VALOR", "VLR", "CFOP"]):
                idx_nota = i

        if idx_cfop is None and "CFOP" in cn:
            idx_cfop = i

        if idx_valor is None and any(
            k in cn for k in [
                "VALOR CONTABIL", "VLR CONTABIL", "VALOR TOTAL", "VLR TOTAL",
                "TOTAL NF", "VALOR NF", "VALOR DOCUMENTO", "VLR DOC", "VALOR", "VLR"
            ]
        ):
            if not any(x in cn for x in ["ICMS", "IPI", "PIS", "COFINS", "BASE", "DESCONTO", "FRETE", "UNIT"]):
                idx_valor = i

        if idx_data is None and any(
            k in cn for k in ["DATA ENTRADA", "DT ENTRADA", "DT. ENTRADA", "ENTRADA", "LANCAMENTO", "DATA", "DT"]
        ):
            if "EMISSAO" not in cn:
                idx_data = i

        if idx_emissao is None and "EMISSAO" in cn:
            idx_emissao = i

    if idx_valor is None:
        for i, c in enumerate(headers):
            cn = normalizar_texto(c)
            if "VALOR" in cn or "VLR" in cn or "TOTAL" in cn:
                idx_valor = i
                break

    if idx_data is None and idx_emissao is not None:
        idx_data = idx_emissao

    return idx_nota, idx_cfop, idx_valor, idx_data, idx_emissao


def ler_todas_abas_linhas(file_bytes, filename):
    ext = os.path.splitext(filename.lower())[1]
    abas = {}

    if ext == ".csv":
        try:
            texto = file_bytes.decode("utf-8-sig")
        except UnicodeDecodeError:
            texto = file_bytes.decode("latin-1", errors="replace")
        primeiras_linhas = "\n".join(texto.splitlines()[:10])
        sep = ";" if primeiras_linhas.count(";") >= primeiras_linhas.count(",") else ","
        reader = csv.reader(io.StringIO(texto), delimiter=sep)
        abas["CSV"] = [list(row) for row in reader]
    elif ext == ".ods":
        from odf.opendocument import load as load_ods
        from odf.table import Table, TableRow, TableCell
        from odf.text import P
        doc = load_ods(io.BytesIO(file_bytes))
        for table in doc.spreadsheet.getElementsByType(Table):
            sheet_name = table.getAttribute("name") or "ODS"
            linhas = []
            for tr in table.getElementsByType(TableRow):
                row_vals = []
                for tc in tr.getElementsByType(TableCell):
                    rep = int(tc.getAttribute("numbercolumnsrepeated") or 1)
                    val = tc.getAttribute("value")
                    if val is None:
                        ps = tc.getElementsByType(P)
                        val = " ".join(str(p) for p in ps).strip()
                    for _ in range(min(rep, 50)):
                        row_vals.append(val)
                if any(v not in (None, "") for v in row_vals):
                    linhas.append(row_vals)
            abas[sheet_name] = linhas
    else:
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=True)
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            abas[sheet_name] = [list(row) for row in ws.iter_rows(values_only=True)]
        wb.close()

    return abas


def processar_planilha_bytes(file_bytes, filename, modo_operacao="notas", aba_alvo=None):
    abas = ler_todas_abas_linhas(file_bytes, filename)
    registros = []
    texto_cab = ""
    abas_info = []

    for sheet_name, linhas in abas.items():
        if aba_alvo and sheet_name.strip().upper() != aba_alvo.strip().upper():
            continue
        if not linhas:
            continue

        idx_cab = encontrar_cabecalho_linhas(linhas)
        for r in range(idx_cab):
            linha_txt = " ".join(
                str(x) for x in linhas[r] if x is not None and str(x).strip() != ""
            ).strip()
            if linha_txt:
                texto_cab += linha_txt + "\n"

        headers = [
            str(x).strip() if x is not None else f"COL_{i}"
            for i, x in enumerate(linhas[idx_cab])
        ]
        idx_nota, idx_cfop, idx_valor, idx_data, idx_emissao = mapear_indices_colunas(headers)

        antes_qtd = len(registros)

        if idx_valor is not None and (idx_nota is not None or idx_cfop is not None):
            for row in linhas[idx_cab + 1:]:
                if not row:
                    continue

                def pegar(idx):
                    return row[idx] if (idx is not None and idx < len(row)) else None

                val_num = parse_valor_br(pegar(idx_valor))
                cfop_str = limpar_cfop(pegar(idx_cfop)) if idx_cfop is not None else ""
                nota_str = limpar_numero_nota(pegar(idx_nota)) if idx_nota is not None else "RESUMO"
                data_str = formatar_data_str(pegar(idx_data)) if idx_data is not None else "-"
                emissao_str = formatar_data_str(pegar(idx_emissao)) if idx_emissao is not None else data_str
                chave_44, num_da_chave = extrair_chave_e_numero(row)

                if not nota_str and num_da_chave:
                    nota_str = num_da_chave

                linha_concat = " ".join(normalizar_texto(v) for v in row if v is not None)
                if any(t in linha_concat for t in ["TOTAL GERAL", "SUBTOTAL", "TOTAIS"]):
                    continue

                if modo_operacao == "resumo_cfop":
                    if not cfop_str or val_num == 0:
                        continue
                    registros.append({
                        "data": data_str,
                        "data_emissao": emissao_str,
                        "nota": "RESUMO",
                        "cfop": cfop_str,
                        "valor": val_num,
                        "chave": chave_44,
                        "aba": sheet_name
                    })
                else:
                    if not nota_str:
                        continue
                    registros.append({
                        "data": data_str,
                        "data_emissao": emissao_str,
                        "nota": nota_str,
                        "cfop": cfop_str,
                        "valor": val_num,
                        "chave": chave_44,
                        "aba": sheet_name
                    })

        abas_info.append({
            "aba": sheet_name,
            "linha_cabecalho": idx_cab + 1,
            "colunas_mapeadas": {
                "nota": headers[idx_nota] if idx_nota is not None and idx_nota < len(headers) else None,
                "cfop": headers[idx_cfop] if idx_cfop is not None and idx_cfop < len(headers) else None,
                "valor": headers[idx_valor] if idx_valor is not None and idx_valor < len(headers) else None,
                "data": headers[idx_data] if idx_data is not None and idx_data < len(headers) else None,
            },
            "registros_extraidos": len(registros) - antes_qtd
        })

    cnpj_limpo, cnpj_fmt, empresa_det = extrair_cnpj_e_empresa(texto_cab)
    return {
        "sucesso": True,
        "cnpj": cnpj_limpo,
        "cnpj_formatado": cnpj_fmt,
        "empresa_detectada": empresa_det,
        "cabecalho_texto": texto_cab[:2500],
        "abas_info": abas_info,
        "registros": registros
    }


def cruzar_planilha_e_livro(regs_planilha, regs_livro):
    """Cruza por (data, valor) mantendo o controle de quantidades e exibindo diferenças."""
    mapa_plan = defaultdict(list)
    for r in regs_planilha:
        chave = (formatar_data_str(r.get("data")), round(float(r.get("valor", 0.0)), 2))
        mapa_plan[chave].append(r)

    mapa_livro = defaultdict(list)
    for r in regs_livro:
        chave = (formatar_data_str(r.get("data")), round(float(r.get("valor", 0.0)), 2))
        mapa_livro[chave].append(r)

    todas_chaves = sorted(set(mapa_plan.keys()) | set(mapa_livro.keys()))
    resultado = []

    for data_str, val in todas_chaves:
        p_itens = mapa_plan[(data_str, val)]
        l_itens = mapa_livro[(data_str, val)]

        if p_itens and l_itens:
            status = "CONCILIADO" if len(p_itens) == len(l_itens) else "QTD_DIFERENTE"
        elif p_itens:
            status = "SO_NA_PLANILHA"
        else:
            status = "SO_NO_LIVRO"

        resultado.append({
            "data": data_str,
            "valor": val,
            "qtd_planilha": len(p_itens),
            "qtd_livro": len(l_itens),
            "notas_planilha": [x.get("nota", "") for x in p_itens],
            "cfops_planilha": [x.get("cfop", "") for x in p_itens],
            "cfops_livro": [x.get("cfop", "") for x in l_itens],
            "chaves": [x.get("chave", "") for x in p_itens if x.get("chave")],
            "status": status
        })

    return resultado


# ==============================================================================
# ROTAS FLASK
# ==============================================================================
@app.route("/")
def index():
    return render_template("index.html")


@app.route("/setores")
def site_setores():
    return render_template("setores.html")


@app.route("/api/extrair", methods=["POST"])
@exige_login
def api_extrair():
    if "arquivo" not in request.files:
        return jsonify({"sucesso": False, "erro": "Nenhum arquivo enviado."}), 400

    arquivo = request.files["arquivo"]
    modo = request.form.get("modo_operacao", "notas")
    aba_alvo = request.form.get("aba") or None
    nome = arquivo.filename or ""
    ext = os.path.splitext(nome.lower())[1]

    try:
        file_bytes = arquivo.read()
        if ext == ".pdf":
            resultado = processar_pdf_livro(file_bytes, modo)
        elif ext in (".xlsx", ".xlsm", ".csv", ".ods"):
            resultado = processar_planilha_bytes(file_bytes, nome, modo, aba_alvo=aba_alvo)
        else:
            return jsonify({"sucesso": False, "erro": f"Formato não suportado: {ext}"}), 400

        return jsonify(resultado)
    except Exception as e:
        return jsonify({"sucesso": False, "erro": f"Erro ao processar {nome}: {str(e)}"}), 500


@app.route("/api/cruzar", methods=["POST"])
@exige_login
def api_cruzar():
    body = request.get_json(silent=True) or {}
    regs_planilha = body.get("registros_planilha", [])
    regs_livro = body.get("registros_livro", [])

    cruzamento = cruzar_planilha_e_livro(regs_planilha, regs_livro)
    return jsonify({
        "sucesso": True,
        "total_linhas": len(cruzamento),
        "cruzamento": cruzamento
    })


def _chamar_apps_script(payload_dict, timeout=45):
    if not DRIVE_APPS_SCRIPT_URL or "COLE_A_NOVA_URL_AQUI" in DRIVE_APPS_SCRIPT_URL:
        raise RuntimeError("Configure a URL do Google Apps Script na variável DRIVE_APPS_SCRIPT_URL do app.py.")

    ctx = _contexto_ssl()
    payload_dict["token"] = DRIVE_TOKEN.strip()
    req = urllib.request.Request(
        DRIVE_APPS_SCRIPT_URL.strip(),
        data=json.dumps(payload_dict).encode("utf-8"),
        headers={"User-Agent": "Mozilla/5.0", "Content-Type": "application/json"},
        method="POST"
    )
    with urllib.request.urlopen(req, timeout=timeout, context=ctx) as resp:
        conteudo = resp.read().decode("utf-8")
        if conteudo.strip().startswith("<"):
            raise RuntimeError('O Google retornou HTML em vez de JSON. Verifique se a implantação está como "Qualquer pessoa".')
        return json.loads(conteudo)


@app.route("/api/drive-entradas", methods=["POST"])
@exige_login
def api_drive_entradas():
    body = request.get_json(silent=True) or {}
    try:
        dados = _chamar_apps_script({
            "acao": "buscar_entradas",
            "aliases": body.get("aliases", []),
            "ano": body.get("ano", ""),
            "mes": body.get("mes", 0)
        }, timeout=45)
        return jsonify(dados)
    except Exception as e:
        return jsonify({"sucesso": False, "erro": str(e)}), 500


@app.route("/api/drive-extrair-planilha", methods=["POST"])
@exige_login
def api_drive_extrair_planilha():
    body = request.get_json(silent=True) or {}
    file_id = body.get("fileId", "")
    nome = body.get("nome", "planilha_drive.xlsx")
    mime_type = body.get("mimeType", "")
    modo = body.get("modo_operacao", "notas")
    aba_alvo = body.get("aba") or None

    if not file_id:
        return jsonify({"sucesso": False, "erro": "fileId não informado."}), 400

    try:
        dados = _chamar_apps_script({
            "acao": "baixar_planilha",
            "fileId": file_id,
            "mimeType": mime_type
        }, timeout=60)

        if not dados.get("sucesso") or not dados.get("base64"):
            msg_erro = dados.get("erro") or f"Resposta sem base64 do Apps Script: {json.dumps(dados)[:300]}"
            return jsonify({"sucesso": False, "erro": msg_erro}), 500

        raw_bytes = base64.b64decode(dados["base64"])
        ext = dados.get("ext", ".xlsx")
        nome_final = nome if nome.lower().endswith((".xlsx", ".xlsm", ".csv", ".ods")) else (nome + ext)

        resultado = processar_planilha_bytes(raw_bytes, nome_final, modo, aba_alvo=aba_alvo)
        return jsonify(resultado)
    except Exception as e:
        return jsonify({"sucesso": False, "erro": f"Erro ao processar planilha do Drive: {str(e)}"}), 500


if __name__ == "__main__":
    # debug só no seu computador; no Vercel o app roda sem modo debug
    app.run(debug=True, host="127.0.0.1", port=5000)
