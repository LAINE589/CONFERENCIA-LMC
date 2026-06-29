"""
Módulo de leitura do DAC via Claude API.
Suporta: Excel (.xlsx/.xls), PDF, imagens (JPG, PNG, etc.)
"""
import io
import base64
import json
import os
import requests

# Chave da API do Claude (configurar no Render como variável de ambiente)
ANTHROPIC_API_KEY = os.environ.get("ANTHROPIC_API_KEY", "")

PROMPT_EXTRACAO = """Você está analisando um relatório DAC (Documento de Acompanhamento de Combustíveis) de um posto de combustíveis.

Extraia os seguintes dados em formato JSON:
- Para TANQUES: número/identificação do tanque, produto, estoque inicial (abertura do mês) e estoque final (fechamento do mês), em litros
- Para BICOS: número/identificação do bico, encerrante inicial (abertura do mês) e encerrante final (fechamento do mês)

Retorne APENAS o JSON, sem texto adicional, no seguinte formato:
{
  "competencia": "Mês/Ano identificado no documento (ex: Mai/2026)",
  "tanques": [
    {"id": "1", "produto": "Gasolina Comum", "estoque_inicial": 8811.882, "estoque_final": 7574.333}
  ],
  "bicos": [
    {"id": "1", "encerrante_inicial": 497954.760, "encerrante_final": 514664.440}
  ]
}

Regras:
- Use apenas números para os IDs (sem "Tanque" ou "Bico" no id)
- Valores numéricos devem ser números, não strings
- Se um campo não existir no documento, use null
- Se não encontrar dados de tanques ou bicos, retorne lista vazia []
"""


def extrair_texto_excel(arquivo_bytes):
    """Extrai texto de arquivo Excel para enviar ao Claude."""
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(arquivo_bytes), data_only=True)
    linhas = []
    for ws in wb.worksheets:
        linhas.append(f"=== Aba: {ws.title} ===")
        for row in ws.iter_rows(values_only=True):
            vals = [str(v) if v is not None else "" for v in row]
            linha = " | ".join(vals).strip(" |")
            if linha:
                linhas.append(linha)
    return "\n".join(linhas)


def extrair_texto_xls(arquivo_bytes):
    """Extrai texto de arquivo XLS (formato antigo)."""
    try:
        import xlrd
        wb = xlrd.open_workbook(file_contents=arquivo_bytes)
        linhas = []
        for ws in wb.sheets():
            linhas.append(f"=== Aba: {ws.name} ===")
            for r in range(ws.nrows):
                vals = [str(ws.cell_value(r, c)) for c in range(ws.ncols)]
                linha = " | ".join(vals).strip(" |")
                if linha:
                    linhas.append(linha)
        return "\n".join(linhas)
    except Exception:
        # Tentar com openpyxl como fallback
        return extrair_texto_excel(arquivo_bytes)


def pdf_para_imagens(arquivo_bytes):
    """Converte PDF em lista de imagens base64."""
    try:
        import fitz  # PyMuPDF
        doc = fitz.open(stream=arquivo_bytes, filetype="pdf")
        imagens = []
        for page in doc:
            pix = page.get_pixmap(matrix=fitz.Matrix(2, 2))  # 2x zoom
            img_bytes = pix.tobytes("png")
            imagens.append(base64.b64encode(img_bytes).decode())
        return imagens
    except ImportError:
        raise ValueError("PyMuPDF não disponível para leitura de PDF")


def chamar_claude_texto(texto):
    """Envia texto ao Claude e retorna JSON extraído."""
    if not ANTHROPIC_API_KEY:
        raise ValueError("ANTHROPIC_API_KEY não configurada")

    payload = {
        "model": "claude-sonnet-4-6",
        "max_tokens": 2000,
        "messages": [{
            "role": "user",
            "content": f"{PROMPT_EXTRACAO}\n\nConteúdo do documento:\n{texto[:8000]}"
        }]
    }
    resp = requests.post(
        "https://api.anthropic.com/v1/messages",
        headers={
            "x-api-key": ANTHROPIC_API_KEY,
            "anthropic-version": "2023-06-01",
            "content-type": "application/json"
        },
        json=payload,
        timeout=60
    )
    resp.raise_for_status()
    texto_resp = resp.json()["content"][0]["text"].strip()
    # Limpar markdown se houver
    if texto_resp.startswith("```"):
        texto_resp = texto_resp.split("```")[1]
        if texto_resp.startswith("json"):
            texto_resp = texto_resp[4:]
    return json.loads(texto_resp.strip())


def chamar_claude_imagens(imagens_b64, mime="image/png"):
    """Envia imagens ao Claude e retorna JSON extraído."""
    if not ANTHROPIC_API_KEY:
        raise ValueError("ANTHROPIC_API_KEY não configurada")

    content = [{"type": "text", "text": PROMPT_EXTRACAO}]
    for img in imagens_b64[:4]:  # máx 4 páginas/imagens
        content.append({
            "type": "image",
            "source": {"type": "base64", "media_type": mime, "data": img}
        })

    payload = {
        "model": "claude-sonnet-4-6",
        "max_tokens": 2000,
        "messages": [{"role": "user", "content": content}]
    }
    resp = requests.post(
        "https://api.anthropic.com/v1/messages",
        headers={
            "x-api-key": ANTHROPIC_API_KEY,
            "anthropic-version": "2023-06-01",
            "content-type": "application/json"
        },
        json=payload,
        timeout=90
    )
    resp.raise_for_status()
    texto_resp = resp.json()["content"][0]["text"].strip()
    if texto_resp.startswith("```"):
        texto_resp = texto_resp.split("```")[1]
        if texto_resp.startswith("json"):
            texto_resp = texto_resp[4:]
    return json.loads(texto_resp.strip())


def ler_dac(arquivo_bytes, filename):
    """
    Lê o DAC em qualquer formato e retorna dict estruturado.
    Retorna: {"competencia": str, "tanques": [...], "bicos": [...]}
    """
    ext = filename.lower().rsplit(".", 1)[-1] if "." in filename else ""

    if ext in ("xlsx", "xlsm"):
        texto = extrair_texto_excel(arquivo_bytes)
        return chamar_claude_texto(texto)

    elif ext in ("xls",):
        texto = extrair_texto_xls(arquivo_bytes)
        return chamar_claude_texto(texto)

    elif ext == "pdf":
        try:
            imagens = pdf_para_imagens(arquivo_bytes)
            return chamar_claude_imagens(imagens, "image/png")
        except Exception:
            # Fallback: tentar extrair texto do PDF
            raise ValueError("Erro ao processar PDF. Tente converter para imagem ou Excel.")

    elif ext in ("jpg", "jpeg"):
        img_b64 = base64.b64encode(arquivo_bytes).decode()
        return chamar_claude_imagens([img_b64], "image/jpeg")

    elif ext in ("png",):
        img_b64 = base64.b64encode(arquivo_bytes).decode()
        return chamar_claude_imagens([img_b64], "image/png")

    elif ext in ("webp",):
        img_b64 = base64.b64encode(arquivo_bytes).decode()
        return chamar_claude_imagens([img_b64], "image/webp")

    else:
        raise ValueError(f"Formato '{ext}' não suportado. Use: xlsx, xls, pdf, jpg, png")


def confrontar_dac_sped(dac, d_atu):
    """
    Confronta os valores do DAC com o SPED da competência atual.
    dac: resultado de ler_dac()
    d_atu: resultado de ler_sped_bytes() do mês atual
    Retorna lista de divergências por tanque e bico.
    """
    from app import _sk

    resultado = {"tanques": [], "bicos": [], "competencia": dac.get("competencia", "")}

    # Pegar primeiro e último dia do mês atual no SPED
    tanq_pri = {}; tanq_ult = {}
    for (t, d) in d_atu["tanques"]:
        if t not in tanq_pri or d < tanq_pri[t]: tanq_pri[t] = d
        if t not in tanq_ult or d > tanq_ult[t]: tanq_ult[t] = d

    bico_pri = {}; bico_ult = {}
    for (b, d) in d_atu["bicos"]:
        if b not in bico_pri or d < bico_pri[b]: bico_pri[b] = d
        if b not in bico_ult or d > bico_ult[b]: bico_ult[b] = d

    def _st(dif):
        if dif is None: return "⚠️ AUSENTE"
        return "✅ OK" if abs(dif) < 0.001 else "❌ DIVERGÊNCIA"

    # Confronto TANQUES
    for item in sorted(dac.get("tanques", []), key=lambda x: _sk(str(x.get("id","")))):
        tid = str(item.get("id", "")).strip()
        produto = item.get("produto", "")
        ei_dac  = item.get("estoque_inicial")
        ef_dac  = item.get("estoque_final")

        # Buscar no SPED
        pri_d = tanq_pri.get(tid)
        ult_d = tanq_ult.get(tid)
        r_pri = d_atu["tanques"].get((tid, pri_d), {}) if pri_d else {}
        r_ult = d_atu["tanques"].get((tid, ult_d), {}) if ult_d else {}
        ei_sped = r_pri.get("est_abert")
        ef_sped = r_ult.get("est_fech")

        dif_ini = round(ei_dac - ei_sped, 3) if ei_dac is not None and ei_sped is not None else None
        dif_fin = round(ef_dac - ef_sped, 3) if ef_dac is not None and ef_sped is not None else None

        # Acumular dados do mês para diagnóstico
        dias_t = sorted(d for (tt,d) in d_atu["tanques"] if tt==tid)
        total_entrada = sum(d_atu["tanques"][(tid,d)].get("entrada",0) for d in dias_t)
        total_saida   = sum(d_atu["tanques"][(tid,d)].get("saida",0)   for d in dias_t)
        total_evap    = sum(d_atu["tanques"][(tid,d)].get("evap",0)    for d in dias_t)
        total_ajuste  = sum(d_atu["tanques"][(tid,d)].get("ajuste",0)  for d in dias_t)

        # Diagnóstico da divergência final
        diagnostico = ""
        if dif_fin is not None and abs(dif_fin) >= 0.01:
            pct_est = abs(dif_fin) / ef_sped * 100 if ef_sped else 0
            pct_ven = abs(dif_fin) / total_saida * 100 if total_saida else 0
            if dif_fin > 0:
                # DAC > SPED: sobra física
                causas = []
                if total_ajuste > 0:
                    causas.append(f"ajuste positivo já lançado ({total_ajuste:,.3f} L)")
                causas += ["entrada não lançada no sistema", "venda registrada a maior que a real", "ganho por temperatura/dilatação"]
                diagnostico = (f"SOBRA FÍSICA de {dif_fin:,.3f} L ({pct_est:.1f}% do estoque final). "
                               f"Possíveis causas: {'; '.join(causas[:3])}.")
            else:
                # DAC < SPED: falta física
                causas = []
                if total_ajuste < 0:
                    causas.append(f"ajuste negativo já lançado ({total_ajuste:,.3f} L)")
                causas += [
                    f"venda maior que volume escritural ({pct_ven:.1f}% das saídas do mês)",
                    f"evaporação não contabilizada (lançado: {total_evap:,.3f} L)",
                    "vazamento ou perda não registrada"
                ]
                diagnostico = (f"FALTA FÍSICA de {abs(dif_fin):,.3f} L ({pct_est:.1f}% do estoque final). "
                               f"Possíveis causas: {'; '.join(causas[:3])}.")

        resultado["tanques"].append({
            "id": tid, "produto": produto,
            "ei_dac": ei_dac,  "ei_sped": ei_sped,  "dif_ini": dif_ini, "status_ini": _st(dif_ini),
            "ef_dac": ef_dac,  "ef_sped": ef_sped,  "dif_fin": dif_fin, "status_fin": _st(dif_fin),
            "diagnostico": diagnostico,
            "total_entrada": round(total_entrada, 3),
            "total_saida":   round(total_saida, 3),
            "total_evap":    round(total_evap, 3),
            "total_ajuste":  round(total_ajuste, 3),
        })

    # Confronto BICOS
    for item in sorted(dac.get("bicos", []), key=lambda x: _sk(str(x.get("id","")))):
        bid = str(item.get("id", "")).strip()
        ei_dac = item.get("encerrante_inicial")
        ef_dac = item.get("encerrante_final")

        pri_d = bico_pri.get(bid)
        ult_d = bico_ult.get(bid)
        r_pri = d_atu["bicos"].get((bid, pri_d), {}) if pri_d else {}
        r_ult = d_atu["bicos"].get((bid, ult_d), {}) if ult_d else {}
        ei_sped = r_pri.get("enc_abert")
        ef_sped = r_ult.get("enc_fech")

        dif_ini = round(ei_dac - ei_sped, 3) if ei_dac is not None and ei_sped is not None else None
        dif_fin = round(ef_dac - ef_sped, 3) if ef_dac is not None and ef_sped is not None else None

        resultado["bicos"].append({
            "id": bid,
            "ei_dac": ei_dac,  "ei_sped": ei_sped,  "dif_ini": dif_ini, "status_ini": _st(dif_ini),
            "ef_dac": ef_dac,  "ef_sped": ef_sped,  "dif_fin": dif_fin, "status_fin": _st(dif_fin),
        })

    return resultado
