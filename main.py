from __future__ import annotations

import os
import re
import sys
import unicodedata
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Dict, List, Tuple
from urllib.parse import quote

import pandas as pd

try:
    import pdfkit
except ImportError:  # pragma: no cover - depende do ambiente local
    pdfkit = None


@dataclass(frozen=True)
class ConfigModo:
    arquivo_excel: str
    aba_excel: str
    template_html: str
    tipo: str
    prefixo_saida: str
    rotulo_retencao: str = ""
    codigo_retencao: str = ""
    possui_coluna_desc: bool = False
    desc_rendimento: str = ""


MESES_COLUNAS = [
    "Janeiro",
    "Fevereiro",
    "Março",
    "Abril",
    "Maio",
    "Junho",
    "Julho",
    "Agosto",
    "Setembro",
    "Outubro",
    "Novembro",
    "Dezembro",
]
MESES_ABREV = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"]

CONFIGS: Dict[str, ConfigModo] = {
    "1708": ConfigModo(
        arquivo_excel="dados_exemplo_1708.xlsx",
        aba_excel="1708",
        template_html="leiaute_comprovante_pj_irrf.html",
        tipo="PJ",
        prefixo_saida="INFORME_PJ_1708_CNPJ",
        rotulo_retencao="IRRF",
        codigo_retencao="1708",
        possui_coluna_desc=True,
        desc_rendimento="Remuneração de serviços profissionais prestados por Pessoa Jurídica",
    ),
    "8045": ConfigModo(
        arquivo_excel="dados_exemplo_8045.xlsx",
        aba_excel="8045",
        template_html="leiaute_comprovante_pj_irrf.html",
        tipo="PJ",
        prefixo_saida="INFORME_PJ_8045_CNPJ",
        rotulo_retencao="IRRF",
        codigo_retencao="8045",
        possui_coluna_desc=True,
        desc_rendimento="Comissões, corretagens e serviços de propaganda prestados por Pessoa Jurídica",
    ),
    "5952": ConfigModo(
        arquivo_excel="dados_exemplo_5952.xlsx",
        aba_excel="5952",
        template_html="leiaute_comprovante_pj_csrf.html",
        tipo="PJ",
        prefixo_saida="INFORME_PJ_5952_CNPJ",
        rotulo_retencao="CSRF",
        codigo_retencao="5952",
    ),
    "0588": ConfigModo(
        arquivo_excel="dados_exemplo_0588.xlsx",
        aba_excel="0588",
        template_html="leiaute_comprovante_pf.html",
        tipo="PF",
        prefixo_saida="INFORME_PF_CPF",
    ),
}

MODO = os.getenv("INFORME_MODE", "0588").strip()
BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / os.getenv("INFORME_OUTPUT_DIR", "informes")
HTML_OUT_DIR = OUTPUT_DIR / "html"
PDF_OUT_DIR = OUTPUT_DIR / "pdf"
WKHTMLTOPDF_PATH = os.getenv("WKHTMLTOPDF_PATH", r"C:\Program Files\wkhtmltopdf\bin\wkhtmltopdf.exe")
PDFKIT_OPTIONS = {
    "page-size": "A4",
    "encoding": "UTF-8",
    "enable-local-file-access": None,
    "print-media-type": None,
    "no-stop-slow-scripts": None,
}


def normalizar_chave_coluna(valor: object) -> str:
    base = unicodedata.normalize("NFKD", str(valor or ""))
    sem_acentos = "".join(ch for ch in base if not unicodedata.combining(ch))
    return re.sub(r"[^a-z0-9]+", "", sem_acentos.lower())


MAPA_COLUNAS_NORMALIZADAS = {
    normalizar_chave_coluna("IDREC"): "IDREC",
    normalizar_chave_coluna("Nome"): "Nome",
    normalizar_chave_coluna("CPF"): "CPF",
    normalizar_chave_coluna("CNPJ"): "CNPJ",
    **{normalizar_chave_coluna(mes): mes for mes in MESES_COLUNAS},
}
# Tolerância para arquivos salvos com caracteres corrompidos em "Março"
MAPA_COLUNAS_NORMALIZADAS["maro"] = "Março"
MAPA_COLUNAS_NORMALIZADAS["marco"] = "Março"


def float_seguro(valor: object) -> float:
    if pd.isna(valor):
        return 0.0
    try:
        return float(valor)
    except (TypeError, ValueError):
        return 0.0


def fmt_brl(valor: float) -> str:
    num = float_seguro(valor)
    bruto = f"{num:,.2f}"
    return bruto.replace(",", "X").replace(".", ",").replace("X", ".")


def only_digits(texto: object) -> str:
    return re.sub(r"\D+", "", str(texto or ""))


def formata_cnpj(cnpj: object) -> str:
    digitos = only_digits(cnpj).zfill(14)[:14]
    return f"{digitos[0:2]}.{digitos[2:5]}.{digitos[5:8]}/{digitos[8:12]}-{digitos[12:14]}"


def formata_cpf(cpf: object) -> str:
    digitos = only_digits(cpf).zfill(11)[:11]
    return f"{digitos[0:3]}.{digitos[3:6]}.{digitos[6:9]}-{digitos[9:11]}"


def normalizar_idrec(valor: object) -> str:
    return re.sub(r"\s+", " ", str(valor or "").strip().upper())


def detectar_coluna_documento(df: pd.DataFrame, tipo: str) -> str:
    if tipo == "PF":
        if "CPF" not in df.columns:
            raise ValueError("Modo PF exige a coluna CPF.")
        return "CPF"

    for coluna in ("CNPJ", "CPF"):
        if coluna in df.columns:
            return coluna
    raise ValueError("Não encontrei coluna de documento. Inclua CPF ou CNPJ na planilha.")


def carregar_planilha(caminho: Path, aba: str, tipo: str) -> pd.DataFrame:
    if not caminho.exists():
        raise FileNotFoundError(f"Arquivo não encontrado: {caminho}")

    with pd.ExcelFile(caminho, engine="openpyxl") as xls:
        aba_escolhida = aba
        if aba not in xls.sheet_names:
            aba_escolhida = xls.sheet_names[0]
            print(f"[AVISO] Aba '{aba}' não encontrada em {caminho.name}. Usando '{aba_escolhida}'.")
        df = pd.read_excel(xls, sheet_name=aba_escolhida)

    rename_map = {}
    for coluna in df.columns:
        nome = str(coluna).strip()
        chave = normalizar_chave_coluna(nome)
        rename_map[coluna] = MAPA_COLUNAS_NORMALIZADAS.get(chave, nome)
    df = df.rename(columns=rename_map)
    obrigatorias = ["IDREC", "Nome", *MESES_COLUNAS]
    faltando = [col for col in obrigatorias if col not in df.columns]
    if faltando:
        raise ValueError(f"Colunas obrigatórias ausentes: {faltando}")

    detectar_coluna_documento(df, tipo)
    return df


def caminho_file_url(caminho: Path) -> str:
    return "file:///" + quote(str(caminho.resolve()).replace("\\", "/"))


def inserir_base_href(html: str, base_dir: Path) -> str:
    base_url = caminho_file_url(base_dir) + "/"
    return re.sub(r"(?i)(<head[^>]*>)", '<head>\n   <base href="' + base_url + '">', html, count=1)


def absolutizar_imgs(html: str, projeto_raiz: Path) -> str:
    def substituir(match: re.Match) -> str:
        prefixo, src, sufixo = match.group(1), match.group(2), match.group(3)
        origem = src.strip().strip("'\"")
        if re.match(r"^(?:https?:|file:)", origem, flags=re.I):
            return f"{prefixo}{origem}{sufixo}"
        alvo = (projeto_raiz / origem).resolve()
        return f"{prefixo}{caminho_file_url(alvo)}{sufixo}"

    pattern = re.compile(r"(<img[^>]*?src\s*=\s*[\"'])(.*?)([\"'][^>]*?>)", flags=re.I)
    return pattern.sub(substituir, html)


def aplicar_contexto_template(html: str, contexto: Dict[str, str]) -> str:
    for chave, valor in contexto.items():
        html = html.replace(f"{{{{{chave}}}}}", valor)
    return html


def somar_meses(linha: pd.Series) -> float:
    return sum(float_seguro(linha.get(mes, 0)) for mes in MESES_COLUNAS)


def mesmo_contribuinte(linha_a: pd.Series, linha_b: pd.Series, coluna_doc: str) -> bool:
    nome_a = str(linha_a.get("Nome", "")).strip().upper()
    nome_b = str(linha_b.get("Nome", "")).strip().upper()
    doc_a = only_digits(linha_a.get(coluna_doc, ""))
    doc_b = only_digits(linha_b.get(coluna_doc, ""))
    return nome_a == nome_b and doc_a == doc_b


def criar_linha_zerada(
    df: pd.DataFrame,
    idrec: str,
    nome: str,
    documento: str,
    coluna_doc: str,
) -> pd.Series:
    dados = {coluna: 0 for coluna in df.columns}
    dados["IDREC"] = idrec
    dados["Nome"] = nome
    dados[coluna_doc] = documento
    for mes in MESES_COLUNAS:
        dados[mes] = 0.0
    return pd.Series(dados)


def extrair_triplas_pf(df: pd.DataFrame, coluna_doc: str) -> List[Tuple[pd.Series, pd.Series, pd.Series]]:
    registros: List[Tuple[pd.Series, pd.Series, pd.Series]] = []
    i, total = 0, len(df)

    while i < total:
        bruto = df.iloc[i]
        if normalizar_idrec(bruto.get("IDREC", "")) != "VALOR BRUTO":
            i += 1
            continue

        nome = str(bruto.get("Nome", "")).strip()
        documento = str(bruto.get(coluna_doc, "")).strip()
        inss = None
        irrf = None

        j = i + 1
        while j < total:
            prox = df.iloc[j]
            if not mesmo_contribuinte(bruto, prox, coluna_doc):
                break

            prox_id = normalizar_idrec(prox.get("IDREC", ""))
            if prox_id == "INSS":
                inss = prox
            elif prox_id == "IRRF":
                irrf = prox
            elif prox_id == "VALOR BRUTO":
                break
            j += 1

        inss = inss if inss is not None else criar_linha_zerada(df, "INSS", nome, documento, coluna_doc)
        irrf = irrf if irrf is not None else criar_linha_zerada(df, "IRRF", nome, documento, coluna_doc)

        registros.append((bruto, inss, irrf))
        i = j

    return registros


def extrair_duplas_pj(
    df: pd.DataFrame,
    rotulo_retencao: str,
    coluna_doc: str,
) -> List[Tuple[pd.Series, pd.Series]]:
    registros: List[Tuple[pd.Series, pd.Series]] = []
    i, total = 0, len(df)
    rotulo = normalizar_idrec(rotulo_retencao)

    while i < total:
        bruto = df.iloc[i]
        if normalizar_idrec(bruto.get("IDREC", "")) == rotulo:
            i += 1
            continue

        nome = str(bruto.get("Nome", "")).strip()
        documento = str(bruto.get(coluna_doc, "")).strip()
        retido = None

        if i + 1 < total:
            prox = df.iloc[i + 1]
            if normalizar_idrec(prox.get("IDREC", "")) == rotulo and mesmo_contribuinte(bruto, prox, coluna_doc):
                retido = prox
                i += 2
            else:
                i += 1
        else:
            i += 1

        if retido is None:
            retido = criar_linha_zerada(df, rotulo_retencao, nome, documento, coluna_doc)
        registros.append((bruto, retido))

    return registros


def substituir_n_esimo_tbody(html: str, indice_1base: int, novo_tbody: str) -> str:
    pattern = re.compile(r"<tbody[\s\S]*?>[\s\S]*?</tbody>", re.IGNORECASE)
    encontrados = list(pattern.finditer(html))
    if indice_1base - 1 >= len(encontrados):
        raise ValueError(f"Não encontrei o {indice_1base}º <tbody> no template.")
    inicio, fim = encontrados[indice_1base - 1].span()
    return html[:inicio] + novo_tbody + html[fim:]


def montar_tbody_fornecedor(cnpj: str, nome: str) -> str:
    return (
        "<tbody>\n"
        "<tr>\n"
        f"  <td>{formata_cnpj(cnpj)}</td>\n"
        f"  <td>{nome.strip()}</td>\n"
        "</tr>\n"
        "</tbody>"
    )


def montar_tbody_pf_beneficiario(cpf: str, nome: str) -> str:
    return (
        "<tbody>\n"
        "<tr>\n"
        f"  <td>{formata_cpf(cpf)}</td>\n"
        f"  <td>{nome.strip()}</td>\n"
        "</tr>\n"
        "</tbody>"
    )


def montar_tbody_itens(conf: ConfigModo, linha_bruto: pd.Series, linha_retido: pd.Series) -> str:
    linhas: List[str] = []
    for indice, mes in enumerate(MESES_COLUNAS):
        valor_bruto = float_seguro(linha_bruto.get(mes, 0))
        valor_retido = float_seguro(linha_retido.get(mes, 0))
        if abs(valor_bruto) < 1e-9 and abs(valor_retido) < 1e-9:
            continue

        if conf.possui_coluna_desc:
            linhas.append(
                "<tr>\n"
                f"  <td>{MESES_ABREV[indice]}</td>\n"
                f"  <td>{conf.codigo_retencao}</td>\n"
                f"  <td>{conf.desc_rendimento}</td>\n"
                f"  <td class=\"right\">{fmt_brl(valor_bruto)}</td>\n"
                f"  <td class=\"right\">{fmt_brl(valor_retido)}</td>\n"
                "</tr>"
            )
        else:
            linhas.append(
                "<tr>\n"
                f"  <td>{MESES_ABREV[indice]}</td>\n"
                f"  <td>{conf.codigo_retencao}</td>\n"
                f"  <td class=\"right\">{fmt_brl(valor_bruto)}</td>\n"
                f"  <td class=\"right\">{fmt_brl(valor_retido)}</td>\n"
                "</tr>"
            )

    if not linhas:
        if conf.possui_coluna_desc:
            linhas.append(
                "<tr>\n"
                "  <td>-</td>\n"
                f"  <td>{conf.codigo_retencao}</td>\n"
                f"  <td>{conf.desc_rendimento}</td>\n"
                "  <td class=\"right\">0,00</td>\n"
                "  <td class=\"right\">0,00</td>\n"
                "</tr>"
            )
        else:
            linhas.append(
                "<tr>\n"
                "  <td>-</td>\n"
                f"  <td>{conf.codigo_retencao}</td>\n"
                "  <td class=\"right\">0,00</td>\n"
                "  <td class=\"right\">0,00</td>\n"
                "</tr>"
            )

    return "<tbody>\n" + "\n".join(linhas) + "\n</tbody>"


def preencher_totais_pf(html: str, bruto: pd.Series, inss: pd.Series, irrf: pd.Series) -> str:
    totais = {
        0: fmt_brl(somar_meses(bruto)),
        1: fmt_brl(somar_meses(inss)),
        4: fmt_brl(somar_meses(irrf)),
    }
    pattern = re.compile(r"<td\s+class=\"right valor\"\s*>[^<]*</td>")
    encontrados = list(pattern.finditer(html))

    resultado = html
    deslocamento = 0
    for indice, encontrado in enumerate(encontrados):
        if indice not in totais:
            continue
        novo_td = f"<td class=\"right valor\">{totais[indice]}</td>"
        inicio, fim = encontrado.span()
        inicio += deslocamento
        fim += deslocamento
        resultado = resultado[:inicio] + novo_td + resultado[fim:]
        deslocamento += len(novo_td) - (fim - inicio)
    return resultado


def gerar_pdf(saida_html: Path, saida_pdf: Path) -> None:
    if pdfkit is None:
        print("[AVISO] pdfkit não instalado. PDF não será gerado.")
        return

    wkhtml = Path(WKHTMLTOPDF_PATH)
    if not wkhtml.exists():
        print(f"[AVISO] wkhtmltopdf não encontrado em: {wkhtml}")
        print("        HTMLs foram gerados normalmente.")
        return

    css_path = BASE_DIR / "style.css"
    css_args = [str(css_path)] if css_path.exists() else None
    configuracao = pdfkit.configuration(wkhtmltopdf=str(wkhtml))

    saida_pdf.parent.mkdir(parents=True, exist_ok=True)
    pdfkit.from_file(
        str(saida_html),
        str(saida_pdf),
        options=PDFKIT_OPTIONS,
        configuration=configuracao,
        css=css_args,
    )


def montar_contexto_template() -> Dict[str, str]:
    ano_calendario = os.getenv("INFORME_ANO_CALENDARIO", str(date.today().year - 1)).strip()
    try:
        exercicio_padrao = str(int(ano_calendario) + 1)
    except ValueError:
        exercicio_padrao = str(date.today().year)

    return {
        "EXERCICIO": os.getenv("INFORME_EXERCICIO", exercicio_padrao).strip(),
        "ANO_CALENDARIO": ano_calendario,
        "FONTE_PAGADORA_CNPJ": os.getenv("INFORME_FONTE_CNPJ", "00.000.000/0001-00").strip(),
        "FONTE_PAGADORA_NOME": os.getenv("INFORME_FONTE_NOME", "EMPRESA EXEMPLO S.A.").strip(),
        "RESPONSAVEL_NOME": os.getenv("INFORME_RESPONSAVEL_NOME", "RESPONSÁVEL EXEMPLO").strip(),
        "RESPONSAVEL_DATA": os.getenv("INFORME_RESPONSAVEL_DATA", date.today().strftime("%d/%m/%Y")).strip(),
    }


def gerar_informe_pf(
    conf: ConfigModo,
    template_html: str,
    bruto: pd.Series,
    inss: pd.Series,
    irrf: pd.Series,
    coluna_doc: str,
) -> bool:
    if abs(somar_meses(bruto)) < 1e-9:
        return False

    nome = str(bruto.get("Nome", "")).strip()
    cpf = str(bruto.get(coluna_doc, "")).strip()
    cpf_digits = only_digits(cpf).zfill(11)[:11]

    html = substituir_n_esimo_tbody(template_html, 2, montar_tbody_pf_beneficiario(cpf, nome))
    html = preencher_totais_pf(html, bruto, inss, irrf)
    html = inserir_base_href(html, BASE_DIR)
    html = absolutizar_imgs(html, BASE_DIR)

    html_out = HTML_OUT_DIR / f"{conf.prefixo_saida}_{cpf_digits}.html"
    pdf_out = PDF_OUT_DIR / f"{conf.prefixo_saida}_{cpf_digits}.pdf"
    html_out.parent.mkdir(parents=True, exist_ok=True)
    html_out.write_text(html, encoding="utf-8")
    gerar_pdf(html_out, pdf_out)
    print(f"[OK] Arquivo processado: {html_out.name}")
    return True


def gerar_informe_pj(
    conf: ConfigModo,
    template_html: str,
    bruto: pd.Series,
    retido: pd.Series,
    coluna_doc: str,
) -> bool:
    if abs(somar_meses(bruto)) < 1e-9 and abs(somar_meses(retido)) < 1e-9:
        return False

    nome = str(bruto.get("Nome", "")).strip()
    cnpj = str(bruto.get(coluna_doc, "")).strip()
    cnpj_digits = only_digits(cnpj).zfill(14)[:14]

    html = substituir_n_esimo_tbody(template_html, 2, montar_tbody_fornecedor(cnpj, nome))
    html = substituir_n_esimo_tbody(html, 3, montar_tbody_itens(conf, bruto, retido))
    html = inserir_base_href(html, BASE_DIR)
    html = absolutizar_imgs(html, BASE_DIR)

    html_out = HTML_OUT_DIR / f"{conf.prefixo_saida}_{cnpj_digits}.html"
    pdf_out = PDF_OUT_DIR / f"{conf.prefixo_saida}_{cnpj_digits}.pdf"
    html_out.parent.mkdir(parents=True, exist_ok=True)
    html_out.write_text(html, encoding="utf-8")
    gerar_pdf(html_out, pdf_out)
    print(f"[OK] Arquivo processado: {html_out.name}")
    return True


def main() -> int:
    if MODO not in CONFIGS:
        modos_validos = ", ".join(sorted(CONFIGS.keys()))
        print(f"[ERRO] INFORME_MODE inválido: '{MODO}'. Use um dos modos: {modos_validos}.")
        return 2

    conf = CONFIGS[MODO]
    caminho_excel = BASE_DIR / conf.arquivo_excel
    caminho_template = BASE_DIR / conf.template_html

    if not caminho_template.exists():
        print(f"[ERRO] Template HTML não encontrado: {caminho_template}")
        return 1

    try:
        df = carregar_planilha(caminho_excel, conf.aba_excel, conf.tipo)
    except Exception as erro:
        print(f"[ERRO] Falha ao carregar planilha: {erro}")
        return 1

    coluna_doc = detectar_coluna_documento(df, conf.tipo)
    template_html = caminho_template.read_text(encoding="utf-8")
    template_html = aplicar_contexto_template(template_html, montar_contexto_template())

    gerados = 0
    if conf.tipo == "PF":
        registros = extrair_triplas_pf(df, coluna_doc)
        print(f"Beneficiários encontrados: {len(registros)}")
        for bruto, inss, irrf in registros:
            if gerar_informe_pf(conf, template_html, bruto, inss, irrf, coluna_doc):
                gerados += 1
    else:
        registros = extrair_duplas_pj(df, conf.rotulo_retencao, coluna_doc)
        print(f"Contribuintes encontrados: {len(registros)}")
        for bruto, retido in registros:
            if gerar_informe_pj(conf, template_html, bruto, retido, coluna_doc):
                gerados += 1

    print(f"\nConcluído. Documentos gerados: {gerados}")
    print(f"- HTMLs: {HTML_OUT_DIR.resolve()}")
    print(f"- PDFs: {PDF_OUT_DIR.resolve()} (quando wkhtmltopdf estiver disponível)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
