# Informe de Rendimentos Automatizado

## Objetivo da automação
Automatizar a geração de comprovantes anuais de rendimentos (PF e PJ) a partir de planilhas em Excel, produzindo saídas em HTML e PDF com layout padronizado.

## Problema operacional resolvido
A partir do ano de 2026 a Receita Federal Brasileira não disponibiliza mais o programa gerador da DIRF, sendo assim, não é possível gerar os Informes de Rendimento usando a ferramenta oficial da RFB (Receita Federal Brasileira) e ficou a cargo das empresas realizar a criação dos Informes de Rendimento usando ERP ou CRM da companhia. A ideia é simplificar e minimizar os custos com sistema e este projeto centraliza as regras de cálculo e padroniza a geração dos comprovantes por modo fiscal.

## Tecnologias usadas
- Python 3.10+
- pandas
- openpyxl
- pdfkit (opcional para PDF)
- wkhtmltopdf (dependência externa para converter HTML em PDF)
- HTML5 e CSS3

## Como executar
1. Crie e ative um ambiente virtual (opcional).
2. Instale as dependências:

```bash
pip install -r requirements.txt
```

3. (Opcional) Instale o `wkhtmltopdf` e ajuste a variável `WKHTMLTOPDF_PATH` caso o executável não esteja no caminho padrão.
4. Defina o modo desejado e execute:

```bash
# Windows PowerShell
$env:INFORME_MODE = "0588"
python main.py
```

Modos suportados:
- `0588` (Pessoa Física)
- `1708` (Pessoa Jurídica - IRRF)
- `8045` (Pessoa Jurídica - IRRF)
- `5952` (Pessoa Jurídica - CSRF)

Variáveis de ambiente úteis:
- `INFORME_MODE`
- `INFORME_OUTPUT_DIR`
- `WKHTMLTOPDF_PATH`
- `INFORME_EXERCICIO`
- `INFORME_ANO_CALENDARIO`
- `INFORME_FONTE_CNPJ`
- `INFORME_FONTE_NOME`
- `INFORME_RESPONSAVEL_NOME`
- `INFORME_RESPONSAVEL_DATA`

## Estrutura do projeto
```text
.
|-- main.py
|-- style.css
|-- logo-generico.svg
|-- leiaute_comprovante_pf.html
|-- leiaute_comprovante_pj_irrf.html
|-- leiaute_comprovante_pj_csrf.html
|-- dados_exemplo_0588.xlsx
|-- dados_exemplo_1708.xlsx
|-- dados_exemplo_8045.xlsx
|-- dados_exemplo_5952.xlsx
|-- requirements.txt
|-- .gitignore
```

## Regras principais de negócio
- Cada linha de `Valor Bruto` representa um contribuinte elegível para geração de informe.
- No modo PF (`0588`), o sistema combina `Valor Bruto`, `INSS` e `IRRF` por CPF.
- Nos modos PJ (`1708`, `8045`, `5952`), o sistema combina o valor bruto com a linha de retenção (`IRRF` ou `CSRF`) por documento e nome.
- Quando não há linha de retenção correspondente, a retenção é assumida como zero.
- Registros com todos os valores mensais zerados são ignorados.
- Os arquivos são gerados em `informes/html` e, quando configurado, também em `informes/pdf`.
