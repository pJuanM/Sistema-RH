# src/main_gui.py

import tkinter as tk
from tkinter import ttk, messagebox
import sys
import os
import time
from pathlib import Path
import pandas as pd
import unicodedata
import re
import warnings
import pdfplumber
from openpyxl import load_workbook
from openpyxl.styles import Font, Border, Side
import shutil
import subprocess

# Suprimir warnings
warnings.filterwarnings('ignore')

# =========================================================
# CONFIGURAÇÃO DE PASTAS
# =========================================================
def is_running_as_exe():
    return getattr(sys, 'frozen', False)

if is_running_as_exe():
    BASE_DIR = Path(os.path.dirname(sys.executable))
else:
    BASE_DIR = Path(__file__).parent.parent

ENTRADA_DIR = BASE_DIR / "entrada_de_dados"
SAIDA_DIR = BASE_DIR / "saida_de_dados"

# =========================================================
# FUNÇÕES DO ARQUIVOS.PY
# =========================================================

def remove_acentos(txt: str) -> str:
    if not txt:
        return ""
    nfkd = unicodedata.normalize("NFKD", txt)
    return "".join(c for c in nfkd if not unicodedata.combining(c)).replace("ç", "c").replace("Ç", "C")

def br_to_float(s: str) -> float:
    if not s:
        return 0.0
    s = s.strip().replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0

def extract_pdf_text_lines(pdf_path: Path):
    all_lines = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if text:
                all_lines.extend(text.splitlines())
    return all_lines

def parse_text_lines_folha(lines: list):
    money_re = re.compile(r'^\d{1,3}(?:\.\d{3})*,\d{2}$|^\d+,\d{2}$')
    rows = []

    for raw in lines:
        line = raw.strip()
        if not line:
            continue

        parts = re.split(r'\s+', line)

        if not parts[0].isdigit():
            continue

        first_money_idx = None
        for i in range(1, len(parts)):
            if money_re.match(parts[i]):
                first_money_idx = i
                break

        if first_money_idx is None:
            continue

        codigo = parts[0]
        nome = remove_acentos(" ".join(parts[1:first_money_idx]).upper())

        money_tokens = parts[first_money_idx:]
        numeric_tokens = []
        assinatura = ""

        for idx, t in enumerate(money_tokens):
            if money_re.match(t):
                numeric_tokens.append(t)
            else:
                assinatura = " ".join(money_tokens[idx:])
                break

        expected_numbers = 9
        numeric_tokens += ["0,00"] * (expected_numbers - len(numeric_tokens))
        valores = [br_to_float(v) for v in numeric_tokens[:expected_numbers]]

        rows.append({
            "Código": codigo,
            "Nome do empregado": nome,
            "Salário": valores[0],
            "Out.Prov.": valores[1],
            "Sal.Fam.": valores[2],
            "INSS": valores[3],
            "IRRF": valores[4],
            "Out.Desc.": valores[5],
            "Líquido": valores[6],
            "FGTS": valores[7],
            "Assinatura": assinatura
        })

    return rows

def formatar_excel_valor(arquivo_path):
    try:
        wb = load_workbook(arquivo_path)
        ws = wb.active

        body_font = Font(name="Segoe UI Light")
        thin_black = Side(border_style="thin", color="000000")
        dotted_gray = Side(border_style="dotted", color="A0A0A0")

        max_row = ws.max_row
        max_col = ws.max_column

        coluna_valor = None
        for col in range(1, max_col + 1):
            header = ws.cell(row=1, column=col).value
            if header and isinstance(header, str):
                if 'VALOR' in header.upper() or 'TOTAL' in header.upper():
                    coluna_valor = col
                    break
        
        if coluna_valor is None and max_col >= 7:
            coluna_valor = 7

        if coluna_valor:
            formato_moeda_br = '_("R$"* #,##0.00_);_("R$"* (#,##0.00);_("R$"* "-"??_);_(@_)'
            
            for row in range(1, max_row + 1): 
                cell = ws.cell(row=row, column=coluna_valor)
                
                if isinstance(cell.value, (int, float)):
                    cell.number_format = formato_moeda_br
                elif cell.value and isinstance(cell.value, str):
                    try:
                        valor_str = str(cell.value).replace('R$', '').replace(' ', '').strip()
                        valor_str = valor_str.replace('.', '').replace(',', '.')
                        if valor_str:
                            cell.value = float(valor_str)
                            cell.number_format = formato_moeda_br
                    except:
                        pass

        for row in range(1, max_row + 1):
            for col in [1, 2, 3]:
                if col <= max_col:
                    ws.cell(row=row, column=col).number_format = '@'

        for row in range(1, max_row + 1):
            for col in range(1, max_col + 1):
                cell = ws.cell(row=row, column=col)
                cell.font = body_font
                cell.border = Border(
                    top=thin_black if row == 1 else dotted_gray,
                    bottom=thin_black if row == max_row else dotted_gray,
                    left=thin_black if col == 1 else dotted_gray,
                    right=thin_black if col == max_col else dotted_gray
                )

        for col in ws.columns:
            max_length = 0
            col_letter = col[0].column_letter
            for cell in col:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            ws.column_dimensions[col_letter].width = max_length + 2

        wb.save(arquivo_path)
        return True
        
    except Exception as e:
        print(f"  [AVISO] Erro ao formatar Excel: {str(e)[:100]}")
        return False

def limpar_pasta_vt(pasta: Path):
    if not pasta.exists():
        return

    removidos = 0
    for arquivo in pasta.glob("*.xlsx"):
        try:
            arquivo.unlink()
            removidos += 1
        except Exception as e:
            print(f"Erro ao remover {arquivo.name}: {e}")

    print(f"{removidos} arquivos .xlsx removidos de {pasta}")

# =========================================================
# FUNÇÃO 1: JUNTAR EXCEL
# =========================================================

def juntar_excel_func(status_callback=None):
    try:
        print("=" * 60)
        print("EXECUTANDO: JUNTAR EXCEL")
        print("=" * 60)
        
        ENTRADA_FUNCIONARIOS = ENTRADA_DIR / "dados_funcionarios"
        arquivo = ENTRADA_FUNCIONARIOS / "Dados_funcionarios.xlsx"
        arquivo_departamentos = ENTRADA_FUNCIONARIOS / "Departamento_funcionarios.xlsx"
        arquivo_saida = ENTRADA_FUNCIONARIOS / "todos_funcionarios.xlsx"
        
        if not arquivo.exists():
            messagebox.showerror("Erro", f"Arquivo não encontrado: {arquivo}")
            return False
        
        if not arquivo_departamentos.exists():
            messagebox.showerror("Erro", f"Arquivo de departamentos não encontrado: {arquivo_departamentos}")
            return False

        # Ler as abas dinamicamente
        try:
            # Listar todas as abas do arquivo Excel
            excel_file = pd.ExcelFile(arquivo)
            sheet_names = excel_file.sheet_names
            
            print(f"Arquivo encontrado com {len(sheet_names)} abas:")
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível ler o arquivo Excel: {str(e)[:100]}")
            return False

        columns = [
            'NOME', 'FUNÇÃO', 'ADMISSÃO', 'RG', 'CPF',
            'DATA DE NASC.', 'TELEFONE', 'AGÊNCIA', 'CONTA', 'DÍGITO'
        ]

        cadastro_dp = pd.read_excel(arquivo_departamentos)
        cadastro_dp["NOME"] = cadastro_dp["NOME"].astype(str).str.strip().str.upper().apply(remove_acentos)
        mapa_departamentos = dict(zip(cadastro_dp["NOME"], cadastro_dp["DEPARTAMENTO"]))

        dados = []
        erros_encontrados = []
        abas_processadas = []
        abas_ignoradas = []

        for sheet in sheet_names:
            try:
                # Tentar ler a aba
                df = pd.read_excel(
                    arquivo,
                    sheet_name=sheet,
                    usecols=columns,
                    skiprows=2
                )
                
                # Verificar se há dados válidos
                df = df.dropna(how='all')
                
                if len(df) == 0:
                    print(f"Aba '{sheet}' está vazia ou não segue o formato esperado - ignorando")
                    abas_ignoradas.append(sheet)
                    continue
                
                df["UNIDADE"] = sheet.strip()
                df["NOME"] = df["NOME"].astype(str).str.strip().str.upper().apply(remove_acentos)
                dados.append(df)
                abas_processadas.append(sheet)
                print(f"✓ Aba processada: {sheet} ({len(df)} registros)")
                
            except Exception as e:
                # Tenta ler sem especificar colunas (para abas com formato diferente)
                try:
                    df = pd.read_excel(
                        arquivo,
                        sheet_name=sheet,
                        skiprows=2
                    )
                    
                    # Verificar se tem pelo menos as colunas essenciais
                    colunas_existentes = [col for col in columns if col in df.columns]
                    
                    if len(colunas_existentes) >= 3:  # Se tem pelo menos NOME e mais algumas colunas
                        df = df[colunas_existentes]
                        df = df.dropna(how='all')
                        
                        if len(df) > 0:
                            df["UNIDADE"] = sheet.strip()
                            if 'NOME' in df.columns:
                                df["NOME"] = df["NOME"].astype(str).str.strip().str.upper().apply(remove_acentos)
                            dados.append(df)
                            abas_processadas.append(sheet)
                            print(f"✓ Aba processada (formato alternativo): {sheet} ({len(df)} registros)")
                        else:
                            abas_ignoradas.append(sheet)
                    else:
                        abas_ignoradas.append(sheet)
                        print(f"Aba '{sheet}' não tem o formato esperado - ignorando")
                        
                except Exception as e2:
                    erro_msg = f"Aba {sheet}: {str(e)[:100]}"
                    print(f"✗ {erro_msg}")
                    erros_encontrados.append(erro_msg)
                    abas_ignoradas.append(sheet)

        if not dados:
            messagebox.showerror("Erro", 
                f"Nenhuma aba pôde ser processada com sucesso.\n"
                f"Total de abas: {len(sheet_names)}\n"
                f"Verifique o formato do arquivo.")
            return False
        
        # Concatenar todos os dados
        df_final = pd.concat(dados, ignore_index=True)
        
        # Mapear departamentos
        if 'NOME' in df_final.columns:
            df_final["DEPARTAMENTO"] = df_final["NOME"].map(mapa_departamentos).fillna("SEM DP")
        else:
            df_final["DEPARTAMENTO"] = "SEM DP"
        
        # Salvar arquivo final
        df_final.to_excel(arquivo_saida, index=False)

        print(f"\n" + "=" * 60)
        print("RESUMO DO PROCESSAMENTO:")
        print(f"Arquivo: {arquivo.name}")
        print(f"Total de abas encontradas: {len(sheet_names)}")
        print(f"Abas processadas com sucesso: {len(abas_processadas)}")
        print(f"Abas ignoradas: {len(abas_ignoradas)}")
        print(f"Total de registros no arquivo final: {len(df_final)}")
        
        if abas_processadas:
            print(f"\nAbas processadas: {', '.join(abas_processadas[:5])}")
            if len(abas_processadas) > 5:
                print(f"... e mais {len(abas_processadas) - 5} abas")
        
        if erros_encontrados:
            print(f"\nErros encontrados: {len(erros_encontrados)}")
            
            # Mostrar aviso
            erros_texto = "\n".join(erros_encontrados[:5])
            if len(erros_encontrados) > 5:
                erros_texto += f"\n\n... e mais {len(erros_encontrados) - 5} erro(s)"
            
            messagebox.showwarning(
                "Aviso - Abas com problemas", 
                f"JUNTAR EXCEL concluído com {len(erros_encontrados)} aviso(s).\n\n"
                f"Abas processadas: {len(abas_processadas)}\n"
                f"Abas com problemas: {len(erros_encontrados)}\n"
                f"Total de registros: {len(df_final)}\n\n"
                f"Detalhes:\n{erros_texto}"
            )
        
        print("=" * 60)

        messagebox.showinfo(
            "JUNTAR EXCEL",
            f"""Processo concluído com sucesso!

        Arquivo criado:
        {arquivo_saida.name}

        Abas processadas:
        {len(abas_processadas)}

        Registros gerados:
        {len(df_final)}

        Abas ignoradas:
        {len(abas_ignoradas)}
        """
        )

        return True
        
    except Exception as e:
        erro_msg = f"Erro no JUNTAR EXCEL: {str(e)[:200]}"
        print(f"Erro no juntar_excel: {e}")
        messagebox.showerror("Erro", erro_msg)
        return False

# =========================================================
# FUNÇÃO 2: GERAR VALE TRANSPORTE
# =========================================================

def gerar_vt_func(status_callback=None):
    try:
        print("=" * 60)
        print("EXECUTANDO: GERAR VALE TRANSPORTE")
        print("=" * 60)
        
        ENTRADA_DIR_VT = ENTRADA_DIR / "dados_vt_va"
        SAIDA_DIR_VT = SAIDA_DIR / "vt_por_filial"
        SAIDA_DIR_VT.mkdir(parents=True, exist_ok=True)
        
        limpar_pasta_vt(SAIDA_DIR_VT)

        ARQUIVO_ENTRADA = ENTRADA_DIR_VT / "dados_vt_va.xlsx"
        
        if not ARQUIVO_ENTRADA.exists():
            messagebox.showerror("Erro", f"Arquivo não encontrado: {ARQUIVO_ENTRADA}")
            return False
        
        df = pd.read_excel(ARQUIVO_ENTRADA)
        print(f"Arquivo carregado: {len(df)} registros")
        
        if 'UNIDADE' not in df.columns:
            messagebox.showerror("Erro", "Coluna 'UNIDADE' não encontrada no arquivo de VT")
            return False
        
        df['UNIDADE'] = df['UNIDADE'].astype(str).str.strip()
        bases = df['UNIDADE'].dropna().unique()
        print(f"{len(bases)} bases encontradas")
        
        total_geral = 0
        arquivos_gerados = 0
        erros_processamento = []

        for base in bases:
            df_base = df[df['UNIDADE'] == base].copy()
            if df_base.empty:
                continue
            
            print(f"\nProcessando: {base} ({len(df_base)} registros)")
            
            if 'DIAS' not in df_base.columns:
                erros_processamento.append(f"Base {base}: Coluna 'DIAS' não encontrada")
                continue
            
            df_base['DIAS'] = pd.to_numeric(df_base['DIAS'], errors='coerce')
            df_base = df_base[df_base['DIAS'] > 0]
            
            if df_base.empty:
                continue
            
            if 'VALOR V.T' not in df_base.columns:
                erros_processamento.append(f"Base {base}: Coluna 'VALOR V.T' não encontrada")
                continue
            
            def converter_valor_vt(x):
                if pd.isna(x):
                    return 0.0
                x_str = str(x).strip()
                if not x_str:
                    return 0.0
                x_str = x_str.replace('R$', '').replace(' ', '').strip()
                try:
                    return float(x_str)
                except ValueError:
                    try:
                        x_str = x_str.replace('.', '').replace(',', '.')
                        return float(x_str)
                    except:
                        return 0.0
            
            df_base['VALOR V.T'] = df_base['VALOR V.T'].apply(converter_valor_vt)
            
            df_base['CÓDIGO'] = 3
            df_base['TOTAL'] = df_base['DIAS'] * df_base['VALOR V.T']
            df_base['TOTAL'] = df_base['TOTAL'].round(2)
            
            for col in ['AGÊNCIA', 'CONTA', 'DÍGITO']:
                if col in df_base.columns:
                    df_base[col] = df_base[col].astype(str).fillna('')
                    df_base[col] = df_base[col].str.replace(r'\.0$', '', regex=True)
                else:
                    df_base[col] = ''
            
            if 'NOME' in df_base.columns:
                df_base['NOME'] = df_base['NOME'].astype(str).str.strip()
            
            colunas_desejadas = ['AGÊNCIA', 'CONTA', 'DÍGITO', 'NOME', 'CPF', 'CÓDIGO', 'TOTAL']
            colunas_existentes = [col for col in colunas_desejadas if col in df_base.columns]
            df_saida = df_base[colunas_existentes]
            
            if 'NOME' in df_saida.columns:
                df_saida = df_saida.sort_values('NOME')
            
            nome_arquivo = f"VT_{base.replace('/', '_').replace('\\', '_')}.xlsx"
            arquivo_saida = SAIDA_DIR_VT / nome_arquivo
            
            try:
                df_saida.to_excel(arquivo_saida, index=False, header=False)
                
                if formatar_excel_valor(arquivo_saida):
                    total_base = df_saida['TOTAL'].sum()
                    total_geral += total_base
                    arquivos_gerados += 1
                    
                    print(f"Arquivo gerado: {nome_arquivo}")
                    print(f"   Registros: {len(df_saida)} | Total: R$ {total_base:,.2f}")
                else:
                    print(f"Arquivo salvo sem formatação: {nome_arquivo}")
            except Exception as e:
                erros_processamento.append(f"Base {base}: Erro ao salvar arquivo - {str(e)[:50]}")

        print("\n" + "=" * 60)
        print("RESUMO VT:")
        print(f"Arquivos gerados: {arquivos_gerados}")
        print(f"Total geral: R$ {total_geral:,.2f}")
        
        if erros_processamento:
            print(f"Erros encontrados: {len(erros_processamento)}")
            for erro in erros_processamento[:3]:
                print(f"  - {erro}")
            
            # Mostra aviso se houve erros
            erros_texto = "\n".join(erros_processamento[:5])
            if len(erros_processamento) > 5:
                erros_texto += f"\n\n... e mais {len(erros_processamento) - 5} erro(s)"
            
            messagebox.showwarning(
                "Aviso - Erros no VT", 
                f"GERAR VT concluído com {len(erros_processamento)} aviso(s).\n\n"
                f"Arquivos gerados: {arquivos_gerados}\n"
                f"Total: R$ {total_geral:,.2f}\n\n"
                f"Erros encontrados:\n{erros_texto}"
            )
        
        print("=" * 60)
        
        return arquivos_gerados > 0
        
    except Exception as e:
        print(f"Erro no gerar_vale_transporte: {e}")
        messagebox.showerror("Erro", f"Erro no GERAR VT: {str(e)[:200]}")
        return False

# =========================================================
# FUNÇÃO 3: GERAR VALE ALIMENTAÇÃO
# =========================================================

def gerar_va_func(status_callback=None):
    try:
        print("=" * 60)
        print("EXECUTANDO: GERAR VALE ALIMENTAÇÃO")
        print("=" * 60)
        
        ENTRADA_DIR_VA = ENTRADA_DIR / "dados_vt_va"
        SAIDA_DIR_VA = SAIDA_DIR / "vale_alimentacao"
        SAIDA_DIR_VA.mkdir(parents=True, exist_ok=True)
        
        ARQUIVO_ENTRADA = ENTRADA_DIR_VA / "dados_vt_va.xlsx"
        ARQUIVO_SAIDA = SAIDA_DIR_VA / "vale_alimentacao.xlsx"
        
        if not ARQUIVO_ENTRADA.exists():
            messagebox.showerror("Erro", f"Arquivo não encontrado: {ARQUIVO_ENTRADA}")
            return False
        
        df = pd.read_excel(ARQUIVO_ENTRADA)
        
        if 'DEPARTAMENTO' not in df.columns:
            messagebox.showerror("Erro", "Coluna 'DEPARTAMENTO' não encontrada")
            return False
        
        VALE_ALIMENTACAO = {
            'ESTRADA': 30.00,
            'URBANO': 24.00,
            'ESTRADA CAM': 36.34,
            'URBANO CAM': 29.80,
            'URBANO SP': 35.00
        }
        
        df['VALE ALIMENTACAO'] = df['DEPARTAMENTO'].map(VALE_ALIMENTACAO)
        df['TRILHA TA'] = df['DIAS'] * df['VALE ALIMENTACAO']
        
        MAPEAMENTO_COLUNAS = {
            'NOME': 'NOME DO USUÁRIO',
            'DATA DE NASC.': 'DATA DE NASCIMENTO',
            'UNIDADE': 'UNIDADE DE ENTREGA',
        }
        df = df.rename(columns=MAPEAMENTO_COLUNAS)
        
        if 'DATA DE NASCIMENTO' in df.columns:
            df['DATA DE NASCIMENTO'] = pd.to_datetime(
                df['DATA DE NASCIMENTO'], errors='coerce'
            ).dt.strftime('%d/%m/%Y')
        
        if 'CPF' in df.columns:
            df['CPF'] = df['CPF'].astype(str)
            df['MATRÍCULA'] = df['CPF'].str.replace(r'[.\-]', '', regex=True)
        
        df['STATUS DO REGISTRO'] = ''
        df['TRILHA TR'] = 0
        
        COLUNAS_FINAIS = [
            'MATRÍCULA', 'CPF', 'NOME DO USUÁRIO', 'DATA DE NASCIMENTO',
            'DEPARTAMENTO', 'UNIDADE DE ENTREGA', 'STATUS DO REGISTRO',
            'TRILHA TR', 'TRILHA TA'
        ]
        
        colunas_existentes = [col for col in COLUNAS_FINAIS if col in df.columns]
        df_final = df[colunas_existentes].copy()
        
        df_final.to_excel(ARQUIVO_SAIDA, index=False)
        
        try:
            formatar_excel_valor(ARQUIVO_SAIDA)
        except Exception as e:
            print(f"Erro ao formatar Excel: {e}")
        
        print(f"Vale Alimentação gerado: {ARQUIVO_SAIDA}")
        
        return True
        
    except Exception as e:
        print(f"Erro no gerar_vale_alimentacao: {e}")
        messagebox.showerror("Erro", f"Erro no GERAR VA: {str(e)[:200]}")
        return False

# =========================================================
# FUNÇÃO 4: GERAR ADIANTAMENTO
# =========================================================

def gerar_adiantamento_func(nome_pasta_usuario="", status_callback=None):
    try:
        print("=" * 60)
        print(f"EXECUTANDO: GERAR ADIANTAMENTO")
        if nome_pasta_usuario:
            print(f"Nome da pasta: {nome_pasta_usuario}")
        print("=" * 60)
        
        PDF_FOLDER = ENTRADA_DIR / "folha_pagamento" / "adiantamento" / "pdf"
        EXCEL_FOLDER = ENTRADA_DIR / "folha_pagamento" / "adiantamento" / "excel"
        EXCEL_FOLDER.mkdir(parents=True, exist_ok=True)
        
        FUNC_FILE = ENTRADA_DIR / "dados_funcionarios" / "todos_funcionarios.xlsx"
        SAIDA_DIR_ADIANTAMENTO = SAIDA_DIR / "adiantamento"
        SAIDA_DIR_ADIANTAMENTO.mkdir(parents=True, exist_ok=True)
        
        if not PDF_FOLDER.exists():
            messagebox.showerror("Erro", f"Pasta não encontrada: {PDF_FOLDER}")
            return False
        
        pdf_files = list(PDF_FOLDER.glob("*.pdf"))
        if not pdf_files:
            messagebox.showerror("Erro", f"Nenhum PDF encontrado em: {PDF_FOLDER}")
            return False
        
        print(f"{len(pdf_files)} PDF(s) encontrado(s)")
        
        erros_pdf = []
        for pdf_file in pdf_files:
            print(f"\nProcessando: {pdf_file.name}")
            
            try:
                lines = extract_pdf_text_lines(pdf_file)
                rows = parse_text_lines_folha(lines)
                
                if not rows:
                    erros_pdf.append(f"PDF {pdf_file.name}: Nenhum dado extraído")
                    print(f"Nenhum dado encontrado")
                    continue
                
                df = pd.DataFrame(rows)
                colunas_importantes = ["Código", "Nome do empregado", "Líquido"]
                colunas_disponiveis = [c for c in colunas_importantes if c in df.columns]
                
                if len(colunas_disponiveis) < 2:
                    erros_pdf.append(f"PDF {pdf_file.name}: Dados insuficientes extraídos")
                    continue
                
                df = df[colunas_disponiveis]
                base_name = pdf_file.stem
                if " - " in base_name:
                    base_name = base_name.split(" - ")[-1]
                
                output_xlsx = EXCEL_FOLDER / f"{base_name}.xlsx"
                df.to_excel(output_xlsx, index=False)
                print(f"Excel intermediário salvo")
                
            except Exception as e:
                erro_msg = f"PDF {pdf_file.name}: Erro ao processar - {str(e)[:50]}"
                erros_pdf.append(erro_msg)
                print(f"Erro ao processar PDF: {str(e)[:100]}")
                continue
        
        if not FUNC_FILE.exists():
            messagebox.showerror("Erro", f"Base de funcionários não encontrada: {FUNC_FILE}")
            return False
        
        df_func = pd.read_excel(FUNC_FILE)
        df_func["NOME_KEY"] = df_func["NOME"].apply(remove_acentos)
        print(f"Base carregada: {len(df_func)} funcionários")
        
        if nome_pasta_usuario:
            nome_pasta = nome_pasta_usuario
        else:
            nome_pasta = "ADIANTAMENTO_" + time.strftime("%Y%m%d_%H%M%S")
        
        pasta_saida_final = SAIDA_DIR_ADIANTAMENTO / nome_pasta
        pasta_saida_final.mkdir(parents=True, exist_ok=True)
        print(f"Pasta de saída: {nome_pasta}")
        
        excel_files = list(EXCEL_FOLDER.glob("*.xlsx"))
        if not excel_files:
            messagebox.showerror("Erro", "Nenhum Excel intermediário gerado a partir dos PDFs")
            return False
        
        erros_excel = []
        arquivos_gerados = 0
        total_registros = 0
        
        for excel_file in excel_files:
            nome_filial = excel_file.stem
            print(f"\nProcessando: {nome_filial}")
            
            try:
                df_pdf = pd.read_excel(excel_file)
                df_pdf["NOME_KEY"] = df_pdf["Nome do empregado"].apply(remove_acentos)
                
                df_merge = pd.merge(
                    df_pdf,
                    df_func,
                    how="left",
                    on="NOME_KEY",
                    suffixes=("", "_FUNC")
                )
                
                for col in ["AGÊNCIA", "CONTA", "DÍGITO", "CPF"]:
                    if col in df_merge.columns:
                        df_merge[col] = df_merge[col].fillna("NÃO ENCONTRADO")
                    else:
                        df_merge[col] = "NÃO ENCONTRADO"
                
                df_final = pd.DataFrame({
                    "AGÊNCIA": df_merge.get("AGÊNCIA", "").astype(str),
                    "CONTA": df_merge.get("CONTA", "").astype(str),
                    "DÍGITO": df_merge.get("DÍGITO", "").astype(str),
                    "NOME": df_merge["Nome do empregado"],
                    "CPF": df_merge.get("CPF", "").astype(str),
                    "CÓDIGO": 9,
                    "VALOR": pd.to_numeric(df_merge.get("Líquido", 0), errors='coerce').fillna(0.0).round(2)
                })
                
                nome_arquivo = f"ADIANTAMENTO_{nome_filial}.xlsx"
                output_file = pasta_saida_final / nome_arquivo
                df_final.to_excel(output_file, index=False, header=False)
                
                formatar_excel_valor(output_file)
                print(f"Arquivo gerado: {nome_arquivo}")
                print(f"   Registros: {len(df_final)} | Total: R$ {df_final['VALOR'].sum():,.2f}")
                
                arquivos_gerados += 1
                total_registros += len(df_final)
                
            except Exception as e:
                erro_msg = f"Excel {nome_filial}: Erro ao processar - {str(e)[:50]}"
                erros_excel.append(erro_msg)
                print(f"Erro ao processar Excel: {str(e)[:100]}")
                continue
        
        try:
            for f in EXCEL_FOLDER.glob("*.xlsx"):
                f.unlink()
        except:
            pass
        
        print("\n" + "=" * 60)
        print("PROCESSO DE ADIANTAMENTO CONCLUÍDO!")
        print(f"Arquivos gerados: {arquivos_gerados}")
        print(f"Total de registros: {total_registros}")
        print(f"Arquivos salvos em: {pasta_saida_final}")
        
        erros_totais = erros_pdf + erros_excel
        if erros_totais:
            print(f"Erros encontrados: {len(erros_totais)}")
            for erro in erros_totais[:3]:
                print(f"  - {erro}")
            
            # Mostra aviso se houve erros
            erros_texto = "\n".join(erros_totais[:5])
            if len(erros_totais) > 5:
                erros_texto += f"\n\n... e mais {len(erros_totais) - 5} erro(s)"
            
            messagebox.showwarning(
                "Aviso - Erros no ADIANTAMENTO", 
                f"GERAR ADIANTAMENTO concluído com {len(erros_totais)} aviso(s).\n\n"
                f"Arquivos gerados: {arquivos_gerados}\n"
                f"Total de registros: {total_registros}\n\n"
                f"Erros encontrados:\n{erros_texto}"
            )
        
        print("=" * 60)
        
        return True
        
    except Exception as e:
        print(f"Erro no gerar_adiantamento: {e}")
        messagebox.showerror("Erro", f"Erro no GERAR ADIANTAMENTO: {str(e)[:200]}")
        return False

# =========================================================
# FUNÇÃO 5: GERAR FOLHA SALARIAL
# =========================================================

def gerar_folha_func(nome_pasta_usuario="", status_callback=None):
    try:
        print("=" * 60)
        print(f"EXECUTANDO: GERAR FOLHA SALARIAL")
        if nome_pasta_usuario:
            print(f"Nome da pasta: {nome_pasta_usuario}")
        print("=" * 60)
        
        PDF_FOLDER = ENTRADA_DIR / "folha_pagamento" / "salario" / "pdf"
        EXCEL_FOLDER = ENTRADA_DIR / "folha_pagamento" / "salario" / "excel"
        EXCEL_FOLDER.mkdir(parents=True, exist_ok=True)
        
        FUNC_FILE = ENTRADA_DIR / "dados_funcionarios" / "todos_funcionarios.xlsx"
        SAIDA_DIR_SALARIO = SAIDA_DIR / "salario"
        SAIDA_DIR_SALARIO.mkdir(parents=True, exist_ok=True)
        
        if not PDF_FOLDER.exists():
            messagebox.showerror("Erro", f"Pasta não encontrada: {PDF_FOLDER}")
            return False
        
        pdf_files = list(PDF_FOLDER.glob("*.pdf"))
        if not pdf_files:
            messagebox.showerror("Erro", f"Nenhum PDF encontrado em: {PDF_FOLDER}")
            return False
        
        print(f"{len(pdf_files)} PDF(s) encontrado(s)")
        
        erros_pdf = []
        for pdf_file in pdf_files:
            print(f"\nProcessando: {pdf_file.name}")
            
            try:
                lines = extract_pdf_text_lines(pdf_file)
                rows = parse_text_lines_folha(lines)
                
                if not rows:
                    erros_pdf.append(f"PDF {pdf_file.name}: Nenhum dado extraído")
                    print(f"Nenhum dado encontrado")
                    continue
                
                df = pd.DataFrame(rows)
                colunas_importantes = ["Código", "Nome do empregado", "Líquido"]
                colunas_disponiveis = [c for c in colunas_importantes if c in df.columns]
                
                if len(colunas_disponiveis) < 2:
                    erros_pdf.append(f"PDF {pdf_file.name}: Dados insuficientes extraídos")
                    continue
                
                df = df[colunas_disponiveis]
                base_name = pdf_file.stem
                if " - " in base_name:
                    base_name = base_name.split(" - ")[-1]
                
                output_xlsx = EXCEL_FOLDER / f"{base_name}.xlsx"
                df.to_excel(output_xlsx, index=False)
                print(f"Excel intermediário salvo")
                
            except Exception as e:
                erro_msg = f"PDF {pdf_file.name}: Erro ao processar - {str(e)[:50]}"
                erros_pdf.append(erro_msg)
                print(f"Erro ao processar PDF: {str(e)[:100]}")
                continue
        
        if not FUNC_FILE.exists():
            messagebox.showerror("Erro", f"Base de funcionários não encontrada: {FUNC_FILE}")
            return False
        
        df_func = pd.read_excel(FUNC_FILE)
        df_func["NOME_KEY"] = df_func["NOME"].apply(remove_acentos)
        print(f"Base carregada: {len(df_func)} funcionários")
        
        if nome_pasta_usuario:
            nome_pasta = nome_pasta_usuario
        else:
            nome_pasta = "SALARIO_" + time.strftime("%Y%m%d_%H%M%S")
        
        pasta_saida_final = SAIDA_DIR_SALARIO / nome_pasta
        pasta_saida_final.mkdir(parents=True, exist_ok=True)
        print(f"Pasta de saída: {nome_pasta}")
        
        excel_files = list(EXCEL_FOLDER.glob("*.xlsx"))
        if not excel_files:
            messagebox.showerror("Erro", "Nenhum Excel intermediário gerado a partir dos PDFs")
            return False
        
        erros_excel = []
        arquivos_gerados = 0
        total_registros = 0
        
        for excel_file in excel_files:
            nome_filial = excel_file.stem
            print(f"\nProcessando: {nome_filial}")
            
            try:
                df_pdf = pd.read_excel(excel_file)
                df_pdf["NOME_KEY"] = df_pdf["Nome do empregado"].apply(remove_acentos)
                
                df_merge = pd.merge(
                    df_pdf,
                    df_func,
                    how="left",
                    on="NOME_KEY",
                    suffixes=("", "_FUNC")
                )
                
                for col in ["AGÊNCIA", "CONTA", "DÍGITO", "CPF"]:
                    if col in df_merge.columns:
                        df_merge[col] = df_merge[col].fillna("NÃO ENCONTRADO")
                    else:
                        df_merge[col] = "NÃO ENCONTRADO"
                
                df_final = pd.DataFrame({
                    "AGÊNCIA": df_merge.get("AGÊNCIA", "").astype(str),
                    "CONTA": df_merge.get("CONTA", "").astype(str),
                    "DÍGITO": df_merge.get("DÍGITO", "").astype(str),
                    "NOME": df_merge["Nome do empregado"],
                    "CPF": df_merge.get("CPF", "").astype(str),
                    "CÓDIGO": 1,
                    "VALOR": pd.to_numeric(df_merge.get("Líquido", 0), errors='coerce').fillna(0.0).round(2)
                })
                
                nome_arquivo = f"SALARIO_{nome_filial}.xlsx"
                output_file = pasta_saida_final / nome_arquivo
                df_final.to_excel(output_file, index=False, header=False)
                
                formatar_excel_valor(output_file)
                print(f"Arquivo gerado: {nome_arquivo}")
                print(f"   Registros: {len(df_final)} | Total: R$ {df_final['VALOR'].sum():,.2f}")
                
                arquivos_gerados += 1
                total_registros += len(df_final)
                
            except Exception as e:
                erro_msg = f"Excel {nome_filial}: Erro ao processar - {str(e)[:50]}"
                erros_excel.append(erro_msg)
                print(f"Erro ao processar Excel: {str(e)[:100]}")
                continue
        
        try:
            for f in EXCEL_FOLDER.glob("*.xlsx"):
                f.unlink()
        except:
            pass
        
        print("\n" + "=" * 60)
        print("PROCESSO DE FOLHA SALARIAL CONCLUÍDO!")
        print(f"Arquivos gerados: {arquivos_gerados}")
        print(f"Total de registros: {total_registros}")
        print(f"Arquivos salvos em: {pasta_saida_final}")
        
        erros_totais = erros_pdf + erros_excel
        if erros_totais:
            print(f"Erros encontrados: {len(erros_totais)}")
            for erro in erros_totais[:3]:
                print(f"  - {erro}")
            
            # Mostra aviso se houve erros
            erros_texto = "\n".join(erros_totais[:5])
            if len(erros_totais) > 5:
                erros_texto += f"\n\n... e mais {len(erros_totais) - 5} erro(s)"
            
            messagebox.showwarning(
                "Aviso - Erros na FOLHA SALARIAL", 
                f"GERAR FOLHA SALARIAL concluído com {len(erros_totais)} aviso(s).\n\n"
                f"Arquivos gerados: {arquivos_gerados}\n"
                f"Total de registros: {total_registros}\n\n"
                f"Erros encontrados:\n{erros_texto}"
            )
        
        print("=" * 60)
        
        return True
        
    except Exception as e:
        print(f"Erro no gerar_folha_salarial: {e}")
        messagebox.showerror("Erro", f"Erro no GERAR FOLHA SALARIAL: {str(e)[:200]}")
        return False

# =========================================================
# INTERFACE GRÁFICA
# =========================================================

# =========================================================
# INTERFACE GRÁFICA
# =========================================================

window = tk.Tk()
window.title("PROJETO RH - Sistema de Automação")
window.geometry("650x700")
window.resizable(True, True)

CORES = {
    'azul_principal': '#3498db',
    'azul_escuro': '#2980b9',
    'verde_sucesso': '#27ae60',
    'cinza_claro': '#f8f9fa',
    'cinza_medio': '#ecf0f1',
    'cinza_borda': '#bdc3c7',
    'cinza_texto': '#7f8c8d',
    'branco': '#ffffff',
    'vermelho': '#e74c3c',
    'texto_escuro': '#2c3e50'
}
window.configure(bg=CORES['cinza_claro'])

style = ttk.Style()
style.theme_use('clam')
style.configure('TLabel', font=('Segoe UI', 10), background=CORES['cinza_claro'])
style.configure('TFrame', background=CORES['cinza_claro'])
style.configure('TLabelframe', background=CORES['cinza_claro'], relief='solid', borderwidth=1)
style.configure('TLabelframe.Label', font=('Segoe UI', 10, 'bold'), foreground=CORES['texto_escuro'])
style.configure('TButton', font=('Segoe UI', 10))
style.configure('TCheckbutton', font=('Segoe UI', 10), background=CORES['cinza_claro'])
style.configure('Title.TLabel', font=('Segoe UI', 18, 'bold'), foreground=CORES['texto_escuro'], background=CORES['cinza_claro'])
style.configure('Subtitle.TLabel', font=('Segoe UI', 10), foreground=CORES['azul_principal'], background=CORES['cinza_claro'])
style.configure('Example.TLabel', font=('Segoe UI', 9), foreground=CORES['cinza_texto'], background=CORES['cinza_claro'])
style.configure('Primary.TButton', font=('Segoe UI', 11, 'bold'), background=CORES['azul_principal'], foreground=CORES['branco'], borderwidth=0, padding=10)
style.configure('Secondary.TButton', font=('Segoe UI', 10), background=CORES['cinza_medio'], foreground=CORES['texto_escuro'], borderwidth=1, bordercolor=CORES['cinza_borda'], padding=8)
style.configure('Status.TFrame', background=CORES['branco'], relief='solid', borderwidth=1)
style.configure('Status.TLabel', font=('Segoe UI', 10), background=CORES['branco'])
style.configure('Footer.TLabel', font=('Segoe UI', 8), foreground=CORES['cinza_texto'], background=CORES['cinza_claro'])

main_frame = ttk.Frame(window, padding="15")
main_frame.pack(expand=True, fill='both')

# Variável para o subtítulo dinâmico com truncamento
subtitle_var = tk.StringVar()
subtitle_var.set("Sistema pronto para executar")

label_title = ttk.Label(main_frame, text="PROJETO RH - Sistema de Automação", style='Title.TLabel')
label_title.grid(row=0, column=0, columnspan=2, pady=(0, 5))

# Label do subtítulo COM WIDTH FIXO para truncamento
label_subtitle = ttk.Label(
    main_frame, 
    textvariable=subtitle_var, 
    style='Subtitle.TLabel',
    width=80,  # Largura fixa para truncamento
    anchor='center'  # Centralizar o texto
)
label_subtitle.grid(row=1, column=0, columnspan=2, pady=(0, 20))

frame_opcoes = ttk.LabelFrame(main_frame, text="Selecione os processos:", padding="10")
frame_opcoes.grid(row=2, column=0, columnspan=2, pady=(0, 20), sticky="ew")

var_vt = tk.BooleanVar()
var_va = tk.BooleanVar()
var_adiantamento = tk.BooleanVar()
var_salario = tk.BooleanVar()

cb_vt = ttk.Checkbutton(frame_opcoes, text="GERAR VALE TRANSPORTE (VT)", variable=var_vt)
cb_va = ttk.Checkbutton(frame_opcoes, text="GERAR VALE ALIMENTAÇÃO (VA)", variable=var_va)
cb_adiantamento = ttk.Checkbutton(frame_opcoes, text="GERAR ADIANTAMENTO", variable=var_adiantamento)
cb_salario = ttk.Checkbutton(frame_opcoes, text="GERAR FOLHA SALARIAL", variable=var_salario)

cb_vt.grid(row=0, column=0, sticky="w", pady=8, padx=5)
cb_va.grid(row=1, column=0, sticky="w", pady=8, padx=5)
cb_adiantamento.grid(row=2, column=0, sticky="w", pady=8, padx=5)
cb_salario.grid(row=3, column=0, sticky="w", pady=8, padx=5)

frame_pastas = ttk.LabelFrame(main_frame, text="Nomes das pastas de saída:", padding="10")
frame_pastas.grid(row=3, column=0, columnspan=2, pady=(0, 20), sticky="ew")
frame_pastas.columnconfigure(1, weight=1)

label_adiantamento = ttk.Label(frame_pastas, text="Nome da pasta para ADIANTAMENTO:", font=('Segoe UI', 10))
label_adiantamento.grid(row=0, column=0, sticky="w", pady=(5, 2))

entry_adiantamento = ttk.Entry(frame_pastas, width=45, font=('Segoe UI', 10))
entry_adiantamento.grid(row=0, column=1, padx=(15, 0), pady=(5, 2), sticky="ew")
entry_adiantamento.insert(0, "ADIANTAMENTO_")

label_exemplo_adi = ttk.Label(frame_pastas, text="Ex: ADIANTAMENTO_JANEIRO_2024", style='Example.TLabel')
label_exemplo_adi.grid(row=1, column=1, sticky="w", padx=(15, 0), pady=(0, 15))

label_salario = ttk.Label(frame_pastas, text="Nome da pasta para SALÁRIO:", font=('Segoe UI', 10))
label_salario.grid(row=2, column=0, sticky="w", pady=(5, 2))

entry_salario = ttk.Entry(frame_pastas, width=45, font=('Segoe UI', 10))
entry_salario.grid(row=2, column=1, padx=(15, 0), pady=(5, 2), sticky="ew")
entry_salario.insert(0, "SALARIO_")

label_exemplo_sal = ttk.Label(frame_pastas, text="Ex: SALARIO_JANEIRO_2024", style='Example.TLabel')
label_exemplo_sal.grid(row=3, column=1, sticky="w", padx=(15, 0), pady=(0, 10))

frame_botoes_principal = ttk.Frame(main_frame)
frame_botoes_principal.grid(row=4, column=0, columnspan=2, pady=20)

def executar_selecoes():
    global nome_pasta_adiantamento, nome_pasta_salario
    
    selecionados = []
    parametros = {}
    
    if var_vt.get():
        selecionados.append(("VT", "GERAR VALE TRANSPORTE"))
    
    if var_va.get():
        selecionados.append(("VA", "GERAR VALE ALIMENTAÇÃO"))
    
    if var_adiantamento.get():
        nome_pasta = entry_adiantamento.get().strip()
        if not nome_pasta:
            messagebox.showwarning("Atenção", "Informe o nome da pasta para o ADIANTAMENTO")
            return
        nome_pasta_adiantamento = nome_pasta
        selecionados.append(("ADIANTAMENTO", "GERAR ADIANTAMENTO"))
        parametros["ADIANTAMENTO"] = nome_pasta
    
    if var_salario.get():
        nome_pasta = entry_salario.get().strip()
        if not nome_pasta:
            messagebox.showwarning("Atenção", "Informe o nome da pasta para o SALÁRIO")
            return
        nome_pasta_salario = nome_pasta
        selecionados.append(("SALARIO", "GERAR FOLHA SALARIAL"))
        parametros["SALARIO"] = nome_pasta
    
    if not selecionados:
        messagebox.showinfo("Info", "Selecione pelo menos uma opção")
        return
    
    executados_com_sucesso = []
    
    for script, desc in selecionados:
        # Limpa o status anterior ANTES de mostrar o novo
        status_text.set(f"{desc} sendo executado...")
        subtitle_var.set(f"{desc} sendo executado...")
        window.update_idletasks()
        window.update()  # Força atualização imediata
        
        sucesso = False
        if script == "VT":
            sucesso = gerar_vt_func()
        elif script == "VA":
            sucesso = gerar_va_func()
        elif script == "ADIANTAMENTO":
            sucesso = gerar_adiantamento_func(parametros["ADIANTAMENTO"])
        elif script == "SALARIO":
            sucesso = gerar_folha_func(parametros["SALARIO"])
        
        if sucesso:
            executados_com_sucesso.append(desc)
            # Limpa e mostra novo status
            status_text.set(f"{desc} concluído com sucesso!")
            subtitle_var.set(f"{desc} concluído com sucesso!")
            window.update_idletasks()
            window.update()
            time.sleep(0.5)  # Pequena pausa para mostrar a mensagem
        else:
            status_text.set(f"Erro ao executar {desc}")
            subtitle_var.set(f"Erro ao executar {desc}")
            window.update_idletasks()
            window.update()
            time.sleep(1)  # Pausa maior para mostrar erro
    
    # Mostrar resumo final com truncamento se necessário
    if executados_com_sucesso:
        processos_texto = ', '.join(executados_com_sucesso)
        
        # Função para truncar texto se for muito longo
        def truncar_texto(texto, max_caracteres=60):
            if len(texto) <= max_caracteres:
                return texto
            return texto[:max_caracteres - 3] + "..."
        
        # Verifica se precisa truncar
        if len(processos_texto) > 60:
            processos_texto = truncar_texto(processos_texto)
        
        status_text.set(f"Processos finalizados: {processos_texto}")
        subtitle_var.set(f"Processos finalizados: {processos_texto}")
        
        # Limpa os campos de entrada se foram usados
        if var_adiantamento.get():
            entry_adiantamento.delete(0, tk.END)
            entry_adiantamento.insert(0, "ADIANTAMENTO_")
        if var_salario.get():
            entry_salario.delete(0, tk.END)
            entry_salario.insert(0, "SALARIO_")
    else:
        status_text.set("Nenhum processo executado com sucesso")
        subtitle_var.set("Nenhum processo executado com sucesso")

btn_executar = ttk.Button(frame_botoes_principal, text="EXECUTAR", command=executar_selecoes, style='Primary.TButton', width=25)
btn_executar.grid(row=0, column=0, padx=5)

frame_pastas_botoes = ttk.Frame(main_frame)
frame_pastas_botoes.grid(row=5, column=0, columnspan=2, pady=10)

def abrir_pasta_entrada():
    try:
        if sys.platform == "win32":
            os.startfile(ENTRADA_DIR)
        elif sys.platform == "darwin":
            subprocess.run(["open", ENTRADA_DIR])
        else:
            subprocess.run(["xdg-open", ENTRADA_DIR])
        status_text.set(f"Pasta aberta: {ENTRADA_DIR}")
        subtitle_var.set(f"Pasta aberta: {ENTRADA_DIR}")
    except Exception as e:
        messagebox.showerror("Erro", f"Não foi possível abrir a pasta:\n{e}")

def abrir_pasta_saida():
    try:
        if sys.platform == "win32":
            os.startfile(SAIDA_DIR)
        elif sys.platform == "darwin":
            subprocess.run(["open", SAIDA_DIR])
        else:
            subprocess.run(["xdg-open", SAIDA_DIR])
        status_text.set(f"Pasta aberta: {SAIDA_DIR}")
        subtitle_var.set(f"Pasta aberta: {SAIDA_DIR}")
    except Exception as e:
        messagebox.showerror("Erro", f"Não foi possível abrir a pasta:\n{e}")

btn_abrir_entrada = ttk.Button(frame_pastas_botoes, text="ABRIR PASTA DE ENTRADA", command=abrir_pasta_entrada, style='Secondary.TButton', width=25)
btn_abrir_entrada.grid(row=0, column=0, padx=10, pady=5)

btn_abrir_saida = ttk.Button(frame_pastas_botoes, text="ABRIR PASTA DE SAÍDA", command=abrir_pasta_saida, style='Secondary.TButton', width=25)
btn_abrir_saida.grid(row=0, column=1, padx=10, pady=5)

status_text = tk.StringVar()
status_text.set("Inicializando sistema...")

# Adicionar um status label fixo (opcional, se quiser outro local para status)

status_label = ttk.Label(
    textvariable=status_text, 
    style='Status.TLabel',
    anchor='center',
    padding=5,
    width=80  # Largura fixa também para truncamento
)
status_label.pack(fill='both', expand=True)

footer_label = ttk.Label(main_frame, text="Sistema de Automação RH v1.0 | Status atualizado em tempo real", style='Footer.TLabel')
footer_label.grid(row=7, column=0, columnspan=2, pady=(20, 0))

def criar_pastas_necessarias():
    pastas = [
        ENTRADA_DIR / "dados_funcionarios",
        ENTRADA_DIR / "dados_vt_va",
        ENTRADA_DIR / "folha_pagamento" / "adiantamento" / "pdf",
        ENTRADA_DIR / "folha_pagamento" / "adiantamento" / "excel",
        ENTRADA_DIR / "folha_pagamento" / "salario" / "pdf",
        ENTRADA_DIR / "folha_pagamento" / "salario" / "excel",
        SAIDA_DIR / "adiantamento",
        SAIDA_DIR / "salario",
        SAIDA_DIR / "vale_alimentacao",
        SAIDA_DIR / "vt_por_filial"
    ]
    
    for pasta in pastas:
        pasta.mkdir(parents=True, exist_ok=True)

def iniciar_sistema():
    status_text.set("Inicializando sistema...")
    subtitle_var.set("Inicializando sistema...")
    window.update_idletasks()
    
    criar_pastas_necessarias()
    
    status_text.set("Executando JUNTAR EXCEL...")
    subtitle_var.set("Executando JUNTAR EXCEL...")
    window.update_idletasks()
    window.update()  # Força atualização imediata
    
    if juntar_excel_func():
        subtitle_var.set("Sistema pronto. Selecione os processos abaixo.")
    else:
        status_text.set("Inicialização com problemas. Verifique os arquivos.")
        subtitle_var.set("Problemas na inicialização. Verifique os arquivos.")

def centralizar_e_iniciar():
    window.update_idletasks()
    width = window.winfo_width()
    height = window.winfo_height()
    screen_width = window.winfo_screenwidth()
    screen_height = window.winfo_screenheight()
    x = (screen_width // 2) - (width // 2)
    y = (screen_height // 2) - (height // 2) - 40
    window.geometry(f"{width}x{height}+{x}+{y}")
    iniciar_sistema()

window.after(200, centralizar_e_iniciar)
window.mainloop() 