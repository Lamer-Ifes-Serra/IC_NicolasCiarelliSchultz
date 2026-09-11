import os
import glob
import tkinter as tk
from tkinter import filedialog
import pandas as pd

def escolher_pastas():
    root = tk.Tk()
    root.withdraw()
    root.attributes('-topmost', True)

    print("Selecione a PASTA DE ENTRADA onde estão os arquivos .txt...")
    pasta_entrada = filedialog.askdirectory(title="Selecione a Pasta de Entrada")
    
    if not pasta_entrada:
        print("Operação cancelada.")
        return None, None

    print("Selecione a PASTA DE SAÍDA onde a planilha será salva...")
    pasta_saida = filedialog.askdirectory(title="Selecione a Pasta de Saída")
    
    return pasta_entrada, pasta_saida

def verificar_quantidade_virgulas(arquivos):
    """Verifica se algum arquivo possui quantidade de vírgulas diferente do esperado (padrão 59)."""
    print("\n--- 1. VERIFICAÇÃO DE VÍRGULAS NOS ARQUIVOS TXT ---")
    for caminho_arquivo in arquivos:
        nome_arquivo = os.path.basename(caminho_arquivo)
        with open(caminho_arquivo, 'r', encoding='utf-8', errors='ignore') as f:
            conteudo = "".join(linha.strip() for linha in f)
            qtd_virgulas = conteudo.count(',')
            
            if qtd_virgulas < 59:
                print(f"ATENÇÃO: O arquivo '{nome_arquivo}' possui MENOS de 59 vírgulas! (Total: {qtd_virgulas})")
            elif qtd_virgulas > 59:
                print(f"ℹ️ AVISO: O arquivo '{nome_arquivo}' possui MAIS de 59 vírgulas! (Total: {qtd_virgulas})")
    print("---------------------------------------------------\n")

def verificar_erros_sensores(arquivos):
    """Verifica a presença da flag '////' em qualquer coluna dos arquivos .txt."""
    print("--- 2. VERIFICAÇÃO DE FALHAS DE SENSORES ('////') ---")
    erros_encontrados = 0

    for caminho_arquivo in arquivos:
        nome_arquivo = os.path.basename(caminho_arquivo)
        with open(caminho_arquivo, 'r', encoding='utf-8', errors='ignore') as f:
            conteudo = f.read().replace('\n', '').replace('\r', '')
            partes = [p.strip() for p in conteudo.split(',')]
            
            for idx, valor in enumerate(partes, start=1):
                if valor.startswith('//'):
                    print(f"⚠️ Flag de erro encontrada! Arquivo: '{nome_arquivo}' | Coluna: {idx} | Valor: '{valor}'")
                    erros_encontrados += 1

    if erros_encontrados == 0:
        print("Nenhum erro '////' foi encontrado nos arquivos.")
    else:
        print(f"Total de falhas '////' detectadas: {erros_encontrados}")
    print("----------------------------------------------------\n")

def verificar_planilha_gerada(caminho_excel, colunas_esperadas):
    """
    Lê a planilha gerada e valida:
    1. Se os nomes das colunas estão corretos.
    2. Se existem colunas 100% vazias.
    3. Se o intervalo entre registros na coluna 'UTC-3' é de 15 minutos (com tolerância de ±5s).
    """
    print("\n--- 3. AUDITORIA DA PLANILHA EXCEL GERADA ---")
    if not os.path.exists(caminho_excel):
        print(f"Erro: O arquivo '{caminho_excel}' não foi encontrado.")
        return

    df = pd.read_excel(caminho_excel, sheet_name="Dados Meteorológicos")

    # A. Verificação dos Nomes das Colunas
    colunas_atuais = list(df.columns)
    if colunas_atuais == colunas_esperadas:
        print("✅ Estrutura e nomes de colunas: CORRETOS.")
    else:
        print("⚠️ DIVERGÊNCIA NAS COLUNAS DETECTADA:")
        colunas_faltantes = set(colunas_esperadas) - set(colunas_atuais)
        if colunas_faltantes:
            print(f"   -> Colunas ausentes: {colunas_faltantes}")

    # B. Verificação de Colunas Totalmente Vazias
    colunas_vazias = [col for col in df.columns if df[col].isnull().all()]
    if colunas_vazias:
        print(f"⚠️ COLUNAS TOTALMENTE VAZIAS ENCONTRADAS ({len(colunas_vazias)}):")
        for col in colunas_vazias:
            print(f"   -> Coluna: '{col}'")
    else:
        print("✅ Nenhuma coluna ficou 100% vazia.")

    # C. Verificação dos Intervalos de Tempo (15 min com tolerância de ±5s)
    if "UTC-3" in df.columns:
        df['dt_utc3'] = pd.to_datetime(df['UTC-3'], format='%d/%m/%Y %H:%M:%S', errors='coerce')
        df_valid = df.dropna(subset=['dt_utc3']).sort_values('dt_utc3')

        if len(df_valid) > 1:
            diferencas_segundos = df_valid['dt_utc3'].diff().dt.total_seconds()
            
            # Limites aceitáveis: 15 minutos (900s) ± 5 segundos -> [895s, 905s]
            min_tolerado = (15 * 60) - 5  # 895 segundos
            max_tolerado = (15 * 60) + 5  # 905 segundos
            
            # Filtra registros onde a diferença foge da janela permitida
            anomalias = df_valid[(diferencas_segundos < min_tolerado) | (diferencas_segundos > max_tolerado)]
            
            # Ignora o primeiro elemento (que tem diff NaN)
            anomalias = anomalias.iloc[1:] if len(anomalias) > 0 and pd.isna(diferencas_segundos.iloc[0]) else anomalias

            if len(anomalias) == 0:
                print("✅ Intervalo temporal: Todos os registros estão espaçados em 15 minutos (dentro da margem de ±5s).")
            else:
                print(f"⚠️ ANOMALIAS TEMPORAIS ENCONTRADAS ({len(anomalias)} ocorrências fora da tolerância):")
                for idx, row in anomalias.head(10).iterrows():
                    segundos_decorridos = diferencas_segundos[idx]
                    minutos = int(segundos_decorridos // 60)
                    segundos = int(segundos_decorridos % 60)
                    print(f"   -> Linha Excel {idx + 2}: Data/Hora {row['UTC-3']} (Diferença de {minutos}m {segundos}s em relação ao registro anterior)")
                if len(anomalias) > 10:
                    print(f"   ... e mais {len(anomalias) - 10} desalinhamentos temporais.")
        else:
            print("⚠️ Registros insuficientes para validar intervalos de tempo na coluna UTC-3.")
    else:
        print("❌ Coluna 'UTC-3' não encontrada para checagem temporal.")

    print("-----------------------------------------------------\n")

def processar_arquivos_meteorologicos():
    pasta_entrada, pasta_saida = escolher_pastas()
    if not pasta_entrada or not pasta_saida:
        return
        
    arquivos = glob.glob(os.path.join(pasta_entrada, "*.txt"))

    if not arquivos:
        print("Nenhum arquivo .txt encontrado na pasta de entrada.")
        return

    # 1 e 2. Executa as checagens prévias nos arquivos de texto
    verificar_quantidade_virgulas(arquivos)
    verificar_erros_sensores(arquivos)

    colunas_finais = [
        "local", "freq", "UTC", "UTC-3", "Temp int", "Pressao inst", "Pressao med", "Pressao max", "Pressao min",
        "Temperatura inst", "Temperatura med", "Temperatura max", "Temperatura min", 
        "Umidade Relativa inst", "Umidade Relativa med", "Umidade Relativa max", "Umidade Relativa min",
        "Radiação solar global inst LPPYRA02", "Radiação solar global med LPPYRA02", "Radiação solar global max LPPYRA02", "Radiação solar global min LPPYRA02",
        "Radiação solar global inst LPNET14", "Radiação solar global med LPNET14", "Radiação solar global max LPNET14", "Radiação solar global min LPNET14",
        "Radiação solar refletida inst", "Radiação solar refletida med", "Radiação solar refletida max", "Radiação solar refletida min",
        "Radiação IV inst", "Radiação IV med", "Radiação IV max", "Radiação IV min",
        "Radiação spf inst", "Radiação spf med", "Radiação spf max", "Radiação spf min",
        "Radiação solar líquida inst", "Radiação solar líquida med", "Radiação solar líquida max", "Radiação solar líquida min",
        "Temperatura inst LPNET14 (NTC)", "Temperatura med LPNET14 (NTC)", "Temperatura max LPNET14 (NTC)", "Temperatura min LPNET14 (NTC)",
        "Direção vento med", "Direção vento max", "Direção vento min",
        "Velocidade vento med", "Velocidade vento max", "Velocidade vento min",
        "Temp solo inst", "Temp solo med", "Temp solo max", "Temp solo min",
        "Umid solo inst", "Umid solo med", "Umid solo max", "Umid solo min",
        "Precipitação"
    ]

    linhas_planilha = []

    for caminho_arquivo in arquivos:
        with open(caminho_arquivo, 'r', encoding='utf-8', errors='ignore') as f:
            conteudo_completo = f.read().replace('\n', '').replace('\r', '')
            
            # Preserva os campos vazios mantendo as vírgulas consecutivas
            partes = [p.strip() for p in conteudo_completo.split(',')]
            
            if len(partes) < 4:
                continue
            
            local = partes[0]
            freq = partes[1]
            data_utc = partes[2]
            hora_utc = partes[3]
            
            utc_combinado = f"{data_utc} {hora_utc}"
            
            try:
                dt_utc = pd.to_datetime(utc_combinado, errors='coerce')
                if pd.notnull(dt_utc):
                    dt_utc_3 = dt_utc - pd.Timedelta(hours=3)
                    utc_3_combinado = dt_utc_3.strftime('%d/%m/%Y %H:%M:%S')
                    utc_combinado = dt_utc.strftime('%d/%m/%Y %H:%M:%S')
                else:
                    utc_3_combinado = ""
            except Exception:
                utc_3_combinado = ""
            
            resto_dados = partes[4:]
            linha_processada = [local, freq, utc_combinado, utc_3_combinado] + resto_dados
            
            # Substitui '////' ou campos vazios por None
            linha_processada = [
                None if (str(item).startswith('//') or item == "") else item 
                for item in linha_processada
            ]
            
            if len(linha_processada) < len(colunas_finais):
                linha_processada += [None] * (len(colunas_finais) - len(linha_processada))
            else:
                linha_processada = linha_processada[:len(colunas_finais)]
                
            linhas_planilha.append(linha_processada)

    if not linhas_planilha:
        print("Nenhum dado pôde ser extraído.")
        return

    df_consolidado = pd.DataFrame(linhas_planilha, columns=colunas_finais)
    
    colunas_ignorar = ["local", "freq", "UTC", "UTC-3"]
    for col in df_consolidado.columns:
        if col not in colunas_ignorar:
            df_consolidado[col] = pd.to_numeric(df_consolidado[col], errors='coerce')

    caminho_salvamento = os.path.join(pasta_saida, "PLANILHA_CONSOLIDADA_METEOROLOGICA.xlsx")
    
    print("Salvando arquivo Excel final...")
    with pd.ExcelWriter(caminho_salvamento, engine='openpyxl') as writer:
        df_consolidado.to_excel(writer, sheet_name="Dados Meteorológicos", index=False)
        
        worksheet = writer.sheets["Dados Meteorológicos"]
        for col in worksheet.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            col_letter = col[0].column_letter
            worksheet.column_dimensions[col_letter].width = max(max_len + 3, 11)

    print(f"\nConcluído com sucesso! Planilha gerada em:\n-> {caminho_salvamento}")

    # 3. Auditoria automática da planilha gerada
    verificar_planilha_gerada(caminho_salvamento, colunas_finais)

if __name__ == "__main__":
    processar_arquivos_meteorologicos()