import re 
import time
import os
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from bs4 import BeautifulSoup


chrome_driver_path = r"C:\Users\chromedriver.exe"  

if not os.path.exists(chrome_driver_path):
    raise FileNotFoundError(f"ChromeDriver não encontrado no caminho: {chrome_driver_path}")

options = webdriver.ChromeOptions()
options.add_argument("--start-maximized")
options.add_argument("--disable-extensions")

service = Service(chrome_driver_path)
driver = webdriver.Chrome(service=service, options=options)

driver.get('https://scr.bcb.gov.br/scr/painelgestao')

input("Efetuar login manualmente, e após isso, pressionar enter...")

df_cnpjs = pd.read_excel(r'C:\data_fidc\cnpjs.xlsx')

periodos = ["04/2026" ]

output_path = r'C:\data\status_fidc_042026.xlsx'

with pd.ExcelWriter(output_path, engine='xlsxwriter') as writer:
    
    for periodo in periodos:
        print(f"Consultando período: {periodo}")

        df_resultados = df_cnpjs.copy()
        df_resultados['Situação'] = ''
        df_resultados['Data e Hora'] = ''
        df_resultados['Último Envio'] = ''

        for index, row in df_cnpjs.iterrows():
            cnpj = str(row.iloc[0])
            print(f"Consultando CNPJ: {cnpj} para o período {periodo}")

            try:
                instituicao_select = WebDriverWait(driver, 30).until(
                    EC.presence_of_element_located((By.ID, "instituicao"))
                )

                found = False
                for option in instituicao_select.find_elements(By.TAG_NAME, 'option'):
                    if cnpj in option.text:
                        option.click()
                        found = True
                        break

                if not found:
                    print(f"CNPJ {cnpj} não encontrado na lista de opções.")
                    df_resultados.at[index, 'Situação'] = 'CNPJ não encontrado'
                    continue

                WebDriverWait(driver, 10).until(EC.element_to_be_clickable((By.ID, "inicio"))).send_keys(periodo)
                WebDriverWait(driver, 10).until(EC.element_to_be_clickable((By.ID, "fim"))).send_keys(periodo)

                consulta_button = WebDriverWait(driver, 20).until(
                    EC.element_to_be_clickable((By.XPATH, "//input[@value='Consultar']"))
                )

                try:
                    consulta_button.click()
                except Exception:
                    driver.execute_script("arguments[0].click();", consulta_button)

                time.sleep(5)

                # Capturar o HTML da página
                page_source = driver.page_source
                soup = BeautifulSoup(page_source, 'html.parser')

                # Expandir árvore de resultados
                try:
                    plus_buttons = driver.find_elements(By.CLASS_NAME, 'plus')
                    for button in plus_buttons:
                        button.click()
                        time.sleep(1)
                except Exception as e:
                    print(f"Erro ao expandir a árvore: {str(e)}")

                page_source = driver.page_source
                soup = BeautifulSoup(page_source, 'html.parser')

                # Buscar status do documento no bacen
                resultado = soup.find('span', text=re.compile('Documento Esperado|Documento Aceito|Documento Rejeitado|Documento Dispensado|Documento em Processamento'))

                if resultado:
                    resultado_text = resultado.text.strip()

                    data_hora_tag = resultado.find_next('span', class_='c_')
                    data_hora_text = data_hora_tag.text.strip() if data_hora_tag else 'Data e hora não encontrada'

                    ultima_remessa_numero = 0
                    ultima_remessa_texto = 'Último envio não encontrado'

                    for remessa in soup.find_all('span', text=re.compile(r'Documento Aceito Provisoriamente \(Remessa (\d+)\)')):
                        match = re.search(r'Remessa (\d+)', remessa.text)
                        if match:
                            numero_remessa = int(match.group(1))
                            if numero_remessa > ultima_remessa_numero:
                                ultima_remessa_numero = numero_remessa
                                ultima_remessa_texto = f'Documento Aceito Provisoriamente (Remessa {numero_remessa})'

                    df_resultados.at[index, 'Situação'] = resultado_text
                    df_resultados.at[index, 'Data e Hora'] = data_hora_text
                    df_resultados.at[index, 'Último Envio'] = ultima_remessa_texto
                    print(f"Resultado para CNPJ {cnpj}: {resultado_text}, Data e Hora: {data_hora_text}, Último Envio: {ultima_remessa_texto}")
                else:
                    df_resultados.at[index, 'Situação'] = 'Resultado não encontrado corretamente.'

            except Exception as e:
                print(f"Erro ao consultar o CNPJ {cnpj}: {str(e)}")
                df_resultados.at[index, 'Situação'] = 'Erro na consulta'
                driver.save_screenshot(f"erro_{index}.png")

        df_resultados.to_excel(writer, sheet_name=periodo.replace('/', ''), index=False)
        
    

print("Consultas concluídas e resultados salvos.")
driver.quit()
