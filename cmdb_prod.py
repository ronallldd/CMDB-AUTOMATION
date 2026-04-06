import pandas as pd
from playwright.async_api import async_playwright
import asyncio
import keyboard
import time
import validators
import openpyxli

start_time = time.time()

try:
    for i in range(1000000):
        pass  

    end_time = time.time()
    execution_time = end_time - start_time

    cookies = {
        'AUTH-TOKEN': 'eyJhbGciOiJIUzUxMiJ9.eyJuYW1lIjoidGVzdGUiLCJjb250cm9sIjoiN2IyMjZmNzI2OTY3Njk2ZTIyM2EyMjY4NzQ3NDcwNzMzYTJmMmY2ZTYxNzYyZDY4NmY2ZDJlNjM2YzZmNzU2NDM0NjI2OTdhMmU2MzZmNmQyMjJjMjI2OTcwMjIzYTIyMzIzMDMwMmUzMTM3MzAyZTMxMzkzMjJlMzIzMDMyMjIyYzIyNjg2ZjczNzQyMjNhMjIzMjMwMzAyZTMxMzczMDJlMzEzOTMyMmUzMjMwMzIyMjdkIiwiaXNzdWVkQXQiOjE3Mjc5ODI1ODY3NjUsImxvY2FsZSI6bnVsbCwiY2xpZW50X2lkIjoiSU5URVJOQUwiLCJleHBpcmVzQXQiOjE3MjgwNjg5ODY3NjUsInVzZXJuYW1lIjoiNGJpei5sb2NhbFxccm9uYWxkLmdvcmlubyJ9.VqpDXf23R_ts4-lu-CzpTToPZOOY62iqeSz70hQ6zomei-WP1iQEocu2BE2hUQMDcdT2xJTpSqrLseRCeBYjgw'
    }

    url = "https://nav-hom.cloud4biz.com/4biz/pages/configurationManagement/configurationManagement.load#/ci"
    nome_arquivo = "CMDB/Resumidos (1).xlsx"

    async def preencher_campo(page, selector, valor, timeout=0000000.1):
        await page.wait_for_selector(selector)
        await page.fill(selector, valor)
        await page.wait_for_timeout(timeout)

    async def selecionar_opcao(page, selector, label, timeout=0000000.1):
        await page.wait_for_selector(selector)
        await page.locator(selector).scroll_into_view_if_needed()
        await page.click(selector)
        await page.wait_for_timeout(timeout)
        await page.select_option(selector, label=label)

    class Contador:
        def __init__(self, start=302):
            self.contagem = start
        
        def adicionar(self):
            self.contagem += 1
            return self.contagem

        def total(self):
            return self.contagem

    async def analisar_resposta(page):
        elemento_resposta = await page.query_selector("#configuration-management-ci-container > div > div.ci-content-right > div.clearfix > div > div.content-box-action.ng-scope > i")
        if elemento_resposta:
            texto_resposta = await elemento_resposta.inner_text()
            return texto_resposta  
        return "Resposta não encontrada."  

    async def escolher_doc(cookies=cookies):
        async with async_playwright() as p:
            browser = await p.chromium.launch(headless=False)
            context = await browser.new_context()

            await context.add_cookies([{
                'name': 'AUTH-TOKEN',
                'value': cookies['AUTH-TOKEN'],
                'url': 'https://nav-hom.cloud4biz.com'
            }])

            df = pd.read_excel(nome_arquivo, header=2)

            print("Primeiras linhas do DataFrame:")
            print(df.head())
            print("Colunas disponíveis no DataFrame:")
            print(df.columns.tolist())

            df.columns = [
                'Identificação', 'nome', 'Número Série',
                'Unidade', 'Tipo Item Configuração',
                'Criticidade do Serviço', 'Impacto', 'Urgencia',
                'Grupo', 'Porta', 'senha'  
            ]

            print("Colunas renomeadas:")
            print(df.columns.tolist())

            contador = Contador()  
            print("DataFrame lido:")
            print(df)

            page = await context.new_page()
       
            await page.goto(url)
            await page.wait_for_url(url)

            for index, row in df.iterrows():
                print(f"Processando a linha {index}: {row.to_dict()}")
                print(f"Contador: {contador.total()}")
                print(f"Porta = {row["Porta"]}")
                porta_value = row["Porta"]
                
                
                
                #for cell in row["Porta"] or int(row["Porta"]):
                    #if isinstance(cell, openpyxl.cell.cell.Cell) and cell.hyperlink:  # Verifica se a célula tem um hyperlink
                        #cell.hyperlink = None
                        
                
                        #print(f"Porta = {row["Porta"]}")
                        
                    #if isinstance(porta_value, int):
                        #porta_value = str(porta_value)
                    
                    #else:
                        #row["Porta"] = str(row["Porta"])
                
                if row.isnull().all():
                    print(f"Linha {index} está vazia. Pulando.")
                    break  



                if 'Identificação' not in df.columns:
                    print("A coluna 'Identificação' não foi encontrada no DataFrame.")
                    continue

                ident = str(row["Identificação"])
                nome = str(row["nome"])
                porta_value = str(row['Porta'])

                #if validators.url(porta_value):
                    #porta_value = porta_value

                #else:
                    #porta_value = porta_value
                

                
                await preencher_campo(page, "#configuration-management-ci-container > div > div.ci-content-right > div:nth-child(3) > div.row > div > ul:nth-child(6) > li:nth-child(1) > div.ci-content-section-item-value > input", nome)

                await preencher_campo(page, "#configuration-management-ci-container > div > div.ci-content-right > div:nth-child(3) > div.row > div > ul.ci-content-section.font-12 > li:nth-child(1) > div.ci-content-section-item-value > input", ident)
                await preencher_campo(page, "#configuration-management-ci-container > div > div.ci-content-right > div:nth-child(3) > div.row > div > ul.ci-content-section.font-12 > li:nth-child(2) > div.ci-content-section-item-value > input", f"- {nome} - ({contador.contagem})")

                await selecionar_opcao(page, "#configuration-management-ci-container > div > div.ci-content-right > div:nth-child(3) > div.row > div > ul.ci-content-section.font-12 > li:nth-child(22) > div.ci-content-section-item-value > select", "Grupo")
 
                await preencher_campo(page, "#lookup-input-LOOKUP_UNIDADE", str(row["Unidade"]))
                await page.wait_for_timeout(0000000.1)
           
                g = row["Grupo"]
                await preencher_campo(page, "#lookup-input-LOOKUP_GRUPO", g)

                await page.click("#configuration-management-ci-container > div > div.ci-content-right > div:nth-child(3) > div.row > div > ul.ci-content-section.font-12 > li:nth-child(4) > div.ci-content-section-item-value > input")
                await selecionar_opcao(page, "#configuration-management-ci-container > div > div.ci-content-right > div:nth-child(3) > div.row > div > ul.ci-content-section.font-12 > li:nth-child(13) > div.ci-content-section-item-value > select", "Em validação")

                tipo_item = row["Tipo Item Configuração"]
                if tipo_item == "Desktop":
                    await preencher_campo(page, "#lookup-input-LOOKUP_TIPOITEMCONFIGURACAO", "Deskto")
                    time.sleep(0.1)
                    keyboard.press_and_release('down')
                    time.sleep(0.1)
                    keyboard.press_and_release('enter')
                if tipo_item == "Access Point":
                    await preencher_campo(page, "#lookup-input-LOOKUP_TIPOITEMCONFIGURACAO", "Acess Poin")
                    time.sleep(0.1)
                    keyboard.press_and_release("down")
                    time.sleep(0.1)
                    keyboard.press_and_release('enter')
                if tipo_item == "Host":
                    await preencher_campo(page, "#lookup-input-LOOKUP_TIPOITEMCONFIGURACAO", "Hos")
                    time.sleep(0.1)
                    keyboard.press_and_release('down')
                    time.sleep(0.1)
                    keyboard.press_and_release('enter')
                if tipo_item == "Switch":
                    await preencher_campo(page, "#lookup-input-LOOKUP_TIPOITEMCONFIGURACAO", "Switc")
                    time.sleep(0.1)
                    keyboard.press_and_release('enter')
                if tipo_item == "Rack":
                    await preencher_campo(page, "#lookup-input-LOOKUP_TIPOITEMCONFIGURACAO", "Rac")
                    time.sleep(0.1)
                    keyboard.press_and_release("down+down")
                    time.sleep(0.1)
                    keyboard.press_and_release('enter')

                numero_serie = str(row["Número Série"])

                if isinstance(row["Número Série"], (int, float, str)):
                    numero_serie = str(row["Número Série"])

                await preencher_campo(page, "#configuration-management-ci-container > div > div.ci-content-right > div:nth-child(3) > div.row > div > ul.ci-content-section.font-12 > li:nth-child(7) > div.ci-content-section-item-value > input", numero_serie)
                await page.click("#configuration-management-ci-container > div > div.ci-content-right > div:nth-child(3) > div.row > div > ul.ci-content-section.font-12 > li:nth-child(4) > div.ci-content-section-item-value > input")
                await asyncio.sleep(0.10)

               
                await selecionar_opcao(page, "#configuration-management-ci-container > div > div.ci-content-right > div:nth-child(3) > div.row > div > ul.ci-content-section.font-12 > li:nth-child(15) > div.ci-content-section-item-value > select", str(row["Criticidade do Serviço"]))
                await selecionar_opcao(page, "#configuration-management-ci-container > div > div.ci-content-right > div:nth-child(3) > div.row > div > ul.ci-content-section.font-12 > li:nth-child(17) > div.ci-content-section-item-value > select", str(row["Impacto"]))
                await selecionar_opcao(page, "#configuration-management-ci-container > div > div.ci-content-right > div:nth-child(3) > div.row > div > ul.ci-content-section.font-12 > li:nth-child(18) > div.ci-content-section-item-value > select", str(row["Urgencia"]))
                await selecionar_opcao(page, "#idGrupoItemConfiguracao", str(row["Grupo"]), timeout=0000000.1)

                await page.click("#lookup-input-LOOKUP_MUDANCA")
                await asyncio.sleep(0.10)
           
                await page.click("#configuration-management-ci-container > div > div.ci-content-right > div:nth-child(3) > div.row > div > ul.ci-content-section.font-12 > li:nth-child(29) > div.ci-content-section-item-value > textarea")
                await selecionar_opcao(page, "#configuration-management-ci-container > div > div.ci-content-right > div:nth-child(3) > div.row > div > ul.ci-content-section.font-12 > li:nth-child(9) > div.ci-content-section-item-value > select", "Local")

                await preencher_campo(page, "#configuration-management-ci-container > div > div.ci-content-right > div:nth-child(3) > div.row > div > ul:nth-child(6) > li:nth-child(2) > div.ci-content-section-item-value > input", str(row["senha"]))
                await preencher_campo(page, "#configuration-management-ci-container > div > div.ci-content-right > div:nth-child(3) > div.row > div > ul.ci-content-section.font-12 > li:nth-child(29) > div.ci-content-section-item-value > textarea", str(row["Porta"]))
           
                await page.click("#configuration-management-ci-container > div > div.ci-content-right > div.clearfix > div > div.content-box-action.ng-scope > i")
                await asyncio.sleep(0.10)

                resposta = await analisar_resposta(page)

                if resposta == "":
                    contador.adicionar()  

                await page.reload()
                await page.wait_for_url(url)
                await asyncio.sleep(0.10)

            print(f"Total de itens registrados: {contador.total()}")  
            await browser.close()
            print(f"O script rodou por {execution_time:.2f} segundos.")
except KeyboardInterrupt:
    print("Script interrompido pelo usuário")
    end_time = time.time()
    execution_time = end_time - start_time
    print(f"O script rodou por {execution_time:.2f} segundos.")
   
if __name__ == "__main__":
    asyncio.run(escolher_doc())
