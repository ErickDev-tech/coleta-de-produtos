import openpyxl.workbook
from selenium import webdriver
from selenium.webdriver.common.by import By
import openpyxl
from time import sleep

driver = webdriver.Chrome()
driver.get("https://passap10.menudino.com/")

for _ in range(5):
    sleep(1)
    driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")

titulos = driver.find_elements(By.XPATH,"//h5[@class='styles_title__V_cIh']")

precos = driver.find_elements(By.XPATH,"//b[@class='styles_price__kLKzD']")

planilha = openpyxl.Workbook()
planilha.create_sheet('Produtos')
pagina_de_produtos = planilha['Produtos']

pagina_de_produtos['A1'].value = 'Produto'
pagina_de_produtos['B1'].value = 'Preço'
planilha.save('produtos.xlsx')

for titulo, preco in zip(titulos,precos):
    pagina_de_produtos.append([titulo.text,preco.text])

planilha.save('produtos.xlsx')
sleep(1)
driver.close()

