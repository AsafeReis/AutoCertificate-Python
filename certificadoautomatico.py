from docx import Document
from docx.shared import Pt
from openpyxl import load_workbook
import os

nome_arquivo_alunos = "C:\\Users\\Asafe Reis\\Documents\\Asafe Reis\\Study\\Developer\\Udemy - Python\\RPA\\Alunos2.xlsx"

planilhaDadosAlunos = load_workbook(nome_arquivo_alunos)

sheet_selecionada = planilhaDadosAlunos["Nomes"]

for linha in range(2,len(sheet_selecionada["A"])+1):
    arquivoWord = Document("C:\\Users\\Asafe Reis\\Documents\\Asafe Reis\\Study\\Developer\\Udemy - Python\\RPA\\Certificado2.docx")
    estilo = arquivoWord.styles["Normal"]
    nomeAluno= sheet_selecionada['A%s' % linha].value
    cpfAluno= sheet_selecionada['B%s' % linha].value
    diAluno= sheet_selecionada['C%s' % linha].value
    mesAluno= sheet_selecionada['D%s' % linha].value
    anoAluno= sheet_selecionada['E%s' % linha].value
    cursoAluno= sheet_selecionada['F%s' % linha].value
    instrutorAluno= sheet_selecionada['G%s' % linha].value


    frase_parte1 = "Concluiu com sucesso o curso de "
    frase_parte2 = ", como carga horária de 20 horas, promovido pelo Instituto Sw em"
    frase_montada = f"{frase_parte1} {cursoAluno} {frase_parte2} {diAluno} de {mesAluno} de {anoAluno}"



    for pararafo in arquivoWord.paragraphs:
        if "@nome" in pararafo.text:
            pararafo.text = nomeAluno
            fonte = estilo.font
            fonte.name = "Calibri (Corpo)"
            fonte.size = Pt(24)
        elif "@mes" in pararafo.text:
            pararafo.text = frase_montada
            fonte = estilo.font
            fonte.name = "Calibri (Corpo)"
            fonte.size = Pt(24)
        elif "@instrutor" in pararafo.text:
            pararafo.text = str(instrutorAluno) + "- Instrutor"
            fonte = estilo.font
            fonte.name = "Calibri (Corpo)"
            fonte.size = Pt(24)        




    caminhoCertificado = "C:\\Users\\Asafe Reis\\Documents\\Asafe Reis\\Study\\Developer\\Udemy - Python\\RPA\\Certificados\\" + str(nomeAluno) + ".docx"

    arquivoWord.save(caminhoCertificado)
print("Certificados gerados com sucesso")
