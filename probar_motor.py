from core.word_a_pdf import convertir_word_a_pdf

exito, resultado = convertir_word_a_pdf("prueba.docx")
print("¿Funcionó?:", exito)
print("Detalle:", resultado)