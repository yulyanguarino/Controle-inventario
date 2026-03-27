import openpyxl

workbook  = openpyxl.Workbook()
del workbook['Sheet']
workbook.create_sheet('Estoque')

sheet_Estoque = workbook['Estoque']

sheet_Estoque.append([' ITEM', 'QUANTIDADE', 'UNIDADE DE MEDIDA','ENTRADA', 'SAIDA'])

sheet_Estoque.append(['APOIO PARA PULSO', '4', 'UND'])
sheet_Estoque.append(['BLOCO ADESIVO', '2', 'PCT'])
sheet_Estoque.append(['BOBINA DE PONTO', '6', 'RLS'])
sheet_Estoque.append(['BORRACHA', '21', 'UND'])
sheet_Estoque.append(['CALCULADORA', '11', 'UND'])
sheet_Estoque.append(['CANETA AZUL', '33', 'UND'])
sheet_Estoque.append(['CANETA VERMELHA', '33', 'UND'])
sheet_Estoque.append(['CANETA PRETA', '76','UND'])
sheet_Estoque.append(['CLIPS 6/0', '2','CX'])
sheet_Estoque.append(['CLIPS 3/0', '2','CX'])
sheet_Estoque.append(['CLIPS 4/0', '1','CX'])
sheet_Estoque.append(['CLIPS 2/0', '2','CX'])
sheet_Estoque.append(['COLA BRANCA', '9','UND'])
sheet_Estoque.append(['CORRETIVO', '13','UND'])
sheet_Estoque.append(['DUREX PEQUENO', '45','UND'])
sheet_Estoque.append(['ELASTICO', '1','PCT'])
sheet_Estoque.append(['ENVELOPE DE PAPEL', '12','UND'])
sheet_Estoque.append(['ENVELOPE DE PLASTICO', '1', 'CX'])
sheet_Estoque.append(['ETIQUETA DE PASTA', '2', 'CX'])
sheet_Estoque.append(['ESTILETE', '19', 'CX'])
sheet_Estoque.append(['EXTRATOR', '2', 'UND'])
sheet_Estoque.append(['FITA DUPLA FACE', '1', 'RL'])
sheet_Estoque.append(['GRAMPO', '7', 'CX'])
sheet_Estoque.append(['LAMINA P/ ESTILETE', '1', 'PCT'])
sheet_Estoque.append(['LAPIS PRETO', '108', 'UND'])
sheet_Estoque.append(['MARCA TEXTO', '4', 'UND'])
sheet_Estoque.append(['MARCADOR PARA QUADRO BRANCO', '3', 'UND'])
sheet_Estoque.append(['MOLHA DEDO', '4', 'UND'])
sheet_Estoque.append(['PAPEL A4 ', '10', 'PCT'])
sheet_Estoque.append(['PAPEL A4 AMARELO', '7', 'UND'])
sheet_Estoque.append(['PASTA DE PLASTICO', '2', 'UND'])
sheet_Estoque.append(['PILHA(AA)', '19', 'UND'])
sheet_Estoque.append(['PILHA(AAA)', '27', 'UND'])
sheet_Estoque.append(['POST IN', '13', 'UND'])
sheet_Estoque.append(['PRENDEDOR DE PAPEL', '1', 'CX'])
sheet_Estoque.append(['RECIBO DE CANHOTO', '8', 'UND'])
sheet_Estoque.append(['TESOURA', '3', 'UND'])
sheet_Estoque.append(['TINTA PARA CARIMBO', '2', 'UND'])


workbook.save('CONTROLE DE ESTOQUE.xlsx')





