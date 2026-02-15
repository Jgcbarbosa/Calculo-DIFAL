import pandas as pd
import pyodbc as db
from dotenv import load_dotenv
from os import getenv

#Conectando ao banco de dados
load_dotenv()
conexao = db.connect(getenv("Conexao_SQL"))

print('Conexao com server estabelecida')

# Query que consulta as notas fiscais lançadas no sistema da empresa, checando quais produtos possuem tarifas à serem pagas.

query = f"""
select 
nfc.datemi as data_emissão,
nfc.conotasor as cod_fornecedor,
prod.numnfc as nota_fiscal, 
prod.vlrbru as valor_produto, 
prod.vlrfre as frete, 
prod.vlrseg as seguro, 
prod.vlrdsc as desconto, 
prod.vlrout as out_desp, 
prod.vlripi as IPI, 
nfc.ufscic as UF,
prod.vlrnotasa as valor_difal_ERP

from PRODUTOS prod 
left join NOTAS nfc
	on prod.numnfc = nfc.numnfc and
	prod.conotasor = nfc.conotasor and
	prod.codsnf = nfc.codsnf

where nfc.tnspro in ('2556', '2556A', '2556R')
order by data_emissão
"""

# Transformação de dados SQL para DataFrame e fechamento de conexão

notas = pd.read_sql(query, conexao)

conexao.close()

# Cálculos com os valores retirados das notas fiscais, baseado nos cálculos para o Diferencial de Alíquota Simples Nacional

notas['valor_base'] = (notas['valor_produto'] + notas['frete'] + notas['seguro'] + notas['out_desp'] + notas['IPI'] - notas['desconto'])

notas.loc[(notas['UF'].isin(['MG', 'PR', 'RS', 'RJ', 'SC', 'SP'])), 'ICMS'] = round(notas['valor_base'] * 7/100, 2)

notas.loc[(~notas['UF'].isin(['MG', 'PR', 'RS', 'RJ', 'SC', 'SP'])), 'ICMS'] = round(notas['valor_base'] * 12/100, 2)

notas['sem_imposto'] = notas['valor_base'] - notas['ICMS']

notas['aliquota_ES'] = round(notas['sem_imposto'] / (83/100),2)

notas['icms_difal'] = round(notas['aliquota_ES'] * (17/100),2)

notas['difal_correto'] = round(notas['icms_difal'] - notas['ICMS'],2)


# Reordenação da coluna 'Valor Difal ERP' para comparação com a coluna 'Difal Correto'

difal_ERP = notas.pop('valor_difal_ERP')
notas.insert(15,'valor_difal_ERP',difal_ERP)

# Passando a notas para um arquivo excel para melhor visualização

notas.to_excel('Difal_Geral.xlsx', index=False)

print('Planilha Difal_Geral criada com sucesso!!')