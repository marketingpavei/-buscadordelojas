import pandas as pd
import json

# Leia o arquivo Excel
try:
    df = pd.read_excel('lojas.xlsx', sheet_name=0)
    print("Arquivo lido como Excel")
except Exception as e:
    print(f"Erro ao ler Excel: {e}")
    exit()

print(f"Colunas encontradas: {list(df.columns)}")
print(f"Total de linhas: {len(df)}\n")

lojas = []

for idx, row in df.iterrows():
    try:
        nome = str(row.get('Nome_Cli', '') or row.get('Nome', '')).strip()
        if not nome or nome == 'nan':
            continue

        try:
            latitude = float(str(row.get('Latitude', '')).replace(',', '.'))
        except:
            latitude = None

        try:
            longitude = float(str(row.get('Longitude', '')).replace(',', '.'))
        except:
            longitude = None

        if latitude is None or longitude is None:
            continue

        if not (-90 <= latitude <= 90) or not (-180 <= longitude <= 180):
            continue

        cnpj = str(row.get('Cnpj_Cpf', '') or row.get('CNPJ/CPF', '')).strip()
        endereco = str(row.get('Endereço', '') or row.get('Endereco', '')).strip()
        numero = str(row.get('nº', '') or row.get('numero', '')).strip()
        bairro = str(row.get('Bairro', '')).strip()
        cidade = str(row.get('Município', '') or row.get('Municipio', '')).strip()
        estado = str(row.get('UF', '') or row.get('Estado', '')).strip().upper()
        cep = str(row.get('CEP', '')).strip()
        ddd = str(row.get('DDD', '')).strip()
        telefone = str(row.get('Tel.Fixo', '') or row.get('Telefone', '')).strip()
        email = str(row.get('E-mail', '') or row.get('Email', '')).strip()
        comprar_mais = row.get('Comprar mais', 10)

        try:
            comprar_mais = int(comprar_mais)
        except:
            comprar_mais = 10

        # CORRIGIR DDD - remover zeros extras
        ddd = ddd.replace('.', '').replace('-', '').replace(' ', '')
        # Se tiver mais de 2 dígitos, pega apenas os 2 primeiros
        if len(ddd) > 2:
            ddd = ddd[:2]

        # CORRIGIR TELEFONE - remover zeros extras e formatar
        telefone = telefone.replace('.', '').replace('-', '').replace(' ', '')
        # Remove zeros à esquerda se houver
        telefone = telefone.lstrip('0')

        cep = cep.replace('-', '').replace(' ', '')

        loja = {
            'id': len(lojas) + 1,
            'cnpj': cnpj if cnpj and cnpj != 'nan' else '',
            'nome': nome,
            'endereco': endereco if endereco and endereco != 'nan' else '',
            'numero': numero if numero and numero != 'nan' else '',
            'bairro': bairro if bairro and bairro != 'nan' else '',
            'cidade': cidade if cidade and cidade != 'nan' else '',
            'estado': estado if estado and estado != 'nan' else 'XX',
            'cep': cep if cep and cep != 'nan' else '',
            'ddd': ddd if ddd and ddd != 'nan' else '',
            'telefone': telefone if telefone and telefone != 'nan' else '',
            'email': email if email and email != 'nan' else '',
            'latitude': float(latitude),
            'longitude': float(longitude),
            'comprar_mais': comprar_mais
        }

        lojas.append(loja)
        print(f"OK - Loja {len(lojas)}: {nome} ({estado}) - DDD: {ddd}, Tel: {telefone}")

    except Exception as e:
        print(f"ERRO na linha {idx + 2}: {str(e)}")
        continue

# Salvar como JSON
with open('lojas.json', 'w', encoding='utf-8') as f:
    json.dump(lojas, f, ensure_ascii=False, indent=2)

print("\n" + "="*60)
print(f"SUCESSO: {len(lojas)} lojas processadas!")
print(f"Arquivo: C:\\buscador-lojas\\lojas.json")
print("="*60)
