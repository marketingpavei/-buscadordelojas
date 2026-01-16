import pandas as pd
import json

# Leia o arquivo Excel
try:
    df = pd.read_excel('lojas.xlsx', sheet_name=0)
    print("✅ Arquivo lido como Excel")
except Exception as e:
    print(f"❌ Erro ao ler Excel: {e}")
    exit()

print(f"Colunas encontradas: {list(df.columns)}")
print(f"Total de linhas: {len(df)}\n")

lojas = []

for idx, row in df.iterrows():
    try:
        # Extrair dados
        nome = str(row.get('Nome_Cli', '') or row.get('Nome', '')).strip()
        if not nome or nome == 'nan':
            continue

        # Latitude e Longitude
        try:
            latitude = float(row.get('Latitude', None))
        except:
            latitude = None

        try:
            longitude = float(row.get('Longitude', None))
        except:
            longitude = None

        # Se não tiver coordenadas, pular
        if latitude is None or longitude is None:
            print(f"⚠️ AVISO - Linha {idx + 2}: {nome} - SEM COORDENADAS")
            continue

        # Validar coordenadas
        if not (-90 <= latitude <= 90) or not (-180 <= longitude <= 180):
            print(f"⚠️ AVISO - Linha {idx + 2}: {nome} - COORDENADAS INVÁLIDAS")
            continue

        # Extrair outros dados
        cnpj = str(row.get('Cnpj_Cpf', '')).strip()
        endereco = str(row.get('Endereço', '')).strip()
        numero = str(row.get('nº', '')).strip()
        bairro = str(row.get('Bairro', '')).strip()
        cidade = str(row.get('Município', '')).strip()
        estado = str(row.get('UF', '')).strip().upper()
        cep = str(row.get('CEP', '')).strip()

        # DDD - remover zeros extras
        ddd = str(row.get('DDD', '')).strip()
        try:
            ddd = str(int(float(ddd)))
        except:
            ddd = ''

        # Telefone - remover zeros extras
        telefone = str(row.get('Tel.Fixo', '')).strip()
        try:
            telefone = str(int(float(telefone)))
        except:
            telefone = ''

        email = str(row.get('E-mail', '')).strip()

        # Comprar mais
        try:
            comprar_mais = int(row.get('Comprar mais', 10))
        except:
            comprar_mais = 10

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
        print(f"✅ OK - Loja {len(lojas)}: {nome} ({estado}) - Lat: {latitude}, Lon: {longitude}")

    except Exception as e:
        print(f"❌ ERRO na linha {idx + 2}: {str(e)}")
        continue

# Salvar como JSON
with open('lojas.json', 'w', encoding='utf-8') as f:
    json.dump(lojas, f, ensure_ascii=False, indent=2)

print("\n" + "="*70)
print(f"✅ SUCESSO: {len(lojas)} lojas processadas!")
print(f"📁 Arquivo salvo: C:\\buscador-lojas\\lojas.json")
print("="*70)
