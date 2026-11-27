import psycopg2
sku = "BZ6098-500"
foto = "saida_atualizacoes/2026-11-24/fotos/p008_03.jpg"
conn = psycopg2.connect("dbname=lukton_catalog user=admin password=admin host=localhost port=5432")
cur = conn.cursor()
cur.execute("UPDATE catalogo_cards SET sku = %s, imagem = %s WHERE pagina = 8 AND posicao = 3;", (sku, foto))
conn.commit()
print("Card da pagina 8 posicao 3 atualizado com SKU:", sku)
