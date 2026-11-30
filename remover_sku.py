import argparse
import os
import subprocess
import sys
from pathlib import Path

import psycopg2
from dotenv import load_dotenv


def conectar():
    load_dotenv()
    return psycopg2.connect(
        dbname=os.getenv("DB_NAME", "lukton_catalog"),
        user=os.getenv("DB_USER"),
        password=os.getenv("DB_PASSWORD"),
        host=os.getenv("DB_HOST", "localhost"),
        port=os.getenv("DB_PORT", "5432"),
    )


def atualizar_status(skus: list[str], status: str) -> list[str]:
    limpos = [s.strip().upper() for s in skus if s.strip()]
    if not limpos:
        return []

    sql = """
        UPDATE catalogo_produtos
        SET status_publicacao = %s
        WHERE UPPER(TRIM(sku)) = ANY(%s)
        RETURNING sku
    """
    with conectar() as conn:
        with conn.cursor() as cur:
            cur.execute(sql, (status, limpos))
            atualizados = [row[0] for row in cur.fetchall()]
        conn.commit()
    return atualizados


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Marca SKU(s) como inativo/ativo em catalogo_produtos e gera o PDF."
    )
    parser.add_argument("skus", nargs="+", help="SKU(s) do produto (ex.: RYP-819)")
    parser.add_argument(
        "--status",
        default="inativo",
        help="Status a gravar em status_publicacao (padrão: inativo; use 'ativo' para reativar)",
    )
    parser.add_argument(
        "--sem-pdf",
        action="store_true",
        help="Atualiza apenas o banco sem rodar fase3_gerador.py",
    )
    args = parser.parse_args()

    atualizados = atualizar_status(args.skus, args.status)
    if not atualizados:
        print(f"Nenhum SKU encontrado em catalogo_produtos para: {', '.join(args.skus)}")
        sys.exit(1)

    print(f"SKUs marcados como '{args.status}': {', '.join(atualizados)}")

    if not args.sem_pdf:
        gerador = Path(__file__).resolve().parent / "fase3_gerador.py"
        subprocess.run([sys.executable, str(gerador)], check=True)


if __name__ == "__main__":
    main()