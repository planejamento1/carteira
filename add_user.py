import argparse
import sys
from pathlib import Path

from google.api_core.exceptions import AlreadyExists

sys.path.insert(0, str(Path(__file__).resolve().parent / "functions"))
from main import KEY, credentials, firestore

parser = argparse.ArgumentParser()
parser.add_argument("key")
parser.add_argument("--admin", action="store_true")
args = parser.parse_args()

key = args.key.strip().upper()

if not KEY.fullmatch(key):
    parser.error("Use de 1 a 40 letras, números, hífens ou sublinhados.")

try:
    firestore.client().collection("carteiraContas").document(key).create({
        **credentials("123456"),
        "first": True,
        "admin": args.admin,
    })
except AlreadyExists:
    parser.error("Essa chave já está cadastrada.")

print(f"Chave cadastrada: {key}")
