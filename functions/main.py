import hashlib
import hmac
import re
import secrets
import time

from firebase_admin import auth, firestore, initialize_app
from firebase_functions import https_fn

initialize_app()

KEY = re.compile(r"[A-Z0-9_-]{1,40}")


def password_hash(password, salt):
    return hashlib.scrypt(password.encode(), salt=salt, n=16384, r=8, p=1).hex()


def credentials(password):
    salt = secrets.token_bytes(16)
    return {"salt": salt.hex(), "hash": password_hash(password, salt)}


@firestore.transactional
def spend_attempt(transaction, reference):
    entry = reference.get(transaction=transaction).to_dict() or {}
    now = int(time.time())

    if entry.get("until", 0) <= now:
        entry = {"count": 0, "until": now + 60}

    if entry["count"] >= 20:
        raise https_fn.HttpsError(
            https_fn.FunctionsErrorCode.RESOURCE_EXHAUSTED,
            "Muitas tentativas. Aguarde um minuto.",
        )

    entry["count"] += 1
    transaction.set(reference, entry)


def check_account(account, password):
    salt = bytes.fromhex(account["salt"]) if account else bytes(16)
    expected = account["hash"] if account else "0" * 128

    if not hmac.compare_digest(password_hash(password, salt), expected) or not account:
        raise https_fn.HttpsError(
            https_fn.FunctionsErrorCode.PERMISSION_DENIED,
            "Chave ou senha inválida.",
        )


@firestore.transactional
def replace_initial_password(transaction, reference, previous, new_password):
    account = reference.get(transaction=transaction).to_dict()
    check_account(account, previous)

    if not account["first"]:
        raise https_fn.HttpsError(
            https_fn.FunctionsErrorCode.FAILED_PRECONDITION,
            "A senha já foi alterada. Entre com a sua nova senha.",
        )

    transaction.update(reference, {**credentials(new_password), "first": False})
    return account


@https_fn.on_call(region="us-central1", max_instances=5)
def carteira_login(request: https_fn.CallableRequest):
    data = request.data if isinstance(request.data, dict) else {}
    raw_key = data.get("key")
    key = raw_key.strip().upper() if isinstance(raw_key, str) else ""
    password = data.get("password")

    if (
        not KEY.fullmatch(key)
        or not isinstance(password, str)
        or not 1 <= len(password) <= 128
    ):
        raise https_fn.HttpsError(
            https_fn.FunctionsErrorCode.INVALID_ARGUMENT,
            "Informe a chave e a senha.",
        )

    db = firestore.client()
    address = request.raw_request.remote_addr or "unknown"
    address_hash = hashlib.sha256(address.encode()).hexdigest()
    rate_ref = db.collection("carteiraTentativas").document(address_hash)
    spend_attempt(db.transaction(), rate_ref)

    account_ref = db.collection("carteiraContas").document(key)

    if "newPassword" in data:
        new_password = data["newPassword"]

        if (
            not isinstance(new_password, str)
            or not 8 <= len(new_password) <= 128
            or new_password == password
        ):
            raise https_fn.HttpsError(
                https_fn.FunctionsErrorCode.INVALID_ARGUMENT,
                "Escolha uma nova senha de 8 a 128 caracteres.",
            )

        account = replace_initial_password(
            db.transaction(), account_ref, password, new_password
        )
    else:
        account = account_ref.get().to_dict()
        check_account(account, password)

        if account["first"]:
            return {"key": key, "first": True}

    token = auth.create_custom_token(f"carteira:{key}", {
        "carteira": True,
        "carteiraKey": key,
        "carteiraAdmin": account["admin"],
    })

    return {"token": token.decode()}
