"""
Utilidad CLI local (fuera de las rutas HTTP) para generar secretos y claves manuales/piloto
de VeriFast.es con hash SHA-256 con sal listas para pegar en Render -> Environment.

NO guarda ninguna clave en disco ni en el repositorio; todo se imprime solo por consola.

Ejemplos de uso:
  1) Generar secretos iniciales (SESSION_SECRET y LICENSE_SALT):
       python generar_clave.py --init-secrets

  2) Generar una clave nueva para un cliente o piloto:
       python generar_clave.py --plan 19 --salt "<TU_LICENSE_SALT>"
       python generar_clave.py --plan 49 --salt "<TU_LICENSE_SALT>"
       python generar_clave.py --plan 99 --salt "<TU_LICENSE_SALT>"
       python generar_clave.py --plan pilot_4t --days 45 --max-invoices 150 --salt "<TU_LICENSE_SALT>"

  3) Generar un lote de ejemplo (19, 49, 99 y pilot_4t) con sal nueva:
       python generar_clave.py --demo-set
"""

import argparse
import datetime
import hashlib
import json
import secrets

PLAN_DEFAULTS = {
    "19": {"days": 90, "max_invoices": 150, "prefix": "VF19"},
    "49": {"days": 365, "max_invoices": None, "prefix": "VF49"},
    "99": {"days": 365, "max_invoices": None, "prefix": "VF99"},
    "pilot_4t": {"days": 60, "max_invoices": 150, "prefix": "VFP4"},
}


def generate_random_key(prefix: str) -> str:
    alphabet = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"
    parts = ["".join(secrets.choice(alphabet) for _ in range(4)) for _ in range(3)]
    return f"{prefix}-{'-'.join(parts)}"


def hash_key(raw_key: str, salt: str) -> str:
    normalized = raw_key.strip().upper()
    return hashlib.sha256(f"{salt}:{normalized}".encode("utf-8")).hexdigest()


def build_entry(plan: str, salt: str, days: int = None, max_invoices=None, label: str = "") -> tuple:
    cfg = PLAN_DEFAULTS[plan]
    use_days = days if days is not None else cfg["days"]
    use_max = cfg["max_invoices"] if max_invoices is None else (None if max_invoices <= 0 else int(max_invoices))
    raw_key = generate_random_key(cfg["prefix"])
    now_utc = datetime.datetime.now(datetime.timezone.utc)
    expires_at = (now_utc + datetime.timedelta(days=use_days)).strftime("%Y-%m-%dT%H:%M:%SZ")
    entry_id = f"lic_{plan}_{secrets.token_hex(4)}"
    entry = {
        "id": entry_id,
        "key_hash": hash_key(raw_key, salt),
        "plan": plan,
        "max_invoices": use_max,
        "expires_at": expires_at,
    }
    if label:
        entry["label"] = label
    return raw_key, entry


def main():
    parser = argparse.ArgumentParser(description="Generador local de claves manuales/piloto VeriFast.es")
    parser.add_argument("--init-secrets", action="store_true", help="Genera SESSION_SECRET y LICENSE_SALT aleatorios")
    parser.add_argument("--demo-set", action="store_true", help="Genera secretos nuevos + 4 claves nuevas (19, 49, 99, pilot_4t)")
    parser.add_argument("--plan", choices=["19", "49", "99", "pilot_4t"], help="Plan de la clave manual")
    parser.add_argument("--salt", default="", help="Valor de LICENSE_SALT configurado en Render")
    parser.add_argument("--days", type=int, default=None, help="Días de validez (opcional)")
    parser.add_argument("--max-invoices", type=int, default=None, help="Tope de facturas (0 = ilimitado)")
    parser.add_argument("--label", default="", help="Etiqueta interna opcional (ej. gestoria_acme)")
    args = parser.parse_args()

    if args.init_secrets:
        print("SESSION_SECRET=" + secrets.token_urlsafe(48))
        print("LICENSE_SALT=" + secrets.token_hex(24))
        return

    if args.demo_set:
        session_secret = secrets.token_urlsafe(48)
        license_salt = secrets.token_hex(24)
        entries = []
        print("=== SECRETOS GENERADOS SOLO EN SALIDA LOCAL (NO GUARDAR EN GIT) ===")
        print(f"SESSION_SECRET={session_secret}")
        print(f"LICENSE_SALT={license_salt}")
        print("\n=== CLAVES EN CLARO PARA ENTREGAR AL CLIENTE (GUARDAR EN GESTOR PRIVADO) ===")
        for p in ("19", "49", "99", "pilot_4t"):
            raw_key, entry = build_entry(p, license_salt)
            entries.append(entry)
            print(f"Plan {p:8s} -> {raw_key}  (id={entry['id']}, max={entry['max_invoices']}, expires_at={entry['expires_at']})")
        print("\n=== VALOR PARA RENDER -> Environment -> LICENSE_KEYS_JSON ===")
        print(json.dumps(entries, separators=(",", ":")))
        return

    if not args.plan:
        parser.print_help()
        return

    salt = args.salt.strip()
    if not salt:
        raise SystemExit("Error: debes pasar --salt \"<TU_LICENSE_SALT>\" (el mismo valor configurado en Render).")

    raw_key, entry = build_entry(args.plan, salt, days=args.days, max_invoices=args.max_invoices, label=args.label)
    print("=== CLAVE PARA EL CLIENTE (NO GUARDAR EN GIT) ===")
    print(raw_key)
    print("\n=== OBJETO JSON PARA ANADIR AL ARRAY LICENSE_KEYS_JSON EN RENDER ===")
    print(json.dumps(entry, ensure_ascii=False))


if __name__ == "__main__":
    main()
