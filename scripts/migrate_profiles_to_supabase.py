"""Script de migración segura de perfiles JSON locales hacia Supabase.

Uso:
    set SUPABASE_URL=https://TU-PROYECTO.supabase.co
    set SUPABASE_KEY=tu_clave_service_role_o_anon
    python scripts/migrate_profiles_to_supabase.py

No sobrescribe perfiles existentes en Supabase ni modifica los JSON locales.
"""

from __future__ import annotations

import os
import sys

ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT_DIR)

from core.config_manager import ConfigManager  # noqa: E402


def main() -> None:
    cm = ConfigManager(os.path.join(ROOT_DIR, "config"))
    if not cm.is_supabase_enabled():
        print("[ERROR] Configure SUPABASE_URL y SUPABASE_KEY (o .streamlit/secrets.toml) antes de migrar.")
        sys.exit(1)

    report = cm.migrate_local_profiles_to_supabase(overwrite_existing=False)
    print("Migración completada:")
    print(f"  - Insertados en Supabase : {report['inserted']}")
    print(f"  - Ya existentes (intactos): {report['skipped']}")
    print(f"  - Total en Supabase      : {report['total_remote']}")


if __name__ == "__main__":
    main()

