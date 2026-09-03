# Root Entrypoint Wrapper pointing to modules/dashboard/app_dashboard.py
import os
import sys

module_path = os.path.join(os.path.dirname(__file__), "modules", "dashboard", "app_dashboard.py")
with open(module_path, "r", encoding="utf-8") as f:
    code = f.read()

exec(compile(code, module_path, 'exec'))
