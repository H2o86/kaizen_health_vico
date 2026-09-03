# Root Entrypoint Wrapper pointing to modules/report_generator/make_ppt.py
import os
import sys

module_path = os.path.join(os.path.dirname(__file__), "modules", "report_generator", "make_ppt.py")
with open(module_path, "r", encoding="utf-8") as f:
    code = f.read()

exec(compile(code, module_path, 'exec'))
