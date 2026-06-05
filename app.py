import os
import sys
import importlib.util


APP_DIR = os.path.join(os.path.dirname(__file__), "namecard_platform")
if APP_DIR not in sys.path:
    sys.path.insert(0, APP_DIR)

APP_PATH = os.path.join(APP_DIR, "app.py")
spec = importlib.util.spec_from_file_location("brand_services_app", APP_PATH)
module = importlib.util.module_from_spec(spec)
spec.loader.exec_module(module)

app = module.app
