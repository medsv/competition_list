# debug_run.py
import logging
from purchase_request.core import verify

logging.basicConfig(level=logging.DEBUG)
# result = verify("./purchase_request/tests/data/00_Заполненная_заявка.xlsx", logging.getLogger("debug"))
result = verify("./purchase_request/tests/data/Шаблон_Фрагмент_заявка_Шаблон_в 1ф_v2.xlsx", logging.getLogger("debug"))
print(result.report.issues)
