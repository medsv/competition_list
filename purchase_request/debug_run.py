# debug_run.py
import logging
from purchase_request.core import verify

logging.basicConfig(level=logging.DEBUG)
result = verify("./purchase_request/tests/data/00_Заполненная_заявка.xlsx", logging.getLogger("debug"))
print(result.report.issues)
