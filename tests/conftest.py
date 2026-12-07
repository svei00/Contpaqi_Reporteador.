"""El código vive en app/; las pruebas lo importan igual que la aplicación (`from reportes...`)."""

import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "app"))
