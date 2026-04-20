import sys
import os

# Add project to path
project_home = '/home/qwerty1880'
if project_home not in sys.path:
    sys.path.insert(0, project_home)

# ✅ CRITICAL FIX: Explicitly activate the virtualenv
activate_this = '/home/qwerty1880/.virtualenvs/upsa-env/bin/activate_this.py'
if os.path.exists(activate_this):
    exec(open(activate_this).read(), {'__file__': activate_this})

# Import the FastAPI app
from main import app

# Create the WSGI application object for PythonAnywhere
from a2wsgi import ASGIMiddleware
application = ASGIMiddleware(app)
