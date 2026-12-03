"""WSGI кіру нүктесі — хостинг үшін (PythonAnywhere, gunicorn, waitress-serve).

PythonAnywhere: Web → WSGI configuration file ішіне:

    import sys
    sys.path.insert(0, "/home/<ЛОГИН>/smart-library")
    from wsgi import application
"""
from app import app as application  # noqa: F401
