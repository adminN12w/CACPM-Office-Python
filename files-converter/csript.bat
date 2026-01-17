REM Activate the virtual environment
call .venv\Scripts\activate.bat

REM Run celery
celery -A tasks worker --loglevel=info -P solo