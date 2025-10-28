from pathlib import Path
import os

BASE_DIR = Path(__file__).resolve().parent.parent

SECRET_KEY = 'change-me'
DEBUG = True
ALLOWED_HOSTS = ['127.0.0.1', 'localhost']

INSTALLED_APPS = [
    'django.contrib.admin', 'django.contrib.auth', 'django.contrib.contenttypes',
    'django.contrib.sessions', 'django.contrib.messages', 'django.contrib.staticfiles',
    'core',           # твои модели из tmz.db (если нужны через ORM)
    'kp_web',         # <-- наше веб-приложение для "Запрос цены у завода"
]

MIDDLEWARE = [
    'django.middleware.security.SecurityMiddleware',
    'django.contrib.sessions.middleware.SessionMiddleware',
    'django.middleware.locale.LocaleMiddleware',
    'django.middleware.common.CommonMiddleware',
    'django.middleware.csrf.CsrfViewMiddleware',
    'django.contrib.auth.middleware.AuthenticationMiddleware',
    'django.contrib.messages.middleware.MessageMiddleware',
]

ROOT_URLCONF = 'dashboard.urls'

TEMPLATES = [{
    'BACKEND': 'django.template.backends.django.DjangoTemplates',
    'DIRS': [],
    'APP_DIRS': True,
    'OPTIONS': {'context_processors': [
        'django.template.context_processors.debug',
        'django.template.context_processors.request',
        'django.contrib.auth.context_processors.auth',
        'django.contrib.messages.context_processors.messages',
    ]},
}]

WSGI_APPLICATION = 'dashboard.wsgi.application'

# --- ДВЕ БАЗЫ ---
# default: служебная база Django (auth/admin/sessions) — НЕ tmz.db!
# tmz:     твоя живая база (только чтение из админки)
TMZ_DB_PATH = os.environ.get('TMZ_DB_PATH', str((BASE_DIR.parent / 'tmz.db').resolve()))
DASHBOARD_DB_PATH = os.environ.get('DASHBOARD_DB_PATH', str((BASE_DIR / 'dashboard.db').resolve()))

DATABASES = {
    'default': {  # сюда Django положит свои таблицы
        'ENGINE': 'django.db.backends.sqlite3',
        'NAME': DASHBOARD_DB_PATH,
    },
    'tmz': {      # это твоя существующая база
        'ENGINE': 'django.db.backends.sqlite3',
        'NAME': TMZ_DB_PATH,
        'CONN_MAX_AGE': 0,        # без длительных коннектов к SQLite
        'OPTIONS': {'timeout': 5} # на всякий случай
    },
}

DATABASE_ROUTERS = ['dashboard.dbrouters.CoreRouter']

LANGUAGE_CODE = 'ru'
TIME_ZONE = 'Europe/Moscow'
USE_I18N = True
USE_TZ = False

STATIC_URL = 'static/'
DEFAULT_AUTO_FIELD = 'django.db.models.AutoField'
MEDIA_URL = '/media/'
MEDIA_ROOT = os.path.join(BASE_DIR, 'media')
