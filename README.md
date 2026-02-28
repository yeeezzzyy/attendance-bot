# 🎓 Бот учёта пропусков — деплой на Railway

## Шаги деплоя

### 1. Зарегистрируйся на Railway
Иди на https://railway.app и войди через GitHub.

### 2. Создай GitHub репозиторий
- Зайди на https://github.com/new
- Назови репозиторий `attendance-bot`
- Создай (приватный или публичный — неважно)

### 3. Загрузи файлы в репозиторий
Загрузи эти файлы:
- `bot.py`
- `requirements.txt`
- `Procfile`
- `railway.toml`

### 4. Создай проект в Railway
- New Project → Deploy from GitHub repo → выбери `attendance-bot`

### 5. Добавь PostgreSQL
- В проекте нажми `+ New` → `Database` → `PostgreSQL`
- Railway автоматически создаст переменную `DATABASE_URL`

### 6. Добавь переменные окружения
В настройках сервиса (Variables):
```
BOT_TOKEN=твой_токен_от_BotFather
```
`DATABASE_URL` добавится автоматически из PostgreSQL.

### 7. Деплой
Railway задеплоит бота автоматически. Готово!

## Резервное копирование
Данные хранятся в PostgreSQL на серверах Railway.
Для бэкапа: в Railway → Database → нажми `Connect` и используй pg_dump.
