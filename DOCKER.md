# Docker-запуск

Проект запускается как локальный сервис через Docker Compose:

- `mssql` — Microsoft SQL Server 2019 Developer с постоянным volume `modul_mssql_data`;
- `web` — веб-интерфейс модуля на Python/Flask.

## Команды

```bash
./start
```

Поднимает Docker Desktop при необходимости, запускает SQL Server, восстанавливает
backup `Academia_Thursday_Clean.bak` при первом запуске, создает SQL-логин
приложения и открывает веб-сервис на `http://127.0.0.1:8000`.

```bash
./refresh
```

Обновляет Docker-образ веб-приложения, подтягивает образ SQL Server и
перезапускает сервисы.

```bash
./stop
```

Останавливает контейнеры `modul-web` и `modul-mssql`, но не удаляет volume с
базой.

## Переменные

По умолчанию используется backup:

```text
/Users/fil/Desktop/general/Academia_Thursday_Clean.bak
```

Если файл лежит в другом месте:

```bash
BACKUP_PATH=/path/to/Academia.bak ./start
```

Если порт `8000` занят:

```bash
APP_PORT=8010 ./start
```

## Конфиги

Ручное редактирование Docker-конфига не требуется. `./start` генерирует
`.runtime/config.ini` из локального `config.ini` и меняет адрес SQL Server на
контейнерный `mssql,1433`.

Локальные файлы с паролями и runtime-конфигами исключены из git:

- `config.ini`;
- `.mssql-sa-password`;
- `.runtime/`;
- `config.docker.ini`.

## Управление

```bash
./stop
docker compose -p modul ps
docker compose -p modul logs -f web
docker compose -p modul logs -f mssql
docker compose -p modul down
```

Команда `down` останавливает контейнеры, но не удаляет volume с базой. Данные
остаются в `modul_mssql_data`.
