# Docker-запуск

Docker здесь нужен как стабильная замена локальному `.venv`: Python, зависимости и
ODBC Driver 18 устанавливаются внутри контейнера.

## Важные ограничения

- `localhost` внутри контейнера не указывает на Windows-хост. Для SQL Server на
  этом же компьютере используйте `host.docker.internal\SQLEXPRESS` или
  `host.docker.internal,1433`.
- `trusted_connection = yes` из Linux-контейнера обычно не работает без Kerberos.
  Для Docker-пути проще включить SQL-аутентификацию в SQL Server и создать
  отдельного пользователя для базы `Academia`.
- Пути к Excel-шаблонам должны быть контейнерными, например
  `/app/xlsx_templates/student_card.xlsx`.

## Подготовка

1. Скопируйте пример compose-файла:

   ```powershell
   Copy-Item docker-compose.example.yml docker-compose.yml
   ```

2. Скопируйте Docker-конфиг:

   ```powershell
   Copy-Item config.docker.ini.example config.docker.ini
   ```

3. Заполните в `config.docker.ini`:

   - `server`
   - `database`
   - `username`
   - `password`

4. Создайте папку `xlsx_templates` рядом с проектом и положите туда шаблоны:

   - `student_card.xlsx`
   - `grade_book.xlsx`

## Запуск

```powershell
docker compose up --build
```

Откройте:

```text
http://127.0.0.1:8000
```

Результаты будут появляться в папке `output` проекта.

## Быстрая диагностика SQL Server

Если контейнер не подключается к базе:

- проверьте, что в SQL Server включен TCP/IP;
- проверьте порт SQL Server, часто это `1433`, но у `SQLEXPRESS` может быть
  динамический порт;
- попробуйте в `config.docker.ini` заменить
  `host.docker.internal\SQLEXPRESS` на `host.docker.internal,1433`;
- убедитесь, что SQL-логин имеет права читать базу `Academia`.
