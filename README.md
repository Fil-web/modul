# Модуль выгрузки данных АСУ "ВУЗ" в ФИС ГИА и приема

Проект формирует два Excel-файла:

- `student_cards_YYYYMMDD.xlsx` — шаблон "Студенческий билет / Записи ГИР ВУ";
- `grade_books_YYYYMMDD.xlsx` — шаблон "Зачётная книжка".

Ключевые идентификаторы для сопоставления записей в ФИС: `СНИЛС` и `gradeBookNumber`.

## Установка

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

Для подключения к MS SQL Server также должен быть установлен ODBC-драйвер Microsoft SQL Server, например `ODBC Driver 18 for SQL Server`.

## Настройка

Скопируйте пример конфигурации и укажите параметры своей БД:

```bash
cp config.ini.example config.ini
```

Основные параметры находятся в секциях:

- `[database]` — сервер, база данных, способ авторизации или готовая `connection_string`;
- `[paths]` — папка выгрузки, лог ошибок, опциональные Excel-шаблоны;
- `[export]` — режим выгрузки, формат дат и способ получения оценок;
- `[database_dump]` — параметры выгрузки таблиц базы в один Excel-файл;
- `[validation]` — строгость проверки данных.

Для базы Microsoft SQL Server 2019 `Academia` можно оставить режим:

```ini
[database]
server = localhost
database = Academia
trusted_connection = yes

[export]
mode = database_dump

[database_dump]
enabled = true
output_file = academia_dump_{date}.xlsx
include_tables =
exclude_tables =
row_limit = 0
```

В режиме `database_dump` модуль получает список пользовательских таблиц из `sys.tables` и выгружает каждую таблицу на отдельный лист Excel. Если нужно выгрузить только часть таблиц, заполните `include_tables` именами таблиц или `schema.table`; `row_limit = 0` означает без лимита.

## Запуск

```bash
python export_fis.py --config config.ini
```

После выполнения файлы будут созданы в папке `output`, а ошибки валидации будут записаны в `errors.log`.

## Запуск через браузер

Для визуального наблюдения за процессом запустите локальный веб-интерфейс:

```bash
python web_app.py --host 127.0.0.1 --port 8000
```

Откройте в браузере:

```text
http://127.0.0.1:8000
```

На странице можно проверить `config.ini`, запустить выгрузку, наблюдать текущий этап обработки, увидеть итоговую сводку и открыть созданные Excel-файлы или `errors.log`.

## Запуск сервисом через Docker

```bash
./start
```

Команда поднимает SQL Server 2019 и веб-интерфейс через Docker Compose. При первом запуске база `academia` восстанавливается из backup-файла, затем сервис доступен по адресу:

```text
http://127.0.0.1:8000
```

Для обновления контейнеров и пересборки веб-приложения:

```bash
./refresh
```

Для остановки сервисов без удаления базы:

```bash
./stop
```

### Настройка базы без редактирования config.ini

Во вкладке `Конфигурация` выберите режим подключения, заполните поля и нажмите `Сохранить и проверить`. Приложение само обновит секцию `[database]` в `config.ini` и сразу проверит доступ к базе.

Доступные режимы:

- `Локальный сервис` — SQL Server на этом компьютере, например Docker-контейнер на `localhost,1433`;
- `Статический IP/порт` — сервер с постоянным IP или DNS-именем и TCP-портом;
- `DHCP / имя компьютера` — подключение по имени компьютера или экземпляру вроде `SQLEXPRESS`, когда IP может меняться;
- `SERVER вручную` — прямое значение ODBC `SERVER`;
- `Connection string` — готовая полная строка подключения.

## Что проверяется перед выгрузкой

- СНИЛС не пустой.
- Номер зачётной книжки не пустой.
- Фамилия, имя и, при строгой настройке, отчество не пустые.
- Даты корректно распознаются в форматах `YYYY-MM-DD`, `DD.MM.YYYY`, `YYYY-MM-DD HH:MM:SS`, `DD.MM.YYYY HH:MM:SS`.
- Для строк зачётной книжки проверяются дисциплина, оценка, семестр и дата.

Если запись не проходит проверку, программа пишет ошибку в лог и продолжает обработку остальных данных.

## Пример SQL-запроса с JOIN и агрегацией оценок

Этот запрос можно использовать как основу для отчета или альтернативной выгрузки одним набором данных. В рабочей программе оценки выгружаются отдельными строками, чтобы соответствовать шаблону "Зачётная книжка".

```sql
SELECT
    s.id AS studentId,
    s.lastName,
    s.firstName,
    s.middleName,
    s.snils,
    s.birthDate,
    s.studentCardNumber,
    s.gradeBookNumber,
    si.course,
    si.groupNumber,
    si.specializationCode,
    si.specializationName,
    si.educationForm,
    si.enrollmentDate,
    si.orderNumber,
    si.orderDate,
    STRING_AGG(
        CONCAT(
            gr.semester,
            ' семестр: ',
            gr.disciplineName,
            ' — ',
            gr.grade,
            ' (',
            CONVERT(varchar(10), gr.date, 104),
            ')'
        ),
        '; '
    ) WITHIN GROUP (ORDER BY gr.semester, gr.date, gr.disciplineName) AS gradesSummary
FROM Students AS s
LEFT JOIN StudyInfo AS si
    ON si.studentId = s.id
LEFT JOIN GradeRecords AS gr
    ON gr.studentId = s.id
GROUP BY
    s.id,
    s.lastName,
    s.firstName,
    s.middleName,
    s.snils,
    s.birthDate,
    s.studentCardNumber,
    s.gradeBookNumber,
    si.course,
    si.groupNumber,
    si.specializationCode,
    si.specializationName,
    si.educationForm,
    si.enrollmentDate,
    si.orderNumber,
    si.orderDate
ORDER BY
    s.lastName,
    s.firstName,
    s.middleName;
```

Если `STRING_AGG ... WITHIN GROUP` не поддерживается вашей версией SQL Server, можно оставить выгрузку оценок через хранимую процедуру `sp_GetStudentGrades` или прямой запрос к `GradeRecords`.

## Адаптация под реальную БД

В файле `export_fis.py` обычно нужно изменить только SQL в функциях:

- `fetch_students()` — получение основных сведений об обучающихся;
- `fetch_grades_for_student()` — получение дисциплин и оценок.

Остальная логика — валидация, логирование и формирование Excel — не зависит от конкретной структуры БД.
