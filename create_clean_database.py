import sqlite3
from pathlib import Path
from shutil import copy2


PROJECT_ROOT = Path(__file__).resolve().parent
SOURCE_DATABASE = PROJECT_ROOT / "fieldnote.db"
TEMPLATE_DATABASE = PROJECT_ROOT / "fieldnote-template.db"


def main():
    if not SOURCE_DATABASE.exists():
        raise FileNotFoundError(
            f"Исходная база данных не найдена: {SOURCE_DATABASE}"
        )

    copy2(SOURCE_DATABASE, TEMPLATE_DATABASE)
    with sqlite3.connect(TEMPLATE_DATABASE) as connection:
        table_names = [
            row[0]
            for row in connection.execute(
                """
                SELECT name
                FROM sqlite_master
                WHERE type = 'table' AND name NOT LIKE 'sqlite_%'
                """
            )
        ]
        for table_name in table_names:
            connection.execute(
                f'DELETE FROM "{table_name.replace(chr(34), chr(34) * 2)}"'
            )
        connection.execute("DELETE FROM sqlite_sequence")
        connection.commit()
        connection.execute("VACUUM")

        non_empty_tables = [
            table_name
            for table_name in table_names
            if connection.execute(
                f'SELECT EXISTS(SELECT 1 FROM "{table_name.replace(chr(34), chr(34) * 2)}")'
            ).fetchone()[0]
        ]
        if non_empty_tables:
            raise RuntimeError(
                f"Не удалось очистить таблицы: {', '.join(non_empty_tables)}"
            )
        print(
            *(f"{table_name}: 0" for table_name in table_names),
            sep="\n",
        )

    print(TEMPLATE_DATABASE)


if __name__ == "__main__":
    main()
