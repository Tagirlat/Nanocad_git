import sqlite3
import json

class Region:
    def __init__(self):
        with open('setting.json', 'r') as file:
            data = json.load(file)
            self.__db_name = data["db_name"]
        self.__conn = sqlite3.connect(self.__db_name)
        self.__cursor = self.__conn.cursor()
        self._create_table()

    def _create_table(self):
        """Создает таблицу, если она не существует"""
        self.__cursor.execute('''
            CREATE TABLE IF NOT EXISTS regions (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT,
                id_cemetery INTEGER NOT NULL,
                coordinate_1 TEXT,
                coordinate_2 TEXT,
                coordinate_3 TEXT,
                coordinate_4 TEXT,
                ready INTEGER,
                photo BLOB,
                FOREIGN KEY (id_cemetery) 
                    REFERENCES cemeteries(id)
                    ON DELETE CASCADE
            )
        ''')
        self.__conn.commit()

    def add_region(self, name, id_cemetery, coordinate_1=None, coordinate_2=None, coordinate_3=None,
                   coordinate_4=None, ready=False, photo=None):
        """Добавляет новый регион"""
        self.__cursor.execute(
            "INSERT INTO regions (name, id_cemetery, coordinate_1, coordinate_2, coordinate_3, coordinate_4,"
            " ready, photo) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
            (name, id_cemetery, coordinate_1,  coordinate_2, coordinate_3, coordinate_4, ready, photo)
        )
        self.__conn.commit()
        return self.__cursor.lastrowid

    def get_region(self, region_id):
        """Получает запись о регионе по ID"""
        self.__cursor.execute(
            "SELECT id, name, id_cemetery, coordinate_1, coordinate_2, coordinate_3, coordinate_4,"
            " ready, photo FROM regions WHERE id = ?",
            (region_id, )
        )
        return self.__cursor.fetchone()

    def get_all_regions(self):
        """Получает все записи о регионах"""
        self.__cursor.execute(
            "SELECT id, name, id_cemetery, coordinate_1, coordinate_2, coordinate_3, coordinate_4,"
            " ready, photo FROM regions"
        )
        return self.__cursor.fetchall()

    def update_region(self, id_, name=None, id_cemetery=None, coordinate_1=None, coordinate_2=None, coordinate_3=None,
                   coordinate_4=None, ready=False, photo=None):
        """Обновляет данные региона"""
        updates = []
        params = []

        if name:
            updates.append("name = ?")
            params.append(name)
        if id_cemetery:
            updates.append("id_cemetery = ?")
            params.append(id_cemetery)
        if coordinate_1:
            updates.append("coordinate_1 = ?")
            params.append(coordinate_1)
        if coordinate_2:
            updates.append("coordinate_2 = ?")
            params.append(coordinate_2)
        if coordinate_3:
            updates.append("coordinate_3 = ?")
            params.append(coordinate_3)
        if coordinate_4:
            updates.append("coordinate_4 = ?")
            params.append(coordinate_4)
        if ready:
            updates.append("ready = ?")
            params.append(ready)
        if photo:
            updates.append("photo = ?")
            params.append(photo)

        if not updates:
            return False

        params.append(id_)
        query = f"UPDATE regions SET {', '.join(updates)} WHERE id = ?"

        self.__cursor.execute(query, tuple(params))
        self.__conn.commit()
        return self.__cursor.rowcount > 0

    def delete_region(self, region_id):
        """Удаляет регион по ID"""
        self.__cursor.execute(
            "DELETE FROM regions WHERE id = ?",
            (region_id,)
        )
        self.__conn.commit()
        return self.__cursor.rowcount > 0

    def search_by_name(self, name_fragment):
        """Поиск региона по фрагменту названия"""
        self.__cursor.execute(
            "SELECT id, name, id_cemetery, coordinate_1, coordinate_2, coordinate_3, coordinate_4,"
            " ready, photo FROM regions WHERE name LIKE ?",
            (f'%{name_fragment}%',)
        )
        return self.__cursor.fetchall()

    def close(self):
        """Закрывает соединение с базой данных"""
        self.__conn.close()

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        self.close()

if __name__ == "__main__":
    db = Region()
    db.delete_region(3)
    # print(db.get_all_regions())
    # with open("Снимок экрана 2025-07-16 110025.png", 'rb') as file:
    #     blob_data = file.read()
    # db.add_region("F2", 1, "12/12", "12/12", "12/12", "12/12",
    #               False, blob_data)
    # for region in db.get_all_regions():
    #     print(region)
    # print(db.get_all_regions())
    # # print(db.get_region(1)[8])
    # with open("pic.png", 'wb') as file:
    #     file.write(db.get_region(3)[8])

