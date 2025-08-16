import json
import sqlite3


class Cemetery:
    def __init__(self):
        with open('setting.json', 'r') as file:
            data = json.load(file)
            self.__db_name = data["db_name"]
        self.__conn = sqlite3.connect(self.__db_name)
        self.__cursor = self.__conn.cursor()
        self.__cursor.execute("PRAGMA foreign_keys = ON")
        self._create_table()

    def _create_table(self):
        """Создает таблицу, если она не существует"""
        self.__cursor.execute('''
            CREATE TABLE IF NOT EXISTS cemeteries (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT,
                coordinates TEXT,
                location TEXT NOT NULL,
                square REAL,
                ready INTEGER,
                photo text
            )
        ''')
        self.__conn.commit()

    def add_cemetery(self, name, coordinates=None, location=None, square=None, ready=False, photo=None):
        """Добавляет новое кладбище"""
        self.__cursor.execute(
            "INSERT INTO cemeteries (name, coordinates, location, square, ready, photo) VALUES (?, ?, ?, ?, ?)",
            (name, coordinates, location, square, ready, photo)
        )
        self.__conn.commit()
        return self.__cursor.lastrowid

    def get_cemetery(self, cemetery_id):
        """Получает запись о кладбище по ID"""
        self.__cursor.execute(
            "SELECT id, name, coordinates, location, square, ready, photo FROM cemeteries WHERE id = ?",
            (cemetery_id,)
        )
        return self.__cursor.fetchone()

    def get_all_cemeteries(self):
        """Получает все записи о кладбищах"""
        self.__cursor.execute(
            "SELECT id, name, coordinates, location, square, ready, photo FROM cemeteries"
        )
        return self.__cursor.fetchall()

    def update_cemetery(self, cemetery_id, name=None, coordinates=None, location=None, square=None, ready=False, photo=None):
        """Обновляет данные кладбища"""
        updates = []
        params = []

        if name:
            updates.append("name = ?")
            params.append(name)
        if coordinates:
            updates.append("coordinates = ?")
            params.append(coordinates)
        if location:
            updates.append("location = ?")
            params.append(location)
        if square:
            updates.append("square = ?")
            params.append(square)
        if ready:
            updates.append("ready = ?")
            params.append(ready)
        if photo:
            updates.append("photo = ?")
            params.append(photo)

        if not updates:
            return False

        params.append(cemetery_id)
        query = f"UPDATE cemeteries SET {', '.join(updates)} WHERE id = ?"

        self.__cursor.execute(query, tuple(params))
        self.__conn.commit()
        return self.__cursor.rowcount > 0

    def delete_cemetery(self, cemetery_id):
        """Удаляет кладбище по ID"""
        self.__cursor.execute(
            "DELETE FROM cemeteries WHERE id = ?",
            (cemetery_id,)
        )
        self.__conn.commit()
        return self.__cursor.rowcount > 0

    def search_by_name(self, name_fragment):
        """Поиск кладбищ по фрагменту названия"""
        self.__cursor.execute(
            "SELECT id, name, coordinates, location, square, ready, photo FROM cemeteries WHERE name LIKE ?",
            (f'%{name_fragment}%',)
        )
        return self.__cursor.fetchall()

    def get_regions_by_cemetery(self, cemetery_id):
        """Получает все регионы на кладбище"""
        self.__cursor.execute(
            "SELECT * FROM regions WHERE id_cemetery = ?",
            (cemetery_id,)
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
    db = Cemetery()
    # for region in db.get_regions_by_cemetery(1):
    #     print(region[:7])
    # db.add_cemetery(name='с. Молдовановка, ул. Дорожная, 9Б', square=0.76, location='с. Молдовановка, ул. Дорожная, 9Б')
    # db.add_cemetery(name='с. Бжид', square=0.45, location='с. Бжид')
    # db.add_cemetery(name='пгт. Джубга', square=3.38, location='пгт. Джубга')
    # db.add_cemetery(name='пгт. Джубга, ул. Советская', square=0.55, location='пгт. Джубга, ул. Советская')
    # db.add_cemetery(name='с. Горское', square=0.8, location='с. Горское')
    # db.add_cemetery(name='с. Дефановка', square=1.51, location='с. Дефановка')
    # db.add_cemetery(name='Восточное', square=1, location='с. Тенгинка (восточное)')
    # db.add_cemetery(name='Северное', square=1.62, location='с. Тенгинка (северное)')
    # db.add_cemetery(name='г. Туапсе, ул. Бондаренко', square=8.79, location='г. Туапсе, ул. Бондаренко')
    # db.add_cemetery(name='г. Туапсе, ул. Калараша', square=18, location='г. Туапсе, ул. Калараша')
    # db.add_cemetery(name='с. Небуг', square=1.53, location='с. Небуг')
    # db.add_cemetery(name='Нижнее', square=1.5, location='а. Агуй-Шапсуг (нижнее)')
    # db.add_cemetery(name='с. Дзеберкой', square=2.32, location='с. Дзеберкой')
    # db.add_cemetery(name='п/п Весна', square=0.6, location='п/п Весна')
    # db.add_cemetery(name='с. Ольгинка, мкр. Ореховая роща', square=2.79, location='с. Ольгинка, мкр. Ореховая роща')
    # db.add_cemetery(name='пгт. Новомихайловский, ул. Колхозная, 80/1', square=7.65, location='пгт. Новомихайловский, ул. Колхозная, 80/1')
    # db.add_cemetery(name='с. Георгиевское, в районе дома № 2', square=1.16, location='с. Георгиевское, в районе дома № 2')
    # db.add_cemetery(name='с. Анастасиевка, ул. Бамовская', square=0.53, location='с. Анастасиевка, ул. Бамовская')
    # db.add_cemetery(name='п. Октябрьский 1', square=0.56, location='п. Октябрьский 1')
    # db.add_cemetery(name='п. Октябрьский 2', square=1.28, location='п. Октябрьский 2')
    # db.add_cemetery(name='п. Октябрьский 3', square=1, location='п. Октябрьский 3')
    # db.add_cemetery(name='х. Папоротный', square=0.23, location='х. Папоротный')
    # db.add_cemetery(name='с. Гойтх', square=0.68, location='с. Гойтх')
    # db.add_cemetery(name='с. Шаумян', square=2.3, location='с. Шаумян')
    # db.add_cemetery(name='х. Шубинка, ул. Центральная', square=0.15, location='х. Шубинка, ул. Центральная')

    #
    # print(db.get_cemetery(1))
    # db.delete_cemetery(3)
    # print(db.search_by_name("Восточное"))
    # for cemetery in db.get_all_cemeteries():
    #     print(cemetery)