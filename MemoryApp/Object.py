import sqlite3
class Object:
    def __init__(self, name, location):
        self.__name = name
        self.__coordinates = location
        self.__conn = sqlite3.connect(self.__db_name)
        self.__cursor = self.__conn.cursor()
        self._create_table()

    def _create_table(self):

        self.__cursor.execute('''
                    CREATE TABLE IF NOT EXISTS objects (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        cemetery TEXT
                        name TEXT,
                        coordinates TEXT,
                        location TEXT,
                        photo TEXT
                        
                    )
                ''')



    def get(self):
        return {"name": self.__name, "Location": self.__coordinates}

    def load_to_db(self):

        pass


if __name__ == "__main__":
    object_ = Object(name="", location="")
    object_.load_to_db()
    print(object_.get())