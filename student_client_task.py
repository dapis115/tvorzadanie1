# -*- coding: utf-8 -*-
"""
Клиент блокчейн-сети на ООП: блок с фамилией и группой студента,
Proof-of-Work и отправка блока на сервер преподавателя.

Классы:
    Block        — один блок цепочки (данные, хэш, майнинг);
    StudentClient — общение с сервером и добавление блока в цепочку.

Запуск:
    pip install requests
    python student_client_task.py
"""
import hashlib
import time

import requests


class Block:
    """Один блок цепочки. Хранит данные и умеет считать свой хэш и майнить."""

    NUM_ZEROS = 4   # сложность Proof-of-Work (должно совпадать с сервером)

    def __init__(self, index, surname, group, prev_hash,
                 message="Привет, блокчейн!", timestamp=None, nonce=0):
        # поля блока уже заданы — трогать не нужно
        self.index = index
        self.surname = surname
        self.group = group
        self.message = message
        self.prev_hash = prev_hash
        self.timestamp = timestamp if timestamp is not None else time.time()
        self.nonce = nonce
        self.hash = None

    @property
    def data(self):
        """Данные блока одной строкой (фамилия, группа, сообщение). НЕ менять формат!"""
        return f"{self.surname}, группа {self.group} — {self.message}"

    def header(self):
        """Заголовок для хэширования. Формат ДОЛЖЕН совпадать с сервером — не менять."""
        return f"{self.index}|{self.prev_hash}|{self.data}|{self.timestamp}|{self.nonce}"

    def calc_hash(self):
        """Вернуть SHA-256 (hexdigest) от заголовка блока в кодировке utf-8."""
        return hashlib.sha256(self.header().encode("utf-8")).hexdigest()

    def mine(self):
        """Proof-of-Work: подобрать nonce, пока хэш не начнётся с 4 нулей."""
        target = "0" * Block.NUM_ZEROS
        while True:
            candidate = self.calc_hash()
            if candidate.startswith(target):
                self.hash = candidate
                return self.nonce, self.hash
            self.nonce += 1

    def to_dict(self):
        """Собрать словарь со всеми полями, которые ожидает сервер."""
        return {
            "index": self.index,
            "timestamp": self.timestamp,
            "data": self.data,
            "surname": self.surname,
            "group": self.group,
            "prev_hash": self.prev_hash,
            "nonce": self.nonce,
            "hash": self.hash,
        }


class StudentClient:
    """Клиент студента: общается с сервером преподавателя и присоединяет блок."""

    def __init__(self, server_url, surname, group):
        url = server_url.strip().rstrip("/")
        if not url.startswith("http://") and not url.startswith("https://"):
            url = "http://" + url
        self.server = url
        self.surname = surname
        self.group = group

    def get_last_block(self):
        """GET /last_block — последний блок цепочки (готовый метод)."""
        return requests.get(f"{self.server}/last_block", timeout=10).json()

    def create_block(self, last, message):
        """Создать объект Block, следующий за блоком last.

        index и prev_hash берутся из последнего блока, фамилия и группа —
        из клиента. Здесь применены и позиционные, и именованные аргументы:
        первые четыре параметра передаются позиционно, message — по имени.
        """
        return Block(last["index"] + 1, self.surname, self.group,
                     last["hash"], message=message)

    def submit(self, block):
        """Отправить блок на сервер POST /add_block и вернуть (status_code, JSON)."""
        response = requests.post(f"{self.server}/add_block",
                                 json=block.to_dict(), timeout=10)
        return response.status_code, response.json()

    def show_chain(self):
        """Показать текущую цепочку преподавателя (готовый метод)."""
        chain = requests.get(f"{self.server}/chain", timeout=10).json()["chain"]
        print("\nТекущая цепочка преподавателя:")
        for b in chain:
            who = "ГЕНЕЗИС" if b["index"] == 0 else f"{b['surname']} (гр. {b['group']})"
            print(f"  #{b['index']:>2}  {who:<30} hash={b['hash'][:12]}…  prev={b['prev_hash'][:12]}…")

    def run(self, message="Привет, блокчейн!"):
        """Главный сценарий (готов). Он вызывает ваши методы create_block/mine/submit."""
        print(f"Подключаюсь к {self.server}  как  {self.surname} (гр. {self.group})")
        for attempt in range(1, 6):
            last = self.get_last_block()
            block = self.create_block(last, message)
            print(f"[Попытка {attempt}] Майнинг блока #{block.index} … "
                  f"(ищем хэш с {Block.NUM_ZEROS} нулями)")
            nonce, h = block.mine()
            print(f"  Найден nonce={nonce}, hash={h[:20]}…  отправляем преподавателю…")
            status, res = self.submit(block)
            if res.get("accepted"):
                print(f"\n✔ БЛОК ПРИНЯТ! Ваш блок #{res['index']} добавлен в цепочку. "
                      f"Длина цепочки: {res['chain_length']}.")
                break
            print(f"✖ Блок отклонён: {res.get('reason')}")
            if status == 409 and "last_block" in res:
                print("  Цепочка изменилась — перемайниваем…")
                continue
            break
        self.show_chain()


if __name__ == "__main__":
    # Именованные (keyword) аргументы — при создании клиента:
    client = StudentClient(server_url="http://127.0.0.1:5000",
                           surname="Тарасов", group="КИС-01-22")
    # Неименованный (позиционный) аргумент — при вызове метода:
    client.run("Мой блок на ООП")
