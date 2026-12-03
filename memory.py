
import json
import os

MEMORY_FILE = "./data/memory.json"


def save_memory(content):

    os.makedirs("./data", exist_ok=True)

    if os.path.exists(MEMORY_FILE):

        with open(MEMORY_FILE, "r", encoding="utf-8") as file:
            memories = json.load(file)

    else:
        memories = []

    memories.append(content)

    with open(MEMORY_FILE, "w", encoding="utf-8") as file:
        json.dump(
            memories,
            file,
            ensure_ascii=False,
            indent=4
        )


def load_memory():

    if not os.path.exists(MEMORY_FILE):
        return []

    with open(MEMORY_FILE, "r", encoding="utf-8") as file:
        return json.load(file)
