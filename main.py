import os
import time
from win32com.client import Dispatch

# --- НАСТРОЙКИ ---
DEVICE_NAME = "HONOR 20 LITE"
STORAGE_NAME = "Внутренняя память" 
BASE_DESTINATION = r"C:\Honor"

TASKS = [
    {"source": ["DCIM", "Camera"], "dest_folder": "Camera"},
    {"source": ["Pictures", "Screenshots"], "dest_folder": "Screenshots"},
    {"source": ["DCIM", "TheoTown"], "dest_folder": "Screenshots"}
]

def get_item_by_name(folder_obj, name):
    for item in folder_obj.Items():
        if item.Name == name:
            return item
    return None

def main():
    shell = Dispatch("Shell.Application")
    computer = shell.Namespace(17)

    print(f"--> Ищу телефон: {DEVICE_NAME}...")
    phone_item = get_item_by_name(computer, DEVICE_NAME)
    if not phone_item:
        print(f"!!! Телефон не найден. Проверьте кабель.")
        return
    phone_folder = phone_item.GetFolder

    print(f"--> Ищу хранилище: {STORAGE_NAME}...")
    storage_item = get_item_by_name(phone_folder, STORAGE_NAME)
    if not storage_item:
        print(f"!!! Диск не найден.")
        return
    storage_folder = storage_item.GetFolder

    for task in TASKS:
        local_dest_path = os.path.join(BASE_DESTINATION, task["dest_folder"])
        if not os.path.exists(local_dest_path):
            os.makedirs(local_dest_path)
        
        dest_shell = shell.Namespace(local_dest_path)
        current_mtp_folder = storage_folder
        
        # Поиск папки
        found_path = True
        for sub in task['source']:
            item = get_item_by_name(current_mtp_folder, sub)
            if item:
                current_mtp_folder = item.GetFolder
            else:
                found_path = False
                break
        
        if not found_path:
            continue

        items = current_mtp_folder.Items()
        total_items = items.Count
        print(f"\nПапка {'/'.join(task['source'])}: {total_items} файлов.")

        copied_count = 0
        skipped_count = 0

        # Сюда можно добавить фильтр по расширению, если копируем не всё подряд
        # Но для скорости берем всё
        
        for i, item in enumerate(items):
            file_name = item.Name
            local_file_check = os.path.join(local_dest_path, file_name)
            
            # Быстрая проверка существования
            if os.path.exists(local_file_check):
                # Пропускаем без проверки размера для макс. скорости (если уверены, что битых файлов нет)
                # Или проверяем размер, если важно качество
                if os.path.getsize(local_file_check) > 0:
                    skipped_count += 1
                    continue

            try:
                # Вывод в консоль тормозит процесс! 
                # Выводим статус только каждые 50 файлов для скорости
                if i % 50 == 0:
                    print(f"[{i}/{total_items}] Копирование...")

                # Флаги: 4 (NoProgress) | 16 (YesToAll) | 1024 (No UI Error)
                dest_shell.CopyHere(item, 4 | 16 | 1024)
                
                # --- АГРЕССИВНЫЕ ТАЙМИНГИ ---
                # 0.01 сек - почти мгновенно, но дает потоку переключиться
                time.sleep(0.01) 
                
                copied_count += 1
                
                # Раз в 100 файлов даем контроллеру USB чуть "продышаться", 
                # иначе буфер телефона переполнится
                if copied_count % 100 == 0:
                    time.sleep(0.5)

            except Exception:
                # Игнорируем ошибки для скорости, идем дальше
                pass

        print(f"Готово: +{copied_count}, пропущено {skipped_count}")

    print("\nЗАВЕРШЕНО.")

if __name__ == "__main__":
    main()