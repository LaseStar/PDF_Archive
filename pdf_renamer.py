import os
import shutil
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import subprocess
import tempfile
import threading
import pythoncom
import win32com.client
import win32wnet
import win32netcon
import socket
from datetime import datetime
import pywintypes
import img2pdf
from PIL import Image
import glob

# Сетевые настройки
now = datetime.now()
year = now.strftime("%Y")
month = now.strftime("%m")
day = now.strftime("%d")
network_path1 = r""
NETWORK_PATH = os.path.join(network_path1, year, month, day)
USERNAME = ""
PASSWORD = ""

# Варианты исследований для выпадающего списка (с заменой пробелов на подчеркивания)
RESEARCH_TYPES = [
    "Исследование_испражнений_ректальных_мазков_на_патогенную_и_условно_патогенную_киш_флору_чувств_к_антибиотикам",
    "Исследование_испражнений_ректальных_мазков_на_энтомопатогенную_группу_бактерий",
    "Исследование_микробиоценоза_кишечника_дисбактериоз",
    "Исследование_мокроты_нижние_дых_пути_класс_метод",
    "Исследование_мочи_автом_микробиологическицй_анализатор",
    "Исследование_мочи_класс_метод",
    "Исследование_отделяемого_глаза_уха_автом_анализатор",
    "Исследование_отделяемого_глаза_уха_класс_метод",
    "Исследование_отделяемого_из_зева_носа_на_стафилококк_класс_метод",
    "Исследование_отделяемого_урогенитального_тракта_уретра_половые_органы_класс_метод",
    "Микробиологические_методы_исследования_прочего_клин_материала_класс_метод",
    "Исследование_кала_на_яйца_гельминтов_методом_Като",
    "Исследование_соскоба_на_энтеробиоз_в_3х_препаратах",
    "Копрограмма",
    "Культуральное_исследование_на_ГН",
    "Культуральное_исследование_на_дерматофиты_и_дрожжеподобные_грибы",
    "Культуральное_исследование_на_дрожжеподобные_грибы_рода_Кандида",
    "Микроскопия_препаратов_нативного_материала_на_дерматофиты_и_дрожжеподобные_грибы",
    "МРП_на_сифилис",
    "Обнаружение_Demodex_foilorum_hominis_в_исследуемого_материала"
]

# Словарь для отображения (для отображения в интерфейсе с пробелами)
RESEARCH_DISPLAY_NAMES = {
    "Исследование_испражнений_ректальных_мазков_на_патогенную_и_условно_патогенную_киш_флору_чувств_к_антибиотикам":
        "Исследование испражнений ректальных мазков на патогенную и условно патогенную киш флору",
    "Исследование_испражнений_ректальных_мазков_на_энтомопатогенную_группу_бактерий":
        "Исследование испражнений ректальных мазков на энтомопатогенную группу бактерий",
    "Исследование_микробиоценоза_кишечника_дисбактериоз":
        "Исследование микробиоценоза кишечника",
    "Исследование_мокроты_нижние_дых_пути_класс_метод":
        "Исследование мокроты",
    "Исследование_мочи_автом_микробиологическицй_анализатор":
        "Исследование мочи автомат",
    "Исследование_мочи_класс_метод":
        "Исследование мочи классик",
    "Исследование_отделяемого_глаза_уха_автом_анализатор":
        "Исследование отделяемого глаза уха автомат",
    "Исследование_отделяемого_глаза_уха_класс_метод":
        "Исследование отделяемого глаза уха классик",
    "Исследование_отделяемого_из_зева_носа_на_стафилококк_класс_метод":
        "Исследование отделяемого из зева носа на стафилококк",
    "Исследование_отделяемого_урогенитального_тракта_уретра_половые_органы_класс_метод":
        "Исследование отделяемого урогенитального тракта",
    "Микробиологические_методы_исследования_прочего_клин_материала_класс_метод":
        "Микробиологические методы исследования прочего клин материала",
    "Исследование_кала_на_яйца_гельминтов_методом_Като":
        "Исследование кала на яйца гельминтов методом Като",
    "Исследование_соскоба_на_энтеробиоз_в_3х_препаратах":
        "Исследование соскоба на энтеробиоз",
    "Копрограмма":
        "Копрограмма",
    "Культуральное_исследование_на_ГН":
        "Культуральное исследование на ГН",
    "Культуральное_исследование_на_дерматофиты_и_дрожжеподобные_грибы":
        "Культуральное исследование на дерматофиты и дрожжеподобные грибы",
    "Культуральное_исследование_на_дрожжеподобные_грибы_рода_Кандида":
        "Культуральное исследование на дрожжеподобные грибы рода Кандида",
    "Микроскопия_препаратов_нативного_материала_на_дерматофиты_и_дрожжеподобные_грибы":
        "Микроскопия препаратов нативного материала на дерматофиты и дрожжеподобные грибы",
    "МРП_на_сифилис":
        "МРП",
    "Обнаружение_Demodex_foilorum_hominis_в_исследуемого_материала":
        "Обнаружение Demodex foilorum hominis в исследуемого материала"
}


def mount_network_drive():
    """Подключение сетевого диска с аутентификацией"""
    try:
        # Проверяем доступность хоста
        host = NETWORK_PATH.split('\\')[2]
        try:
            socket.gethostbyname(host)
        except socket.error:
            messagebox.showerror("Ошибка", f"Хост {host} недоступен")
            return False

        # Структура для сетевого ресурса
        net_resource = win32wnet.NETRESOURCE()
        net_resource.lpRemoteName = NETWORK_PATH
        net_resource.lpLocalName = None
        net_resource.dwType = win32netcon.RESOURCETYPE_ANY

        # Пытаемся подключиться
        win32wnet.WNetAddConnection2(
            net_resource,
            PASSWORD,
            USERNAME,
            0  # CONNECT_TEMPORARY
        )
        return True
    except pywintypes.error as e:
        if e.winerror == 1219:  # ERROR_SESSION_CREDENTIAL_CONFLICT
            # Уже подключено с другими учетными данными - переподключаемся
            try:
                unmount_network_drive()
                win32wnet.WNetAddConnection2(
                    net_resource,
                    PASSWORD,
                    USERNAME,
                    0
                )
                return True
            except Exception as e2:
                messagebox.showerror("Ошибка", f"Не удалось переподключиться: {str(e2)}")
                return False
        else:
            messagebox.showerror("Ошибка", f"Ошибка подключения: {e}")
            return False
    except Exception as e:
        messagebox.showerror("Ошибка", f"Ошибка подключения: {e}")
        return False


def unmount_network_drive():
    """Отключение сетевого диска"""
    try:
        win32wnet.WNetCancelConnection2(NETWORK_PATH, 0, True)
    except pywintypes.error as e:
        if e.winerror != 2250:  # ERROR_NOT_CONNECTED
            # Пробрасываем другие ошибки, кроме "сетевое подключение не существует"
            raise
    except Exception:
        pass  # Игнорируем все прочие исключения


def rename_and_copy_file():
    # Получение данных из интерфейса
    full_name = entry_name.get().strip()
    barcode = entry_barcode.get().strip()
    source_file = entry_file.get()
    research_type = getattr(combo_research, 'selected_value', combo_research.get())

    # Проверка заполненности полей
    if not all([full_name, barcode, source_file, research_type]):
        messagebox.showerror("Ошибка", "Все поля должны быть заполнены!")
        return

    # Проверка существования исходного файла
    if not os.path.exists(source_file):
        messagebox.showerror("Ошибка", f"Исходный файл не найден:\n{source_file}")
        return

    # Обработка ФИО
    name_parts = full_name.split()
    if len(name_parts) != 3:
        messagebox.showerror("Ошибка", "Введите Фамилию, Имя и Отчество через пробелы")
        return

    # Подключаемся к сетевой папке
    if not mount_network_drive():
        return

    # Формирование пути с текущей датой
    date_path = NETWORK_PATH

    # Формирование нового имени файла с типом исследования
    last_name, first_name, middle_name = name_parts
    new_filename = f"{last_name}_{first_name}_{middle_name}_{barcode}_{research_type}.pdf"
    destination_path = os.path.join(date_path, new_filename)

    try:
        # Копирование файла с новым именем в сетевую папку
        shutil.copy2(source_file, destination_path)

        # Запрос подтверждения на удаление
        confirm = messagebox.askyesno(
            "Подтверждение удаления",
            f"Файл успешно сохранён как:\n{destination_path}\n\n"
            "Удалить исходный файл?\n"
            f"{os.path.basename(source_file)}"
        )

        if confirm:
            os.remove(source_file)
            msg = f"Исходный файл успешно удален: {os.path.basename(source_file)}"
        else:
            msg = "Исходный файл сохранен"

        messagebox.showinfo("Успех",
                            f"Файл успешно сохранён как:\n{destination_path}\n\n{msg}")

        # Очистка полей ввода
        entry_name.delete(0, tk.END)
        entry_barcode.delete(0, tk.END)
        entry_file.delete(0, tk.END)
        combo_research.set('')  # Сброс выбора исследования

    except Exception as e:
        messagebox.showerror("Ошибка", f"Произошла ошибка:\n{str(e)}")
    finally:
        # Отключаем сетевой диск
        unmount_network_drive()


def select_file():
    file_path = filedialog.askopenfilename(
        filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")]
    )
    if file_path:
        entry_file.delete(0, tk.END)
        entry_file.insert(0, file_path)


def merge_images_to_pdf(image_paths, output_pdf_path):
    """Объединяет несколько изображений в один PDF файл"""
    try:
        # Конвертируем изображения в PDF
        with open(output_pdf_path, "wb") as pdf_file:
            pdf_file.write(img2pdf.convert(image_paths))
        return True
    except Exception as e:
        messagebox.showerror("Ошибка", f"Ошибка при объединении в PDF: {str(e)}")
        return False


def scan_single_document():
    """Функция для сканирования одного документа"""

    def do_scan():
        temp_jpg_name = None
        temp_pdf_name = None

        try:
            # Проверяем наличие необходимых библиотек
            try:
                import img2pdf
                from PIL import Image
            except ImportError:
                status_label.config(text="Ошибка: отсутствуют библиотеки")
                messagebox.showerror(
                    "Ошибка",
                    "Для работы функции сканирования необходимо установить библиотеки:\n"
                    "pip install img2pdf Pillow"
                )
                return

            # Обновляем статус
            status_label.config(text="Подготовка к сканированию...")

            # Инициализируем COM
            pythoncom.CoInitialize()

            # Создаем объект WIA
            wia = win32com.client.Dispatch("WIA.CommonDialog")

            # Показываем диалог сканирования
            status_label.config(text="Запуск диалога сканирования...")

            # Генерируем уникальные имена для временных файлов
            with tempfile.NamedTemporaryFile(suffix='.jpg', delete=False) as temp_jpg:
                temp_jpg_name = temp_jpg.name
            temp_pdf_name = temp_jpg_name.replace('.jpg', '.pdf')

            # Выполняем сканирование
            image = wia.ShowAcquireImage(
                1,  # WIA_DEVICE_SCANNER
                1,  # WIA_INTENT_IMAGE_TYPE_COLOR
                1,  # WIA_BIAS_MINIMIZE_SIZE
                "{00000000-0000-0000-0000-000000000000}",  # Формат по умолчанию
                True,  # AlwaysSelectDevice: показывать диалог выбора устройства
                True,  # UseCommonUI: показывать интерфейс сканирования
                False  # CancelError: не генерировать ошибку при отмене
            )

            if image is None:
                status_label.config(text="Сканирование отменено")
                messagebox.showwarning("Предупреждение", "Сканирование отменено")
                return

            # Сохраняем изображение
            try:
                image.SaveFile(temp_jpg_name)
            except Exception as save_error:
                # Пробуем сохранить в другой формат, если JPG не поддерживается
                try:
                    temp_bmp_name = temp_jpg_name.replace('.jpg', '.bmp')
                    image.SaveFile(temp_bmp_name)
                    temp_jpg_name = temp_bmp_name
                except Exception as e:
                    raise Exception(f"Не удалось сохранить изображение: {str(e)}")

            # Обрабатываем изображение для уменьшения размера
            try:
                # Открываем изображение с помощью Pillow
                img = Image.open(temp_jpg_name)

                # Оптимизируем изображение
                img = img.convert('RGB')  # Конвертируем в RGB

                # Сохраняем с оптимизацией и уменьшенным качеством
                img.save(temp_jpg_name,
                         'JPEG',
                         quality=60,  # Уменьшаем качество до 60%
                         optimize=True,  # Включаем оптимизацию
                         progressive=True)  # Используем прогрессивный JPEG

            except Exception as img_error:
                print(f"Ошибка обработки изображения: {img_error}")

            # Конвертируем изображение в PDF с помощью img2pdf
            try:
                with open(temp_pdf_name, "wb") as pdf_file:
                    pdf_file.write(img2pdf.convert(temp_jpg_name))
            except Exception as e:
                raise Exception(f"Ошибка конвертации в PDF: {str(e)}")

            # Удаляем временный файл изображения
            if os.path.exists(temp_jpg_name):
                os.remove(temp_jpg_name)

            # Устанавливаем путь к файлу в интерфейсе
            entry_file.delete(0, tk.END)
            entry_file.insert(0, temp_pdf_name)

            status_label.config(text="Сканирование завершено")
            messagebox.showinfo("Успех", f"Документ отсканирован и сохранен как:\n{temp_pdf_name}")

        except Exception as e:
            status_label.config(text="Ошибка сканирования")
            messagebox.showerror("Ошибка сканирования", f"Произошла ошибка:\n{str(e)}")

            # Удаляем временные файлы в случае ошибки
            if temp_jpg_name and os.path.exists(temp_jpg_name):
                os.remove(temp_jpg_name)
            if temp_pdf_name and os.path.exists(temp_pdf_name):
                os.remove(temp_pdf_name)

        finally:
            try:
                pythoncom.CoUninitialize()
            except:
                pass
            scan_button.config(state=tk.NORMAL)

    # Запускаем сканирование в отдельном потоке
    scan_button.config(state=tk.DISABLED)
    threading.Thread(target=do_scan, daemon=True).start()


def scan_multiple_documents():
    """Функция для сканирования нескольких документов и объединения их в один PDF"""

    def do_scan():
        temp_image_paths = []
        scan_count = 0
        max_scans = 10  # Максимальное количество сканирований

        try:
            # Проверяем наличие необходимых библиотек
            try:
                import img2pdf
                from PIL import Image
            except ImportError:
                status_label.config(text="Ошибка: отсутствуют библиотеки")
                messagebox.showerror(
                    "Ошибка",
                    "Для работы функции сканирования необходимо установить библиотеки:\n"
                    "pip install img2pdf Pillow"
                )
                return

            # Инициализируем COM
            pythoncom.CoInitialize()

            # Создаем объект WIA
            wia = win32com.client.Dispatch("WIA.CommonDialog")

            status_label.config(text="Готов к сканированию. Нажмите 'Сканировать страницу'")

            while scan_count < max_scans:
                # Ждем команды от пользователя
                if not scan_active[0]:
                    break

                # Обновляем статус
                status_label.config(text=f"Сканирование страницы {scan_count + 1}...")

                # Выполняем сканирование
                image = wia.ShowAcquireImage(
                    1,  # WIA_DEVICE_SCANNER
                    1,  # WIA_INTENT_IMAGE_TYPE_COLOR
                    1,  # WIA_BIAS_MINIMIZE_SIZE
                    "{00000000-0000-0000-0000-000000000000}",  # Формат по умолчанию
                    True,  # AlwaysSelectDevice: показывать диалог выбора устройства
                    True,  # UseCommonUI: показывать интерфейс сканирования
                    False  # CancelError: не генерировать ошибку при отмене
                )

                if image is None:
                    status_label.config(text="Сканирование отменено")
                    break

                # Сохраняем изображение во временный файл
                with tempfile.NamedTemporaryFile(suffix='.jpg', delete=False) as temp_img:
                    temp_image_path = temp_img.name

                try:
                    image.SaveFile(temp_image_path)
                    temp_image_paths.append(temp_image_path)
                    scan_count += 1

                    # Спросим, хотим ли сканировать еще
                    if scan_count < max_scans:
                        status_label.config(
                            text=f"Отсканировано страниц: {scan_count}. Готов к сканированию следующей.")
                    else:
                        status_label.config(text=f"Достигнут лимит в {max_scans} страниц.")
                        break

                except Exception as save_error:
                    # Пробуем сохранить в другой формат, если JPG не поддерживается
                    try:
                        temp_bmp_path = temp_image_path.replace('.jpg', '.bmp')
                        image.SaveFile(temp_bmp_path)
                        temp_image_paths.append(temp_bmp_path)
                        scan_count += 1
                    except Exception as e:
                        raise Exception(f"Не удалось сохранить изображение: {str(e)}")

            # Если отсканировали хотя бы одну страницу
            if temp_image_paths:
                # Создаем временный PDF файл
                with tempfile.NamedTemporaryFile(suffix='.pdf', delete=False) as temp_pdf:
                    temp_pdf_path = temp_pdf.name

                # Объединяем изображения в PDF
                if merge_images_to_pdf(temp_image_paths, temp_pdf_path):
                    # Устанавливаем путь к файлу в интерфейсе
                    entry_file.delete(0, tk.END)
                    entry_file.insert(0, temp_pdf_path)

                    status_label.config(text=f"Сканирование завершено. Объединено {scan_count} страниц.")
                    messagebox.showinfo("Успех", f"Документы отсканированы и объединены в PDF:\n{temp_pdf_path}")

                # Удаляем временные файлы изображений
                for img_path in temp_image_paths:
                    if os.path.exists(img_path):
                        os.remove(img_path)

        except Exception as e:
            status_label.config(text="Ошибка сканирования")
            messagebox.showerror("Ошибка сканирования", f"Произошла ошибка:\n{str(e)}")

            # Удаляем временные файлы в случае ошибки
            for img_path in temp_image_paths:
                if os.path.exists(img_path):
                    os.remove(img_path)

        finally:
            try:
                pythoncom.CoUninitialize()
            except:
                pass
            scan_button.config(state=tk.NORMAL)
            multi_scan_button.config(state=tk.NORMAL)
            stop_scan_button.config(state=tk.DISABLED)
            scan_active[0] = False

    # Запускаем сканирование в отдельном потоке
    scan_active[0] = True
    scan_button.config(state=tk.DISABLED)
    multi_scan_button.config(state=tk.DISABLED)
    stop_scan_button.config(state=tk.NORMAL)
    threading.Thread(target=do_scan, daemon=True).start()


def stop_scanning():
    """Останавливает процесс сканирования"""
    scan_active[0] = False
    status_label.config(text="Сканирование прервано пользователем")


def on_research_select(event):
    display_value = combo_research.get()
    if display_value in reverse_display_map:
        # Сохраняем соответствующее значение с подчеркиваниями в атрибуте виджета
        combo_research.selected_value = reverse_display_map[display_value]


# Создание главного окна
root = tk.Tk()
root.title("PDF Renamer")
root.geometry("650x450")  # Увеличили размер окна для новых элементов
root.resizable(False, False)

# Глобальная переменная для управления процессом сканирования
scan_active = [False]

# Стилизация
style = ttk.Style()
style.configure("TButton", padding=6, font=('Arial', 10))
style.configure("TLabel", font=('Arial', 10))
style.configure("TEntry", font=('Arial', 10))
style.configure("TCombobox", font=('Arial', 10))

# Виджеты интерфейса
ttk.Label(root, text="Фамилия Имя Отчество:").pack(pady=(10, 5), padx=20, anchor="w")
entry_name = ttk.Entry(root, width=50)
entry_name.pack(padx=20, fill=tk.X)

ttk.Label(root, text="Штрих-код:").pack(pady=5, padx=20, anchor="w")
entry_barcode = ttk.Entry(root, width=50)
entry_barcode.pack(padx=20, fill=tk.X)

# Новое поле: выбор типа исследования
ttk.Label(root, text="Тип исследования:").pack(pady=5, padx=20, anchor="w")

# Создаем комбобокс с отображаемыми именами, но сохраняем значения с подчеркиваниями
display_values = [RESEARCH_DISPLAY_NAMES[rt] for rt in RESEARCH_TYPES]
combo_research = ttk.Combobox(root, width=50, values=display_values, state="readonly")
combo_research.pack(padx=20, fill=tk.X)

# Словарь для обратного отображения (из отображаемого имени в значение с подчеркиваниями)
reverse_display_map = {v: k for k, v in RESEARCH_DISPLAY_NAMES.items()}

# Привязываем обработчик изменения значения комбобокса
combo_research.bind("<<ComboboxSelected>>", on_research_select)

# Фрейм для выбора файла и сканирования
file_frame = ttk.Frame(root)
file_frame.pack(padx=20, pady=5, fill=tk.X)

entry_file = ttk.Entry(file_frame, width=40)
entry_file.pack(side=tk.LEFT, fill=tk.X, expand=True)

browse_button = ttk.Button(file_frame, text="Обзор...", width=10, command=select_file)
browse_button.pack(side=tk.RIGHT, padx=(5, 0))

# Кнопка сканирования одной страницы
scan_button = ttk.Button(file_frame, text="Сканировать", width=10, command=scan_single_document)
scan_button.pack(side=tk.RIGHT, padx=(5, 0))

# Фрейм для управления многократным сканированием
scan_control_frame = ttk.Frame(root)
scan_control_frame.pack(padx=20, pady=5, fill=tk.X)

multi_scan_button = ttk.Button(scan_control_frame, text="Многократное сканирование",
                               command=scan_multiple_documents)
multi_scan_button.pack(side=tk.LEFT, padx=(0, 5))

stop_scan_button = ttk.Button(scan_control_frame, text="Остановить",
                              command=stop_scanning, state=tk.DISABLED)
stop_scan_button.pack(side=tk.LEFT)

process_button = ttk.Button(root, text="Обработать файл", command=rename_and_copy_file)
process_button.pack(pady=20)

# Метка для отображения статуса сканирования
status_label = ttk.Label(root, text="Готов к работе", foreground="blue")
status_label.pack(pady=(5, 0))

# Информация о папке назначения
now = datetime.now()
year = now.strftime("%Y")
month = now.strftime("%m")
day = now.strftime("%d")
current_date_path = os.path.join(NETWORK_PATH, year, month, day)

dest_label = ttk.Label(
    root,
    text=f"Файлы будут сохраняться в: {current_date_path}",
    foreground="gray"
)
dest_label.pack(pady=(10, 0))

# Предупреждение об удалении исходного файла
warning_label = ttk.Label(
    root,
    text="Внимание: исходный файл будет удален после обработки!",
    foreground="red",
    font=('Arial', 9, 'bold')
)
warning_label.pack(pady=(10, 0))

# Запуск главного цикла
root.mainloop()