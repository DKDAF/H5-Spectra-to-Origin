H5 SPECTRA -> ORIGIN 2024

ВАЖНО
Программа основана на предоставленном исходнике первой рабочей версии.
Сохранены обращения к Origin:
- win32com.client.Dispatch("Origin.ApplicationSI")
- origin.CreatePage(...)
- origin.LT_execute(...)
- origin.PutWorksheet(book_name, vector, 0, column)

Автоматическое построение графиков отключено.

ИЗВЛЕКАЕМЫЕ ДАННЫЕ
Из каждого HDF5:
  entry/tey_sample_data/energy       -> Energy (X)
  entry/tey_sample_data/Current      -> TEY Current (Y)
  entry/tfy_sample_data/energy       -> проверка совпадения Energy
  entry/tfy_sample_data/Total counts -> TFY Total counts (Y)

РЕЖИМЫ
1) Одна книга Origin:
   - создаётся одна книга H5_Spectra_All;
   - каждый H5 помещается на отдельный новый Sheet;
   - на каждом Sheet ровно три столбца:
     A = Energy, B = TEY Current, C = TFY Total counts.

2) Отдельная книга для каждого H5:
   - для каждого файла создаётся новая книга Origin;
   - в книге один лист и три столбца A/B/C;
   - книга сохраняется в выбранную папку как <имя исходного H5>.ogwu.
   - существующие файлы с тем же именем заменяются только после того,
     как Origin успешно создал временный файл.

ГРАФИКИ
Не создаются автоматически.

СБОРКА EXE (Windows)
Вариант A — локально:
1. Установите 64-разрядный Python 3.11.
2. Установите Origin 2024 с зарегистрированным COM Automation Server.
3. Распакуйте файлы в одну папку.
4. Запустите build_exe.bat.
5. EXE появится в dist\H5_Spectra_to_Origin.exe.

Вариант B — GitHub Actions:
Используйте файл .github/workflows/build-windows.yml.
Загрузите h5_to_origin.py, requirements.txt и workflow в репозиторий,
затем запустите workflow или отправьте commit в ветку main.
Скачайте артефакт H5_Spectra_to_Origin-Windows.

ПРИМЕЧАНИЯ
- В режиме 1 имя листа формируется из имени H5-файла. Из-за ограничений Origin
  недопустимые символы заменяются на подчёркивания, длина имени ограничивается 32 знаками.
- В режиме 2 отдельные книги сохраняются в формате Origin Workbook .ogwu.
- Если TEY Energy и TFY Energy не совпадают, файл пропускается.
- COM-вызовы и LabTalk оставлены в стиле исходной рабочей версии, но новая
  логика создания листов и сохранения отдельных книг требует проверки на
  установленном OriginPro 2024.
