H5 Spectra -> OriginPro 2024 (v5)

Режим только один:
- одна книга Origin H5_Spectra;
- каждый H5-файл помещается в отдельный Sheet;
- имя Sheet берётся из имени файла (без расширения; Origin-совместимые символы);
- в каждом Sheet ровно три колонки: A=Energy, B=TEY Current, C=TFY Total counts;
- два независимых графика на каждый Sheet: A-B (TEY) и A-C (TFY).

Сборка EXE:
1. Замените h5_to_origin.py и файлы сборки в своём GitHub-репозитории.
2. Commit changes / Push.
3. Откройте Actions и скачайте артефакт H5_Spectra_to_Origin_2024-Windows.

Важно: код использует Origin COM Automation и метод Execute, который уже устранил предыдущую ошибку LT_execute. Автоматическое создание листов/графиков требует проверки на установленном OriginPro 2024; в этой среде OriginPro недоступен.
