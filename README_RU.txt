H5 SPECTRA -> ORIGIN 2024

Версия основана на предоставленном пользователем исходнике первой программы.
Сохранены Dispatch("Origin.ApplicationSI"), CreatePage и PutWorksheet.
LT_execute не используется. Для создания/переименования листов используется
COM-метод Execute с командами LabTalk.

ДАННЫЕ
Для каждого H5:
  A — Energy
  B — TEY Current
  C — TFY Total counts

Поддерживаются исходные узлы entry/tey_sample_data и entry/tfy_sample_data,
а также текущая структура:
  entry/instrument/monochromator/actual_excitation_energy
  entry/instrument/tey_sample_picoampermeter/tey_sample
  entry/instrument/tfy_ketek_detector/tfy_total_counts

РЕЖИМЫ
1. Одна книга Origin: каждый H5 — отдельный лист, три колонки на листе.
   Имя листа формируется из имени исходного файла (Origin-совместимый вариант).
2. Отдельный проект Origin на каждый H5: три колонки, сохранение в выбранную
   папку под исходным именем файла с расширением .opju. Существующие файлы
   не перезаписываются: добавляется суффикс _2, _3 и т.д.

Графики автоматически не строятся.

СБОРКА EXE
На Windows 11 x64 с Python 3.11 запустить build_exe.bat.
Готовый EXE: dist\H5_Spectra_to_Origin.exe

ВАЖНО
Новая версия проверена на синтаксис Python, но COM-операции создания листов
и сохранения OPJU нужно проверить на установленном OriginPro 2024.
Для первого теста используйте копию папки с 2 H5-файлами.
Режим импорта начинает новый проект Origin, поэтому перед запуском сохраните
открытый вручную проект, если в нём есть несохранённые изменения.
