H5 SPECTRA → ORIGIN 2024

ВАЖНО: исправлена структура под приложенный H5-файл.
Для него программа читает:
  X   = entry/instrument/monochromator/actual_excitation_energy
  TEY = entry/instrument/tey_sample_picoampermeter/tey_sample
  TFY = entry/instrument/tfy_ketek_detector/tfy_total_counts

Energy берётся один раз и используется для обоих спектров.
TEY — слой/ось Y слева; TFY — второй слой doubleY, ось Y справа.

РЕЖИМЫ
1) Все файлы в одной таблице: для каждого H5 создаётся три соседних столбца
   Energy, TEY Current, TFY Total counts. Для каждого H5 создаётся график doubleY.
2) Каждый H5 — отдельный лист одного workbook Origin. Для каждого листа создаётся doubleY-график.

СБОРКА EXE БЕЗ УСТАНОВКИ PYTHON НА ВАШ КОМПЬЮТЕР
В архив добавлен GitHub Actions workflow:
1. Создайте пустой репозиторий GitHub и загрузите туда содержимое архива.
2. Откройте вкладку Actions.
3. Запустите workflow "Build Windows EXE" (или он стартует при push в main).
4. В завершившемся запуске скачайте artifact H5_Spectra_to_Origin-Windows.
На вашем ПК Python не нужен: сборка выполняется на Windows runner в облаке.
Если не хотите использовать GitHub, build_exe.bat собирает EXE локально, но для этого нужен Python 3.11.

ТРЕБОВАНИЯ К ЗАПУСКУ ГОТОВОГО EXE
- Windows 10/11.
- Origin 2024 установлен на этом же компьютере.
- Origin COM Automation Server зарегистрирован.
- EXE сам содержит Python и необходимые библиотеки; отдельно устанавливать Python не нужно.

ПРИМЕЧАНИЕ О ДАННЫХ
Для предоставленного файла проверено наличие всех трёх массивов и длина 268 точек.
В файле также есть set_excitation_energy, но по умолчанию для X используется
actual_excitation_energy — фактическая энергия монохроматора.
