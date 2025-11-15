# AutoLayout Excel Photoshop Panel

CEP-панель для Photoshop, которая читает XLSX-заказ, сопоставляет строки (Фото, Размер, Артикул продавца) с принтами и синхронизируется со скриптом `Sborshchik-v.3.5.jsx` для раскладки принтов по листам.

## Структура

- `CSXS/manifest.xml` — манифест CEP
- `index.html` — интерфейс панели
- `js/main.js` — логика панели
- `js/CSInterface.js` — мост CEP (надо скачать из стандартного SDK и положить в эту папку)
- `js/xlsx.full.min.js` — библиотека для чтения XLSX в браузере/CEF
- `jsx/host.jsx` — мост к Photoshop + логика связи с Sborshchik
- `jsx/Sborshchik-v.3.5.jsx` — исходный твой скрипт (надо положить сюда)

## Установка

1. Склонировать или скачать репозиторий.
2. Папку `photoshop-autolayout-excel-panel` поместить в каталог CEP-расширений:
   - Windows: `C:\Program Files (x86)\Common Files\Adobe\CEP\extensions` (или аналогично)
   - macOS: `/Library/Application Support/Adobe/CEP/extensions`
3. Убедиться, что в реестре/параметрах включены неподписанные CEP-расширения (`PlayerDebugMode=1`).
4. В `/jsx` положить:
   - твой `Sborshchik-v.3.5.jsx`
   - файл `host.jsx` из этого репозитория.
5. В Photoshop, `Окно → Расширения (Legacy) → AutoLayout Excel`.

## Важно

- В `jsx/host.jsx` есть функции `AutoLayoutExcel_*`, к которым обращается панель.
- Внутри твоего `Sborshchik-v.3.5.jsx` нужно слегка расширить функцию размещения, чтобы она подписывала слои именами вида `XLINK#rowIndex#article#size` и (опционально) использовала Excel-данные.
