# Browser Document Viewer

Браузерный viewer для просмотра `.xlsx/.xls/.xlsm/.xlsb/.csv/.ods` и `.docx` без серверной конвертации. Viewer оформлен как Web Component `<browser-document-viewer>`, поэтому его можно встроить в обычный HTML, React, Vue, Angular или открыть отдельной страницей по API-ссылке.

## Что есть в этой версии

- Просмотр документа без выбора файла: `viewer.html?src=/api/files/123&filename=report.xlsx`.
- Публичный JS API: `openUrl(...)`, `openApi(...)`, `open(...)`, `setSheet(...)`, `setZoom(...)`.
- Поддержка загрузки файла с API-endpoint через `fetch`.
- Поддержка `Content-Disposition: attachment; filename="..."` — имя файла может прийти с сервера.
- Excel-вкладки листов снизу, почти как в Excel.
- Масштаб Excel-листа снизу: `50%`–`200%`, кнопки `−` / `+`, плюс метод `setZoom`.
- Для `.xlsx/.xlsm` стили дополнительно читаются из OOXML: `xl/worksheets/*.xml`, `xl/styles.xml`.
- Переносится базовое оформление Excel: размеры строк/колонок, объединённые ячейки, шрифты, цвета текста, заливки, выравнивание, `wrapText`, реальные границы ячеек.
- Белая заливка Excel скрывает обычную сетку viewer, как в Excel.
- DOCX отображается постранично: каждая страница отделена как лист с тенью.
- Для DOCX добавлена нижняя панель: переход по страницам и масштаб.
- Улучшена обработка DOCX-таблиц: сохраняется таблица из `docx-preview`, дополнительно нормализуются `border-collapse`, перенос текста в ячейках, вертикальное выравнивание, отступы абзацев внутри таблиц.
- Для DOCX включён рендер headers/footers, footnotes/endnotes, comments, altChunks и сохранение размеров страниц.

## Структура проекта

```text
browser-doc-viewer/
  index.html              # демо: выбор файла, URL и query-параметры
  viewer.html             # чистая страница просмотра без выбора файла
  src/document-viewer.js  # сам Web Component
  README.md
```

## Быстрый запуск

```bash
cd browser-doc-viewer
python3 -m http.server 8080
```

Откройте:

```text
http://localhost:8080/
```

Или сразу документ без формы выбора:

```text
http://localhost:8080/viewer.html?src=/files/report.xlsx&filename=report.xlsx
```

## Вариант 1. Открытие страницы viewer без выбора файла

`viewer.html` читает параметры из адресной строки и сам открывает документ.

Минимальный пример:

```text
/viewer.html?src=/api/files/123/download&filename=report.xlsx
```

Поддерживаемые query-параметры:

| Параметр | Описание |
|---|---|
| `src` | URL файла или API-endpoint, который возвращает бинарный файл |
| `api` | алиас для `src` |
| `filename` / `name` | имя файла, если расширение нельзя понять из URL |
| `sheet` | начальный лист Excel, например `t1` |
| `zoom` | начальный масштаб: `100`, `100%`, `1`, `0.75`, `150%` |
| `credentials` | режим `fetch`: `same-origin`, `include`, `omit` |
| `token` | Bearer-токен для простого теста: будет отправлен как `Authorization: Bearer ...` |

Примеры:

```text
/viewer.html?src=/api/documents/15/file&filename=contract.docx
```

```text
/viewer.html?api=/api/reports/f20/export&filename=f20.xlsx&sheet=t1&zoom=85%
```

```text
/viewer.html?src=https://files.example.com/report.xlsx&filename=report.xlsx&credentials=include
```

Для production лучше не передавать токен в query-string, потому что он может попасть в историю браузера и логи. Надёжнее использовать cookie-сессию, short-lived signed URL или открывать через JS API с headers.

## Вариант 2. Встраивание Web Component в страницу

Скопируйте `src/document-viewer.js` в проект и подключите как ES module:

```html
<script type="module" src="/src/document-viewer.js"></script>

<browser-document-viewer
  src="/api/files/123/download"
  filename="report.xlsx"
  style="height: calc(100vh - 32px)"
></browser-document-viewer>
```

Если backend отдаёт корректный `Content-Disposition`, `filename` можно не указывать:

```html
<browser-document-viewer src="/api/files/123/download"></browser-document-viewer>
```

## Вариант 3. Открытие через JS API

```html
<browser-document-viewer id="viewer"></browser-document-viewer>

<script type="module" src="/src/document-viewer.js"></script>
<script type="module">
  const viewer = document.getElementById('viewer');

  await viewer.openApi('/api/files/123/download', {
    filename: 'report.xlsx',
    credentials: 'include',
  });
</script>
```

С авторизационным заголовком:

```js
await viewer.openApi('/api/files/123/download', {
  filename: 'report.xlsx',
  headers: {
    Authorization: `Bearer ${accessToken}`,
  },
});
```

Открытие локального файла:

```js
input.addEventListener('change', event => {
  const file = event.target.files?.[0];
  if (file) viewer.open(file);
});
```

Открытие `Blob`, `ArrayBuffer` или URL:

```js
await viewer.open(blob, 'file.xlsx');
await viewer.open(arrayBuffer, 'file.docx');
await viewer.openUrl('/api/files/123/download', { filename: 'file.xlsx' });
```

## API компонента

### Атрибуты

| Атрибут | Описание |
|---|---|
| `src` | URL документа |
| `api-src` | алиас для API endpoint; работает так же, как `src` |
| `filename` | имя файла, если расширение не видно из URL |
| `credentials` | `same-origin`, `include` или `omit` |
| `initial-sheet` | начальный лист Excel |
| `zoom` | начальный масштаб Excel: `100`, `100%`, `1`, `0.75` |

### Методы

```js
viewer.open(fileOrBlobOrArrayBufferOrUrl, optionalFilename)
```

Принимает `File`, `Blob`, `ArrayBuffer`, `Uint8Array` или URL-строку.

```js
viewer.openUrl(url, options)
viewer.openApi(apiUrl, options)
```

`options`:

```js
{
  filename: 'report.xlsx',
  method: 'GET',
  credentials: 'include',
  headers: { Authorization: 'Bearer ...' },
  body: undefined
}
```

```js
viewer.setSheet('t1')          // Excel
viewer.setZoom('125%')        // Excel или DOCX, в зависимости от открытого документа
viewer.setZoom(1.25)
viewer.setDocxPage(3)         // DOCX
viewer.setDocxZoom('125%')    // DOCX
```

### События

```js
viewer.addEventListener('viewer-error', event => {
  console.error(event.detail.message);
});

viewer.addEventListener('sheet-change', event => {
  console.log(event.detail.sheetName);
});

viewer.addEventListener('sheet-zoom-change', event => {
  console.log(event.detail.sheetName, event.detail.zoom); // 1 === 100%
});

viewer.addEventListener('docx-page-change', event => {
  console.log(event.detail.page, event.detail.pageCount);
});

viewer.addEventListener('docx-zoom-change', event => {
  console.log(event.detail.zoom);
});
```


## Особенности DOCX-рендера

DOCX открывается через `docx-preview`, но после рендера viewer дополнительно нормализует DOM, чтобы отображение было ближе к Word:

- документ разделяется на страницы `section.docx`;
- включены колонтитулы, сноски, концевые сноски, комментарии и altChunks, когда их может обработать библиотека;
- таблицы не заменяются картинками: остаются HTML-таблицами, сохраняют размеры и inline-стили, а viewer дополнительно включает `border-collapse: collapse`, перенос длинного текста и корректное вертикальное выравнивание;
- изображения и SVG ограничиваются шириной страницы, чтобы не ломать layout;
- снизу есть навигация по страницам и масштаб DOCX.

Масштаб DOCX можно задать тем же атрибутом `zoom`:

```html
<browser-document-viewer
  src="/api/files/contract"
  filename="contract.docx"
  zoom="125%"
></browser-document-viewer>
```

Или через JS:

```js
viewer.setDocxZoom('125%');
viewer.setDocxPage(3);
```

События DOCX:

```js
viewer.addEventListener('docx-page-change', event => {
  console.log(event.detail.page, event.detail.pageCount);
});

viewer.addEventListener('docx-zoom-change', event => {
  console.log(event.detail.zoom);
});
```

Ограничения DOCX-viewer: браузерный рендер не является полноценным Microsoft Word. Очень сложные элементы вроде SmartArt, некоторых floating-объектов, макросов, embedded OLE, сложных тем/эффектов и нестандартных шрифтов могут отображаться не идеально. Для 100% пиксельного совпадения лучше конвертировать документ на сервере в PDF.

## Как должен работать backend API

Endpoint должен вернуть сам файл как бинарный ответ.

Пример ответа для Excel:

```http
HTTP/1.1 200 OK
Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet
Content-Disposition: inline; filename="report.xlsx"
```

Пример Node.js / Express:

```js
import express from 'express';
import path from 'node:path';

const app = express();

app.get('/api/files/:id/download', async (req, res) => {
  const filePath = path.resolve('storage/report.xlsx');

  res.setHeader(
    'Content-Type',
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  );
  res.setHeader('Content-Disposition', 'inline; filename="report.xlsx"');
  res.sendFile(filePath);
});

app.listen(3000);
```

Если frontend и API находятся на разных доменах, нужны CORS-заголовки:

```http
Access-Control-Allow-Origin: https://your-frontend.example
Access-Control-Allow-Credentials: true
Access-Control-Allow-Headers: Authorization, Content-Type
```

Для cookie-based авторизации используйте:

```html
<browser-document-viewer
  src="https://api.example.com/files/123/download"
  credentials="include"
></browser-document-viewer>
```

## Встраивание в React

```jsx
import { useEffect, useRef } from 'react';
import './document-viewer.js';

export function DocumentPage({ fileId, token }) {
  const ref = useRef(null);

  useEffect(() => {
    ref.current?.openApi(`/api/files/${fileId}/download`, {
      filename: 'report.xlsx',
      headers: { Authorization: `Bearer ${token}` },
    });
  }, [fileId, token]);

  return (
    <browser-document-viewer
      ref={ref}
      style={{ height: 'calc(100vh - 32px)' }}
    />
  );
}
```

Простой вариант через атрибут:

```jsx
import './document-viewer.js';

export function DocumentPage({ fileId }) {
  return (
    <browser-document-viewer
      src={`/api/files/${fileId}/download`}
      style={{ height: 'calc(100vh - 32px)' }}
    />
  );
}
```

## Встраивание во Vue

```vue
<template>
  <browser-document-viewer
    :src="`/api/files/${fileId}/download`"
    filename="report.xlsx"
    style="height: calc(100vh - 32px)"
  />
</template>

<script setup>
import './document-viewer.js';

defineProps({ fileId: String });
</script>
```

## Как заменить CDN на локальные зависимости

В демо зависимости подключены через CDN `esm.sh`, чтобы viewer можно было открыть без сборки:

```js
import XLSXStyle from 'https://esm.sh/xlsx-js-style@1.2.0';
import JSZip from 'https://esm.sh/jszip@3.10.1';
import { renderAsync } from 'https://esm.sh/docx-preview@0.3.6';
```

В production-проекте лучше установить зависимости локально:

```bash
npm i xlsx-js-style jszip docx-preview
```

И заменить импорты в `src/document-viewer.js` на:

```js
import XLSXStyle from 'xlsx-js-style';
import JSZip from 'jszip';
import { renderAsync } from 'docx-preview';
```

Важно: для `xlsx-js-style` используйте default-import. В некоторых ESM-сборках `import * as XLSX` даёт ошибку `XLSX.read is not a function`.

## Ограничения

Это HTML-viewer, а не полноценный Excel/Word-движок. Он старается визуально повторить документ, но не гарантирует 100% совпадение с Microsoft Excel или Word.

Частично или полностью не поддерживаются: диаграммы, изображения и фигуры Excel, условное форматирование, фильтры, сводные таблицы, комментарии, сложные темы Office, макросы, защита листов, точная печатная разметка. Формулы не пересчитываются в браузере — показывается сохранённое в файле значение.

Старый `.doc` напрямую в браузере не поддерживается. Его нужно конвертировать на сервере в `.docx` или PDF.
