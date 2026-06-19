'use strict';

const express = require('express');
const path    = require('path');
const xlsx    = require('xlsx');
const fs      = require('fs');

const app  = express();
const PORT = 3000;

// ─── Настройки ───────────────────────────────────────────────────────────────

// Файл Excel должен лежать рядом с server.js
const EXCEL_FILE = path.join(__dirname, '!Статус ВИС.xlsx');
const SHEET_NAME = 'Общая сводная';

// Индексы колонок (0-based, выверены по реальной структуре файла)
// Первая колонка (индекс 0) пустая — данные начинаются с индекса 1
const COL = {
    TYPE:    1,   // Колонка  2: Тип запроса
    OBJECT:  2,   // Колонка  3: Объект
    DATE:    5,   // Колонка  6: Дата запроса от ГП
    INITIAL: 8,   // Колонка  9: Начальная сумма претензии
    AGREED:  11,  // Колонка 12: Согласовано по решению девелопера / инвестора
    STATUS:  15   // Колонка 16: Текущий статус
};

// ─── Утилиты ─────────────────────────────────────────────────────────────────

/**
 * Ищет строку заголовков: первая колонка должна содержать слово «тип».
 * Если не найдено — возвращает резервный индекс 4 (5-я строка).
 */
function findHeaderRow(rows) {
    for (let i = 0; i < Math.min(rows.length, 20); i++) {
        const cell = rows[i]?.[COL.TYPE];
        if (cell && String(cell).toLowerCase().includes('тип')) return i;
    }
    console.warn('[WARN] Строка заголовков не найдена, используется индекс 4 по умолчанию');
    return 4;
}

/**
 * Преобразует значение ячейки Excel в объект Date.
 * Поддерживает: Date-объект, числовой серийный номер Excel, строку.
 */
function toDate(value) {
    if (!value && value !== 0) return null;

    // При cellDates: true xlsx возвращает Date напрямую
    if (value instanceof Date) {
        return isNaN(value.getTime()) ? null : value;
    }

    // Числовой серийный номер Excel (дни с 01.01.1900, класс. формула)
    if (typeof value === 'number' && value > 0) {
        // Excel ошибочно считает 1900 год високосным, поэтому поправка -25569
        const ms = (value - 25569) * 86400 * 1000;
        const d  = new Date(ms);
        return isNaN(d.getTime()) ? null : d;
    }

    // Строковое представление даты
    if (typeof value === 'string' && value.trim()) {
        const d = new Date(value.trim());
        return isNaN(d.getTime()) ? null : d;
    }

    return null;
}

/**
 * Читает Excel-файл и возвращает массив нормализованных записей.
 */
function parseExcel() {
    // Проверяем наличие файла
    if (!fs.existsSync(EXCEL_FILE)) {
        throw new Error(
            `Файл не найден: "${EXCEL_FILE}".\n` +
            `Убедитесь, что "!Статус ВИС.xlsx" находится в папке проекта.`
        );
    }

    // Открываем файл; xlsx бросает ошибку, если файл заблокирован другой программой
    let workbook;
    try {
        workbook = xlsx.readFile(EXCEL_FILE, {
            cellDates: true,   // Даты → Date-объекты
            cellNF:    false,
            cellText:  false
        });
    } catch (err) {
        throw new Error(
            `Не удалось открыть файл Excel.\n` +
            `Возможно, файл открыт в другой программе (закройте его и повторите).\n` +
            `Детали: ${err.message}`
        );
    }

    // Проверяем наличие нужного листа
    const sheet = workbook.Sheets[SHEET_NAME];
    if (!sheet) {
        const available = workbook.SheetNames.map(s => `"${s}"`).join(', ');
        throw new Error(
            `Лист "${SHEET_NAME}" не найден в файле.\n` +
            `Доступные листы: ${available}`
        );
    }

    // Преобразуем лист в двумерный массив (header: 1 — используем индексы)
    const rows = xlsx.utils.sheet_to_json(sheet, {
        header: 1,
        defval: null
    });

    const headerIdx = findHeaderRow(rows);
    console.log(`[INFO] Строка заголовков: ${headerIdx + 1}, строк данных: ${rows.length - headerIdx - 1}`);

    const records = [];
    for (let i = headerIdx + 1; i < rows.length; i++) {
        const row = rows[i];

        // Пропускаем строки без объекта (итоги, разделители, пустые строки)
        const objectName = row?.[COL.OBJECT] ? String(row[COL.OBJECT]).trim() : '';
        if (!objectName) continue;

        records.push({
            type:       row[COL.TYPE]    ? String(row[COL.TYPE]).trim().toUpperCase()   : '',
            object:     objectName,
            date:       toDate(row[COL.DATE]),
            initialSum: parseFloat(row[COL.INITIAL]) || 0,
            agreedSum:  parseFloat(row[COL.AGREED])  || 0,
            status:     row[COL.STATUS]  ? String(row[COL.STATUS]).trim().toUpperCase() : ''
        });
    }

    console.log(`[INFO] Успешно разобрано записей: ${records.length}`);
    return records;
}

/**
 * Группирует массив записей по ключу и суммирует значения.
 * @param {Array}    items       - массив объектов
 * @param {Function} keyFn      - (item) => string, ключ группировки
 * @param {Function} valueFn    - (item) => number, значение для суммирования
 * @returns {Object}            - { ключ: сумма }
 */
function groupSum(items, keyFn, valueFn) {
    return items.reduce((acc, item) => {
        const key = keyFn(item);
        if (!key) return acc;
        acc[key] = (acc[key] || 0) + valueFn(item);
        return acc;
    }, {});
}

// ─── Роуты ───────────────────────────────────────────────────────────────────

// Статические файлы фронтенда (папка public/)
app.use(express.static(path.join(__dirname, 'public')));

/**
 * GET /api/analytics?dateFrom=YYYY-MM-DD&dateTo=YYYY-MM-DD
 *
 * Возвращает агрегированные данные для дашборда.
 * Оба параметра необязательны; если не заданы — возвращаются все данные.
 */
app.get('/api/analytics', (req, res) => {
    try {
        const { dateFrom, dateTo } = req.query;

        // 1. Парсим Excel
        const all = parseExcel();

        // 2. Фильтруем по диапазону дат
        const from = dateFrom ? new Date(dateFrom + 'T00:00:00') : null;
        const to   = dateTo   ? new Date(dateTo   + 'T23:59:59') : null;

        const filtered = all.filter(r => {
            // Записи без даты: включаем только если фильтра нет
            if (!r.date) return !from && !to;
            if (from && r.date < from) return false;
            if (to   && r.date > to)   return false;
            return true;
        });

        // 3. Количество запросов по объектам → сортировка по убыванию
        const reqByObjMap = groupSum(filtered, r => r.object, () => 1);
        const requestsByObject = Object.entries(reqByObjMap)
            .sort((a, b) => b[1] - a[1])
            .map(([name, count]) => ({ name, count }));

        // 4. Финансовые KPI
        const totalInitialSum = filtered.reduce((s, r) => s + r.initialSum, 0);
        const totalAgreedSum  = filtered.reduce((s, r) => s + r.agreedSum,  0);

        // 5. Удорожание по объектам (тип содержит «УДОРОЖАНИЕ») → топ по сумме
        const priceRows = filtered.filter(r => r.type.includes('УДОРОЖАНИЕ'));
        const priceMap  = groupSum(priceRows, r => r.object, r => r.agreedSum);
        const priceIncrease = Object.entries(priceMap)
            .sort((a, b) => b[1] - a[1])
            .map(([name, sum]) => ({ name, sum }));

        // 6. Распределение по типам запросов
        const byTypeMap = groupSum(filtered, r => r.type || 'Не указано', () => 1);
        const byType = Object.entries(byTypeMap)
            .sort((a, b) => b[1] - a[1])
            .map(([type, count]) => ({ type, count }));

        // 7. Распределение по статусам
        const byStatusMap = groupSum(filtered, r => r.status || 'Не указан', () => 1);
        const byStatus = Object.entries(byStatusMap)
            .sort((a, b) => b[1] - a[1])
            .map(([status, count]) => ({ status, count }));

        // 8. Считаем завершённые (статус содержит «ЗАВЕРШЕН»)
        const completedCount = filtered.filter(r => r.status.includes('ЗАВЕРШЕН')).length;

        res.json({
            success: true,
            meta: {
                totalRecords:    all.length,
                filteredRecords: filtered.length,
                dateFrom: dateFrom || null,
                dateTo:   dateTo   || null
            },
            kpi: {
                totalRequests: filtered.length,
                completedCount,
                totalInitialSum,
                totalAgreedSum
            },
            requestsByObject,   // [{ name, count }]   — все объекты
            priceIncrease,      // [{ name, sum }]     — только УДОРОЖАНИЕ
            byType,             // [{ type, count }]
            byStatus            // [{ status, count }]
        });

    } catch (err) {
        console.error('[API Error]', err.message);
        res.status(500).json({
            success: false,
            error:   err.message
        });
    }
});

// ─── Запуск сервера ──────────────────────────────────────────────────────────

app.listen(PORT, () => {
    console.log('═══════════════════════════════════════════');
    console.log(`  ✓ Сервер запущен: http://localhost:${PORT}`);
    console.log(`  ✓ Excel-файл:     ${EXCEL_FILE}`);
    console.log('═══════════════════════════════════════════');
});
