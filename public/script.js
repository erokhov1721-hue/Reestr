'use strict';

// ─── Палитра цветов для графиков ─────────────────────────────────────────────
const PALETTE = [
    '#2d6a9f', '#e67e22', '#27ae60', '#c0392b', '#8e44ad',
    '#16a085', '#f39c12', '#2980b9', '#d35400', '#1abc9c',
    '#e74c3c', '#9b59b6', '#3498db', '#2ecc71', '#e67e22'
];

// Цвета для статусов (если имя совпадает — используем фиксированный цвет)
const STATUS_COLORS = {
    'ЗАВЕРШЕНО':         '#27ae60',
    'В РАБОТЕ':          '#2d6a9f',
    'ОТКЛОНЕНО':         '#c0392b',
    'НА СОГЛАСОВАНИИ':   '#f39c12',
    'ПРИОСТАНОВЛЕНО':    '#95a5a6'
};

// Хранилище экземпляров Chart.js (для пересоздания при обновлении фильтра)
const charts = {};

// ─── Форматирование чисел ─────────────────────────────────────────────────────

/**
 * Полный денежный формат: 12 345 678 ₽
 */
function formatMoney(value) {
    if (value === null || value === undefined || isNaN(value)) return '—';
    return new Intl.NumberFormat('ru-RU', {
        style:                 'decimal',
        maximumFractionDigits: 0
    }).format(Math.round(value));
}

/**
 * Сокращённый формат для KPI-карточек: 12.3 млн ₽
 */
function formatMoneyShort(value) {
    if (!value && value !== 0) return '— ₽';
    const abs = Math.abs(value);
    let result;
    if (abs >= 1_000_000_000) result = (value / 1_000_000_000).toFixed(1) + ' млрд';
    else if (abs >= 1_000_000) result = (value / 1_000_000).toFixed(1) + ' млн';
    else if (abs >= 1_000)     result = (value / 1_000).toFixed(0) + ' тыс';
    else                       result = Math.round(value).toString();
    return result + ' ₽';
}

/**
 * Экранирование HTML (защита от XSS при вставке данных из Excel)
 */
function escHtml(str) {
    const d = document.createElement('div');
    d.appendChild(document.createTextNode(str ?? ''));
    return d.innerHTML;
}

// ─── UI-состояния (ошибка / загрузка) ────────────────────────────────────────

function showError(msg) {
    document.getElementById('error-text').textContent = msg;
    document.getElementById('error-banner').style.display = 'flex';
}

function hideError() {
    document.getElementById('error-banner').style.display = 'none';
}

function setLoading(visible) {
    document.getElementById('loading-overlay').classList.toggle('show', visible);
}

// ─── Обновление KPI-карточек ─────────────────────────────────────────────────

function renderKPI(kpi) {
    document.getElementById('kpi-total').textContent     = kpi.totalRequests  ?? '—';
    document.getElementById('kpi-completed').textContent = kpi.completedCount ?? '—';
    document.getElementById('kpi-initial').textContent   = formatMoneyShort(kpi.totalInitialSum);
    document.getElementById('kpi-agreed').textContent    = formatMoneyShort(kpi.totalAgreedSum);
}

// ─── Вспомогательная функция для Chart.js ────────────────────────────────────

/**
 * Уничтожает предыдущий Chart (если был) и создаёт новый.
 * Это необходимо для корректного обновления при повторном применении фильтра.
 */
function buildChart(canvasId, config) {
    if (charts[canvasId]) charts[canvasId].destroy();
    const ctx = document.getElementById(canvasId).getContext('2d');
    charts[canvasId] = new Chart(ctx, config);
}

// ─── Столбчатый график: Запросы по объектам (Топ-15) ─────────────────────────

function renderObjectsChart(requestsByObject) {
    const data  = requestsByObject.slice(0, 15);
    const empty = data.length === 0;

    buildChart('chart-objects', {
        type: 'bar',
        data: {
            labels:   empty ? ['Нет данных'] : data.map(d => d.name),
            datasets: [{
                label:           'Кол-во запросов',
                data:            empty ? [0] : data.map(d => d.count),
                backgroundColor: empty ? ['#dee2e6'] : PALETTE.slice(0, data.length),
                borderRadius:    6,
                borderWidth:     0
            }]
        },
        options: {
            responsive:          true,
            maintainAspectRatio: false,
            plugins: {
                legend: { display: false },
                tooltip: {
                    callbacks: { label: ctx => ` Запросов: ${ctx.parsed.y}` }
                }
            },
            scales: {
                y: {
                    beginAtZero: true,
                    ticks:       { stepSize: 1, font: { size: 11 } },
                    grid:        { color: '#f0f0f0' }
                },
                x: {
                    ticks: { maxRotation: 40, font: { size: 10 } },
                    grid:  { display: false }
                }
            }
        }
    });
}

// ─── Пончиковый график: Типы запросов ─────────────────────────────────────────

function renderTypesChart(byType) {
    const empty = byType.length === 0;

    buildChart('chart-types', {
        type: 'doughnut',
        data: {
            labels:   empty ? ['Нет данных'] : byType.map(d => d.type),
            datasets: [{
                data:            empty ? [1] : byType.map(d => d.count),
                backgroundColor: empty ? ['#dee2e6'] : PALETTE.slice(0, byType.length),
                borderWidth:     2,
                borderColor:     '#fff'
            }]
        },
        options: {
            responsive:          true,
            maintainAspectRatio: false,
            plugins: {
                legend: {
                    position: 'bottom',
                    labels:   { font: { size: 10 }, boxWidth: 12, padding: 10 }
                },
                tooltip: {
                    callbacks: {
                        label: ctx => empty ? '' : ` ${ctx.label}: ${ctx.parsed} шт.`
                    }
                }
            }
        }
    });
}

// ─── Горизонтальный бар: Топ объектов по удорожанию ──────────────────────────

function renderPriceIncreaseChart(priceIncrease) {
    const data  = priceIncrease.slice(0, 10);
    const empty = data.length === 0;

    buildChart('chart-price-increase', {
        type: 'bar',
        data: {
            labels:   empty ? ['Нет данных'] : data.map(d => d.name),
            datasets: [{
                label:               'Сумма согласования',
                data:                empty ? [0] : data.map(d => d.sum),
                backgroundColor:     'rgba(192, 57, 43, 0.72)',
                hoverBackgroundColor:'rgba(192, 57, 43, 1)',
                borderRadius:        4,
                borderWidth:         0
            }]
        },
        options: {
            indexAxis:           'y',   // Горизонтальная гистограмма
            responsive:          true,
            maintainAspectRatio: false,
            plugins: {
                legend: { display: false },
                tooltip: {
                    callbacks: {
                        label: ctx => empty ? '' : ` ${formatMoney(ctx.parsed.x)} ₽`
                    }
                }
            },
            scales: {
                x: {
                    beginAtZero: true,
                    ticks: {
                        callback: v => formatMoneyShort(v).replace(' ₽',''),
                        font:     { size: 10 }
                    },
                    grid: { color: '#f0f0f0' }
                },
                y: {
                    ticks:  { font: { size: 10 } },
                    grid:   { display: false }
                }
            }
        }
    });
}

// ─── Пончиковый график: Статусы ───────────────────────────────────────────────

function renderStatusesChart(byStatus) {
    const empty = byStatus.length === 0;

    buildChart('chart-statuses', {
        type: 'doughnut',
        data: {
            labels:   empty ? ['Нет данных'] : byStatus.map(d => d.status),
            datasets: [{
                data: empty ? [1] : byStatus.map(d => d.count),
                backgroundColor: empty
                    ? ['#dee2e6']
                    : byStatus.map((d, i) => STATUS_COLORS[d.status] || PALETTE[i % PALETTE.length]),
                borderWidth:  2,
                borderColor: '#fff'
            }]
        },
        options: {
            responsive:          true,
            maintainAspectRatio: false,
            plugins: {
                legend: {
                    position: 'bottom',
                    labels:   { font: { size: 10 }, boxWidth: 12, padding: 10 }
                },
                tooltip: {
                    callbacks: {
                        label: ctx => empty ? '' : ` ${ctx.label}: ${ctx.parsed} шт.`
                    }
                }
            }
        }
    });
}

// ─── Таблица: Рейтинг удорожания ──────────────────────────────────────────────

function renderPriceTable(priceIncrease) {
    const tbody = document.getElementById('table-price-body');

    if (!priceIncrease || priceIncrease.length === 0) {
        tbody.innerHTML = `
            <tr>
                <td colspan="4" class="text-center text-muted py-4">
                    Нет данных об удорожании за выбранный период
                </td>
            </tr>`;
        return;
    }

    // Считаем общую сумму для расчёта долей
    const total = priceIncrease.reduce((s, d) => s + d.sum, 0);

    tbody.innerHTML = priceIncrease.map((item, i) => {
        const rank   = i + 1;
        const share  = total > 0 ? ((item.sum / total) * 100).toFixed(1) : '—';
        const badge  = rank <= 3 ? `rank-${rank}` : 'rank-n';

        return `
            <tr>
                <td class="ps-3 align-middle">
                    <span class="rank-badge ${badge}">${rank}</span>
                </td>
                <td class="align-middle">${escHtml(item.name)}</td>
                <td class="text-end pe-3 align-middle fw-semibold">
                    ${formatMoney(item.sum)} ₽
                </td>
                <td class="text-end pe-3 align-middle text-muted">
                    ${share}%
                </td>
            </tr>`;
    }).join('');
}

// ─── Загрузка данных с сервера ────────────────────────────────────────────────

async function loadData(dateFrom = '', dateTo = '') {
    hideError();
    setLoading(true);

    try {
        const params = new URLSearchParams();
        if (dateFrom) params.set('dateFrom', dateFrom);
        if (dateTo)   params.set('dateTo',   dateTo);

        const url      = '/api/analytics' + (params.toString() ? '?' + params : '');
        const response = await fetch(url);

        if (!response.ok) {
            // Пытаемся достать текст ошибки из тела ответа
            let errMsg = `HTTP ${response.status}`;
            try {
                const body = await response.json();
                if (body.error) errMsg = body.error;
            } catch (_) { /* ignore */ }
            throw new Error(errMsg);
        }

        const data = await response.json();

        if (!data.success) {
            throw new Error(data.error || 'Сервер вернул ошибку без описания');
        }

        // Обновляем счётчик записей в строке фильтра
        const infoEl = document.getElementById('records-info');
        if (data.meta) {
            infoEl.textContent = (dateFrom || dateTo)
                ? `Показано: ${data.meta.filteredRecords} из ${data.meta.totalRecords} записей`
                : `Всего записей в файле: ${data.meta.totalRecords}`;
        }

        // Рендерим все компоненты дашборда
        renderKPI(data.kpi);
        renderObjectsChart(data.requestsByObject);
        renderTypesChart(data.byType);
        renderPriceIncreaseChart(data.priceIncrease);
        renderStatusesChart(data.byStatus);
        renderPriceTable(data.priceIncrease);

        // Метка времени обновления в шапке
        document.getElementById('last-updated').textContent =
            'Обновлено: ' + new Date().toLocaleTimeString('ru-RU');

    } catch (err) {
        showError(err.message);
    } finally {
        setLoading(false);
    }
}

// ─── Инициализация страницы ───────────────────────────────────────────────────

document.addEventListener('DOMContentLoaded', () => {
    const form      = document.getElementById('filter-form');
    const inputFrom = document.getElementById('date-from');
    const inputTo   = document.getElementById('date-to');
    const btnReset  = document.getElementById('btn-reset');

    // Применяем фильтр по кнопке «Применить»
    form.addEventListener('submit', e => {
        e.preventDefault();
        loadData(inputFrom.value, inputTo.value);
    });

    // Сбрасываем фильтр
    btnReset.addEventListener('click', () => {
        inputFrom.value = '';
        inputTo.value   = '';
        loadData();
    });

    // Первоначальная загрузка без фильтров
    loadData();
});
