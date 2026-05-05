// Chart instance references — destroyed before re-rendering to prevent stacking
let categoryChartInstance = null;
let dateChartInstance = null;

document.getElementById('fileInput').addEventListener('change', function (event) {
    const file = event.target.files[0];
    if (!file) return;

    const ext = file.name.split('.').pop().toLowerCase();

    if (ext === 'xlsx') {
        // --- Excel path: use SheetJS ---
        const reader = new FileReader();

        reader.onload = function (e) {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });

            // Read first worksheet
            const sheetName = workbook.SheetNames[0];
            const sheet = workbook.Sheets[sheetName];

            // Convert to array of arrays (header row + data rows)
            const raw = XLSX.utils.sheet_to_json(sheet, { header: 1 });

            // Build rows in the same [date, category, amount] format
            // Date cells in Excel are numeric serials — convert them to YYYY-MM-DD
            const rows = raw.map(r => {
                let dateVal = r[0] !== undefined ? r[0] : '';
                if (typeof dateVal === 'number') {
                    dateVal = XLSX.SSF.format('yyyy-mm-dd', dateVal);
                } else {
                    dateVal = String(dateVal);
                }
                return [
                    dateVal,
                    r[1] !== undefined ? String(r[1]) : '',
                    r[2] !== undefined ? String(r[2]) : ''
                ];
            });

            processRows(rows);
        };

        reader.readAsArrayBuffer(file);

    } else {
        // --- CSV path: original logic ---
        const reader = new FileReader();

        reader.onload = function (e) {
            const text = e.target.result;
            const rows = text.split('\n').map(row => row.split(','));
            processRows(rows);
        };

        reader.readAsText(file);
    }
});

// Shared processing function — receives rows as [[date, category, amount], ...]
// Row 0 is the header, data starts at row 1.
function processRows(rows) {
    const categoryTotals = {};
    const dateLabels = [];
    const dateAmounts = [];

    let total = 0;
    let highest = 0;

    for (let i = 1; i < rows.length; i++) {
        if (rows[i].length < 3) continue;

        const date = String(rows[i][0]).trim();
        const category = String(rows[i][1]).trim();
        const amount = parseFloat(String(rows[i][2]).trim());

        if (isNaN(amount)) continue;

        // CATEGORY TOTALS
        if (!categoryTotals[category]) {
            categoryTotals[category] = 0;
        }
        categoryTotals[category] += amount;

        // DATE DATA
        dateLabels.push(date);
        dateAmounts.push(amount);

        // INSIGHTS
        total += amount;
        if (amount > highest) {
            highest = amount;
        }
    }

    const average = dateAmounts.length > 0 ? total / dateAmounts.length : 0;

    // UPDATE INSIGHT UI
    const totalEl = document.getElementById('totalSpending');
    const highestEl = document.getElementById('highestSpending');
    const avgEl = document.getElementById('averageSpending');

    // Top category
    const topCategoryName = Object.keys(categoryTotals).reduce(
        (a, b) => categoryTotals[a] >= categoryTotals[b] ? a : b, ''
    );
    const topCategoryEl = document.getElementById('topCategory');

    totalEl.textContent = "$" + total.toFixed(2);
    highestEl.textContent = "$" + highest.toFixed(2);
    avgEl.textContent = "$" + average.toFixed(2);
    topCategoryEl.textContent = topCategoryName
        ? topCategoryName + ' ($' + categoryTotals[topCategoryName].toFixed(2) + ')'
        : '--';

    [totalEl, highestEl, avgEl, topCategoryEl].forEach(el => el.setAttribute('data-loaded', 'true'));

    // UPDATE STATUS BADGE
    const badge = document.getElementById('statusIndicator');
    if (badge) {
        badge.textContent = 'File loaded successfully';
        badge.classList.add('online');
    }

    // CATEGORY CHART — green palette
    const categoryCtx = document.getElementById('myChart').getContext('2d');
    if (categoryChartInstance) categoryChartInstance.destroy();

    const categoryLabels = Object.keys(categoryTotals);
    const categoryValues = Object.values(categoryTotals);

    categoryChartInstance = new Chart(categoryCtx, {
        type: 'bar',
        data: {
            labels: categoryLabels,
            datasets: [{
                label: 'Spending by Category',
                data: categoryValues,
                backgroundColor: 'rgba(22, 163, 74, 0.75)',
                borderColor: 'rgba(22, 163, 74, 1)',
                borderWidth: 1.5,
                borderRadius: 6,
                borderSkipped: false
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: { display: false },
                tooltip: {
                    callbacks: {
                        title: items => items[0].label,
                        label: ctx => ' $' + ctx.parsed.y.toFixed(2)
                    }
                }
            },
            scales: {
                x: {
                    type: 'category',
                    labels: categoryLabels,
                    grid: { display: false },
                    ticks: {
                        font: { family: 'Inter', size: 12 },
                        color: '#64748b',
                        autoSkip: false
                    }
                },
                y: {
                    grid: { color: 'rgba(0,0,0,0.05)' },
                    ticks: {
                        font: { family: 'Inter', size: 12 },
                        color: '#64748b',
                        callback: val => '$' + val
                    }
                }
            }
        }
    });

    // DATE CHART — blue palette
    const dateCtx = document.getElementById('dateChart').getContext('2d');
    if (dateChartInstance) dateChartInstance.destroy();

    dateChartInstance = new Chart(dateCtx, {
        type: 'line',
        data: {
            labels: dateLabels,
            datasets: [{
                label: 'Spending Over Time',
                data: dateAmounts,
                borderColor: 'rgba(37, 99, 235, 1)',
                backgroundColor: 'rgba(37, 99, 235, 0.08)',
                borderWidth: 2,
                pointBackgroundColor: 'rgba(37, 99, 235, 1)',
                pointRadius: 4,
                pointHoverRadius: 6,
                tension: 0.4,
                fill: true
            }]
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: { display: false },
                tooltip: {
                    callbacks: {
                        label: ctx => ' $' + ctx.parsed.y.toFixed(2)
                    }
                }
            },
            scales: {
                x: {
                    grid: { display: false },
                    ticks: { font: { family: 'Inter', size: 12 }, color: '#64748b', maxRotation: 45 }
                },
                y: {
                    grid: { color: 'rgba(0,0,0,0.05)' },
                    ticks: {
                        font: { family: 'Inter', size: 12 },
                        color: '#64748b',
                        callback: val => '$' + val
                    }
                }
            }
        }
    });
}

// ── Reset Dashboard ──────────────────────────────────────────
function resetDashboard() {
    // Clear file input so the same file can be re-uploaded
    const fileInput = document.getElementById('fileInput');
    fileInput.value = '';

    // Reset insight cards to empty state
    ['totalSpending', 'highestSpending', 'averageSpending', 'topCategory'].forEach(id => {
        const el = document.getElementById(id);
        el.textContent = '--';
        el.removeAttribute('data-loaded');
    });

    // Reset status badge
    const badge = document.getElementById('statusIndicator');
    badge.textContent = 'No data loaded';
    badge.classList.remove('online');

    // Destroy charts so the canvas is blank
    if (categoryChartInstance) {
        categoryChartInstance.destroy();
        categoryChartInstance = null;
    }
    if (dateChartInstance) {
        dateChartInstance.destroy();
        dateChartInstance = null;
    }
}

document.getElementById('resetBtn').addEventListener('click', resetDashboard);
