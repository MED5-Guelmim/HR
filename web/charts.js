/**
 * charts.js
 * Renders dashboard stat cards and charts using Chart.js.
 * Mirrors the Python matplotlib dashboard exactly.
 */

let disciplineChart = null;
let genderChart     = null;
let gradeChart      = null;

/**
 * Destroy all existing chart instances
 */
function destroyCharts() {
    [disciplineChart, genderChart, gradeChart].forEach(c => {
        if (c) c.destroy();
    });
    disciplineChart = genderChart = gradeChart = null;
}

/**
 * Get CSS variable value from current theme
 */
function cssVar(name) {
    return getComputedStyle(document.documentElement).getPropertyValue(name).trim();
}

/**
 * Animate a number counter from 0 to target
 */
function animateCounter(el, target, duration = 800) {
    let start = 0;
    const step = target / (duration / 16);
    const timer = setInterval(() => {
        start += step;
        if (start >= target) {
            el.textContent = target.toLocaleString();
            clearInterval(timer);
        } else {
            el.textContent = Math.floor(start).toLocaleString();
        }
    }, 16);
}

/**
 * Render stat cards
 */
function renderStatCards(personnel) {
    const total       = personnel.length;
    const males       = personnel.filter(p => p.gender === 'M').length;
    const females     = personnel.filter(p => p.gender === 'F').length;
    const teachers    = personnel.filter(p => p.category === 'Teacher').length;
    const admins      = personnel.filter(p => p.category === 'Administration').length;
    const disciplines = new Set(personnel.map(p => p.discipline).filter(Boolean)).size;

    const cards = [
        { id: 'stat-total',       value: total,       label: 'إجمالي الموظفين', icon: '👥', colorVar: '--accent' },
        { id: 'stat-teachers',    value: teachers,    label: 'الأساتذة',        icon: '🎓', colorVar: '--success' },
        { id: 'stat-admins',      value: admins,      label: 'الإدارة',  icon: '🏛️', colorVar: '--accent-soft' },
        { id: 'stat-males',       value: males,       label: 'ذكور',            icon: '👨', colorVar: '--accent' },
        { id: 'stat-females',     value: females,     label: 'إناث',          icon: '👩', colorVar: '--accent3' },
        { id: 'stat-disciplines', value: disciplines, label: 'التخصصات',     icon: '📚', colorVar: '--accent2' },
    ];

    const container = document.getElementById('stat-cards');
    if (!container) return;
    container.innerHTML = '';

    cards.forEach(({ id, value, label, icon, colorVar }) => {
        const card = document.createElement('div');
        card.className = 'stat-card glass-card';
        card.innerHTML = `
            <div class="stat-card-top">
                <span class="stat-card-icon">${icon}</span>
                <span class="stat-card-value" id="${id}">0</span>
            </div>
            <div class="stat-card-label">${label}</div>
        `;
        container.appendChild(card);
        // Animate counter after brief delay
        setTimeout(() => {
            const el = document.getElementById(id);
            if (el) animateCounter(el, value);
        }, 100);
    });
}

/**
 * Render the discipline pie chart
 */
function renderDisciplineChart(personnel) {
    const canvas = document.getElementById('chart-discipline');
    if (!canvas) return;

    const counts = {};
    personnel.forEach(p => {
        const d = p.discipline || 'N/A';
        counts[d] = (counts[d] || 0) + 1;
    });

    const labels = Object.keys(counts);
    const data   = Object.values(counts);

    const palette = [
        '#00d2ff','#7b2ff7','#ff6b6b','#4facfe','#00e676',
        '#ffab40','#f06292','#64b5f6','#a5d6a7','#ce93d8',
        '#80cbc4','#ef9a9a','#fff176','#b0bec5',
    ];

    if (disciplineChart) disciplineChart.destroy();
    disciplineChart = new Chart(canvas, {
        type: 'doughnut',
        data: {
            labels,
            datasets: [{
                data,
                backgroundColor: labels.map((_, i) => palette[i % palette.length]),
                borderColor: cssVar('--bg-card'),
                borderWidth: 2,
                hoverOffset: 8,
            }],
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            animation: { animateRotate: true, duration: 800 },
            plugins: {
                legend: {
                    position: 'right',
                    labels: {
                        color: cssVar('--text-primary'),
                        font: { family: 'Inter', size: 11 },
                        boxWidth: 14,
                        padding: 10,
                        generateLabels: (chart) => {
                            // Only show top 8 labels
                            const ds = chart.data.datasets[0];
                            return chart.data.labels.slice(0, 8).map((label, i) => ({
                                text: label.length > 22 ? label.slice(0, 20) + '…' : label,
                                fillStyle: ds.backgroundColor[i],
                                hidden: false,
                                index: i,
                            }));
                        },
                    },
                },
                title: {
                    display: true,
                    text: 'توزيع التخصصات',
                    color: cssVar('--text-primary'),
                    font: { family: 'Inter', size: 14, weight: '700' },
                    padding: { bottom: 12 },
                },
                tooltip: {
                    backgroundColor: cssVar('--bg-card'),
                    titleColor: cssVar('--accent'),
                    bodyColor: cssVar('--text-primary'),
                    borderColor: cssVar('--border'),
                    borderWidth: 1,
                    callbacks: {
                        label: (ctx) => ` ${ctx.label}: ${ctx.parsed} (${((ctx.parsed / personnel.length) * 100).toFixed(1)}%)`,
                    },
                },
            },
        },
    });
}

/**
 * Render the gender bar chart
 */
function renderGenderChart(personnel) {
    const canvas = document.getElementById('chart-gender');
    if (!canvas) return;

    const males   = personnel.filter(p => p.gender === 'M').length;
    const females = personnel.filter(p => p.gender === 'F').length;
    const other   = personnel.length - males - females;

    const categories = ['ذكر', 'أنثى'];
    const values     = [males, females];
    if (other > 0) { categories.push('أخرى'); values.push(other); }

    if (genderChart) genderChart.destroy();
    genderChart = new Chart(canvas, {
        type: 'bar',
        data: {
            labels: categories,
            datasets: [{
                data: values,
                backgroundColor: [cssVar('--accent'), cssVar('--accent2'), cssVar('--warning')],
                borderColor:     [cssVar('--accent'), cssVar('--accent2'), cssVar('--warning')],
                borderWidth: 0,
                borderRadius: 8,
                borderSkipped: false,
            }],
        },
        options: {
            responsive: true,
            maintainAspectRatio: false,
            animation: { duration: 800 },
            plugins: {
                legend: { display: false },
                title: {
                    display: true,
                    text: 'توزيع الجنس',
                    color: cssVar('--text-primary'),
                    font: { family: 'Inter', size: 14, weight: '700' },
                    padding: { bottom: 12 },
                },
                tooltip: {
                    backgroundColor: cssVar('--bg-card'),
                    titleColor: cssVar('--accent'),
                    bodyColor: cssVar('--text-primary'),
                    borderColor: cssVar('--border'),
                    borderWidth: 1,
                },
                datalabels: {
                    display: false,
                },
            },
            scales: {
                x: {
                    grid: { display: false },
                    ticks: { color: cssVar('--text-secondary'), font: { family: 'Inter', size: 12 } },
                    border: { color: cssVar('--border') },
                },
                y: {
                    grid: { color: cssVar('--border'), lineWidth: 0.5 },
                    ticks: { color: cssVar('--text-secondary'), font: { family: 'Inter', size: 11 } },
                    border: { color: 'transparent' },
                },
            },
        },
        plugins: [{
            id: 'barValueLabels',
            afterDatasetsDraw(chart) {
                const { ctx } = chart;
                chart.data.datasets.forEach((dataset, i) => {
                    const meta = chart.getDatasetMeta(i);
                    meta.data.forEach((bar, index) => {
                        const val = dataset.data[index];
                        ctx.save();
                        ctx.fillStyle = cssVar('--text-primary');
                        ctx.font = 'bold 13px Inter';
                        ctx.textAlign = 'center';
                        ctx.fillText(val, bar.x, bar.y - 8);
                        ctx.restore();
                    });
                });
            },
        }],
    });
}

/**
 * Render the top grades horizontal bar chart
 */
function renderGradeChart(personnel) {
    const canvas = document.getElementById('chart-grades');
    if (!canvas) return;

    const counts = {};
    personnel.forEach(p => {
        const g = p.grade || 'N/A';
        const short = g.length > 35 ? g.slice(0, 33) + '…' : g;
        counts[short] = (counts[short] || 0) + 1;
    });

    const sorted = Object.entries(counts)
        .sort((a, b) => b[1] - a[1])
        .slice(0, 10);

    const labels = sorted.map(([k]) => k);
    const data   = sorted.map(([, v]) => v);

    if (gradeChart) gradeChart.destroy();
    gradeChart = new Chart(canvas, {
        type: 'bar',
        data: {
            labels,
            datasets: [{
                data,
                backgroundColor: cssVar('--accent3'),
                borderColor: cssVar('--accent3'),
                borderWidth: 0,
                borderRadius: 6,
                borderSkipped: false,
            }],
        },
        options: {
            indexAxis: 'y',
            responsive: true,
            maintainAspectRatio: false,
            animation: { duration: 800 },
            plugins: {
                legend: { display: false },
                title: {
                    display: true,
                    text: 'أعلى الدرجات',
                    color: cssVar('--text-primary'),
                    font: { family: 'Inter', size: 14, weight: '700' },
                    padding: { bottom: 12 },
                },
                tooltip: {
                    backgroundColor: cssVar('--bg-card'),
                    titleColor: cssVar('--accent'),
                    bodyColor: cssVar('--text-primary'),
                    borderColor: cssVar('--border'),
                    borderWidth: 1,
                },
            },
            scales: {
                x: {
                    grid: { color: cssVar('--border'), lineWidth: 0.5 },
                    ticks: { color: cssVar('--text-secondary'), font: { family: 'Inter', size: 11 } },
                    border: { color: 'transparent' },
                },
                y: {
                    grid: { display: false },
                    ticks: {
                        color: cssVar('--text-secondary'),
                        font: { family: 'Inter', size: 10 },
                        autoSkip: false,
                    },
                    border: { color: cssVar('--border') },
                },
            },
        },
    });
}

/**
 * Main entry: render the full dashboard
 * @param {Array} personnel
 */
export function renderDashboard(personnel) {
    destroyCharts();

    if (!personnel || personnel.length === 0) {
        const container = document.getElementById('dashboard-container');
        if (container) {
            container.innerHTML = `
                <div class="empty-state">
                    <div class="empty-state-icon">📊</div>
                    <div class="empty-state-title">No Data Loaded</div>
                    <div class="empty-state-text">Load an XML file to view analytics</div>
                </div>
            `;
        }
        return;
    }

    renderStatCards(personnel);
    renderDisciplineChart(personnel);
    renderGenderChart(personnel);
    renderGradeChart(personnel);
}

/**
 * Re-render charts with updated colors (after theme change)
 */
export function refreshChartsTheme(personnel) {
    renderDashboard(personnel);
}
