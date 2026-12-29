// Inventory One-Click Report — Chart.js & CSV Export Interop
// Aesthetic inspired by AWM-Finance Overview MonthlyLineChart.tsx
window.inventoryOneClickChart = {
    instances: {},

    waitForChartAndElement: function (canvasId, callback, maxRetries) {
        maxRetries = maxRetries || 30;
        var retries = 0;
        var check = function () {
            var canvas = document.getElementById(canvasId);
            if (typeof Chart !== 'undefined' && canvas) {
                try {
                    callback(canvas);
                } catch (e) {
                    console.error('[inventoryOneClickChart] Render error on #' + canvasId + ':', e);
                }
            } else if (retries < maxRetries) {
                retries++;
                setTimeout(check, 80);
            }
        };
        check();
    },

    formatCompact: function (val) {
        var n = Number(val) || 0;
        if (n === 0) return '0';
        var abs = Math.abs(n);
        if (abs >= 1000000000) return (n / 1000000000).toFixed(1).replace(/\.0$/, '') + 'B';
        if (abs >= 1000000) return (n / 1000000).toFixed(1).replace(/\.0$/, '') + 'M';
        if (abs >= 1000) return Math.round(n / 1000) + 'k';
        return String(Math.round(n));
    },

    formatMoney: function (val) {
        var n = Number(val) || 0;
        return 'Rs. ' + n.toLocaleString('en-PK', { minimumFractionDigits: 0, maximumFractionDigits: 0 });
    },

    makeGradient: function (ctx, height, hexRgb, topAlpha) {
        var g = ctx.createLinearGradient(0, 0, 0, height || 240);
        g.addColorStop(0, 'rgba(' + hexRgb + ',' + topAlpha + ')');
        g.addColorStop(1, 'rgba(' + hexRgb + ',0.0)');
        return g;
    },

    renderTrend: function (canvasId, payload) {
        var self = this;
        this.waitForChartAndElement(canvasId, function (canvas) {
            if (self.instances[canvasId]) {
                try { self.instances[canvasId].destroy(); } catch (e) {}
                delete self.instances[canvasId];
            }

            if (!payload || !Array.isArray(payload.labels) || payload.labels.length === 0) {
                return;
            }

            var ctx = canvas.getContext('2d');
            var h = canvas.parentElement ? canvas.parentElement.clientHeight : 240;
            var datasets = [];

            if (payload.showBilled) {
                datasets.push({
                    label: 'Billed Lots',
                    data: payload.billed || [],
                    borderColor: '#6366f1',
                    backgroundColor: self.makeGradient(ctx, h, '99, 102, 241', 0.16),
                    fill: true,
                    tension: 0.36,
                    borderWidth: 2.5,
                    pointRadius: 2.5,
                    pointHoverRadius: 5.5,
                    pointBackgroundColor: '#ffffff',
                    pointBorderColor: '#6366f1',
                    pointBorderWidth: 2
                });
            }

            if (payload.showUnbilled) {
                datasets.push({
                    label: 'Unbilled Receivings',
                    data: payload.unbilled || [],
                    borderColor: '#10b981',
                    backgroundColor: self.makeGradient(ctx, h, '16, 185, 129', 0.15),
                    fill: true,
                    tension: 0.36,
                    borderWidth: 2.5,
                    pointRadius: 2.5,
                    pointHoverRadius: 5.5,
                    pointBackgroundColor: '#ffffff',
                    pointBorderColor: '#10b981',
                    pointBorderWidth: 2
                });
            }

            if (payload.showDispatched) {
                datasets.push({
                    label: 'Dispatched Value',
                    data: payload.dispatched || [],
                    borderColor: '#0f172a',
                    backgroundColor: 'rgba(15, 23, 42, 0.0)',
                    borderDash: [5, 4],
                    fill: false,
                    tension: 0.36,
                    borderWidth: 2.2,
                    pointRadius: 2.5,
                    pointHoverRadius: 5.5,
                    pointBackgroundColor: '#0f172a',
                    pointBorderColor: '#ffffff',
                    pointBorderWidth: 1.5
                });
            }

            if (payload.showMakerPO) {
                datasets.push({
                    label: 'Maker PO Issued',
                    data: payload.makerPO || [],
                    borderColor: '#f43f5e',
                    backgroundColor: self.makeGradient(ctx, h, '244, 63, 94', 0.08),
                    fill: true,
                    tension: 0.36,
                    borderWidth: 2.2,
                    pointRadius: 2.5,
                    pointHoverRadius: 5.5,
                    pointBackgroundColor: '#ffffff',
                    pointBorderColor: '#f43f5e',
                    pointBorderWidth: 2
                });
            }

            self.instances[canvasId] = new Chart(ctx, {
                type: 'line',
                data: {
                    labels: payload.labels,
                    datasets: datasets
                },
                options: {
                    responsive: true,
                    maintainAspectRatio: false,
                    interaction: {
                        mode: 'index',
                        intersect: false
                    },
                    plugins: {
                        legend: {
                            display: false
                        },
                        tooltip: {
                            enabled: true,
                            backgroundColor: 'rgba(255, 255, 255, 0.96)',
                            titleColor: '#0f172a',
                            bodyColor: '#334155',
                            borderColor: 'rgba(226, 232, 240, 0.95)',
                            borderWidth: 1,
                            cornerRadius: 12,
                            padding: 12,
                            boxPadding: 5,
                            usePointStyle: true,
                            titleFont: { size: 12, weight: 'bold', family: "'Calibri', 'Segoe UI', sans-serif" },
                            bodyFont: { size: 12, family: "'Calibri', 'Segoe UI', sans-serif" },
                            callbacks: {
                                label: function (context) {
                                    return ' ' + context.dataset.label + ': ' + self.formatMoney(context.parsed.y);
                                }
                            }
                        }
                    },
                    scales: {
                        x: {
                            grid: { display: false },
                            border: { display: false },
                            ticks: {
                                color: '#94a3b8',
                                font: { size: 11, weight: '600', family: "'Calibri', 'Segoe UI', sans-serif" },
                                padding: 6
                            }
                        },
                        y: {
                            beginAtZero: true,
                            border: { display: false },
                            grid: {
                                color: '#f1f5f9',
                                borderDash: [3, 3]
                            },
                            ticks: {
                                color: '#94a3b8',
                                font: { size: 11, family: "'Calibri', 'Segoe UI', sans-serif" },
                                padding: 8,
                                callback: function (value) {
                                    return self.formatCompact(value);
                                }
                            }
                        }
                    }
                }
            });
        });
    },

    destroy: function (canvasId) {
        if (this.instances[canvasId]) {
            try { this.instances[canvasId].destroy(); } catch (e) {}
            delete this.instances[canvasId];
        }
    },

    downloadCsv: function (fileName, csvContent) {
        try {
            var blob = new Blob(['\uFEFF' + csvContent], { type: 'text/csv;charset=utf-8;' });
            var url = URL.createObjectURL(blob);
            var link = document.createElement('a');
            link.setAttribute('href', url);
            link.setAttribute('download', fileName || 'export.csv');
            link.style.visibility = 'hidden';
            document.body.appendChild(link);
            link.click();
            document.body.removeChild(link);
            setTimeout(function () { URL.revokeObjectURL(url); }, 1000);
        } catch (e) {
            console.error('[inventoryOneClickChart] CSV download error:', e);
        }
    }
};
