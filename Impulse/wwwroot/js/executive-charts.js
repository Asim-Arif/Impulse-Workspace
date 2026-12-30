// Executive Dashboards — Chart.js v4.5.1 Interop
// Styled after AWM-Finance (MonthlyLineChart.tsx, thin-ring donuts, smooth 180° arc gauges)
window.executiveCharts = {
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
                    console.error('[executiveCharts] Render error on #' + canvasId + ':', e);
                }
            } else if (retries < maxRetries) {
                retries++;
                setTimeout(check, 80);
            }
        };
        check();
    },

    destroy: function (canvasId) {
        if (this.instances[canvasId]) {
            try { this.instances[canvasId].destroy(); } catch (e) {}
            delete this.instances[canvasId];
        }
    },

    destroyAll: function (canvasIds) {
        if (!Array.isArray(canvasIds)) return;
        for (var i = 0; i < canvasIds.length; i++) {
            this.destroy(canvasIds[i]);
        }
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

    formatUnits: function (val) {
        var n = Number(val) || 0;
        return n.toLocaleString('en-PK', { minimumFractionDigits: 0, maximumFractionDigits: 0 }) + ' pcs';
    },

    makeGradient: function (ctx, height, rgb, topAlpha) {
        var g = ctx.createLinearGradient(0, 0, 0, height || 220);
        g.addColorStop(0, 'rgba(' + rgb + ',' + (topAlpha !== undefined ? topAlpha : 0.16) + ')');
        g.addColorStop(1, 'rgba(' + rgb + ',0.0)');
        return g;
    },

    renderAreaLine: function (canvasId, payload) {
        var self = this;
        this.waitForChartAndElement(canvasId, function (canvas) {
            self.destroy(canvasId);

            if (!payload || !Array.isArray(payload.labels) || payload.labels.length === 0) {
                return;
            }

            var ctx = canvas.getContext('2d');
            var h = canvas.parentElement ? canvas.parentElement.clientHeight : 220;
            var rawSets = Array.isArray(payload.datasets) ? payload.datasets : [];
            var datasets = rawSets.map(function (ds) {
                var color = ds.color || '#6366f1';
                var rgb = ds.rgb || '99, 102, 241';
                var obj = {
                    label: ds.label || '',
                    data: ds.data || [],
                    borderColor: color,
                    backgroundColor: ds.fill ? self.makeGradient(ctx, h, rgb, ds.topAlpha !== undefined ? ds.topAlpha : 0.16) : 'transparent',
                    fill: !!ds.fill,
                    tension: 0.36,
                    borderWidth: ds.dashed ? 2 : 2.5,
                    pointRadius: 3,
                    pointHoverRadius: 5.5,
                    pointBackgroundColor: '#ffffff',
                    pointBorderColor: color,
                    pointBorderWidth: 2,
                    yAxisID: ds.yAxisID || 'y'
                };
                if (ds.dashed) {
                    obj.borderDash = [5, 4];
                }
                return obj;
            });

            var valueFormat = payload.valueFormat || 'units';
            var scales = {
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
                    position: 'left',
                    border: { display: false },
                    grid: {
                        color: '#f1f5f9'
                    },
                    ticks: {
                        color: '#94a3b8',
                        font: { size: 11, family: "'Calibri', 'Segoe UI', sans-serif" },
                        padding: 8,
                        callback: function (value) { return self.formatCompact(value); }
                    }
                }
            };

            if (payload.dualAxis) {
                scales.y1 = {
                    beginAtZero: true,
                    position: 'right',
                    border: { display: false },
                    grid: { display: false },
                    ticks: {
                        color: '#10b981',
                        font: { size: 11, family: "'Calibri', 'Segoe UI', sans-serif" },
                        padding: 8,
                        precision: 0,
                        callback: function (value) { return self.formatCompact(value); }
                    }
                };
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
                    animation: {
                        duration: 420
                    },
                    plugins: {
                        legend: { display: false },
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
                                    var y = context.parsed.y;
                                    var fmt = (rawSets[context.datasetIndex] && rawSets[context.datasetIndex].valueFormat) || valueFormat;
                                    if (fmt === 'money') return ' ' + context.dataset.label + ': ' + self.formatMoney(y);
                                    if (fmt === 'count') return ' ' + context.dataset.label + ': ' + (Number(y) || 0).toLocaleString('en-PK');
                                    return ' ' + context.dataset.label + ': ' + self.formatUnits(y);
                                }
                            }
                        }
                    },
                    scales: scales
                }
            });
        });
    },

    renderDonut: function (canvasId, payload) {
        var self = this;
        this.waitForChartAndElement(canvasId, function (canvas) {
            self.destroy(canvasId);

            if (!payload || !Array.isArray(payload.values) || payload.values.length === 0) {
                return;
            }

            var values = payload.values.map(function (v) { return Math.max(0, Number(v) || 0); });
            var total = values.reduce(function (a, b) { return a + b; }, 0);
            if (total <= 0) return;

            var ctx = canvas.getContext('2d');
            var valueFormat = payload.valueFormat || 'units';

            self.instances[canvasId] = new Chart(ctx, {
                type: 'doughnut',
                data: {
                    labels: payload.labels || [],
                    datasets: [{
                        data: values,
                        backgroundColor: payload.colors || ['#6366f1', '#10b981', '#f59e0b', '#8b5cf6'],
                        borderWidth: 2,
                        borderColor: '#ffffff',
                        borderRadius: 6,
                        hoverOffset: 4
                    }]
                },
                options: {
                    responsive: true,
                    maintainAspectRatio: false,
                    cutout: '73%',
                    animation: {
                        duration: 450
                    },
                    plugins: {
                        legend: { display: false },
                        tooltip: {
                            enabled: true,
                            backgroundColor: 'rgba(255, 255, 255, 0.96)',
                            titleColor: '#0f172a',
                            bodyColor: '#334155',
                            borderColor: 'rgba(226, 232, 240, 0.95)',
                            borderWidth: 1,
                            cornerRadius: 12,
                            padding: 10,
                            boxPadding: 5,
                            usePointStyle: true,
                            titleFont: { size: 12, weight: 'bold', family: "'Calibri', 'Segoe UI', sans-serif" },
                            bodyFont: { size: 12, family: "'Calibri', 'Segoe UI', sans-serif" },
                            callbacks: {
                                label: function (context) {
                                    var v = Number(context.parsed) || 0;
                                    var pct = total > 0 ? ((v / total) * 100).toFixed(1) : '0.0';
                                    var formatted = valueFormat === 'money' ? self.formatMoney(v) : self.formatUnits(v);
                                    return ' ' + context.label + ': ' + formatted + ' (' + pct + '%)';
                                }
                            }
                        }
                    }
                }
            });
        });
    },

    renderGauge: function (canvasId, payload) {
        var self = this;
        this.waitForChartAndElement(canvasId, function (canvas) {
            self.destroy(canvasId);

            if (!payload) return;
            var max = Math.max(1, Number(payload.max) || 100);
            var val = Math.max(0, Math.min(max, Number(payload.value) || 0));
            var remainder = Math.max(0, max - val);

            var ctx = canvas.getContext('2d');
            self.instances[canvasId] = new Chart(ctx, {
                type: 'doughnut',
                data: {
                    labels: ['Progress', 'Remaining'],
                    datasets: [{
                        data: [val, remainder],
                        backgroundColor: [
                            payload.activeColor || '#10b981',
                            payload.trackColor || '#e2e8f0'
                        ],
                        borderWidth: 0,
                        borderRadius: 10,
                        hoverOffset: 0
                    }]
                },
                options: {
                    responsive: true,
                    maintainAspectRatio: false,
                    rotation: -90,
                    circumference: 180,
                    cutout: '78%',
                    animation: {
                        duration: 500
                    },
                    plugins: {
                        legend: { display: false },
                        tooltip: { enabled: false }
                    }
                }
            });
        });
    }
};
