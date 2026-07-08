document.addEventListener('DOMContentLoaded', () => {
    // DOM Elements
    const fileUpload = document.getElementById('file-upload');
    const fileNameDisplay = document.getElementById('file-name');
    const loadingState = document.getElementById('loading-state');
    const kpiGrid = document.querySelector('.kpi-grid');
    const filtersSection = document.querySelector('.filters-section');
    const themeToggleBtn = document.getElementById('theme-toggle');
    const dashboardContent = document.getElementById('dashboard-content');
    
    // Charts Instances
    let reportCharts = {};
    let globalData = [];

    // --- Theme Logic ---
    themeToggleBtn.addEventListener('click', () => {
        document.body.classList.toggle('light-mode');
        const isLight = document.body.classList.contains('light-mode');
        
        themeToggleBtn.innerHTML = isLight 
            ? '<i class="ph ph-moon"></i> <span>Modo Oscuro</span>' 
            : '<i class="ph ph-sun"></i> <span>Modo Claro</span>';
        
        // Redraw all charts if data exists
        if (globalData.length > 0) {
            Chart.defaults.color = getTextColorSecondary();
            applyFiltersAndRedraw();
        }
    });

    function getTextColorPrimary() { return getComputedStyle(document.body).getPropertyValue('--text-primary').trim(); }
    function getTextColorSecondary() { return getComputedStyle(document.body).getPropertyValue('--text-secondary').trim(); }
    function getGridColor() { return document.body.classList.contains('light-mode') ? 'rgba(0, 0, 0, 0.05)' : 'rgba(255, 255, 255, 0.05)'; }

    // Custom Plugin to draw totals on top of stacked bars
    const stackedTotalPlugin = {
        id: 'stackedTotal',
        afterDatasetsDraw: (chart) => {
            if (chart.config.type !== 'bar' || !chart.options.scales.x.stacked) return;
            const ctx = chart.ctx;
            chart.data.labels.forEach((label, i) => {
                let total = 0;
                let meta;
                chart.data.datasets.forEach((dataset, j) => {
                    const val = dataset.data[i] || 0;
                    total += val;
                    if (!meta && chart.getDatasetMeta(j).data[i]) meta = chart.getDatasetMeta(j).data[i];
                });
                if (total > 0 && meta) {
                    const isHorizontal = chart.options.indexAxis === 'y';
                    let minY = chart.chartArea.bottom;
                    let maxX = chart.chartArea.left;
                    
                    chart.data.datasets.forEach((dataset, j) => {
                        const barMeta = chart.getDatasetMeta(j).data[i];
                        if (barMeta) {
                            if (barMeta.y < minY) minY = barMeta.y;
                            if (barMeta.x > maxX) maxX = barMeta.x;
                        }
                    });
                    
                    ctx.save();
                    ctx.fillStyle = getTextColorPrimary(); // Dynamic text color for total
                    ctx.font = 'bold 12px "Outfit", sans-serif';
                    
                    if (isHorizontal) {
                        ctx.textAlign = 'left';
                        ctx.textBaseline = 'middle';
                        ctx.fillText(total, maxX + 5, meta.y);
                    } else {
                        ctx.textAlign = 'center';
                        ctx.textBaseline = 'bottom';
                        ctx.fillText(total, meta.x, minY - 5);
                    }
                    ctx.restore();
                }
            });
        }
    };

    // Register Plugins
    Chart.register(ChartDataLabels, stackedTotalPlugin);
    Chart.defaults.color = '#94a3b8'; // Default start
    Chart.defaults.font.family = '"Outfit", sans-serif';

    function getCommonOptions() {
        return {
            responsive: true,
            maintainAspectRatio: false,
            layout: { padding: { top: 40, right: 20, left: 10 } },
            plugins: {
                legend: { labels: { color: getTextColorPrimary(), padding: 20 } },
                datalabels: {
                    color: '#ffffff', // Labels inside bars/pies always white
                    font: { weight: 'bold', size: window.innerWidth < 768 ? 9 : 11 },
                    display: function(context) { return context.dataset.data[context.dataIndex] > 0; },
                    formatter: (value) => value
                }
            },
            scales: {
                x: { 
                    grid: { color: getGridColor() }, 
                    ticks: { color: getTextColorSecondary(), maxRotation: 45, minRotation: 0, autoSkip: false } 
                },
                y: { 
                    grid: { color: getGridColor() }, 
                    ticks: { color: getTextColorSecondary(), stepSize: 10, maxTicksLimit: 100 },
                    grace: '20%',
                    min: 0
                }
            }
        };
    }

    function formatName(rawName) {
        if (!rawName || rawName === 'N/A') return 'N/A';
        let name = String(rawName).split('_')[0].trim();
        let parts = name.split(' ').filter(Boolean);
        if (parts.length >= 2) {
            return `${parts[0]} ${parts[1].charAt(0)}.`;
        }
        return name;
    }

    function getPieOptions() {
        return {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
                legend: { position: 'right', labels: { color: getTextColorPrimary() } },
                datalabels: {
                    color: '#ffffff',
                    font: { weight: 'bold', size: 12 },
                    display: function(context) { return context.dataset.data[context.dataIndex] > 0; },
                    formatter: (value) => value
                }
            }
        };
    }

    function cloneOptions(baseOpts) {
        const cloned = JSON.parse(JSON.stringify(baseOpts));
        if (baseOpts.plugins && baseOpts.plugins.datalabels) {
            cloned.plugins.datalabels.display = baseOpts.plugins.datalabels.display;
            cloned.plugins.datalabels.formatter = baseOpts.plugins.datalabels.formatter;
        }
        return cloned;
    }

    // --- Auto Load Logic ---
    function initDashboard() {
        showLoading(true);
        fetch('./data/MANTIS.xlsx')
            .then(res => {
                if (!res.ok) throw new Error("File not found or network error");
                return res.arrayBuffer();
            })
            .then(data => {
                const workbook = XLSX.read(data, { type: 'array', cellDates: true });
                const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
                let jsonData = XLSX.utils.sheet_to_json(firstSheet, { raw: true });
                
                // Forzar formato DD/MM/YYYY para cualquier campo tipo Fecha
                jsonData = jsonData.map(row => {
                    const newRow = {};
                    for (let key in row) {
                        if (row[key] instanceof Date) {
                            const d = row[key];
                            const day = String(d.getUTCDate()).padStart(2, '0');
                            const month = String(d.getUTCMonth() + 1).padStart(2, '0');
                            const year = d.getUTCFullYear();
                            newRow[key] = `${day}/${month}/${year}`;
                        } else {
                            newRow[key] = row[key];
                        }
                    }
                    return newRow;
                });
                
                globalData = jsonData;
                Chart.defaults.color = getTextColorSecondary(); // Set default global font color
                populateFilters(jsonData);
                applyFiltersAndRedraw();
                showLoading(false);
            })
            .catch(error => {
                console.error("Error loading Excel file:", error);
                document.getElementById('loading-state').innerHTML = `<i class="ph ph-warning-circle state-icon" style="color:#ef4444;"></i>
                                                                      <h2>Error al cargar los datos</h2>
                                                                      <p>Asegúrate de tener el archivo "MANTIS.xlsx" en la carpeta "data".</p>`;
            });
    }

    // Inicializar automáticamente al cargar la página
    initDashboard();

    function showLoading(isLoading) {
        if (isLoading) {
            loadingState.classList.add('active');
            dashboardContent.classList.remove('active');
        } else {
            loadingState.classList.remove('active');
            dashboardContent.classList.add('active');
        }
    }

    // --- Filter Logic ---
    function populateFilters(data) {
        const createFilter = (id, label, field) => {
            const uniqueValues = [...new Set(data.map(item => item[field]).filter(Boolean))].sort();
            const group = document.createElement('div');
            group.className = 'filter-group';
            group.innerHTML = `<label for="${id}"><i class="ph ph-funnel"></i> ${label}</label>
                               <select id="${id}" class="filter-select">
                                   <option value="all">Todos</option>
                                   ${uniqueValues.map(v => `<option value="${v}">${v}</option>`).join('')}
                               </select>`;
            return group;
        };

        filtersSection.innerHTML = '';
        filtersSection.appendChild(createFilter('filter-project', 'Proyecto', 'Proyecto'));
        filtersSection.appendChild(createFilter('filter-stage', 'Etapa de Revisión', 'Etapa de Revisión'));
        filtersSection.appendChild(createFilter('filter-category', 'Categoría', 'Categoría'));

        document.querySelectorAll('.filter-select').forEach(select => {
            select.addEventListener('change', applyFiltersAndRedraw);
        });
    }

    function applyFiltersAndRedraw() {
        const proj = document.getElementById('filter-project')?.value || 'all';
        const stage = document.getElementById('filter-stage')?.value || 'all';
        const cat = document.getElementById('filter-category')?.value || 'all';

        const filteredData = globalData.filter(row => {
            const matchProj = proj === 'all' || row['Proyecto'] === proj;
            const matchStage = stage === 'all' || row['Etapa de Revisión'] === stage;
            const matchCat = cat === 'all' || row['Categoría'] === cat;
            return matchProj && matchStage && matchCat;
        });

        updateKPIs(filteredData);
        renderAllStatisticalReports(filteredData);
    }

    // --- KPIs Logic ---
    function updateKPIs(data) {
        const total = data.length;
        
        // DRE: DE / (DE + DV)
        // DE = Defectos en 1era etapa (todos, ya que en teoría son puros NO)
        // DV = Defectos en 2da etapa donde DEFECTO_EVADIDO es SI
        let deCount = 0;
        let dvCount = 0;
        let defectoEvadidoKey = Object.keys(data[0] || {}).find(k => {
            let upper = k.toUpperCase();
            return upper.includes('DEFECTO_EVADIDO') || (upper.includes('DEFECTO') && upper.includes('EVADIDO'));
        });

        data.forEach(d => {
            const stage = String(d['Etapa de Revisión'] || '').toLowerCase();
            const evadidoVal = defectoEvadidoKey ? String(d[defectoEvadidoKey] || '').toUpperCase().trim() : '';
            
            if (stage.match(/1ra|1era|1er|primera/i)) {
                deCount++;
            } else if (stage.match(/2da|2do|segunda/i)) {
                if (evadidoVal === 'SI') {
                    dvCount++;
                }
            }
        });

        let dre = '0.00%';
        if ((deCount + dvCount) > 0) {
            dre = ((deCount / (deCount + dvCount)) * 100).toFixed(2) + '%';
        }

        // Promedio TMEF
        let tmefKey = Object.keys(data[0] || {}).find(k => k.toUpperCase().includes('TMEF'));
        let tmefAvg = '0.00min';
        if (tmefKey) {
            const validTMEFs = data.map(d => parseFloat(d[tmefKey])).filter(v => !isNaN(v));
            if (validTMEFs.length > 0) {
                const sum = validTMEFs.reduce((a, b) => a + b, 0);
                tmefAvg = (sum / validTMEFs.length).toFixed(2) + 'min';
            }
        }

        // Testers
        const testersCount = new Set(data.map(d => d['Tester']).filter(Boolean)).size;

        document.getElementById('kpi-total').textContent = total;
        document.getElementById('kpi-dre').textContent = dre;
        document.getElementById('kpi-tmef').textContent = tmefAvg;
        document.getElementById('kpi-testers').textContent = testersCount;
    }

    // --- Core Data Grouping Functions ---
    function smartSort(a, b) {
        const dateRegex = /^(\d{2})\/(\d{2})\/(\d{4})$/;
        const matchA = String(a).match(dateRegex);
        const matchB = String(b).match(dateRegex);
        if (matchA && matchB) {
            const strA = `${matchA[3]}${matchA[2]}${matchA[1]}`;
            const strB = `${matchB[3]}${matchB[2]}${matchB[1]}`;
            return strA.localeCompare(strB);
        }
        return String(a).localeCompare(String(b));
    }
    function group1D(data, key) {
        return data.reduce((acc, row) => {
            const val = row[key] || 'N/A';
            acc[val] = (acc[val] || 0) + 1;
            return acc;
        }, {});
    }

    function group2DByMonth(data, keyDate, keyCategory) {
        const grouped = {};
        const allKey2 = new Set();
        const monthNames = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"];

        data.forEach(row => {
            let dateStr = row[keyDate];
            let v1 = 'N/A';
            if (dateStr) {
                const dateRegex = /^(\d{2})\/(\d{2})\/(\d{4})$/;
                const match = String(dateStr).match(dateRegex);
                if (match) {
                    const month = parseInt(match[2], 10) - 1;
                    const year = match[3];
                    // Guardamos la key con formato YYYY-MM para que se ordene alfabéticamente de forma correcta
                    v1 = `${year}-${match[2]} (${monthNames[month]} ${year})`;
                } else {
                    v1 = String(dateStr);
                }
            }
            let v2 = row[keyCategory] || 'N/A';
            if (keyCategory === 'Programador' || keyCategory === 'Tester') v2 = formatName(v2);
            
            if (!grouped[v1]) grouped[v1] = {};
            grouped[v1][v2] = (grouped[v1][v2] || 0) + 1;
            allKey2.add(v2);
        });

        // Ordenamos las llaves crudas (YYYY-MM)
        const labelsRaw = Object.keys(grouped).sort(); 
        // Extraemos solo la parte bonita "(Mes Año)" para mostrar en el gráfico
        const labels = labelsRaw.map(l => l.includes(' (') ? l.split(' (')[1].replace(')', '') : l);
        
        const categories = Array.from(allKey2).sort(smartSort);
        
        const datasets = categories.map(cat => {
            return {
                label: cat,
                data: labelsRaw.map(lbl => grouped[lbl][cat] || 0)
            };
        });

        return { labels, datasets };
    }


    function group2D(data, key1, key2) {
        const grouped = {};
        const allKey2 = new Set();
        
        data.forEach(row => {
            let v1 = row[key1] || 'N/A';
            let v2 = row[key2] || 'N/A';
            if (key1 === 'Programador' || key1 === 'Tester') v1 = formatName(v1);
            if (key2 === 'Programador' || key2 === 'Tester') v2 = formatName(v2);
            
            if (!grouped[v1]) grouped[v1] = {};
            grouped[v1][v2] = (grouped[v1][v2] || 0) + 1;
            allKey2.add(v2);
        });

        const labels = Object.keys(grouped).sort(smartSort);
        const categories = Array.from(allKey2).sort(smartSort);
        
        const datasets = categories.map(cat => {
            return {
                label: cat,
                data: labels.map(lbl => grouped[lbl][cat] || 0)
            };
        });

        return { labels, datasets };
    }

    function group3D_CombinedX(data, key1, key2, key3) {
        const grouped = {};
        const allKey3 = new Set();
        
        data.forEach(row => {
            let v1 = row[key1] || 'N/A';
            let v2 = row[key2] || 'N/A';
            let v3 = row[key3] || 'N/A';
            if (key1 === 'Programador' || key1 === 'Tester') v1 = formatName(v1);
            if (key2 === 'Programador' || key2 === 'Tester') v2 = formatName(v2);
            if (key3 === 'Programador' || key3 === 'Tester') v3 = formatName(v3);
            
            const combinedX = `${v1}||${v2}`;
            
            if (!grouped[combinedX]) grouped[combinedX] = {};
            grouped[combinedX][v3] = (grouped[combinedX][v3] || 0) + 1;
            allKey3.add(v3);
        });

        // Ordenar alfabéticamente para que se agrupen primero por Programador
        const rawLabels = Object.keys(grouped).sort();
        const categories = Array.from(allKey3).sort(smartSort);
        
        const datasets = categories.map(cat => {
            return {
                label: cat,
                data: rawLabels.map(lbl => grouped[lbl][cat] || 0)
            };
        });

        // Crear etiquetas multilínea [Prioridad, Programador]
        const formattedLabels = rawLabels.map(lbl => {
            const parts = lbl.split("||");
            return [parts[1], parts[0]]; 
        });

        // Limpiar los nombres de programador repetidos para simular agrupación (estilo Excel)
        let currentProg = null;
        let progStartIndex = 0;
        
        for (let i = 0; i <= formattedLabels.length; i++) {
            const prog = i < formattedLabels.length ? formattedLabels[i][1] : null;
            if (prog !== currentProg) {
                if (currentProg !== null) {
                    const groupLength = i - progStartIndex;
                    const middleIndex = progStartIndex + Math.floor(groupLength / 2);
                    for (let j = progStartIndex; j < i; j++) {
                        if (j !== middleIndex) {
                            formattedLabels[j][1] = ""; 
                        }
                    }
                }
                currentProg = prog;
                progStartIndex = i;
            }
        }

        const rawLabelsProgMap = rawLabels.map(lbl => lbl.split("||")[0]);

        return { labels: formattedLabels, datasets, isGroupedX: true, rawLabelsProgMap };
    }



    // --- 12 Statistical Reports Generation via Carousel ---
    let currentReportIndex = 0;
    let currentCarouselData = [];
    let activeCarouselChart = null;
    const defaultColors = ['#3b82f6', '#8b5cf6', '#10b981', '#f59e0b', '#ef4444', '#ec4899', '#06b6d4'];

    const reportTitles = [
        "Distribución de Incidencias por Tester y Estado",
        "Distribución de Incidencias por Programador y Estado",
        "Distribución de Incidencias por Gravedad y Resolución",
        "Distribución de Incidencias por Prioridad y Resolución",
        "Distribución de Incidencias por Programador y Resolución",
        "Distribución de Incidencias por Mes y Tester",
        "Distribución de Incidencias por Programador y Prioridad",
        "Distribución de Incidencias por Gravedad y Prioridad",
        "Distribución de Incidencias por Tester y Programador",
        "Distribución de Incidencias por Tester y Gravedad",
        "Distribución de Incidencias por Tester y Prioridad",
        "Distribución de Incidencias por Estado",
        "Distribución de Incidencias por Prioridad",
        "Distribución de Incidencias por Mes y Gravedad",
        "Análisis de Efectividad de Resolución por Programador y Prioridad"
    ];

    function renderAllStatisticalReports(data) {
        currentCarouselData = data;
        setupCarouselUI();
        renderCurrentReport();
    }

    function setupCarouselUI() {
        const dotsContainer = document.getElementById('carousel-dots');
        dotsContainer.innerHTML = '';
        reportTitles.forEach((_, index) => {
            const dot = document.createElement('div');
            dot.className = 'carousel-dot' + (index === currentReportIndex ? ' active' : '');
            dot.addEventListener('click', () => {
                currentReportIndex = index;
                renderCurrentReport();
            });
            dotsContainer.appendChild(dot);
        });

        document.getElementById('btn-prev').onclick = () => {
            currentReportIndex = (currentReportIndex - 1 + reportTitles.length) % reportTitles.length;
            renderCurrentReport();
        };
        
        document.getElementById('btn-next').onclick = () => {
            currentReportIndex = (currentReportIndex + 1) % reportTitles.length;
            renderCurrentReport();
        };
    }

    function calculateReportData(reportId, data) {
        let result = {};
        switch(reportId) {
            case "1": result = { ...group2D(data, 'Tester', 'Estado'), type: 'stacked', xLabel: 'Tester', yLabel: 'Nº Incidencias', legendTitle: 'Estado' }; break;
            case "2": result = { ...group2D(data, 'Programador', 'Estado'), type: 'stacked', xLabel: 'Programador', yLabel: 'Nº Incidencias', legendTitle: 'Estado' }; break;
            case "3": result = { ...group2D(data, 'Gravedad', 'Resolución'), type: 'grouped', xLabel: 'Gravedad', yLabel: 'Nº Incidencias', legendTitle: 'Resolución' }; break;
            case "4": result = { ...group2D(data, 'Prioridad', 'Resolución'), type: 'grouped', xLabel: 'Prioridad', yLabel: 'Nº Incidencias', legendTitle: 'Resolución' }; break;
            case "5": result = { ...group2D(data, 'Programador', 'Resolución'), type: 'stacked', xLabel: 'Programador', yLabel: 'Nº Incidencias', legendTitle: 'Resolución' }; break;
            case "6": result = { ...group2DByMonth(data, 'Fecha de envío', 'Tester'), type: 'line', xLabel: 'Mes de Envío', yLabel: 'Nº Incidencias (Total por Mes)', legendTitle: 'Tester' }; break;
            case "7": result = { ...group2D(data, 'Programador', 'Prioridad'), type: 'stacked', xLabel: 'Programador', yLabel: 'Nº Incidencias', legendTitle: 'Prioridad' }; break;
            case "8": result = { ...group2D(data, 'Gravedad', 'Prioridad'), type: 'grouped', xLabel: 'Gravedad', yLabel: 'Nº Incidencias', legendTitle: 'Prioridad' }; break;
            case "9": result = { ...group2D(data, 'Tester', 'Programador'), type: 'stacked', xLabel: 'Tester', yLabel: 'Nº Incidencias', legendTitle: 'Programador' }; break;
            case "10": result = { ...group2D(data, 'Tester', 'Gravedad'), type: 'stacked-horizontal', xLabel: 'Tester', yLabel: 'Nº Incidencias', legendTitle: 'Gravedad' }; break;
            case "11": result = { ...group2D(data, 'Tester', 'Prioridad'), type: 'stacked', xLabel: 'Tester', yLabel: 'Nº Incidencias', legendTitle: 'Prioridad' }; break;
            case "12": result = { data: group1D(data, 'Estado'), type: 'pie', legendTitle: 'Estado' }; break;
            case "13": result = { data: group1D(data, 'Prioridad'), type: 'pie', legendTitle: 'Prioridad' }; break;
            case "14": result = { ...group2DByMonth(data, 'Fecha de envío', 'Gravedad'), type: 'stacked-horizontal', xLabel: 'Mes de Envío', yLabel: 'Nº Incidencias (Total por Mes)', legendTitle: 'Gravedad' }; break;
            case "15": result = { ...group3D_CombinedX(data, 'Programador', 'Prioridad', 'Resolución'), type: 'stacked', xLabel: 'Programador (Prioridad)', yLabel: 'Nº Incidencias', legendTitle: 'Resolución' }; break;
        }
        return result;
    }

    function renderCurrentReport() {
        document.getElementById('carousel-title').textContent = reportTitles[currentReportIndex];
        document.getElementById('carousel-counter').textContent = `Reporte ${currentReportIndex + 1} de ${reportTitles.length}`;
        
        const dots = document.querySelectorAll('.carousel-dot');
        dots.forEach((dot, idx) => {
            dot.classList.toggle('active', idx === currentReportIndex);
        });

        const reportId = String(currentReportIndex + 1);
        const reportData = calculateReportData(reportId, currentCarouselData);
        
        const scrollWrapper = document.getElementById('chart-scroll-wrapper');
        if (scrollWrapper) {
            const numLabels = reportData.labels ? reportData.labels.length : (reportData.data ? Object.keys(reportData.data).length : 0);
            
            // Calc max value to dynamically expand vertical height
            let maxValue = 0;
            if (reportData.datasets) {
                reportData.datasets.forEach(ds => {
                    ds.data.forEach(val => {
                        if (val > maxValue) maxValue = val;
                    });
                });
            }

            // Ancho dinamico
            if (reportData.type !== 'pie' && numLabels > 8) {
                const minWidth = Math.max(100, numLabels * 60);
                scrollWrapper.style.minWidth = `max(100%, ${minWidth}px)`;
            } else {
                scrollWrapper.style.minWidth = '100%';
            }

            // Alto dinamico (expandir verticalmente si hay un pico alto para stepSize 5)
            if (reportData.type === 'line' && maxValue > 50) {
                // Necesitamos aprox 4px de altura por unidad para que el salto de 5 sea legible (aprox 20px entre líneas)
                const reqHeight = maxValue * 4; 
                scrollWrapper.style.minHeight = `${Math.max(500, reqHeight)}px`;
            } else {
                scrollWrapper.style.minHeight = '100%';
            }
        }

        const canvas = document.getElementById('active-report-chart');
        if (!canvas) return;
        const ctx = canvas.getContext('2d');

        if (activeCarouselChart) activeCarouselChart.destroy();

        if (reportData.type === 'pie') {
            const chartPieOptions = cloneOptions(getPieOptions());
            chartPieOptions.plugins.title = { display: true, text: reportTitles[currentReportIndex].toUpperCase(), color: getTextColorPrimary(), font: { size: 14, weight: 'bold', family: '"Outfit", sans-serif' }, padding: { bottom: 20 } };
            chartPieOptions.plugins.legend.title = { display: true, text: reportData.legendTitle, color: getTextColorSecondary(), font: { weight: 'bold' } };

            const sortedLabels = Object.keys(reportData.data).sort(smartSort);
            activeCarouselChart = new Chart(ctx, {
                type: 'pie',
                data: {
                    labels: sortedLabels,
                    datasets: [{ data: sortedLabels.map(l => reportData.data[l]), backgroundColor: defaultColors, borderWidth: 0 }]
                },
                options: chartPieOptions
            });
        } else if (reportData.type === 'line') {
            reportData.datasets.forEach((ds, i) => {
                ds.borderColor = defaultColors[i % defaultColors.length];
                ds.tension = 0; // Straight lines to guarantee no dipping
                ds.fill = false;
            });

            const lineOptions = cloneOptions(getCommonOptions());
            lineOptions.plugins.title = { display: true, text: reportTitles[currentReportIndex].toUpperCase(), color: getTextColorPrimary(), font: { size: 14, weight: 'bold', family: '"Outfit", sans-serif' }, padding: { bottom: 20 } };
            lineOptions.scales.x.title = { display: true, text: reportData.xLabel, color: getTextColorSecondary(), font: { weight: 'bold' } };
            // Separar los puntos de los bordes laterales
            lineOptions.scales.x.offset = true; 
            
            lineOptions.scales.y.title = { display: true, text: reportData.yLabel, color: getTextColorSecondary(), font: { weight: 'bold' } };
            
            // Forzar inicio en 0 y añadir padding en la parte superior
            lineOptions.scales.y.min = 0;
            lineOptions.scales.y.beginAtZero = true;
            lineOptions.scales.y.grace = '15%'; // Añade 15% de espacio extra arriba
            
            // Forzar steps de 5 a 5
            lineOptions.scales.y.ticks.stepSize = 5;
            lineOptions.scales.y.ticks.maxTicksLimit = 50; 
            
            lineOptions.plugins.legend.title = { display: true, text: reportData.legendTitle, color: getTextColorSecondary(), font: { weight: 'bold' } };
            lineOptions.plugins.datalabels.anchor = function(context) {
                const isLast = context.dataIndex === context.dataset.data.length - 1;
                return isLast ? 'center' : 'end';
            };
            lineOptions.plugins.datalabels.align = function(context) {
                const isLast = context.dataIndex === context.dataset.data.length - 1;
                return isLast ? 'right' : 'end';
            };
            lineOptions.plugins.datalabels.color = getTextColorPrimary();
            lineOptions.plugins.datalabels.display = function(context) {
                const val = context.dataset.data[context.dataIndex];
                if (val <= 0) return false;
                
                // Si múltiples líneas coinciden en el mismo valor exacto, 
                // solo mostramos la etiqueta de la primera línea para no saturar.
                const allDatasets = context.chart.data.datasets;
                for (let i = 0; i < context.datasetIndex; i++) {
                    if (allDatasets[i].data[context.dataIndex] === val) {
                        return false;
                    }
                }
                return true;
            };

            activeCarouselChart = new Chart(ctx, {
                type: 'line',
                data: reportData,
                options: lineOptions
            });
        } else {
            reportData.datasets.forEach((ds, i) => {
                ds.backgroundColor = defaultColors[i % defaultColors.length];
                ds.borderRadius = 4;
                ds.maxBarThickness = 80;
            });

            const isStacked = reportData.type === 'stacked' || reportData.type === 'stacked-horizontal';
            const isHorizontal = reportData.type === 'stacked-horizontal';
            const barOptions = cloneOptions(getCommonOptions());
            barOptions.plugins.title = { display: true, text: reportTitles[currentReportIndex].toUpperCase(), color: getTextColorPrimary(), font: { size: 14, weight: 'bold', family: '"Outfit", sans-serif' }, padding: { bottom: 20 } };
            
            if (isHorizontal) {
                barOptions.indexAxis = 'y';
                barOptions.scales.x.title = { display: true, text: reportData.yLabel, color: getTextColorSecondary(), font: { weight: 'bold' } };
                barOptions.scales.y.title = { display: true, text: reportData.xLabel, color: getTextColorSecondary(), font: { weight: 'bold' } };
                
                // En gráficos horizontales, el Eje X es el de los valores numéricos
                barOptions.scales.x.min = 0;
                barOptions.scales.x.grace = '10%'; // Evita que se corten los números totales a la derecha
                barOptions.scales.x.ticks = barOptions.scales.x.ticks || {};
                barOptions.scales.x.ticks.stepSize = 10;
                barOptions.scales.x.ticks.maxTicksLimit = 100;
            } else {
                barOptions.scales.x.title = { display: true, text: reportData.xLabel, color: getTextColorSecondary(), font: { weight: 'bold' } };
                barOptions.scales.y.title = { display: true, text: reportData.yLabel, color: getTextColorSecondary(), font: { weight: 'bold' } };
            }
            barOptions.plugins.legend.title = { display: true, text: reportData.legendTitle, color: getTextColorSecondary(), font: { weight: 'bold' } };
            
            if (isStacked) {
                barOptions.scales.x.stacked = true;
                barOptions.scales.y.stacked = true;
                barOptions.plugins.datalabels.anchor = 'center';
                barOptions.plugins.datalabels.align = 'center';
            } else {
                barOptions.plugins.datalabels.anchor = 'end';
                barOptions.plugins.datalabels.align = 'top';
                barOptions.plugins.datalabels.color = getTextColorPrimary();
            }

            if (reportData.isGroupedX) {
                barOptions.scales.x.ticks.maxRotation = 0;
                barOptions.scales.x.ticks.minRotation = 0;
                barOptions.scales.x.grid.color = (context) => {
                    if (context.index > 0 && reportData.rawLabelsProgMap) {
                        const prevLabelProg = reportData.rawLabelsProgMap[context.index - 1];
                        const currLabelProg = reportData.rawLabelsProgMap[context.index];
                        if (currLabelProg !== prevLabelProg) {
                            return document.body.classList.contains('light-mode') ? 'rgba(0,0,0,0.3)' : 'rgba(255,255,255,0.3)';
                        }
                    }
                    return getGridColor();
                };
                barOptions.scales.x.grid.lineWidth = (context) => {
                    if (context.index > 0 && reportData.rawLabelsProgMap) {
                        const prevLabelProg = reportData.rawLabelsProgMap[context.index - 1];
                        const currLabelProg = reportData.rawLabelsProgMap[context.index];
                        if (currLabelProg !== prevLabelProg) {
                            return 2;
                        }
                    }
                    return 1;
                };
            }

            activeCarouselChart = new Chart(ctx, {
                type: 'bar',
                data: reportData,
                options: barOptions
            });
        }
    }
});
