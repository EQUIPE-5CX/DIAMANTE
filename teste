<!DOCTYPE html>
<html lang="pt-BR">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>BI Executivo - Coberturas Diamante</title>
    <script src="https://cdn.tailwindcss.com"></script>
    <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
    <script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
    <style>
        @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');
        
        :root {
            --coke-red: #F40009;
            --premium-black: #0f172a;
            --glass-bg: rgba(255, 255, 255, 0.8);
        }

        body {
            font-family: 'Plus Jakarta Sans', sans-serif;
            background-color: #f1f5f9;
            background-image: radial-gradient(#cbd5e1 0.5px, transparent 0.5px);
            background-size: 24px 24px;
            color: var(--premium-black);
        }

        .glass {
            background: var(--glass-bg);
            backdrop-filter: blur(12px);
            -webkit-backdrop-filter: blur(12px);
            border: 1px solid rgba(255, 255, 255, 0.3);
        }

        .premium-card {
            background: white;
            border-radius: 1.25rem;
            box-shadow: 0 10px 15px -3px rgba(0, 0, 0, 0.04), 0 4px 6px -4px rgba(0, 0, 0, 0.02);
            transition: transform 0.2s ease, box-shadow 0.2s ease;
            border: 1px solid #e2e8f0;
        }

        .premium-card:hover {
            transform: translateY(-2px);
            box-shadow: 0 20px 25px -5px rgba(0, 0, 0, 0.05);
        }

        .coke-gradient {
            background: linear-gradient(135deg, #F40009 0%, #b91c1c 100%);
        }

        .gauge-canvas-wrapper {
            position: relative;
            height: 70px;
            width: 100%;
            margin-top: 0.5rem;
        }

        .section-header {
            display: flex;
            align-items: center;
            gap: 12px;
            margin: 2rem 0 1rem 0;
        }

        .section-accent {
            width: 4px;
            height: 24px;
            background: var(--coke-red);
            border-radius: 2px;
        }

        .custom-scrollbar::-webkit-scrollbar {
            width: 6px;
        }
        .custom-scrollbar::-webkit-scrollbar-track {
            background: #f1f5f9;
        }
        .custom-scrollbar::-webkit-scrollbar-thumb {
            background: #cbd5e1;
            border-radius: 10px;
        }

        select {
            appearance: none;
            background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' fill='none' viewBox='0 0 24 24' stroke='%2364748b'%3E%3Cpath stroke-linecap='round' stroke-linejoin='round' stroke-width='2' d='M19 9l-7 7-7-7'%3E%3C/path%3E%3C/svg%3E");
            background-repeat: no-repeat;
            background-position: right 0.75rem center;
            background-size: 1rem;
        }

        .brand-glow {
            filter: drop-shadow(0 0 8px rgba(244, 0, 9, 0.2));
        }

        .rank-badge {
            width: 28px;
            height: 28px;
            display: flex;
            align-items: center;
            justify-content: center;
            border-radius: 8px;
            font-size: 0.75rem;
            font-weight: 800;
        }

        .toggle-btn {
            transition: all 0.3s cubic-bezier(0.4, 0, 0.2, 1);
        }
    </style>
</head>
<body class="p-4 lg:p-8">

    <!-- Header Executivo -->
    <header class="max-w-7xl mx-auto mb-8">
        <div class="glass rounded-3xl p-6 shadow-xl flex flex-col lg:flex-row justify-between items-center gap-6 border border-white">
            <div class="flex items-center gap-6">
                <div class="coke-gradient p-4 rounded-2xl shadow-lg brand-glow">
                    <svg width="42" height="42" viewBox="0 0 100 100" fill="white">
                        <path d="M50 5C25.1 5 5 25.1 5 50s20.1 45 45 45 45-20.1 45-45S74.9 5 50 5zm0 82c-20.4 0-37-16.6-37-37s16.6-37 37-37 37 16.6 37 37-16.6 37-37 37z"/>
                        <path d="M50 25c-13.8 0-25 11.2-25 25s11.2 25 25 25 25-11.2 25-25-11.2-25-25-25zm0 42c-9.4 0-17-7.6-17-17s7.6-17 17-17 17 7.6 17 17-7.6 17-17 17z"/>
                        <circle cx="50" cy="50" r="8"/>
                    </svg>
                </div>
                <div>
                    <h1 class="text-2xl font-extrabold tracking-tight text-slate-900 uppercase italic">Performance <span class="text-red-600">Diamante</span></h1>
                    <div class="flex items-center gap-2 mt-1">
                        <span class="px-2 py-0.5 bg-slate-100 text-slate-500 text-[10px] font-bold rounded-md uppercase tracking-wider">Coca-Cola FEMSA</span>
                        <span class="w-1 h-1 bg-slate-300 rounded-full"></span>
                        <span id="currentTime" class="text-[10px] text-slate-400 font-medium">Control Room v4.0</span>
                    </div>
                </div>
            </div>
            
            <div class="flex items-center gap-3">
                <input type="file" id="fileInput" accept=".xlsx, .xls" class="hidden">
                <button onclick="document.getElementById('fileInput').click()" class="coke-gradient text-white px-6 py-3 rounded-xl font-bold hover:opacity-90 transition-all shadow-md flex items-center gap-2 text-sm">
                    <svg class="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2.5" d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-8l-4-4m0 0L8 8m4-4v12"></path></svg>
                    Importar BI
                </button>
            </div>
        </div>
    </header>

    <main class="max-w-7xl mx-auto">
        <!-- Filtros Inteligentes -->
        <section class="premium-card p-6 mb-8 grid grid-cols-1 md:grid-cols-4 gap-6 items-end">
            <div class="space-y-2">
                <label class="text-[10px] font-bold text-slate-400 uppercase tracking-widest ml-1">Região/Zona</label>
                <select id="filterZona" class="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl font-semibold text-sm focus:ring-2 focus:ring-red-500 transition-all outline-none"></select>
            </div>
            <div class="space-y-2">
                <label class="text-[10px] font-bold text-slate-400 uppercase tracking-widest ml-1">Unidade/Setor</label>
                <select id="filterSetor" class="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl font-semibold text-sm focus:ring-2 focus:ring-red-500 transition-all outline-none"></select>
            </div>
            <div class="space-y-2">
                <label class="text-[10px] font-bold text-slate-400 uppercase tracking-widest ml-1">Ciclo/Dia</label>
                <select id="filterDia" class="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl font-semibold text-sm focus:ring-2 focus:ring-red-500 transition-all outline-none"></select>
            </div>
            <button onclick="clearFilters()" class="w-full p-3 bg-slate-900 text-white rounded-xl font-bold text-xs uppercase tracking-widest hover:bg-black transition-all flex items-center justify-center gap-2">
                <svg class="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2.5" d="M6 18L18 6M6 6l12 12"></path></svg>
                Limpar Visão
            </button>
        </section>

        <div id="dashboardContent" class="hidden animate-in fade-in duration-500">
            <!-- KPIs de Topo -->
            <div class="grid grid-cols-1 md:grid-cols-3 gap-6 mb-8">
                <div class="premium-card p-6 overflow-hidden relative">
                    <div class="absolute top-0 right-0 w-32 h-32 bg-red-50 rounded-full -mr-16 -mt-16 opacity-50"></div>
                    <p class="text-[11px] font-bold text-slate-400 uppercase tracking-wider mb-2">Eficiência Cobertura</p>
                    <div class="flex items-end gap-2">
                        <span id="kpiAvg" class="text-4xl font-extrabold text-slate-900">0%</span>
                        <span class="text-emerald-500 text-xs font-bold mb-1.5 flex items-center">
                            <svg class="w-3 h-3" fill="currentColor" viewBox="0 0 20 20"><path d="M5.293 9.707a1 1 0 010-1.414l4-4a1 1 0 011.414 0l4 4a1 1 0 01-1.414 1.414L11 7.414V15a1 1 0 11-2 0V7.414L6.707 9.707a1 1 0 01-1.414 0z"></path></svg>
                            Atual
                        </span>
                    </div>
                </div>

                <div class="premium-card p-6">
                    <p class="text-[11px] font-bold text-slate-400 uppercase tracking-wider mb-2">Mix Diamante (Full)</p>
                    <div class="flex items-end gap-3">
                        <span id="kpiMix" class="text-4xl font-extrabold text-slate-900">0</span>
                        <div class="flex flex-col">
                            <span class="text-[10px] font-bold text-slate-500 uppercase">PDVs</span>
                            <span id="kpiMixPerc" class="text-xs font-bold text-red-600">0% do total</span>
                        </div>
                    </div>
                </div>

                <div class="premium-card p-6 border-r-4 border-amber-400">
                    <p class="text-[11px] font-bold text-slate-400 uppercase tracking-wider mb-3">Share de Presença Líder</p>
                    <div class="flex items-center gap-4">
                        <div id="leaderIcon" class="w-12 h-12 bg-slate-50 rounded-xl flex items-center justify-center border border-slate-100 shadow-inner"></div>
                        <div>
                            <span id="kpiLeader" class="text-lg font-extrabold text-slate-900 block leading-tight uppercase tracking-tight">---</span>
                            <span id="leaderCoverage" class="text-[10px] font-bold text-emerald-600 uppercase">0% Penetração</span>
                        </div>
                    </div>
                </div>
            </div>

            <!-- Rankings -->
            <div class="grid grid-cols-1 lg:grid-cols-2 gap-8 mb-10">
                <div>
                    <div class="section-header">
                        <div class="section-accent"></div>
                        <h2 class="text-xs font-extrabold uppercase tracking-[0.2em] text-slate-500">Ranking Regional (Zonas)</h2>
                    </div>
                    <div id="rankingZona" class="premium-card overflow-hidden"></div>
                </div>
                <div>
                    <div class="section-header">
                        <div class="section-accent"></div>
                        <h2 class="text-xs font-extrabold uppercase tracking-[0.2em] text-slate-500">Top 5 Unidades (Setores)</h2>
                    </div>
                    <div id="rankingSetor" class="premium-card overflow-hidden"></div>
                </div>
            </div>

            <!-- Gauges de Marcas -->
            <div class="section-header">
                <div class="section-accent"></div>
                <h2 class="text-xs font-extrabold uppercase tracking-[0.2em] text-slate-500" id="brandSectionTitle">Presença por Marca</h2>
            </div>
            <div id="brandGauges" class="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-4 mb-10"></div>

            <!-- Tabela de Gaps PDV -->
            <div class="premium-card overflow-hidden mb-12">
                <div class="p-5 bg-slate-900 flex justify-between items-center flex-wrap gap-4">
                    <div class="flex items-center gap-3">
                        <div id="statusPulse" class="w-2 h-2 bg-red-500 rounded-full animate-pulse"></div>
                        <h2 id="tableTitle" class="text-[11px] font-extrabold text-white uppercase tracking-widest">Painel de Oportunidades por PDV</h2>
                    </div>
                    
                    <div class="flex items-center gap-2">
                        <!-- Novo Botão de Mix Completo -->
                        <button id="toggleMixCompleto" onclick="toggleViewMode()" class="toggle-btn flex items-center gap-2 bg-white/10 hover:bg-white/20 text-white text-[10px] font-bold px-4 py-2 rounded-xl backdrop-blur-md border border-white/10 transition-all">
                            <div id="toggleIcon" class="w-4 h-4 rounded-md border-2 border-white/30 flex items-center justify-center transition-all">
                                <svg class="w-3 h-3 hidden" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="3" d="M5 13l4 4L19 7"></path></svg>
                            </div>
                            Ver Mix Completo
                        </button>
                        <span id="pdvCount" class="bg-white/20 text-white text-[10px] font-bold px-3 py-2 rounded-xl backdrop-blur-md border border-white/5">0 PDVs</span>
                    </div>
                </div>
                <div class="overflow-x-auto max-h-[600px] custom-scrollbar">
                    <table class="w-full border-collapse">
                        <thead class="sticky top-0 z-20">
                            <tr class="bg-slate-50 border-b border-slate-200">
                                <th class="p-4 text-left text-[10px] font-extrabold text-slate-400 uppercase">Setor</th>
                                <th class="p-4 text-left text-[10px] font-extrabold text-slate-400 uppercase">Cliente / Razão Social</th>
                                <th id="tableColHeader" class="p-4 text-left text-[10px] font-extrabold text-slate-400 uppercase">Gaps de Mix</th>
                            </tr>
                        </thead>
                        <tbody id="gapsTableBody" class="divide-y divide-slate-100"></tbody>
                    </table>
                </div>
            </div>
        </div>

        <!-- Estado Vazio -->
        <div id="emptyState" class="flex flex-col items-center justify-center py-40">
            <div class="w-24 h-24 bg-slate-200 rounded-full flex items-center justify-center mb-6 animate-pulse">
                <svg class="w-10 h-10 text-slate-400" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="1.5" d="M19 11H5m14 0a2 2 0 012 2v6a2 2 0 01-2 2H5a2 2 0 01-2-2v-6a2 2 0 012-2m14 0V9a2 2 0 00-2-2M5 11V9a2 2 0 012-2m0 0V5a2 2 0 012-2h6a2 2 0 012 2v2M7 7h10"></path></svg>
            </div>
            <h3 class="text-slate-900 font-bold text-lg mb-2">Aguardando Importação</h3>
            <p class="text-slate-400 text-sm max-w-xs text-center font-medium">Carregue o arquivo Excel de execução para gerar os indicadores estratégicos.</p>
        </div>
    </main>

    <script>
        let rawData = [];
        let marcas = [];
        let charts = {};
        let viewMode = 'gaps'; // 'gaps' ou 'completo'
        const colors = { red: '#F40009', amber: '#f59e0b', green: '#10b981', bg: '#f1f5f9' };

        const elZona = document.getElementById('filterZona');
        const elSetor = document.getElementById('filterSetor');
        const elDia = document.getElementById('filterDia');

        const brandAssets = {
            'eisenbahn': { color: '#f59e0b', icon: '<path d="M12 2L4.5 20.29l.71.71L12 18l6.79 3 .71-.71L12 2z"/>' },
            'sol': { color: '#fbbf24', icon: '<circle cx="12" cy="12" r="5"/><path d="M12 1v2M12 21v2M4.22 4.22l1.42 1.42M18.36 18.36l1.42 1.42M1 12h2M21 12h2M4.22 19.78l1.42-1.42M18.36 5.64l1.42-1.42"/>' },
            'estrela': { color: '#dc2626', icon: '<path d="M12 2l3.09 6.26L22 9.27l-5 4.87 1.18 6.88L12 17.77l-6.18 3.25L7 14.14 2 9.27l6.91-1.01L12 2z"/>' },
            'therezopolis': { color: '#166534', icon: '<path d="M3 21h18M5 21V7l7-4 7 4v14M9 21v-4h6v4"/>' },
            'cerpa': { color: '#1e40af', icon: '<path d="M12 3v18M19 8l-7-5-7 5v10l7 5 7-5V8z"/>' },
            '1906': { color: '#000000', icon: '<path d="M11 17h2v-6h2V9h-4v2h2v4h-2v2z"/>' }
        };

        function toggleViewMode() {
            viewMode = viewMode === 'gaps' ? 'completo' : 'gaps';
            
            const btn = document.getElementById('toggleMixCompleto');
            const icon = document.getElementById('toggleIcon');
            const iconSvg = icon.querySelector('svg');
            const title = document.getElementById('tableTitle');
            const pulse = document.getElementById('statusPulse');
            const colHeader = document.getElementById('tableColHeader');

            if (viewMode === 'completo') {
                btn.classList.replace('bg-white/10', 'bg-emerald-500');
                btn.classList.replace('hover:bg-white/20', 'hover:bg-emerald-600');
                icon.classList.replace('border-white/30', 'bg-white');
                icon.classList.add('border-emerald-500');
                iconSvg.classList.remove('hidden');
                iconSvg.classList.add('text-emerald-600');
                title.innerText = "PDVs com Mix Completo (Meta Atingida)";
                pulse.classList.replace('bg-red-500', 'bg-emerald-500');
                colHeader.innerText = "Status de Cobertura";
            } else {
                btn.classList.replace('bg-emerald-500', 'bg-white/10');
                btn.classList.replace('hover:bg-emerald-600', 'hover:bg-white/20');
                icon.classList.replace('bg-white', 'bg-transparent');
                icon.classList.remove('border-emerald-500');
                icon.classList.add('border-white/30');
                iconSvg.classList.add('hidden');
                title.innerText = "Painel de Oportunidades por PDV";
                pulse.classList.replace('bg-emerald-500', 'bg-red-500');
                colHeader.innerText = "Gaps de Mix";
            }
            updateAll();
        }

        function clearFilters() {
            elZona.value = "";
            elSetor.value = "";
            elDia.value = "";
            updateSetores();
            updateAll();
        }

        document.getElementById('fileInput').addEventListener('change', function(e) {
            const file = e.target.files[0];
            if (!file) return;
            const reader = new FileReader();
            reader.onload = (e) => {
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, { type: 'array' });
                const worksheet = workbook.Sheets[workbook.SheetNames[0]];
                const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
                processExcel(jsonData);
            };
            reader.readAsArrayBuffer(file);
        });

        function processExcel(data) {
            if (data.length < 3) return;
            const rowHeader = data[0];
            let tempMarcas = [];
            for (let i = 4; i < rowHeader.length; i += 2) {
                if (rowHeader[i] && rowHeader[i] !== 'Marca') {
                    tempMarcas.push({ nome: rowHeader[i], idx: i });
                }
            }

            marcas = tempMarcas.sort((a, b) => {
                const getRank = (name) => {
                    const n = name.toLowerCase();
                    if (n.includes('eisenbahn')) return 0;
                    if (n.includes('estrela')) return 1;
                    if (n.includes('sol')) return 2;
                    if (n.includes('therezopolis')) return 3;
                    if (n.includes('cerpa')) return 4;
                    if (n.includes('1906')) return 5;
                    return 99;
                };
                return getRank(a.nome) - getRank(b.nome);
            });

            rawData = data.slice(2).filter(row => row[0] && row[0] !== 'Total' && row[2]?.includes(' - '))
                .map(row => ({
                    zona: String(row[0] || '').trim(),
                    setor: String(row[1] || '').trim(),
                    cliente: String(row[2] || '').trim(),
                    dia: String(row[3] || '').trim(),
                    coberturas: marcas.reduce((acc, m) => {
                        acc[m.nome] = String(row[m.idx] || '').trim() === '1';
                        return acc;
                    }, {})
                }));

            document.getElementById('emptyState').classList.add('hidden');
            document.getElementById('dashboardContent').classList.remove('hidden');
            setupFilters();
            updateAll();
        }

        function setupFilters() {
            const getOptions = (list) => [...new Set(list)].sort();
            elZona.innerHTML = '<option value="">Todas as Zonas</option>' + getOptions(rawData.map(d => d.zona)).map(z => `<option value="${z}">${z}</option>`).join('');
            elZona.onchange = () => { updateSetores(); updateAll(); };
            elSetor.onchange = () => { updateDias(); updateAll(); };
            elDia.onchange = updateAll;
            updateSetores();
        }

        function updateSetores() {
            const z = elZona.value;
            const setores = [...new Set(rawData.filter(d => !z || d.zona === z).map(d => d.setor))].sort();
            elSetor.innerHTML = '<option value="">Todos os Setores</option>' + setores.map(s => `<option value="${s}">${s}</option>`).join('');
            updateDias();
        }

        function updateDias() {
            const z = elZona.value;
            const s = elSetor.value;
            const dias = [...new Set(rawData.filter(d => (!z || d.zona === z) && (!s || d.setor === s)).map(d => d.dia))].sort();
            elDia.innerHTML = '<option value="">Todos os Dias</option>' + dias.map(d => `<option value="${d}">${d}</option>`).join('');
        }

        function updateAll() {
            const fZ = elZona.value;
            const fS = elSetor.value;
            const fD = elDia.value;

            const filtered = rawData.filter(d => (!fZ || d.zona === fZ) && (!fS || d.setor === fS) && (!fD || d.dia === fD));
            
            const map = new Map();
            filtered.forEach(item => {
                if (!map.has(item.cliente)) {
                    map.set(item.cliente, { ...item, coberturas: { ...item.coberturas } });
                } else {
                    const existing = map.get(item.cliente);
                    marcas.forEach(m => { if (item.coberturas[m.nome]) existing.coberturas[m.nome] = true; });
                }
            });
            const consolidated = Array.from(map.values());

            renderKPIs(consolidated);
            renderRankings(consolidated);
            renderBrandSummary(consolidated);
            renderTable(consolidated);
        }

        function renderKPIs(data) {
            if (data.length === 0) return;
            let totalPositivas = 0;
            let brandCounts = {};
            data.forEach(d => {
                marcas.forEach(m => {
                    if (d.coberturas[m.nome]) {
                        totalPositivas++;
                        brandCounts[m.nome] = (brandCounts[m.nome] || 0) + 1;
                    }
                });
            });

            const avg = Math.round((totalPositivas / (data.length * marcas.length)) * 100);
            const mixCount = data.filter(d => Object.values(d.coberturas).filter(v => v).length === marcas.length).length;
            const mixPerc = Math.round((mixCount / data.length) * 100);

            let leader = "---", maxCount = -1;
            Object.entries(brandCounts).forEach(([name, count]) => { if (count > maxCount) { maxCount = count; leader = name; } });
            const leaderPerc = maxCount > 0 ? Math.round((maxCount / data.length) * 100) : 0;

            document.getElementById('kpiAvg').innerText = `${avg}%`;
            document.getElementById('kpiMix').innerText = mixCount;
            document.getElementById('kpiMixPerc').innerText = `${mixPerc}% do total`;
            document.getElementById('kpiLeader').innerText = leader;
            document.getElementById('leaderCoverage').innerText = `${leaderPerc}% PENETRAÇÃO`;

            const leaderKey = Object.keys(brandAssets).find(k => leader.toLowerCase().includes(k)) || 'default';
            const iconData = brandAssets[leaderKey] || { color: '#94a3b8', icon: '<rect x="4" y="4" width="16" height="16" rx="2"/>' };
            document.getElementById('leaderIcon').innerHTML = `<svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="${iconData.color}" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round">${iconData.icon}</svg>`;
        }

        function renderRankings(data) {
            const calculate = (key) => {
                const groups = {};
                data.forEach(d => {
                    if (!groups[d[key]]) groups[d[key]] = { total: 0, count: 0 };
                    marcas.forEach(m => { groups[d[key]].total++; if (d.coberturas[m.nome]) groups[d[key]].count++; });
                });
                return Object.entries(groups).map(([name, g]) => ({ name, perc: Math.round((g.count / g.total) * 100) })).sort((a,b) => b.perc - a.perc);
            };

            const html = (items, limit) => items.slice(0, limit).map((it, i) => `
                <div class="flex items-center p-4 ${i !== 0 ? 'border-t border-slate-50' : ''} hover:bg-slate-50 transition-colors">
                    <div class="rank-badge ${i === 0 ? 'bg-amber-100 text-amber-700' : i === 1 ? 'bg-slate-100 text-slate-700' : 'bg-slate-50 text-slate-400'}">${i+1}</div>
                    <div class="flex-1 px-4">
                        <div class="text-[11px] font-extrabold text-slate-900 uppercase truncate">${it.name}</div>
                        <div class="w-full bg-slate-100 h-1.5 rounded-full mt-2 overflow-hidden">
                            <div class="h-full rounded-full transition-all duration-1000 ${it.perc < 40 ? 'bg-red-500' : it.perc < 75 ? 'bg-amber-400' : 'bg-emerald-500'}" style="width: ${it.perc}%"></div>
                        </div>
                    </div>
                    <div class="text-sm font-extrabold text-slate-900">${it.perc}%</div>
                </div>
            `).join('');

            document.getElementById('rankingZona').innerHTML = html(calculate('zona'), 5);
            document.getElementById('rankingSetor').innerHTML = html(calculate('setor'), 5);
        }

        function renderBrandSummary(data) {
            const container = document.getElementById('brandGauges');
            container.innerHTML = '';
            marcas.forEach(m => {
                const count = data.filter(d => d.coberturas[m.nome]).length;
                const perc = Math.round((count / data.length) * 100);
                const cid = `m-${m.nome.replace(/[^a-z0-9]/gi, '')}`;
                const card = document.createElement('div');
                card.className = "premium-card p-4 flex flex-col items-center text-center";
                card.innerHTML = `
                    <div class="text-[9px] font-extrabold text-slate-400 uppercase tracking-tighter h-8 flex items-center">${m.nome}</div>
                    <div class="gauge-canvas-wrapper"><canvas id="${cid}"></canvas></div>
                    <div class="mt-[-10px] relative z-10">
                        <span class="text-lg font-extrabold text-slate-900">${perc}%</span>
                        <div class="text-[8px] font-bold text-slate-400 uppercase">${count} PDVs</div>
                    </div>
                `;
                container.appendChild(card);
                drawGauge(cid, perc);
            });
        }

        function drawGauge(id, val) {
            setTimeout(() => {
                const canvas = document.getElementById(id);
                if(!canvas) return;
                const ctx = canvas.getContext('2d');
                if (charts[id]) charts[id].destroy();
                const color = val < 40 ? colors.red : (val < 75 ? colors.amber : colors.green);
                charts[id] = new Chart(ctx, {
                    type: 'doughnut',
                    data: { datasets: [{ data: [val, 100-val], backgroundColor: [color, '#f1f5f9'], borderWidth: 0, circumference: 180, rotation: 270, cutout: '85%', borderRadius: 10 }] },
                    options: { responsive: true, maintainAspectRatio: false, plugins: { legend: false, tooltip: false } }
                });
            }, 50);
        }

        function renderTable(data) {
            const tbody = document.getElementById('gapsTableBody');
            tbody.innerHTML = '';
            
            // Filtra os dados baseado no modo de visualização
            const filteredData = data.filter(pdv => {
                const isFull = Object.values(pdv.coberturas).every(v => v);
                return viewMode === 'completo' ? isFull : !isFull;
            });

            document.getElementById('pdvCount').innerText = `${filteredData.length} PDVs`;
            
            if (filteredData.length === 0) {
                tbody.innerHTML = `<tr><td colspan="3" class="p-12 text-center text-slate-400 text-sm font-medium">Nenhum PDV encontrado nesta categoria para os filtros aplicados.</td></tr>`;
                return;
            }

            filteredData.sort((a,b) => a.cliente.localeCompare(b.cliente)).forEach(pdv => {
                const missing = marcas.filter(m => !pdv.coberturas[m.nome]);
                const tr = document.createElement('tr');
                tr.className = "hover:bg-slate-50 transition-colors";
                tr.innerHTML = `
                    <td class="p-4 text-[10px] font-bold text-slate-400 uppercase">${pdv.setor}</td>
                    <td class="p-4 text-xs font-bold text-slate-900">${pdv.cliente}</td>
                    <td class="p-4">
                        ${missing.length === 0 
                            ? `<span class="text-[9px] font-extrabold text-emerald-600 bg-emerald-50 px-3 py-1.5 rounded-lg border border-emerald-100 flex items-center gap-1 w-fit shadow-sm"><svg class="w-3 h-3" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="3" d="M5 13l4 4L19 7"></path></svg> MIX COMPLETO</span>`
                            : `<div class="flex flex-wrap gap-1.5">${missing.map(m => `<span class="bg-red-50 text-red-600 text-[9px] px-2 py-1 rounded-md border border-red-100 font-extrabold uppercase">${m.nome}</span>`).join('')}</div>`
                        }
                    </td>
                `;
                tbody.appendChild(tr);
            });
        }
    </script>
</body>
</html>
