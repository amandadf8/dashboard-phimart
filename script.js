
const $ = id => document.getElementById(id);

let dataset = [];
let workbookInfo = [];
let productDetails = [];
let chartInstances = {};
let currentPage = "overview";
let minDate = "";
let maxDate = "";

const COLORS = [
    "#3e7959",
    "#99b7a0",
    "#d7bc85",
    "#719b98",
    "#afc6b7"
];

Chart.defaults.font.family = "Segoe UI";
Chart.defaults.color = "#587467";
Chart.defaults.borderColor = "rgba(54,94,78,0.10)";

Chart.defaults.animation = {
    duration: 650,
    easing: "easeOutQuart"
};

lucide.createIcons();

// =========================
// NUMBER FORMAT
// =========================

function rupiah(value) {
    return new Intl.NumberFormat("id-ID", {
        style: "currency",
        currency: "IDR",
        maximumFractionDigits: 0
    }).format(value);
}

function number(value) {
    return Number(value).toLocaleString("id-ID");
}

function compact(value) {

    const format = n => n.toLocaleString("id-ID", {
        maximumFractionDigits: 2
    });

    if (Math.abs(value) >= 1e9) {
        return "Rp" + format(value / 1e9) + " M";
    }

    if (Math.abs(value) >= 1e6) {
        return "Rp" + format(value / 1e6) + " jt";
    }

    if (Math.abs(value) >= 1e3) {
        return "Rp" + format(value / 1e3) + " rb";
    }

    return rupiah(value);
}

function margin(revenue, profit) {
    return revenue ? profit / revenue * 100 : 0;
}

// =========================
// DATE CONVERSION
// =========================

function formatDate(value) {

    if (typeof value === "number") {

        const date = XLSX.SSF.parse_date_code(value);

        if (!date) {
            throw new Error("Tanggal Excel tidak valid.");
        }

        return [
            date.y,
            String(date.m).padStart(2, "0"),
            String(date.d).padStart(2, "0")
        ].join("-");
    }

    if (value instanceof Date) {
        return [
            value.getFullYear(),
            String(value.getMonth() + 1).padStart(2, "0"),
            String(value.getDate()).padStart(2, "0")
        ].join("-");
    }

    const text = String(value).trim();

    const match = text.match(
        /^(\d{1,2})\/(\d{1,2})\/(\d{4})/
    );

    if (match) {
        return [
            match[3],
            match[1].padStart(2, "0"),
            match[2].padStart(2, "0")
        ].join("-");
    }

    if (/^\d{4}-\d{2}-\d{2}/.test(text)) {
        return text.slice(0, 10);
    }

    throw new Error("Format tanggal tidak dikenali: " + text);
}

// =========================
// READ WORKBOOK
// =========================

function readSheet(workbook, name) {

    if (!workbook.Sheets[name]) {
        throw new Error("Sheet tidak ditemukan: " + name);
    }

    return XLSX.utils.sheet_to_json(
        workbook.Sheets[name],
        {
            defval: null,
            raw: true
        }
    );

}

function makeMap(rows, key) {

    const map = new Map();

    rows.forEach(row => {
        const id = String(row[key]).trim();

        if (map.has(id)) {
            throw new Error("Kunci master ganda: " + id);
        }

        map.set(id, row);
    });

    return map;

}

function pause() {
    return new Promise(resolve => setTimeout(resolve, 30));
}

async function loadWorkbook(buffer) {

    $("loadingText").textContent =
        "Membaca workbook Excel...";

    await pause();

    const workbook = XLSX.read(buffer, {
        type: "array",
        dense: true
    });

    const transactions = readSheet(
        workbook,
        "tr_penjualan"
    );

    const prices = readSheet(
        workbook,
        "ms_harga_harian"
    );

    const products = readSheet(
        workbook,
        "ms_produk"
    );

    const branches = readSheet(
        workbook,
        "ms_cabang"
    );

    const cities = readSheet(
        workbook,
        "ms_kota"
    );

    const categories = readSheet(
        workbook,
        "ms_kategori"
    );

    // Menyesuaikan nama sheet pada Excel asli

    const provinceSheet =
        workbook.Sheets["ms_prpinsi"]
            ? "ms_prpinsi"
            : "ms_propinsi";

    const provinces = readSheet(
        workbook,
        provinceSheet
    );

    const employees = readSheet(
        workbook,
        "ms_karyawan"
    );

    workbookInfo = [
        ["tr_penjualan", transactions.length, "Transaksi"],
        ["ms_harga_harian", prices.length, "Harga dan biaya"],
        ["ms_produk", products.length, "Master produk"],
        ["ms_cabang", branches.length, "Master cabang"],
        ["ms_kota", cities.length, "Master kota"],
        ["ms_kategori", categories.length, "Kategori produk"],
        [provinceSheet, provinces.length, "Master provinsi"],
        ["ms_karyawan", employees.length, "Master karyawan"]
    ];

    const productMap = makeMap(
        products,
        "kode_produk"
    );

    const branchMap = makeMap(
        branches,
        "kode_cabang"
    );

    const cityMap = makeMap(
        cities,
        "kode_kota"
    );

    const categoryMap = makeMap(
        categories,
        "kode_kategori"
    );

    const provinceMap = makeMap(
        provinces,
        "kode_propinsi"
    );

    // =========================
    // PRICE LOOKUP
    // =========================

    $("loadingText").textContent =
        "Mencocokkan transaksi dengan harga harian...";

    await pause();

    const priceMap = new Map();

    for (const row of prices) {

        const key = [
            formatDate(row.tgl_berlaku),
            row.kode_produk,
            row.kode_cabang
        ].join("|");

        if (priceMap.has(key)) {

            const previous = priceMap.get(key);

            const same =
                Number(previous.harga_berlaku_cabang) ===
                Number(row.harga_berlaku_cabang) &&
                Number(previous.modal_cabang) ===
                Number(row.modal_cabang) &&
                Number(previous.biaya_cabang) ===
                Number(row.biaya_cabang);

            if (!same) {
                throw new Error(
                    "Harga berbeda pada kunci yang sama: " + key
                );
            }

            continue;
        }

        priceMap.set(key, row);
    }

    // Agregasi harian produk dan cabang
    // agar browser tidak menyimpan semua transaksi mentah

    const aggregateMap = new Map();

    let matched = 0;
    let unmatched = 0;
    let invalid = 0;

    for (let i = 0; i < transactions.length; i++) {

        const row = transactions[i];

        const date = formatDate(row.tgl_transaksi);

        const key = [
            date,
            row.kode_produk,
            row.kode_cabang
        ].join("|");

        const price = priceMap.get(key);

        if (!price) {
            unmatched++;
            continue;
        }

        const product = productMap.get(row.kode_produk);
        const branch = branchMap.get(row.kode_cabang);

        const city = branch
            ? cityMap.get(branch.kode_kota)
            : null;

        const province = city
            ? provinceMap.get(city.kode_propinsi)
            : null;

        const category = product
            ? categoryMap.get(product.kode_kategori)
            : null;

        if (!product || !branch || !province || !category) {
            invalid++;
            continue;
        }

        const rawValues = [
            row.jumlah_pembelian,
            price.harga_berlaku_cabang,
            price.modal_cabang,
            price.biaya_cabang
        ];

        if (rawValues.some(v =>
            v === null ||
            v === "" ||
            !Number.isFinite(Number(v))
        )) {
            invalid++;
            continue;
        }

        const quantity = Number(row.jumlah_pembelian);

        const revenue =
            quantity * Number(price.harga_berlaku_cabang);

        const cost =
            quantity * Number(price.modal_cabang);

        const expense =
            quantity * Number(price.biaya_cabang);

        const profit = revenue - cost - expense;

        if (!aggregateMap.has(key)) {

            aggregateMap.set(key, {
                date,
                month: date.slice(0, 7),
                productCode: row.kode_produk,
                product: product.nama_produk,
                branch: branch.nama_cabang.replace(
                    "PHI Mini Market - ",
                    ""
                ),
                province: province.nama_propinsi,
                category: category.nama_kategori,
                quantity: 0,
                count: 0,
                revenue: 0,
                cost: 0,
                expense: 0,
                profit: 0
            });

        }

        const item = aggregateMap.get(key);

        item.quantity += quantity;
        item.count += 1;
        item.revenue += revenue;
        item.cost += cost;
        item.expense += expense;
        item.profit += profit;

        matched++;

        if (i % 50000 === 0) {

            $("loadingText").textContent =
                "Memproses data: " +
                Math.round(i / transactions.length * 100) +
                "%";

            await pause();
        }

    }

    dataset = Array.from(aggregateMap.values());

    if (!dataset.length) {
        throw new Error("Tidak ada transaksi yang valid.");
    }

    const dates = dataset.map(d => d.date).sort();

    minDate = dates[0];
    maxDate = dates[dates.length - 1];

    $("validationInfo").textContent =
        "Total baris transaksi: " +
        number(transactions.length) +
        ". Berhasil diproses: " +
        number(matched) +
        ". Tanpa pasangan harga: " +
        number(unmatched) +
        ". Data master atau numerik tidak valid: " +
        number(invalid) +
        ". Baris yang tidak valid dikecualikan dari analisis.";

    $("dataStatus").textContent =
        number(matched) + " baris siap dianalisis";

    $("periodLabel").textContent =
        minDate + " — " + maxDate;

    renderDatasetTable();

    initializeFilters();

    renderDashboard();

    renderStatistics();

    $("loadingScreen").style.display = "none";

}

// =========================
// INITIAL LOAD
// =========================

async function initialize() {

    try {

        const response = await fetch("./phimart.xlsx");

        if (!response.ok) {
            throw new Error("File Excel tidak ditemukan.");
        }

        const buffer = await response.arrayBuffer();

        await loadWorkbook(buffer);

    } catch (error) {

        console.error(error);

        $("loadingText").textContent =
            error.message +
            " Pilih file phimart.xlsx secara manual.";

        $("fileInput").hidden = false;

        document.querySelector(".loader")
            .style.display = "none";

    }

}

$("fileInput").addEventListener("change", async event => {

    const file = event.target.files[0];

    if (!file) return;

    try {

        await loadWorkbook(await file.arrayBuffer());

    } catch (error) {

        $("loadingText").textContent = error.message;
        console.error(error);

    }

});

// =========================
// FILTERS
// =========================

function uniqueValues(data, key) {
    return [...new Set(data.map(d => d[key]))].sort();
}

function populateSelect(id, values, placeholder) {

    const element = $(id);
    const selected = element.value;

    element.replaceChildren(
        new Option(placeholder, "")
    );

    values.forEach(value => {
        element.add(new Option(value, value));
    });

    element.value = values.includes(selected)
        ? selected
        : "";

}

function initializeFilters() {

    $("startDate").value = minDate;
    $("endDate").value = maxDate;

    ["startDate", "endDate"].forEach(id => {
        $(id).min = minDate;
        $(id).max = maxDate;
    });

    populateSelect(
        "provinceFilter",
        uniqueValues(dataset, "province"),
        "Semua Provinsi"
    );

    populateSelect(
        "branchFilter",
        uniqueValues(dataset, "branch"),
        "Semua Cabang"
    );

    populateSelect(
        "categoryFilter",
        uniqueValues(dataset, "category"),
        "Semua Kategori"
    );

    populateSelect(
        "productFilter",
        uniqueValues(dataset, "product"),
        "Semua Produk"
    );

}

function getFilteredData() {

    const start = $("startDate").value;
    const end = $("endDate").value;

    const province = $("provinceFilter").value;
    const branch = $("branchFilter").value;
    const category = $("categoryFilter").value;
    const product = $("productFilter").value;

    if (start && end && start > end) {

        $("filterMessage").textContent =
            "Tanggal mulai tidak boleh melebihi tanggal akhir.";

        return [];
    }

    $("filterMessage").textContent = "";

    return dataset.filter(d =>
        (!start || d.date >= start) &&
        (!end || d.date <= end) &&
        (!province || d.province === province) &&
        (!branch || d.branch === branch) &&
        (!category || d.category === category) &&
        (!product || d.product === product)
    );

}

$("provinceFilter").addEventListener("change", () => {

    const province = $("provinceFilter").value;

    const rows = dataset.filter(d =>
        !province || d.province === province
    );

    populateSelect(
        "branchFilter",
        uniqueValues(rows, "branch"),
        "Semua Cabang"
    );

});

$("categoryFilter").addEventListener("change", () => {

    const category = $("categoryFilter").value;

    const rows = dataset.filter(d =>
        !category || d.category === category
    );

    populateSelect(
        "productFilter",
        uniqueValues(rows, "product"),
        "Semua Produk"
    );

});

document.querySelectorAll(".filter-group input, .filter-group select")
    .forEach(element => {

        element.addEventListener("change", renderDashboard);

    });

$("resetButton").addEventListener("click", () => {

    document.querySelectorAll(".filter-group select")
        .forEach(element => element.value = "");

    initializeFilters();

    renderDashboard();

});

// =========================
// AGGREGATION
// =========================

function sumData(data) {

    return data.reduce((total, item) => {

        total.revenue += item.revenue;
        total.cost += item.cost;
        total.expense += item.expense;
        total.profit += item.profit;
        total.quantity += item.quantity;
        total.count += item.count;

        return total;

    }, {
        revenue: 0,
        cost: 0,
        expense: 0,
        profit: 0,
        quantity: 0,
        count: 0
    });

}

function groupData(data, key) {

    const result = new Map();

    for (const item of data) {

        const name = item[key];

        if (!result.has(name)) {

            result.set(name, {
                name,
                category: item.category,
                revenue: 0,
                cost: 0,
                expense: 0,
                profit: 0,
                quantity: 0,
                count: 0
            });

        }

        const group = result.get(name);

        group.revenue += item.revenue;
        group.cost += item.cost;
        group.expense += item.expense;
        group.profit += item.profit;
        group.quantity += item.quantity;
        group.count += item.count;

    }

    return [...result.values()];

}

// =========================
// CHART FUNCTIONS
// =========================

function createChart(id, configuration) {

    if (chartInstances[id]) {
        chartInstances[id].destroy();
    }

    chartInstances[id] = new Chart(
        $(id),
        configuration
    );

}

function tooltipOptions() {

    return {
        callbacks: {
            label: context => {

                const value = typeof context.raw === "number"
                    ? context.raw
                    : context.parsed.y;

                return rupiah(value);

            }
        }
    };

}

function barChart(id, labels, values, horizontal = false) {

    createChart(id, {

        type: "bar",

        data: {

            labels,

            datasets: [{
                data: values,
                backgroundColor: COLORS[0],
                borderRadius: 5,
                maxBarThickness: 45
            }]

        },

        options: {

            responsive: true,
            maintainAspectRatio: false,
            indexAxis: horizontal ? "y" : "x",

            plugins: {
                legend: { display: false },
                tooltip: tooltipOptions()
            },

            scales: {

                x: {
                    beginAtZero: true,
                    grid: {
                        display: horizontal,
                        color: "#edf1ef"
                    },
                    ticks: {
                        callback: function(value) {
                            return horizontal
                                ? compact(value)
                                : this.getLabelForValue(value);
                        }
                    }
                },

                y: {
                    beginAtZero: true,
                    grid: {
                        display: !horizontal,
                        color: "#edf1ef"
                    },
                    ticks: {
                        callback: function(value) {
                            return horizontal
                                ? this.getLabelForValue(value)
                                : compact(value);
                        }
                    }
                }

            }

        }

    });

}

function lineChart(id, labels, values) {

    createChart(id, {

        type: "line",

        data: {

            labels,

            datasets: [{
                label: "Omzet",
                data: values,
                borderColor: COLORS[0],
                backgroundColor: "rgba(22,133,121,0.10)",
                tension: 0.35,
                borderWidth: 2.5,
                pointRadius: 3,
                fill: true
            }]

        },

        options: {

            responsive: true,
            maintainAspectRatio: false,

            plugins: {
                legend: { display: false },
                tooltip: tooltipOptions()
            },

            scales: {

                x: {
                    grid: { display: false }
                },

                y: {
                    beginAtZero: true,
                    grid: { color: "#edf1ef" },
                    ticks: {
                        callback: value => compact(value)
                    }
                }

            }

        }

    });

}

function donutChart(id, labels, values) {

    createChart(id, {

        type: "doughnut",

        data: {

            labels,

            datasets: [{
                data: values,
                backgroundColor: COLORS,
                borderColor: "#ffffff",
                borderWidth: 4,
                hoverOffset: 6
            }]

        },

        options: {

            responsive: true,
            maintainAspectRatio: false,
            cutout: "72%",

            plugins: {

                legend: {
                    position: "bottom",
                    labels: {
                        usePointStyle: true,
                        padding: 15,
                        boxWidth: 8
                    }
                },

                tooltip: {

                    callbacks: {

                        label: context => {

                            const total = values.reduce(
                                (a, b) => a + b, 0
                            );

                            const pct = total
                                ? context.raw / total * 100
                                : 0;

                            return rupiah(context.raw) +
                                " (" + pct.toFixed(1) + "%)";

                        }

                    }

                }

            }

        }

    });

}

// =========================
// DASHBOARD
// =========================

function renderDashboard() {

    const data = getFilteredData();

    const total = sumData(data);

    $("totalRevenue").textContent = compact(total.revenue);
    $("totalCost").textContent = compact(total.cost);
    $("totalExpense").textContent = compact(total.expense);
    $("totalProfit").textContent = compact(total.profit);

    $("profitMargin").textContent =
        "Margin " +
        margin(total.revenue, total.profit).toFixed(2) +
        "%";

    $("transactionCount").textContent = number(total.count);
    $("quantityCount").textContent = number(total.quantity);

    $("productCount").textContent =
        uniqueValues(data, "productCode").length;

    $("branchCount").textContent =
        uniqueValues(data, "branch").length;

    const monthly = groupData(data, "month")
        .sort((a, b) => a.name.localeCompare(b.name));

    const categories = groupData(data, "category");

    const products = groupData(data, "product")
        .sort((a, b) => b.profit - a.profit);

    const branches = groupData(data, "branch")
        .sort((a, b) => b.profit - a.profit);

    const provinces = groupData(data, "province");

    // Sales overview

    lineChart(
        "revenueChart",
        monthly.map(d => d.name),
        monthly.map(d => d.revenue)
    );

    donutChart(
        "categoryChart",
        categories.map(d => d.name),
        categories.map(d => d.revenue)
    );

    barChart(
        "topProductChart",
        products.slice(0, 5).map(d => d.name),
        products.slice(0, 5).map(d => d.profit),
        true
    );

    barChart(
        "branchChart",
        branches.map(d => d.name),
        branches.map(d => d.profit)
    );

    // Product analysis

    barChart(
        "categoryRevenueChart",
        categories.map(d => d.name),
        categories.map(d => d.revenue),
        true
    );

    barChart(
        "categoryProfitChart",
        categories.map(d => d.name),
        categories.map(d => d.profit)
    );

    // Branch analysis

    barChart(
        "provinceChart",
        provinces.map(d => d.name),
        provinces.map(d => d.revenue),
        true
    );

    barChart(
        "branchRevenueChart",
        branches.map(d => d.name),
        branches.map(d => d.revenue)
    );

    renderBranchTrend(data);

    productDetails = products;

    renderProductTable();

    renderBranchTable(branches);

    if (products.length && branches.length) {

        $("businessInsight").textContent =
            products[0].name +
            " merupakan produk dengan kontribusi laba tertinggi, yaitu " +
            rupiah(products[0].profit) +
            ". Cabang dengan laba tertinggi adalah " +
            branches[0].name +
            " sebesar " +
            rupiah(branches[0].profit) +
            ". Margin penjualan pada periode terpilih mencapai " +
            margin(total.revenue, total.profit).toFixed(2) +
            "%.";

    } else {

        $("businessInsight").textContent =
            "Tidak terdapat data pada filter yang dipilih.";

    }

}

// =========================
// BRANCH TREND
// =========================

function renderBranchTrend(data) {

    const months = uniqueValues(data, "month");
    const branches = uniqueValues(data, "branch");

    const values = new Map();

    for (const row of data) {

        const key = row.branch + "|" + row.month;

        values.set(
            key,
            (values.get(key) || 0) + row.profit
        );

    }

    createChart("branchTrendChart", {

        type: "line",

        data: {

            labels: months,

            datasets: branches.map((branch, index) => ({

                label: branch,

                data: months.map(month =>
                    values.get(branch + "|" + month) ?? null
                ),

                borderColor: COLORS[index % COLORS.length],

                backgroundColor: COLORS[index % COLORS.length],

                tension: 0.3,

                borderWidth: 2,

                pointRadius: 3

            }))

        },

        options: {

            responsive: true,
            maintainAspectRatio: false,

            plugins: {
                legend: {
                    position: "bottom"
                },
                tooltip: tooltipOptions()
            },

            scales: {
                x: {
                    grid: { display: false }
                },
                y: {
                    beginAtZero: true,
                    ticks: {
                        callback: value => compact(value)
                    }
                }
            }

        }

    });

}

// =========================
// TABLES
// =========================

function appendRow(tbody, values) {

    const row = tbody.insertRow();

    values.forEach(value => {
        row.insertCell().textContent = value;
    });

}

function getSearchedProducts() {

    const query = $("productSearch").value
        .trim()
        .toLowerCase();

    return productDetails.filter(d =>
        d.name.toLowerCase().includes(query)
    );

}

function renderProductTable() {

    const tbody = $("productTable");

    tbody.replaceChildren();

    getSearchedProducts().forEach(d => {

        appendRow(tbody, [
            d.name,
            d.category,
            number(d.quantity),
            rupiah(d.revenue),
            rupiah(d.profit),
            margin(d.revenue, d.profit).toFixed(2) + "%"
        ]);

    });

    if (!tbody.rows.length) {
        const cell = tbody.insertRow().insertCell();
        cell.colSpan = 6;
        cell.textContent = "Tidak ada data produk.";
    }

}

$("productSearch").addEventListener(
    "input",
    renderProductTable
);

function renderBranchTable(data) {

    const tbody = $("branchTable");

    tbody.replaceChildren();

    data.forEach(d => {

        appendRow(tbody, [
            d.name,
            number(d.count),
            rupiah(d.revenue),
            rupiah(d.cost),
            rupiah(d.profit),
            margin(d.revenue, d.profit).toFixed(2) + "%"
        ]);

    });

}

function renderDatasetTable() {

    const tbody = $("datasetTable");

    tbody.replaceChildren();

    workbookInfo.forEach(row => {

        appendRow(tbody, [
            row[0],
            number(row[1]),
            row[2]
        ]);

    });

}

// =========================
// STATISTICAL ANALYSIS
// FRIEDMAN TEST
// =========================

function renderStatistics() {

    const branches = uniqueValues(dataset, "branch");

    const daily = new Map();

    for (const row of dataset) {

        if (!daily.has(row.date)) {
            daily.set(row.date, new Map());
        }

        const day = daily.get(row.date);

        day.set(
            row.branch,
            (day.get(row.branch) || 0) + row.profit
        );

    }

    // Hanya tanggal dengan observasi lengkap
    // pada seluruh cabang

    const completeDays = [...daily.values()]
        .filter(day =>
            branches.every(branch => day.has(branch))
        )
        .map(day =>
            branches.map(branch => day.get(branch))
        );

    const n = completeDays.length;
    const k = branches.length;

    if (n < 2 || k !== 3) {

        $("statDecision").textContent =
            "Observasi tidak mencukupi untuk pengujian ini.";

        return;
    }

    const rankSums = Array(k).fill(0);

    let tieSum = 0;

    completeDays.forEach(values => {

        const sorted = values.map((value, index) => ({
            value,
            index
        })).sort((a, b) => a.value - b.value);

        let i = 0;

        while (i < k) {

            let j = i + 1;

            while (
                j < k &&
                sorted[j].value === sorted[i].value
            ) {
                j++;
            }

            const rank = (i + 1 + j) / 2;

            for (let m = i; m < j; m++) {
                rankSums[sorted[m].index] += rank;
            }

            const tieCount = j - i;

            tieSum += tieCount ** 3 - tieCount;

            i = j;

        }

    });

    const rankSquare = rankSums.reduce(
        (sum, rank) => sum + rank ** 2,
        0
    );

    let Q =
        12 / (n * k * (k + 1)) *
        rankSquare -
        3 * n * (k + 1);

    const tieCorrection =
        1 - tieSum / (n * (k ** 3 - k));

    if (tieCorrection <= 0) {

        $("statDecision").textContent =
            "Seluruh observasi memiliki peringkat sama.";

        return;
    }

    Q = Math.max(0, Q / tieCorrection);

    // Untuk tiga cabang, df = 2.
    // Survival function chi-square df=2 adalah exp(-Q/2).

    const p = Math.exp(-Q / 2);

    const W = Q / (n * (k - 1));

    $("statN").textContent = number(n);
    $("statQ").textContent = Q.toFixed(4);
    $("statP").textContent = p.toFixed(4);
    $("statW").textContent = W.toFixed(4);

    $("statDecision").textContent =
        p < 0.05
            ? "H₀ ditolak"
            : "H₀ gagal ditolak";

    $("statInterpretation").textContent =
        p < 0.05
            ? "Terdapat bukti statistik adanya perbedaan distribusi peringkat laba harian antarcabang."
            : "Belum terdapat bukti statistik yang cukup untuk menyatakan adanya perbedaan distribusi peringkat laba harian antarcabang.";

    const means = branches.map((branch, index) =>

        completeDays.reduce(
            (sum, values) => sum + values[index],
            0
        ) / n

    );

    barChart(
        "statisticsChart",
        branches,
        means
    );

}

// =========================
// EXPORT CSV
// =========================

$("exportButton").addEventListener("click", () => {

    const rows = [
        [
            "Produk",
            "Kategori",
            "Jumlah",
            "Omzet",
            "Laba",
            "Margin"
        ],

        ...getSearchedProducts().map(d => [
            d.name,
            d.category,
            d.quantity,
            d.revenue,
            d.profit,
            margin(d.revenue, d.profit).toFixed(2)
        ])

    ];

    const csv = rows.map(row =>
        row.map(value =>
            '"' + String(value).replace(/"/g, '""') + '"'
        ).join(",")
    ).join("\n");

    const blob = new Blob(
        ["\uFEFF" + csv],
        { type: "text/csv;charset=utf-8;" }
    );

    const url = URL.createObjectURL(blob);

    const link = document.createElement("a");

    link.href = url;
    link.download = "PhiMart_Analisis_Produk.csv";

    link.click();

    setTimeout(() => URL.revokeObjectURL(url), 1000);

});

// =========================
// PAGE NAVIGATION
// =========================

const pageInformation = {

    overview: [
        "Sales Overview",
        "Ringkasan performa penjualan Phi-Mart"
    ],

    products: [
        "Analisis Produk",
        "Eksplorasi penjualan dan profitabilitas produk"
    ],

    branches: [
        "Analisis Cabang",
        "Evaluasi performa penjualan berdasarkan wilayah"
    ],

    statistics: [
        "Analisis Inferensia",
        "Pengujian statistik performa laba antarcabang"
    ],

    methodology: [
        "Data & Metodologi",
        "Informasi dataset dan metode analisis"
    ]

};

document.querySelectorAll(".nav-item").forEach(button => {

    button.addEventListener("click", () => {

        currentPage = button.dataset.page;

        document.querySelectorAll(".nav-item")
            .forEach(item => item.classList.remove("active"));

        button.classList.add("active");

        document.querySelectorAll(".page")
            .forEach(page => page.classList.remove("active"));

        $(currentPage).classList.add("active");

        $("pageTitle").textContent =
            pageInformation[currentPage][0];

        $("pageSubtitle").textContent =
            pageInformation[currentPage][1];

        $("filterBar").style.display =
            ["overview", "products", "branches"]
                .includes(currentPage)
                ? "flex"
                : "none";

        $("filterMessage").hidden =
            !["overview", "products", "branches"]
                .includes(currentPage);

        requestAnimationFrame(() => {

            $(currentPage)
                .querySelectorAll("canvas")
                .forEach(canvas => {

                    chartInstances[canvas.id]?.resize();

                });

        });

    });

});

// =========================
// START APPLICATION
// =========================

initialize();
