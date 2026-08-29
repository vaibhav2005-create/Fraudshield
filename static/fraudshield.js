/* =========================================================
   FRAUDSHIELD ANALYTICS
   Excel + Chart.js
   NO MACHINE LEARNING
   ========================================================= */


/* =========================================================
   GLOBAL VARIABLES
   ========================================================= */

let workbook = null;

let allData = [];

let filteredData = [];

let currentColumns = [];

let fraudChart = null;

let trendChart = null;

let categoryChart = null;

let riskChart = null;


/* =========================================================
   COLUMN ALIASES
   ========================================================= */

const COLUMN_ALIASES = {

    fraud: [
        "fraud",
        "is_fraud",
        "fraud_status",
        "fraudstatus",
        "fraud flag",
        "fraud_flag",
        "fraudulent",
        "status"
    ],

    amount: [
        "amount",
        "transaction_amount",
        "transaction amount",
        "transactionamount",
        "total_amount",
        "total amount",
        "price",
        "value"
    ],

    risk: [
        "risk",
        "risk_score",
        "risk score",
        "riskscore",
        "risk_level",
        "risk level",
        "risklevel"
    ],

    category: [
        "category",
        "merchant_category",
        "merchant category",
        "merchantcategory",
        "transaction_category",
        "transaction type",
        "transaction_type",
        "type"
    ],

    date: [
        "date",
        "transaction_date",
        "transaction date",
        "transactiondate",
        "timestamp",
        "time",
        "datetime"
    ],

    location: [
        "location",
        "city",
        "country",
        "region",
        "state"
    ],

    international: [
        "international",
        "is_international",
        "international transaction",
        "international_transaction"
    ],

    merchant: [
        "merchant",
        "merchant_name",
        "merchant name",
        "merchantname",
        "store"
    ]

};


/* =========================================================
   DOM READY
   ========================================================= */

document.addEventListener(
    "DOMContentLoaded",
    () => {

        initialize();

    }
);


/* =========================================================
   INITIALIZE
   ========================================================= */

function initialize() {

    const fileInput =
        document.getElementById("excelFile");

    const sheetSelector =
        document.getElementById("sheetSelector");

    const resetButton =
        document.getElementById("resetFilters");

    const searchInput =
        document.getElementById("searchInput");


    fileInput.addEventListener(
        "change",
        handleExcelFile
    );


    sheetSelector.addEventListener(
        "change",
        () => {

            if (!workbook) return;

            const sheetName =
                sheetSelector.value;

            loadSheet(sheetName);

        }
    );


    resetButton.addEventListener(
        "click",
        resetFilters
    );


    searchInput.addEventListener(
        "input",
        renderTable
    );


    setupNavigation();


    showEmptyCharts();

}


/* =========================================================
   NAVIGATION
   ========================================================= */

function setupNavigation() {

    const navItems =
        document.querySelectorAll(".nav-item");


    navItems.forEach(
        button => {

            button.addEventListener(
                "click",
                () => {

                    navItems.forEach(
                        item =>
                            item.classList.remove("active")
                    );

                    button.classList.add("active");

                    const section =
                        button.dataset.section;

                    if (section === "transactions") {

                        document
                            .querySelector(".transactions-panel")
                            .scrollIntoView({
                                behavior: "smooth"
                            });

                    }

                    else if (section === "analytics") {

                        document
                            .querySelector(".charts-grid")
                            .scrollIntoView({
                                behavior: "smooth"
                            });

                    }

                    else {

                        window.scrollTo({
                            top: 0,
                            behavior: "smooth"
                        });

                    }

                }
            );

        }
    );

}


/* =========================================================
   EXCEL FILE
   ========================================================= */

function handleExcelFile(event) {

    const file =
        event.target.files[0];

    if (!file) return;


    updateFileInfo(
        file.name,
        "Reading Excel file..."
    );


    const reader =
        new FileReader();


    reader.onload =
        function(e) {

            try {

                const data =
                    new Uint8Array(
                        e.target.result
                    );


                workbook =
                    XLSX.read(
                        data,
                        {
                            type: "array",
                            cellDates: true
                        }
                    );


                populateSheetSelector();


                const firstSheet =
                    workbook.SheetNames[0];


                loadSheet(firstSheet);


            }

            catch(error) {

                console.error(error);

                updateFileInfo(
                    file.name,
                    "Unable to read this Excel file."
                );

                alert(
                    "Could not read the Excel file. Please select a valid .xlsx or .xls file."
                );

            }

        };


    reader.onerror =
        function() {

            updateFileInfo(
                file.name,
                "Error reading file."
            );

        };


    reader.readAsArrayBuffer(file);

}


/* =========================================================
   SHEET SELECTOR
   ========================================================= */

function populateSheetSelector() {

    const selector =
        document.getElementById("sheetSelector");


    selector.innerHTML = "";


    workbook.SheetNames.forEach(
        sheetName => {

            const option =
                document.createElement("option");

            option.value =
                sheetName;

            option.textContent =
                sheetName;

            selector.appendChild(option);

        }
    );


    selector.disabled = false;

}


/* =========================================================
   LOAD SHEET
   ========================================================= */

function loadSheet(sheetName) {

    if (!workbook) return;


    const worksheet =
        workbook.Sheets[sheetName];


    if (!worksheet) return;


    const jsonData =
        XLSX.utils.sheet_to_json(
            worksheet,
            {
                defval: ""
            }
        );


    allData =
        normalizeData(jsonData);


    filteredData =
        [...allData];


    currentColumns =
        getColumns(allData);


    updateFileInfo(
        document.getElementById("fileName").textContent,
        `${allData.length} transactions • ${currentColumns.length} columns • Sheet: ${sheetName}`
    );


    document.getElementById("columnInfo").textContent =
        `${currentColumns.length} columns detected`;


    createFilters();


    updateDashboard();


    renderTable();

}


/* =========================================================
   NORMALIZE DATA
   ========================================================= */

function normalizeData(data) {

    return data.map(
        row => {

            const cleanRow = {};

            Object.keys(row).forEach(
                key => {

                    const cleanKey =
                        String(key)
                            .trim();

                    cleanRow[cleanKey] =
                        row[key];

                }
            );

            return cleanRow;

        }
    );

}


/* =========================================================
   GET COLUMNS
   ========================================================= */

function getColumns(data) {

    const columns =
        new Set();


    data.forEach(
        row => {

            Object.keys(row).forEach(
                key =>
                    columns.add(key)
            );

        }
    );


    return [...columns];

}


/* =========================================================
   FIND COLUMN
   ========================================================= */

function findColumn(type) {

    const aliases =
        COLUMN_ALIASES[type] || [];


    const normalizedAliases =
        aliases.map(normalizeColumnName);


    return currentColumns.find(
        column => {

            const normalized =
                normalizeColumnName(column);

            return normalizedAliases.includes(
                normalized
            );

        }
    ) || null;

}


/* =========================================================
   NORMALIZE COLUMN NAME
   ========================================================= */

function normalizeColumnName(name) {

    return String(name)
        .toLowerCase()
        .trim()
        .replace(/[\s_-]+/g, "");

}


/* =========================================================
   CREATE FILTERS
   ========================================================= */

function createFilters() {

    const container =
        document.getElementById("filters");


    container.innerHTML = "";


    const filterTypes = [

        {
            key: "merchant",
            label: "Merchant"
        },

        {
            key: "category",
            label: "Transaction Category"
        },

        {
            key: "location",
            label: "Location"
        },

        {
            key: "international",
            label: "International"
        },

        {
            key: "fraud",
            label: "Fraud Status"
        },

        {
            key: "risk",
            label: "Risk Level"
        }

    ];


    filterTypes.forEach(
        filter => {

            const column =
                findColumn(filter.key);


            if (!column) return;


            const wrapper =
                document.createElement("div");

            wrapper.className =
                "filter-box";


            const label =
                document.createElement("label");

            label.textContent =
                filter.label;


            const select =
                document.createElement("select");

            select.dataset.column =
                column;


            const allOption =
                document.createElement("option");

            allOption.value = "__ALL__";

            allOption.textContent = "All";

            select.appendChild(allOption);


            const values =
                getUniqueValues(
                    allData,
                    column
                );


            values.forEach(
                value => {

                    const option =
                        document.createElement("option");

                    option.value =
                        String(value);

                    option.textContent =
                        String(value);

                    select.appendChild(option);

                }
            );


            select.addEventListener(
                "change",
                applyFilters
            );


            wrapper.appendChild(label);

            wrapper.appendChild(select);

            container.appendChild(wrapper);

        }
    );

}


/* =========================================================
   UNIQUE VALUES
   ========================================================= */

function getUniqueValues(data, column) {

    const values =
        new Set();


    data.forEach(
        row => {

            const value =
                row[column];


            if (
                value !== undefined &&
                value !== null &&
                String(value).trim() !== ""
            ) {

                values.add(String(value));

            }

        }
    );


    return [...values]
        .sort(
            (a, b) =>
                a.localeCompare(b)
        );

}


/* =========================================================
   APPLY FILTERS
   ========================================================= */

function applyFilters() {

    const selects =
        document.querySelectorAll(
            "#filters select"
        );


    filteredData =
        allData.filter(
            row => {

                return [...selects]
                    .every(
                        select => {

                            const selected =
                                select.value;

                            if (
                                selected ===
                                "__ALL__"
                            ) {

                                return true;

                            }


                            const value =
                                row[
                                    select.dataset.column
                                ];


                            return String(value) ===
                                selected;

                        }
                    );

            }
        );


    updateDashboard();

    renderTable();

}


/* =========================================================
   RESET FILTERS
   ========================================================= */

function resetFilters() {

    const selects =
        document.querySelectorAll(
            "#filters select"
        );


    selects.forEach(
        select => {

            select.value =
                "__ALL__";

        }
    );


    filteredData =
        [...allData];


    updateDashboard();

    renderTable();

}


/* =========================================================
   UPDATE DASHBOARD
   ========================================================= */

function updateDashboard() {

    updateKPIs();

    createFraudChart();

    createTrendChart();

    createCategoryChart();

    createRiskChart();

}


/* =========================================================
   FRAUD DETECTION
   ========================================================= */

function isFraud(row) {

    const column =
        findColumn("fraud");


    if (!column) {

        return false;

    }


    const value =
        String(row[column])
            .toLowerCase()
            .trim();


    return [

        "fraud",
        "yes",
        "true",
        "1",
        "fraudulent",
        "suspicious"

    ].includes(value);

}


/* =========================================================
   KPI
   ========================================================= */

function updateKPIs() {

    const total =
        filteredData.length;


    const fraud =
        filteredData.filter(
            row => isFraud(row)
        ).length;


    const legitimate =
        total - fraud;


    const fraudRate =
        total > 0
            ? (fraud / total) * 100
            : 0;


    const amountColumn =
        findColumn("amount");


    let totalAmount = 0;


    if (amountColumn) {

        totalAmount =
            filteredData.reduce(
                (sum, row) =>
                    sum +
                    parseNumber(
                        row[amountColumn]
                    ),
                0
            );

    }


    const riskColumn =
        findColumn("risk");


    let averageRisk =
        null;


    if (riskColumn) {

        const riskValues =
            filteredData
                .map(
                    row =>
                        parseNumber(
                            row[riskColumn]
                        )
                )
                .filter(
                    value =>
                        !isNaN(value)
                );


        if (riskValues.length) {

            averageRisk =
                riskValues.reduce(
                    (a, b) => a + b,
                    0
                ) / riskValues.length;

        }

    }


    animateNumber(
        "totalTransactions",
        total
    );


    animateNumber(
        "fraudTransactions",
        fraud
    );


    animateNumber(
        "legitimateTransactions",
        legitimate
    );


    animateNumber(
        "fraudRate",
        fraudRate,
        true
    );


    animateNumber(
        "totalAmount",
        totalAmount,
        false,
        true
    );


    if (averageRisk === null) {

        document.getElementById(
            "averageRisk"
        ).textContent = "N/A";

    }

    else {

        document.getElementById(
            "averageRisk"
        ).textContent =
            averageRisk.toFixed(2);

    }

}


/* =========================================================
   NUMBER ANIMATION
   ========================================================= */

function animateNumber(
    elementId,
    target,
    percentage = false,
    currency = false
) {

    const element =
        document.getElementById(
            elementId
        );


    const start =
        parseFloat(
            element.dataset.value || 0
        );


    const end =
        Number(target);


    element.dataset.value =
        end;


    const duration =
        900;


    const startTime =
        performance.now();


    function update(time) {

        const progress =
            Math.min(
                (time - startTime) /
                duration,
                1
            );


        const eased =
            1 -
            Math.pow(
                1 - progress,
                3
            );


        const value =
            start +
            (end - start) *
            eased;


        let text;


        if (percentage) {

            text =
                value.toFixed(1) + "%";

        }

        else if (currency) {

            text =
                formatNumber(value);

        }

        else {

            text =
                Math.round(value)
                    .toLocaleString();

        }


        element.textContent =
            text;


        if (progress < 1) {

            requestAnimationFrame(update);

        }

    }


    requestAnimationFrame(update);

}


/* =========================================================
   NUMBER PARSER
   ========================================================= */

function parseNumber(value) {

    if (
        value === null ||
        value === undefined ||
        value === ""
    ) {

        return 0;

    }


    if (typeof value === "number") {

        return isNaN(value)
            ? 0
            : value;

    }


    const cleaned =
        String(value)
            .replace(/[$₹€£,%\s,]/g, "");


    const number =
        parseFloat(cleaned);


    return isNaN(number)
        ? 0
        : number;

}


/* =========================================================
   FORMAT NUMBER
   ========================================================= */

function formatNumber(value) {

    return new Intl.NumberFormat(
        "en-IN",
        {
            maximumFractionDigits: 2
        }
    ).format(value);

}


/* =========================================================
   CHART DEFAULTS
   ========================================================= */

function chartOptions() {

    return {

        responsive: true,

        maintainAspectRatio: false,

        animation: {

            duration: 1500,

            easing: "easeOutQuart"

        },

        plugins: {

            legend: {

                labels: {

                    color: "#b9cbea",

                    font: {

                        size: 12

                    }

                }

            }

        }

    };

}


/* =========================================================
   FRAUD VS LEGITIMATE
   ========================================================= */

function createFraudChart() {

    destroyChart(
        fraudChart
    );


    const canvas =
        document.getElementById(
            "fraudChart"
        );


    const empty =
        document.getElementById(
            "fraudEmpty"
        );


    if (!filteredData.length) {

        empty.classList.remove("hidden");

        return;

    }


    empty.classList.add("hidden");


    const fraud =
        filteredData.filter(
            row => isFraud(row)
        ).length;


    const legitimate =
        filteredData.length - fraud;


    fraudChart =
        new Chart(
            canvas,
            {

                type: "doughnut",

                data: {

                    labels: [
                        "Fraud",
                        "Legitimate"
                    ],

                    datasets: [

                        {

                            data: [
                                fraud,
                                legitimate
                            ],

                            backgroundColor: [
                                "#ff5c6c",
                                "#32d897"
                            ],

                            borderColor:
                                "#111a2b",

                            borderWidth: 4,

                            hoverOffset: 10

                        }

                    ]

                },

                options: {

                    ...chartOptions(),

                    animation: {

                        animateRotate: true,

                        animateScale: true,

                        duration: 1700,

                        easing: "easeOutBack"

                    },

                    cutout: "65%"

                }

            }
        );

}


/* =========================================================
   TREND CHART
   ========================================================= */

function createTrendChart() {

    destroyChart(
        trendChart
    );


    const canvas =
        document.getElementById(
            "trendChart"
        );


    const empty =
        document.getElementById(
            "trendEmpty"
        );


    const dateColumn =
        findColumn("date");


    if (
        !dateColumn ||
        !filteredData.length
    ) {

        empty.classList.remove("hidden");

        return;

    }


    const dateMap =
        {};


    filteredData.forEach(
        row => {

            const date =
                formatDate(
                    row[dateColumn]
                );


            if (!date) return;


            if (!dateMap[date]) {

                dateMap[date] = 0;

            }


            if (isFraud(row)) {

                dateMap[date]++;

            }

        }
    );


    const labels =
        Object.keys(dateMap)
            .sort(
                (a, b) =>
                    new Date(a) -
                    new Date(b)
            );


    if (!labels.length) {

        empty.classList.remove("hidden");

        return;

    }


    empty.classList.add("hidden");


    trendChart =
        new Chart(
            canvas,
            {

                type: "line",

                data: {

                    labels,

                    datasets: [

                        {

                            label:
                                "Fraud Transactions",

                            data:
                                labels.map(
                                    date =>
                                        dateMap[date]
                                ),

                            borderColor:
                                "#ff5c6c",

                            backgroundColor:
                                "rgba(255,92,108,.12)",

                            fill: true,

                            tension: .4,

                            pointRadius: 4,

                            pointHoverRadius: 7

                        }

                    ]

                },

                options: {

                    ...chartOptions(),

                    animation: {

                        duration: 2000,

                        easing:
                            "easeInOutQuart"

                    },

                    scales: {

                        x: {

                            ticks: {

                                color:
                                    "#7694bc"

                            },

                            grid: {

                                color:
                                    "rgba(255,255,255,.04)"

                            }

                        },

                        y: {

                            beginAtZero: true,

                            ticks: {

                                color:
                                    "#7694bc"

                            },

                            grid: {

                                color:
                                    "rgba(255,255,255,.04)"

                            }

                        }

                    }

                }

            }
        );

}


/* =========================================================
   CATEGORY CHART
   ========================================================= */

function createCategoryChart() {

    destroyChart(
        categoryChart
    );


    const canvas =
        document.getElementById(
            "categoryChart"
        );


    const empty =
        document.getElementById(
            "categoryEmpty"
        );


    const column =
        findColumn("category");


    if (
        !column ||
        !filteredData.length
    ) {

        empty.classList.remove("hidden");

        return;

    }


    const fraudCategories =
        {};


    filteredData.forEach(
        row => {

            if (!isFraud(row)) return;


            const category =
                String(
                    row[column] ||
                    "Unknown"
                );


            if (
                !fraudCategories[
                    category
                ]
            ) {

                fraudCategories[
                    category
                ] = 0;

            }


            fraudCategories[
                category
            ]++;

        }
    );


    const entries =
        Object.entries(
            fraudCategories
        )
        .sort(
            (a, b) =>
                b[1] - a[1]
        )
        .slice(0, 10);


    if (!entries.length) {

        empty.classList.remove("hidden");

        return;

    }


    empty.classList.add("hidden");


    categoryChart =
        new Chart(
            canvas,
            {

                type: "bar",

                data: {

                    labels:
                        entries.map(
                            item => item[0]
                        ),

                    datasets: [

                        {

                            label:
                                "Fraud Transactions",

                            data:
                                entries.map(
                                    item => item[1]
                                ),

                            backgroundColor:
                                "#2874f0",

                            borderRadius: 7

                        }

                    ]

                },

                options: {

                    ...chartOptions(),

                    animation: {

                        duration: 1600,

                        easing:
                            "easeOutBounce"

                    },

                    indexAxis: "y",

                    scales: {

                        x: {

                            beginAtZero: true,

                            ticks: {

                                color:
                                    "#7694bc"

                            },

                            grid: {

                                color:
                                    "rgba(255,255,255,.04)"

                            }

                        },

                        y: {

                            ticks: {

                                color:
                                    "#7694bc"

                            },

                            grid: {

                                display: false

                            }

                        }

                    }

                }

            }
        );

}


/* =========================================================
   RISK CHART
   ========================================================= */

function createRiskChart() {

    destroyChart(
        riskChart
    );


    const canvas =
        document.getElementById(
            "riskChart"
        );


    const empty =
        document.getElementById(
            "riskEmpty"
        );


    const column =
        findColumn("risk");


    if (
        !column ||
        !filteredData.length
    ) {

        empty.classList.remove("hidden");

        return;

    }


    const risks =
        {};


    filteredData.forEach(
        row => {

            const risk =
                String(
                    row[column] ||
                    "Unknown"
                );


            if (!risks[risk]) {

                risks[risk] = 0;

            }


            risks[risk]++;

        }
    );


    const entries =
        Object.entries(risks);


    if (!entries.length) {

        empty.classList.remove("hidden");

        return;

    }


    empty.classList.add("hidden");


    riskChart =
        new Chart(
            canvas,
            {

                type: "polarArea",

                data: {

                    labels:
                        entries.map(
                            item => item[0]
                        ),

                    datasets: [

                        {

                            data:
                                entries.map(
                                    item => item[1]
                                ),

                            backgroundColor: [

                                "#2874f0",
                                "#32d897",
                                "#ffbd59",
                                "#ff5c6c",
                                "#8b6cff",
                                "#32c5ff"

                            ]

                        }

                    ]

                },

                options: {

                    ...chartOptions(),

                    animation: {

                        animateRotate: true,

                        animateScale: true,

                        duration: 1800,

                        easing:
                            "easeOutBack"

                    },

                    scales: {

                        r: {

                            ticks: {

                                color:
                                    "#7694bc",

                                backdropColor:
                                    "transparent"

                            },

                            grid: {

                                color:
                                    "rgba(255,255,255,.08)"

                            }

                        }

                    }

                }

            }
        );

}


/* =========================================================
   DESTROY CHART
   ========================================================= */

function destroyChart(chart) {

    if (chart) {

        chart.destroy();

    }

}


/* =========================================================
   EMPTY CHARTS
   ========================================================= */

function showEmptyCharts() {

    [
        "fraudEmpty",
        "trendEmpty",
        "categoryEmpty",
        "riskEmpty"
    ]
    .forEach(
        id => {

            document
                .getElementById(id)
                .classList.remove(
                    "hidden"
                );

        }
    );

}


/* =========================================================
   DATE FORMAT
   ========================================================= */

function formatDate(value) {

    if (!value) return null;


    let date;


    if (
        value instanceof Date
    ) {

        date = value;

    }

    else {

        date =
            new Date(value);

    }


    if (
        isNaN(
            date.getTime()
        )
    ) {

        return null;

    }


    return date
        .toISOString()
        .split("T")[0];

}


/* =========================================================
   TABLE
   ========================================================= */

function renderTable() {

    const head =
        document.getElementById(
            "tableHead"
        );


    const body =
        document.getElementById(
            "tableBody"
        );


    const info =
        document.getElementById(
            "transactionInfo"
        );


    head.innerHTML = "";

    body.innerHTML = "";


    if (!filteredData.length) {

        info.textContent =
            "No transactions found.";

        return;

    }


    const search =
        document.getElementById(
            "searchInput"
        )
        .value
        .toLowerCase()
        .trim();


    let displayData =
        filteredData;


    if (search) {

        displayData =
            filteredData.filter(
                row => {

                    return Object.values(row)
                        .some(
                            value =>
                                String(value)
                                    .toLowerCase()
                                    .includes(search)
                        );

                }
            );

    }


    const columns =
        currentColumns.slice(0, 10);


    /* TABLE HEADER */

    const headerRow =
        document.createElement("tr");


    columns.forEach(
        column => {

            const th =
                document.createElement("th");

            th.textContent =
                column;

            headerRow.appendChild(th);

        }
    );


    head.appendChild(headerRow);


    /* TABLE BODY */

    displayData
        .slice(0, 100)
        .forEach(
            row => {

                const tr =
                    document.createElement("tr");


                columns.forEach(
                    column => {

                        const td =
                            document.createElement("td");


                        const value =
                            row[column];


                        td.textContent =
                            formatCellValue(
                                value
                            );


                        const fraudColumn =
                            findColumn("fraud");


                        if (
                            fraudColumn &&
                            column === fraudColumn
                        ) {

                            if (
                                isFraud(row)
                            ) {

                                td.classList.add(
                                    "fraud-value"
                                );

                            }

                            else {

                                td.classList.add(
                                    "legitimate-value"
                                );

                            }

                        }


                        tr.appendChild(td);

                    }
                );


                body.appendChild(tr);

            }
        );


    info.textContent =
        `Showing ${Math.min(
            displayData.length,
            100
        )} of ${displayData.length} transactions.`;

}


/* =========================================================
   CELL FORMAT
   ========================================================= */

function formatCellValue(value) {

    if (
        value === null ||
        value === undefined
    ) {

        return "";

    }


    if (
        value instanceof Date
    ) {

        return value.toLocaleString();

    }


    return String(value);

}


/* =========================================================
   UPDATE FILE INFO
   ========================================================= */

function updateFileInfo(
    fileName,
    info
) {

    const nameElement =
        document.getElementById(
            "fileName"
        );


    const infoElement =
        document.getElementById(
            "columnInfo"
        );


    if (fileName) {

        nameElement.textContent =
            fileName;

    }


    if (info) {

        infoElement.textContent =
            info;

    }

}