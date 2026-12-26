import { excelDateToJS } from './app.js';

const rowsPerPage = 50;
let displayedRows = [];
let currentPage = 1;
let activeHeaderNames = [];

async function loadElement(name) {
    const response = await fetch(`theme/elements/${name}.html`);

    if (!response.ok) {
        throw new Error(`Could not load element "${name}": ${response.status} ${response.statusText}`);
    }

    return response.text();
}

async function renderElements() {
    const app = document.getElementById('app');
    if (!app) throw new Error('Application container was not found');

    const [header, panel, pagination, footer, overlay] = await Promise.all([
        loadElement('header'),
        loadElement('panel'),
        loadElement('pagination'),
        loadElement('footer'),
        loadElement('overlay')
    ]);

    app.innerHTML = `
        <div class="wrap">
            ${header}
            ${panel}
        </div>
        ${footer}
        ${overlay}
    `;
    app.querySelector('.table-info').insertAdjacentHTML('beforeend', pagination);
}

export async function initSite({ excelData, headerNames }) {
    await renderElements();

    displayedRows = excelData;
    activeHeaderNames = headerNames;
    setupFilters(excelData, headerNames);
    setupPagination();
    setupOverlay();
    renderPage();
    updateCounter(excelData.length);
}

function renderPage() {
    const tbody = document.querySelector('.table tbody');
    if (!tbody) return;

    tbody.textContent = '';

    const totalPages = Math.max(1, Math.ceil(displayedRows.length / rowsPerPage));
    currentPage = Math.min(currentPage, totalPages);
    const firstRow = (currentPage - 1) * rowsPerPage;

    displayedRows.slice(firstRow, firstRow + rowsPerPage).forEach(row => {
        const tr = document.createElement('tr');
        const values = [row[0], row[1], row[2], row[4], row[5], excelDateToJS(row[16]), excelDateToJS(row[17]), row[26]];

        values.forEach(value => {
            const td = document.createElement('td');
            td.textContent = value ?? '';
            tr.appendChild(td);
        });

        tr.addEventListener('click', () => openForm(row, activeHeaderNames));
        tbody.appendChild(tr);
    });

    renderPagination(totalPages);
}

function updateCounter(count) {
    const counter = document.getElementById('itemCounter');
    if (counter) counter.textContent = `${count} items`;
}

function filterTable(excelData, headerNames) {
    const search = document.querySelector('.search');
    const country = document.getElementById('countryFilter');
    const owner = document.getElementById('ownerFilter');
    const completed = document.getElementById('completedFilter');

    if (!search || !country || !owner || !completed) return;

    const searchTerm = search.value.toLowerCase();
    const countryValue = country.value.toLowerCase();
    const ownerValue = owner.value.toLowerCase();

    let filtered = excelData.filter(row => {
        const countryMatches = !countryValue || String(row[0] ?? '').toLowerCase() === countryValue;
        const ownerMatches = !ownerValue || String(row[26] ?? '').toLowerCase() === ownerValue;
        const searchMatches = !searchTerm || row.some(cell => String(cell ?? '').toLowerCase().includes(searchTerm));

        return countryMatches && ownerMatches && searchMatches;
    });

    if (completed.value === 'asc') {
        filtered.sort((a, b) => String(a[17] ?? '').localeCompare(String(b[17] ?? '')));
    } else if (completed.value === 'desc') {
        filtered.sort((a, b) => String(b[17] ?? '').localeCompare(String(a[17] ?? '')));
    }

    displayedRows = filtered;
    currentPage = 1;
    renderPage();
    updateCounter(filtered.length);
}

function setupDropdown(id, columnIndex, excelData) {
    const dropdown = document.getElementById(id);
    if (!dropdown) return;

    const uniqueValues = [...new Set(excelData.map(row => row[columnIndex]).filter(value => value !== undefined && value !== null))]
        .sort((a, b) => String(a).localeCompare(String(b)));

    dropdown.textContent = '';
    dropdown.appendChild(new Option('All', ''));

    uniqueValues.forEach(value => {
        dropdown.appendChild(new Option(String(value), String(value)));
    });
}

function setupFilters(excelData, headerNames) {
    setupDropdown('countryFilter', 0, excelData);
    setupDropdown('ownerFilter', 26, excelData);

    const search = document.querySelector('.search');
    const country = document.getElementById('countryFilter');
    const owner = document.getElementById('ownerFilter');
    const completed = document.getElementById('completedFilter');

    search?.addEventListener('input', () => filterTable(excelData, headerNames));
    country?.addEventListener('change', () => filterTable(excelData, headerNames));
    owner?.addEventListener('change', () => filterTable(excelData, headerNames));
    completed?.addEventListener('change', () => filterTable(excelData, headerNames));
}

function setupPagination() {
    const pagination = document.querySelector('.pagination');
    if (!pagination) return;

    pagination.addEventListener('click', event => {
        if (!(event.target instanceof Element)) return;

        const button = event.target.closest('button[data-page], button[data-direction]');
        if (!button || button.disabled) return;

        if (button.dataset.page) {
            currentPage = Number(button.dataset.page);
        } else {
            currentPage += Number(button.dataset.direction);
        }

        renderPage();
    });
}

function renderPagination(totalPages) {
    const pagination = document.querySelector('.pagination');
    if (!pagination) return;

    const pages = pagination.querySelector('.pagination-pages');
    const previous = pagination.querySelector('.pagination-previous');
    const next = pagination.querySelector('.pagination-next');
    const status = pagination.querySelector('.pagination-status');
    if (!pages || !previous || !next || !status) return;

    previous.disabled = currentPage === 1;
    previous.dataset.direction = '-1';
    next.disabled = currentPage === totalPages;
    next.dataset.direction = '1';
    status.textContent = `Page ${currentPage} of ${totalPages}`;
    pages.textContent = '';

    const visiblePageCount = 5;
    let firstPage = Math.max(1, currentPage - Math.floor(visiblePageCount / 2));
    let lastPage = Math.min(totalPages, firstPage + visiblePageCount - 1);
    firstPage = Math.max(1, lastPage - visiblePageCount + 1);

    if (firstPage > 1) {
        addPageButton(pages, 1);
        if (firstPage > 2) addEllipsis(pages);
    }

    for (let page = firstPage; page <= lastPage; page += 1) {
        addPageButton(pages, page);
    }

    if (lastPage < totalPages) {
        if (lastPage < totalPages - 1) addEllipsis(pages);
        addPageButton(pages, totalPages);
    }
}

function addPageButton(container, page) {
    const button = document.createElement('button');
    button.className = 'pagination-control';
    button.type = 'button';
    button.textContent = String(page);
    button.dataset.page = String(page);
    button.setAttribute('aria-label', `Page ${page}`);

    if (page === currentPage) {
        button.classList.add('active');
        button.setAttribute('aria-current', 'page');
    }

    container.appendChild(button);
}

function addEllipsis(container) {
    const ellipsis = document.createElement('span');
    ellipsis.className = 'pagination-ellipsis';
    ellipsis.textContent = '…';
    ellipsis.setAttribute('aria-hidden', 'true');
    container.appendChild(ellipsis);
}

function openForm(row, headerNames) {
    const overlay = document.getElementById('overlay');
    const leftSection = document.querySelector('.left-section');
    const rightSection = document.querySelector('.right-section');
    if (!overlay || !leftSection || !rightSection) return;

    leftSection.textContent = '';
    rightSection.textContent = '';

    const rightColumns = [0, 24, 25, 26, 27, 28, 29, 11, 17, 31, 32, 30, 33];
    const leftColumns = row.map((_, index) => index).filter(index => !rightColumns.includes(index));
    const collapsibleColumns = [8, 20, 21, 22, 23];

    leftColumns.forEach(index => {
        const value = excelDateToJS(row[index]) || row[index];

        if (collapsibleColumns.includes(index)) {
            const field = document.createElement('div');
            field.className = 'collapsible';

            const header = document.createElement('div');
            header.className = 'field-header';
            header.textContent = headerNames[index] ?? '';

            const arrow = document.createElement('i');
            arrow.className = 'ri-arrow-right-s-line';
            arrow.setAttribute('aria-hidden', 'true');
            header.appendChild(arrow);

            const hint = document.createElement('div');
            hint.className = 'hint';
            hint.textContent = 'Click on the icon to show content';

            const content = document.createElement('div');
            content.className = 'field-content';
            content.textContent = value ?? '';

            header.addEventListener('click', () => {
                field.classList.toggle('open');
                arrow.classList.toggle('ri-arrow-right-s-line');
                arrow.classList.toggle('ri-arrow-down-s-line');
            });

            field.append(header, hint, content);
            leftSection.appendChild(field);
        } else {
            leftSection.appendChild(createFormField(headerNames[index], value));
        }
    });

    rightColumns.forEach(index => {
        const value = excelDateToJS(row[index]) || row[index];
        rightSection.appendChild(createFormField(headerNames[index], value));
    });

    overlay.classList.remove('hidden');
}

function createFormField(labelText, valueText) {
    const field = document.createElement('div');
    field.className = 'form-field';

    const label = document.createElement('label');
    label.textContent = labelText ?? '';

    const value = document.createElement('div');
    value.className = 'value';
    value.textContent = valueText ?? '';

    field.append(label, value);
    return field;
}

function setupOverlay() {
    document.getElementById('overlay-close')?.addEventListener('click', () => {
        document.getElementById('overlay')?.classList.add('hidden');
    });
}

