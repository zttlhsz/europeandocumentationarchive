export async function loadExcel(path = 'data/data.xlsx') {
    const response = await fetch(path);

    if (!response.ok) {
        throw new Error(`Could not load Excel data: ${response.status} ${response.statusText}`);
    }

    if (!window.XLSX) {
        throw new Error('The XLSX library is not loaded');
    }

    const data = await response.arrayBuffer();
    const workbook = window.XLSX.read(data, { type: 'array' });
    const sheet = workbook.Sheets['EU Doc Archive'];

    if (!sheet) {
        throw new Error('Worksheet "EU Doc Archive" was not found');
    }

    const jsonData = window.XLSX.utils.sheet_to_json(sheet, { header: 1 });

    return {
        headerNames: jsonData[1] || [],
        excelData: jsonData.slice(2)
    };
}

export function excelDateToJS(serial) {
    if (!serial || isNaN(serial)) return '';

    const utcDays = Math.floor(serial - 25569);
    const utcValue = utcDays * 86400;
    const date = new Date(utcValue * 1000);
    const year = date.getUTCFullYear();
    const month = String(date.getUTCMonth() + 1).padStart(2, '0');
    const day = String(date.getUTCDate()).padStart(2, '0');

    return `${year}-${month}-${day}`;
}
