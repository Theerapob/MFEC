let currentData = null;
let uploadedFiles = [];
let fileType = null;
let convertedFormat = null;

// Multi File Input
document.getElementById('multiInput').addEventListener('change', function(e) {
    handleMultipleFiles(e);
});

function handleMultipleFiles(event) {
    const files = event.target.files;
    if (files.length === 0) return;

    uploadedFiles = [];
    currentData = {};

    let filesProcessed = 0;
    const totalFiles = Array.from(files).filter(f => {
        const type = f.name.endsWith('.csv') ? 'csv' : f.name.endsWith('.xlsx') ? 'excel' : f.name.endsWith('.sql') ? 'sql' : null;
        return type !== null;
    }).length;

    Array.from(files).forEach((file, index) => {
        const type = file.name.endsWith('.csv') ? 'csv' : file.name.endsWith('.xlsx') ? 'excel' : file.name.endsWith('.sql') ? 'sql' : null;
        
        if (!type) {
            showUploadError('ไฟล์ ' + file.name + ' ไม่สนับสนุน (รองรับ CSV, Excel, SQL เท่านั้น)');
            return;
        }

        uploadedFiles.push({ name: file.name, type: type });

        if (type === 'csv') {
            const reader = new FileReader();
            reader.onload = function(e) {
                try {
                    parseCSVFile(file.name, e.target.result);
                    filesProcessed++;

                    if (filesProcessed === totalFiles) {
                        onAllFilesLoaded();
                    }
                } catch (error) {
                    showUploadError('เกิดข้อผิดพลาดในไฟล์ ' + file.name + ': ' + error.message);
                }
            };
            reader.readAsText(file);
        } else if (type === 'excel') {
            const reader = new FileReader();
            reader.onload = function(e) {
                try {
                    const data = new Uint8Array(e.target.result);
                    const workbook = XLSX.read(data, { type: 'array' });
                    
                    workbook.SheetNames.forEach(sheetName => {
                        const worksheet = workbook.Sheets[sheetName];
                        const jsonData = XLSX.utils.sheet_to_json(worksheet);
                        
                        if (jsonData.length > 0) {
                            const tableName = file.name.replace(/\.[^/.]+$/, '') + '_' + sheetName;
                            currentData[tableName] = {
                                headers: Object.keys(jsonData[0]),
                                rows: jsonData,
                                fileName: file.name
                            };
                        }
                    });
                    filesProcessed++;

                    if (filesProcessed === totalFiles) {
                        onAllFilesLoaded();
                    }
                } catch (error) {
                    showUploadError('เกิดข้อผิดพลาดในไฟล์ ' + file.name + ': ' + error.message);
                }
            };
            reader.readAsArrayBuffer(file);
        } else if (type === 'sql') {
            const reader = new FileReader();
            reader.onload = function(e) {
                try {
                    parseSQLFile(file.name, e.target.result);
                    filesProcessed++;

                    if (filesProcessed === totalFiles) {
                        onAllFilesLoaded();
                    }
                } catch (error) {
                    showUploadError('เกิดข้อผิดพลาดในไฟล์ ' + file.name + ': ' + error.message);
                }
            };
            reader.readAsText(file);
        }
    });
}

function parseCSVFile(fileName, csvText) {
    const lines = csvText.split('\n').filter(line => line.trim());
    
    if (lines.length < 1) return;

    const headers = lines[0].split(',').map(h => h.trim());
    const rows = lines.slice(1).map(line => {
        const values = line.split(',').map(v => v.trim());
        return headers.reduce((obj, header, i) => {
            obj[header] = values[i] || '';
            return obj;
        }, {});
    });

    const tableName = fileName.replace(/\.[^/.]+$/, '');
    currentData[tableName] = {
        headers: headers,
        rows: rows,
        fileName: fileName
    };
}

function parseSQLFile(fileName, sqlText) {
    // Extract table names and data from SQL file
    const tableRegex = /CREATE\s+TABLE\s+(?:IF\s+NOT\s+EXISTS\s+)?[`"']?(\w+)[`"']?\s*\(([\s\S]*?)\)\s*[;,]/gi;
    const insertRegex = /INSERT\s+INTO\s+[`"']?(\w+)[`"']?\s*\(([\s\S]*?)\)\s*VALUES\s*([\s\S]*?)(?=;|INSERT|CREATE|$)/gi;
    
    let match;
    const tables = {};

    // Parse CREATE TABLE statements
    while ((match = tableRegex.exec(sqlText)) !== null) {
        const tableName = match[1];
        const columnDef = match[2];
        
        // Extract column names
        const columns = columnDef
            .split(',')
            .map(col => {
                const parts = col.trim().split(/\s+/);
                return parts[0].replace(/[`"']/g, '');
            })
            .filter(col => col && !col.toUpperCase().includes('KEY') && !col.toUpperCase().includes('CONSTRAINT'));

        if (columns.length > 0) {
            tables[tableName] = {
                headers: columns,
                rows: [],
                fileName: fileName
            };
        }
    }

    // Parse INSERT statements
    let insertMatch;
    while ((insertMatch = insertRegex.exec(sqlText)) !== null) {
        const tableName = insertMatch[1];
        const columnList = insertMatch[2];
        const valuesText = insertMatch[3];

        const columns = columnList
            .split(',')
            .map(col => col.trim().replace(/[`"']/g, ''));

        // Extract values
        const valueRegex = /\(([\s\S]*?)\)(?=\s*[,;]|$)/g;
        let valMatch;

        while ((valMatch = valueRegex.exec(valuesText)) !== null) {
            const values = valMatch[1]
                .split(',')
                .map(v => v.trim().replace(/^['"`]|['"`]$/g, '').replace(/\\'/g, "'"));

            const row = {};
            columns.forEach((col, idx) => {
                row[col] = values[idx] || '';
            });

            if (!tables[tableName]) {
                tables[tableName] = {
                    headers: columns,
                    rows: [],
                    fileName: fileName
                };
            }

            tables[tableName].rows.push(row);
        }
    }

    // Add all parsed tables to currentData
    Object.assign(currentData, tables);
}

function onAllFilesLoaded() {
    showFileInfo(`✓ โหลดไฟล์สำเร็จ (${uploadedFiles.length} ไฟล์ / ${Object.keys(currentData).length} ตาราง)`);
    document.getElementById('convertBtn').disabled = false;
    updateDataTypeTable();
    displayTables();
    showUploadSuccess(`✓ โหลดไฟล์สำเร็จ! (${Object.keys(currentData).length} ตาราง)`);
}

function showFileInfo(message) {
    const fileInfo = document.getElementById('fileInfo');
    fileInfo.innerHTML = '✓ ' + message;
    fileInfo.classList.add('show');
}

function updateDataTypeTable() {
    if (!currentData) return;

    const tableBody = document.getElementById('dataTypeTable');
    const firstTable = currentData[Object.keys(currentData)[0]];
    
    if (!firstTable) return;

    tableBody.innerHTML = firstTable.headers.map((header, idx) => `
        <tr>
            <td>${header}</td>
            <td>VARCHAR</td>
            <td>
                <select style="width: 100%; padding: 5px; border: 1px solid #ddd; border-radius: 4px; font-size: 0.85em;">
                    <option>VARCHAR</option>
                    <option>INT</option>
                    <option>DECIMAL</option>
                    <option>DATE</option>
                    <option>BOOLEAN</option>
                </select>
            </td>
        </tr>
    `).join('');
}

function convertData() {
    if (!currentData) {
        showConvertError('โปรดโหลดไฟล์ก่อน');
        return;
    }

    convertedFormat = 'csv';
    showConvertSuccess('✓ พร้อมสำหรับดาวน์โหลด!');
    displayTables();
}

function displayTables() {
    if (!currentData) return;

    const container = document.getElementById('tablesContainer');
    const tableNames = Object.keys(currentData);

    if (tableNames.length === 0) {
        container.innerHTML = '<div class="empty-state"><div class="empty-icon">📭</div><div>ไม่พบตารางในไฟล์นี้</div></div>';
        document.getElementById('bulkDownloadSection').style.display = 'none';
        return;
    }

    document.getElementById('bulkDownloadSection').style.display = 'block';

    container.innerHTML = tableNames.map(tableName => {
        const table = currentData[tableName];
        const rowCount = table.rows.length;

        return `
            <div class="table-item">
                <div class="table-header">
                    <span class="table-icon">📊</span>
                    <div>
                        <div class="table-name">${tableName}</div>
                        <div class="table-rows">${rowCount} rows</div>
                    </div>
                </div>
                <div class="download-buttons">
                    <button class="btn-download csv" onclick="downloadTable('${tableName}', 'csv')">
                        📥 CSV
                    </button>
                    <button class="btn-download excel" onclick="downloadTable('${tableName}', 'excel')">
                        📊 Excel
                    </button>
                </div>
            </div>
        `;
    }).join('');
}

function downloadTable(tableName, format) {
    if (!currentData || !currentData[tableName]) return;

    const table = currentData[tableName];

    if (format === 'csv') {
        downloadCSV(tableName, table);
    } else if (format === 'excel') {
        downloadExcel(tableName, table);
    }
}

function downloadAllCSV() {
    if (!currentData || Object.keys(currentData).length === 0) {
        showConvertError('ไม่มีข้อมูลให้โหลด');
        return;
    }

    const tableNames = Object.keys(currentData);
    let csvContent = '';

    tableNames.forEach((tableName, index) => {
        const table = currentData[tableName];
        
        csvContent += ',,,' + tableName + '\n';
        csvContent += table.headers.join(',') + '\n';
        
        table.rows.forEach(row => {
            csvContent += table.headers.map(header => {
                let value = row[header] || '';
                if (typeof value === 'string' && (value.includes(',') || value.includes('"'))) {
                    value = '"' + value.replace(/"/g, '""') + '"';
                }
                return value;
            }).join(',') + '\n';
        });

        if (index < tableNames.length - 1) {
            csvContent += '\n\n';
        }
    });

    const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
    const link = document.createElement('a');
    const url = URL.createObjectURL(blob);
    link.setAttribute('href', url);
    link.setAttribute('download', `all_tables_${new Date().getTime()}.csv`);
    link.style.visibility = 'hidden';
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    
    showConvertSuccess('✓ โหลดไฟล์รวมทั้งหมด (CSV) สำเร็จ!');
}

function downloadAllExcel() {
    if (!currentData || Object.keys(currentData).length === 0) {
        showConvertError('ไม่มีข้อมูลให้โหลด');
        return;
    }

    const tableNames = Object.keys(currentData);
    const wb = XLSX.utils.book_new();

    tableNames.forEach(tableName => {
        const table = currentData[tableName];
        const ws = XLSX.utils.json_to_sheet(table.rows);
        XLSX.utils.book_append_sheet(wb, ws, tableName.substring(0, 31));
    });

    XLSX.writeFile(wb, `all_tables_${new Date().getTime()}.xlsx`);
    showConvertSuccess('✓ โหลดไฟล์รวมทั้งหมด (Excel) สำเร็จ!');
}

function downloadCSV(tableName, table) {
    let csv = table.headers.join(',') + '\n';
    table.rows.forEach(row => {
        csv += table.headers.map(header => {
            let value = row[header] || '';
            if (typeof value === 'string' && (value.includes(',') || value.includes('"'))) {
                value = '"' + value.replace(/"/g, '""') + '"';
            }
            return value;
        }).join(',') + '\n';
    });

    const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
    const link = document.createElement('a');
    const url = URL.createObjectURL(blob);
    link.setAttribute('href', url);
    link.setAttribute('download', `${tableName}.csv`);
    link.style.visibility = 'hidden';
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
}

function downloadExcel(tableName, table) {
    const ws = XLSX.utils.json_to_sheet(table.rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, tableName);
    XLSX.writeFile(wb, `${tableName}.xlsx`);
}

function showUploadSuccess(message) {
    const el = document.getElementById('uploadMessage');
    el.textContent = message;
    el.className = 'message success show';
    setTimeout(() => el.classList.remove('show'), 3000);
}

function showUploadError(message) {
    const el = document.getElementById('uploadMessage');
    el.textContent = '❌ ' + message;
    el.className = 'message error show';
    setTimeout(() => el.classList.remove('show'), 3000);
}

function showConvertSuccess(message) {
    const el = document.getElementById('convertMessage');
    el.textContent = message;
    el.className = 'message success show';
    setTimeout(() => el.classList.remove('show'), 3000);
}

function showConvertError(message) {
    const el = document.getElementById('convertMessage');
    el.textContent = '❌ ' + message;
    el.className = 'message error show';
    setTimeout(() => el.classList.remove('show'), 3000);
}
