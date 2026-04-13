        let currentData = [];
        let fileName = "";
        
        // DOM элементы
        const uploadArea = document.getElementById('uploadArea');
        const fileInput = document.getElementById('fileInput');
        const fileInfo = document.getElementById('fileInfo');
        const processBtn = document.getElementById('processBtn');
        const downloadBtn = document.getElementById('downloadBtn');
        const clearBtn = document.getElementById('clearBtn');
        const tableBody = document.getElementById('tableBody');
        const statsDiv = document.getElementById('stats');
        const totalRowsSpan = document.getElementById('totalRows');
        const successCountSpan = document.getElementById('successCount');
        const errorCountSpan = document.getElementById('errorCount');
        
        /**
         * Декодирование кода маркировки из Base64 в читаемый UTF-8
         * @param {string} base64String - строка в формате Base64
         * @returns {object} - { success: boolean, decodedWithGs: string, decodedForDisplay: string, error: string }
         */
        function decodeMarkingCode(base64String) {
            // Проверка на пустую строку
            if (!base64String || base64String.trim() === "") {
                return { success: false, decodedWithGs: "", decodedForDisplay: "", error: "Пустая строка" };
            }
            
            // Удаляем пробелы и лишние символы
            let cleanString = base64String.trim();
            
            // Проверка: если строка уже в читаемом формате (начинается с "(")
            if (cleanString.startsWith("(")) {
                // Уже читаемый код, проверяем наличие GS
                const hasGs = cleanString.includes('\x1D');
                return { 
                    success: true, 
                    decodedWithGs: cleanString,
                    decodedForDisplay: hasGs ? cleanString.replace(/\x1D/g, '[GS]') : cleanString,
                    error: null 
                };
            }
            
            try {
                // 1. Декодируем Base64 в бинарную строку (atob для браузера)
                const binaryString = atob(cleanString);
                
                // 2. Преобразуем бинарную строку в массив байтов (Uint8Array)
                const bytes = new Uint8Array(binaryString.length);
                for (let i = 0; i < binaryString.length; i++) {
                    bytes[i] = binaryString.charCodeAt(i);
                }
                
                // 3. Декодируем массив байтов в строку UTF-8
                //    ВАЖНО: TextDecoder сохраняет все байты, включая GS (ASCII 29)
                const decodedString = new TextDecoder("utf-8").decode(bytes);
                
                // 4. Дополнительная проверка: если после декодирования получили пустую строку
                if (!decodedString || decodedString.trim() === "") {
                    return { success: false, decodedWithGs: "", decodedForDisplay: "", error: "После декодирования получена пустая строка" };
                }
                
                // Для отображения в таблице: заменяем GS на [GS] (только для визуализации)
                const displayString = decodedString.replace(/\x1D/g, '[GS]');
                
                return { 
                    success: true, 
                    decodedWithGs: decodedString,  // Оригинал с байтами GS
                    decodedForDisplay: displayString,
                    error: null 
                };
                
            } catch (error) {
                console.error("Ошибка декодирования:", error);
                return { success: false, decodedWithGs: "", decodedForDisplay: "", error: error.message };
            }
        }
        
        /**
         * Проверка, является ли строка корректным Base64
         */
        function isBase64(str) {
            if (!str || str.length === 0) return false;
            // Базовая проверка: Base64 состоит из A-Z, a-z, 0-9, +, /, =
            const base64Regex = /^[A-Za-z0-9+/]*={0,2}$/;
            return base64Regex.test(str) && str.length % 4 === 0 && str.length > 10;
        }
        
        /**
         * Обработка загруженного Excel-файла
         */
        function handleFile(file) {
            if (!file) return;
            
            fileName = file.name;
            fileInfo.textContent = `Файл: ${fileName} (${(file.size / 1024).toFixed(2)} KB)`;
            
            const reader = new FileReader();
            reader.onload = function(e) {
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, { type: 'array' });
                
                // Берем первый лист
                const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
                const jsonData = XLSX.utils.sheet_to_json(firstSheet, { header: 1, defval: "" });
                
                if (!jsonData || jsonData.length === 0) {
                    alert("Файл пуст или не содержит данных");
                    return;
                }
                
                // Определяем заголовки (первая строка)
                const headers = jsonData[0] || [];
                
                // Сохраняем данные для обработки
                currentData = {
                    headers: headers,
                    rows: jsonData.slice(1).filter(row => row.some(cell => cell && cell.toString().trim() !== "")),
                    originalWorkbook: workbook
                };
                
                // Автоматически обрабатываем коды
                processData();
                
                processBtn.disabled = false;
                downloadBtn.disabled = false;
            };
            
            reader.onerror = function() {
                alert("Ошибка при чтении файла");
            };
            
            reader.readAsArrayBuffer(file);
        }
        
        /**
         * Обработка всех строк данных
         */
        function processData() {
            if (!currentData.rows || currentData.rows.length === 0) {
                tableBody.innerHTML = `<tr><td colspan="5" style="text-align: center;">Нет данных для обработки</td></tr>`;
                statsDiv.style.display = 'none';
                return;
            }
            
            const results = [];
            let successCount = 0;
            let errorCount = 0;
            
            // Проходим по всем строкам
            for (let rowIndex = 0; rowIndex < currentData.rows.length; rowIndex++) {
                const row = currentData.rows[rowIndex];
                
                // Ищем ячейку с Base64 (первая непустая ячейка в строке)
                let base64Value = "";
                for (let cell of row) {
                    if (cell && typeof cell === 'string' && cell.trim().length > 0) {
                        base64Value = cell.trim();
                        break;
                    } else if (cell && typeof cell === 'number') {
                        base64Value = cell.toString();
                        break;
                    }
                }
                
                if (!base64Value) {
                    results.push({
                        original: "(пусто)",
                        decodedWithGs: "",
                        decodedForDisplay: "",
                        status: "error",
                        error: "Нет данных"
                    });
                    errorCount++;
                    continue;
                }
                
                // Декодируем код
                const result = decodeMarkingCode(base64Value);
                
                if (result.success) {
                    results.push({
                        original: base64Value,
                        decodedWithGs: result.decodedWithGs,
                        decodedForDisplay: result.decodedForDisplay,
                        status: "success",
                        error: null
                    });
                    successCount++;
                } else {
                    results.push({
                        original: base64Value,
                        decodedWithGs: "",
                        decodedForDisplay: "",
                        status: "error",
                        error: result.error
                    });
                    errorCount++;
                }
            }
            
            currentData.results = results;
            
            // Обновляем статистику
            totalRowsSpan.textContent = results.length;
            successCountSpan.textContent = successCount;
            errorCountSpan.textContent = errorCount;
            statsDiv.style.display = 'flex';
            
            // Рендерим таблицу
            renderTable(results);
        }
        
        /**
         * Отображение таблицы с результатами
         */
        function renderTable(results) {
            if (!results || results.length === 0) {
                tableBody.innerHTML = `<tr><td colspan="5" style="text-align: center;">Нет данных для отображения</td></tr>`;
                return;
            }
            
            let html = '';
            for (let i = 0; i < results.length; i++) {
                const row = results[i];
                const rowClass = row.status === 'success' ? 'success-row' : 'error-row';
                const statusBadge = row.status === 'success' 
                    ? '<span class="status-badge status-success">✅ Успешно</span>'
                    : `<span class="status-badge status-error">❌ Ошибка: ${escapeHtml(row.error || 'Неизвестная ошибка')}</span>`;
                
                // Для успешных строк показываем визуализацию, для ошибочных — прочерк
                const displayValue = row.status === 'success' ? row.decodedForDisplay : '-';
                const originalValue = row.status === 'success' ? (row.decodedWithGs.length > 100 ? row.decodedWithGs.substring(0, 100) + '...' : row.decodedWithGs) : '-';
                
                html += `
                    <tr class="${rowClass}">
                        <td>${i + 1}</td>
                        <td class="code-preview">${escapeHtml(row.original)}</td>
                        <td class="code-preview">${escapeHtml(displayValue)}</td>
                        <td class="code-preview" title="Оригинал с GS для DataMatrix">${escapeHtml(originalValue)}</td>
                        <td>${statusBadge}</td>
                    </tr>
                `;
            }
            tableBody.innerHTML = html;
        }
        
        /**
         * Экранирование HTML-спецсимволов
         */
        function escapeHtml(str) {
            if (!str) return '';
            return str
                .replace(/&/g, '&amp;')
                .replace(/</g, '&lt;')
                .replace(/>/g, '&gt;')
                .replace(/"/g, '&quot;')
                .replace(/'/g, '&#39;');
        }
        
        /**
         * Скачивание результатов в Excel (с сохранением GS-байтов для DataMatrix)
         */
        function downloadExcel() {
            if (!currentData.results || currentData.results.length === 0) {
                alert("Нет данных для скачивания. Сначала загрузите и обработайте файл.");
                return;
            }
            
            // Подготавливаем данные для Excel
            // ВАЖНО: Для DataMatrix используем колонку decodedWithGs (оригинал с байтами GS)
            const excelData = [
                ['№', 'Исходный код (Base64)', 'Декодированный код (с GS для DataMatrix)', 'Статус', 'Ошибка (если есть)']
            ];
            
            for (let i = 0; i < currentData.results.length; i++) {
                const row = currentData.results[i];
                excelData.push([
                    (i + 1).toString(),
                    row.original,
                    row.decodedWithGs,  // Оригинал с байтами GS — то, что нужно для DataMatrix
                    row.status === 'success' ? 'Успешно' : 'Ошибка',
                    row.error || ''
                ]);
            }
            
            // Создаем workbook и worksheet
            const wb = XLSX.utils.book_new();
            const ws = XLSX.utils.aoa_to_sheet(excelData);
            
            // Настройка ширины колонок
            ws['!cols'] = [
                { wch: 8 },   // №
                { wch: 60 },  // Исходный код
                { wch: 80 },  // Декодированный код (с GS)
                { wch: 12 },  // Статус
                { wch: 40 }   // Ошибка
            ];
            
            XLSX.utils.book_append_sheet(wb, ws, 'Декодированные_коды');
            
            // Генерируем файл и скачиваем
            const excelBuffer = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
            const blob = new Blob([excelBuffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
            const url = URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.href = url;
            a.download = `datamatrix_коды_${new Date().toISOString().slice(0,19).replace(/:/g, '-')}.xlsx`;
            document.body.appendChild(a);
            a.click();
            document.body.removeChild(a);
            URL.revokeObjectURL(url);
        }
        
        /**
         * Очистка таблицы и сброс состояния
         */
        function clearTable() {
            currentData = [];
            fileName = "";
            fileInfo.textContent = "Файл не выбран";
            fileInput.value = "";
            tableBody.innerHTML = `<tr><td colspan="5" style="text-align: center; color: #a0aec0;">Загрузите Excel-файл для начала работы</td></tr>`;
            statsDiv.style.display = 'none';
            processBtn.disabled = true;
            downloadBtn.disabled = true;
        }
        
        // Обработчики событий
        uploadArea.addEventListener('click', () => fileInput.click());
        
        uploadArea.addEventListener('dragover', (e) => {
            e.preventDefault();
            uploadArea.classList.add('drag-over');
        });
        
        uploadArea.addEventListener('dragleave', () => {
            uploadArea.classList.remove('drag-over');
        });
        
        uploadArea.addEventListener('drop', (e) => {
            e.preventDefault();
            uploadArea.classList.remove('drag-over');
            const file = e.dataTransfer.files[0];
            if (file && (file.name.endsWith('.xlsx') || file.name.endsWith('.xls'))) {
                handleFile(file);
            } else {
                alert('Пожалуйста, загрузите файл Excel (.xlsx или .xls)');
            }
        });
        
        fileInput.addEventListener('change', (e) => {
            if (e.target.files && e.target.files[0]) {
                handleFile(e.target.files[0]);
            }
        });
        
        processBtn.addEventListener('click', processData);
        downloadBtn.addEventListener('click', downloadExcel);
        clearBtn.addEventListener('click', clearTable);
   