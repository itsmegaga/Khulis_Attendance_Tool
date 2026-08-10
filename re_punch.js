document.addEventListener('DOMContentLoaded', () => {
    // 语言控制逻辑
    let currentLang = localStorage.getItem('lang') || 'zh';
    const langZhBtn = document.getElementById('langZhBtn');
    const langEnBtn = document.getElementById('langEnBtn');

    if (langZhBtn && langEnBtn) {
        langZhBtn.addEventListener('click', () => setLanguage('zh'));
        langEnBtn.addEventListener('click', () => setLanguage('en'));
        setLanguage(currentLang);
    }

    function setLanguage(lang) {
        currentLang = lang;
        localStorage.setItem('lang', lang);
        
        if (lang === 'zh') {
            langZhBtn.classList.add('active');
            langEnBtn.classList.remove('active');
        } else {
            langEnBtn.classList.add('active');
            langZhBtn.classList.remove('active');
        }
        
        document.querySelectorAll('.lang-text').forEach(el => {
            const zhText = el.getAttribute('data-zh');
            const enText = el.getAttribute('data-en');
            const text = lang === 'zh' ? zhText : enText;
            if (text) {
                el.innerHTML = text;
            }
        });
        
        const titleEl = document.querySelector('title.lang-text');
        if (titleEl) {
            const titleText = lang === 'zh' ? titleEl.getAttribute('data-zh') : titleEl.getAttribute('data-en');
            if (titleText) {
                document.title = titleText;
            }
        }
        
        // 动态更新前端非 lang-text 按钮在不同语言下的占位
        updateDynamicTexts();
    }

    function updateDynamicTexts() {
        const generateBtn = document.getElementById('generateBtn');
        const downloadResultBtn = document.getElementById('downloadResultBtn');
        if (generateBtn) {
            const zhVal = generateBtn.getAttribute('data-zh');
            const enVal = generateBtn.getAttribute('data-en');
            generateBtn.innerHTML = currentLang === 'zh' ? zhVal : enVal;
        }
        if (downloadResultBtn) {
            const zhVal = downloadResultBtn.getAttribute('data-zh');
            const enVal = downloadResultBtn.getAttribute('data-en');
            downloadResultBtn.innerHTML = currentLang === 'zh' ? zhVal : enVal;
        }
    }

    // 元素获取
    const dropZoneFile = document.getElementById('dropZoneFile');
    const fileInput = document.getElementById('fileInput');
    const fileNamePreview = document.getElementById('fileNamePreview');

    const generateBtn = document.getElementById('generateBtn');
    const progressContainer = document.getElementById('progressContainer');
    const progressBarFill = document.getElementById('progressBarFill');
    const progressStatus = document.getElementById('progressStatus');

    const consoleBox = document.getElementById('consoleBox');
    const consoleContent = document.getElementById('consoleContent');
    const consoleToggle = document.getElementById('consoleToggle');

    const resultArea = document.getElementById('resultArea');
    const downloadResultBtn = document.getElementById('downloadResultBtn');
    const errorBanner = document.getElementById('errorBanner');
    const errorMsg = document.getElementById('errorMsg');

    let selectedFile = null;

    // 初始化默认月份为当前月
    const dateSelect = document.getElementById('dateSelect');
    if (dateSelect) {
        const now = new Date();
        const yyyy = now.getFullYear();
        const mm = String(now.getMonth() + 1).padStart(2, '0');
        dateSelect.value = `${yyyy}-${mm}`;
    }

    let resultFileBase64 = null;
    let resultFilename = 'Attendance_Correction_Application_Form.xlsx';

    // 1. 上传大表处理
    dropZoneFile.addEventListener('click', () => fileInput.click());
    fileInput.addEventListener('change', (e) => {
        if (e.target.files.length > 0) {
            handleFile(e.target.files[0]);
        }
    });
    setupDragDrop(dropZoneFile, handleFile);

    function handleFile(file) {
        const ext = file.name.split('.').pop().toLowerCase();
        if (ext !== 'xlsx' && ext !== 'xls') {
            const msg = currentLang === 'zh' ? '考勤大表必须是 .xlsx 或 .xls 格式！' : 'Attendance master file must be in .xlsx or .xls format!';
            alert(msg);
            return;
        }
        selectedFile = file;
        fileNamePreview.textContent = `📄 ${file.name} (${formatBytes(file.size)})`;
        generateBtn.disabled = false;
    }

    function setupDragDrop(zone, fileHandler) {
        zone.addEventListener('dragover', (e) => {
            e.preventDefault();
            zone.classList.add('dragover');
        });
        zone.addEventListener('dragleave', () => {
            zone.classList.remove('dragover');
        });
        zone.addEventListener('drop', (e) => {
            e.preventDefault();
            zone.classList.remove('dragover');
            if (e.dataTransfer.files.length > 0) {
                fileHandler(e.dataTransfer.files[0]);
            }
        });
    }

    // 3. 折叠日志框控制
    const consoleHeaderToggle = document.getElementById('consoleHeaderToggle');
    const consoleClearBtn = document.getElementById('consoleClearBtn');
    const consoleLogCount = document.getElementById('consoleLogCount');
    let logLinesCount = 0;

    if (consoleHeaderToggle) {
        consoleHeaderToggle.addEventListener('click', (e) => {
            if (e.target === consoleClearBtn || consoleClearBtn.contains(e.target)) return;
            const isOpen = consoleBox.classList.contains('is-open');
            if (isOpen) {
                consoleBox.classList.remove('is-open');
                consoleContent.style.display = 'none';
            } else {
                consoleBox.classList.add('is-open');
                consoleContent.style.display = 'block';
                consoleContent.scrollTop = consoleContent.scrollHeight;
            }
        });
    }

    if (consoleClearBtn) {
        consoleClearBtn.addEventListener('click', (e) => {
            e.stopPropagation();
            consoleContent.innerHTML = '';
            logLinesCount = 0;
            if (consoleLogCount) consoleLogCount.textContent = '0 条';
        });
    }

    function appendLog(text) {
        consoleBox.style.display = 'block';
        const line = document.createElement('div');
        line.className = 'console-line';
        line.textContent = `[${new Date().toLocaleTimeString()}] ${text}`;
        consoleContent.appendChild(line);
        logLinesCount++;
        if (consoleLogCount) {
            consoleLogCount.textContent = currentLang === 'zh' ? `${logLinesCount} 条` : `${logLinesCount} logs`;
        }
        if (consoleBox.classList.contains('is-open')) {
            consoleContent.scrollTop = consoleContent.scrollHeight;
        }
    }

    function formatBytes(bytes) {
        if (bytes === 0) return '0 Bytes';
        const k = 1024;
        const sizes = ['Bytes', 'KB', 'MB'];
        const i = Math.floor(Math.log(bytes) / Math.log(k));
        return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
    }

    // 弹窗元素获取
    const templateModal = document.getElementById('templateModal');
    const selectIndividualBtn = document.getElementById('selectIndividualBtn');
    const selectTeamBtn = document.getElementById('selectTeamBtn');
    const closeModalBtn = document.getElementById('closeModalBtn');

    // 4. 开始比对并自动生成补卡表 (拦截生成按钮并弹窗)
    generateBtn.addEventListener('click', () => {
        if (!selectedFile) return;
        templateModal.style.display = 'flex';
    });

    closeModalBtn.addEventListener('click', () => {
        templateModal.style.display = 'none';
    });

    selectIndividualBtn.addEventListener('click', () => {
        templateModal.style.display = 'none';
        triggerGenerate('individual');
    });

    selectTeamBtn.addEventListener('click', () => {
        templateModal.style.display = 'none';
        triggerGenerate('team');
    });

    async function triggerGenerate(templateType) {
        // 重置 UI
        errorBanner.style.display = 'none';
        resultArea.style.display = 'none';
        consoleContent.innerHTML = '';
        consoleBox.classList.remove('is-open');
        consoleContent.style.display = 'none';
        logLinesCount = 0;
        if (consoleLogCount) consoleLogCount.textContent = '0 条';
        progressContainer.style.display = 'block';
        generateBtn.disabled = true;

        try {
            progressBarFill.style.width = '30%';
            progressStatus.textContent = currentLang === 'zh' ? '正在读取大表文件...' : 'Reading master file...';
            appendLog(currentLang === 'zh' ? '🚀 准备开始核对。正在封装考勤记录大表数据...' : '🚀 Preparing to verify. Packaging attendance master file data...');

            const formData = new FormData();
            formData.append('file', selectedFile);
            formData.append('template_type', templateType);

            if (dateSelect && dateSelect.value) {
                const parts = dateSelect.value.split('-');
                if (parts.length === 2) {
                    formData.append('year', parts[0]);
                    formData.append('month', parts[1]);
                    appendLog(currentLang === 'zh' ? `📅 考勤核查基准年份确认为: ${parts[0]} 年，月份确认为: ${parts[1]} 月` : `📅 Payroll baseline confirmed: Year ${parts[0]}, Month ${parts[1]}`);
                }
            }

            progressBarFill.style.width = '60%';
            progressStatus.textContent = currentLang === 'zh' ? '正在提交至后端单文件比对引擎...' : 'Submitting to backend engine...';
            appendLog(currentLang === 'zh' ? '📤 正在将文件提交给后端处理中心，自动定位内部双 Sheet 并进行匹配比对...' : '📤 Submitting file to backend server for automated dual-sheet cross-matching...');

            const response = await fetch('/api/generate_re_punch', {
                method: 'POST',
                body: formData
            });

            progressBarFill.style.width = '80%';
            progressStatus.textContent = currentLang === 'zh' ? '正在生成补卡申请表并克隆表格线样式...' : 'Generating missed punch forms and copying formats...';

            const rawText = await response.text();
            let data;
            try {
                data = JSON.parse(rawText);
            } catch (pErr) {
                console.error("Non-JSON response:", rawText);
                if (response.status === 403 || rawText.includes("Forbidden")) {
                    throw new Error("服务器访问受限 (403 Forbidden)。请检查网络代理或刷新页面后重试。");
                } else if (response.status === 504 || rawText.includes("TIMEOUT")) {
                    throw new Error("处理超时 (504)。文件数据量较大，请重试。");
                } else {
                    throw new Error(`服务器返回异常 (HTTP ${response.status})：${rawText.slice(0, 120)}`);
                }
            }

            if (data.log && Array.isArray(data.log)) {
                data.log.forEach(l => appendLog(l));
            }

            if (!response.ok || !data.success) {
                const failMsg = currentLang === 'zh' ? '补卡申请表自动生成失败！' : 'Missed punch form generation failed!';
                throw new Error(data.error || failMsg);
            }

            const unmatchedBanner = document.getElementById('unmatchedBanner');
            const unmatchedNames = document.getElementById('unmatchedNames');
            if (data.unmatched && data.unmatched.length > 0) {
                const namesStr = data.unmatched.map(emp => `${emp.name} (ID: ${emp.deli_id})`).join(currentLang === 'zh' ? '、' : ', ');
                unmatchedNames.textContent = namesStr;
                unmatchedBanner.style.display = 'block';
                appendLog(currentLang === 'zh' ? `⚠️ 发现 ${data.unmatched.length} 名出勤员工在刷卡汇总表中无打卡档案，已自动拦截补卡生成：${namesStr}` : `⚠️ Detected ${data.unmatched.length} active employees without punch profiles in the summary sheet, skipped: ${namesStr}`);
            } else {
                unmatchedBanner.style.display = 'none';
            }

            progressBarFill.style.width = '100%';
            progressStatus.textContent = currentLang === 'zh' ? '🎉 补卡申请表导出就绪！' : '🎉 Missed punch form ready for download!';
            appendLog(currentLang === 'zh' ? '✨ 智能反推与 Excel 排版完成，文件已生成！' : '✨ Smart tracing and Excel formatting complete. File generated!');

            resultFileBase64 = data.file_data || data.file_base64 || data.data;
            if (data.filename) {
                resultFilename = data.filename;
            } else {
                resultFilename = templateType === 'individual' 
                    ? 'Khulis_Project_Individual_Attendance_Re_Punch_Forms.xlsx'
                    : 'Khulis_Project_Attendance_Re_Punch_Correction_Form.xlsx';
            }

            resultArea.style.display = 'block';
            setTimeout(() => {
                progressContainer.style.display = 'none';
            }, 800);

        } catch (err) {
            console.error(err);
            progressContainer.style.display = 'none';
            errorBanner.style.display = 'flex';
            errorMsg.textContent = err.message || (currentLang === 'zh' ? '生成补卡申请表时发生异常，请检查文件格式。' : 'An error occurred during missed punch generation. Please check file format.');
            appendLog(currentLang === 'zh' ? `❌ 错误：${err.message}` : `❌ Error: ${err.message}`);
        } finally {
            generateBtn.disabled = false;
        }
    }

    // 5. 点击下载
    downloadResultBtn.addEventListener('click', () => {
        if (!resultFileBase64) {
            alert(currentLang === 'zh' ? '暂无可下载的文件数据，请重新生成。' : 'No file data available, please re-generate.');
            return;
        }
        try {
            const byteCharacters = atob(resultFileBase64);
            const byteNumbers = new Array(byteCharacters.length);
            for (let i = 0; i < byteCharacters.length; i++) {
                byteNumbers[i] = byteCharacters.charCodeAt(i);
            }
            const byteArray = new Uint8Array(byteNumbers);
            const isXls = resultFilename.toLowerCase().endsWith('.xls');
            const mimeType = isXls ? 'application/vnd.ms-excel' : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
            const blob = new Blob([byteArray], { type: mimeType });
            const url = URL.createObjectURL(blob);
            const link = document.createElement('a');
            link.href = url;
            link.download = resultFilename;
            document.body.appendChild(link);
            link.click();
            document.body.removeChild(link);
            setTimeout(() => URL.revokeObjectURL(url), 1000);
        } catch (e) {
            console.error('Blob download fallback:', e);
            const link = document.createElement('a');
            link.href = `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${resultFileBase64}`;
            link.download = resultFilename;
            document.body.appendChild(link);
            link.click();
            document.body.removeChild(link);
        }
    });

    // ==========================================
    // 功能二：补卡数据回写与数据源合并交互逻辑
    // ==========================================
    let mergeFile = null;
    let mergeResultBase64 = null;
    let mergeResultFilename = '';

    const dropZoneMergeFile = document.getElementById('dropZoneMergeFile');
    const mergeFileInput = document.getElementById('mergeFileInput');
    const mergeFileNamePreview = document.getElementById('mergeFileNamePreview');
    const mergeActionBtn = document.getElementById('mergeActionBtn');
    const mergeProgressContainer = document.getElementById('mergeProgressContainer');
    const mergeProgressFill = document.getElementById('mergeProgressFill');
    const mergeProgressText = document.getElementById('mergeProgressText');
    const mergeLogConsole = document.getElementById('mergeLogConsole');
    const mergeLogContent = document.getElementById('mergeLogContent');
    const clearMergeLogBtn = document.getElementById('clearMergeLogBtn');
    const mergeDownloadCard = document.getElementById('mergeDownloadCard');
    const mergeDownloadFileName = document.getElementById('mergeDownloadFileName');
    const mergeDownloadBtn = document.getElementById('mergeDownloadBtn');

    if (dropZoneMergeFile && mergeFileInput) {
        dropZoneMergeFile.addEventListener('click', () => mergeFileInput.click());
        dropZoneMergeFile.addEventListener('dragover', (e) => {
            e.preventDefault();
            dropZoneMergeFile.classList.add('dragover');
        });
        dropZoneMergeFile.addEventListener('dragleave', () => {
            dropZoneMergeFile.classList.remove('dragover');
        });
        dropZoneMergeFile.addEventListener('drop', (e) => {
            e.preventDefault();
            dropZoneMergeFile.classList.remove('dragover');
            if (e.dataTransfer.files.length > 0) {
                handleMergeFileSelect(e.dataTransfer.files[0]);
            }
        });
        mergeFileInput.addEventListener('change', (e) => {
            if (e.target.files.length > 0) {
                handleMergeFileSelect(e.target.files[0]);
            }
        });
    }

    function handleMergeFileSelect(file) {
        if (!file.name.match(/\.(xlsx|xls)$/i)) {
            alert(currentLang === 'zh' ? '请上传 .xls 或 .xlsx 格式的考勤大表！' : 'Please upload a .xls or .xlsx master file!');
            return;
        }
        mergeFile = file;
        mergeFileNamePreview.textContent = `📄 ${file.name} (${(file.size / 1024).toFixed(1)} KB)`;
        dropZoneMergeFile.style.borderColor = 'var(--primary)';
        dropZoneMergeFile.style.background = 'var(--accent-light)';
    }

    const mergeLogHeaderToggle = document.getElementById('mergeLogHeaderToggle');
    const mergeLogCount = document.getElementById('mergeLogCount');
    let mergeLogLinesCount = 0;

    if (mergeLogHeaderToggle) {
        mergeLogHeaderToggle.addEventListener('click', (e) => {
            if (e.target === clearMergeLogBtn || clearMergeLogBtn.contains(e.target)) return;
            const isOpen = mergeLogConsole.classList.contains('is-open');
            if (isOpen) {
                mergeLogConsole.classList.remove('is-open');
                mergeLogContent.style.display = 'none';
            } else {
                mergeLogConsole.classList.add('is-open');
                mergeLogContent.style.display = 'block';
                mergeLogContent.scrollTop = mergeLogContent.scrollHeight;
            }
        });
    }

    function appendMergeLog(msg) {
        if (!mergeLogContent) return;
        mergeLogConsole.style.display = 'block';
        const line = document.createElement('div');
        line.className = 'log-line';
        line.textContent = msg;
        mergeLogContent.appendChild(line);
        mergeLogLinesCount++;
        if (mergeLogCount) {
            mergeLogCount.textContent = currentLang === 'zh' ? `${mergeLogLinesCount} 条` : `${mergeLogLinesCount} logs`;
        }
        if (mergeLogConsole.classList.contains('is-open')) {
            mergeLogContent.scrollTop = mergeLogContent.scrollHeight;
        }
    }

    if (clearMergeLogBtn) {
        clearMergeLogBtn.addEventListener('click', (e) => {
            e.stopPropagation();
            if (mergeLogContent) mergeLogContent.innerHTML = '';
            mergeLogLinesCount = 0;
            if (mergeLogCount) mergeLogCount.textContent = '0 条';
        });
    }

    if (mergeActionBtn) {
        mergeActionBtn.addEventListener('click', async () => {
            if (!mergeFile) {
                alert(currentLang === 'zh' ? '请先上传包含补卡申请表（Sheet 5）的考勤大表！' : 'Please upload master attendance file with correction form first!');
                return;
            }

            mergeActionBtn.disabled = true;
            mergeProgressContainer.style.display = 'block';
            mergeProgressFill.style.width = '0%';
            mergeProgressText.textContent = currentLang === 'zh' ? '正在连接回写合并引擎...' : 'Connecting to merge engine...';
            mergeLogConsole.style.display = 'block';
            mergeLogConsole.classList.remove('is-open');
            mergeLogContent.style.display = 'none';
            mergeLogContent.innerHTML = '';
            mergeLogLinesCount = 0;
            if (mergeLogCount) mergeLogCount.textContent = '0 条';
            mergeDownloadCard.style.display = 'none';

            let progress = 0;
            const progressInterval = setInterval(() => {
                if (progress < 85) {
                    progress += 15;
                    mergeProgressFill.style.width = `${progress}%`;
                }
            }, 200);

            try {
                const formData = new FormData();
                formData.append('file', mergeFile);

                appendMergeLog(currentLang === 'zh' ? `🚀 上传文件【${mergeFile.name}】并开始回写合并...` : `🚀 Uploading ${mergeFile.name} and starting merge...`);
                
                const response = await fetch('/api/merge_re_punch', {
                    method: 'POST',
                    body: formData
                });

                clearInterval(progressInterval);
                
                const rawText = await response.text();
                let data;
                try {
                    data = JSON.parse(rawText);
                } catch (pErr) {
                    console.error("Non-JSON merge response:", rawText);
                    if (response.status === 403 || rawText.includes("Forbidden")) {
                        throw new Error("服务器访问受限 (403 Forbidden)。请检查网络代理或刷新页面重试。");
                    } else if (response.status === 504 || rawText.includes("TIMEOUT")) {
                        throw new Error("服务响应超时 (504)。文件较大，请稍后重试。");
                    } else {
                        throw new Error(`服务器返回异常 (HTTP ${response.status})：${rawText.slice(0, 150)}`);
                    }
                }

                if (data.log && Array.isArray(data.log)) {
                    data.log.forEach(item => appendMergeLog(item));
                }

                if (!response.ok || !data.success) {
                    throw new Error(data.error || '回写合并处理异常');
                }

                mergeProgressFill.style.width = '100%';
                mergeProgressText.textContent = currentLang === 'zh' ? '✨ 回写合并圆满成功！' : '✨ Merge completed successfully!';

                mergeResultBase64 = data.file_data || data.file_base64;
                mergeResultFilename = data.filename || `${mergeFile.name.replace(/\.[^/.]+$/, '')} (已合并补卡数据).xls`;

                if (mergeDownloadFileName) {
                    mergeDownloadFileName.textContent = mergeResultFilename;
                }
                mergeDownloadCard.style.display = 'flex';

                setTimeout(() => {
                    mergeProgressContainer.style.display = 'none';
                }, 800);

            } catch (err) {
                console.error(err);
                clearInterval(progressInterval);
                mergeProgressContainer.style.display = 'none';
                alert(currentLang === 'zh' ? `⚠️ 回写合并提示:\n\n${err.message}` : `Merge failed: ${err.message}`);
                appendMergeLog(currentLang === 'zh' ? `❌ 提示：${err.message}` : `❌ Error: ${err.message}`);
            } finally {
                mergeActionBtn.disabled = false;
            }
        });
    }

    if (mergeDownloadBtn) {
        mergeDownloadBtn.addEventListener('click', (e) => {
            e.preventDefault();
            if (!mergeResultBase64) {
                alert(currentLang === 'zh' ? '暂无可下载的已合并文件数据。' : 'No merged file data available.');
                return;
            }
            try {
                const byteCharacters = atob(mergeResultBase64);
                const byteNumbers = new Array(byteCharacters.length);
                for (let i = 0; i < byteCharacters.length; i++) {
                    byteNumbers[i] = byteCharacters.charCodeAt(i);
                }
                const byteArray = new Uint8Array(byteNumbers);
                const isXls = mergeResultFilename.toLowerCase().endsWith('.xls');
                const mimeType = isXls ? 'application/vnd.ms-excel' : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
                const blob = new Blob([byteArray], { type: mimeType });
                const url = URL.createObjectURL(blob);
                const link = document.createElement('a');
                link.href = url;
                link.download = mergeResultFilename;
                document.body.appendChild(link);
                link.click();
                document.body.removeChild(link);
                setTimeout(() => URL.revokeObjectURL(url), 1000);
            } catch (e) {
                console.error('Merge download fallback:', e);
                const link = document.createElement('a');
                link.href = `data:application/vnd.ms-excel;base64,${mergeResultBase64}`;
                link.download = mergeResultFilename;
                document.body.appendChild(link);
                link.click();
                document.body.removeChild(link);
            }
        });
    }
});

// 全局 Tab 切换函数
window.switchFeatureTab = function(tabName) {
    const tabGenBtn = document.getElementById('tabGenBtn');
    const tabMergeBtn = document.getElementById('tabMergeBtn');
    const panelGenerate = document.getElementById('panelGenerate');
    const panelMerge = document.getElementById('panelMerge');

    if (tabName === 'generate') {
        if (tabGenBtn) tabGenBtn.classList.add('active');
        if (tabMergeBtn) tabMergeBtn.classList.remove('active');
        if (panelGenerate) {
            panelGenerate.style.display = 'grid';
            panelGenerate.classList.add('active');
        }
        if (panelMerge) {
            panelMerge.style.display = 'none';
            panelMerge.classList.remove('active');
        }
    } else {
        if (tabMergeBtn) tabMergeBtn.classList.add('active');
        if (tabGenBtn) tabGenBtn.classList.remove('active');
        if (panelMerge) {
            panelMerge.style.display = 'grid';
            panelMerge.classList.add('active');
        }
        if (panelGenerate) {
            panelGenerate.style.display = 'none';
            panelGenerate.classList.remove('active');
        }
    }
};
