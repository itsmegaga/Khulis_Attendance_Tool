document.addEventListener('DOMContentLoaded', () => {
    // 元素获取
    const dropZoneHours = document.getElementById('dropZoneHours');
    const fileHours = document.getElementById('fileHours');
    const hoursFileName = document.getElementById('hoursFileName');

    const dropZoneSummary = document.getElementById('dropZoneSummary');
    const fileSummary = document.getElementById('fileSummary');
    const summaryFileName = document.getElementById('summaryFileName');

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

    let selectedHoursFile = null;
    let selectedSummaryFile = null;
    let resultFileBase64 = null;
    let resultFilename = 'Attendance_Correction_Application_Form.xlsx';

    // 1. 实际工作时间表上传处理
    dropZoneHours.addEventListener('click', () => fileHours.click());
    fileHours.addEventListener('change', (e) => {
        if (e.target.files.length > 0) {
            handleHoursFile(e.target.files[0]);
        }
    });
    setupDragDrop(dropZoneHours, handleHoursFile);

    // 2. 考勤汇总表上传处理
    dropZoneSummary.addEventListener('click', () => fileSummary.click());
    fileSummary.addEventListener('change', (e) => {
        if (e.target.files.length > 0) {
            handleSummaryFile(e.target.files[0]);
        }
    });
    setupDragDrop(dropZoneSummary, handleSummaryFile);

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

    function handleHoursFile(file) {
        const ext = file.name.split('.').pop().toLowerCase();
        if (ext !== 'xlsx' && ext !== 'xls') {
            alert('实际工作时间表必须是 .xlsx 或 .xls 格式！');
            return;
        }
        selectedHoursFile = file;
        hoursFileName.textContent = `📄 ${file.name} (${formatBytes(file.size)})`;
        checkEnableButton();
    }

    function handleSummaryFile(file) {
        const ext = file.name.split('.').pop().toLowerCase();
        if (ext !== 'xls') {
            alert('考勤记录汇总大表必须是 .xls 格式！');
            return;
        }
        selectedSummaryFile = file;
        summaryFileName.textContent = `📄 ${file.name} (${formatBytes(file.size)})`;
        checkEnableButton();
    }

    function checkEnableButton() {
        if (selectedHoursFile && selectedSummaryFile) {
            generateBtn.disabled = false;
        } else {
            generateBtn.disabled = true;
        }
    }

    // 3. 折叠日志框
    consoleToggle.addEventListener('click', () => {
        if (consoleContent.style.display === 'none') {
            consoleContent.style.display = 'block';
            consoleToggle.textContent = '折叠';
        } else {
            consoleContent.style.display = 'none';
            consoleToggle.textContent = '展开';
        }
    });

    function appendLog(text) {
        consoleBox.style.display = 'block';
        const line = document.createElement('div');
        line.className = 'console-line';
        line.textContent = `[${new Date().toLocaleTimeString()}] ${text}`;
        consoleContent.appendChild(line);
        consoleContent.scrollTop = consoleContent.scrollHeight;
    }

    function formatBytes(bytes) {
        if (bytes === 0) return '0 Bytes';
        const k = 1024;
        const sizes = ['Bytes', 'KB', 'MB'];
        const i = Math.floor(Math.log(bytes) / Math.log(k));
        return parseFloat((bytes / Math.pow(k, i)).toFixed(2)) + ' ' + sizes[i];
    }

    // 4. 开始比对并自动生成
    generateBtn.addEventListener('click', async () => {
        if (!selectedHoursFile || !selectedSummaryFile) return;

        // 重置 UI
        errorBanner.style.display = 'none';
        resultArea.style.display = 'none';
        consoleContent.innerHTML = '';
        progressContainer.style.display = 'block';
        generateBtn.disabled = true;

        try {
            progressBarFill.style.width = '20%';
            progressStatus.textContent = '正在读取上传文件...';
            appendLog('🚀 准备开始核对。正在打包实际工时表与原始打卡大表数据...');

            const formData = new FormData();
            formData.append('hours_file', selectedHoursFile);
            formData.append('summary_file', selectedSummaryFile);

            progressBarFill.style.width = '50%';
            progressStatus.textContent = '正在提交至后端比对推测引擎...';
            appendLog('📤 正在将文件提交给后端处理中心，进行逐日打卡匹配反推...');

            const response = await fetch('/api/generate_re_punch', {
                method: 'POST',
                body: formData
            });

            progressBarFill.style.width = '80%';
            progressStatus.textContent = '正在生成并格式化补卡申请表...';

            const data = await response.json();
            if (!response.ok || !data.success) {
                throw new Error(data.error || '补卡申请表自动生成失败！');
            }

            // 输出日志
            if (data.log) {
                data.log.forEach(l => appendLog(l));
            }

            resultFileBase64 = data.file_data;
            resultFilename = data.filename || 'Khulis_Project_Attendance_Correction_Application_Form.xlsx';

            progressBarFill.style.width = '100%';
            progressStatus.textContent = '自动生成处理完成！';
            appendLog('🎉 补卡申请表自动排版并生成完毕，已准备就绪。');

            resultArea.style.display = 'block';

        } catch (err) {
            progressBarFill.style.width = '0%';
            progressStatus.textContent = '处理出错';
            errorBanner.style.display = 'flex';
            errorMsg.textContent = err.message;
            appendLog(`❌ 错误：${err.message}`);
        } finally {
            checkEnableButton();
        }
    });

    // 5. 点击下载
    downloadResultBtn.addEventListener('click', () => {
        if (!resultFileBase64) return;

        appendLog('💾 正在为您触发浏览器下载...');
        const byteCharacters = atob(resultFileBase64);
        const byteNumbers = new Array(byteCharacters.length);
        for (let i = 0; i < byteCharacters.length; i++) {
            byteNumbers[i] = byteCharacters.charCodeAt(i);
        }
        const byteArray = new Uint8Array(byteNumbers);
        const mimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
        const blob = new Blob([byteArray], { type: mimeType });

        const link = document.createElement('a');
        link.href = URL.createObjectURL(blob);
        link.download = resultFilename;
        document.body.appendChild(link);
        link.click();
        document.body.removeChild(link);
        appendLog('✅ 下载已成功启动！');
    });
});
