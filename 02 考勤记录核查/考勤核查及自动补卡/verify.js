document.addEventListener('DOMContentLoaded', () => {
    // 元素获取
    const dropZoneDept = document.getElementById('dropZoneDept');
    const fileDept = document.getElementById('fileDept');
    const deptFileName = document.getElementById('deptFileName');

    const dropZoneSummary = document.getElementById('dropZoneSummary');
    const fileSummary = document.getElementById('fileSummary');
    const summaryFileName = document.getElementById('summaryFileName');

    const verifyBtn = document.getElementById('verifyBtn');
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

    let selectedDeptFile = null;
    let selectedSummaryFile = null;
    let resultFileBase64 = null;
    let resultFilename = '部门考勤核对汇总表.xls';

    // 1. 部门名单上传处理
    dropZoneDept.addEventListener('click', () => fileDept.click());
    fileDept.addEventListener('change', (e) => {
        if (e.target.files.length > 0) {
            handleDeptFile(e.target.files[0]);
        }
    });
    setupDragDrop(dropZoneDept, handleDeptFile);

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

    function handleDeptFile(file) {
        const ext = file.name.split('.').pop().toLowerCase();
        if (ext !== 'xlsx' && ext !== 'xls') {
            alert('部门名单必须是 .xlsx 或 .xls 格式！');
            return;
        }
        selectedDeptFile = file;
        deptFileName.textContent = `📄 ${file.name} (${formatBytes(file.size)})`;
        checkEnableButton();
    }

    function handleSummaryFile(file) {
        const ext = file.name.split('.').pop().toLowerCase();
        if (ext !== 'xls') {
            alert('考勤记录汇总表必须是 .xls 格式！');
            return;
        }
        selectedSummaryFile = file;
        summaryFileName.textContent = `📄 ${file.name} (${formatBytes(file.size)})`;
        checkEnableButton();
    }

    function checkEnableButton() {
        if (selectedDeptFile && selectedSummaryFile) {
            verifyBtn.disabled = false;
        } else {
            verifyBtn.disabled = true;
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

    // 4. 开始核对合并
    verifyBtn.addEventListener('click', async () => {
        if (!selectedDeptFile || !selectedSummaryFile) return;

        // 重置 UI
        errorBanner.style.display = 'none';
        resultArea.style.display = 'none';
        consoleContent.innerHTML = '';
        progressContainer.style.display = 'block';
        verifyBtn.disabled = true;

        try {
            progressBarFill.style.width = '20%';
            progressStatus.textContent = '正在读取上传文件...';
            appendLog('🚀 准备开始核对。正在封装部门名单与汇总表数据...');

            const formData = new FormData();
            formData.append('dept_file', selectedDeptFile);
            formData.append('summary_file', selectedSummaryFile);

            progressBarFill.style.width = '50%';
            progressStatus.textContent = '正在提交至云端进行匹配与高保真汇总...';
            appendLog('📤 正在将文件提交给后端处理引擎...');

            const response = await fetch('/api/verify_department', {
                method: 'POST',
                body: formData
            });

            progressBarFill.style.width = '80%';
            progressStatus.textContent = '正在打包并传输汇总表...';

            let data;
            try {
                data = await response.json();
            } catch (jsonErr) {
                throw new Error(`服务器响应异常 (HTTP ${response.status})，Vercel 云端引擎正在重载部署，请稍后刷新重试。`);
            }
            if (!response.ok || !data.success) {
                throw new Error(data.error || '部门考勤核对汇总处理失败！');
            }

            // 输出日志
            if (data.log) {
                data.log.forEach(l => appendLog(l));
            }

            resultFileBase64 = data.file_data;
            resultFilename = data.filename || '部门考勤核对汇总表.xls';
            if (downloadResultBtn) {
                downloadResultBtn.innerHTML = `<span class="btn-icon">💾</span> 立即下载 ${resultFilename}`;
            }

            progressBarFill.style.width = '100%';
            progressStatus.textContent = '核对处理完成！';
            appendLog(`🎉 部门考勤表筛选打包完成 [${resultFilename}]，准备提供下载。`);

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
        const mimeType = resultFilename.endsWith('.zip') ? 'application/zip' : 'application/vnd.ms-excel';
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
