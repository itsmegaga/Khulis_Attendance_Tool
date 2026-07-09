document.addEventListener('DOMContentLoaded', () => {
    // 页面元素获取
    const dropZone = document.getElementById('dropZone');
    const fileInput = document.getElementById('fileInput');
    const fileNamePreview = document.getElementById('fileNamePreview');
    const generateBtn = document.getElementById('generateBtn');
    
    const step2 = document.getElementById('step2');
    const step3 = document.getElementById('step3');
    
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
    
    // 全局变量暂存生成结果
    let selectedFile = null;
    let generatedBlob = null;
    let generatedFilename = '员工刷卡记录表.xls';
    
    // Step 2 & 3 状态流控制
    function activateStep(stepEl) {
        stepEl.classList.add('active');
    }
    
    function resetStep3State() {
        resultArea.style.display = 'none';
        errorBanner.style.display = 'none';
        progressContainer.style.display = 'none';
        progressBarFill.style.width = '0%';
    }

    // 格式检查与状态转移
    function handleFileSelected(file) {
        if (!file) return;
        
        if (!file.name.toLowerCase().endsWith('.xls')) {
            showError('文件格式不正确！必须是旧版 Excel 97-2003 工作簿 (.xls) 格式。如果是 .xlsx，请另存为后重新上传。');
            selectedFile = null;
            fileNamePreview.textContent = '';
            generateBtn.disabled = true;
            return;
        }
        
        selectedFile = file;
        fileNamePreview.textContent = `📄 已选中: ${file.name} (${(file.size / 1024).toFixed(1)} KB)`;
        hideError();
        resetStep3State();
        
        // 步骤流激活
        activateStep(step2);
        activateStep(step3);
        generateBtn.disabled = false;
        
        // 自动平滑滚动到生成按钮区域
        generateBtn.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    }

    // ==========================================
    // 1. 上传与拖拽文件逻辑
    // ==========================================
    dropZone.addEventListener('click', () => {
        fileInput.click();
    });
    
    fileInput.addEventListener('change', (e) => {
        handleFileSelected(e.target.files[0]);
    });
    
    // 拖拽高亮
    ['dragenter', 'dragover'].forEach(eventName => {
        dropZone.addEventListener(eventName, (e) => {
            e.preventDefault();
            e.stopPropagation();
            dropZone.classList.add('dragover');
        }, false);
    });
    
    ['dragleave'].forEach(eventName => {
        dropZone.addEventListener(eventName, (e) => {
            e.preventDefault();
            e.stopPropagation();
            dropZone.classList.remove('dragover');
        }, false);
    });
    
    dropZone.addEventListener('drop', (e) => {
        e.preventDefault();
        e.stopPropagation();
        dropZone.classList.remove('dragover');
        
        const dt = e.dataTransfer;
        if (dt && dt.files && dt.files.length > 0) {
            handleFileSelected(dt.files[0]);
        }
    });

    // ==========================================
    // 2. 报错控制
    // ==========================================
    function showError(message) {
        errorMsg.textContent = message;
        errorBanner.style.display = 'flex';
        resultArea.style.display = 'none';
        
        // 打印错误到终端
        appendLog(`[ERROR] ${message}`, 'color: #ef4444;');
    }
    
    function hideError() {
        errorBanner.style.display = 'none';
    }

    // ==========================================
    // 3. 终端日志输出逻辑 (酷炫打字动效)
    // ==========================================
    function appendLog(text, style = '') {
        const logLine = document.createElement('div');
        logLine.textContent = text;
        if (style) {
            logLine.setAttribute('style', style);
        }
        consoleContent.appendChild(logLine);
        // 自动滚动到底部
        consoleContent.scrollTop = consoleContent.scrollHeight;
    }
    
    function clearLogs() {
        consoleContent.innerHTML = '';
    }
    
    // 日志展开/折叠
    consoleToggle.addEventListener('click', () => {
        if (consoleContent.style.display === 'none') {
            consoleContent.style.display = 'flex';
            consoleToggle.textContent = '折叠';
        } else {
            consoleContent.style.display = 'none';
            consoleToggle.textContent = '展开';
        }
    });

    // ==========================================
    // 4. 调用接口自动生成
    // ==========================================
    generateBtn.addEventListener('click', async () => {
        if (!selectedFile) return;
        
        // 初始化状态
        generateBtn.disabled = true;
        resetStep3State();
        clearLogs();
        hideError();
        
        progressContainer.style.display = 'block';
        consoleBox.style.display = 'block';
        consoleContent.style.display = 'flex';
        consoleToggle.textContent = '折叠';
        
        appendLog('🚀 启动考勤刷卡记录生成引擎...');
        appendLog(`📅 当前系统时间: ${new Date().toLocaleString()}`);
        
        // 伪装进度条逻辑 (流畅加载体验)
        let progress = 0;
        progressBarFill.style.width = '0%';
        progressStatus.textContent = '正在上传数据并建立网络连接...';
        
        const progressInterval = setInterval(() => {
            if (progress < 90) {
                progress += Math.floor(Math.random() * 8) + 2;
                if (progress > 90) progress = 90;
                progressBarFill.style.width = `${progress}%`;
                
                if (progress < 30) {
                    progressStatus.textContent = '正在发送 Excel 数据包到云端...';
                } else if (progress < 60) {
                    progressStatus.textContent = '服务器正在进行公式解析与工时检索...';
                } else {
                    progressStatus.textContent = '正在执行时序安全检测与通勤时间偏置...';
                }
            }
        }, 150);

        // 构造 FormData
        const formData = new FormData();
        formData.append('file', selectedFile);

        try {
            const response = await fetch('/api/generate', {
                method: 'POST',
                body: formData
            });

            const data = await response.json();
            clearInterval(progressInterval);

            if (response.ok && data.success) {
                // 成功处理
                progressBarFill.style.width = '100%';
                progressStatus.textContent = '数据生成就绪，正在传输二进制流...';
                
                // 将后端返回的 log 队列延迟打印，以达到黑客帝国的效果
                let logIdx = 0;
                appendLog('📬 收到服务器回执日志:');
                
                function printNextLog() {
                    if (logIdx < data.log.length) {
                        appendLog(`[SERVER] ${data.log[logIdx]}`);
                        logIdx++;
                        setTimeout(printNextLog, 120);
                    } else {
                        // 日志打印完成，保存 Blob 并显示下载大按钮
                        progressContainer.style.display = 'none';
                        resultArea.style.display = 'flex';
                        
                        generatedFilename = data.filename || '员工刷卡记录表.xls';
                        generatedBlob = base64ToBlob(data.file_data, 'application/vnd.ms-excel');
                        
                        appendLog('✅ 全部打卡记录像素级写入完成！');
                        
                        // 滚动至下载按钮
                        resultArea.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
                    }
                }
                printNextLog();

            } else {
                // 业务失败
                progressBarFill.style.width = '0%';
                progressStatus.textContent = '处理中断';
                showError(data.error || '服务器生成失败，请确认名单 Excel 结构无损且工时填写规范。');
            }

        } catch (err) {
            clearInterval(progressInterval);
            progressBarFill.style.width = '0%';
            progressStatus.textContent = '连接失败';
            showError(`无法连接到服务器。请检查您的网络连接是否顺畅。具体原因: ${err.message}`);
        } finally {
            generateBtn.disabled = false;
        }
    });

    // ==========================================
    // 5. 触发下载
    // ==========================================
    downloadResultBtn.addEventListener('click', () => {
        if (!generatedBlob) return;
        
        appendLog('💾 正在准备下载文件...');
        
        const url = URL.createObjectURL(generatedBlob);
        const a = document.createElement('a');
        a.href = url;
        a.download = generatedFilename;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        URL.revokeObjectURL(url);
        
        appendLog('🎉 文件下载已启动，请检查浏览器下载夹！');
    });

    // Base64 转换为 Blob
    function base64ToBlob(base64, mimeType) {
        const byteCharacters = atob(base64);
        const byteArrays = [];
        for (let offset = 0; offset < byteCharacters.length; offset += 512) {
            const slice = byteCharacters.slice(offset, offset + 512);
            const byteNumbers = new Array(slice.length);
            for (let i = 0; i < slice.length; i++) {
                byteNumbers[i] = slice.charCodeAt(i);
            }
            const byteArray = new Uint8Array(byteNumbers);
            byteArrays.push(byteArray);
        }
        return new Blob(byteArrays, { type: mimeType });
    }
});
