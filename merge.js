document.addEventListener('DOMContentLoaded', () => {
    // 获取 DOM 元素
    const dropZone = document.getElementById('dropZone');
    const fileInput = document.getElementById('fileInput');
    const fileListContainer = document.getElementById('fileListContainer');
    const fileList = document.getElementById('fileList');
    const fileCount = document.getElementById('fileCount');
    const clearAllBtn = document.getElementById('clearAllBtn');
    
    const mergeBtn = document.getElementById('mergeBtn');
    const step2 = document.getElementById('step2');
    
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
    
    // 全局暂存已选择的文件
    let selectedFiles = [];
    let generatedBlob = null;
    let generatedFilename = '考勤汇总表_合并版.xlsx';
    
    // ==========================================
    // 1. 文件选择与 UI 渲染
    // ==========================================
    
    // 点击触发文件选择
    dropZone.addEventListener('click', () => {
        fileInput.click();
    });
    
    fileInput.addEventListener('change', (e) => {
        handleFilesAdded(e.target.files);
        // 清空 input 值，允许重复选择相同文件
        fileInput.value = '';
    });
    
    // 拖拽上传支持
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
            handleFilesAdded(dt.files);
        }
    });
    
    // 文件添加逻辑（含格式校验与排重）
    function handleFilesAdded(files) {
        let invalidCount = 0;
        let duplicateCount = 0;
        
        for (let i = 0; i < files.length; i++) {
            const file = files[i];
            
            // 校验后缀
            if (!file.name.toLowerCase().endsWith('.xls')) {
                invalidCount++;
                continue;
            }
            
            // 排重检测（以文件名和大小作为唯一标识）
            const isDuplicate = selectedFiles.some(f => f.name === file.name && f.size === file.size);
            if (isDuplicate) {
                duplicateCount++;
                continue;
            }
            
            selectedFiles.push(file);
        }
        
        // 报错信息提示
        if (invalidCount > 0) {
            showError(`过滤了 ${invalidCount} 个非旧版 Excel (.xls) 格式的文件。本系统目前仅支持旧版 .xls 格式归并。`);
        } else if (duplicateCount > 0) {
            showError(`排除了 ${duplicateCount} 个重复添加的文件。`);
        } else {
            hideError();
        }
        
        renderFileList();
    }
    
    // 渲染文件列表
    function renderFileList() {
        if (selectedFiles.length === 0) {
            fileListContainer.style.display = 'none';
            fileList.innerHTML = '';
            mergeBtn.disabled = true;
            step2.classList.remove('active');
            return;
        }
        
        fileListContainer.style.display = 'block';
        fileCount.textContent = selectedFiles.length;
        fileList.innerHTML = '';
        
        selectedFiles.forEach((file, index) => {
            const item = document.createElement('div');
            item.className = 'file-item';
            
            const info = document.createElement('div');
            info.className = 'file-item-info';
            info.innerHTML = `<span class="file-icon">📄</span> <span class="file-name" title="${file.name}">${file.name}</span> <span class="file-size">(${(file.size / 1024).toFixed(1)} KB)</span>`;
            
            const removeBtn = document.createElement('button');
            removeBtn.className = 'btn-remove-file';
            removeBtn.textContent = '移除';
            removeBtn.addEventListener('click', () => {
                selectedFiles.splice(index, 1);
                renderFileList();
            });
            
            item.appendChild(info);
            item.appendChild(removeBtn);
            fileList.appendChild(item);
        });
        
        // 激活第二步
        step2.classList.add('active');
        mergeBtn.disabled = false;
    }
    
    // 清空全部文件
    clearAllBtn.addEventListener('click', () => {
        selectedFiles = [];
        renderFileList();
        resetProgressAndResult();
        hideError();
    });
    
    // ==========================================
    // 2. 状态重置与报错展示
    // ==========================================
    function resetProgressAndResult() {
        resultArea.style.display = 'none';
        progressContainer.style.display = 'none';
        progressBarFill.style.width = '0%';
        consoleBox.style.display = 'none';
        consoleContent.innerHTML = '';
    }
    
    function showError(message) {
        errorMsg.textContent = message;
        errorBanner.style.display = 'flex';
        resultArea.style.display = 'none';
        appendLog(`[ERROR] ${message}`, 'color: #ef4444;');
    }
    
    function hideError() {
        errorBanner.style.display = 'none';
    }
    
    // ==========================================
    // 3. 终端日志动效控制
    // ==========================================
    function appendLog(text, style = '') {
        const logLine = document.createElement('div');
        logLine.textContent = text;
        if (style) {
            logLine.setAttribute('style', style);
        }
        consoleContent.appendChild(logLine);
        consoleContent.scrollTop = consoleContent.scrollHeight;
    }
    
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
    // 4. 调用接口合并多文件
    // ==========================================
    mergeBtn.addEventListener('click', async () => {
        if (selectedFiles.length === 0) return;
        
        // 初始化状态
        mergeBtn.disabled = true;
        clearAllBtn.disabled = true;
        resetProgressAndResult();
        hideError();
        
        progressContainer.style.display = 'block';
        consoleBox.style.display = 'block';
        consoleContent.style.display = 'flex';
        consoleToggle.textContent = '折叠';
        
        appendLog('🚀 启动考勤刷卡记录多表合并渲染引擎...');
        appendLog(`📅 系统时间: ${new Date().toLocaleString()}`);
        
        const getFileBase64 = (file) => {
            return new Promise((resolve, reject) => {
                const reader = new FileReader();
                reader.readAsDataURL(file);
                reader.onload = () => {
                    const base64Str = reader.result.split(',')[1];
                    resolve(base64Str);
                };
                reader.onerror = error => reject(error);
            });
        };
        
        try {
            const totalFiles = selectedFiles.length;
            const rawEmployeesList = [];
            
            // 1. 分批逐个上传并解析文件，确保单个文件请求极小，规避 Vercel 4.5MB 限制
            for (let i = 0; i < totalFiles; i++) {
                const file = selectedFiles[i];
                const fileNum = i + 1;
                
                const progress = Math.floor((i / totalFiles) * 70);
                progressBarFill.style.width = `${progress}%`;
                progressStatus.textContent = `正在上传解析文件 [${fileNum}/${totalFiles}]: ${file.name}...`;
                appendLog(`📤 正在解析文件 [${fileNum}/${totalFiles}]: ${file.name}...`);
                
                const fileFormData = new FormData();
                fileFormData.append('file', file);
                
                const parseResponse = await fetch('/api/parse', {
                    method: 'POST',
                    body: fileFormData
                });
                
                const parseData = await parseResponse.json();
                if (!parseResponse.ok || !parseData.success) {
                    throw new Error(parseData.error || `解析文件 ${file.name} 失败！`);
                }
                
                appendLog(`  [Server] ${parseData.filename} 解析成功：包含 ${parseData.employees.length} 名员工数据。`);
                rawEmployeesList.push(...parseData.employees);
            }
            
            // 2. 提取第一个文件作为样式模板
            progressBarFill.style.width = '75%';
            progressStatus.textContent = '正在提取首个文件的样式模板...';
            appendLog(`📂 正在提取模板文件 ${selectedFiles[0].name} 的样式信息...`);
            const templateBase64 = await getFileBase64(selectedFiles[0]);
            
            // 3. 提交已解析的数据和模板到合并引擎进行渲染
            progressBarFill.style.width = '85%';
            progressStatus.textContent = '正在云端复制样式、重工号分立与渲染双 Sheet...';
            appendLog(`🔀 正在向云端提交合并与格式渲染请求 (共 ${rawEmployeesList.length} 条员工记录)...`);
            
            const response = await fetch('/api/merge', {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify({
                    template_file: templateBase64,
                    template_filename: selectedFiles[0].name,
                    employees: rawEmployeesList,
                    year: parseInt(document.getElementById("yearSelect").value, 10),
                    month: parseInt(document.getElementById("monthSelect").value, 10)
                })
            });
            
            progressBarFill.style.width = '95%';
            const data = await response.json();
            
            if (!response.ok || !data.success) {
                throw new Error(data.error || '多文件合并导出失败！');
            }
            
            // 打印后端传输的日志
            if (data.log && data.log.length > 0) {
                data.log.forEach(srvLog => appendLog(`  [Server] ${srvLog}`));
            }
            
            progressBarFill.style.width = '100%';
            progressStatus.textContent = '合并表生成成功，正在准备下载...';
            
            progressContainer.style.display = 'none';
            resultArea.style.display = 'flex';
            
            generatedFilename = data.filename || '合并刷卡记录表.xls';
            generatedBlob = base64ToBlob(data.file_data, 'application/vnd.ms-excel');
            
            appendLog('✅ 多表合并归并完成！成功渲染“员工刷卡记录表”和“打卡统计表”双 Sheet！');
            
            const successInfoTitle = resultArea.querySelector('.success-info h4');
            const successInfoText = resultArea.querySelector('.success-info p');
            
            if (successInfoTitle) successInfoTitle.textContent = "合并表渲染成功！";
            if (successInfoText) successInfoText.textContent = "已完美合并多份记录表的工工人打卡，智能分立重工号，自动按工号进行正序排序。";
            if (downloadResultBtn) {
                downloadResultBtn.innerHTML = '<span class="btn-icon">💾</span> 立即下载合并刷卡记录表 (.xls)';
            }
            
            resultArea.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
            
        } catch (err) {
            progressBarFill.style.width = '0%';
            progressStatus.textContent = '合并汇总处理中断';
            showError(`合并失败。详细原因：${err.message}`);
        } finally {
            mergeBtn.disabled = false;
            clearAllBtn.disabled = false;
        }
    });
    
    // ==========================================
    // 5. 触发下载
    // ==========================================
    downloadResultBtn.addEventListener('click', () => {
        if (!generatedBlob) return;
        
        appendLog('💾 正在准备下载考勤汇总大表...');
        
        const url = URL.createObjectURL(generatedBlob);
        const a = document.createElement('a');
        a.href = url;
        a.download = generatedFilename;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        URL.revokeObjectURL(url);
        
        appendLog('🎉 考勤合并版大表下载已启动！请检查您的下载文件夹。');
    });
    
    // Base64 转为 Blob (针对 OpenXML 宽表)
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
