document.addEventListener('DOMContentLoaded', () => {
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
            alert('考勤大表必须是 .xlsx 或 .xls 格式！');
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
        progressContainer.style.display = 'block';
        generateBtn.disabled = true;

        try {
            progressBarFill.style.width = '30%';
            progressStatus.textContent = '正在读取大表文件...';
            appendLog('🚀 准备开始核对。正在封装考勤记录大表数据...');

            const formData = new FormData();
            formData.append('file', selectedFile);
            formData.append('template_type', templateType); // 传入选择的模板类型

            if (dateSelect && dateSelect.value) {
                const parts = dateSelect.value.split('-');
                if (parts.length === 2) {
                    formData.append('year', parts[0]);
                    formData.append('month', parts[1]);
                    appendLog(`📅 考勤核查基准年份确认为: ${parts[0]} 年，月份确认为: ${parts[1]} 月`);
                }
            }

            progressBarFill.style.width = '60%';
            progressStatus.textContent = '正在提交至后端单文件比对引擎...';
            appendLog('📤 正在将文件提交给后端处理中心，自动定位内部双 Sheet 并进行匹配比对...');

            const response = await fetch('/api/generate_re_punch', {
                method: 'POST',
                body: formData
            });

            progressBarFill.style.width = '80%';
            progressStatus.textContent = '正在生成补卡申请表并克隆表格线样式...';

            const data = await response.json();
            if (!response.ok || !data.success) {
                throw new Error(data.error || '补卡申请表自动生成失败！');
            }

            // 输出日志
            if (data.log) {
                data.log.forEach(l => appendLog(l));
            }

            // 获取并处理异常未建档名单
            const unmatchedBanner = document.getElementById('unmatchedBanner');
            const unmatchedNames = document.getElementById('unmatchedNames');
            if (data.unmatched && data.unmatched.length > 0) {
                const namesStr = data.unmatched.map(emp => `${emp.name} (ID: ${emp.deli_id})`).join('、');
                unmatchedNames.textContent = namesStr;
                unmatchedBanner.style.display = 'block';
            } else {
                unmatchedBanner.style.display = 'none';
            }

            resultFileBase64 = data.file_data;
            resultFilename = data.filename || 'Khulis_Project_Attendance_Correction_Application_Form.xlsx';

            progressBarFill.style.width = '100%';
            progressStatus.textContent = '自动生成完成！';
            
            const successTitle = document.getElementById('successTitle');
            const successDesc = document.getElementById('successDesc');
            
            if (resultFileBase64) {
                downloadResultBtn.style.display = 'block';
                successTitle.textContent = '补卡申请表自动生成完成！';
                successDesc.textContent = '已动态自适应格式排版，并填充生成标准的补卡申请表。';
                appendLog('🎉 补卡申请表自适应生成完毕，已准备就绪。');
            } else {
                downloadResultBtn.style.display = 'none';
                successTitle.textContent = '比对分析核查完成！';
                successDesc.textContent = data.error || '所有可匹配员工的刷卡记录均完整，无需生成补卡表。';
                appendLog('ℹ️ 核查完成。可匹配员工均已正常打卡，无漏卡记录。');
            }

            resultArea.style.display = 'block';

        } catch (err) {
            progressBarFill.style.width = '0%';
            progressStatus.textContent = '处理出错';
            errorBanner.style.display = 'flex';
            errorMsg.textContent = err.message;
            appendLog(`❌ 错误：${err.message}`);
        } finally {
            generateBtn.disabled = false;
        }
    }



    // 6. 点击下载补卡表
    downloadResultBtn.addEventListener('click', () => {
        if (!resultFileBase64) return;

        appendLog('💾 正在为您触发浏览器下载补卡申请表...');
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
