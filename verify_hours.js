document.addEventListener('DOMContentLoaded', () => {
    // 页面元素获取
    const yearSelect = document.getElementById('yearSelect');
    const monthSelect = document.getElementById('monthSelect');
    const resetBtn = document.getElementById('resetBtn');
    
    const weekHeaderRow = document.getElementById('weekHeaderRow');
    const dateHeaderRow = document.getElementById('dateHeaderRow');
    const inputRow = document.getElementById('inputRow');
    
    const fillEightBtn = document.getElementById('fillEightBtn');
    const clearAllBtn = document.getElementById('clearAllBtn');
    
    const generateBtn = document.getElementById('generateBtn');
    const previewBox = document.getElementById('previewBox');
    
    const previewDateHeaderRow = document.getElementById('previewDateHeaderRow');
    const previewAmRow = document.getElementById('previewAmRow');
    const previewPmRow = document.getElementById('previewPmRow');
    
    const copyExcelBtn = document.getElementById('copyExcelBtn');
    const copyTextBtn = document.getElementById('copyTextBtn');
    const toastNotice = document.getElementById('toastNotice');
    
    // 折叠说明面板与滑动控制元素
    const toggleRulesBtn = document.getElementById('toggleRulesBtn');
    const rulesContent = document.getElementById('rulesContent');
    const rulesToggleIcon = document.getElementById('rulesToggleIcon');
    
    const hoursTableContainer = document.getElementById('hoursTableContainer');
    const hoursScrollLeft = document.getElementById('hoursScrollLeft');
    const hoursScrollRight = document.getElementById('hoursScrollRight');
    
    const previewTableContainer = document.getElementById('previewTableContainer');
    const previewScrollLeft = document.getElementById('previewScrollLeft');
    const previewScrollRight = document.getElementById('previewScrollRight');

    // 当前周期日期数据与生成的打卡数据
    let currentDates = [];
    let punchResults = {}; // key: dateString, value: [t1, t2, t3, t4]

    // 初始化加载
    initPage();

    function initPage() {
        renderTable();
        
        // 绑定年月选择事件
        yearSelect.addEventListener('change', renderTable);
        monthSelect.addEventListener('change', renderTable);
        
        // 重置按钮逻辑
        resetBtn.addEventListener('click', () => {
            if (confirm('确认重置当前所有的工时数据吗？')) {
                clearAllInputs();
            }
        });
        
        // 快速填8小时逻辑（避开周五，周五为周末）
        fillEightBtn.addEventListener('click', () => {
            fillDefaultHours();
        });
        
        // 清空所有逻辑
        clearAllBtn.addEventListener('click', () => {
            clearAllInputs();
        });
        
        // 生成打卡数据
        generateBtn.addEventListener('click', () => {
            generateAllPunches();
        });
        
        // 一键复制 Excel 格式
        copyExcelBtn.addEventListener('click', () => {
            copyToClipboardExcel();
        });
        
        // 一键复制纯文本
        copyTextBtn.addEventListener('click', () => {
            copyToClipboardText();
        });

        // 绑定折叠说明看板事件
        toggleRulesBtn.addEventListener('click', () => {
            if (rulesContent.style.display === 'none') {
                rulesContent.style.display = 'block';
                rulesToggleIcon.textContent = '▲ 折叠';
            } else {
                rulesContent.style.display = 'none';
                rulesToggleIcon.textContent = '▼ 展开';
            }
        });

        // 工时表格向左/向右滑动控制
        hoursScrollLeft.addEventListener('click', () => {
            hoursTableContainer.scrollBy({ left: -260, behavior: 'smooth' });
        });
        
        hoursScrollRight.addEventListener('click', () => {
            hoursTableContainer.scrollBy({ left: 260, behavior: 'smooth' });
        });

        // 预览表格向左/向右滑动控制
        previewScrollLeft.addEventListener('click', () => {
            previewTableContainer.scrollBy({ left: -260, behavior: 'smooth' });
        });
        
        previewScrollRight.addEventListener('click', () => {
            previewTableContainer.scrollBy({ left: 260, behavior: 'smooth' });
        });
    }

    // ==========================================
    // 1. 日期计算与填报表渲染
    // ==========================================
    function renderTable() {
        const year = parseInt(yearSelect.value);
        const month = parseInt(monthSelect.value);
        
        // 获取当前计薪周期的所有日期
        currentDates = getSalaryCycleDates(year, month);
        
        // 清空之前渲染的内容
        weekHeaderRow.innerHTML = '';
        dateHeaderRow.innerHTML = '';
        inputRow.innerHTML = '';
        
        // 隐藏预览区域
        previewBox.style.display = 'none';
        punchResults = {};

        // 渲染表头和输入框
        currentDates.forEach((dateInfo, idx) => {
            // 1. 星期表头
            const thWeek = document.createElement('th');
            thWeek.textContent = dateInfo.dayOfWeekStr;
            if (dateInfo.isFriday) {
                thWeek.className = 'col-weekend-week';
            }
            weekHeaderRow.appendChild(thWeek);
            
            // 2. 日期表头
            const thDate = document.createElement('th');
            thDate.textContent = dateInfo.label;
            if (dateInfo.isFriday) {
                thDate.className = 'col-weekend';
            }
            dateHeaderRow.appendChild(thDate);
            
            // 3. 输入框单元格
            const tdInput = document.createElement('td');
            if (dateInfo.isFriday) {
                tdInput.className = 'col-weekend';
            }
            
            const input = document.createElement('input');
            input.type = 'text';
            input.className = 'hour-input';
            input.placeholder = dateInfo.isFriday ? '休' : '0';
            input.setAttribute('data-index', idx);
            input.setAttribute('data-date', dateInfo.dateString);
            
            // 键盘事件与导航绑定
            bindInputEvents(input, idx);
            
            tdInput.appendChild(input);
            inputRow.appendChild(tdInput);
        });
    }

    // 计薪周期计算（上月16日至本月15日）
    function getSalaryCycleDates(year, month) {
        const dates = [];
        const daysOfWeekChinese = ["周日", "周一", "周二", "周三", "周四", "周五", "周六"];
        
        let prevYear = year;
        let prevMonth = month - 1;
        if (month === 1) {
            prevYear = year - 1;
            prevMonth = 12;
        }
        
        // 1. 上月 16 日 到上月最后一天的所有日期
        const lastDayOfPrevMonth = new Date(prevYear, prevMonth, 0).getDate(); 
        for (let day = 16; day <= lastDayOfPrevMonth; day++) {
            const date = new Date(prevYear, prevMonth - 1, day);
            dates.push(formatDateInfo(date, prevYear, prevMonth, day, daysOfWeekChinese));
        }
        
        // 2. 本月 1 日 到 15 日的所有日期
        for (let day = 1; day <= 15; day++) {
            const date = new Date(year, month - 1, day);
            dates.push(formatDateInfo(date, year, month, day, daysOfWeekChinese));
        }
        
        return dates;
    }

    function formatDateInfo(date, y, m, d, daysOfWeekChinese) {
        const dayOfWeekIndex = date.getDay(); // 0-6
        const dayOfWeekStr = daysOfWeekChinese[dayOfWeekIndex];
        const isFriday = (dayOfWeekIndex === 5); // 星期五是周末
        const dateString = `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
        const label = `${String(d).padStart(2, '0')}`;
        return {
            dateString,
            label,
            day: d,
            dayOfWeekStr,
            isFriday
        };
    }

    // ==========================================
    // 2. 输入框事件绑定与键盘导航/粘贴逻辑
    // ==========================================
    function bindInputEvents(input, idx) {
        // 输入事件，动态赋予视觉高亮样式
        input.addEventListener('input', () => {
            updateInputStyle(input);
        });

        // 鼠标点击或对焦自动全选输入框内所有文本，方便直接输入数字覆盖
        input.addEventListener('focus', () => {
            setTimeout(() => {
                input.select();
            }, 50);
        });

        // 键盘导航
        input.addEventListener('keydown', (e) => {
            const totalInputs = currentDates.length;
            
            // Enter 或 Right Arrow -> 聚焦下一个
            if (e.key === 'Enter' || e.key === 'ArrowRight') {
                e.preventDefault();
                if (idx < totalInputs - 1) {
                    const nextInput = document.querySelector(`.hour-input[data-index="${idx + 1}"]`);
                    if (nextInput) {
                        nextInput.focus();
                        nextInput.select();
                        // 自动滚动表格容器，让当前聚焦的框保持在可视区域
                        scrollInputIntoView(nextInput);
                    }
                } else if (idx === totalInputs - 1) {
                    // 最后一个输入框按回车，直接触发打卡生成
                    generateAllPunches();
                }
            }
            
            // Left Arrow -> 聚焦前一个
            if (e.key === 'ArrowLeft') {
                e.preventDefault();
                if (idx > 0) {
                    const prevInput = document.querySelector(`.hour-input[data-index="${idx - 1}"]`);
                    if (prevInput) {
                        prevInput.focus();
                        prevInput.select();
                        // 自动滚动表格容器，让当前聚焦的框保持在可视区域
                        scrollInputIntoView(prevInput);
                    }
                }
            }
        });

        // 粘贴事件（Ctrl+V / Cmd+V 极速填充）
        input.addEventListener('paste', (e) => {
            e.preventDefault();
            const text = (e.clipboardData || window.clipboardData).getData('text');
            if (!text) return;
            
            // 按照 Tab、空格、逗号或换行切分内容
            const values = text.trim().split(/[\t\r\n ,]+/);
            if (values.length === 0) return;
            
            const startIdx = idx;
            const totalInputs = currentDates.length;
            
            values.forEach((val, offset) => {
                const targetIdx = startIdx + offset;
                if (targetIdx < totalInputs) {
                    const targetInput = document.querySelector(`.hour-input[data-index="${targetIdx}"]`);
                    if (targetInput) {
                        const cleanVal = val.trim();
                        if (cleanVal === '' || isNaN(cleanVal)) {
                            targetInput.value = '';
                        } else {
                            targetInput.value = parseFloat(cleanVal);
                        }
                        updateInputStyle(targetInput);
                    }
                }
            });
            
            showToast(`成功依次填入了 ${Math.min(values.length, totalInputs - startIdx)} 天的工时`);
            
            // 自动触发一次生成预览
            generateAllPunches();
        });
    }

    // 辅助函数：将聚焦的输入框平滑滚动到表格正中间或适当的可视位置
    function scrollInputIntoView(input) {
        const containerRect = hoursTableContainer.getBoundingClientRect();
        const inputRect = input.getBoundingClientRect();
        
        // 如果输入框的左右边界溢出了容器
        if (inputRect.left < containerRect.left + 50) {
            hoursTableContainer.scrollBy({ left: inputRect.left - containerRect.left - 100, behavior: 'smooth' });
        } else if (inputRect.right > containerRect.right - 50) {
            hoursTableContainer.scrollBy({ left: inputRect.right - containerRect.right + 100, behavior: 'smooth' });
        }
    }

    function updateInputStyle(input) {
        const val = input.value.trim();
        if (val === '') {
            input.classList.remove('has-value', 'is-zero');
        } else {
            const num = parseFloat(val);
            if (num === 0) {
                input.classList.add('is-zero');
                input.classList.remove('has-value');
            } else {
                input.classList.add('has-value');
                input.classList.remove('is-zero');
            }
        }
    }

    // ==========================================
    // 3. 快速录入操作组
    // ==========================================
    function fillDefaultHours() {
        const inputs = document.querySelectorAll('.hour-input');
        inputs.forEach(input => {
            const idx = parseInt(input.getAttribute('data-index'));
            const dateInfo = currentDates[idx];
            if (!dateInfo.isFriday) {
                input.value = '10';
            } else {
                input.value = '0';
            }
            updateInputStyle(input);
        });
        showToast('已为所有工作日填充 10 小时，周五（周末）自动设为 0');
        generateAllPunches();
    }

    function clearAllInputs() {
        const inputs = document.querySelectorAll('.hour-input');
        inputs.forEach(input => {
            input.value = '';
            updateInputStyle(input);
        });
        previewBox.style.display = 'none';
        punchResults = {};
    }

    // ==========================================
    // 4. 随机打卡算法实现（完全对齐 Python 逻辑）
    // ==========================================
    function formatTime(totalMinutes) {
        const hours = Math.floor(totalMinutes / 60) % 24;
        const minutes = totalMinutes % 60;
        return `${String(hours).padStart(2, '0')}:${String(minutes).padStart(2, '0')}`;
    }

    function getRandomInt(min, max) {
        return Math.floor(Math.random() * (max - min + 1)) + min;
    }

    function generateSwipeTimes(hours) {
        // 1. AM start (05:20 ~ 05:40)
        const t1_min = 5 * 60 + getRandomInt(20, 40);
        // 2. AM end (12:20 ~ 12:40)
        const t2_min = 12 * 60 + getRandomInt(20, 40);
        // 3. PM start (14:20 ~ 14:40)
        const t3_min = 14 * 60 + getRandomInt(20, 40);
        
        // 4. PM end: 19:00 + (hours - 10) hours + (20 ~ 40) mins
        const theory_end_min = 19 * 60 + Math.floor((hours - 10.0) * 60);
        let t4_min = theory_end_min + getRandomInt(20, 40);
        
        // Logic check: Ensure T4 is at least 15-30 minutes after T3
        if (t4_min < t3_min + 15) {
            t4_min = t3_min + getRandomInt(15, 30);
        }
        
        return [
            formatTime(t1_min),
            formatTime(t2_min),
            formatTime(t3_min),
            formatTime(t4_min)
        ];
    }

    function generateAllPunches() {
        const inputs = document.querySelectorAll('.hour-input');
        let hasValidInput = false;
        
        punchResults = {};
        
        inputs.forEach(input => {
            const dateStr = input.getAttribute('data-date');
            const val = input.value.trim();
            
            if (val !== '' && !isNaN(val)) {
                const hours = parseFloat(val);
                if (hours > 0) {
                    hasValidInput = true;
                    punchResults[dateStr] = generateSwipeTimes(hours);
                } else {
                    punchResults[dateStr] = null;
                }
            } else {
                punchResults[dateStr] = null;
            }
        });

        if (!hasValidInput) {
            alert('请至少输入一个大于 0 的有效工时后再进行打卡数据生成！');
            previewBox.style.display = 'none';
            return;
        }

        renderPreviewTable();
        previewBox.style.display = 'block';
        
        previewBox.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    }

    // ==========================================
    // 5. 渲染生成预览表格
    // ==========================================
    function renderPreviewTable() {
        previewDateHeaderRow.innerHTML = '';
        previewAmRow.innerHTML = '';
        previewPmRow.innerHTML = '';

        // 1. 添加首列描述单元格（锁定列）
        const thLabel = document.createElement('th');
        thLabel.textContent = '日期';
        thLabel.className = 'row-label-cell';
        previewDateHeaderRow.appendChild(thLabel);

        const tdAmLabel = document.createElement('td');
        tdAmLabel.textContent = '上午卡 (AM)';
        tdAmLabel.className = 'row-label-cell';
        previewAmRow.appendChild(tdAmLabel);

        const tdPmLabel = document.createElement('td');
        tdPmLabel.textContent = '下午卡 (PM)';
        tdPmLabel.className = 'row-label-cell';
        previewPmRow.appendChild(tdPmLabel);

        // 2. 依次遍历日期列
        currentDates.forEach(dateInfo => {
            const th = document.createElement('th');
            th.textContent = dateInfo.label;
            if (dateInfo.isFriday) {
                th.className = 'col-weekend';
            }
            previewDateHeaderRow.appendChild(th);

            const times = punchResults[dateInfo.dateString];
            
            const tdAm = document.createElement('td');
            tdAm.className = 'time-cell';
            if (dateInfo.isFriday) {
                tdAm.classList.add('col-weekend');
            }
            
            const tdPm = document.createElement('td');
            tdPm.className = 'time-cell';
            if (dateInfo.isFriday) {
                tdPm.classList.add('col-weekend');
            }

            if (times) {
                tdAm.textContent = `${times[0]}\n${times[1]}`;
                tdPm.textContent = `${times[2]}\n${times[3]}`;
            } else {
                tdAm.textContent = '';
                tdAm.classList.add('is-empty');
                tdPm.textContent = '';
                tdPm.classList.add('is-empty');
            }

            previewAmRow.appendChild(tdAm);
            previewPmRow.appendChild(tdPm);
        });
    }

    // ==========================================
    // 6. 一键复制剪贴板逻辑 (Excel & 纯文本)
    // ==========================================
    function copyToClipboardExcel() {
        const amRowData = [];
        const pmRowData = [];

        currentDates.forEach(dateInfo => {
            const times = punchResults[dateInfo.dateString];
            if (times) {
                // 必须使用双引号包裹，Excel 在粘贴时才不会因为内部换行 \n 导致折行竖向错位
                amRowData.push(`"${times[0]}\n${times[1]}"`);
                pmRowData.push(`"${times[2]}\n${times[3]}"`);
            } else {
                amRowData.push('');
                pmRowData.push('');
            }
        });

        const excelContent = amRowData.join('\t') + '\n' + pmRowData.join('\t');

        navigator.clipboard.writeText(excelContent)
            .then(() => {
                showToast('已复制 Excel 格式！可直接在 Excel 中按 Ctrl+V 粘贴两行');
            })
            .catch(err => {
                console.error('复制失败: ', err);
                alert('复制失败，请手动选择表格内容复制，或者向浏览器申请剪贴板写入权限。');
            });
    }

    function copyToClipboardText() {
        const lines = [];
        const year = yearSelect.value;
        const month = monthSelect.value;
        
        lines.push(`【考勤工时及打卡生成记录】 周期: ${year}年${month}月 (${currentDates[0].dateString} 至 ${currentDates[currentDates.length - 1].dateString})`);
        lines.push('------------------------------------------------------------');

        currentDates.forEach(dateInfo => {
            const times = punchResults[dateInfo.dateString];
            const inputEl = document.querySelector(`.hour-input[data-date="${dateInfo.dateString}"]`);
            const hoursVal = inputEl ? inputEl.value.trim() : '';
            const hoursText = hoursVal !== '' && !isNaN(hoursVal) ? `${parseFloat(hoursVal)}h` : '未填';

            if (times) {
                lines.push(`${dateInfo.dateString} (${dateInfo.dayOfWeekStr}) | 工时: ${hoursText} | 上午打卡: ${times[0]}-${times[1]} | 下午打卡: ${times[2]}-${times[3]}`);
            } else {
                lines.push(`${dateInfo.dateString} (${dateInfo.dayOfWeekStr}) | 工时: ${hoursText} | (休息日无打卡记录)`);
            }
        });

        const textContent = lines.join('\n');

        navigator.clipboard.writeText(textContent)
            .then(() => {
                showToast('已复制纯文本列表格式！');
            })
            .catch(err => {
                console.error('复制失败: ', err);
                alert('复制失败，请选择文本复制。');
            });
    }

    // ==========================================
    // 7. 通用 Toast 气泡浮窗
    // ==========================================
    let toastTimeout;
    function showToast(message) {
        toastNotice.textContent = message;
        toastNotice.classList.add('show');
        
        clearTimeout(toastTimeout);
        toastTimeout = setTimeout(() => {
            toastNotice.classList.remove('show');
        }, 2500);
    }
});
