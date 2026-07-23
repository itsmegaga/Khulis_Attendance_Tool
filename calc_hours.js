document.addEventListener("DOMContentLoaded", () => {
    // 初始化配置与元素
    const yearSelect = document.getElementById("yearSelect");
    const monthSelect = document.getElementById("monthSelect");
    const resetBtn = document.getElementById("resetBtn");
    const copyHoursBtn = document.getElementById("copyHoursBtn");
    const clearInputsBtn = document.getElementById("clearInputsBtn");
    const hoursTableContainer = document.getElementById("hoursTableContainer");
    const hoursScrollLeft = document.getElementById("hoursScrollLeft");
    const hoursScrollRight = document.getElementById("hoursScrollRight");
    const toggleRulesBtn = document.getElementById("toggleRulesBtn");
    const rulesContent = document.getElementById("rulesContent");
    const rulesToggleIcon = document.getElementById("rulesToggleIcon");
    const toastNotice = document.getElementById("toastNotice");

    const weekHeaderRow = document.getElementById("weekHeaderRow");
    const dateHeaderRow = document.getElementById("dateHeaderRow");
    const amInputRow = document.getElementById("amInputRow");
    const pmInputRow = document.getElementById("pmInputRow");
    const outputRow = document.getElementById("outputRow");

    let datesArray = []; // 存储当前周期内的每一天日期信息

    // ==========================================
    // 1. 规则看板折叠控制
    // ==========================================
    if (toggleRulesBtn && rulesContent) {
        toggleRulesBtn.addEventListener("click", () => {
            if (rulesContent.style.display === "none") {
                rulesContent.style.display = "block";
                rulesToggleIcon.textContent = "▲ 折叠";
            } else {
                rulesContent.style.display = "none";
                rulesToggleIcon.textContent = "▼ 展开";
            }
        });
    }

    // ==========================================
    // 2. 计薪周期计算逻辑 (上月 16 日 - 本月 15 日)
    // ==========================================
    function getPeriodDates(year, month) {
        const result = [];
        let prevYear = year;
        let prevMonth = month - 2; // month-2 即为上月索引
        if (prevMonth < 0) {
            prevMonth = 11;
            prevYear = year - 1;
        }

        const prevMonthDays = new Date(prevYear, prevMonth + 1, 0).getDate();
        for (let d = 16; d <= prevMonthDays; d++) {
            const dateObj = new Date(prevYear, prevMonth, d);
            result.push(dateObj);
        }

        const currMonth = month - 1;
        for (let d = 1; d <= 15; d++) {
            const dateObj = new Date(year, currMonth, d);
            result.push(dateObj);
        }

        return result;
    }

    const weekNames = ["日", "一", "二", "三", "四", "五", "六"];

    // ==========================================
    // 3. 动态生成输入表格 DOM (分为 AM 和 PM 两个输入行)
    // ==========================================
    function renderTable() {
        const year = parseInt(yearSelect.value, 10);
        const month = parseInt(monthSelect.value, 10);

        datesArray = getPeriodDates(year, month);

        weekHeaderRow.innerHTML = "";
        dateHeaderRow.innerHTML = "";
        amInputRow.innerHTML = "";
        pmInputRow.innerHTML = "";
        outputRow.innerHTML = "";

        // 写入最左侧的表头说明格
        const thWeekLabel = document.createElement("th");
        thWeekLabel.textContent = "星期";
        thWeekLabel.className = "row-label-cell";
        thWeekLabel.style.width = "90px";
        thWeekLabel.style.position = "sticky";
        thWeekLabel.style.left = "0";
        thWeekLabel.style.zIndex = "3";
        weekHeaderRow.appendChild(thWeekLabel);

        const thDateLabel = document.createElement("th");
        thDateLabel.textContent = "日期";
        thDateLabel.className = "row-label-cell";
        thDateLabel.style.width = "90px";
        thDateLabel.style.position = "sticky";
        thDateLabel.style.left = "0";
        thDateLabel.style.zIndex = "3";
        dateHeaderRow.appendChild(thDateLabel);

        const tdAmLabel = document.createElement("td");
        tdAmLabel.textContent = "AM 打卡";
        tdAmLabel.className = "row-label-cell";
        tdAmLabel.style.fontWeight = "600";
        tdAmLabel.style.color = "var(--text-muted)";
        tdAmLabel.style.background = "#faf9f6";
        tdAmLabel.style.position = "sticky";
        tdAmLabel.style.left = "0";
        tdAmLabel.style.zIndex = "2";
        tdAmLabel.style.borderRight = "2px solid var(--border-color)";
        amInputRow.appendChild(tdAmLabel);

        const tdPmLabel = document.createElement("td");
        tdPmLabel.textContent = "PM 打卡";
        tdPmLabel.className = "row-label-cell";
        tdPmLabel.style.fontWeight = "600";
        tdPmLabel.style.color = "var(--text-muted)";
        tdPmLabel.style.background = "#faf9f6";
        tdPmLabel.style.position = "sticky";
        tdPmLabel.style.left = "0";
        tdPmLabel.style.zIndex = "2";
        tdPmLabel.style.borderRight = "2px solid var(--border-color)";
        pmInputRow.appendChild(tdPmLabel);

        const tdOutLabel = document.createElement("td");
        tdOutLabel.textContent = "计算工时";
        tdOutLabel.className = "row-label-cell";
        tdOutLabel.style.fontWeight = "700";
        tdOutLabel.style.color = "var(--primary)";
        tdOutLabel.style.background = "#faf9f6";
        tdOutLabel.style.position = "sticky";
        tdOutLabel.style.left = "0";
        tdOutLabel.style.zIndex = "2";
        tdOutLabel.style.borderRight = "2px solid var(--border-color)";
        outputRow.appendChild(tdOutLabel);

        datesArray.forEach((date, index) => {
            const day = date.getDate();
            const weekDay = date.getDay(); // 0-6
            const isFriday = (weekDay === 5); // 周五为休息日

            const dateStr = `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, '0')}-${String(day).padStart(2, '0')}`;

            // A. 星期表头
            const thWeek = document.createElement("th");
            thWeek.textContent = weekNames[weekDay];
            if (isFriday) {
                thWeek.classList.add("col-weekend-week");
            }
            weekHeaderRow.appendChild(thWeek);

            // B. 日期天数表头
            const thDate = document.createElement("th");
            thDate.textContent = String(day).padStart(2, '0');
            if (isFriday) {
                thDate.classList.add("col-weekend");
            }
            dateHeaderRow.appendChild(thDate);

            // C. AM 打卡输入格
            const tdAm = document.createElement("td");
            if (isFriday) {
                tdAm.classList.add("col-weekend");
            }
            const amTextarea = document.createElement("textarea");
            amTextarea.className = "hour-input swipe-input-box";
            amTextarea.style.width = "52px";
            amTextarea.style.height = "42px";
            amTextarea.style.fontSize = "0.78rem";
            amTextarea.style.lineHeight = "1.2";
            amTextarea.style.padding = "4px 2px";
            amTextarea.style.resize = "none";
            amTextarea.style.overflowY = "hidden";
            amTextarea.placeholder = "上午";
            amTextarea.dataset.index = index;
            amTextarea.dataset.type = "am";
            amTextarea.id = `am_input_${index}`;
            tdAm.appendChild(amTextarea);
            amInputRow.appendChild(tdAm);

            // D. PM 打卡输入格
            const tdPm = document.createElement("td");
            if (isFriday) {
                tdPm.classList.add("col-weekend");
            }
            const pmTextarea = document.createElement("textarea");
            pmTextarea.className = "hour-input swipe-input-box";
            pmTextarea.style.width = "52px";
            pmTextarea.style.height = "42px";
            pmTextarea.style.fontSize = "0.78rem";
            pmTextarea.style.lineHeight = "1.2";
            pmTextarea.style.padding = "4px 2px";
            pmTextarea.style.resize = "none";
            pmTextarea.style.overflowY = "hidden";
            pmTextarea.placeholder = "下午";
            pmTextarea.dataset.index = index;
            pmTextarea.dataset.type = "pm";
            pmTextarea.id = `pm_input_${index}`;
            tdPm.appendChild(pmTextarea);
            pmInputRow.appendChild(tdPm);

            // E. 工时输出格
            const tdOutput = document.createElement("td");
            if (isFriday) {
                tdOutput.classList.add("col-weekend");
            }
            const divOut = document.createElement("div");
            divOut.className = "calc-hours-output";
            divOut.id = `calc_hours_${index}`;
            divOut.style.fontSize = "0.92rem";
            divOut.style.fontWeight = "700";
            divOut.style.color = "var(--text-muted)";
            divOut.style.height = "34px";
            divOut.style.display = "flex";
            divOut.style.alignItems = "center";
            divOut.style.justifyContent = "center";
            divOut.textContent = "";
            tdOutput.appendChild(divOut);
            outputRow.appendChild(tdOutput);

            // ==========================================
            // 事件绑定与实时计算
            // ==========================================
            const setupInputEvents = (textarea) => {
                textarea.addEventListener("input", () => {
                    updateSingleDayHours(index);
                    if (textarea.value.trim() !== "") {
                        textarea.classList.add("has-value");
                    } else {
                        textarea.classList.remove("has-value");
                    }
                });

                textarea.addEventListener("focus", () => {
                    textarea.select();
                });

                textarea.addEventListener("keydown", handleKeyNavigation);
                textarea.addEventListener("paste", handleRowPaste);
            };

            setupInputEvents(amTextarea);
            setupInputEvents(pmTextarea);
        });
    }

    // ==========================================
    // 4. 工时反向计算核心算法 (对齐后端逻辑)
    // ==========================================
    function calcWorkHoursJs(timesList) {
        const valid = timesList.filter(t => /^\d{1,2}:\d{2}$/.test(t.trim())).sort((a, b) => {
            const [h1, m1] = a.split(':').map(Number);
            const [h2, m2] = b.split(':').map(Number);
            return (h1 * 60 + m1) - (h2 * 60 + m2);
        });

        const n = valid.length;
        if (n === 0) {
            return "";
        }
        if (n === 1) {
            return "/";
        }

        try {
            const toMinutes = (tStr) => {
                const parts = tStr.trim().split(':');
                return parseInt(parts[0], 10) * 60 + parseInt(parts[1], 10);
            };

            const mins = valid.map(toMinutes);

            // 情况五：1次打卡
            if (n === 1) {
                return "/";
            }
            // 情况一：当天仅有 2 次打卡（首次 + 末次，无中间段）
            else if (n === 2) {
                const m_first = mins[0];
                const m_last = mins[1];
                // 若末次打卡早于 15:00，判定无效，显示 “/”
                if (m_last < 15 * 60) {
                    return "/";
                }

                // 工时 = 上午段 + 下午固定段(4小时) + 加班段
                // 上午段 = 12:00 - max(首次打卡时间, 06:00)
                const m_am_start = Math.max(m_first, 6 * 60);
                const am_minutes = Math.max(0, 12 * 60 - m_am_start);

                // 下午固定段 = 4 小时 (240分钟)
                const pm_minutes = 4 * 60;

                // 加班段 = max(末次打卡时间 - 19:00, 0)
                const ot_minutes = Math.max(0, m_last - 19 * 60);

                const total_minutes = am_minutes + pm_minutes + ot_minutes;
                const hours = total_minutes / 60.0;
                return Math.round(hours * 100) / 100;
            }
            // 情况三 & 情况四：当天有 3 次打卡
            else if (n === 3) {
                const t1 = mins[0];
                const t2 = mins[1];
                const t3 = mins[2];

                // 以 14:00 (840分钟) 作为分水岭区分
                if (t2 < 14 * 60) {
                    // 情况三：AM上班 + AM下班 + PM上班（缺PM下班）-> 只算上午段
                    // AM段 = AM下班打卡时间(12点后算12点) - AM上班打卡时间(6点前算6点)
                    const m_am_end = Math.min(t2, 12 * 60);
                    const m_am_start = Math.max(t1, 6 * 60);
                    const am_minutes = Math.max(0, m_am_end - m_am_start);
                    return Math.round((am_minutes / 60.0) * 100) / 100;
                } else {
                    // 情况四：AM上班 + PM上班 + PM下班（缺AM下班）-> 只算下午段
                    // PM段 = PM下班打卡时间 - PM上班打卡时间(15点前算15点)
                    const m_pm_start = Math.max(t2, 15 * 60);
                    const pm_minutes = Math.max(0, t3 - m_pm_start);
                    return Math.round((pm_minutes / 60.0) * 100) / 100;
                }
            }
            // 情况二：当天有 4 次及以上打卡
            else {
                // 取前两个作为 AM 段的边界，取最后两个作为 PM 段的边界
                const t1 = mins[0];
                const t2 = mins[1];
                const t3 = mins[mins.length - 2];
                const t4 = mins[mins.length - 1];

                // AM段 = AM下班打卡时间(12点后算12点) - AM上班打卡时间(6点前算6点)
                const m_am_end = Math.min(t2, 12 * 60);
                const m_am_start = Math.max(t1, 6 * 60);
                const am_minutes = Math.max(0, m_am_end - m_am_start);

                // PM段 = PM下班打卡时间 - PM上班打卡时间(15点前算15点)
                const m_pm_start = Math.max(t3, 15 * 60);
                const pm_minutes = Math.max(0, t4 - m_pm_start);

                const total_minutes = am_minutes + pm_minutes;
                const hours = total_minutes / 60.0;
                return Math.round(hours * 100) / 100;
            }
        } catch (e) {
            return "/";
        }
    }

    function updateSingleDayHours(index) {
        const amTextarea = document.getElementById(`am_input_${index}`);
        const pmTextarea = document.getElementById(`pm_input_${index}`);
        const divOut = document.getElementById(`calc_hours_${index}`);
        if (!amTextarea || !pmTextarea || !divOut) return;

        // 合并该天上午打卡和下午打卡的所有时间点
        const amLines = amTextarea.value.split(/[\n,，\t\s]+/).map(t => t.trim()).filter(t => t !== "");
        const pmLines = pmTextarea.value.split(/[\n,，\t\s]+/).map(t => t.trim()).filter(t => t !== "");
        const allLines = amLines.concat(pmLines);

        const hours = calcWorkHoursJs(allLines);
        divOut.textContent = hours;

        if (hours === "") {
            divOut.style.color = "var(--text-muted)";
            divOut.style.background = "transparent";
        } else if (hours === "/") {
            divOut.style.color = "var(--error)";
            divOut.style.background = "rgba(239, 68, 68, 0.05)";
        } else {
            divOut.style.color = "var(--primary)";
            divOut.style.background = "rgba(217, 119, 54, 0.05)";
            divOut.style.borderRadius = "4px";
        }
    }

    // ==========================================
    // 5. 键盘与 Excel 横向粘贴导航
    // ==========================================
    function handleKeyNavigation(e) {
        const index = parseInt(e.target.dataset.index, 10);
        const type = e.target.dataset.type; // "am" or "pm"
        const maxIndex = datesArray.length - 1;

        if (e.key === "Enter") {
            e.preventDefault();
            if (type === "am") {
                // 上午跳转到同一天的下午
                const pmInput = document.getElementById(`pm_input_${index}`);
                if (pmInput) {
                    pmInput.focus();
                }
            } else {
                // 下午跳转到下一天的上午
                const nextIdx = index + 1;
                if (nextIdx <= maxIndex) {
                    const nextAmInput = document.getElementById(`am_input_${nextIdx}`);
                    if (nextAmInput) {
                        nextAmInput.focus();
                        scrollToFocusElement(nextAmInput);
                    }
                }
            }
        } else if (e.key === "ArrowUp") {
            e.preventDefault();
            if (type === "pm") {
                const amInput = document.getElementById(`am_input_${index}`);
                if (amInput) amInput.focus();
            }
        } else if (e.key === "ArrowDown") {
            e.preventDefault();
            if (type === "am") {
                const pmInput = document.getElementById(`pm_input_${index}`);
                if (pmInput) pmInput.focus();
            }
        } else if (e.key === "ArrowLeft") {
            // 在同类框中横向向左跳转
            const prevIdx = index - 1;
            if (prevIdx >= 0) {
                const prevInput = document.getElementById(`${type}_input_${prevIdx}`);
                if (prevInput && e.target.selectionStart === 0) { // 仅在光标在最前时跳转
                    e.preventDefault();
                    prevInput.focus();
                    scrollToFocusElement(prevInput);
                }
            }
        } else if (e.key === "ArrowRight") {
            // 在同类框中横向向右跳转
            const nextIdx = index + 1;
            if (nextIdx <= maxIndex) {
                const nextInput = document.getElementById(`${type}_input_${nextIdx}`);
                if (nextInput && e.target.selectionStart === e.target.value.length) { // 仅在光标在最后时跳转
                    e.preventDefault();
                    nextInput.focus();
                    scrollToFocusElement(nextInput);
                }
            }
        }
    }

    // 处理粘贴整行数据 (支持 Excel 按行粘贴 AM 或 PM 数据)
    function handleRowPaste(e) {
        const clipboardData = e.clipboardData || window.clipboardData;
        if (!clipboardData) return;

        const pastedText = clipboardData.getData("text");
        if (pastedText.includes("\t")) {
            e.preventDefault();
            const index = parseInt(e.target.dataset.index, 10);
            const type = e.target.dataset.type; // "am" 或 "pm"
            
            const cols = pastedText.split("\t");
            cols.forEach((colVal, colOffset) => {
                const targetIdx = index + colOffset;
                if (targetIdx < datesArray.length) {
                    const textarea = document.getElementById(`${type}_input_${targetIdx}`);
                    if (textarea) {
                        let cleanVal = colVal.trim();
                        if (cleanVal.startsWith('"') && cleanVal.endsWith('"')) {
                            cleanVal = cleanVal.slice(1, -1);
                        }
                        textarea.value = cleanVal.replace(/\\n/g, "\n");
                        
                        if (textarea.value.trim() !== "") {
                            textarea.classList.add("has-value");
                        } else {
                            textarea.classList.remove("has-value");
                        }
                        updateSingleDayHours(targetIdx);
                    }
                }
            });

            showToast(`检测到 Excel 整行 ${type.toUpperCase()} 刷卡数据，已自动分配填充并重新计算！`);
        }
    }

    function scrollToFocusElement(element) {
        const container = hoursTableContainer;
        const rect = element.getBoundingClientRect();
        const containerRect = container.getBoundingClientRect();

        if (rect.right > containerRect.right) {
            container.scrollBy({
                left: rect.right - containerRect.right + 100,
                behavior: "smooth"
            });
        } else if (rect.left < containerRect.left) {
            container.scrollBy({
                left: rect.left - containerRect.left - 100,
                behavior: "smooth"
            });
        }
    }

    // ==========================================
    // 6. 一键复制工时数据 (Tab 分割)
    // ==========================================
    function copyHoursToClipboard() {
        const hoursList = [];
        for (let i = 0; i < datesArray.length; i++) {
            const divOut = document.getElementById(`calc_hours_${i}`);
            if (divOut) {
                const val = divOut.textContent.trim();
                if (val === "/" || val === "") {
                    hoursList.push("");
                } else {
                    hoursList.push(val);
                }
            } else {
                hoursList.push("");
            }
        }

        const copyText = hoursList.join("\t");
        navigator.clipboard.writeText(copyText).then(() => {
            showToast("📋 计算工时复制成功！可以直接在 Excel 选中一整行进行粘贴。");
        }).catch(err => {
            console.error("复制失败: ", err);
            const tempInput = document.createElement("textarea");
            tempInput.value = copyText;
            document.body.appendChild(tempInput);
            tempInput.select();
            document.execCommand("copy");
            document.body.removeChild(tempInput);
            showToast("📋 计算工时已通过兼容通道写入剪贴板！");
        });
    }

    // ==========================================
    // 7. 事件绑定与工具控制
    // ==========================================
    yearSelect.addEventListener("change", renderTable);
    monthSelect.addEventListener("change", renderTable);
    
    resetBtn.addEventListener("click", () => {
        if (confirm("确定要清空全部刷卡数据与计算工时吗？")) {
            renderTable();
            showToast("🔄 数据已完全清空重置。");
        }
    });

    copyHoursBtn.addEventListener("click", copyHoursToClipboard);

    clearInputsBtn.addEventListener("click", () => {
        if (confirm("确定要清除这 30 天的所有刷卡时间吗？（每日工时将自动重置归零）")) {
            for (let i = 0; i < datesArray.length; i++) {
                const amInput = document.getElementById(`am_input_${i}`);
                const pmInput = document.getElementById(`pm_input_${i}`);
                if (amInput) {
                    amInput.value = "";
                    amInput.classList.remove("has-value");
                }
                if (pmInput) {
                    pmInput.value = "";
                    pmInput.classList.remove("has-value");
                }
                updateSingleDayHours(i);
            }
            showToast("🧹 所有每日刷卡记录已清除，工时已重置！");
        }
    });

    hoursScrollLeft.addEventListener("click", () => {
        hoursTableContainer.scrollBy({
            left: -240,
            behavior: "smooth"
        });
    });

    hoursScrollRight.addEventListener("click", () => {
        hoursTableContainer.scrollBy({
            left: 240,
            behavior: "smooth"
        });
    });

    let toastTimer = null;
    function showToast(message) {
        if (toastTimer) clearTimeout(toastTimer);
        toastNotice.textContent = message;
        toastNotice.classList.add("show");
        toastTimer = setTimeout(() => {
            toastNotice.classList.remove("show");
        }, 3000);
    }

    // 页面初始化渲染
    renderTable();
});
