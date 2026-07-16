document.addEventListener('DOMContentLoaded', () => {
    // 页面元素
    const workDaysInput = document.getElementById('workDaysInput');
    
    const salaryFileInput = document.getElementById('salaryFileInput');
    const salaryLabel = document.getElementById('salaryLabel');
    
    const attendanceFileInput = document.getElementById('attendanceFileInput');
    const attendanceDragZone = document.getElementById('attendanceDragZone');
    const attendanceFilePreview = document.getElementById('attendanceFilePreview');
    
    const adjustFileInput = document.getElementById('adjustFileInput');
    const adjustDragZone = document.getElementById('adjustDragZone');
    const adjustFilePreview = document.getElementById('adjustFilePreview');
    
    const calculateBtn = document.getElementById('calculateBtn');
    const exportBtn = document.getElementById('exportBtn');
    const resetTableBtn = document.getElementById('resetTableBtn');
    const addRowBtn = document.getElementById('addRowBtn');
    const tableBottomActions = document.getElementById('tableBottomActions');
    const archiveMonthSelect = document.getElementById('archiveMonthSelect');
    const archiveSaveBtn = document.getElementById('archiveSaveBtn');
    
    const summaryCards = document.getElementById('summaryCards');
    const sumNetPay = document.getElementById('sumNetPay');
    const countNormal = document.getElementById('countNormal');
    const countFreelancer = document.getElementById('countFreelancer');
    const sumOtPayment = document.getElementById('sumOtPayment');
    
    const tableTitle = document.getElementById('tableTitle');
    const tableSubTitle = document.getElementById('tableSubTitle');
    const tableHeaderRow = document.getElementById('tableHeaderRow');
    const salaryTableBody = document.getElementById('salaryTableBody');
    const searchBar = document.getElementById('searchBar');
    
    // 悬浮保存条
    const saveDbBanner = document.getElementById('saveDbBanner');
    const saveDbServerBtn = document.getElementById('saveDbServerBtn');
    const discardDbChangesBtn = document.getElementById('discardDbChangesBtn');

    // 全局数据状态
    let employeeData = [];      // 界面实时数据列表
    let originalDbData = [];    // 服务器已保存数据库备份
    let isSettleView = false;    // 标记是数据库管理视图(false)还是结算视图(true)
    let isHistoricalView = false; // 标记是否为只读历史账单查看模式
    let attendanceFileSelected = null;
    let searchQuery = '';        // 模糊查询搜索框关键字

    // 监听模糊查询搜索框
    searchBar.addEventListener('input', (e) => {
        searchQuery = e.target.value.toLowerCase().trim();
        renderTableBody();
    });

    // ==========================================
    // 1. 初始化拉取默认数据库
    // ==========================================
    loadDatabaseFromServer();
    loadArchiveList();

    function loadDatabaseFromServer() {
        fetch('/api/salary/db')
            .then(res => res.json())
            .then(data => {
                employeeData = data;
                originalDbData = JSON.parse(JSON.stringify(data)); // 深拷贝
                isSettleView = false;
                isHistoricalView = false;
                renderTable();
                updateTopStatsBanner(false);
                hideSaveBanner();
                
                // 配置状态恢复顶部算薪功能可见
                calculateBtn.style.display = 'inline-block';
                archiveSaveBtn.style.display = 'none';
                exportBtn.style.display = 'none';
                resetTableBtn.style.display = 'none';
            })
            .catch(err => {
                alert("加载数据库失败，请刷新重试: " + err.message);
            });
    }

    // ==========================================
    // 2. 表头与行渲染引擎
    // ==========================================
    function renderTable() {
        renderTableHeader();
        renderTableBody();
    }

    function renderTableHeader() {
        tableHeaderRow.innerHTML = '';
        
        let cols = [];
        if (!isSettleView) {
            // 数据库管理视图的表头
            cols = [
                "No.", "姓名", "人员类型", "IQAMA", "每日工时(h)",
                "基本工资 (SAR)", "绩效奖金 (SAR)", "住房补贴 (SAR)", "伙食补贴 (SAR)", "其他补贴 (SAR)",
                "银行IBAN账号", "开户银行", "备注 (Remark)", "操作"
            ];
            tableBottomActions.style.display = 'flex';
            tableTitle.textContent = "📋 GPEC 外籍人员工资配置数据库";
            tableSubTitle.textContent = "您可以在界面上直接修改工资或新增人员、标记离职；修改完毕后请点击下方保存至服务器";
            resetTableBtn.style.display = 'none';
        } else {
            // 结算工资视图的表头 (增加结算相关的黄色表头列)
            cols = [
                "No.", "姓名", "人员类型", "IQAMA", "每日正班(h)",
                "基本工资", "绩效奖金", "住房补贴", "伙食补贴", "其他补贴", "标准总工资",
                "应工时(h)", "实工时(h)", "加班(h)", "补发", "奖金", "加班费 (SAR)", "旷工天数", "请假天数", "缺勤扣减", "实发工资 (SAR)", "备注 (Remark)"
            ];
            tableBottomActions.style.display = 'none';
            tableTitle.textContent = "📊 GPEC 外籍人员月度薪酬核算结算单";
            tableSubTitle.textContent = "这是结合考勤算出的最终结算表格。您仍可编辑基本工资、绩效或补贴、请假天数进行实时重算";
            resetTableBtn.style.display = 'inline-block';
        }

        cols.forEach(col => {
            const th = document.createElement('th');
            th.textContent = col;
            
            // 为结算相关的列进行特殊的背景色标注
            if (isSettleView && [
                "应工时(h)", "实工时(h)", "加班(h)", "补发", "奖金", "加班费 (SAR)", "旷工天数", "请假天数", "缺勤扣减", "实发工资 (SAR)"
            ].includes(col)) {
                th.classList.add('settle-col-th');
            }
            tableHeaderRow.appendChild(th);
        });
    }

    function renderTableBody() {
        salaryTableBody.innerHTML = '';
        
        // 只读历史账单模式下，禁用一切输入
        const inputDisabled = isHistoricalView ? 'disabled' : '';
        
        // 进行本地搜索过滤
        const filteredEmployees = employeeData.filter(emp => {
            const nameStr = String(emp.name || '').toLowerCase();
            const iqamaStr = String(emp.iqama || '').toLowerCase();
            return nameStr.includes(searchQuery) || iqamaStr.includes(searchQuery);
        });

        if (filteredEmployees.length === 0) {
            const tr = document.createElement('tr');
            tr.innerHTML = `<td colspan="30" style="padding: 30px; text-align: center; color: var(--text-muted);">暂无匹配的员工数据</td>`;
            salaryTableBody.appendChild(tr);
            return;
        }

        filteredEmployees.forEach((emp) => {
            const index = emp.no - 1; // 在原始数组中的绝对索引
            const tr = document.createElement('tr');
            tr.setAttribute('data-index', index);
            if (emp.type === 'Freelancer') {
                tr.classList.add('freelancer-row');
            }

            if (!isSettleView) {
                // 1. 渲染数据库管理视图行 (GPEC正常 改为 GPEC)
                tr.innerHTML = `
                    <td>${emp.no}</td>
                    <td><input type="text" class="table-input table-input-left edit-db-field" data-index="${index}" data-field="name" value="${emp.name || ''}" ${inputDisabled}></td>
                    <td>
                        <select class="table-input edit-db-field" data-index="${index}" data-field="type" style="width: 100px;" ${inputDisabled}>
                            <option value="" ${!emp.type ? 'selected' : ''}>GPEC</option>
                            <option value="Freelancer" ${emp.type === 'Freelancer' ? 'selected' : ''}>Freelancer</option>
                        </select>
                    </td>
                    <td><input type="text" class="table-input edit-db-field" data-index="${index}" data-field="iqama" value="${emp.iqama || ''}" style="width: 100px;" ${inputDisabled}></td>
                    <td><input type="number" class="table-input edit-db-field" data-index="${index}" data-field="normal_h" value="${emp.normal_h || 10}" min="6" max="12" ${inputDisabled}></td>
                    <td><input type="number" class="table-input edit-db-field" data-index="${index}" data-field="basic" value="${emp.basic || 0}" step="100" ${inputDisabled}></td>
                    <td><input type="number" class="table-input edit-db-field" data-index="${index}" data-field="performance" value="${emp.performance || 0}" step="50" ${inputDisabled}></td>
                    <td><input type="number" class="table-input edit-db-field" data-index="${index}" data-field="housing" value="${emp.housing || 0}" step="50" ${inputDisabled}></td>
                    <td><input type="number" class="table-input edit-db-field" data-index="${index}" data-field="food" value="${emp.food || 0}" step="50" ${inputDisabled}></td>
                    <td><input type="number" class="table-input edit-db-field" data-index="${index}" data-field="other" value="${emp.other || 0}" step="50" ${inputDisabled}></td>
                    <td><input type="text" class="table-input edit-db-field table-input-left" data-index="${index}" data-field="iban" value="${emp.iban || ''}" style="width: 160px;" ${inputDisabled}></td>
                    <td><input type="text" class="table-input edit-db-field table-input-left" data-index="${index}" data-field="bank_name" value="${emp.bank_name || ''}" style="width: 100px;" ${inputDisabled}></td>
                    <td><input type="text" class="table-input edit-db-field table-input-left" data-index="${index}" data-field="remark" value="${emp.remark || ''}" style="width: 140px;" ${inputDisabled}></td>
                    <td><button class="btn-delete-row" data-index="${index}" ${inputDisabled}>🗑️ 离职</button></td>
                `;
            } else {
                // 2. 渲染结算工资视图行 (GPEC正常 改为 GPEC)
                const otClass = emp.ot_payment < 0 ? 'negative-val' : emp.ot_payment > 0 ? 'positive-val' : '';
                const netClass = emp.net_pay < 0 ? 'negative-val' : '';

                tr.innerHTML = `
                    <td>${emp.no}</td>
                    <td><strong>${emp.name}</strong></td>
                    <td>
                        <span class="${emp.type === 'Freelancer' ? 'freelancer-badge' : 'normal-badge'}">
                            ${emp.type || 'GPEC'}
                        </span>
                    </td>
                    <td><code>${emp.iqama}</code></td>
                    <td>${emp.normal_h}</td>
                    
                    <td><input type="number" class="table-input edit-settle-field" data-index="${index}" data-field="basic" value="${emp.basic}" step="100" ${inputDisabled}></td>
                    <td><input type="number" class="table-input edit-settle-field" data-index="${index}" data-field="performance" value="${emp.performance}" step="50" ${inputDisabled}></td>
                    <td><input type="number" class="table-input edit-settle-field" data-index="${index}" data-field="housing" value="${emp.housing}" step="50" ${inputDisabled}></td>
                    <td><input type="number" class="table-input edit-settle-field" data-index="${index}" data-field="food" value="${emp.food}" step="50" ${inputDisabled}></td>
                    <td><input type="number" class="table-input edit-settle-field" data-index="${index}" data-field="other" value="${emp.other}" step="50" ${inputDisabled}></td>
                    <td class="td-total-salary">${emp.total_salary.toFixed(2)}</td>
                    
                    <td class="settle-col-td td-should-h">${emp.should_h}</td>
                    <td class="settle-col-td">${emp.actual_h}</td>
                    <td class="settle-col-td td-ot-h">${emp.ot_h >= 0 ? '+' + emp.ot_h : emp.ot_h}</td>
                    
                    <td class="settle-col-td"><input type="number" class="table-input edit-settle-field" data-index="${index}" data-field="backpay" value="${emp.backpay}" step="10" ${inputDisabled}></td>
                    <td class="settle-col-td"><input type="number" class="table-input edit-settle-field" data-index="${index}" data-field="bonus" value="${emp.bonus}" step="10" ${inputDisabled}></td>
                    <td class="settle-col-td td-ot-payment ${otClass}">${emp.ot_payment.toFixed(2)}</td>
                    
                    <td class="settle-col-td"><input type="number" class="table-input edit-settle-field" data-index="${index}" data-field="absent_days" value="${emp.absent_days || 0}" step="0.5" style="width: 50px;" ${inputDisabled}></td>
                    <td class="settle-col-td"><input type="number" class="table-input edit-settle-field" data-index="${index}" data-field="leave_days" value="${emp.leave_days || 0}" step="0.5" style="width: 50px;" ${inputDisabled}></td>
                    <td class="settle-col-td td-abs-deduction">${emp.abs_deduction.toFixed(2)}</td>
                    <td class="settle-col-td td-net-pay ${netClass}">${emp.net_pay.toFixed(2)}</td>
                    <td><input type="text" class="table-input edit-settle-field table-input-left" data-index="${index}" data-field="remark" value="${emp.remark || ''}" style="width: 140px;" ${inputDisabled}></td>
                `;
            }
            
            salaryTableBody.appendChild(tr);
        });

        // 绑定删除（离职）按钮
        document.querySelectorAll('.btn-delete-row').forEach(btn => {
            btn.addEventListener('click', (e) => {
                const idx = parseInt(e.target.dataset.index);
                if (confirm(`确认要将员工 【${employeeData[idx].name || '未命名'}】 标记为离职并从数据库删除吗？`)) {
                    employeeData.splice(idx, 1);
                    // 重新排列 No.
                    employeeData.forEach((emp, i) => emp.no = i + 1);
                    renderTableBody();
                    checkDbChanges();
                }
            });
        });

        // 绑定数据库编辑事件
        document.querySelectorAll('.edit-db-field').forEach(input => {
            input.addEventListener('change', (e) => {
                const idx = parseInt(e.target.dataset.index);
                const field = e.target.dataset.field;
                let val = e.target.value;
                if (['normal_h', 'basic', 'performance', 'housing', 'food', 'other'].includes(field)) {
                    val = parseFloat(val) || 0;
                }
                employeeData[idx][field] = val;
                checkDbChanges();
            });
        });

        // 绑定结算编辑事件
        document.querySelectorAll('.edit-settle-field').forEach(input => {
            input.addEventListener('input', (e) => {
                const idx = parseInt(e.target.dataset.index);
                const field = e.target.dataset.field;
                const val = parseFloat(e.target.value) || 0;
                handleSettleCellChange(idx, field, val);
            });
        });

        // 追加合计行
        appendTotalRow();
    }

    // ==========================================
    // 3. 追加合计行与数据统计
    // ==========================================
    function appendTotalRow() {
        const totalTr = document.createElement('tr');
        totalTr.className = 'total-row';
        salaryTableBody.appendChild(totalTr);

        // 重新获取已过滤的列表，用于计算合计
        const filtered = employeeData.filter(emp => {
            const nameStr = String(emp.name || '').toLowerCase();
            const iqamaStr = String(emp.iqama || '').toLowerCase();
            return nameStr.includes(searchQuery) || iqamaStr.includes(searchQuery);
        });

        const label = searchQuery ? "合计 (已筛选)" : "合计 (Totals)";

        if (!isSettleView) {
            let sumBasic = 0, sumPerf = 0, sumHousing = 0, sumFood = 0, sumOther = 0;
            filtered.forEach(emp => {
                sumBasic += emp.basic || 0;
                sumPerf += emp.performance || 0;
                sumHousing += emp.housing || 0;
                sumFood += emp.food || 0;
                sumOther += emp.other || 0;
            });
            totalTr.innerHTML = `
                <td>-</td>
                <td><strong>${label}</strong></td>
                <td>-</td>
                <td>-</td>
                <td>-</td>
                <td>-</td>
                <td>${sumBasic.toFixed(2)}</td>
                <td>${sumPerf.toFixed(2)}</td>
                <td>${sumHousing.toFixed(2)}</td>
                <td>${sumFood.toFixed(2)}</td>
                <td>${sumOther.toFixed(2)}</td>
                <td>-</td>
                <td>-</td>
            `;
        } else {
            let sumBasic = 0, sumPerf = 0, sumHousing = 0, sumFood = 0, sumOther = 0, sumTotalSal = 0;
            let sumShouldH = 0, sumActualH = 0, sumOtH = 0, sumBackpay = 0, sumBonus = 0, sumOtPay = 0;
            let sumAbsent = 0, sumLeave = 0, sumAbsDeduct = 0, sumNetPayVal = 0;

            filtered.forEach(emp => {
                sumBasic += emp.basic;
                sumPerf += emp.performance;
                sumHousing += emp.housing;
                sumFood += emp.food;
                sumOther += emp.other;
                sumTotalSal += emp.total_salary;
                sumShouldH += emp.should_h;
                sumActualH += emp.actual_h;
                sumOtH += emp.ot_h;
                sumBackpay += emp.backpay;
                sumBonus += emp.bonus;
                sumOtPay += emp.ot_payment;
                sumAbsent += emp.absent_days || 0;
                sumLeave += emp.leave_days || 0;
                sumAbsDeduct += emp.abs_deduction;
                sumNetPayVal += emp.net_pay;
            });

            const otClass = sumOtPay < 0 ? 'negative-val' : sumOtPay > 0 ? 'positive-val' : '';
            totalTr.innerHTML = `
                <td>-</td>
                <td><strong>${label}</strong></td>
                <td>-</td>
                <td>-</td>
                <td>-</td>
                <td>${sumBasic.toFixed(2)}</td>
                <td>${sumPerf.toFixed(2)}</td>
                <td>${sumHousing.toFixed(2)}</td>
                <td>${sumFood.toFixed(2)}</td>
                <td>${sumOther.toFixed(2)}</td>
                <td>${sumTotalSal.toFixed(2)}</td>
                <td class="settle-col-td">${sumShouldH}</td>
                <td class="settle-col-td">${sumActualH}</td>
                <td class="settle-col-td">${sumOtH >= 0 ? '+' + sumOtH : sumOtH}</td>
                <td class="settle-col-td">${sumBackpay.toFixed(2)}</td>
                <td class="settle-col-td">${sumBonus.toFixed(2)}</td>
                <td class="settle-col-td ${otClass}">${sumOtPay.toFixed(2)}</td>
                <td class="settle-col-td">${sumAbsent}</td>
                <td class="settle-col-td">${sumLeave}</td>
                <td class="settle-col-td">${sumAbsDeduct.toFixed(2)}</td>
                <td class="settle-col-td">${sumNetPayVal.toFixed(2)}</td>
                <td>-</td>
            `;
        }
    }

    // ==========================================
    // 4. 新增员工与离职删除交互
    // ==========================================
    addRowBtn.addEventListener('click', () => {
        const nextNo = employeeData.length + 1;
        const newEmp = {
            "no": nextNo,
            "name": "新员工",
            "type": "",
            "iqama": "",
            "position": "Helper",
            "normal_h": 10,
            "basic": 0.0,
            "performance": 0.0,
            "housing": 0.0,
            "food": 0.0,
            "other": 0.0,
            "iban": "",
            "bank_name": "",
            "backpay": 0.0,
            "bonus": 0.0
        };
        employeeData.push(newEmp);
        renderTableBody();
        checkDbChanges();
        
        // 自动聚焦到新增行的姓名输入框
        const inputs = salaryTableBody.querySelectorAll('tr[data-index="' + (employeeData.length - 1) + '"] input');
        if (inputs.length > 0) {
            inputs[0].focus();
            inputs[0].select();
        }
    });

    // 检查前端数据相对于原始数据库是否有变化
    function checkDbChanges() {
        const hasChanged = JSON.stringify(employeeData) !== JSON.stringify(originalDbData);
        if (hasChanged) {
            saveDbBanner.style.display = 'flex';
        } else {
            hideSaveBanner();
        }
    }

    function hideSaveBanner() {
        saveDbBanner.style.display = 'none';
    }

    // 同步到服务器
    saveDbServerBtn.addEventListener('click', () => {
        fetch('/api/salary/db/update', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(employeeData)
        })
        .then(res => res.json())
        .then(data => {
            if (data.success) {
                alert(`🎉 数据库同步成功！共保存 ${data.count} 名员工信息。`);
                originalDbData = JSON.parse(JSON.stringify(employeeData));
                hideSaveBanner();
            } else {
                alert("保存失败: " + data.error);
            }
        })
        .catch(err => {
            alert("同步出错: " + err.message);
        });
    });

    // 放弃数据库修改
    discardDbChangesBtn.addEventListener('click', () => {
        if (confirm("确认要放弃所有未保存的新增或修改吗？")) {
            employeeData = JSON.parse(JSON.stringify(originalDbData));
            renderTable();
            hideSaveBanner();
        }
    });

    // ==========================================
    // 5. 导入人员默认配置与拖拽上传行为
    // ==========================================
    
    // 初始化拖拽区域通用处理函数
    function initDragZone(zoneEl, inputEl, previewEl, callback) {
        // 点击触发
        zoneEl.addEventListener('click', () => inputEl.click());
        
        // 文件选择变更
        inputEl.addEventListener('change', (e) => {
            if (e.target.files.length > 0) {
                const file = e.target.files[0];
                previewEl.textContent = `📄 ${file.name}`;
                callback(file);
            }
        });
        
        // 拖拽高亮样式切换
        ['dragenter', 'dragover'].forEach(eventName => {
            zoneEl.addEventListener(eventName, (e) => {
                e.preventDefault();
                e.stopPropagation();
                zoneEl.classList.add('dragover');
            }, false);
        });
        
        ['dragleave', 'drop'].forEach(eventName => {
            zoneEl.addEventListener(eventName, (e) => {
                e.preventDefault();
                e.stopPropagation();
                zoneEl.classList.remove('dragover');
            }, false);
        });
        
        // 释放文件
        zoneEl.addEventListener('drop', (e) => {
            const dt = e.dataTransfer;
            const files = dt.files;
            if (files.length > 0) {
                const file = files[0];
                previewEl.textContent = `📄 ${file.name}`;
                callback(file);
            }
        }, false);
    }

    // 绑定考勤表拖拽框
    initDragZone(attendanceDragZone, attendanceFileInput, attendanceFilePreview, (file) => {
        attendanceFileSelected = file;
        calculateBtn.disabled = false;
        // 如果用户拖入了考勤表，自动触发高亮提示，让界面更智能
        calculateBtn.classList.add('pulse-glow');
    });

    // 绑定特殊调整表拖拽框
    initDragZone(adjustDragZone, adjustFileInput, adjustFilePreview, (file) => {
        uploadAdjustFile(file);
    });

    function uploadAdjustFile(file) {
        const formData = new FormData();
        formData.append('adjust_file', file);
        
        fetch('/api/salary/adjust/import', {
            method: 'POST',
            body: formData
        })
        .then(res => res.json())
        .then(data => {
            if (data.success) {
                alert(`🎉 成功导入特殊调整金额！共匹配并回填了 ${data.match_count} 名员工的补发与扣除金额。请预览表格后点击底部保存同步。`);
                employeeData = data.employees;
                renderTable();
                checkDbChanges();
            } else {
                alert("导入调整表失败: " + data.error);
            }
        })
        .catch(err => alert("请求出错: " + err.message));
    }

    // 数据库配置导入（大表底部）
    salaryFileInput.addEventListener('change', (e) => {
        if (e.target.files.length > 0) {
            const file = e.target.files[0];
            salaryLabel.textContent = `📁 导入中: ${file.name.slice(0, 10)}...`;
            
            if (confirm(`确认要上传并覆盖当前服务器上的默认人员工资配置数据库吗？`)) {
                uploadInitialDatabase(file);
            } else {
                salaryLabel.textContent = `📁 导入人员默认薪资表`;
            }
        }
    });

    function uploadInitialDatabase(file) {
        const formData = new FormData();
        formData.append('salary_file', file);
        formData.append('work_days', workDaysInput.value);
        
        fetch('/api/salary/calculate', {
            method: 'POST',
            body: formData
        })
        .then(res => res.json())
        .then(data => {
            if (data.success) {
                const strippedDb = data.employees.map(emp => ({
                    "no": emp.no,
                    "name": emp.name,
                    "type": emp.type,
                    "iqama": emp.iqama,
                    "position": emp.position,
                    "normal_h": emp.normal_h,
                    "basic": emp.basic,
                    "performance": emp.performance,
                    "housing": emp.housing,
                    "food": emp.food,
                    "other": emp.other,
                    "iban": emp.iban,
                    "bank_name": emp.bank_name,
                    "backpay": emp.backpay,
                    "bonus": emp.bonus,
                    "remark": emp.remark || ""
                }));
                
                fetch('/api/salary/db/update', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify(strippedDb)
                })
                .then(r => r.json())
                .then(resDb => {
                    if (resDb.success) {
                        alert("🎉 初始人员默认薪资库已成功解析并设定为默认数据库！");
                        salaryLabel.textContent = `📁 导入人员默认薪资表`;
                        loadDatabaseFromServer();
                    }
                });
            } else {
                alert("解析出错: " + data.error);
                salaryLabel.textContent = `📁 导入人员默认薪资表`;
            }
        })
        .catch(err => {
            alert("请求出错: " + err.message);
            salaryLabel.textContent = `📁 导入人员默认薪资表`;
        });
    }

    // 放弃本次结算回到数据库大表视图
    resetTableBtn.addEventListener('click', () => {
        // 如果处于历史查看，重置下拉列表并退回默认
        archiveMonthSelect.value = 'current';
        isHistoricalView = false;
        isSettleView = false;
        attendanceFileSelected = null;
        attendanceFilePreview.textContent = '';
        adjustFilePreview.textContent = '';
        calculateBtn.disabled = true;
        calculateBtn.classList.remove('pulse-glow');
        resetTableBtn.textContent = '🔄 放弃结算';
        archiveSaveBtn.style.display = 'none';
        
        loadDatabaseFromServer();
        summaryCards.style.display = 'none';
        exportBtn.style.display = 'none';
    });

    // ==========================================
    // 6. 开始核算薪酬逻辑
    // ==========================================
    calculateBtn.addEventListener('click', () => {
        startCalculation(false);
    });

    function startCalculation(isDemo) {
        const formData = new FormData();
        formData.append('work_days', workDaysInput.value);
        if (isDemo) {
            formData.append('is_demo', 'true');
        } else if (attendanceFileSelected) {
            formData.append('attendance_file', attendanceFileSelected);
        }

        fetch('/api/salary/calculate', {
            method: 'POST',
            body: formData
        })
        .then(res => res.json())
        .then(data => {
            if (data.success) {
                employeeData = data.employees;
                isSettleView = true;
                renderTable();
                
                // 更新统计卡片
                updateTopStatsBanner(true, data.summary);
                summaryCards.style.display = 'grid';
                
                // 显示导出按钮和归档本月按钮
                exportBtn.style.display = 'inline-block';
                archiveSaveBtn.style.display = 'inline-block';
                
                alert("🎉 工资考勤结算测算完成！表格已展开考勤结算列。如有需要，可在左侧点击“🔒 归档本月”进行归档存盘。");
            } else {
                alert("核算失败: " + data.error);
            }
        })
        .catch(err => alert("服务器错误: " + err.message));
    }

    // 放弃本次结算回到数据库大表视图
    resetTableBtn.addEventListener('click', () => {
        if (confirm("确认放弃本次测算出的工资结果，回到人员数据库配置表吗？")) {
            loadDatabaseFromServer();
            exportBtn.style.display = 'none';
            summaryCards.style.display = 'none';
            
            // 清空考勤文件选中状态
            attendanceFileInput.value = '';
            attendanceFileSelected = null;
            attendanceLabel.textContent = `📅 导入当月考勤汇总表`;
            attendanceLabel.classList.remove('file-selected-badge');
            calculateBtn.disabled = true;
        }
    });

    // ==========================================
    // 7. 结算模式下前端瞬间联动重算
    // ==========================================
    function handleSettleCellChange(index, field, value) {
        const emp = employeeData[index];
        emp[field] = value;

        const D = parseFloat(workDaysInput.value) || 26;
        const H = parseFloat(emp.normal_h) || 10;
        
        // 1. 标准工时
        emp.should_h = D * H;
        
        // 2. 加班工时
        emp.ot_h = emp.actual_h - emp.should_h;
        
        // 3. 加班费与加班时薪
        const otRate = (emp.basic + emp.performance) / emp.should_h;
        emp.ot_payment = Math.round(otRate * emp.ot_h * 100) / 100;

        // 4. 标准总工资
        emp.total_salary = emp.basic + emp.performance + emp.housing + emp.food + emp.other;

        // 5. 扣减项计算（Absent只扣Food，Leave扣Housing+Food）
        const absDeduct = Math.round(((emp.absent_days || 0) / D) * emp.food * 100) / 100;
        const lvDeduct = Math.round(((emp.leave_days || 0) / D) * (emp.housing + emp.food) * 100) / 100;
        emp.abs_deduction = Math.round((absDeduct + lvDeduct) * 100) / 100;

        // 6. 实发工资
        emp.net_pay = Math.round((emp.total_salary + emp.backpay + emp.bonus + emp.ot_payment - emp.abs_deduction) * 100) / 100;

        // 局部更新这行数据在 HTML 上的显示
        const row = document.querySelector(`tr[data-index="${index}"]`);
        if (row) {
            row.querySelector('.td-should-h').textContent = emp.should_h;
            row.querySelector('.td-ot-h').textContent = emp.ot_h >= 0 ? `+${emp.ot_h}` : emp.ot_h;
            
            const otPayTd = row.querySelector('.td-ot-payment');
            otPayTd.textContent = emp.ot_payment.toFixed(2);
            otPayTd.className = 'td-ot-payment settle-col-td ' + (emp.ot_payment < 0 ? 'negative-val' : emp.ot_payment > 0 ? 'positive-val' : '');

            row.querySelector('.td-total-salary').textContent = emp.total_salary.toFixed(2);
            row.querySelector('.td-abs-deduction').textContent = emp.abs_deduction.toFixed(2);
            
            const netPayTd = row.querySelector('.td-net-pay');
            netPayTd.textContent = emp.net_pay.toFixed(2);
            netPayTd.className = 'td-net-pay settle-col-td ' + (emp.net_pay < 0 ? 'negative-val' : '');
        }

        // 重算底部合计行和统计卡片
        updateTopStatsBanner(true);
        appendTotalRow();
    }

    function updateTopStatsBanner(show, summary = null) {
        if (!show) {
            summaryCards.style.display = 'none';
            return;
        }

        let sumNet = 0, sumOt = 0, cNormal = 0, cFreelance = 0;
        if (summary) {
            sumNet = summary.sum_net_pay;
            sumOt = summary.sum_ot_payment;
            cNormal = summary.count_normal;
            cFreelance = summary.count_freelancer;
        } else {
            employeeData.forEach(emp => {
                sumNet += emp.net_pay;
                sumOt += emp.ot_payment;
                if (emp.type === 'Freelancer') {
                    cFreelance++;
                } else {
                    cNormal++;
                }
            });
        }

        sumNetPay.textContent = sumNet.toLocaleString('zh-CN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
        sumOtPayment.textContent = sumOt.toLocaleString('zh-CN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
        countNormal.textContent = cNormal;
        countFreelancer.textContent = cFreelance;

        if (sumOt < 0) {
            sumOtPayment.classList.add('negative-val');
        } else {
            sumOtPayment.classList.remove('negative-val');
        }
    }

    // ==========================================
    // 8. 导出带公式 Excel 工资表
    // ==========================================
    exportBtn.addEventListener('click', () => {
        fetch('/api/salary/export', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
                work_days: parseInt(workDaysInput.value) || 26,
                employees: employeeData
            })
        })
        .then(res => {
            if (!res.ok) throw new Error('导出网络错误');
            return res.blob();
        })
        .then(blob => {
            const url = window.URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.href = url;
            a.download = `GPEC外籍员工工资表_${new Date().toISOString().slice(0, 10)}.xlsx`;
            document.body.appendChild(a);
            a.click();
            document.body.removeChild(a);
            window.URL.revokeObjectURL(url);
        })
        .catch(err => alert("导出 Excel 失败: " + err.message));
    });

    // ==========================================
    // 9. 历史账单归档与切换逻辑补全
    // ==========================================

    archiveMonthSelect.addEventListener('change', (e) => {
        const val = e.target.value;
        if (val === 'current') {
            isHistoricalView = false;
            isSettleView = false;
            attendanceFileSelected = null;
            attendanceFilePreview.textContent = '';
            adjustFilePreview.textContent = '';
            calculateBtn.disabled = true;
            calculateBtn.classList.remove('pulse-glow');
            resetTableBtn.textContent = '🔄 放弃结算';
            
            loadDatabaseFromServer();
            summaryCards.style.display = 'none';
            exportBtn.style.display = 'none';
        } else {
            isHistoricalView = true;
            isSettleView = true;
            loadArchiveData(val);
        }
    });

    function loadArchiveList() {
        fetch('/api/salary/archive/list')
            .then(res => res.json())
            .then(data => {
                archiveMonthSelect.innerHTML = '<option value="current">当前默认配置</option>';
                data.forEach(month => {
                    const opt = document.createElement('option');
                    opt.value = month;
                    opt.textContent = month;
                    archiveMonthSelect.appendChild(opt);
                });
            })
            .catch(err => console.error("加载归档月份列表失败:", err));
    }

    function loadArchiveData(monthName) {
        fetch(`/api/salary/archive/load?month=${encodeURIComponent(monthName)}`)
            .then(res => res.json())
            .then(data => {
                if (data.success) {
                    employeeData = data.employees;
                    workDaysInput.value = data.work_days;
                    
                    renderTable();
                    updateTopStatsBanner(true);
                    summaryCards.style.display = 'grid';
                    
                    tableTitle.textContent = `📊 GPEC 外籍人员月度薪酬历史账单 - ${monthName}`;
                    tableSubTitle.textContent = "当前处于历史只读查看模式。您只能预览和重新导出该版本 Excel，无法进行任何二次篡改修改。";
                    
                    tableBottomActions.style.display = 'none';
                    hideSaveBanner();
                    
                    calculateBtn.style.display = 'none';
                    archiveSaveBtn.style.display = 'none';
                    exportBtn.style.display = 'inline-block';
                    resetTableBtn.style.display = 'inline-block';
                    resetTableBtn.textContent = '🔙 返回配置库';
                } else {
                    alert("加载账单存档失败: " + data.error);
                }
            })
            .catch(err => alert("请求存档数据出错: " + err.message));
    }

    archiveSaveBtn.addEventListener('click', () => {
        if (!isSettleView || isHistoricalView) return;
        
        const defaultName = "2026年6月";
        const monthName = prompt("📝 请输入本期算薪存档的月份名称（以后将作为查询选项）：", defaultName);
        if (!monthName || !monthName.trim()) {
            return;
        }
        
        const payload = {
            "month_name": monthName.trim(),
            "work_days": parseInt(workDaysInput.value) || 26,
            "employees": employeeData
        };
        
        fetch('/api/salary/archive/save', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(payload)
        })
        .then(res => res.json())
        .then(data => {
            if (data.success) {
                alert(`🔒 恭喜，${data.month_name} 薪资账单已成功锁定存档并存入系统！`);
                
                fetch('/api/salary/archive/list')
                    .then(r => r.json())
                    .then(monthList => {
                        archiveMonthSelect.innerHTML = '<option value="current">当前默认配置</option>';
                        monthList.forEach(m => {
                            const opt = document.createElement('option');
                            opt.value = m;
                            opt.textContent = m;
                            if (m === data.month_name) {
                                opt.selected = true;
                            }
                            archiveMonthSelect.appendChild(opt);
                        });
                        
                        isHistoricalView = true;
                        isSettleView = true;
                        loadArchiveData(data.month_name);
                    });
            } else {
                alert("归档失败: " + data.error);
            }
        })
        .catch(err => alert("归档请求出错: " + err.message));
    });
});
