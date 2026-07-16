import React, { useState, useMemo } from 'react';
import { 
  FileSpreadsheet, 
  Upload, 
  Plus, 
  Trash2, 
  DollarSign, 
  BarChart4, 
  TableProperties,
  ArrowRight,
  Download,
  Lock
} from 'lucide-react';
import { 
  BarChart, 
  Bar, 
  LineChart, 
  Line, 
  PieChart, 
  Pie, 
  Cell, 
  XAxis, 
  YAxis, 
  CartesianGrid, 
  Tooltip, 
  Legend, 
  ResponsiveContainer 
} from 'recharts';
import ExcelJS from 'exceljs';

const PAYMENT_TYPES = ['Company IQAMA', 'Freelancer', 'Cash'];
const COLORS = ['#0284c7', '#f97316', '#10b981', '#f59e0b', '#8b5cf6', '#ec4899', '#3b82f6'];

export default function Salary({ 
  personnelList, 
  salaryList, 
  isLoggedIn,
  onRequireLogin,
  onSaveSalary, 
  onDeleteSalary,
  addToast
}) {
  const [activeSubTab, setActiveSubTab] = useState('charts'); // 'charts' | 'table'

  // 表格筛选状态
  const [filterMonth, setFilterMonth] = useState('All');
  const [filterPayType, setFilterPayType] = useState('All');
  const [searchTerm, setSearchTerm] = useState('');

  // 新增薪资表单状态
  const [newSalary, setNewSalary] = useState({
    iqama: '',
    month: new Date().toISOString().slice(0, 7), // 2026-07
    amount: '',
    paymentType: 'Company IQAMA'
  });

  // 1. 根据月份计算周期：上月16日至本月15日
  const calculateCycle = (monthStr) => {
    if (!monthStr) return '';
    const [year, month] = monthStr.split('-').map(Number);
    
    // 上月
    let prevYear = year;
    let prevMonth = month - 1;
    if (prevMonth === 0) {
      prevMonth = 12;
      prevYear = year - 1;
    }
    
    const prevMonthPad = String(prevMonth).padStart(2, '0');
    const currMonthPad = String(month).padStart(2, '0');
    
    return `${prevYear}-${prevMonthPad}-16至${year}-${currMonthPad}-15`;
  };

  // 动态计算周期以在 UI 中预览
  const calculatedCyclePreview = useMemo(() => {
    return calculateCycle(newSalary.month);
  }, [newSalary.month]);

  // 所有唯一的月份列表，用于下拉过滤
  const months = useMemo(() => {
    const list = salaryList.map(s => s.month).filter(Boolean);
    return ['All', ...new Set(list)].sort().reverse();
  }, [salaryList]);

  // 2. 匹配已有员工名字以辅助薪资录入
  const dbPersonMap = useMemo(() => {
    const map = new Map();
    personnelList.forEach(p => {
      map.set(p.iqama, p);
    });
    return map;
  }, [personnelList]);

  // 匹配并过滤后的薪资明细数据
  const enrichedSalaryList = useMemo(() => {
    return salaryList.map(s => {
      const person = dbPersonMap.get(s.iqama);
      return {
        ...s,
        name: s.name || (person ? person.name : '未知人员'),
        company: person ? person.company : '未知公司',
        department: person ? person.department : '未知部门',
        position: person ? person.position : '未知职位'
      };
    });
  }, [salaryList, dbPersonMap]);

  // 明细台账表格的筛选过滤
  const filteredSalaryList = useMemo(() => {
    return enrichedSalaryList.filter(item => {
      const matchesMonth = filterMonth === 'All' || item.month === filterMonth;
      const matchesType = filterPayType === 'All' || item.paymentType === filterPayType;
      const matchesSearch = 
        item.name.toLowerCase().includes(searchTerm.toLowerCase()) ||
        item.iqama.toLowerCase().includes(searchTerm.toLowerCase()) ||
        item.company.toLowerCase().includes(searchTerm.toLowerCase()) ||
        item.department.toLowerCase().includes(searchTerm.toLowerCase());
      
      return matchesMonth && matchesType && matchesSearch;
    });
  }, [enrichedSalaryList, filterMonth, filterPayType, searchTerm]);

  // ================= 3. 看板汇总统计数据准备 =================
  const chartsData = useMemo(() => {
    // 按公司汇总
    const companyMap = {};
    // 按部门汇总
    const deptMap = {};
    // 按工资类型汇总
    const typeMap = {};
    // 按月份趋势汇总
    const monthMap = {};

    enrichedSalaryList.forEach(item => {
      const amount = Number(item.amount) || 0;
      
      // 公司
      companyMap[item.company] = (companyMap[item.company] || 0) + amount;
      // 部门
      deptMap[item.department] = (deptMap[item.department] || 0) + amount;
      // 发放类型
      typeMap[item.paymentType] = (typeMap[item.paymentType] || 0) + amount;
      // 月份
      monthMap[item.month] = (monthMap[item.month] || 0) + amount;
    });

    const companyData = Object.keys(companyMap).map(key => ({ name: key, 薪资支出: companyMap[key] }));
    const deptData = Object.keys(deptMap).map(key => ({ name: key, 薪资支出: deptMap[key] }));
    const typeData = Object.keys(typeMap).map(key => ({ name: key, value: typeMap[key] }));
    const monthTrendData = Object.keys(monthMap).sort().map(key => ({ month: key, 总支出: monthMap[key] }));

    // 计算关键指标
    const totalAmount = enrichedSalaryList.reduce((acc, curr) => acc + (Number(curr.amount) || 0), 0);
    const avgSalary = enrichedSalaryList.length > 0 ? (totalAmount / enrichedSalaryList.length) : 0;
    const currentMonthStr = new Date().toISOString().slice(0, 7);
    const currentMonthAmount = enrichedSalaryList
      .filter(item => item.month === currentMonthStr)
      .reduce((acc, curr) => acc + (Number(curr.amount) || 0), 0);

    return { companyData, deptData, typeData, monthTrendData, totalAmount, avgSalary, currentMonthAmount };
  }, [enrichedSalaryList]);

  // 4. Excel 下载薪资模板
  const downloadTemplate = async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('薪资批量导入模版');

    sheet.columns = [
      { header: 'IQAMA (员工唯一标识) *', key: 'iqama', width: 25 },
      { header: '员工姓名 (可选)', key: 'name', width: 15 },
      { header: '工资月份 (格式如: YYYY-MM) *', key: 'month', width: 20 },
      { header: '实发金额 (SAR) *', key: 'amount', width: 15 },
      { header: '发放类型 (Company IQAMA / Freelancer / Cash) *', key: 'paymentType', width: 30 }
    ];

    const headerRow = sheet.getRow(1);
    headerRow.height = 24;
    headerRow.eachCell(cell => {
      cell.font = { name: 'Microsoft YaHei', bold: true, size: 10, color: { argb: 'FF333333' } };
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FFD3ECD3' } // 淡绿色表头
      };
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
    });

    sheet.views = [{ state: 'frozen', ySplit: 1 }];

    // 填充示例
    sheet.addRow({
      iqama: 'IQAMA10001',
      name: '张三',
      month: '2026-07',
      amount: 4500.50,
      paymentType: 'Company IQAMA'
    });
    sheet.addRow({
      iqama: 'IQAMA20002',
      name: 'Ali Khan',
      month: '2026-07',
      amount: 6000.00,
      paymentType: 'Freelancer'
    });

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = '薪酬批量导入模板.xlsx';
    link.click();
    addToast('薪资模板下载成功', 'success');
  };

  // 鲁棒的提取单元格纯文本值的函数，规避 [object Object]
  const getCellValueAsString = (cell) => {
    const val = cell.value;
    if (val === null || val === undefined) return '';

    if (typeof val === 'object') {
      if (val instanceof Date) {
        return val.toISOString().split('T')[0];
      }
      if (val.richText !== undefined) {
        return val.richText.map(t => t.text || '').join('');
      }
      if (val.text !== undefined) {
        if (val.text && typeof val.text === 'object' && val.text.richText) {
          return val.text.richText.map(t => t.text || '').join('');
        }
        return String(val.text);
      }
      if (val.result !== undefined) {
        if (val.result instanceof Date) {
          return val.result.toISOString().split('T')[0];
        }
        if (typeof val.result === 'object') {
          return getCellValueAsString({ value: val.result });
        }
        return String(val.result);
      }
      return '';
    }
    return String(val).trim();
  };

  // 5. Excel 批量导入薪资数据
  const handleFileUpload = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;

    try {
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(file);
      const worksheet = workbook.worksheets[0];
      
      let importedSalaries = [];

      worksheet.eachRow((row, rowNumber) => {
        if (rowNumber === 1) return; // 略过表头
        const iqama = getCellValueAsString(row.getCell(1));
        const name = getCellValueAsString(row.getCell(2));
        const monthVal = getCellValueAsString(row.getCell(3));
        const amount = Number(getCellValueAsString(row.getCell(4))) || 0;
        const paymentType = getCellValueAsString(row.getCell(5)) || 'Company IQAMA';

        // 校验基本必填项
        if (iqama && monthVal) {
          const monthStr = monthVal;
          importedSalaries.push({
            iqama: iqama,
            name: name,
            month: monthStr,
            cycle: calculateCycle(monthStr),
            amount: amount,
            paymentType: PAYMENT_TYPES.includes(paymentType) ? paymentType : 'Company IQAMA',
            currency: 'SAR'
          });
        }
      });

      if (importedSalaries.length === 0) {
        addToast('未解析出合法的薪资记录', 'error');
        return;
      }

      // 执行批量保存
      onSaveSalary(importedSalaries);
      addToast(`成功导入并更新了 ${importedSalaries.length} 条薪资记录（若周期重复已直接覆盖原记录）`, 'success');
    } catch (error) {
      console.error(error);
      addToast('解析 Excel 失败，请检查文件格式！', 'error');
    }
  };

  // 手动录入单条薪资
  const handleManualSubmit = (e) => {
    e.preventDefault();
    if (!isLoggedIn) {
      addToast('您当前处于只读模式，请先登录管理员账号！', 'warning');
      onRequireLogin();
      return;
    }
    if (!newSalary.iqama.trim() || !newSalary.amount) {
      addToast('IQAMA 号和薪资金额为必填项！', 'error');
      return;
    }

    const matchedPerson = dbPersonMap.get(newSalary.iqama.trim());
    const finalName = matchedPerson ? matchedPerson.name : '未关联姓名';
    
    const salaryEntry = {
      iqama: newSalary.iqama.trim(),
      name: finalName,
      month: newSalary.month,
      cycle: calculateCycle(newSalary.month),
      amount: Number(newSalary.amount),
      paymentType: newSalary.paymentType,
      currency: 'SAR'
    };

    onSaveSalary([salaryEntry]);
    setNewSalary(prev => ({ ...prev, iqama: '', amount: '' }));
    addToast('薪资数据录入成功，已记录/更新！', 'success');
  };

  // 6. 导出薪酬台账 Excel
  const exportToExcel = async () => {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('薪酬台账');

    worksheet.columns = [
      { header: '姓名 (Name)', key: 'name', width: 15 },
      { header: '职位 (Position)', key: 'position', width: 15 },
      { header: 'IQAMA', key: 'iqama', width: 20 },
      { header: '所属公司 (Company)', key: 'company', width: 20 },
      { header: '所属部门 (Department)', key: 'department', width: 15 },
      { header: '月份 (Month)', key: 'month', width: 12 },
      { header: '工资周期 (Cycle)', key: 'cycle', width: 25 },
      { header: '发放金额 (Amount - SAR)', key: 'amount', width: 18 },
      { header: '发放类型 (Type)', key: 'paymentType', width: 20 }
    ];

    filteredSalaryList.forEach(item => {
      worksheet.addRow({
        name: item.name,
        position: item.position,
        iqama: item.iqama,
        company: item.company,
        department: item.department,
        month: item.month,
        cycle: item.cycle,
        amount: Number(item.amount) || 0,
        paymentType: item.paymentType
      });
    });

    // 格式化与样式要求
    worksheet.views = [{ state: 'frozen', ySplit: 1 }];
    const headerRow = worksheet.getRow(1);
    headerRow.height = 24;
    headerRow.eachCell(cell => {
      cell.font = { name: 'Microsoft YaHei', bold: true, size: 10 };
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FFDCECE6' } // 浅青绿色
      };
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
    });

    worksheet.eachRow((row, rowNumber) => {
      if (rowNumber === 1) return;
      row.height = 20;
      row.eachCell(cell => {
        cell.font = { name: 'Microsoft YaHei', size: 9 };
        cell.border = {
          top: { style: 'thin', color: { argb: 'FFE6E6E6' } },
          bottom: { style: 'thin', color: { argb: 'FFE6E6E6' } },
          left: { style: 'thin', color: { argb: 'FFE6E6E6' } },
          right: { style: 'thin', color: { argb: 'FFE6E6E6' } }
        };
        cell.alignment = { vertical: 'middle' };
      });
      // 金额列右对齐并加格式
      row.getCell(8).numFmt = '#,##0.00';
      row.getCell(8).alignment = { vertical: 'middle', horizontal: 'right' };
    });

    worksheet.columns.forEach((column) => {
      let maxLength = 0;
      column.eachCell({ includeEmpty: true }, (cell) => {
        const columnLength = cell.value ? String(cell.value).length : 0;
        if (columnLength > maxLength) {
          maxLength = columnLength;
        }
      });
      column.width = Math.max(maxLength + 4, 12);
    });

    const exportTime = new Date().toLocaleString('zh-CN', { timeZone: 'Asia/Riyadh' }) || new Date().toLocaleString();
    worksheet.addRow([]);
    const footerRow = worksheet.addRow([`导出时间: ${exportTime} (沙特时间) | 实发总薪资: ${filteredSalaryList.reduce((a,c)=>a+(Number(c.amount)||0), 0).toLocaleString()} SAR`]);
    footerRow.getCell(1).font = { name: 'Microsoft YaHei', italic: true, size: 9, color: { argb: 'FF888888' } };
    worksheet.mergeCells(`A${footerRow.number}:I${footerRow.number}`);

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = `薪酬台账汇总_${new Date().toISOString().split('T')[0]}.xlsx`;
    link.click();
    addToast('薪资台账导出成功', 'success');
  };

  return (
    <div>
      {/* 头部 */}
      <div className="header-bar">
        <h1 className="page-title">薪酬管理中心 (Salary Administration)</h1>
        <div className="header-actions">
          <button className="btn btn-secondary" onClick={downloadTemplate}>
            <Download size={16} />
            下载薪资模板
          </button>
          <button className="btn btn-secondary" onClick={exportToExcel}>
            <FileSpreadsheet size={16} />
            导出薪资 Excel
          </button>
        </div>
      </div>

      {/* 薪酬全局指标卡 */}
      <div className="stats-grid">
        <div className="card stat-card">
          <div>
            <div className="stat-title">薪资总支出 (累计)</div>
            <div className="stat-value">{chartsData.totalAmount.toLocaleString()} <span style={{ fontSize: '13px' }}>SAR</span></div>
          </div>
          <div className="stat-icon-wrapper" style={{ backgroundColor: 'var(--color-primary)' }}>
            <DollarSign size={22} />
          </div>
        </div>

        <div className="card stat-card">
          <div>
            <div className="stat-title">人均月薪资额</div>
            <div className="stat-value">{Math.round(chartsData.avgSalary).toLocaleString()} <span style={{ fontSize: '13px' }}>SAR</span></div>
          </div>
          <div className="stat-icon-wrapper" style={{ backgroundColor: 'var(--color-success)' }}>
            <DollarSign size={22} />
          </div>
        </div>

        <div className="card stat-card" style={{ gridColumn: 'span 2' }}>
          <div>
            <div className="stat-title">当前账期总人数 / 明细流水数</div>
            <div className="stat-value">{salaryList.length} <span style={{ fontSize: '13px' }}>笔交易</span></div>
          </div>
          <div className="stat-icon-wrapper" style={{ backgroundColor: 'var(--color-accent)' }}>
            <TableProperties size={22} />
          </div>
        </div>
      </div>

      {/* 看板与台账 Tab 切换 */}
      <div style={{ display: 'flex', gap: '12px', marginBottom: '20px', borderBottom: '1px solid var(--border-color)', paddingBottom: '10px' }}>
        <button 
          className={`btn ${activeSubTab === 'charts' ? 'btn-primary' : 'btn-secondary'}`}
          onClick={() => setActiveSubTab('charts')}
          style={{ padding: '8px 16px', borderRadius: '8px' }}
        >
          <BarChart4 size={16} />
          薪资统计看板
        </button>
        <button 
          className={`btn ${activeSubTab === 'table' ? 'btn-primary' : 'btn-secondary'}`}
          onClick={() => setActiveSubTab('table')}
          style={{ padding: '8px 16px', borderRadius: '8px' }}
        >
          <TableProperties size={16} />
          薪酬明细台账 ({filteredSalaryList.length})
        </button>
      </div>

      {activeSubTab === 'charts' ? (
        /* ==================== 统计看板视图 ==================== */
        <div style={{ display: 'flex', flexDirection: 'column', gap: '24px' }}>
          {/* 上半部：按月份趋势 & 公司汇总 */}
          <div className="dashboard-grid">
            <div className="card">
              <h3 style={{ marginBottom: '16px' }}>按月份支出趋势</h3>
              {chartsData.monthTrendData.length === 0 ? (
                <div className="chart-container" style={{ color: 'var(--text-muted)' }}>暂无薪资数据，无法绘制折线图</div>
              ) : (
                <div className="chart-container">
                  <ResponsiveContainer width="100%" height="100%">
                    <LineChart data={chartsData.monthTrendData}>
                      <CartesianGrid strokeDasharray="3 3" vertical={false} />
                      <XAxis dataKey="month" stroke="var(--text-muted)" fontSize={11} />
                      <YAxis stroke="var(--text-muted)" fontSize={11} />
                      <Tooltip formatter={(value) => [`${value.toLocaleString()} SAR`, '支出总额']} />
                      <Legend />
                      <Line type="monotone" dataKey="总支出" stroke="var(--color-primary)" strokeWidth={3} activeDot={{ r: 8 }} />
                    </LineChart>
                  </ResponsiveContainer>
                </div>
              )}
            </div>

            <div className="card">
              <h3 style={{ marginBottom: '16px' }}>按发放类型占比</h3>
              {chartsData.typeData.length === 0 ? (
                <div className="chart-container" style={{ color: 'var(--text-muted)' }}>暂无数据</div>
              ) : (
                <div className="chart-container">
                  <ResponsiveContainer width="100%" height="100%">
                    <PieChart>
                      <Pie
                        data={chartsData.typeData}
                        cx="50%"
                        cy="50%"
                        labelLine={false}
                        outerRadius={90}
                        fill="#8884d8"
                        dataKey="value"
                        label={({ name, percent }) => `${name} ${(percent * 100).toFixed(0)}%`}
                      >
                        {chartsData.typeData.map((entry, index) => (
                          <Cell key={`cell-${index}`} fill={COLORS[index % COLORS.length]} />
                        ))}
                      </Pie>
                      <Tooltip formatter={(value) => [`${value.toLocaleString()} SAR`, '发放金额']} />
                    </PieChart>
                  </ResponsiveContainer>
                </div>
              )}
            </div>
          </div>

          {/* 下半部：按部门汇总 & 按公司汇总 */}
          <div className="dashboard-grid">
            <div className="card">
              <h3 style={{ marginBottom: '16px' }}>按部门薪资汇总</h3>
              {chartsData.deptData.length === 0 ? (
                <div className="chart-container" style={{ color: 'var(--text-muted)' }}>暂无数据</div>
              ) : (
                <div className="chart-container">
                  <ResponsiveContainer width="100%" height="100%">
                    <BarChart data={chartsData.deptData}>
                      <CartesianGrid strokeDasharray="3 3" vertical={false} />
                      <XAxis dataKey="name" stroke="var(--text-muted)" fontSize={10} />
                      <YAxis stroke="var(--text-muted)" fontSize={11} />
                      <Tooltip formatter={(value) => [`${value.toLocaleString()} SAR`, '薪资总额']} />
                      <Bar dataKey="薪资支出" fill="var(--color-primary)">
                        {chartsData.deptData.map((entry, index) => (
                          <Cell key={`cell-${index}`} fill={COLORS[index % COLORS.length]} />
                        ))}
                      </Bar>
                    </BarChart>
                  </ResponsiveContainer>
                </div>
              )}
            </div>

            <div className="card">
              <h3 style={{ marginBottom: '16px' }}>按公司薪资汇总</h3>
              {chartsData.companyData.length === 0 ? (
                <div className="chart-container" style={{ color: 'var(--text-muted)' }}>暂无数据</div>
              ) : (
                <div className="chart-container">
                  <ResponsiveContainer width="100%" height="100%">
                    <BarChart data={chartsData.companyData} layout="vertical">
                      <CartesianGrid strokeDasharray="3 3" horizontal={false} />
                      <XAxis type="number" stroke="var(--text-muted)" fontSize={11} />
                      <YAxis dataKey="name" type="category" stroke="var(--text-muted)" fontSize={10} width={90} />
                      <Tooltip formatter={(value) => [`${value.toLocaleString()} SAR`, '薪资总额']} />
                      <Bar dataKey="薪资支出" fill="var(--color-accent)">
                        {chartsData.companyData.map((entry, index) => (
                          <Cell key={`cell-${index}`} fill={COLORS[(index + 3) % COLORS.length]} />
                        ))}
                      </Bar>
                    </BarChart>
                  </ResponsiveContainer>
                </div>
              )}
            </div>
          </div>
        </div>
      ) : (
        /* ==================== 明细台账表格 ==================== */
        <div className="dashboard-grid">
          {/* 左侧：表格清单 */}
          <div className="card">
            <h3 style={{ marginBottom: '16px' }}>账目流水台账</h3>
            
            {/* 表格工具栏 */}
            <div className="toolbar" style={{ marginBottom: '16px' }}>
              <div className="toolbar-left">
                <input
                  type="text"
                  placeholder="搜索姓名、IQAMA、部门..."
                  className="search-input"
                  style={{ padding: '8px 12px', minWidth: '180px' }}
                  value={searchTerm}
                  onChange={e => setSearchTerm(e.target.value)}
                />

                <select 
                  className="filter-select" 
                  value={filterMonth} 
                  onChange={e => setFilterMonth(e.target.value)}
                >
                  <option value="All">所有月份</option>
                  {months.filter(m => m !== 'All').map(m => (
                    <option key={m} value={m}>{m}</option>
                  ))}
                </select>

                <select 
                  className="filter-select" 
                  value={filterPayType} 
                  onChange={e => setFilterPayType(e.target.value)}
                >
                  <option value="All">所有发放类型</option>
                  {PAYMENT_TYPES.map(t => (
                    <option key={t} value={t}>{t}</option>
                  ))}
                </select>
              </div>
            </div>

            <div className="table-container" style={{ margin: '0' }}>
              <table className="data-table">
                <thead>
                  <tr>
                    <th>姓名</th>
                    <th>IQAMA</th>
                    <th>公司</th>
                    <th>部门</th>
                    <th>周期月份</th>
                    <th style={{ textAlign: 'right' }}>薪资金额 (SAR)</th>
                    <th>类型</th>
                    <th style={{ textAlign: 'center' }}>操作</th>
                  </tr>
                </thead>
                <tbody>
                  {filteredSalaryList.length === 0 ? (
                    <tr>
                      <td colSpan="8" style={{ textAlign: 'center', padding: '32px', color: 'var(--text-muted)' }}>
                        暂无账目明细记录
                      </td>
                    </tr>
                  ) : (
                    filteredSalaryList.map((item, idx) => (
                      <tr key={idx}>
                        <td style={{ fontWeight: '500' }}>{item.name}</td>
                        <td>{item.iqama}</td>
                        <td>{item.company}</td>
                        <td>{item.department}</td>
                        <td>
                          {item.month}<br />
                          <span style={{ fontSize: '10px', color: 'var(--text-secondary)' }}>{item.cycle}</span>
                        </td>
                        <td style={{ textAlign: 'right', fontWeight: '700', color: 'var(--color-primary)' }}>
                          {item.amount.toLocaleString(undefined, { minimumFractionDigits: 2 })}
                        </td>
                        <td>
                          <span className="badge badge-info">{item.paymentType}</span>
                        </td>
                        <td style={{ textAlign: 'center' }}>
                          <button
                            className="btn btn-secondary btn-sm"
                            style={{ color: 'var(--color-danger)', border: 'none', background: 'none' }}
                            onClick={() => {
                              if (!isLoggedIn) {
                                addToast('您当前处于只读模式，请先登录管理员账号！', 'warning');
                                onRequireLogin();
                                return;
                              }
                              if (window.confirm('确认删除这条工资发放流水吗？')) {
                                onDeleteSalary(item.iqama, item.cycle);
                                addToast('薪资账单已移出', 'success');
                              }
                            }}
                          >
                            删除
                          </button>
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </div>

          {/* 右侧：单条录入与 Excel 拖拽导入 */}
          <div>
            {/* Excel 批量导入 */}
            <div className="card" style={{ marginBottom: '24px' }}>
              <h3 style={{ marginBottom: '16px' }}>Excel 批量导入薪酬</h3>
              
              <div 
                className={`upload-zone ${isLoggedIn ? '' : 'upload-zone-locked'}`} 
                onClick={isLoggedIn ? () => document.getElementById('salary-file-input').click() : onRequireLogin}
                style={{ cursor: 'pointer' }}
              >
                {isLoggedIn ? (
                  <Upload className="upload-icon" size={32} />
                ) : (
                  <Lock className="upload-icon" size={32} style={{ color: 'var(--text-muted)' }} />
                )}
                <div className="upload-text">
                  {isLoggedIn ? '点击或拖拽上传薪资单' : '管理员登录后可上传薪资单'}
                </div>
                <div className="upload-hint">
                  {isLoggedIn ? '自动根据月份周期覆盖老数据' : '当前处于只读模式 🔒 (点击登录)'}
                </div>
              </div>
              <input
                id="salary-file-input"
                type="file"
                className="file-input"
                accept=".xlsx, .xls"
                onChange={handleFileUpload}
              />
              
              <div style={{ marginTop: '12px', fontSize: '11px', color: 'var(--text-secondary)' }}>
                <strong>注意：</strong>
                若同一员工在 **相同的工资周期** 下已存在旧的发放记录，二次导入将 <strong>直接覆写</strong> 历史值。
              </div>
            </div>

            {/* 手动新增一笔记录 */}
            <div className="card">
              <h3 style={{ marginBottom: '16px' }}>手动录入薪资</h3>
              
              <form onSubmit={handleManualSubmit}>
                <div className="form-group">
                  <label className="form-label">匹配主库 IQAMA *</label>
                  <input
                    type="text"
                    placeholder="输入员工 IQAMA 号"
                    className="form-input"
                    style={{ paddingLeft: '14px' }}
                    value={newSalary.iqama}
                    onChange={e => setNewSalary({ ...newSalary, iqama: e.target.value })}
                    required
                  />
                  {newSalary.iqama && (
                    <div style={{ fontSize: '11px', color: 'var(--color-primary)', marginTop: '4px' }}>
                      {dbPersonMap.has(newSalary.iqama.trim()) ? (
                        `✓ 匹配成功: ${dbPersonMap.get(newSalary.iqama.trim()).name} (${dbPersonMap.get(newSalary.iqama.trim()).company})`
                      ) : (
                        '⚠️ 警告: 主库未录入该 IQAMA，将创建匿名薪资流水'
                      )}
                    </div>
                  )}
                </div>

                <div className="form-group">
                  <label className="form-label">实发月份 *</label>
                  <input
                    type="month"
                    className="form-input"
                    style={{ paddingLeft: '14px' }}
                    value={newSalary.month}
                    onChange={e => setNewSalary({ ...newSalary, month: e.target.value })}
                    required
                  />
                  <div style={{ fontSize: '11px', color: 'var(--text-secondary)', marginTop: '4px', display: 'flex', alignItems: 'center', gap: '4px' }}>
                    <span>对应周期:</span>
                    <strong style={{ color: 'var(--text-primary)' }}>{calculatedCyclePreview}</strong>
                  </div>
                </div>

                <div className="form-group">
                  <label className="form-label">金额 (SAR) *</label>
                  <input
                    type="number"
                    step="0.01"
                    placeholder="例如：5200.00"
                    className="form-input"
                    style={{ paddingLeft: '14px' }}
                    value={newSalary.amount}
                    onChange={e => setNewSalary({ ...newSalary, amount: e.target.value })}
                    required
                  />
                </div>

                <div className="form-group">
                  <label className="form-label">发放类型 *</label>
                  <select
                    className="filter-select"
                    style={{ width: '100%', padding: '12px' }}
                    value={newSalary.paymentType}
                    onChange={e => setNewSalary({ ...newSalary, paymentType: e.target.value })}
                  >
                    {PAYMENT_TYPES.map(t => (
                      <option key={t} value={t}>{t}</option>
                    ))}
                  </select>
                </div>

                <button 
                  type="submit" 
                  className={`btn ${isLoggedIn ? 'btn-primary' : 'btn-primary btn-locked'} btn-block`} 
                  style={{ marginTop: '12px' }}
                >
                  {isLoggedIn ? <Plus size={16} /> : <Lock size={16} />}
                  保存账目
                </button>
              </form>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
