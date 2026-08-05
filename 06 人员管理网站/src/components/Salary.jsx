import React, { useState, useMemo, useEffect, useRef } from 'react';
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
  Lock,
  RefreshCw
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

// 从 assets 目录下原生引入 166 人基础工资配置数据库
import defaultDb from '../assets/gpec_salary_db.json';

const PAYMENT_TYPES = ['Company IQAMA', 'Freelancer', 'Cash'];
const COLORS = ['#0284c7', '#f97316', '#10b981', '#f59e0b', '#8b5cf6', '#ec4899', '#3b82f6'];

// 4家分包商合同工种及单价默认设置
const DEFAULT_SUBCONTRACTOR_RATES = {
  YRC: {
    "Foreman": 21,
    "Labor": 12.5,
    "Surveyor": 30,
    "Installer": 18,
    "Steel Fixer": 16,
    "Carpenter": 16,
    "Mason": 16,
    "Painter": 16,
    "Rigger": 17,
    "Electrician": 17
  },
  INDEX: {
    "Foreman": 21,
    "Labor": 12.4,
    "Surveyor": 26,
    "Installer": 16,
    "Steel Fixer": 15.5,
    "Carpenter": 16,
    "Mason": 16,
    "Painter": 16,
    "Rigger": 16.5,
    "Electrician": 16
  },
  MJC: {
    "Foreman": 21,
    "Labor": 12.4,
    "Surveyor": 26,
    "Installer": 16,
    "Steel Fixer": 16,
    "Carpenter": 16,
    "Mason": 16,
    "Painter": 16,
    "Rigger": 16.5,
    "Electrician": 16
  },
  MAED: {
    "Foreman": 22,
    "Labor": 12.4,
    "Surveyor": 26,
    "Installer": 18,
    "Steel Fixer": 15.5,
    "Carpenter": 16,
    "Mason": 16,
    "Painter": 16,
    "Rigger": 21,
    "Electrician": 16.5
  }
};

export default function Salary({ 
  personnelList, 
  salaryList, 
  isLoggedIn,
  onRequireLogin,
  onSaveSalary, 
  onDeleteSalary,
  onDeleteMonthSalary,
  addToast
}) {
  const [activeSubTab, setActiveSubTab] = useState('charts'); // 'charts' | 'table' | 'calculator'

  // 导出默认薪资配置表模板 (对应基础配置数据库覆盖导入)
  const downloadDefaultSalaryTemplate = () => {
    try {
      const workbook = new ExcelJS.Workbook();
      const worksheet = workbook.addWorksheet('GPEC工资标准库');

      // 1. 设置表头样式 (前 3 行作为表头区，数据第 4 行开始)
      worksheet.mergeCells('A1:AC2');
      const titleCell = worksheet.getCell('A1');
      titleCell.value = 'GPEC 外籍人员基本薪酬库导入模板 (第4行开始填报，勿删空姓名/IQAMA/基本工资)';
      titleCell.font = { name: 'Arial', size: 14, bold: true, color: { argb: 'FFFFFF' } };
      titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'B94B32' } }; //品牌赤陶红
      titleCell.alignment = { horizontal: 'center', vertical: 'middle' };

      // 第三行具体表头
      const headers = {
        1: 'No.',
        2: '姓名 (Name)',
        3: '职务 (Position)',
        4: 'IQAMA 号 (Iqama No.)',
        10: '基本工资 (Basic)',
        11: '绩效奖金 (Performance)',
        12: '住房补贴 (Housing)',
        13: '伙食补贴 (Food)',
        14: '其他补贴 (Other)',
        25: '备注 (Remark)',
        28: '银行 IBAN 账号 (IBAN)',
        29: '开户银行 (Bank Name)'
      };

      Object.keys(headers).forEach(col => {
        const cell = worksheet.getCell(3, Number(col));
        cell.value = headers[col];
        cell.font = { name: 'Arial', size: 9, bold: true };
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'F4F1EA' } }; //表头淡米底色
      });

      // 预填典型示例数据从第 4 行开始
      const sampleRows = [
        {
          1: 1, 2: 'MD MERAJUL', 3: 'Helper', 4: '2557441645',
          10: 2100, 11: 300, 12: 0, 13: 450, 14: 0,
          25: 'GPEC人员备注', 28: 'SA1234567890123456789', 29: 'SNB Bank'
        },
        {
          1: 2, 2: 'RAY FEKAN', 3: 'Welder', 4: '2569066562',
          10: 2300, 11: 0, 12: 0, 13: 450, 14: 0,
          25: 'GPEC人员备注', 28: 'SA9876543210987654321', 29: 'Al Rajhi Bank'
        }
      ];

      sampleRows.forEach((r, idx) => {
        const rowNum = 4 + idx;
        Object.keys(r).forEach(col => {
          const cell = worksheet.getCell(rowNum, Number(col));
          cell.value = r[col];
        });
      });

      // 自动设置列宽
      worksheet.columns.forEach((col, idx) => {
        const colNum = idx + 1;
        if (colNum === 4) {
          col.width = 18; // IQAMA
        } else if (colNum === 28) {
          col.width = 24; // IBAN
        } else if (colNum >= 10 && colNum <= 14) {
          col.width = 15; // 金额
        } else {
          col.width = 12;
        }
      });

      // 导出二进制并触发浏览器下载
      workbook.xlsx.writeBuffer().then(buffer => {
        const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
        const link = document.createElement('a');
        link.href = URL.createObjectURL(blob);
        link.download = `GPEC_外籍人员基本薪酬库导入模板.xlsx`;
        link.click();
        addToast('GPEC 默认薪资表模板下载成功！', 'success');
      });
    } catch (err) {
      console.error(err);
      addToast('默认薪资表模板生成失败，请重试！', 'error');
    }
  };

  // 导出默认 GPEC 考勤计薪模板 Excel 文件
  const downloadGpecTemplate = () => {
    try {
      const workbook = new ExcelJS.Workbook();
      const worksheet = workbook.addWorksheet('GPEC考勤汇总表');

      // 1. 合并单元格，生成大标题
      worksheet.mergeCells('A1:G2');
      const titleCell = worksheet.getCell('A1');
      titleCell.value = 'GPEC 计薪考勤上传模板 (请从第3行开始填报)';
      titleCell.font = { name: 'Arial', size: 13, bold: true, color: { argb: 'FFFFFF' } };
      titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'B94B32' } }; //品牌赤陶红
      titleCell.alignment = { horizontal: 'center', vertical: 'middle' };

      // 1-31 日考勤大标题区
      worksheet.mergeCells('H1:AL1');
      const daysTitleCell = worksheet.getCell('H1');
      daysTitleCell.value = '1日 - 31日每日工时打卡明细';
      daysTitleCell.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFFFFF' } };
      daysTitleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'C2823A' } }; //警告橙黄色
      daysTitleCell.alignment = { horizontal: 'center', vertical: 'middle' };

      // 生成具体的号数（第 8 列到第 38 列）
      for (let i = 1; i <= 31; i++) {
        const colIndex = 7 + i;
        const cell = worksheet.getCell(2, colIndex);
        cell.value = `${i}日`;
        cell.font = { name: 'Arial', size: 9, bold: true };
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      }

      // 后续汇总大标题区
      worksheet.mergeCells('AM1:AV1');
      const summaryTitleCell = worksheet.getCell('AM1');
      summaryTitleCell.value = '薪酬自动结算核心汇总指标 (第39, 44, 47, 48列为计算关键列)';
      summaryTitleCell.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFFFFF' } };
      summaryTitleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'B94B32' } };
      summaryTitleCell.alignment = { horizontal: 'center', vertical: 'middle' };

      // 第二行具体列表头
      const headers = {
        1: '序号',
        2: '姓名',
        3: '职务',
        4: '部门',
        5: 'IQAMA (核心必填)',
        6: '护照号',
        7: '分包公司',
        39: '实际总工时 (必填)',
        40: '平工时',
        41: '休工时',
        42: '节工时',
        43: '病工时',
        44: '正常班工时 (默认10)',
        45: '年假工时',
        46: '其它假工时',
        47: '旷工天数 (必填)',
        48: '请假天数 (必填)',
      };

      Object.keys(headers).forEach(col => {
        const cell = worksheet.getCell(2, Number(col));
        cell.value = headers[col];
        cell.font = { name: 'Arial', size: 9, bold: true };
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      });

      // 预填几行典型示例数据
      const sampleRows = [
        {
          1: 1, 2: 'Li Ming', 3: 'Project Manager', 4: 'Admin', 5: '2301920381', 6: 'PP001', 7: 'GEPEC',
          39: 260,
          44: 10,
          47: 0,
          48: 0,
        },
        {
          1: 2, 2: 'Ali Al-Subaie', 3: 'Safety Engineer', 4: 'HSE', 5: '2301020381', 6: 'PP002', 7: 'GEPEC',
          39: 240,
          44: 10,
          47: 1,
          48: 2,
        }
      ];

      sampleRows.forEach((r, idx) => {
        const rowNum = 3 + idx;
        Object.keys(r).forEach(col => {
          const cell = worksheet.getCell(rowNum, Number(col));
          cell.value = r[col];
        });
        // 填充 1-31 日的每日工时默认 10 小时
        for (let i = 1; i <= 31; i++) {
          const colIndex = 7 + i;
          worksheet.getCell(rowNum, colIndex).value = 10;
        }
      });

      // 设置列宽
      worksheet.columns.forEach((col, idx) => {
        const colNum = idx + 1;
        if (colNum === 5) {
          col.width = 18; // IQAMA 比较长
        } else if (colNum >= 8 && colNum <= 38) {
          col.width = 5.2; // 每日打卡窄一些
        } else if (colNum >= 39) {
          col.width = 13;
        } else {
          col.width = 10.5;
        }
      });

      // 写入二进制缓冲并触发浏览器下载
      workbook.xlsx.writeBuffer().then(buffer => {
        const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
        const link = document.createElement('a');
        link.href = URL.createObjectURL(blob);
        link.download = `GPEC_薪酬核算考勤汇总上传模板.xlsx`;
        link.click();
        addToast('GPEC 自动薪酬核算模板下载成功！', 'success');
      });
    } catch (err) {
      console.error(err);
      addToast('模板文件生成失败，请重试！', 'error');
    }
  };

  // 表格筛选状态 (原有台账)
  const [filterMonth, setFilterMonth] = useState('All');
  const [filterPayType, setFilterPayType] = useState('All');
  const [searchTerm, setSearchTerm] = useState('');

  // 新增薪资表单状态 (原有台账)
  const [newSalary, setNewSalary] = useState({
    iqama: '',
    month: new Date().toISOString().slice(0, 7), // 2026-07
    amount: '',
    paymentType: 'Company IQAMA'
  });

  // ==========================================
  // GPEC 自动化薪酬核算 States & Effects
  // ==========================================
  const [workDays, setWorkDays] = useState(26);
  const [isSettleView, setIsSettleView] = useState(false);
  const [isHistoricalView, setIsHistoricalView] = useState(false);
  const [searchQuery, setSearchQuery] = useState('');
  
  const [attendanceFileName, setAttendanceFileName] = useState('');
  const [attendanceFileSelected, setAttendanceFileSelected] = useState(null);
  const [adjustFileName, setAdjustFileName] = useState('');
  const [defaultDbFileName, setDefaultDbFileName] = useState('');

  // ==========================================
  // 劳务分包商自动薪酬核算 States & Effects
  // ==========================================
  const [subRates, setSubRates] = useState(() => {
    try {
      const cached = localStorage.getItem('gepec_subcontractor_rates');
      return cached ? JSON.parse(cached) : DEFAULT_SUBCONTRACTOR_RATES;
    } catch (e) {
      console.error(e);
      return DEFAULT_SUBCONTRACTOR_RATES;
    }
  });

  const [selectedSub, setSelectedSub] = useState('YRC'); // 'YRC' | 'INDEX' | 'MJC' | 'MAED'
  const [subSettleMonth, setSubSettleMonth] = useState(() => {
    return new Date().toISOString().slice(0, 7);
  });
  const [subCalcEmployees, setSubCalcEmployees] = useState([]);
  const [subAttendanceFileName, setSubAttendanceFileName] = useState('');
  const [showRatesConfig, setShowRatesConfig] = useState(false);
  const [subSearchQuery, setSubSearchQuery] = useState('');

  const [subArchivesList, setSubArchivesList] = useState(() => {
    try {
      const cached = localStorage.getItem('gepec_subcontractor_archives');
      return cached ? Object.keys(JSON.parse(cached)).sort().reverse() : [];
    } catch (e) {
      console.error(e);
      return [];
    }
  });
  const [selectedSubArchive, setSelectedSubArchive] = useState('current');

  // 兼容不同 Vite 配置下 JSON 默认导出的辅助函数
  const getInitialDb = () => {
    let db = defaultDb;
    if (db && db.default) {
      db = db.default;
    }
    return Array.isArray(db) ? db : [];
  };

  // 166 人基础数据库 State (优先读取缓存，兜底用打包注入的 166 人默认配置)
  const [employeeData, setEmployeeData] = useState(() => {
    try {
      const cached = localStorage.getItem('gepec_salary_calc_db');
      if (cached) {
        const parsed = JSON.parse(cached);
        if (Array.isArray(parsed)) return parsed;
      }
    } catch (e) {
      console.error("解析缓存配置出错，采用默认数据库:", e);
    }
    return getInitialDb();
  });

  // 数据库初始备份，用于判断修改提示悬浮条的显隐
  const [originalDbData, setOriginalDbData] = useState(() => {
    try {
      const cached = localStorage.getItem('gepec_salary_calc_db');
      if (cached) {
        const parsed = JSON.parse(cached);
        if (Array.isArray(parsed)) return parsed;
      }
    } catch (e) {
      console.error(e);
    }
    return getInitialDb();
  });

  const [archivesList, setArchivesList] = useState(() => {
    try {
      const cached = localStorage.getItem('gepec_salary_calc_archives');
      return cached ? Object.keys(JSON.parse(cached)).sort().reverse() : [];
    } catch (e) {
      console.error(e);
      return [];
    }
  });
  const [selectedArchive, setSelectedArchive] = useState('current');

  // ==========================================
  // Freelancer 自动薪酬核算 States & Effects
  // ==========================================
  const [freeWorkDays, setFreeWorkDays] = useState(26);
  const [isFreeSettleView, setIsFreeSettleView] = useState(false);
  const [isFreeHistoricalView, setIsFreeHistoricalView] = useState(false);
  const [freeSearchQuery, setFreeSearchQuery] = useState('');
  
  const [freeAttendanceFileName, setFreeAttendanceFileName] = useState('');
  const [freeAttendanceFileSelected, setFreeAttendanceFileSelected] = useState(null);
  const [freeAdjustFileName, setFreeAdjustFileName] = useState('');
  const [freeDefaultDbFileName, setFreeDefaultDbFileName] = useState('');

  const [freeArchivesList, setFreeArchivesList] = useState(() => {
    try {
      const cached = localStorage.getItem('gepec_freelancer_archives');
      return cached ? Object.keys(JSON.parse(cached)).sort().reverse() : [];
    } catch (e) {
      console.error(e);
      return [];
    }
  });
  const [selectedFreeArchive, setSelectedFreeArchive] = useState('current');

  // 全天候监听：强制外籍员工英文名字在录入、读取、导入时自动规范为大写字母
  useEffect(() => {
    if (!Array.isArray(employeeData)) return;
    const hasLowercase = employeeData.some(emp => emp.name && /[a-z]/.test(emp.name));
    if (hasLowercase) {
      const capitalized = employeeData.map(emp => ({
        ...emp,
        name: emp.name ? emp.name.toUpperCase() : ''
      }));
      setEmployeeData(capitalized);
    }
  }, [employeeData]);

  // 判断前端是否有未保存的改动
  const hasDbChanges = useMemo(() => {
    return JSON.stringify(employeeData) !== JSON.stringify(originalDbData);
  }, [employeeData, originalDbData]);

  // 1. 根据月份计算周期：上月16日至本月15日 (原有台账)
  const calculateCycle = (monthStr) => {
    if (!monthStr) return '';
    const [year, month] = monthStr.split('-').map(Number);
    
    let prevYear = year;
    let prevMonth = month - 1;
    if (prevMonth === 0) {
      prevMonth = 12;
      prevYear = year - 1;
    }
    
    const prevMonthPad = String(prevMonth).padStart(2, '0');
    return `${prevYear}-${prevMonthPad}-16至${year}-${String(month).padStart(2, '0')}-15`;
  };

  const calculatedCyclePreview = useMemo(() => {
    return calculateCycle(newSalary.month);
  }, [newSalary.month]);

  const months = useMemo(() => {
    const list = salaryList.map(s => s.month).filter(Boolean);
    return ['All', ...new Set(list)].sort().reverse();
  }, [salaryList]);

  // 动态合并 GPEC 原有类型与已存分包商支付类型
  const allPaymentTypes = useMemo(() => {
    const list = [...PAYMENT_TYPES];
    if (Array.isArray(salaryList)) {
      salaryList.forEach(item => {
        if (item.paymentType && !list.includes(item.paymentType)) {
          list.push(item.paymentType);
        }
      });
    }
    return list;
  }, [salaryList]);

  const dbPersonMap = useMemo(() => {
    const map = new Map();
    personnelList.forEach(p => {
      map.set(p.iqama, p);
    });
    return map;
  }, [personnelList]);

  const enrichedSalaryList = useMemo(() => {
    return salaryList.map(s => {
      const person = dbPersonMap.get(s.iqama);
      const isSubcontractor = !PAYMENT_TYPES.includes(s.paymentType);
      return {
        ...s,
        name: s.name || (person ? person.name : '未知人员'),
        company: person ? person.company : (isSubcontractor ? '劳务分包商' : '未知公司'),
        department: person ? person.department : (isSubcontractor ? s.paymentType : '未知部门'),
        position: person ? person.position : (isSubcontractor ? '劳务分包' : '未知职位')
      };
    });
  }, [salaryList, dbPersonMap]);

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

  const chartsData = useMemo(() => {
    const companyMap = {};
    const deptMap = {};
    const typeMap = {};
    const monthMap = {};

    enrichedSalaryList.forEach(item => {
      const amount = Number(item.amount) || 0;
      companyMap[item.company] = (companyMap[item.company] || 0) + amount;
      deptMap[item.department] = (deptMap[item.department] || 0) + amount;
      typeMap[item.paymentType] = (typeMap[item.paymentType] || 0) + amount;
      monthMap[item.month] = (monthMap[item.month] || 0) + amount;
    });

    const companyData = Object.keys(companyMap).map(key => ({ name: key, 薪资支出: companyMap[key] }));
    const deptData = Object.keys(deptMap).map(key => ({ name: key, 薪资支出: deptMap[key] }));
    const typeData = Object.keys(typeMap).map(key => ({ name: key, value: typeMap[key] }));
    const monthTrendData = Object.keys(monthMap).sort().map(key => ({ name: key, 支出: monthMap[key] }));
    const totalAmount = salaryList.reduce((acc, curr) => acc + (Number(curr.amount) || 0), 0);
    const avgSalary = salaryList.length === 0 ? 0 : totalAmount / salaryList.length;
    const currentMonthStr = new Date().toISOString().slice(0, 7);
    const currentMonthAmount = salaryList
      .filter(item => item.month === currentMonthStr)
      .reduce((acc, curr) => acc + (Number(curr.amount) || 0), 0);

    return { companyData, deptData, typeData, monthTrendData, totalAmount, avgSalary, currentMonthAmount };
  }, [enrichedSalaryList, salaryList]);

  // ==========================================
  // GPEC 薪酬大表联动计算公式函数 (核算计算引擎)
  // ==========================================
  const handleSettleCellChange = (index, field, value) => {
    const updated = [...employeeData];
    const emp = { ...updated[index] };
    
    if (field === 'type') {
      emp[field] = value;
    } else if (field === 'remark' || field === 'name' || field === 'iqama' || field === 'position' || field === 'iban' || field === 'bank_name') {
      emp[field] = value;
    } else {
      emp[field] = Number(value) || 0;
    }

    const D = Number(workDays) || 26;
    const H = Number(emp.normal_h) || 10;
    
    // 1. 自动计算应工时 (Should Hours)
    emp.should_h = D * H;
    // 2. 自动计算加班小时 (Overtime Hours)
    emp.ot_h = (emp.actual_h || 0) - emp.should_h;
    // 3. 计算加班费 (Overtime Payment)
    const rateOt = (emp.basic + emp.performance) / emp.should_h;
    emp.ot_payment = Math.round(rateOt * emp.ot_h * 100) / 100;
    // 4. 标准总工资 (Total Salary)
    emp.total_salary = emp.basic + emp.performance + emp.housing + emp.food + emp.other;
    // 5. 扣款计算 (Absent只扣Food，Leave扣Housing+Food)
    const absDeduct = Math.round(((emp.absent_days || 0) / D) * emp.food * 100) / 100;
    const lvDeduct = Math.round(((emp.leave_days || 0) / D) * (emp.housing + emp.food) * 100) / 100;
    emp.abs_deduction = Math.round((absDeduct + lvDeduct) * 100) / 100;
    // 6. 实发工资 (Net Pay)
    emp.net_pay = Math.round((emp.total_salary + (emp.backpay || 0) + (emp.bonus || 0) + emp.ot_payment - emp.abs_deduction) * 100) / 100;

    updated[index] = emp;
    setEmployeeData(updated);
  };

  const handleDbCellChange = (index, field, value) => {
    const updated = [...employeeData];
    const emp = { ...updated[index] };
    
    if (field === 'type' || field === 'name' || field === 'iqama' || field === 'position' || field === 'iban' || field === 'bank_name' || field === 'remark') {
      emp[field] = field === 'name' && value ? value.toUpperCase() : value;
    } else {
      emp[field] = Number(value) || 0;
    }
    
    updated[index] = emp;
    setEmployeeData(updated);
  };

  // ==========================================
  // 考勤表 Drag & Drop 导入 (前端解析)
  // ==========================================
  const onAttendanceDrop = async (e) => {
    e.preventDefault();
    const file = e.dataTransfer.files[0];
    if (file) {
      setAttendanceFileName(file.name);
      setAttendanceFileSelected(file);
      await processAttendanceFile(file);
    }
  };

  const onAttendanceFileSelect = async (e) => {
    const file = e.target.files[0];
    if (file) {
      setAttendanceFileName(file.name);
      setAttendanceFileSelected(file);
      await processAttendanceFile(file);
    }
  };

  const processAttendanceFile = async (file) => {
    try {
      const workbook = new ExcelJS.Workbook();
      const reader = new FileReader();
      
      reader.onload = async (event) => {
        const buffer = event.target.result;
        await workbook.xlsx.load(buffer);
        
        let wsAtt = null;
        workbook.worksheets.forEach(sheet => {
          if (sheet.name.includes('Attendence') || sheet.name.includes('考勤')) {
            wsAtt = sheet;
          }
        });
        if (!wsAtt) wsAtt = workbook.worksheets[0];
        
        const attMap = {};
        
        // 动态扫描第三行表头以识别列索引，防止 31 号等有无导致列漂移
        const headerRow = wsAtt.getRow(3);
        let iqamaCol = 5;
        let actualHCol = 38;
        let normalHCol = 43;
        let absentDaysCol = 46;
        let leaveDaysCol = 47;

        for (let c = 1; c <= wsAtt.columnCount; c++) {
          const val = getCellValueAsString(headerRow.getCell(c)).trim().toLowerCase();
          if (val.includes('iqama')) {
            iqamaCol = c;
          } else if (val.includes('actual') && val.includes('work') && val.includes('hour')) {
            actualHCol = c;
          } else if (val.includes('normal') && val.includes('work') && val.includes('hour')) {
            normalHCol = c;
          } else if (val.includes('absent')) {
            absentDaysCol = c;
          } else if (val.includes('leave')) {
            leaveDaysCol = c;
          }
        }

        wsAtt.eachRow((row, rowNumber) => {
          if (rowNumber < 3) return; // 略过表头
          const iqamaRaw = getCellValueAsString(row.getCell(iqamaCol)).trim();
          if (!iqamaRaw) return;
          
          let iqamaStr = '';
          const numMatch = iqamaRaw.match(/\d+/);
          if (numMatch) {
            iqamaStr = numMatch[0];
          } else {
            iqamaStr = iqamaRaw;
          }
          
          const getNum = (cellIndex) => {
            const cellStr = getCellValueAsString(row.getCell(cellIndex)).trim();
            const val = Number(cellStr);
            return isNaN(val) ? 0 : val;
          };

          const actualH = getNum(actualHCol);
          const normalH = getNum(normalHCol) || 10;
          const absentDays = getNum(absentDaysCol);
          const leaveDays = getNum(leaveDaysCol);
          
          const daysDetail = [];
          // 从第 8 列起，动态打卡到实际工作工时前一列
          for (let c = 8; c < actualHCol; c++) {
            daysDetail.push(row.getCell(c).value);
          }
          
          attMap[iqamaStr] = {
            actualH,
            normalH,
            absentDays,
            leaveDays,
            daysDetail
          };
        });
        
        const workDaysVal = Number(workDays) || 26;
        const updatedEmployees = employeeData.map(emp => {
          const iqamaKey = String(emp.iqama).trim();
          const att = attMap[iqamaKey] || {
            actualH: workDaysVal * emp.normal_h,
            normalH: emp.normal_h,
            absentDays: 0,
            leaveDays: 0,
            daysDetail: []
          };
          
          const H = emp.normal_h;
          const S = workDaysVal * H;
          const ActualH = att.actualH;
          const OT = ActualH - S;
          
          const rateOt = (emp.basic + emp.performance) / S;
          const otPay = Math.round(rateOt * OT * 100) / 100;
          const totalSalary = emp.basic + emp.performance + emp.housing + emp.food + emp.other;
          
          const absDed = Math.round((((att.absentDays / workDaysVal) * emp.food) + ((att.leaveDays / workDaysVal) * (emp.housing + emp.food))) * 100) / 100;
          const netPay = Math.round((totalSalary + (emp.backpay || 0) + (emp.bonus || 0) + otPay - absDed) * 100) / 100;
          
          return {
            ...emp,
            should_h: S,
            actual_h: ActualH,
            ot_h: OT,
            ot_payment: otPay,
            total_salary: totalSalary,
            abs_deduction: absDed,
            net_pay: netPay,
            absent_days: att.absentDays,
            leave_days: att.leaveDays,
            days_detail: att.daysDetail
          };
        });
        
        setEmployeeData(updatedEmployees);
        setIsSettleView(true);
        addToast('📅 考勤表成功解析！工资测算自动核算完成。', 'success');
      };
      reader.readAsArrayBuffer(file);
    } catch (err) {
      alert("考勤解析失败: " + err.message);
    }
  };

  // ==========================================
  // 调整明细表 Drag & Drop 导入 (前端解析)
  // ==========================================
  const onAdjustDrop = async (e) => {
    e.preventDefault();
    const file = e.dataTransfer.files[0];
    if (file) {
      setAdjustFileName(file.name);
      await processAdjustFile(file);
    }
  };

  const onAdjustFileSelect = async (e) => {
    const file = e.target.files[0];
    if (file) {
      setAdjustFileName(file.name);
      await processAdjustFile(file);
    }
  };

  const processAdjustFile = async (file) => {
    try {
      const workbook = new ExcelJS.Workbook();
      const reader = new FileReader();
      
      reader.onload = async (event) => {
        const buffer = event.target.result;
        await workbook.xlsx.load(buffer);
        const ws = workbook.worksheets[0];
        
        const adjustMap = {};
        ws.eachRow((row, rowNumber) => {
          if (rowNumber < 4) return;
          const iqama = row.getCell(3).value;
          const amount = Number(row.getCell(4).value) || 0;
          const reason = row.getCell(5).value || '';
          
          if (!iqama) return;
          let iqamaStr = '';
          try {
            iqamaStr = String(Math.floor(Number(iqama))).trim();
          } catch(err) {
            iqamaStr = String(iqama).trim();
          }
          
          adjustMap[iqamaStr] = { amount, reason: String(reason).trim() };
        });
        
        let matchCount = 0;
        const updated = employeeData.map(emp => {
          const iqamaKey = String(emp.iqama).trim();
          if (adjustMap[iqamaKey]) {
            matchCount++;
            const adj = adjustMap[iqamaKey];
            const newBackpay = adj.amount;
            const totalSalary = emp.basic + emp.performance + emp.housing + emp.food + emp.other;
            const netPay = Math.round((totalSalary + newBackpay + (emp.bonus || 0) + (emp.ot_payment || 0) - (emp.abs_deduction || 0)) * 100) / 100;
            
            return {
              ...emp,
              backpay: newBackpay,
              remark: adj.reason || emp.remark || '',
              net_pay: netPay
            };
          }
          return emp;
        });
        
        setEmployeeData(updated);
        addToast(`📤 导入调整明细成功！共匹配并回填 ${matchCount} 人。请预览并点击保存。`, 'success');
      };
      reader.readAsArrayBuffer(file);
    } catch (err) {
      alert("调整明细解析失败: " + err.message);
    }
  };

  // ==========================================
  // 空的特殊调整 Excel 模板前端动态下载
  // ==========================================
  const downloadEmptyAdjustTemplate = async () => {
    try {
      const workbook = new ExcelJS.Workbook();
      const ws = workbook.addWorksheet('特殊金额调整明细表');
      ws.views = [{ showGridLines: true }];
      
      ws.addRow(["GPEC 员工特殊金额调整模板"]);
      ws.mergeCells("A1:E1");
      ws.addRow(["使用说明：请在此表手动输入需要调整人员的 姓名、IQAMA，在'调整金额'列填写（正数补发，负数扣减），并在'调整原因'列填入具体缘由。保存后导入系统。"]);
      ws.mergeCells("A2:E2");
      
      ws.addRow(["No.", "姓名 (Name)", "IQAMA", "调整金额 (正数表示补发，负数表示扣除)", "调整原因"]);
      
      // 写入 11 行带框线的空白示范行
      for (let r = 1; r <= 11; r++) {
        ws.addRow([r, "", "", null, ""]);
      }
      
      // 样式修饰
      const titleFont = { name: 'Microsoft YaHei', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
      const titleFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E78' } };
      
      const descFont = { name: 'Microsoft YaHei', size: 9, italic: true, color: { argb: 'FF595959' } };
      const descFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF2F2F2' } };
      
      const headerFont = { name: 'Microsoft YaHei', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
      const headerFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF2F5597' } };
      
      const thinBorder = {
        top: { style: 'thin', color: { argb: 'D9D9D9' } },
        bottom: { style: 'thin', color: { argb: 'D9D9D9' } },
        left: { style: 'thin', color: { argb: 'D9D9D9' } },
        right: { style: 'thin', color: { argb: 'D9D9D9' } }
      };

      ws.getRow(1).height = 35;
      ws.getCell('A1').font = titleFont;
      ws.getCell('A1').fill = titleFill;
      ws.getCell('A1').alignment = { horizontal: 'center', vertical: 'middle' };

      ws.getRow(2).height = 25;
      ws.getCell('A2').font = descFont;
      ws.getCell('A2').fill = descFill;
      ws.getCell('A2').alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };

      ws.getRow(3).height = 25;
      ws.getRow(3).eachCell(cell => {
        cell.font = headerFont;
        cell.fill = headerFill;
        cell.border = thinBorder;
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      });

      for (let r = 4; r <= 14; r++) {
        ws.getRow(r).height = 20;
        ws.getRow(r).eachCell((cell, col) => {
          cell.font = { name: 'Microsoft YaHei', size: 9 };
          cell.border = thinBorder;
          if (col === 1 || col === 3) {
            cell.alignment = { horizontal: 'center', vertical: 'middle' };
          } else if (col === 2 || col === 5) {
            cell.alignment = { horizontal: 'left', vertical: 'middle' };
          } else {
            cell.alignment = { horizontal: 'right', vertical: 'middle' };
            cell.numFmt = '#,##0.00';
          }
        });
      }

      ws.columnDimensions = [
        { width: 8 }, { width: 20 }, { width: 18 }, { width: 35 }, { width: 30 }
      ];

      const buffer = await workbook.xlsx.writeBuffer();
      const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const link = document.createElement('a');
      link.href = URL.createObjectURL(blob);
      link.download = 'GPEC员工特殊调整模板.xlsx';
      link.click();
      addToast('📥 调整模板下载成功！', 'success');
    } catch(err) {
      alert("下载模板失败: " + err.message);
    }
  };

  // ==========================================
  // 大表配置数据保存 (前端LocalStorage固化)
  // ==========================================
  const saveDatabaseToLocal = () => {
    localStorage.setItem('gepec_salary_calc_db', JSON.stringify(employeeData));
    setOriginalDbData(JSON.parse(JSON.stringify(employeeData)));
    addToast('💾 员工薪资配置库已保存！', 'success');
  };

  const discardDatabaseChanges = () => {
    if (window.confirm("确定要放弃所有未保存的新增或修改吗？")) {
      setEmployeeData(JSON.parse(JSON.stringify(originalDbData)));
      addToast('放弃更改成功', 'info');
    }
  };

  // 临时备注本地缓存状态与保存函数 (防止输入卡顿)
  const [tempRemarks, setTempRemarks] = useState({});
  
  const handleRemarkBlur = (iqama, cycle, val) => {
    if (!isLoggedIn) {
      addToast('您当前处于只读模式，请先登录管理员账号以修改备注！', 'warning');
      onRequireLogin();
      return;
    }
    if (typeof onSaveSalary === 'function') {
      onSaveSalary([{ iqama, cycle, remark: val }]);
    }
  };

  // ==========================================
  // 月度结账归档锁定与切换 (纯前端模拟)
  // ==========================================
  const archiveCurrentMonth = () => {
    if (!isSettleView || isHistoricalView) return;
    
    const defaultName = "2026年6月";
    const monthName = window.prompt("📝 请输入本期算薪存档的月份名称（以后将作为查询选项）：", defaultName);
    if (!monthName || !monthName.trim()) return;
    
    const cachedArchives = localStorage.getItem('gepec_salary_calc_archives');
    let archiveObj = cachedArchives ? JSON.parse(cachedArchives) : {};
    
    archiveObj[monthName.trim()] = {
      work_days: Number(workDays) || 26,
      employees: employeeData
    };
    
    localStorage.setItem('gepec_salary_calc_archives', JSON.stringify(archiveObj));
    
    const newList = Object.keys(archiveObj).sort().reverse();
    setArchivesList(newList);
    setSelectedArchive(monthName.trim());
    
    // 联动保存到总台账中 (排除 Freelancer)
    const salaryEntries = employeeData
      .filter(emp => emp.type !== 'Freelancer')
      .map(emp => ({
        iqama: String(emp.iqama || '').trim(),
        name: emp.name || '',
        month: monthName.trim(),
        cycle: calculateCycle(monthName.trim()),
        amount: Number(emp.net_pay) || 0,
        paymentType: emp.type || 'Company IQAMA',
        currency: 'SAR',
        remark: ''
      }));
    if (typeof onSaveSalary === 'function') {
      onSaveSalary(salaryEntries);
    }

    // 转为历史只读模式
    setIsHistoricalView(true);
    setIsSettleView(true);
    addToast(`🔒 薪资账单已成功锁定存档并归档为 【${monthName.trim()}】，并已无缝联动同步至薪酬明细总台账！`, 'success');
  };

  const handleArchiveSwitch = (e) => {
    const val = e.target.value;
    setSelectedArchive(val);
    
    if (val === 'current') {
      setIsHistoricalView(false);
      setIsSettleView(false);
      setAttendanceFileName('');
      setAttendanceFileSelected(null);
      setAdjustFileName('');
      
      const cached = localStorage.getItem('gepec_salary_calc_db');
      if (cached) {
        setEmployeeData(JSON.parse(cached));
      } else {
        setEmployeeData(defaultDb || []);
      }
    } else {
      const cachedArchives = localStorage.getItem('gepec_salary_calc_archives');
      if (cachedArchives) {
        const archiveObj = JSON.parse(cachedArchives);
        const data = archiveObj[val];
        if (data) {
          setEmployeeData(data.employees);
          setWorkDays(data.work_days);
          setIsHistoricalView(true);
          setIsSettleView(true);
          addToast(`已成功载入只读历史月份：${val}`, 'info');
        }
      }
    }
  };

  const handleResetCalculation = () => {
    setSelectedArchive('current');
    setIsHistoricalView(false);
    setIsSettleView(false);
    setAttendanceFileName('');
    setAttendanceFileSelected(null);
    setAdjustFileName('');
    
    const cached = localStorage.getItem('gepec_salary_calc_db');
    if (cached) {
      setEmployeeData(JSON.parse(cached));
    } else {
      setEmployeeData(defaultDb || []);
    }
  };

  // ==========================================
  // 前端一键导入默认薪资表 (批量初始化)
  // ==========================================
  const processDefaultDbFile = async (file) => {
    if (!file) return;

    if (!window.confirm("上传默认薪资表将覆盖整个界面的基础配置数据库，确定执行吗？")) return;

    try {
      const workbook = new ExcelJS.Workbook();
      const reader = new FileReader();
      
      reader.onload = async (event) => {
        const buffer = event.target.result;
        await workbook.xlsx.load(buffer);
        let wsSal = null;
        workbook.worksheets.forEach(sheet => {
          if (sheet.name.includes('Salary') || sheet.name.includes('工资')) wsSal = sheet;
        });
        if (!wsSal) wsSal = workbook.worksheets[0];
        
        let loaded = [];
        let no = 1;
        
        wsSal.eachRow((row, rowNumber) => {
          if (rowNumber < 4) return;
          const name = row.getCell(2).value;
          const pos = row.getCell(3).value;
          const iqama = row.getCell(4).value;
          
          if (!name || String(name).includes('合计') || String(name).toLowerCase().includes('total')) return;
          
          let iqamaStr = '';
          try {
            iqamaStr = String(Math.floor(Number(iqama))).trim();
          } catch(err) {
            iqamaStr = String(iqama).trim();
          }
          
          const basic = Number(row.getCell(10).value) || 0;
          const perf = Number(row.getCell(11).value) || 0;
          const housing = Number(row.getCell(12).value) || 0;
          const food = Number(row.getCell(13).value) || 0;
          const other = Number(row.getCell(14).value) || 0;
          const remark = row.getCell(25).value || '';
          
          let empType = '';
          if (String(remark).toLowerCase().includes('freelancer') || String(pos).toLowerCase().includes('freelancer')) {
            empType = 'Freelancer';
          }
          
          const iban = row.getCell(28).value || '';
          const bankName = row.getCell(29).value || '';
          
          let normalH = 10;
          if (String(name).toLowerCase().includes('waqas qamar')) normalH = 8;
          if (String(name).toLowerCase().includes('malik adeel')) normalH = 9;
          
          loaded.push({
            no,
            name: String(name).trim(),
            type: empType,
            iqama: iqamaStr,
            position: String(pos || 'Helper').trim(),
            normal_h: normalH,
            basic,
            performance: perf,
            housing,
            food,
            other,
            iban: String(iban).trim(),
            bank_name: String(bankName).trim(),
            backpay: 0.0,
            bonus: 0.0,
            remark: ''
          });
          no++;
        });
        
        if (loaded.length === 0) {
          addToast("未从 Excel 中解析到合法的 GPEC 人人员工资配置记录！", "error");
          return;
        }
        
        setEmployeeData(loaded);
        localStorage.setItem('gepec_salary_calc_db', JSON.stringify(loaded));
        setOriginalDbData(JSON.parse(JSON.stringify(loaded)));
        setDefaultDbFileName(file.name);
        addToast(`🎉 成功解析并批量导入了 ${loaded.length} 名外籍员工基本薪配置数据库！`, 'success');
      };
      reader.readAsArrayBuffer(file);
    } catch(err) {
      alert("解析配置数据库失败: " + err.message);
    }
  };

  const handleDefaultDbUpload = async (e) => {
    const file = e.target.files?.[0];
    if (file) {
      await processDefaultDbFile(file);
    }
  };

  const onDefaultDbDrop = async (e) => {
    e.preventDefault();
    const file = e.dataTransfer.files[0];
    if (file) {
      await processDefaultDbFile(file);
    }
  };

  const processFreeDefaultDbFile = async (file) => {
    if (!file) return;

    if (!window.confirm("上传默认薪资表将覆盖整个界面的 Freelancer 基础配置，确定执行吗？")) return;

    try {
      const workbook = new ExcelJS.Workbook();
      const reader = new FileReader();
      
      reader.onload = async (event) => {
        const buffer = event.target.result;
        await workbook.xlsx.load(buffer);
        let wsSal = null;
        workbook.worksheets.forEach(sheet => {
          if (sheet.name.includes('Salary') || sheet.name.includes('工资')) wsSal = sheet;
        });
        if (!wsSal) wsSal = workbook.worksheets[0];
        
        let loaded = [];
        let no = 1;
        
        wsSal.eachRow((row, rowNumber) => {
          if (rowNumber < 4) return;
          const name = row.getCell(2).value;
          const pos = row.getCell(3).value;
          const iqama = row.getCell(4).value;
          
          if (!name || String(name).includes('合计') || String(name).toLowerCase().includes('total')) return;
          
          let iqamaStr = '';
          try {
            iqamaStr = String(Math.floor(Number(iqama))).trim();
          } catch(err) {
            iqamaStr = String(iqama).trim();
          }
          
          const basic = Number(row.getCell(10).value) || 0;
          const perf = Number(row.getCell(11).value) || 0;
          const housing = Number(row.getCell(12).value) || 0;
          const food = Number(row.getCell(13).value) || 0;
          const other = Number(row.getCell(14).value) || 0;
          const remark = row.getCell(25).value || '';
          
          const iban = row.getCell(28).value || '';
          const bankName = row.getCell(29).value || '';
          
          let normalH = 10;
          if (String(name).toLowerCase().includes('waqas qamar')) normalH = 8;
          if (String(name).toLowerCase().includes('malik adeel')) normalH = 9;
          
          loaded.push({
            no,
            name: String(name).trim(),
            type: 'Freelancer',
            iqama: iqamaStr,
            position: String(pos || 'Helper').trim(),
            normal_h: normalH,
            basic,
            performance: perf,
            housing,
            food,
            other,
            iban: String(iban).trim(),
            bank_name: String(bankName).trim(),
            backpay: 0.0,
            bonus: 0.0,
            remark: String(remark).trim()
          });
          no++;
        });
        
        if (loaded.length === 0) {
          addToast("未从 Excel 中解析到合法的 Freelancer 工资配置记录！", "error");
          return;
        }
        
        const nonFreelancers = employeeData.filter(emp => emp.type !== 'Freelancer');
        const mergedList = [...nonFreelancers, ...loaded];
        
        setEmployeeData(mergedList);
        localStorage.setItem('gepec_salary_calc_db', JSON.stringify(mergedList));
        setOriginalDbData(JSON.parse(JSON.stringify(mergedList)));
        setFreeDefaultDbFileName(file.name);
        addToast(`🎉 成功解析并批量导入了 ${loaded.length} 名 Freelancer 员工薪资配置！`, 'success');
      };
      reader.readAsArrayBuffer(file);
    } catch(err) {
      alert("解析 Freelancer 配置数据库失败: " + err.message);
    }
  };

  const handleFreeDefaultDbUpload = async (e) => {
    const file = e.target.files?.[0];
    if (file) {
      await processFreeDefaultDbFile(file);
    }
  };

  const onFreeDefaultDbDrop = async (e) => {
    e.preventDefault();
    const file = e.dataTransfer.files[0];
    if (file) {
      await processFreeDefaultDbFile(file);
    }
  };

  const handleAddNewEmployee = () => {
    const nextNo = employeeData.length + 1;
    const newEmp = {
      no: nextNo,
      name: "新员工",
      type: "",
      iqama: "",
      position: "Helper",
      normal_h: 10,
      basic: 0.0,
      performance: 0.0,
      housing: 0.0,
      food: 0.0,
      other: 0.0,
      iban: "",
      bank_name: "",
      backpay: 0.0,
      bonus: 0.0,
      remark: ""
    };
    setEmployeeData([...employeeData, newEmp]);
  };

  const handleDeleteEmployee = (idx) => {
    if (window.confirm(`确认要将员工 【${employeeData[idx].name || '新员工'}】 从数据库中离职删除吗？`)) {
      const updated = [...employeeData];
      updated.splice(idx, 1);
      updated.forEach((emp, i) => emp.no = i + 1);
      setEmployeeData(updated);
    }
  };

  // ==========================================
  // 劳务分包商算薪逻辑与函数集
  // ==========================================
  const handleSubRateChange = (sub, position, newRate) => {
    const val = Number(newRate) || 0;
    const updatedRates = { ...subRates };
    updatedRates[sub] = { ...updatedRates[sub], [position]: val };
    setSubRates(updatedRates);
    
    if (selectedSub === sub && subCalcEmployees.length > 0) {
      const reCalculated = subCalcEmployees.map(emp => {
        if (emp.position === position) {
          return { ...emp, rate: val, amount: emp.totalHours * val };
        }
        return emp;
      });
      setSubCalcEmployees(reCalculated);
    }
  };
  
  const handleSaveSubRates = () => {
    localStorage.setItem('gepec_subcontractor_rates', JSON.stringify(subRates));
    addToast('💾 成功保存分包商合同工种单价配置！', 'success');
  };
  
  const handleSubEmpCellChange = (index, field, val) => {
    const updated = [...subCalcEmployees];
    const emp = { ...updated[index] };
    
    if (field === 'rate') {
      const rateNum = Number(val) || 0;
      emp.rate = rateNum;
      emp.amount = emp.totalHours * rateNum;
    } else if (field === 'totalHours') {
      const hoursNum = Number(val) || 0;
      emp.totalHours = hoursNum;
      emp.amount = hoursNum * emp.rate;
    } else if (field === 'position') {
      emp.position = val;
      const currentRates = subRates[selectedSub] || {};
      let newRate = currentRates[val] || 0;
      if (newRate === 0) {
        const valUpper = val.toUpperCase();
        if (valUpper.includes('HELP') || valUpper.includes('LABO')) newRate = currentRates['Labor'] || 0;
        else if (valUpper.includes('RIGG')) newRate = currentRates['Rigger'] || 0;
        else if (valUpper.includes('FORE')) newRate = currentRates['Foreman'] || 0;
      }
      emp.rate = newRate;
      emp.amount = emp.totalHours * newRate;
    } else if (field === 'name') {
      emp.name = val ? val.toUpperCase() : '';
    } else {
      emp[field] = val;
    }
    
    updated[index] = emp;
    setSubCalcEmployees(updated);
  };

  const handleDeleteSubEmployee = (idx) => {
    if (window.confirm(`确认将该分包商人员 【${subCalcEmployees[idx].name || '未定义'}】 从本次核算中移出吗？`)) {
      const updated = [...subCalcEmployees];
      updated.splice(idx, 1);
      updated.forEach((emp, i) => emp.no = i + 1);
      setSubCalcEmployees(updated);
    }
  };

  const handleAddSubEmployee = () => {
    const currentRates = subRates[selectedSub] || {};
    const nextNo = subCalcEmployees.length + 1;
    const newEmp = {
      no: nextNo,
      name: 'NEW EMPLOYEE',
      iqama: '',
      position: 'Labor',
      totalHours: 0,
      rate: currentRates['Labor'] || 12.5,
      amount: 0,
      remark: ''
    };
    setSubCalcEmployees([...subCalcEmployees, newEmp]);
  };

  const processSubAttendanceFile = async (file) => {
    const reader = new FileReader();
    reader.onload = async (e) => {
      try {
        const buffer = e.target.result;
        const workbook = new ExcelJS.Workbook();
        await workbook.xlsx.load(buffer);
        
        let ws = workbook.worksheets[0];
        for (const sheet of workbook.worksheets) {
          const nameUpper = sheet.name.toUpperCase();
          if (nameUpper.includes('SUMMARY') || nameUpper.includes('工时')) {
            ws = sheet;
            break;
          }
        }

        const list = [];
        const invalidRows = []; // 存储不合法工种的行
        const currentRates = subRates[selectedSub] || {};
        const allowedPositionsUpper = Object.keys(currentRates).map(k => k.toUpperCase().trim());

        ws.eachRow((row, rowNumber) => {
          if (rowNumber < 6) return;
          
          // 1. 严格以 Iqama 为唯一有效性数据行校验，沙特 Iqama 是一串 9 到 12 位的纯数字
          const iqama = getCellValueAsString(row.getCell(3)).trim();
          const isIqamaValid = /^\d{9,12}$/.test(iqama);
          if (!isIqamaValid) {
            // 跳过底部的批准签字栏、小计栏和空行
            return;
          }
          
          const name = row.getCell(2).value;
          if (!name) return;
          const nameStr = getCellValueAsString(row.getCell(2)).trim();
          if (!nameStr || nameStr === 'Name' || nameStr.toUpperCase().includes('TOTAL')) return;
          
          const rawPos = getCellValueAsString(row.getCell(4)).trim();
          if (!rawPos) return;

          // 2. 严格根据合同工种识别单价，不允许任何模糊联想映射
          const rawPosUpper = rawPos.toUpperCase().trim();
          let matchedRate = 0;
          let isRateMatched = false;
          
          for (const key of Object.keys(currentRates)) {
            if (key.toUpperCase().trim() === rawPosUpper) {
              matchedRate = currentRates[key];
              isRateMatched = true;
              break;
            }
          }

          // 如果工种完全不存在于合同中，记录错误
          if (!isRateMatched) {
            invalidRows.push({
              rowNum: rowNumber,
              name: nameStr,
              position: rawPos
            });
          }

          let totalHours = 0;
          const col41Val = row.getCell(41).value;
          if (typeof col41Val === 'number') {
            totalHours = col41Val;
          } else if (col41Val && typeof col41Val === 'object' && col41Val.result !== undefined) {
            totalHours = Number(col41Val.result) || 0;
          } else {
            let sum = 0;
            for (let c = 6; c <= 36; c++) {
              const v = row.getCell(c).value;
              if (typeof v === 'number') sum += v;
            }
            totalHours = sum;
          }

          list.push({
            no: list.length + 1,
            name: nameStr.toUpperCase(),
            iqama: iqama,
            position: rawPos,
            totalHours: totalHours,
            rate: matchedRate,
            amount: totalHours * matchedRate,
            remark: ''
          });
        });

        // 3. 如果发现任何工种不合规，直接弹出警告并阻断导入，绝对不计算错误数据
        if (invalidRows.length > 0) {
          const errMsg = `❌ 导入中断！在工时表中检测到以下员工的工种不存在于【${selectedSub}】的合同单价配置中：\n\n` +
            invalidRows.map(err => `• 第 ${err.rowNum} 行：员工【${err.name}】的工种为【${err.position}】`).join('\n') +
            `\n\n为了确保薪资核算的高精确性，请先修改 Excel 里的工种（如改为 Labor、Foreman 等），或先在上方单价配置面板中添加对应的工种后再尝试导入！`;
          alert(errMsg);
          setSubCalcEmployees([]);
          setSubAttendanceFileName('');
          return;
        }

        if (list.length === 0) {
          addToast('⚠️ 未能解析到有效的工时明细，请确认 Excel 格式！', 'warning');
        } else {
          setSubCalcEmployees(list);
          addToast(`🎉 成功解析并匹配了 ${list.length} 名分包商员工工时数据！`, 'success');
        }
      } catch (err) {
        alert("解析分包商工时失败: " + err.message);
      }
    };
    reader.readAsArrayBuffer(file);
  };
  
  const onSubAttendanceDragOver = (e) => e.preventDefault();
  const onSubAttendanceDrop = async (e) => {
    e.preventDefault();
    const file = e.dataTransfer.files[0];
    if (file) {
      setSubAttendanceFileName(file.name);
      await processSubAttendanceFile(file);
    }
  };
  
  const handleSubAttendanceFileSelect = async (e) => {
    const file = e.target.files[0];
    if (file) {
      setSubAttendanceFileName(file.name);
      await processSubAttendanceFile(file);
    }
  };

  const handleSaveSubArchive = () => {
    if (subCalcEmployees.length === 0) {
      addToast('⚠️ 当前无任何计算结果可保存！', 'warning');
      return;
    }
    const archiveTitle = `${subSettleMonth}分包商(${selectedSub})工资`;
    
    try {
      const cached = localStorage.getItem('gepec_subcontractor_archives');
      const archives = cached ? JSON.parse(cached) : {};
      
      archives[archiveTitle] = {
        month: subSettleMonth,
        subName: selectedSub,
        employees: subCalcEmployees,
        savedAt: new Date().toLocaleString()
      };
      
      localStorage.setItem('gepec_subcontractor_archives', JSON.stringify(archives));
      
      const newList = Object.keys(archives).sort().reverse();
      setSubArchivesList(newList);
      setSelectedSubArchive('current');

      // 联动保存到总台账中
      const salaryEntries = subCalcEmployees.map(emp => ({
        iqama: String(emp.iqama || '').trim(),
        name: emp.name || '',
        month: subSettleMonth,
        cycle: `分包商(${selectedSub})`,
        amount: Number(emp.amount) || 0,
        paymentType: selectedSub,
        currency: 'SAR',
        remark: ''
      }));
      if (typeof onSaveSalary === 'function') {
        onSaveSalary(salaryEntries);
      }

      addToast(`💾 成功将本次 【${archiveTitle}】 算薪存档固定至系统中，并已无缝联动同步至薪酬明细总台账！`, 'success');
    } catch (err) {
      alert("保存存档失败: " + err.message);
    }
  };

  const handleSelectSubArchiveChange = (archiveName) => {
    setSelectedSubArchive(archiveName);
    if (archiveName === 'current') {
      setSubCalcEmployees([]);
      setSubAttendanceFileName('');
      addToast('🔄 已切换回当前的实时核算工作台！', 'info');
      return;
    }
    
    try {
      const cached = localStorage.getItem('gepec_subcontractor_archives');
      const archives = cached ? JSON.parse(cached) : {};
      const selected = archives[archiveName];
      if (selected) {
        setSubCalcEmployees(selected.employees || []);
        setSelectedSub(selected.subName || 'YRC');
        setSubSettleMonth(selected.month || '');
        addToast(`📁 成功调出历史归档数据：${archiveName}`, 'success');
      }
    } catch (err) {
      alert("读取存档失败: " + err.message);
    }
  };

  const handleDeleteSubArchive = (archiveName) => {
    if (window.confirm(`确认删除该历史分包商薪酬存档 【${archiveName}】 吗？此操作无法撤销！`)) {
      try {
        const cached = localStorage.getItem('gepec_subcontractor_archives');
        const archives = cached ? JSON.parse(cached) : {};
        delete archives[archiveName];
        
        localStorage.setItem('gepec_subcontractor_archives', JSON.stringify(archives));
        setSubArchivesList(Object.keys(archives).sort().reverse());
        if (selectedSubArchive === archiveName) {
          setSelectedSubArchive('current');
          setSubCalcEmployees([]);
        }
        addToast('🗑️ 成功删除该历史存档！', 'success');
      } catch (err) {
        alert("删除存档失败: " + err.message);
      }
    }
  };

  const handleSubExport = async () => {
    if (subCalcEmployees.length === 0) {
      addToast('⚠️ 无数据可导出！', 'warning');
      return;
    }
    
    try {
      const workbook = new ExcelJS.Workbook();
      const ws = workbook.addWorksheet(`${selectedSub}_Salary_${subSettleMonth}`);
      ws.views = [{ showGridLines: true }];
      
      const headerFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
      const borderStyle = {
        top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
        right: { style: 'thin', color: { argb: 'FFCBD5E1' } }
      };
      
      const titleRow = ws.addRow([`Time Sheet Summary & Salary Calculation - Subcontractor: ${selectedSub} (${subSettleMonth})`]);
      ws.mergeCells('A1:G1');
      titleRow.getCell(1).font = { bold: true, size: 12 };
      titleRow.height = 30;
      titleRow.getCell(1).alignment = { vertical: 'middle', horizontal: 'center' };
      
      ws.addRow([]);
      
      const headers = ["序号 (SN.)", "姓名 (Name)", "居留证 (Iqama No)", "工种 (Position)", "总工作小时 (Total Hours)", "单价 (Rate SAR/hr)", "实发薪资 (Total Salary SAR)"];
      const headerRow = ws.addRow(headers);
      headerRow.height = 25;
      headerRow.eachCell((cell) => {
        cell.fill = headerFill;
        cell.font = { bold: true, size: 10 };
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
        cell.border = borderStyle;
      });
      
      let totalHoursSum = 0;
      let totalAmountSum = 0;
      
      subCalcEmployees.forEach((emp, i) => {
        const row = ws.addRow([
          i + 1,
          emp.name,
          emp.iqama,
          emp.position,
          emp.totalHours,
          emp.rate,
          emp.amount
        ]);
        
        totalHoursSum += emp.totalHours;
        totalAmountSum += emp.amount;
        
        row.getCell(1).alignment = { horizontal: 'center' };
        row.getCell(2).alignment = { horizontal: 'left' };
        row.getCell(3).alignment = { horizontal: 'center' };
        row.getCell(4).alignment = { horizontal: 'left' };
        row.getCell(5).alignment = { horizontal: 'right' };
        row.getCell(6).alignment = { horizontal: 'right' };
        row.getCell(7).alignment = { horizontal: 'right' };
        
        row.eachCell((cell) => {
          cell.border = borderStyle;
          cell.font = { size: 10 };
        });
      });
      
      const totalRow = ws.addRow([
        "Total",
        "",
        "",
        `总人数: ${subCalcEmployees.length}`,
        totalHoursSum,
        "",
        totalAmountSum
      ]);
      totalRow.getCell(1).font = { bold: true };
      totalRow.getCell(4).font = { bold: true };
      totalRow.getCell(5).font = { bold: true };
      totalRow.getCell(7).font = { bold: true };
      
      totalRow.getCell(5).alignment = { horizontal: 'right' };
      totalRow.getCell(7).alignment = { horizontal: 'right' };
      
      totalRow.eachCell((cell) => {
        cell.border = borderStyle;
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
      });
      
      ws.columns = [
        { width: 10 },
        { width: 30 },
        { width: 20 },
        { width: 18 },
        { width: 18 },
        { width: 18 },
        { width: 22 }
      ];
      
      const buffer = await workbook.xlsx.writeBuffer();
      const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const link = document.createElement('a');
      link.href = URL.createObjectURL(blob);
      link.download = `${subSettleMonth}_分包商_${selectedSub}_工资结算表.xlsx`;
      link.click();
      
      addToast('📤 分包商结算大表已成功导出！', 'success');
    } catch (err) {
      alert("导出 Excel 失败: " + err.message);
    }
  };

  // ==========================================
  // Freelancer 自动薪酬核算业务函数集
  // ==========================================
  const processFreeAttendanceFile = async (file) => {
    try {
      const workbook = new ExcelJS.Workbook();
      const reader = new FileReader();
      
      reader.onload = async (event) => {
        const buffer = event.target.result;
        await workbook.xlsx.load(buffer);
        
        let wsAtt = null;
        workbook.worksheets.forEach(sheet => {
          if (sheet.name.includes('Attendence') || sheet.name.includes('考勤')) {
            wsAtt = sheet;
          }
        });
        if (!wsAtt) wsAtt = workbook.worksheets[0];
        
        const attMap = {};
        
        // 动态扫描第三行表头以识别列索引，防止 31 号等有无导致列漂移
        const headerRow = wsAtt.getRow(3);
        let iqamaCol = 5;
        let actualHCol = 38;
        let normalHCol = 43;
        let absentDaysCol = 46;
        let leaveDaysCol = 47;

        for (let c = 1; c <= wsAtt.columnCount; c++) {
          const val = getCellValueAsString(headerRow.getCell(c)).trim().toLowerCase();
          if (val.includes('iqama')) {
            iqamaCol = c;
          } else if (val.includes('actual') && val.includes('work') && val.includes('hour')) {
            actualHCol = c;
          } else if (val.includes('normal') && val.includes('work') && val.includes('hour')) {
            normalHCol = c;
          } else if (val.includes('absent')) {
            absentDaysCol = c;
          } else if (val.includes('leave')) {
            leaveDaysCol = c;
          }
        }

        wsAtt.eachRow((row, rowNumber) => {
          if (rowNumber < 3) return;
          const iqamaRaw = getCellValueAsString(row.getCell(iqamaCol)).trim();
          if (!iqamaRaw) return;
          
          let iqamaStr = '';
          const numMatch = iqamaRaw.match(/\d+/);
          if (numMatch) {
            iqamaStr = numMatch[0];
          } else {
            iqamaStr = iqamaRaw;
          }
          
          const getNum = (cellIndex) => {
            const cellStr = getCellValueAsString(row.getCell(cellIndex)).trim();
            const val = Number(cellStr);
            return isNaN(val) ? 0 : val;
          };

          const actualH = getNum(actualHCol);
          const normalH = getNum(normalHCol) || 10;
          const absentDays = getNum(absentDaysCol);
          const leaveDays = getNum(leaveDaysCol);
          
          const daysDetail = [];
          // 从第 8 列起，动态打卡到实际工作工时前一列
          for (let c = 8; c < actualHCol; c++) {
            daysDetail.push(row.getCell(c).value);
          }
          
          attMap[iqamaStr] = {
            actualH,
            normalH,
            absentDays,
            leaveDays,
            daysDetail
          };
        });
        
        const workDaysVal = Number(freeWorkDays) || 26;
        const updatedEmployees = employeeData.map(emp => {
          if (emp.type !== 'Freelancer') return emp;
          const iqamaKey = String(emp.iqama).trim();
          const att = attMap[iqamaKey] || {
            actualH: workDaysVal * emp.normal_h,
            normalH: emp.normal_h,
            absentDays: 0,
            leaveDays: 0,
            daysDetail: []
          };
          
          const H = emp.normal_h;
          const S = workDaysVal * H;
          const ActualH = att.actualH;
          const OT = ActualH - S;
          
          const rateOt = (emp.basic + emp.performance) / S;
          const otPay = Math.round(rateOt * OT * 100) / 100;
          const totalSalary = emp.basic + emp.performance + emp.housing + emp.food + emp.other;
          
          const absDed = Math.round((((att.absentDays / workDaysVal) * emp.food) + ((att.leaveDays / workDaysVal) * (emp.housing + emp.food))) * 100) / 100;
          const netPay = Math.round((totalSalary + (emp.backpay || 0) + (emp.bonus || 0) + otPay - absDed) * 100) / 100;
          
          return {
            ...emp,
            should_h: S,
            actual_h: ActualH,
            ot_h: OT,
            ot_payment: otPay,
            total_salary: totalSalary,
            abs_deduction: absDed,
            net_pay: netPay,
            absent_days: att.absentDays,
            leave_days: att.leaveDays,
            days_detail: att.daysDetail
          };
        });
        
        setEmployeeData(updatedEmployees);
        setIsFreeSettleView(true);
        addToast('📅 Freelancer 考勤表成功解析！工资测算自动核算完成。', 'success');
      };
      reader.readAsArrayBuffer(file);
    } catch (err) {
      alert("考勤解析失败: " + err.message);
    }
  };

  const processFreeAdjustFile = async (file) => {
    try {
      const workbook = new ExcelJS.Workbook();
      const reader = new FileReader();
      
      reader.onload = async (event) => {
        const buffer = event.target.result;
        await workbook.xlsx.load(buffer);
        const ws = workbook.worksheets[0];
        
        const adjustMap = {};
        ws.eachRow((row, rowNumber) => {
          if (rowNumber < 4) return;
          const iqama = row.getCell(3).value;
          const amount = Number(row.getCell(4).value) || 0;
          const reason = row.getCell(5).value || '';
          
          if (!iqama) return;
          let iqamaStr = '';
          try {
            iqamaStr = String(Math.floor(Number(iqama))).trim();
          } catch(err) {
            iqamaStr = String(iqama).trim();
          }
          
          adjustMap[iqamaStr] = { amount, reason: String(reason).trim() };
        });
        
        let matchCount = 0;
        const updated = employeeData.map(emp => {
          if (emp.type !== 'Freelancer') return emp;
          const iqamaKey = String(emp.iqama).trim();
          if (adjustMap[iqamaKey]) {
            matchCount++;
            const adj = adjustMap[iqamaKey];
            const newBackpay = adj.amount;
            const totalSalary = emp.basic + emp.performance + emp.housing + emp.food + emp.other;
            const netPay = Math.round((totalSalary + newBackpay + (emp.bonus || 0) + (emp.ot_payment || 0) - (emp.abs_deduction || 0)) * 100) / 100;
            
            return {
              ...emp,
              backpay: newBackpay,
              remark: adj.reason || emp.remark || '',
              net_pay: netPay
            };
          }
          return emp;
        });
        
        setEmployeeData(updated);
        addToast(`📤 导入调整明细成功！共匹配并回填 ${matchCount} 名 Freelancer。请预览并保存。`, 'success');
      };
      reader.readAsArrayBuffer(file);
    } catch (err) {
      alert("调整明细解析失败: " + err.message);
    }
  };

  const archiveFreeCurrentMonth = () => {
    if (!isFreeSettleView || isFreeHistoricalView) return;
    
    const defaultName = "2026年6月";
    const monthName = window.prompt("📝 请输入本期 Freelancer 算薪存档的月份名称：", defaultName);
    if (!monthName || !monthName.trim()) return;
    
    const cachedArchives = localStorage.getItem('gepec_freelancer_archives');
    let archiveObj = cachedArchives ? JSON.parse(cachedArchives) : {};
    
    archiveObj[monthName.trim()] = {
      work_days: Number(freeWorkDays) || 26,
      employees: employeeData
    };
    
    localStorage.setItem('gepec_freelancer_archives', JSON.stringify(archiveObj));
    
    const newList = Object.keys(archiveObj).sort().reverse();
    setFreeArchivesList(newList);
    setSelectedFreeArchive(monthName.trim());
    
    setIsFreeHistoricalView(true);
    setIsFreeSettleView(true);
    addToast(`🔒 Freelancer 薪资账单已归档为 【${monthName.trim()}】！`, 'success');
  };

  const handleFreeArchiveSwitch = (e) => {
    const val = e.target.value;
    setSelectedFreeArchive(val);
    
    if (val === 'current') {
      setIsFreeHistoricalView(false);
      setIsFreeSettleView(false);
      setFreeAttendanceFileName('');
      setFreeAttendanceFileSelected(null);
      setFreeAdjustFileName('');
      
      const cached = localStorage.getItem('gepec_salary_calc_db');
      if (cached) {
        setEmployeeData(JSON.parse(cached));
      } else {
        setEmployeeData(getInitialDb());
      }
    } else {
      const cachedArchives = localStorage.getItem('gepec_freelancer_archives');
      if (cachedArchives) {
        const archiveObj = JSON.parse(cachedArchives);
        const data = archiveObj[val];
        if (data) {
          setEmployeeData(data.employees);
          setFreeWorkDays(data.work_days);
          setIsFreeHistoricalView(true);
          setIsFreeSettleView(true);
          addToast(`已成功载入只读历史 Freelancer 月份：${val}`, 'info');
        }
      }
    }
  };

  const handleResetFreeCalculation = () => {
    setSelectedFreeArchive('current');
    setIsFreeHistoricalView(false);
    setIsFreeSettleView(false);
    setFreeAttendanceFileName('');
    setFreeAttendanceFileSelected(null);
    setFreeAdjustFileName('');
    
    const cached = localStorage.getItem('gepec_salary_calc_db');
    if (cached) {
      setEmployeeData(JSON.parse(cached));
    } else {
      setEmployeeData(getInitialDb());
    }
  };

  const handleFreeCalculatorExport = async () => {
    if (filteredFreeEmployees.length === 0) {
      addToast('⚠️ 当前无数据可导出！', 'warning');
      return;
    }
    try {
      const workbook = new ExcelJS.Workbook();
      const wsAtt = workbook.addWorksheet('Attendence_Summary');
      wsAtt.views = [{ showGridLines: true }];
      
      const datesSeq = [16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15];
      const attHeaders = [
        "SN.", "Dept.", "Name", "Position", "IQAMA", "Time Sheet Situation", "Type",
        ...datesSeq,
        "Actual\nWork Hours", "Adjust Hours", "Should\nWork\nHours", "Overtime Hours", 
        "Normal\nWork Days", "Normal\nWork Hours", "Ramadan Work Day", "Ramadan Work Hours", 
        "Absent \nDays", "Leave Days", "Pubilc Days", "出勤率", "Team（6.21）", "Remark"
      ];
      wsAtt.addRow(attHeaders);
      
      filteredFreeEmployees.forEach((emp, i) => {
        const detail = emp.days_detail || Array(31).fill("");
        wsAtt.addRow([
          i + 1,
          "KSA",
          emp.name,
          emp.position,
          emp.iqama ? Number(emp.iqama) || emp.iqama : "",
          "Active",
          emp.type || "Freelancer",
          ...detail,
          emp.actual_h || 0,
          0,
          emp.should_h || 0,
          emp.ot_h || 0,
          freeWorkDays,
          emp.normal_h || 10,
          "",
          "",
          emp.absent_days || 0,
          emp.leave_days || 0,
          "",
          "",
          "",
          emp.remark || ""
        ]);
      });
      
      const wsSal = workbook.addWorksheet('Salary_Calculation');
      wsSal.views = [{ showGridLines: true }];
      
      const salHeaders = [
        "序号\n(SN.)", "用工性质\n(Type)", "姓名\n(Name)", "职位\n(Position)", "居留证\n(Iqama No)",
        "合同正班\n工时\n(Hrs)", "基本工资\n(Basic SAR)", "绩效工资\n(Perf. SAR)", "住房补贴\n(Housing SAR)", "伙食补贴\n(Food SAR)", "其他补贴\n(Other SAR)", "应发总工资\n(Total SAR)",
        "正班天数\n(Days)", "实际上班\n总工时\n(Actual Hrs)", "正班标准\n总工时\n(Should Hrs)", "加班工时\n(OT Hrs)", "加班费\n(OT Pay SAR)", "补发/扣除\n(Adjust SAR)",
        "旷工扣除\n(Absent SAR)", "实发净薪\n(Net Pay SAR)", "签名\n(Signature)", "备注\n(Remark)"
      ];
      wsSal.addRow(salHeaders);
      
      filteredFreeEmployees.forEach((emp, i) => {
        wsSal.addRow([
          i + 1,
          emp.type || "Freelancer",
          emp.name,
          emp.position,
          emp.iqama ? Number(emp.iqama) || emp.iqama : "",
          emp.normal_h || 10,
          emp.basic || 0,
          emp.performance || 0,
          emp.housing || 0,
          emp.food || 0,
          emp.other || 0,
          emp.total_salary || 0,
          freeWorkDays,
          emp.actual_h || 0,
          emp.should_h || 0,
          emp.ot_h || 0,
          emp.ot_payment || 0,
          emp.backpay || 0,
          emp.abs_deduction || 0,
          emp.net_pay || 0,
          "",
          emp.remark || ""
        ]);
      });
      
      const buffer = await workbook.xlsx.writeBuffer();
      const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const link = document.createElement('a');
      link.href = URL.createObjectURL(blob);
      link.download = `Freelancer_算薪核算表_${freeWorkDays}天_${new Date().toISOString().slice(0, 7)}.xlsx`;
      link.click();
      
      addToast('📤 Freelancer 计算表导出成功！', 'success');
    } catch (err) {
      alert("导出工资表失败: " + err.message);
    }
  };

  const onFreeAttendanceDragOver = (e) => e.preventDefault();
  const onFreeAttendanceDrop = async (e) => {
    e.preventDefault();
    const file = e.dataTransfer.files[0];
    if (file) {
      setFreeAttendanceFileName(file.name);
      setFreeAttendanceFileSelected(file);
      await processFreeAttendanceFile(file);
    }
  };

  const handleFreeAttendanceFileSelect = async (e) => {
    const file = e.target.files?.[0];
    if (file) {
      setFreeAttendanceFileName(file.name);
      setFreeAttendanceFileSelected(file);
      await processFreeAttendanceFile(file);
    }
  };

  const onFreeAdjustDragOver = (e) => e.preventDefault();
  const onFreeAdjustDrop = async (e) => {
    e.preventDefault();
    const file = e.dataTransfer.files[0];
    if (file) {
      setFreeAdjustFileName(file.name);
      await processFreeAdjustFile(file);
    }
  };

  const handleFreeAdjustFileSelect = async (e) => {
    const file = e.target.files?.[0];
    if (file) {
      setFreeAdjustFileName(file.name);
      await processFreeAdjustFile(file);
    }
  };

  // ==========================================
  // 前端 Excel 联动计算公式无损导出 (GPEC Excel 导出)
  // ==========================================
  const handleCalculatorExport = async () => {
    try {
      const workbook = new ExcelJS.Workbook();
      
      // Sheet 1: Attendence_Summary
      const wsAtt = workbook.addWorksheet('Attendence_Summary');
      wsAtt.views = [{ showGridLines: true }];
      
      const datesSeq = [16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15];
      const attHeaders = [
        "SN.", "Dept.", "Name", "Position", "IQAMA", "Time Sheet Situation", "Type",
        ...datesSeq,
        "Actual\nWork Hours", "Adjust Hours", "Should\nWork\nHours", "Overtime Hours", 
        "Normal\nWork Days", "Normal\nWork Hours", "Ramadan Work Day", "Ramadan Work Hours", 
        "Absent \nDays", "Leave Days", "Pubilc Days", "出勤率", "Team（6.21）", "Remark"
      ];
      wsAtt.addRow(attHeaders);
      
      employeeData.forEach((emp) => {
        const r_num = wsAtt.actualRow + 1;
        const rowData = [
          emp.no, "GPEC Dept.", emp.name, emp.position || 'Helper', emp.iqama,
          emp.type || 'PIF6', '负责'
        ];
        
        let daysDetail = emp.days_detail;
        if (!daysDetail || daysDetail.length < 31) {
          daysDetail = [];
          const dayVal = emp.normal_h || 10;
          for (let d = 0; d < 31; d++) {
            if (d < (emp.leave_days || 0)) daysDetail.push('L');
            else if (d < ((emp.leave_days || 0) + (emp.absent_days || 0))) daysDetail.push(null);
            else daysDetail.push(dayVal);
          }
        }
        
        rowData.push(...daysDetail);
        
        // 考勤相关原生公式
        const actualFormula = `=SUM(H${r_num}:AL${r_num})-AN${r_num}`;
        const shouldFormula = `=AQ${r_num}*AR${r_num}+AS${r_num}*AT${r_num}`;
        const otFormula = `=AM${r_num}-AO${r_num}`;
        const rateFormula = `=ROUND(1-((AU${r_num}+AV${r_num})/(AQ${r_num}+AS${r_num})),2)`;
        
        rowData.push(
          { formula: actualFormula }, // AM
          null, // AN Adjust
          { formula: shouldFormula }, // AO
          { formula: otFormula }, // AP
          Number(workDays) || 26, // AQ
          emp.normal_h || 10, // AR
          0, // AS
          6, // AT
          { formula: `=COUNTBLANK(H${r_num}:AL${r_num})` }, // AU
          { formula: `=COUNTIF(H${r_num}:AL${r_num},"L")` }, // AV
          { formula: `=COUNTIF(H${r_num}:AL${r_num},"P")` }, // AW
          { formula: rateFormula }, // AX
          null, // AY
          emp.type || null // AZ
        );
        wsAtt.addRow(rowData);
      });

      // Sheet 2: Salary_Sheet
      const wsSal = workbook.addWorksheet('Salary_Sheet');
      wsSal.views = [{ showGridLines: true }];
      
      wsSal.addRow([" Khulis Solar PV Plant Construction Project "]);
      wsSal.mergeCells("A1:AE1");
      
      wsSal.addRow([
        "No.", "Name", "Position", "IQAMA", "Month", "Timesheet", "", "", "", 
        "Standard Salary\n(Pay&Allowance)", "", "", "", "", "", "Backpay", "Bonus", 
        "Overtime Pay", "Absence Deduction", "Payable Wage    (SAR)", "Insurance (GOSI)", 
        "", "", "Net Pay Wage\n(SAR)", "Remark", "", "上月发放项目", "本月发放银行卡（IBAN）", 
        "本月发放银行卡（Bank Name）", "银行卡号检测", "备注"
      ]);
      wsSal.mergeCells("F2:I2");
      wsSal.mergeCells("J2:N2");
      wsSal.mergeCells("U2:W2");
      
      wsSal.addRow([
        null, null, null, null, null, "Days of Attendance", "Days of \nAbsent ", 
        "Days of \nOn Leave", "Overtime\n(Hours)", "Basic \nWage", "Performance Bonus", 
        "Housing\nAllowance", "Food \nAllowance", "Other\nAllowance", "Total", 
        null, null, null, null, null, "Annuity(9%)", "Unemployment Insurance\n(0.75%)", 
        "Total", null, null, null, null, null, null, null, null
      ]);

      employeeData.forEach((emp) => {
        const r_num = wsSal.actualRow + 1;
        
        const absFormula = `=VLOOKUP(D${r_num},Attendence_Summary!E:AU,43,FALSE)`;
        const lvFormula = `=VLOOKUP(D${r_num},Attendence_Summary!E:AV,44,FALSE)`;
        const otHFormula = `=VLOOKUP(D${r_num},Attendence_Summary!E:AP,38,FALSE)`;
        
        const totalFormula = `=SUM(J${r_num}:N${r_num})`;
        const otPayFormula = `=ROUND((J${r_num}+K${r_num})/VLOOKUP(D${r_num},Attendence_Summary!E:AO,37,FALSE)*I${r_num}*1,2)`;
        const absDedFormula = `=ROUND(G${r_num}/F${r_num}*M${r_num},2)+ROUND(H${r_num}/F${r_num}*(L${r_num}+M${r_num}),2)`;
        const payableFormula = `=ROUND(O${r_num}+P${r_num}+Q${r_num}+R${r_num}-S${r_num},2)`;
        const netPayFormula = `=T${r_num}-W${r_num}`;
        
        wsSal.addRow([
          emp.no, emp.name, emp.position || 'Helper', emp.iqama, 'June',
          Number(workDays) || 26,
          { formula: absFormula },
          { formula: lvFormula },
          { formula: otHFormula },
          emp.basic || 0,
          emp.performance || 0,
          emp.housing || 0,
          emp.food || 0,
          emp.other || 0,
          { formula: totalFormula },
          emp.backpay || 0,
          emp.bonus || 0,
          { formula: otPayFormula },
          { formula: absDedFormula },
          { formula: payableFormula },
          0, 0,
          { formula: `=U${r_num}+V${r_num}` },
          { formula: netPayFormula },
          emp.type || null,
          null,
          emp.type ? 'GPEC' : 'PIF6',
          emp.iban || '',
          emp.bank_name || '',
          { formula: `=LEN(AB${r_num})` },
          emp.remark || null
        ]);
      });

      const lastRow = employeeData.length + 3;
      const totR = lastRow + 1;
      
      wsSal.addRow([
        "-", "合计 (Totals)", "-", "-", "-",
        { formula: `=SUM(F4:F${lastRow})` },
        { formula: `=SUM(G4:G${lastRow})` },
        { formula: `=SUM(H4:H${lastRow})` },
        { formula: `=SUM(I4:I${lastRow})` },
        { formula: `=SUM(J4:J${lastRow})` },
        { formula: `=SUM(K4:K${lastRow})` },
        { formula: `=SUM(L4:L${lastRow})` },
        { formula: `=SUM(M4:M${lastRow})` },
        { formula: `=SUM(N4:N${lastRow})` },
        { formula: `=SUM(O4:O${lastRow})` },
        { formula: `=SUM(P4:P${lastRow})` },
        { formula: `=SUM(Q4:Q${lastRow})` },
        { formula: `=SUM(R4:R${lastRow})` },
        { formula: `=SUM(S4:S${lastRow})` },
        { formula: `=SUM(T4:T${lastRow})` },
        { formula: `=SUM(U4:U${lastRow})` },
        { formula: `=SUM(V4:V${lastRow})` },
        { formula: `=SUM(W4:W${lastRow})` },
        { formula: `=SUM(X4:X${lastRow})` },
        "-", "-", "-", "-", "-",
        { formula: `=SUM(AD4:AD${lastRow})` },
        "-"
      ]);

      // 美化 ExcelJS 样式
      const titleFont = { name: 'Microsoft YaHei', size: 14, bold: true, color: { argb: 'FFFFFFFF' } };
      const titleFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E78' } };
      
      const headerFont = { name: 'Microsoft YaHei', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
      const headerFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF2F5597' } };
      
      const dataFont = { name: 'Microsoft YaHei', size: 9 };
      const freelancerFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFFCC' } };
      const totalFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF2F2F2' } };
      
      const thinBorder = {
        top: { style: 'thin', color: { argb: 'D9D9D9' } },
        bottom: { style: 'thin', color: { argb: 'D9D9D9' } },
        left: { style: 'thin', color: { argb: 'D9D9D9' } },
        right: { style: 'thin', color: { argb: 'D9D9D9' } }
      };

      wsSal.getRow(1).height = 40;
      wsSal.getCell('A1').font = titleFont;
      wsSal.getCell('A1').fill = titleFill;
      wsSal.getCell('A1').alignment = { horizontal: 'center', vertical: 'middle' };

      for (let r = 2; r <= 3; r++) {
        wsSal.getRow(r).height = 25;
        wsSal.getRow(r).eachCell(cell => {
          cell.font = headerFont;
          cell.fill = headerFill;
          cell.border = thinBorder;
          cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        });
      }

      for (let r = 4; r <= lastRow; r++) {
        wsSal.getRow(r).height = 20;
        const isFreelancer = employeeData[r-4].type === 'Freelancer';
        wsSal.getRow(r).eachCell((cell, col) => {
          cell.font = dataFont;
          cell.border = thinBorder;
          if (isFreelancer) cell.fill = freelancerFill;
          
          if ([1, 4, 5, 6, 7, 8, 9, 21, 22, 23, 27, 30].includes(col)) {
            cell.alignment = { horizontal: 'center', vertical: 'middle' };
          } else if ([2, 3, 25, 28, 29, 31].includes(col)) {
            cell.alignment = { horizontal: 'left', vertical: 'middle' };
          } else {
            cell.alignment = { horizontal: 'right', vertical: 'middle' };
            cell.numFmt = '#,##0.00';
          }
        });
      }

      wsSal.getRow(totR).height = 24;
      wsSal.getRow(totR).eachCell((cell, col) => {
        cell.font = { name: 'Microsoft YaHei', size: 10, bold: true };
        cell.fill = totalFill;
        cell.border = thinBorder;
        if ([6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24].includes(col)) {
          cell.alignment = { horizontal: 'right', vertical: 'middle' };
          cell.numFmt = '#,##0.00';
        } else {
          cell.alignment = { horizontal: 'center', vertical: 'middle' };
        }
      });

      // 自动设置列宽
      for (let col = 1; col <= 31; col++) {
        let maxLen = 10;
        for (let row = 3; row <= totR; row++) {
          const val = wsSal.getRow(row).getCell(col).value;
          if (val && typeof val !== 'object') {
            maxLen = Math.max(maxLen, String(val).length);
          }
        }
        wsSal.getColumn(col).width = Math.min(maxLen + 3, 30);
      }

      const buffer = await workbook.xlsx.writeBuffer();
      const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const link = document.createElement('a');
      link.href = URL.createObjectURL(blob);
      link.download = `GPEC外籍员工工资表_${selectedArchive === 'current' ? '实时核算' : selectedArchive}.xlsx`;
      link.click();
      addToast('💾 原生 Excel 公式工资表导出成功！', 'success');
    } catch(err) {
      alert("导出工资表失败: " + err.message);
    }
  };

  // ==========================================
  // 实时模糊检索过滤后的员工配置列表
  // ==========================================
  const filteredCalcEmployees = useMemo(() => {
    // 强制过滤排除 Freelancer
    const base = employeeData.filter(emp => emp.type !== 'Freelancer');
    if (!searchQuery) return base;
    return base.filter(emp => {
      const name = String(emp.name || '').toLowerCase();
      const iqama = String(emp.iqama || '').toLowerCase();
      return name.includes(searchQuery.toLowerCase()) || iqama.includes(searchQuery.toLowerCase());
    });
  }, [employeeData, searchQuery]);

  // ==========================================
  // Freelancer 自动薪酬核算的员工过滤与合计
  // ==========================================
  const filteredFreeEmployees = useMemo(() => {
    const base = employeeData.filter(emp => emp.type === 'Freelancer');
    if (!freeSearchQuery) return base;
    return base.filter(emp => {
      const name = String(emp.name || '').toLowerCase();
      const iqama = String(emp.iqama || '').toLowerCase();
      return name.includes(freeSearchQuery.toLowerCase()) || iqama.includes(freeSearchQuery.toLowerCase());
    });
  }, [employeeData, freeSearchQuery]);

  const freeTotals = useMemo(() => {
    let sumBasic = 0, sumPerf = 0, sumHousing = 0, sumFood = 0, sumOther = 0, sumTotalSal = 0;
    let sumShouldH = 0, sumActualH = 0, sumOtH = 0, sumBackpay = 0, sumBonus = 0, sumOtPay = 0;
    let sumAbsent = 0, sumLeave = 0, sumAbsDeduct = 0, sumNetPay = 0;

    filteredFreeEmployees.forEach(emp => {
      sumBasic += emp.basic || 0;
      sumPerf += emp.performance || 0;
      sumHousing += emp.housing || 0;
      sumFood += emp.food || 0;
      sumOther += emp.other || 0;
      sumTotalSal += emp.total_salary || 0;
      
      sumShouldH += emp.should_h || 0;
      sumActualH += emp.actual_h || 0;
      sumOtH += emp.ot_h || 0;
      sumBackpay += emp.backpay || 0;
      sumBonus += emp.bonus || 0;
      sumOtPay += emp.ot_payment || 0;
      sumAbsent += emp.absent_days || 0;
      sumLeave += emp.leave_days || 0;
      sumAbsDeduct += emp.abs_deduction || 0;
      sumNetPay += emp.net_pay || 0;
    });

    return {
      sumBasic, sumPerf, sumHousing, sumFood, sumOther, sumTotalSal,
      sumShouldH, sumActualH, sumOtH, sumBackpay, sumBonus, sumOtPay,
      sumAbsent, sumLeave, sumAbsDeduct, sumNetPay
    };
  }, [filteredFreeEmployees]);

  // 合计数据大表
  const totals = useMemo(() => {
    let sumBasic = 0, sumPerf = 0, sumHousing = 0, sumFood = 0, sumOther = 0, sumTotalSal = 0;
    let sumShouldH = 0, sumActualH = 0, sumOtH = 0, sumBackpay = 0, sumBonus = 0, sumOtPay = 0;
    let sumAbsent = 0, sumLeave = 0, sumAbsDeduct = 0, sumNetPay = 0;

    filteredCalcEmployees.forEach(emp => {
      sumBasic += emp.basic || 0;
      sumPerf += emp.performance || 0;
      sumHousing += emp.housing || 0;
      sumFood += emp.food || 0;
      sumOther += emp.other || 0;
      sumTotalSal += emp.total_salary || 0;
      
      sumShouldH += emp.should_h || 0;
      sumActualH += emp.actual_h || 0;
      sumOtH += emp.ot_h || 0;
      sumBackpay += emp.backpay || 0;
      sumBonus += emp.bonus || 0;
      sumOtPay += emp.ot_payment || 0;
      sumAbsent += emp.absent_days || 0;
      sumLeave += emp.leave_days || 0;
      sumAbsDeduct += emp.abs_deduction || 0;
      sumNetPay += emp.net_pay || 0;
    });

    return {
      sumBasic, sumPerf, sumHousing, sumFood, sumOther, sumTotalSal,
      sumShouldH, sumActualH, sumOtH, sumBackpay, sumBonus, sumOtPay,
      sumAbsent, sumLeave, sumAbsDeduct, sumNetPay
    };
  }, [filteredCalcEmployees]);

  // ==========================================
  // 原有台账批量录入的表单处理 (原有台账)
  // ==========================================
  const handleManualSubmit = (e) => {
    e.preventDefault();
    if (!isLoggedIn) {
      addToast('您当前处于只读模式，请先登录管理员账号！', 'warning');
      onRequireLogin();
      return;
    }

    const trimmedIqama = newSalary.iqama.trim();
    if (!trimmedIqama) {
      addToast('请输入员工唯一标识 IQAMA！', 'warning');
      return;
    }

    const matchedPerson = dbPersonMap.get(trimmedIqama);
    const amountVal = Number(newSalary.amount);
    
    if (isNaN(amountVal) || amountVal <= 0) {
      addToast('请输入合法正数的发放金额！', 'warning');
      return;
    }

    const cycle = calculateCycle(newSalary.month);

    const payload = {
      iqama: trimmedIqama,
      name: matchedPerson ? matchedPerson.name : '外籍员工',
      month: newSalary.month,
      cycle,
      amount: amountVal,
      paymentType: newSalary.paymentType,
      currency: 'SAR'
    };

    onSaveSalary(payload);
    addToast('✓ 薪资发放流水录入成功！', 'success');

    setNewSalary({
      iqama: '',
      month: newSalary.month,
      amount: '',
      paymentType: 'Company IQAMA'
    });
  };

  const handleFileUpload = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;

    try {
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(file);
      const worksheet = workbook.worksheets[0];
      
      let importedSalaries = [];
      worksheet.eachRow((row, rowNumber) => {
        if (rowNumber === 1) return; // 跳过表头
        
        const iqamaVal = getCellValueAsString(row.getCell(1));
        const nameVal = getCellValueAsString(row.getCell(2));
        const monthVal = getCellValueAsString(row.getCell(3));
        const amountVal = getCellValueAsString(row.getCell(4));
        const paymentTypeVal = getCellValueAsString(row.getCell(5));
        
        if (!iqamaVal || !monthVal || !amountVal) return;
        
        importedSalaries.push({
          iqama: iqamaVal,
          name: nameVal || '外籍员工',
          month: monthVal,
          cycle: calculateCycle(monthVal),
          amount: Number(amountVal) || 0,
          paymentType: PAYMENT_TYPES.includes(paymentTypeVal) ? paymentTypeVal : 'Company IQAMA',
          currency: 'SAR'
        });
      });
      
      if (importedSalaries.length === 0) {
        addToast('Excel 未匹配到合法的发放数据！', 'warning');
        return;
      }
      
      importedSalaries.forEach(item => {
        onSaveSalary(item);
      });
      
      addToast(`🎉 成功导入 ${importedSalaries.length} 笔台账流水发放明细！`, 'success');
    } catch(err) {
      alert("导入文件出错: " + err.message);
    }
  };

  const exportToExcel = async () => {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('薪资明细汇总清单');
    
    worksheet.views = [{ showGridLines: true }];
    worksheet.addRow(['GPEC 项目外籍人员薪酬台账汇总流水账']);
    worksheet.mergeCells('A1:G1');
    worksheet.getRow(1).height = 30;
    worksheet.getCell('A1').font = { name: 'Microsoft YaHei', bold: true, size: 12, color: { argb: 'FFFFFFFF' } };
    worksheet.getCell('A1').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0284C7' } };
    worksheet.getCell('A1').alignment = { horizontal: 'center', vertical: 'middle' };

    const headers = ['序号', '姓名', '居留证 (IQAMA)', '用工类型', '工资账期', '实发周期', '发放金额 (SAR)'];
    worksheet.addRow(headers);
    worksheet.getRow(2).height = 24;
    worksheet.getRow(2).eachCell(cell => {
      cell.font = { name: 'Microsoft YaHei', bold: true, size: 10 };
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
    });

    filteredSalaryList.forEach((item, index) => {
      worksheet.addRow([
        index + 1,
        item.name,
        item.iqama,
        item.paymentType,
        item.month,
        item.cycle,
        item.amount
      ]);
    });

    worksheet.eachRow((row, rowNumber) => {
      if (rowNumber < 3) return;
      row.height = 20;
      row.eachCell((cell, col) => {
        cell.font = { name: 'Microsoft YaHei', size: 9 };
        cell.border = {
          top: { style: 'thin', color: { argb: 'FFE5DFD5' } },
          bottom: { style: 'thin', color: { argb: 'FFE5DFD5' } },
          left: { style: 'thin', color: { argb: 'FFE5DFD5' } },
          right: { style: 'thin', color: { argb: 'FFE5DFD5' } }
        };
        if (col === 7) {
          cell.alignment = { horizontal: 'right', vertical: 'middle' };
          cell.numFmt = '#,##0.00';
        } else {
          cell.alignment = { horizontal: 'center', vertical: 'middle' };
        }
      });
    });

    worksheet.columns.forEach(column => {
      let maxLength = 0;
      column.eachCell({ includeEmpty: true }, cell => {
        const val = cell.value;
        if (val) maxLength = Math.max(maxLength, String(val).length);
      });
      column.width = Math.max(maxLength + 4, 12);
    });

    const exportTime = new Date().toLocaleString('zh-CN', { timeZone: 'Asia/Riyadh' }) || new Date().toLocaleString();
    worksheet.addRow([]);
    const footerRow = worksheet.addRow([`导出时间: ${exportTime} (沙特时间) | 实发总薪资: ${filteredSalaryList.reduce((a,c)=>a+(Number(c.amount)||0), 0).toLocaleString()} SAR`]);
    footerRow.getCell(1).font = { name: 'Microsoft YaHei', italic: true, size: 9, color: { argb: 'FF888888' } };
    worksheet.mergeCells(`A${footerRow.number}:G${footerRow.number}`);

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = `薪酬台账汇总_${new Date().toISOString().split('T')[0]}.xlsx`;
    link.click();
    addToast('薪资台账导出成功', 'success');
  };

  return (
    <div style={{ width: '100%', maxWidth: '100%', overflow: 'hidden' }}>
      {/* 动态注入极其独立且保真的样式表，使布局完美自适应 */}
      <style>{`
        /* 拖拽及页面极致宽屏自适应样式 */
        .calc-control-grid {
          display: grid;
          grid-template-columns: 1.15fr 1fr 1fr 1fr;
          gap: 10px;
          margin-bottom: 15px;
          width: 100%;
        }
        .calc-drag-box {
          border: 1.5px dashed #cbd5e1;
          border-radius: 8px;
          background: rgba(255, 255, 255, 0.4);
          display: flex;
          flex-direction: column;
          justify-content: center;
          align-items: center;
          padding: 6px 10px;
          height: 76px;
          cursor: pointer;
          transition: all 0.25s cubic-bezier(0.4, 0, 0.2, 1);
          box-sizing: border-box;
          position: relative;
        }
        .calc-drag-box:hover, .calc-drag-box.dragover {
          border-color: var(--color-primary, #b94b32);
          background: rgba(255, 255, 255, 0.85);
          transform: translateY(-1px);
          box-shadow: 0 4px 12px rgba(185, 75, 50, 0.06);
        }
        .calc-drag-box.adjust-box {
          border-color: #f87171;
        }
        .calc-drag-box.adjust-box:hover, .calc-drag-box.adjust-box.dragover {
          border-color: #ef4444;
          box-shadow: 0 4px 12px rgba(239, 68, 68, 0.06);
        }
        .calc-drag-box.salary-db-box {
          border-color: #34d399;
        }
        .calc-drag-box.salary-db-box:hover, .calc-drag-box.salary-db-box.dragover {
          border-color: #10b981;
          box-shadow: 0 4px 12px rgba(16, 185, 129, 0.06);
        }
        .calc-drag-box.dragover {
          border-style: solid;
        }
        .calc-drag-box .upload-icon {
          font-size: 1.05rem;
          margin-bottom: 2px;
          color: var(--text-muted, #64748b);
        }
        .calc-drag-box .drag-text {
          font-size: 0.70rem;
          color: #64748b;
          margin: 0;
          text-align: center;
          line-height: 1.3;
        }
        .calc-drag-box .drag-text b {
          color: #0f172a;
        }
        .calc-drag-box .preview-txt {
          font-size: 0.65rem;
          color: #10b981;
          font-weight: 700;
          margin-top: 2px;
          background: rgba(16, 185, 129, 0.06);
          padding: 1px 6px;
          border-radius: 3px;
          max-width: 95%;
          overflow: hidden;
          text-overflow: ellipsis;
          white-space: nowrap;
        }
        /* Excel 体验式输入框 */
        .calc-table-input {
          width: 75px;
          padding: 3px 6px;
          border-radius: 4px;
          border: 1px solid transparent;
          background: transparent;
          text-align: center;
          font-size: 0.82rem;
          transition: all 0.2s;
        }
        .calc-table-input:hover {
          border-color: #cbd5e1;
          background: #ffffff;
        }
        .calc-table-input:focus {
          outline: none;
          border-color: var(--color-primary, #0284c7);
          background: #ffffff;
          box-shadow: 0 0 0 2px rgba(2, 132, 199, 0.15);
        }
        .calc-table-input-left {
          text-align: left;
          width: 100px;
        }
        .calc-table-input-left:hover, .calc-table-input-left:focus {
          width: 120px;
        }
        .calc-table-wrapper {
          width: 100%;
          overflow-x: auto;
          border-radius: 12px;
          border: 1px solid var(--border-color, #e2e8f0);
          max-height: 520px;
          position: relative;
        }
        .calc-table {
          width: 100%;
          min-width: 2200px;
          border-collapse: collapse;
          text-align: center;
          font-size: 0.82rem;
          white-space: nowrap;
        }
        .calc-table th {
          position: sticky;
          top: 0;
          background: #f8fafc;
          color: #334155;
          font-weight: 700;
          padding: 10px 12px;
          border-bottom: 2px solid #cbd5e1;
          z-index: 10;
        }
        .calc-table td {
          padding: 8px 12px;
          border-bottom: 1px solid #e2e8f0;
          color: #334155;
        }
        .calc-table tr:hover {
          background-color: #f1f5f9;
        }
        .calc-settle-th {
          background-color: #f0f5fa !important;
          color: #1e3a8a !important;
          border-bottom: 2px solid #3b82f6 !important;
        }
        .calc-settle-td {
          background-color: rgba(59, 130, 246, 0.02);
        }
        .calc-freelancer-row {
          background-color: rgba(245, 158, 11, 0.02);
        }
        /* 悬浮保存条 */
        .calc-save-banner {
          position: fixed;
          bottom: 25px;
          left: 50%;
          transform: translateX(-50%);
          background: rgba(255, 255, 255, 0.95);
          backdrop-filter: blur(10px);
          border: 1.5px solid var(--color-primary, #0284c7);
          border-radius: 12px;
          padding: 10px 24px;
          box-shadow: 0 10px 30px rgba(2, 132, 199, 0.2);
          z-index: 1000;
          display: flex;
          align-items: center;
          gap: 20px;
          font-size: 0.85rem;
          font-weight: 600;
          color: #0f172a;
          animation: calcSlideUp 0.3s cubic-bezier(0.25, 0.8, 0.25, 1);
        }
        @keyframes calcSlideUp {
          from { bottom: -100px; opacity: 0; }
          to { bottom: 25px; opacity: 1; }
        }
        .calc-totals-tr {
          background-color: #f8fafc !important;
          font-weight: bold;
        }
        .calc-totals-tr td {
          border-top: 2px solid #cbd5e1;
          border-bottom: double 3px #cbd5e1;
          font-weight: 700;
        }
        .pulse-glow-btn {
          animation: pulseGlow 1.8s infinite ease-in-out;
        }
        @keyframes pulseGlow {
          0% { box-shadow: 0 0 0 0 rgba(2, 132, 199, 0.4); }
          70% { box-shadow: 0 0 0 8px rgba(2, 132, 199, 0); }
          100% { box-shadow: 0 0 0 0 rgba(2, 132, 199, 0); }
        }
      `}</style>

      {/* 头部 */}
      <div className="header-bar">
        <h1 className="page-title">GPEC 薪酬核算与统计中心</h1>
        <div className="header-actions">
          {activeSubTab === 'calculator' && (
            <>
              <button className="btn btn-secondary" onClick={downloadGpecTemplate} style={{ display: 'flex', alignItems: 'center', gap: '4px' }}>
                <Download size={14} />
                下载考勤模板
              </button>
              <button className="btn btn-secondary" onClick={downloadDefaultSalaryTemplate} style={{ display: 'flex', alignItems: 'center', gap: '4px' }}>
                <Download size={14} />
                下载薪资库模板
              </button>
              <button className="btn btn-secondary" onClick={downloadEmptyAdjustTemplate} style={{ display: 'flex', alignItems: 'center', gap: '4px' }}>
                <Download size={14} />
                下载调整表模板
              </button>
            </>
          )}
          
          {activeSubTab === 'calculator' ? (
            <button className="btn btn-secondary" onClick={handleCalculatorExport}>
              <FileSpreadsheet size={16} />
              导出算薪工资表
            </button>
          ) : (
            <button className="btn btn-secondary" onClick={exportToExcel}>
              <FileSpreadsheet size={16} />
              导出薪资 Excel
            </button>
          )}
        </div>
      </div>

      {/* 薪酬全局指标卡 (计算视图展示核算明细，台账视图展示累积) */}
      <div className="stats-grid">
        <div className="card stat-card">
          <div>
            <div className="stat-title">
              {activeSubTab === 'calculator' ? '当前实发工资总计 (可见)' : '台账支出总计 (累计)'}
            </div>
            <div className="stat-value" style={{ color: 'var(--color-primary)' }}>
              {activeSubTab === 'calculator' ? (
                `${totals.sumNetPay.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })} SAR`
              ) : (
                `${chartsData.totalAmount.toLocaleString()} SAR`
              )}
            </div>
          </div>
          <div className="stat-icon-wrapper" style={{ backgroundColor: 'var(--color-primary)' }}>
            <DollarSign size={22} />
          </div>
        </div>

        <div className="card stat-card">
          <div>
            <div className="stat-title">
              {activeSubTab === 'calculator' ? '起算正班标准天数' : '人均月平均薪资额'}
            </div>
            <div className="stat-value" style={{ color: 'var(--color-success)' }}>
              {activeSubTab === 'calculator' ? (
                `${workDays} 天`
              ) : (
                `${Math.round(chartsData.avgSalary).toLocaleString()} SAR`
              )}
            </div>
          </div>
          <div className="stat-icon-wrapper" style={{ backgroundColor: 'var(--color-success)' }}>
            <RefreshCw size={22} />
          </div>
        </div>

        <div className="card stat-card" style={{ gridColumn: 'span 2' }}>
          <div>
            <div className="stat-title">
              {activeSubTab === 'calculator' ? '当前核算 GPEC 员工数 / Freelancer' : '当前账期总人数 / 明细流水数'}
            </div>
            <div className="stat-value" style={{ color: 'var(--color-accent)' }}>
              {activeSubTab === 'calculator' ? (
                `${employeeData.filter(e => e.type !== 'Freelancer').length} 人 / ${employeeData.filter(e => e.type === 'Freelancer').length} 自由雇员`
              ) : (
                `${salaryList.length} 笔交易明细`
              )}
            </div>
          </div>
          <div className="stat-icon-wrapper" style={{ backgroundColor: 'var(--color-accent)' }}>
            <TableProperties size={22} />
          </div>
        </div>
      </div>

      {/* 看板与台账 Tab 切换 (增加 自动薪酬核算 Tab) */}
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
        <button 
          className={`btn ${activeSubTab === 'calculator' ? 'btn-primary' : 'btn-secondary'}`}
          onClick={() => setActiveSubTab('calculator')}
          style={{ padding: '8px 16px', borderRadius: '8px', position: 'relative' }}
        >
          <DollarSign size={16} />
          GPEC 自动薪酬核算
          {hasDbChanges && <span style={{ position: 'absolute', top: '-4px', right: '-4px', width: '8px', height: '8px', background: 'var(--color-danger, #b91c1c)', borderRadius: '50%' }}></span>}
        </button>
        <button 
          className={`btn ${activeSubTab === 'freelancer' ? 'btn-primary' : 'btn-secondary'}`}
          onClick={() => setActiveSubTab('freelancer')}
          style={{ padding: '8px 16px', borderRadius: '8px' }}
        >
          <Plus size={16} />
          Freelancer 自动核算
        </button>
        <button 
          className={`btn ${activeSubTab === 'subcontractor' ? 'btn-primary' : 'btn-secondary'}`}
          onClick={() => setActiveSubTab('subcontractor')}
          style={{ padding: '8px 16px', borderRadius: '8px' }}
        >
          <FileSpreadsheet size={16} />
          劳务分包商自动核算
        </button>
      </div>

      {/* ==========================================
          Tab 3: GPEC 自动薪酬核算系统视图 (新加模块)
          ========================================== */}
      {activeSubTab === 'calculator' && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '20px' }}>

          {/* 三栏式极简控制网格 (扩展为四栏) */}
          <section className="calc-control-grid">
            
            {/* 第一栏：计薪参数与一键结算 */}
            <div className="card" style={{ display: 'flex', flexDirection: 'column', justifyContent: 'center', height: '76px', padding: '8px 12px' }}>
              <div style={{ display: 'flex', alignItems: 'center', marginBottom: '6px', width: '100%', gap: '4px' }}>
                <label htmlFor="workDaysInput" style={{ fontSize: '0.75rem', fontWeight: 700 }}>📅 计薪天数：</label>
                <input 
                  type="number" 
                  id="workDaysInput" 
                  className="form-input" 
                  value={workDays} 
                  onChange={(e) => setWorkDays(Number(e.target.value) || 26)}
                  min="1" 
                  max="31" 
                  style={{ width: '45px', padding: '2px 4px', fontSize: '0.75rem', textAlign: 'center', height: '24px' }}
                  disabled={isHistoricalView}
                />
                <span style={{ fontSize: '0.72rem', color: 'var(--text-secondary)' }}>天</span>
              </div>
              
              <div style={{ display: 'flex', gap: '4px', width: '100%' }}>
                {isSettleView ? (
                  <>
                    <button 
                      className={`btn btn-primary ${attendanceFileSelected ? 'pulse-glow-btn' : ''}`}
                      onClick={handleResetCalculation}
                      style={{ flex: 1.1, padding: '4px 6px', fontSize: '0.70rem', fontWeight: 700 }}
                    >
                      🔄 放弃结算
                    </button>
                    {!isHistoricalView && (
                      <button 
                        className="btn btn-block"
                        onClick={archiveCurrentMonth}
                        style={{ flex: 1.3, padding: '4px 6px', fontSize: '0.70rem', fontWeight: 700, backgroundColor: '#b7791f', color: 'white', border: 'none' }}
                      >
                        🔒 归档本月
                      </button>
                    )}
                  </>
                ) : (
                  <button 
                    className="btn btn-primary"
                    onClick={() => {
                      if (!attendanceFileSelected) {
                        alert("请先在下方拖拽或点击导入考勤表！");
                        return;
                      }
                      processAttendanceFile(attendanceFileSelected);
                    }}
                    disabled={!attendanceFileSelected}
                    style={{ width: '100%', padding: '4px 10px', fontSize: '0.75rem', fontWeight: 700 }}
                  >
                    ⚙️ 开始自动核算
                  </button>
                )}
              </div>
            </div>

            {/* 第二栏：当月考勤表拖拽卡片 */}
            <div 
              className="calc-drag-box" 
              onDragOver={(e) => { e.preventDefault(); e.currentTarget.classList.add('dragover'); }}
              onDragLeave={(e) => e.currentTarget.classList.remove('dragover')}
              onDrop={isHistoricalView ? null : onAttendanceDrop}
              onClick={isHistoricalView ? null : () => document.getElementById('calc-att-file').click()}
            >
              <span className="upload-icon">📅</span>
              <p className="drag-text">拖拽或点击导入<b>当月考勤汇总表</b></p>
              {attendanceFileName && <span className="preview-txt">{attendanceFileName}</span>}
              <input 
                id="calc-att-file" 
                type="file" 
                accept=".xlsx,.xls" 
                style={{ display: 'none' }}
                onChange={onAttendanceFileSelect}
              />
            </div>

            {/* 第三栏：补发扣款表拖拽卡片 (红色虚线框风格) */}
            <div 
              className="calc-drag-box adjust-box" 
              onDragOver={(e) => { e.preventDefault(); e.currentTarget.classList.add('dragover'); }}
              onDragLeave={(e) => e.currentTarget.classList.remove('dragover')}
              onDrop={isHistoricalView ? null : onAdjustDrop}
              onClick={isHistoricalView ? null : () => document.getElementById('calc-adj-file').click()}
            >
              <span className="upload-icon">📤</span>
              <p className="drag-text">拖拽或点击导入<b>补发/扣除数据表</b></p>
              {adjustFileName && <span className="preview-txt">{adjustFileName}</span>}
              <input 
                id="calc-adj-file" 
                type="file" 
                accept=".xlsx,.xls" 
                style={{ display: 'none' }}
                onChange={onAdjustFileSelect}
              />
            </div>

            {/* 第四栏：导入默认配置数据库 (绿色虚线框风格，放至绿色框处) */}
            <div 
              className="calc-drag-box salary-db-box" 
              onDragOver={(e) => { e.preventDefault(); e.currentTarget.classList.add('dragover'); }}
              onDragLeave={(e) => e.currentTarget.classList.remove('dragover')}
              onDrop={isHistoricalView ? null : onDefaultDbDrop}
              onClick={isHistoricalView ? null : () => document.getElementById('calc-db-file').click()}
            >
              <span className="upload-icon" style={{ color: '#10b981' }}>📁</span>
              <p className="drag-text">拖拽或点击覆盖导入<b>默认薪资配置库</b></p>
              {defaultDbFileName && <span className="preview-txt" style={{ color: '#10b981', background: 'rgba(16, 185, 129, 0.08)' }}>{defaultDbFileName}</span>}
              <input 
                id="calc-db-file" 
                type="file" 
                accept=".xlsx,.xls" 
                style={{ display: 'none' }}
                onChange={handleDefaultDbUpload}
              />
            </div>
          </section>

          {/* 表格筛选与历史存档归档区域 */}
          <div className="card" style={{ padding: '16px', maxWidth: '100%', overflow: 'hidden' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '12px' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '15px', flexWrap: 'wrap' }}>
                <h3 style={{ margin: 0, fontSize: '1.05rem' }}>
                  {isHistoricalView ? '📊 历史只读账单' : '📋 GPEC 外籍人员基本薪酬库'}
                </h3>
                
                {/* 历史账单下拉框 */}
                <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
                  <span style={{ fontSize: '0.78rem', color: 'var(--text-secondary)' }}>📅 历史账单：</span>
                  <select 
                    id="archiveMonthSelect" 
                    className="form-input" 
                    value={selectedArchive}
                    onChange={handleArchiveSwitch}
                    style={{ width: '150px', height: '30px', padding: '2px 8px', fontSize: '0.78rem' }}
                  >
                    <option value="current">当前默认配置库</option>
                    {archivesList.map(archive => (
                      <option key={archive} value={archive}>{archive}</option>
                    ))}
                  </select>
                </div>
              </div>
              
              <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                <span style={{ fontSize: '0.9rem', color: 'var(--text-muted)' }}>🔍</span>
                <input 
                  type="text" 
                  placeholder="搜索姓名或居留证 (IQAMA)..." 
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  className="form-input"
                  style={{ width: '220px', padding: '5px 12px', fontSize: '0.8rem', height: '30px' }}
                />
              </div>
            </div>

            {/* 大表滚动框 */}
            <div className="calc-table-wrapper" style={{ marginTop: '14px' }}>
              <table className="calc-table">
                <thead>
                  {isSettleView ? (
                    <tr>
                      <th style={{ width: '50px' }}>No.</th>
                      <th>姓名</th>
                      <th>用工类型</th>
                      <th>IQAMA</th>
                      <th>每日正班(h)</th>
                      <th className="calc-settle-th">基本工资</th>
                      <th className="calc-settle-th">绩效奖金</th>
                      <th className="calc-settle-th">住房补贴</th>
                      <th className="calc-settle-th">伙食补贴</th>
                      <th className="calc-settle-th">其他补贴</th>
                      <th className="calc-settle-th">标准总工资</th>
                      <th className="calc-settle-th">应工时(h)</th>
                      <th className="calc-settle-th">实工时(h)</th>
                      <th className="calc-settle-th">加班(h)</th>
                      <th className="calc-settle-th">补发</th>
                      <th className="calc-settle-th">奖金</th>
                      <th className="calc-settle-th">加班费 (SAR)</th>
                      <th className="calc-settle-th">旷工天数</th>
                      <th className="calc-settle-th">请假天数</th>
                      <th className="calc-settle-th">缺勤扣减</th>
                      <th className="calc-settle-th">实发工资 (SAR)</th>
                      <th>备注 (Remark)</th>
                    </tr>
                  ) : (
                    <tr>
                      <th style={{ width: '50px' }}>No.</th>
                      <th>姓名</th>
                      <th>人员类型</th>
                      <th>IQAMA</th>
                      <th>每日工时(h)</th>
                      <th>基本工资 (SAR)</th>
                      <th>绩效奖金 (SAR)</th>
                      <th>住房补贴 (SAR)</th>
                      <th>伙食补贴 (SAR)</th>
                      <th>其他补贴 (SAR)</th>
                      <th>银行 IBAN 账号</th>
                      <th>开户银行</th>
                      <th>备注 (Remark)</th>
                      <th>操作</th>
                    </tr>
                  )}
                </thead>
                <tbody>
                  {filteredCalcEmployees.length === 0 ? (
                    <tr>
                      <td colSpan="30" style={{ padding: '30px', color: 'var(--text-muted)' }}>暂无匹配的配置员工数据</td>
                    </tr>
                  ) : (
                    filteredCalcEmployees.map((emp, idx) => {
                      const absoluteIndex = emp.no - 1;
                      const isFreelancer = emp.type === 'Freelancer';
                      const rowClass = isFreelancer ? 'calc-freelancer-row' : '';
                      
                      if (isSettleView) {
                        const otClass = emp.ot_payment < 0 ? 'negative-val' : emp.ot_payment > 0 ? 'positive-val' : '';
                        const netClass = emp.net_pay < 0 ? 'negative-val' : '';
                        
                        return (
                          <tr key={idx} className={rowClass}>
                            <td>{emp.no}</td>
                            <td style={{ fontWeight: 600 }}>{emp.name}</td>
                            <td>
                              <span className={isFreelancer ? 'badge badge-warning' : 'badge badge-info'} style={{ fontSize: '10px' }}>
                                {emp.type || 'GPEC'}
                              </span>
                            </td>
                            <td><code>{emp.iqama}</code></td>
                            <td>{emp.normal_h}</td>
                            
                            <td className="calc-settle-td">
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.basic}
                                disabled={isHistoricalView}
                                onChange={(e) => handleSettleCellChange(absoluteIndex, 'basic', e.target.value)}
                              />
                            </td>
                            <td className="calc-settle-td">
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.performance}
                                disabled={isHistoricalView}
                                onChange={(e) => handleSettleCellChange(absoluteIndex, 'performance', e.target.value)}
                              />
                            </td>
                            <td className="calc-settle-td">
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.housing}
                                disabled={isHistoricalView}
                                onChange={(e) => handleSettleCellChange(absoluteIndex, 'housing', e.target.value)}
                              />
                            </td>
                            <td className="calc-settle-td">
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.food}
                                disabled={isHistoricalView}
                                onChange={(e) => handleSettleCellChange(absoluteIndex, 'food', e.target.value)}
                              />
                            </td>
                            <td className="calc-settle-td">
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.other}
                                disabled={isHistoricalView}
                                onChange={(e) => handleSettleCellChange(absoluteIndex, 'other', e.target.value)}
                              />
                            </td>
                            <td style={{ fontWeight: 700 }}>{emp.total_salary?.toFixed(2)}</td>
                            
                            <td className="calc-settle-td">{emp.should_h}</td>
                            <td className="calc-settle-td">{emp.actual_h}</td>
                            <td className="calc-settle-td" style={{ fontWeight: 600 }}>{emp.ot_h >= 0 ? `+${emp.ot_h}` : emp.ot_h}</td>
                            
                            <td className="calc-settle-td">
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.backpay}
                                disabled={isHistoricalView}
                                onChange={(e) => handleSettleCellChange(absoluteIndex, 'backpay', e.target.value)}
                              />
                            </td>
                            <td className="calc-settle-td">
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.bonus}
                                disabled={isHistoricalView}
                                onChange={(e) => handleSettleCellChange(absoluteIndex, 'bonus', e.target.value)}
                              />
                            </td>
                            <td className={`calc-settle-td ${otClass}`} style={{ fontWeight: 700 }}>{emp.ot_payment?.toFixed(2)}</td>
                            
                            <td className="calc-settle-td">
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.absent_days || 0}
                                step="0.5"
                                style={{ width: '50px' }}
                                disabled={isHistoricalView}
                                onChange={(e) => handleSettleCellChange(absoluteIndex, 'absent_days', e.target.value)}
                              />
                            </td>
                            <td className="calc-settle-td">
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.leave_days || 0}
                                step="0.5"
                                style={{ width: '50px' }}
                                disabled={isHistoricalView}
                                onChange={(e) => handleSettleCellChange(absoluteIndex, 'leave_days', e.target.value)}
                              />
                            </td>
                            <td className="calc-settle-td">{emp.abs_deduction?.toFixed(2)}</td>
                            <td className={`calc-settle-td ${netClass}`} style={{ fontWeight: 700, fontSize: '0.88rem' }}>{emp.net_pay?.toFixed(2)}</td>
                            <td>
                              <input 
                                type="text" 
                                className="calc-table-input calc-table-input-left"
                                value={emp.remark || ''}
                                style={{ width: '130px' }}
                                disabled={isHistoricalView}
                                onChange={(e) => handleSettleCellChange(absoluteIndex, 'remark', e.target.value)}
                              />
                            </td>
                            <td>
                              <button 
                                className="btn btn-secondary btn-sm"
                                style={{ color: 'var(--color-danger, #ef4444)', border: 'none', background: 'none' }}
                                disabled={isHistoricalView}
                                onClick={() => handleDeleteEmployee(absoluteIndex)}
                              >
                                🗑️ 离职
                              </button>
                            </td>
                          </tr>
                        );
                      } else {
                        return (
                          <tr key={idx} className={rowClass}>
                            <td>{emp.no}</td>
                            <td>
                              <input 
                                type="text" 
                                className="calc-table-input calc-table-input-left"
                                value={emp.name || ''}
                                disabled={isHistoricalView}
                                onChange={(e) => handleDbCellChange(absoluteIndex, 'name', e.target.value)}
                              />
                            </td>
                            <td>
                              <select 
                                className="calc-table-input" 
                                value={emp.type || ''}
                                style={{ width: '90px' }}
                                disabled={isHistoricalView}
                                onChange={(e) => handleDbCellChange(absoluteIndex, 'type', e.target.value)}
                              >
                                <option value="">GPEC</option>
                                <option value="Freelancer">Freelancer</option>
                              </select>
                            </td>
                            <td>
                              <input 
                                type="text" 
                                className="calc-table-input"
                                value={emp.iqama || ''}
                                style={{ width: '100px' }}
                                disabled={isHistoricalView}
                                onChange={(e) => handleDbCellChange(absoluteIndex, 'iqama', e.target.value)}
                              />
                            </td>
                            <td>
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.normal_h || 10}
                                min="6" max="12"
                                disabled={isHistoricalView}
                                onChange={(e) => handleDbCellChange(absoluteIndex, 'normal_h', e.target.value)}
                              />
                            </td>
                            <td>
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.basic}
                                step="100"
                                disabled={isHistoricalView}
                                onChange={(e) => handleDbCellChange(absoluteIndex, 'basic', e.target.value)}
                              />
                            </td>
                            <td>
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.performance}
                                step="50"
                                disabled={isHistoricalView}
                                onChange={(e) => handleDbCellChange(absoluteIndex, 'performance', e.target.value)}
                              />
                            </td>
                            <td>
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.housing}
                                step="50"
                                disabled={isHistoricalView}
                                onChange={(e) => handleDbCellChange(absoluteIndex, 'housing', e.target.value)}
                              />
                            </td>
                            <td>
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.food}
                                step="50"
                                disabled={isHistoricalView}
                                onChange={(e) => handleDbCellChange(absoluteIndex, 'food', e.target.value)}
                              />
                            </td>
                            <td>
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.other}
                                step="50"
                                disabled={isHistoricalView}
                                onChange={(e) => handleDbCellChange(absoluteIndex, 'other', e.target.value)}
                              />
                            </td>
                            <td>
                              <input 
                                type="text" 
                                className="calc-table-input calc-table-input-left"
                                value={emp.iban || ''}
                                style={{ width: '150px' }}
                                disabled={isHistoricalView}
                                onChange={(e) => handleDbCellChange(absoluteIndex, 'iban', e.target.value)}
                              />
                            </td>
                            <td>
                              <input 
                                type="text" 
                                className="calc-table-input calc-table-input-left"
                                value={emp.bank_name || ''}
                                style={{ width: '90px' }}
                                disabled={isHistoricalView}
                                onChange={(e) => handleDbCellChange(absoluteIndex, 'bank_name', e.target.value)}
                              />
                            </td>
                            <td>
                              <input 
                                type="text" 
                                className="calc-table-input calc-table-input-left"
                                value={emp.remark || ''}
                                style={{ width: '130px' }}
                                disabled={isHistoricalView}
                                onChange={(e) => handleDbCellChange(absoluteIndex, 'remark', e.target.value)}
                              />
                            </td>
                            <td>
                              <button 
                                className="btn btn-secondary btn-sm"
                                style={{ color: 'var(--color-danger, #ef4444)', border: 'none', background: 'none' }}
                                disabled={isHistoricalView}
                                onClick={() => handleDeleteEmployee(absoluteIndex)}
                              >
                                🗑️ 离职
                              </button>
                            </td>
                          </tr>
                        );
                      }
                    })
                  )}
                  
                  {/* 合计行 (跨行) */}
                  {filteredCalcEmployees.length > 0 && (
                    <tr className="calc-totals-tr">
                      {isSettleView ? (
                        <>
                          <td>-</td>
                          <td style={{ textAlign: 'left' }}><strong>合计 (Totals)</strong></td>
                          <td>-</td>
                          <td>-</td>
                          <td>-</td>
                          <td>{totals.sumBasic.toFixed(2)}</td>
                          <td>{totals.sumPerf.toFixed(2)}</td>
                          <td>{totals.sumHousing.toFixed(2)}</td>
                          <td>{totals.sumFood.toFixed(2)}</td>
                          <td>{totals.sumOther.toFixed(2)}</td>
                          <td style={{ fontWeight: 700 }}>{totals.sumTotalSal.toFixed(2)}</td>
                          <td>{totals.sumShouldH}</td>
                          <td>{totals.sumActualH}</td>
                          <td style={{ fontWeight: 700 }}>{totals.sumOtH >= 0 ? `+${totals.sumOtH}` : totals.sumOtH}</td>
                          <td>{totals.sumBackpay.toFixed(2)}</td>
                          <td>{totals.sumBonus.toFixed(2)}</td>
                          <td style={{ fontWeight: 700 }} className={totals.sumOtPay < 0 ? 'negative-val' : ''}>{totals.sumOtPay.toFixed(2)}</td>
                          <td>{totals.sumAbsent.toFixed(1)}</td>
                          <td>{totals.sumLeave.toFixed(1)}</td>
                          <td>{totals.sumAbsDeduct.toFixed(2)}</td>
                          <td style={{ fontWeight: 700, fontSize: '0.88rem' }} className={totals.sumNetPay < 0 ? 'negative-val' : ''}>{totals.sumNetPay.toFixed(2)}</td>
                          <td>-</td>
                        </>
                      ) : (
                        <>
                          <td>-</td>
                          <td style={{ textAlign: 'left' }}><strong>合计 (Totals)</strong></td>
                          <td>-</td>
                          <td>-</td>
                          <td>-</td>
                          <td>{totals.sumBasic.toFixed(2)}</td>
                          <td>{totals.sumPerf.toFixed(2)}</td>
                          <td>{totals.sumHousing.toFixed(2)}</td>
                          <td>{totals.sumFood.toFixed(2)}</td>
                          <td>{totals.sumOther.toFixed(2)}</td>
                          <td>-</td>
                          <td>-</td>
                          <td>-</td>
                          <td>-</td>
                        </>
                      )}
                    </tr>
                  )}
                </tbody>
              </table>
            </div>

            {/* 大表底部操作 */}
            {!isHistoricalView && !isSettleView && (
              <div style={{ display: 'flex', gap: '10px', marginTop: '12px' }}>
                <button 
                  className="btn btn-secondary"
                  onClick={handleAddNewEmployee}
                  style={{ display: 'flex', alignItems: 'center', gap: '4px', padding: '5px 12px', fontSize: '0.78rem' }}
                >
                  <Plus size={14} />
                  ➕ 新增员工行
                </button>
              </div>
            )}
          </div>

          {/* 实时修改悬浮提示保存条 */}
          {!isHistoricalView && hasDbChanges && (
            <div className="calc-save-banner">
              <span>⚠️ 人员工资配置数据库有未同步改动（基本薪资/补贴/新增/离职）</span>
              <div style={{ display: 'flex', gap: '8px' }}>
                <button 
                  className="btn btn-primary"
                  onClick={saveDatabaseToLocal}
                  style={{ padding: '4px 10px', fontSize: '0.75rem', fontWeight: 700 }}
                >
                  💾 保存同步
                </button>
                <button 
                  className="btn btn-secondary"
                  onClick={discardDatabaseChanges}
                  style={{ padding: '4px 10px', fontSize: '0.75rem', fontWeight: 500 }}
                >
                  放弃修改
                </button>
              </div>
            </div>
          )}

        </div>
      )}

      {/* ==========================================
          Tab 1: 统计看板视图 (保持原系统逻辑)
          ========================================== */}
      {activeSubTab === 'charts' && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '24px' }}>
          <div className="dashboard-grid">
            <div className="card">
              <h3 style={{ marginBottom: '16px' }}>按月份支出趋势</h3>
              {chartsData.monthTrendData.length === 0 ? (
                <div className="chart-container" style={{ color: 'var(--text-muted)' }}>暂无薪资数据，无法绘制折线图</div>
              ) : (
                <div className="chart-container">
                  <ResponsiveContainer width="100%" height="100%">
                    <LineChart data={chartsData.monthTrendData}>
                      <CartesianGrid strokeDasharray="3 3" />
                      <XAxis dataKey="name" />
                      <YAxis />
                      <Tooltip formatter={(value) => [`${value} SAR`, '支出金额']} />
                      <Legend />
                      <Line type="monotone" dataKey="支出" stroke="#0284c7" strokeWidth={2} activeDot={{ r: 8 }} />
                    </LineChart>
                  </ResponsiveContainer>
                </div>
              )}
            </div>

            <div className="card">
              <h3 style={{ marginBottom: '16px' }}>所属公司薪资支出分布</h3>
              {chartsData.companyData.length === 0 ? (
                <div className="chart-container" style={{ color: 'var(--text-muted)' }}>暂无薪资数据，无法绘制柱状图</div>
              ) : (
                <div className="chart-container">
                  <ResponsiveContainer width="100%" height="100%">
                    <BarChart data={chartsData.companyData}>
                      <CartesianGrid strokeDasharray="3 3" />
                      <XAxis dataKey="name" />
                      <YAxis />
                      <Tooltip formatter={(value) => [`${value} SAR`, '薪资支出']} />
                      <Legend />
                      <Bar dataKey="薪资支出" fill="#0284c7" radius={[4, 4, 0, 0]} />
                    </BarChart>
                  </ResponsiveContainer>
                </div>
              )}
            </div>
          </div>

          <div className="dashboard-grid">
            <div className="card">
              <h3 style={{ marginBottom: '16px' }}>所属部门薪资支出分布</h3>
              {chartsData.deptData.length === 0 ? (
                <div className="chart-container" style={{ color: 'var(--text-muted)' }}>暂无薪资数据</div>
              ) : (
                <div className="chart-container">
                  <ResponsiveContainer width="100%" height="100%">
                    <BarChart data={chartsData.deptData}>
                      <CartesianGrid strokeDasharray="3 3" />
                      <XAxis dataKey="name" />
                      <YAxis />
                      <Tooltip formatter={(value) => [`${value} SAR`, '薪资支出']} />
                      <Legend />
                      <Bar dataKey="薪资支出" fill="#10b981" radius={[4, 4, 0, 0]} />
                    </BarChart>
                  </ResponsiveContainer>
                </div>
              )}
            </div>

            <div className="card">
              <h3 style={{ marginBottom: '16px' }}>用工类型支出占比</h3>
              {chartsData.typeData.length === 0 ? (
                <div className="chart-container" style={{ color: 'var(--text-muted)' }}>暂无薪资数据</div>
              ) : (
                <div className="chart-container">
                  <ResponsiveContainer width="100%" height="100%">
                    <PieChart>
                      <Pie
                        data={chartsData.typeData}
                        cx="50%"
                        cy="50%"
                        labelLine={false}
                        label={({ name, percent }) => `${name}: ${(percent * 100).toFixed(0)}%`}
                        outerRadius={80}
                        fill="#8884d8"
                        dataKey="value"
                      >
                        {chartsData.typeData.map((entry, index) => (
                          <Cell key={`cell-${index}`} fill={COLORS[index % COLORS.length]} />
                        ))}
                      </Pie>
                      <Tooltip formatter={(value) => [`${value} SAR`, '支出总额']} />
                      <Legend />
                    </PieChart>
                  </ResponsiveContainer>
                </div>
              )}
            </div>
          </div>
        </div>
      )}

      {/* ==========================================
          Tab 2: 薪酬明细台账视图 (保持原系统逻辑)
          ========================================== */}
      {activeSubTab === 'table' && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '20px' }}>
          {/* 通栏明细大表 */}
          <div className="card" style={{ width: '100%', padding: '0px', overflow: 'hidden' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', padding: '20px 20px 0 20px', flexWrap: 'wrap', gap: '12px', marginBottom: '16px' }}>
              <div style={{ display: 'flex', gap: '10px', alignItems: 'center' }}>
                <select 
                  className="filter-select"
                  value={filterMonth}
                  onChange={e => setFilterMonth(e.target.value)}
                >
                  <option value="All">所有账期月份</option>
                  {months.filter(m => m !== 'All').map(m => (
                    <option key={m} value={m}>{m} 月份</option>
                  ))}
                </select>

                <select 
                  className="filter-select"
                  value={filterPayType}
                  onChange={e => setFilterPayType(e.target.value)}
                >
                  <option value="All">所有用工类型/分包商</option>
                  {allPaymentTypes.map(t => (
                    <option key={t} value={t}>{t}</option>
                  ))}
                </select>

                <button
                  className="btn"
                  onClick={() => {
                    if (filterMonth === 'All') {
                      addToast('请先选择一个具体的账期月份，以批量删除该月薪资数据！', 'warning');
                      return;
                    }
                    if (!isLoggedIn) {
                      onRequireLogin();
                      return;
                    }
                    if (window.confirm(`⚠️ 安全警告：\n\n您确定要彻底清空账期 [${filterMonth}] 的所有已录入工资数据吗？\n此批量删除动作不可逆。清空后，您需要重新上传该账期的 Excel 明细以完成调整！`)) {
                      onDeleteMonthSalary(filterMonth);
                    }
                  }}
                  style={{
                    backgroundColor: filterMonth === 'All' ? 'rgba(31, 28, 26, 0.04)' : 'var(--color-danger, #b94b32)',
                    color: filterMonth === 'All' ? 'var(--text-muted)' : '#ffffff',
                    border: 'none',
                    padding: '0 14px',
                    borderRadius: '8px',
                    fontSize: '12px',
                    fontWeight: '500',
                    cursor: filterMonth === 'All' ? 'not-allowed' : 'pointer',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '6px',
                    height: '36px',
                    transition: 'all 0.2s ease'
                  }}
                >
                  <Trash2 size={13} />
                  {filterMonth === 'All' ? '删除当月薪资' : `删除 ${filterMonth} 薪资`}
                  {!isLoggedIn && filterMonth !== 'All' && <span style={{ fontSize: '10px' }}>🔒</span>}
                </button>
              </div>

              <input 
                type="text" 
                placeholder="搜索姓名、部门、公司或居留证..." 
                value={searchTerm}
                onChange={e => setSearchTerm(e.target.value)}
                className="form-input"
                style={{ width: '220px', padding: '5px 12px', fontSize: '0.82rem', height: '36px' }}
              />
            </div>

            <div className="table-container" style={{ margin: '0', borderRadius: '0', border: 'none' }}>
              <table className="data-table table-striped">
                <thead>
                  <tr>
                    <th style={{ width: '60px', textAlign: 'center' }}>序号</th>
                    <th style={{ width: '120px', whiteSpace: 'nowrap' }}>姓名</th>
                    <th style={{ width: '150px', whiteSpace: 'nowrap' }}>居留证 (IQAMA)</th>
                    <th style={{ width: '130px', whiteSpace: 'nowrap' }}>工种</th>
                    <th style={{ width: '160px', whiteSpace: 'nowrap' }}>公司</th>
                    <th style={{ width: '130px', whiteSpace: 'nowrap' }}>工资账期</th>
                    <th style={{ width: '150px', textAlign: 'right', whiteSpace: 'nowrap' }}>发放金额 (SAR)</th>
                    <th style={{ minWidth: '220px' }}>备注</th>
                    <th style={{ width: '80px', textAlign: 'center', whiteSpace: 'nowrap' }}>操作</th>
                  </tr>
                </thead>
                <tbody>
                  {filteredSalaryList.length === 0 ? (
                    <tr>
                      <td colSpan="9" style={{ textAlign: 'center', padding: '32px', color: 'var(--text-muted)' }}>
                        暂无账目明细记录
                      </td>
                    </tr>
                  ) : (
                    filteredSalaryList.map((item, idx) => {
                      const remarkKey = `${item.iqama}_${item.cycle}`;
                      
                      return (
                        <tr key={idx}>
                          <td style={{ textAlign: 'center' }}>{idx + 1}</td>
                          <td style={{ fontWeight: '600', whiteSpace: 'nowrap' }}>{item.name}</td>
                          <td style={{ whiteSpace: 'nowrap' }}><code>{item.iqama}</code></td>
                          <td style={{ whiteSpace: 'nowrap' }}>
                            <span className="badge badge-info" style={{ fontSize: '10px' }}>{item.position || '未知工种'}</span>
                          </td>
                          <td style={{ whiteSpace: 'nowrap' }}>{item.company}</td>
                          <td>
                            {item.month}<br />
                            <span style={{ fontSize: '10px', color: 'var(--text-secondary)' }}>{item.cycle}</span>
                          </td>
                          <td style={{ textAlign: 'right', fontWeight: '700', color: 'var(--color-primary)', whiteSpace: 'nowrap' }}>
                            {item.amount.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                          </td>
                          <td>
                            <input 
                              type="text" 
                              placeholder="" 
                              className="calc-table-input"
                              style={{ 
                                width: '100%', 
                                fontSize: '0.82rem', 
                                padding: '6px 10px', 
                                border: '1px solid transparent', 
                                borderRadius: '4px',
                                backgroundColor: 'transparent',
                                outline: 'none',
                                transition: 'all 0.15s ease'
                              }}
                              value={tempRemarks[remarkKey] !== undefined ? tempRemarks[remarkKey] : (item.remark || '')}
                              onChange={(e) => setTempRemarks({ ...tempRemarks, [remarkKey]: e.target.value })}
                              onFocus={(e) => e.target.style.border = '1px solid var(--border-color, #e2e8f0)'}
                              onBlur={(e) => {
                                e.target.style.border = '1px solid transparent';
                                handleRemarkBlur(item.iqama, item.cycle, e.target.value);
                              }}
                              title="点击编辑，输入文字后鼠标移开将自动保存"
                            />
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
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>
          </div>

          {/* 下方操作与导入区 */}
          <div className="grid-2" style={{ gap: '20px' }}>
            {/* Excel 批量导入薪酬 */}
            <div className="card" style={{ marginBottom: 0 }}>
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

      {/* ==========================================
          Tab 4: 劳务分包商自动薪酬核算系统视图 (新加模块)
          ========================================== */}
      {activeSubTab === 'subcontractor' && (
        <div style={{ marginTop: '20px' }}>
          
          {/* 1. 分包商选择与大盘卡片 */}
          <div className="stats-grid" style={{ marginBottom: '20px' }}>
            <div className="card stat-card">
              <div>
                <div className="stat-title">当前选择分包商</div>
                <div style={{ marginTop: '6px' }}>
                  <select 
                    className="filter-select"
                    style={{ fontSize: '0.95rem', fontWeight: 700, padding: '5px 12px', height: '36px', width: '160px', color: 'var(--color-primary)' }}
                    value={selectedSub}
                    onChange={(e) => {
                      setSelectedSub(e.target.value);
                      if (selectedSubArchive === 'current') setSubCalcEmployees([]); // 切换分包商时，如果不是调历史，清空实时表格以防混淆
                    }}
                    disabled={selectedSubArchive !== 'current'}
                  >
                    <option value="YRC">劳务A标 (YRC)</option>
                    <option value="INDEX">劳务B标 (INDEX)</option>
                    <option value="MJC">劳务C标 (MJC)</option>
                    <option value="MAED">劳务D标 (MAED)</option>
                  </select>
                </div>
              </div>
              <div className="stat-icon-wrapper" style={{ backgroundColor: 'var(--color-primary)' }}>
                <TableProperties size={22} />
              </div>
            </div>

            <div className="card stat-card">
              <div>
                <div className="stat-title">结算账期月份</div>
                <div style={{ marginTop: '6px' }}>
                  <input 
                    type="month"
                    className="form-input"
                    style={{ fontSize: '0.95rem', padding: '4px 12px', height: '36px', width: '160px', fontWeight: 600 }}
                    value={subSettleMonth}
                    onChange={(e) => setSubSettleMonth(e.target.value)}
                    disabled={selectedSubArchive !== 'current'}
                  />
                </div>
              </div>
              <div className="stat-icon-wrapper" style={{ backgroundColor: 'var(--color-success)' }}>
                <RefreshCw size={22} />
              </div>
            </div>

            <div className="card stat-card">
              <div>
                <div className="stat-title">核算汇总大盘 (总人数 / 总额)</div>
                <div className="stat-value" style={{ color: 'var(--color-warning, #f59e0b)', fontSize: '1.25rem', marginTop: '6px' }}>
                  {subCalcEmployees.length} 人 / {subCalcEmployees.reduce((sum, e) => sum + e.amount, 0).toLocaleString(undefined, {minimumFractionDigits: 2, maximumFractionDigits: 2})} SAR
                </div>
              </div>
              <div className="stat-icon-wrapper" style={{ backgroundColor: 'var(--color-warning, #f59e0b)' }}>
                <DollarSign size={22} />
              </div>
            </div>
          </div>

          {/* 2. 单价配置折叠面板 */}
          <div className="card" style={{ padding: '16px 20px', marginBottom: '20px' }}>
            <div 
              style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', cursor: 'pointer' }}
              onClick={() => setShowRatesConfig(!showRatesConfig)}
            >
              <div style={{ display: 'flex', alignItems: 'center', gap: '8px', fontWeight: 600 }}>
                <span>⚙️ 劳务分包商【{selectedSub}】合同工种单价配置</span>
                <span style={{ fontSize: '0.8rem', color: 'var(--text-muted)' }}>({showRatesConfig ? '点击折叠' : '点击展开修改'})</span>
              </div>
              <span style={{ fontSize: '1.1rem' }}>{showRatesConfig ? '▲' : '▼'}</span>
            </div>

            {showRatesConfig && (
              <div style={{ marginTop: '16px', borderTop: '1px solid #f1f5f9', paddingTop: '16px' }}>
                <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(180px, 1fr))', gap: '16px' }}>
                  {Object.keys(subRates[selectedSub] || {}).map((position) => (
                    <div key={position} className="form-group" style={{ margin: 0 }}>
                      <label className="form-label" style={{ fontSize: '0.78rem', color: 'var(--text-secondary)' }}>{position} 单价 (SAR/hr)</label>
                      <input 
                        type="number"
                        step="0.1"
                        className="form-input"
                        style={{ padding: '6px 12px', fontSize: '0.82rem', height: '32px' }}
                        value={subRates[selectedSub][position]}
                        onChange={(e) => handleSubRateChange(selectedSub, position, e.target.value)}
                      />
                    </div>
                  ))}
                </div>
                <div style={{ marginTop: '16px', display: 'flex', justifyContent: 'flex-end' }}>
                  <button className="btn btn-primary" onClick={handleSaveSubRates} style={{ padding: '6px 16px', fontSize: '0.8rem' }}>
                    保存此单价配置到系统
                  </button>
                </div>
              </div>
            )}
          </div>

          {/* 3. 拖拽上传考勤与归档操作栏 */}
          <div className="grid-2-1" style={{ gap: '20px', marginBottom: '20px' }}>
            {/* 拖拽上传卡片 */}
            <div 
              className="card"
              style={{
                padding: '24px',
                border: '2px dashed var(--border-color)',
                borderRadius: '12px',
                display: 'flex',
                flexDirection: 'column',
                alignItems: 'center',
                justifyContent: 'center',
                textAlign: 'center',
                cursor: 'pointer',
                backgroundColor: 'rgba(250, 250, 250, 0.4)',
                minHeight: '140px',
                position: 'relative',
                transition: 'all 0.2s ease-in-out'
              }}
              onDragOver={onSubAttendanceDragOver}
              onDrop={onSubAttendanceDrop}
            >
              <Upload size={32} style={{ color: 'var(--color-primary)', marginBottom: '10px' }} />
              <div style={{ fontWeight: 600, fontSize: '0.9rem', marginBottom: '6px' }}>
                {subAttendanceFileName ? `📂 已加载工时表: ${subAttendanceFileName}` : `将分包商工时 Summary Excel 拖入此区域`}
              </div>
              <div style={{ fontSize: '0.78rem', color: 'var(--text-muted)' }}>
                或者点击此处选择文件上传 (系统将自动识别工种、匹配合同单价并重新算薪)
              </div>
              <input 
                type="file"
                accept=".xlsx,.xls"
                onChange={handleSubAttendanceFileSelect}
                style={{ display: 'none' }}
                id="sub-att-file-input"
              />
              <label htmlFor="sub-att-file-input" style={{ position: 'absolute', top: 0, left: 0, right: 0, bottom: 0, cursor: 'pointer' }}></label>
            </div>

            {/* 归档列表卡片 */}
            <div className="card" style={{ padding: '16px 20px', display: 'flex', flexDirection: 'column', justifyContent: 'space-between' }}>
              <div>
                <div style={{ fontWeight: 600, fontSize: '0.88rem', marginBottom: '10px' }}>📁 劳务分包历史账期归档</div>
                <div style={{ display: 'flex', gap: '8px', marginBottom: '10px' }}>
                  <select 
                    className="filter-select"
                    style={{ flex: 1, height: '36px', fontSize: '0.82rem' }}
                    value={selectedSubArchive}
                    onChange={(e) => handleSelectSubArchiveChange(e.target.value)}
                  >
                    <option value="current">当前实时核算工作台</option>
                    {subArchivesList.map(archive => (
                      <option key={archive} value={archive}>{archive}</option>
                    ))}
                  </select>
                  {selectedSubArchive !== 'current' && (
                    <button 
                      className="btn btn-secondary" 
                      onClick={() => handleDeleteSubArchive(selectedSubArchive)}
                      style={{ padding: '0 12px', height: '36px', color: 'var(--color-danger, #ef4444)' }}
                      title="删除当前选中的历史归档"
                    >
                      🗑️
                    </button>
                  )}
                </div>
              </div>
              
              <div style={{ display: 'flex', gap: '10px' }}>
                <button 
                  className="btn btn-primary"
                  onClick={handleSaveSubArchive}
                  style={{ flex: 1, padding: '8px 12px', fontSize: '0.78rem' }}
                  disabled={subCalcEmployees.length === 0 || selectedSubArchive !== 'current'}
                >
                  💾 保存本次计算存档
                </button>
                <button 
                  className="btn btn-secondary"
                  onClick={handleSubExport}
                  style={{ flex: 1, padding: '8px 12px', fontSize: '0.78rem' }}
                  disabled={subCalcEmployees.length === 0}
                >
                  📤 导出分包商算薪表
                </button>
              </div>
            </div>
          </div>

          {/* 4. 核算数据主表 */}
          <div className="card" style={{ padding: '20px 24px', maxWidth: '100%', overflow: 'hidden' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '14px', flexWrap: 'wrap', gap: '12px' }}>
              <div style={{ fontWeight: 600, fontSize: '0.92rem' }}>
                分包商工薪算薪表明细
                {selectedSubArchive !== 'current' && (
                  <span className="badge badge-warning" style={{ marginLeft: '8px', fontSize: '10px' }}>
                    历史归档只读视图
                  </span>
                )}
              </div>
              <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                <span style={{ fontSize: '0.88rem', color: 'var(--text-muted)' }}>🔍</span>
                <input 
                  type="text"
                  placeholder="搜索姓名或居留证 (IQAMA)..."
                  className="form-input"
                  style={{ width: '220px', padding: '5px 12px', fontSize: '0.8rem', height: '30px' }}
                  value={subSearchQuery}
                  onChange={(e) => setSubSearchQuery(e.target.value)}
                />
              </div>
            </div>

            <div className="calc-table-wrapper" style={{ overflowX: 'auto', maxHeight: '500px' }}>
              <table className="calc-table">
                <thead>
                  <tr>
                    <th>序号</th>
                    <th>姓名 (Name)</th>
                    <th>居留证 (IQAMA No)</th>
                    <th>工种 (Position)</th>
                    <th>总工时 (Total Hours)</th>
                    <th>单价 (Rate SAR/hr)</th>
                    <th>计算工资总额 (SAR)</th>
                    <th>操作</th>
                  </tr>
                </thead>
                <tbody>
                  {subCalcEmployees.length === 0 ? (
                    <tr>
                      <td colSpan="8" style={{ padding: '40px', color: 'var(--text-muted)' }}>
                        暂无数据。请先选择分包商，并在上方区域拖入或选择上传工时 Summary Excel 表！
                      </td>
                    </tr>
                  ) : (
                    subCalcEmployees
                      .filter(emp => {
                        const q = subSearchQuery.toUpperCase();
                        return (emp.name || '').toUpperCase().includes(q) || (emp.iqama || '').includes(q);
                      })
                      .map((emp, idx) => {
                        const absoluteIndex = emp.no - 1;
                        const isUnrecognized = emp.rate === 0;
                        
                        return (
                          <tr key={idx} className={isUnrecognized ? 'calc-freelancer-row' : ''}>
                            <td>{emp.no}</td>
                            <td>
                              <input 
                                type="text"
                                className="calc-table-input calc-table-input-left"
                                style={{ fontWeight: 600, width: '180px' }}
                                value={emp.name}
                                onChange={(e) => handleSubEmpCellChange(absoluteIndex, 'name', e.target.value)}
                                disabled={selectedSubArchive !== 'current'}
                              />
                            </td>
                            <td>
                              <input 
                                type="text"
                                className="calc-table-input"
                                style={{ width: '130px', fontFamily: 'monospace' }}
                                value={emp.iqama}
                                onChange={(e) => handleSubEmpCellChange(absoluteIndex, 'iqama', e.target.value)}
                                disabled={selectedSubArchive !== 'current'}
                              />
                            </td>
                            <td>
                              <input 
                                type="text"
                                className="calc-table-input calc-table-input-left"
                                style={{ width: '120px' }}
                                value={emp.position}
                                onChange={(e) => handleSubEmpCellChange(absoluteIndex, 'position', e.target.value)}
                                disabled={selectedSubArchive !== 'current'}
                              />
                            </td>
                            <td>
                              <input 
                                type="number"
                                className="calc-table-input"
                                style={{ width: '80px', textAlign: 'right' }}
                                value={emp.totalHours}
                                onChange={(e) => handleSubEmpCellChange(absoluteIndex, 'totalHours', e.target.value)}
                                disabled={selectedSubArchive !== 'current'}
                              />
                            </td>
                            <td>
                              <input 
                                type="number"
                                step="0.1"
                                className="calc-table-input"
                                style={{ 
                                  width: '80px', 
                                  textAlign: 'right', 
                                  backgroundColor: isUnrecognized ? 'rgba(234, 179, 8, 0.15)' : 'transparent',
                                  border: isUnrecognized ? '1px solid var(--color-warning)' : ''
                                }}
                                value={emp.rate}
                                onChange={(e) => handleSubEmpCellChange(absoluteIndex, 'rate', e.target.value)}
                                disabled={selectedSubArchive !== 'current'}
                                title={isUnrecognized ? '未识别合同单价，请在此手动输入！' : ''}
                              />
                            </td>
                            <td style={{ fontWeight: 700, color: 'var(--color-primary)', textAlign: 'right', paddingRight: '20px' }}>
                              {emp.amount.toFixed(2)}
                            </td>
                            <td>
                              <button 
                                className="btn btn-secondary btn-sm"
                                style={{ color: 'var(--color-danger, #ef4444)', border: 'none', background: 'none' }}
                                onClick={() => handleDeleteSubEmployee(absoluteIndex)}
                                disabled={selectedSubArchive !== 'current'}
                              >
                                🗑️ 移出
                              </button>
                            </td>
                          </tr>
                        );
                      })
                  )}
                  {/* 合计行 */}
                  {subCalcEmployees.length > 0 && (
                    <tr className="calc-totals-tr">
                      <td>-</td>
                      <td style={{ textAlign: 'left' }}><strong>分包商总计 (Totals)</strong></td>
                      <td>-</td>
                      <td>-</td>
                      <td style={{ textAlign: 'right', paddingRight: '20px' }}>
                        <strong>{subCalcEmployees.reduce((sum, e) => sum + e.totalHours, 0).toFixed(1)} hrs</strong>
                      </td>
                      <td>-</td>
                      <td style={{ textAlign: 'right', paddingRight: '20px', color: 'var(--color-primary)', fontWeight: 700 }}>
                        {subCalcEmployees.reduce((sum, e) => sum + e.amount, 0).toFixed(2)} SAR
                      </td>
                      <td>-</td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>

            {selectedSubArchive === 'current' && (
              <div style={{ marginTop: '14px', display: 'flex', gap: '10px' }}>
                <button className="btn btn-secondary" onClick={handleAddSubEmployee} style={{ padding: '6px 14px', fontSize: '0.78rem' }}>
                  ➕ 新增分包商行
                </button>
              </div>
            )}
          </div>
        </div>
      )}

      {/* ==========================================
          Tab 5: Freelancer 自动薪酬核算系统视图 (高维镜像新加模块)
          ========================================== */}
      {activeSubTab === 'freelancer' && (
        <div style={{ display: 'flex', flexDirection: 'column', gap: '20px' }}>
          
          {/* 三栏式极简控制网格 */}
          <section className="calc-control-grid">
            
            {/* 第一栏：计薪参数与一键结算 */}
            <div className="card" style={{ display: 'flex', flexDirection: 'column', justifyContent: 'center', height: '76px', padding: '8px 12px' }}>
              <div style={{ display: 'flex', alignItems: 'center', marginBottom: '6px', width: '100%', gap: '4px' }}>
                <label htmlFor="freeWorkDaysInput" style={{ fontSize: '0.75rem', fontWeight: 700 }}>📅 计薪天数：</label>
                <input 
                  type="number" 
                  id="freeWorkDaysInput" 
                  className="form-input" 
                  value={freeWorkDays} 
                  onChange={(e) => setFreeWorkDays(Number(e.target.value) || 26)}
                  min="1" 
                  max="31" 
                  style={{ width: '45px', padding: '2px 4px', fontSize: '0.75rem', textAlign: 'center', height: '24px' }}
                  disabled={isFreeHistoricalView}
                />
                <span style={{ fontSize: '0.72rem', color: 'var(--text-secondary)' }}>天</span>
              </div>
              
              <div style={{ display: 'flex', gap: '4px', width: '100%' }}>
                {isFreeSettleView ? (
                  <>
                    <button 
                      className={`btn btn-primary ${freeAttendanceFileSelected ? 'pulse-glow-btn' : ''}`}
                      onClick={handleResetFreeCalculation}
                      style={{ flex: 1.1, padding: '4px 6px', fontSize: '0.70rem', fontWeight: 700 }}
                    >
                      🔄 放弃结算
                    </button>
                    {!isFreeHistoricalView && (
                      <button 
                        className="btn btn-block"
                        onClick={archiveFreeCurrentMonth}
                        style={{ flex: 1.3, padding: '4px 6px', fontSize: '0.70rem', fontWeight: 700, backgroundColor: '#b7791f', color: 'white', border: 'none' }}
                      >
                        🔒 归档本月
                      </button>
                    )}
                  </>
                ) : (
                  <button 
                    className="btn btn-primary"
                    onClick={() => {
                      if (!freeAttendanceFileSelected) {
                        alert("请先在下方拖拽或点击导入考勤表！");
                        return;
                      }
                      processFreeAttendanceFile(freeAttendanceFileSelected);
                    }}
                    disabled={!freeAttendanceFileSelected}
                    style={{ width: '100%', padding: '4px 10px', fontSize: '0.75rem', fontWeight: 700 }}
                  >
                    ⚙️ 开始自动核算
                  </button>
                )}
              </div>
            </div>

            {/* 第二栏：当月考勤表拖拽卡片 */}
            <div 
              className="calc-drag-box" 
              onDragOver={(e) => { e.preventDefault(); e.currentTarget.classList.add('dragover'); }}
              onDragLeave={(e) => e.currentTarget.classList.remove('dragover')}
              onDrop={isFreeHistoricalView ? null : onFreeAttendanceDrop}
              onClick={isFreeHistoricalView ? null : () => document.getElementById('calc-free-att-file').click()}
            >
              <span className="upload-icon">📅</span>
              <p className="drag-text">拖拽或点击导入<b>Freelancer考勤表</b></p>
              {freeAttendanceFileName && <span className="preview-txt">{freeAttendanceFileName}</span>}
              <input 
                id="calc-free-att-file" 
                type="file" 
                accept=".xlsx,.xls" 
                style={{ display: 'none' }}
                onChange={handleFreeAttendanceFileSelect}
              />
            </div>

            {/* 第三栏：补发扣款表拖拽卡片 */}
            <div 
              className="calc-drag-box" 
              onDragOver={(e) => { e.preventDefault(); e.currentTarget.classList.add('dragover'); }}
              onDragLeave={(e) => e.currentTarget.classList.remove('dragover')}
              onDrop={isFreeHistoricalView ? null : onFreeAdjustDrop}
              onClick={isFreeHistoricalView ? null : () => document.getElementById('calc-free-adj-file').click()}
            >
              <span className="upload-icon">📤</span>
              <p className="drag-text">拖拽或点击导入<b>补发/扣除数据表</b></p>
              {freeAdjustFileName && <span className="preview-txt">{freeAdjustFileName}</span>}
              <input 
                id="calc-free-adj-file" 
                type="file" 
                accept=".xlsx,.xls" 
                style={{ display: 'none' }}
                onChange={handleFreeAdjustFileSelect}
              />
            </div>

            {/* 第四栏：默认薪资库导入拖拽卡片 (绿色，完美匹配) */}
            <div 
              className="calc-drag-box" 
              style={{ borderColor: 'var(--color-success, #10b981)' }}
              onDragOver={(e) => { e.preventDefault(); e.currentTarget.classList.add('dragover'); }}
              onDragLeave={(e) => e.currentTarget.classList.remove('dragover')}
              onDrop={isFreeHistoricalView ? null : onFreeDefaultDbDrop}
              onClick={isFreeHistoricalView ? null : () => document.getElementById('calc-free-db-file').click()}
            >
              <span className="upload-icon" style={{ color: 'var(--color-success, #10b981)' }}>⚙️</span>
              <p className="drag-text">拖拽或点击导入<b>Freelancer配置表</b></p>
              {freeDefaultDbFileName && <span className="preview-txt" style={{ color: 'var(--color-success, #10b981)' }}>{freeDefaultDbFileName}</span>}
              <input 
                id="calc-free-db-file" 
                type="file" 
                accept=".xlsx,.xls" 
                style={{ display: 'none' }}
                onChange={handleFreeDefaultDbUpload}
              />
            </div>
          </section>

          {/* 核算工作台数据大表 */}
          <div className="card" style={{ padding: '24px', maxWidth: '100%', overflow: 'hidden' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: '16px', flexWrap: 'wrap', gap: '12px', alignItems: 'center' }}>
              <div style={{ display: 'flex', gap: '10px', alignItems: 'center' }}>
                <div className="form-group" style={{ margin: 0, display: 'flex', alignItems: 'center', gap: '8px' }}>
                  <span style={{ fontSize: '0.82rem', fontWeight: 600 }}>📁 账期选择/切换:</span>
                  <select 
                    className="filter-select"
                    style={{ height: '32px', fontSize: '0.8rem', padding: '0 8px' }}
                    value={selectedFreeArchive}
                    onChange={handleFreeArchiveSwitch}
                  >
                    <option value="current">当前实时算薪核算工作台</option>
                    {freeArchivesList.map(archive => (
                      <option key={archive} value={archive}>{archive}</option>
                    ))}
                  </select>
                </div>
                
                {selectedFreeArchive !== 'current' && (
                  <span className="badge badge-warning" style={{ fontSize: '10px' }}>只读归档视图</span>
                )}
              </div>
              
              <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                <span style={{ fontSize: '0.88rem', color: 'var(--text-muted)' }}>🔍</span>
                <input 
                  type="text" 
                  placeholder="搜索姓名或居留证 (IQAMA)..." 
                  value={freeSearchQuery}
                  onChange={(e) => setFreeSearchQuery(e.target.value)}
                  className="form-input"
                  style={{ width: '220px', padding: '5px 12px', fontSize: '0.8rem', height: '30px' }}
                />
              </div>
            </div>

            <div className="calc-table-wrapper" style={{ overflowX: 'auto', maxHeight: '520px' }}>
              <table className="calc-table">
                <thead>
                  {isFreeSettleView ? (
                    <tr>
                      <th rowSpan="2" style={{ zIndex: 12 }}>序号</th>
                      <th rowSpan="2" style={{ zIndex: 12 }}>姓名 (Name)</th>
                      <th rowSpan="2">用工类型</th>
                      <th rowSpan="2">居留证 (IQAMA)</th>
                      <th rowSpan="2">正常工时</th>
                      
                      <th colSpan="5" className="calc-settle-th">基础配置工资项 (Contract Rates)</th>
                      <th rowSpan="2" className="calc-settle-th">合同总工资</th>
                      
                      <th colSpan="4" className="calc-settle-th">本月实际工时考核 (Time Sheet)</th>
                      
                      <th rowSpan="2" className="calc-settle-th">加班费 (OT Pay)</th>
                      <th rowSpan="2" className="calc-settle-th">补发/扣除 (Adjust)</th>
                      
                      <th colSpan="3" className="calc-settle-th">请假缺勤扣罚项 (Deductions)</th>
                      
                      <th rowSpan="2" className="calc-settle-th" style={{ zIndex: 12 }}>实发薪资 (Net Pay)</th>
                      <th rowSpan="2">备注 (Remark)</th>
                      <th rowSpan="2">操作</th>
                    </tr>
                  ) : (
                    <tr>
                      <th>序号</th>
                      <th>姓名 (Name)</th>
                      <th>用工类型</th>
                      <th>居留证 (IQAMA)</th>
                      <th>正常工时</th>
                      <th>基本工资 (Basic)</th>
                      <th>绩效工资 (Perf)</th>
                      <th>住房补贴 (Housing)</th>
                      <th>伙食补贴 (Food)</th>
                      <th>其他补贴 (Other)</th>
                      <th>合同总额</th>
                      <th>备注 (Remark)</th>
                      <th>操作</th>
                    </tr>
                  )}
                  {isFreeSettleView && (
                    <tr>
                      <th className="calc-settle-th">基本工资</th>
                      <th className="calc-settle-th">绩效</th>
                      <th className="calc-settle-th">住房</th>
                      <th className="calc-settle-th">伙食</th>
                      <th className="calc-settle-th">其他</th>
                      
                      <th className="calc-settle-th">正班天数</th>
                      <th className="calc-settle-th">实际上班工时</th>
                      <th className="calc-settle-th">应上班工时</th>
                      <th className="calc-settle-th">加班工时</th>
                      
                      <th className="calc-settle-th">旷工天数</th>
                      <th className="calc-settle-th">请假天数</th>
                      <th className="calc-settle-th">请假扣款</th>
                    </tr>
                  )}
                </thead>
                <tbody>
                  {filteredFreeEmployees.length === 0 ? (
                    <tr>
                      <td colSpan="30" style={{ padding: '30px', color: 'var(--text-muted)' }}>暂无匹配的 Freelancer 员工数据</td>
                    </tr>
                  ) : (
                    filteredFreeEmployees.map((emp, idx) => {
                      const absoluteIndex = employeeData.findIndex(item => item.iqama === emp.iqama);
                      const rowClass = 'calc-freelancer-row';
                      
                      if (isFreeSettleView) {
                        const otClass = emp.ot_payment < 0 ? 'negative-val' : emp.ot_payment > 0 ? 'positive-val' : '';
                        const netClass = emp.net_pay < 0 ? 'negative-val' : '';
                        
                        return (
                          <tr key={idx} className={rowClass}>
                            <td>{emp.no}</td>
                            <td style={{ fontWeight: 600 }}>{emp.name}</td>
                            <td>
                              <span className="badge badge-warning" style={{ fontSize: '10px' }}>
                                {emp.type || 'Freelancer'}
                              </span>
                            </td>
                            <td><code>{emp.iqama}</code></td>
                            <td>{emp.normal_h}</td>
                            
                            <td className="calc-settle-td">
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.basic}
                                disabled={isFreeHistoricalView}
                                onChange={(e) => handleSettleCellChange(absoluteIndex, 'basic', e.target.value)}
                              />
                            </td>
                            <td className="calc-settle-td">
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.performance}
                                disabled={isFreeHistoricalView}
                                onChange={(e) => handleSettleCellChange(absoluteIndex, 'performance', e.target.value)}
                              />
                            </td>
                            <td className="calc-settle-td">
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.housing}
                                disabled={isFreeHistoricalView}
                                onChange={(e) => handleSettleCellChange(absoluteIndex, 'housing', e.target.value)}
                              />
                            </td>
                            <td className="calc-settle-td">
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.food}
                                disabled={isFreeHistoricalView}
                                onChange={(e) => handleSettleCellChange(absoluteIndex, 'food', e.target.value)}
                              />
                            </td>
                            <td className="calc-settle-td">
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.other}
                                disabled={isFreeHistoricalView}
                                onChange={(e) => handleSettleCellChange(absoluteIndex, 'other', e.target.value)}
                              />
                            </td>
                            <td className="calc-settle-td" style={{ fontWeight: 600 }}>{emp.total_salary?.toFixed(2)}</td>
                            
                            <td className="calc-settle-td">{freeWorkDays}</td>
                            <td className="calc-settle-td">
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.actual_h || 0}
                                style={{ width: '50px' }}
                                disabled={isFreeHistoricalView}
                                onChange={(e) => handleSettleCellChange(absoluteIndex, 'actual_h', e.target.value)}
                              />
                            </td>
                            <td className="calc-settle-td">{emp.should_h}</td>
                            <td className="calc-settle-td" style={{ fontWeight: 600 }}>{emp.ot_h >= 0 ? `+${emp.ot_h}` : emp.ot_h}</td>
                            
                            <td className={`calc-settle-td ${otClass}`} style={{ fontWeight: 700 }}>{emp.ot_payment?.toFixed(2)}</td>
                            <td className="calc-settle-td">
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.backpay || 0}
                                style={{ width: '55px' }}
                                disabled={isFreeHistoricalView}
                                onChange={(e) => handleSettleCellChange(absoluteIndex, 'backpay', e.target.value)}
                              />
                            </td>
                            
                            <td className="calc-settle-td">
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.absent_days || 0}
                                style={{ width: '40px' }}
                                disabled={isFreeHistoricalView}
                                onChange={(e) => handleSettleCellChange(absoluteIndex, 'absent_days', e.target.value)}
                              />
                            </td>
                            <td className="calc-settle-td">
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.leave_days || 0}
                                style={{ width: '40px' }}
                                disabled={isFreeHistoricalView}
                                onChange={(e) => handleSettleCellChange(absoluteIndex, 'leave_days', e.target.value)}
                              />
                            </td>
                            <td className="calc-settle-td">{emp.abs_deduction?.toFixed(2)}</td>
                            <td className={`calc-settle-td ${netClass}`} style={{ fontWeight: 700, fontSize: '0.88rem' }}>{emp.net_pay?.toFixed(2)}</td>
                            <td>
                              <input 
                                type="text" 
                                className="calc-table-input calc-table-input-left"
                                value={emp.remark || ''}
                                style={{ width: '130px' }}
                                disabled={isFreeHistoricalView}
                                onChange={(e) => handleSettleCellChange(absoluteIndex, 'remark', e.target.value)}
                              />
                            </td>
                            <td>
                              <button 
                                className="btn btn-secondary btn-sm"
                                style={{ color: 'var(--color-danger, #ef4444)', border: 'none', background: 'none' }}
                                disabled={isFreeHistoricalView}
                                onClick={() => handleDeleteEmployee(absoluteIndex)}
                              >
                                🗑️ 离职
                              </button>
                            </td>
                          </tr>
                        );
                      } else {
                        return (
                          <tr key={idx} className={rowClass}>
                            <td>{emp.no}</td>
                            <td>
                              <input 
                                type="text" 
                                className="calc-table-input calc-table-input-left"
                                value={emp.name || ''}
                                disabled={isFreeHistoricalView}
                                onChange={(e) => handleDbCellChange(absoluteIndex, 'name', e.target.value)}
                              />
                            </td>
                            <td>
                              <select 
                                className="calc-table-input" 
                                value={emp.type || ''}
                                style={{ width: '90px' }}
                                disabled={isFreeHistoricalView}
                                onChange={(e) => handleDbCellChange(absoluteIndex, 'type', e.target.value)}
                              >
                                <option value="Freelancer">Freelancer</option>
                                <option value="">GPEC</option>
                              </select>
                            </td>
                            <td>
                              <input 
                                type="text" 
                                className="calc-table-input"
                                value={emp.iqama || ''}
                                style={{ width: '100px' }}
                                disabled={isFreeHistoricalView}
                                onChange={(e) => handleDbCellChange(absoluteIndex, 'iqama', e.target.value)}
                              />
                            </td>
                            <td>
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.normal_h || 10}
                                min="6" max="12"
                                disabled={isFreeHistoricalView}
                                onChange={(e) => handleDbCellChange(absoluteIndex, 'normal_h', e.target.value)}
                              />
                            </td>
                            <td>
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.basic}
                                step="100"
                                disabled={isFreeHistoricalView}
                                onChange={(e) => handleDbCellChange(absoluteIndex, 'basic', e.target.value)}
                              />
                            </td>
                            <td>
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.performance}
                                step="100"
                                disabled={isFreeHistoricalView}
                                onChange={(e) => handleDbCellChange(absoluteIndex, 'performance', e.target.value)}
                              />
                            </td>
                            <td>
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.housing}
                                step="100"
                                disabled={isFreeHistoricalView}
                                onChange={(e) => handleDbCellChange(absoluteIndex, 'housing', e.target.value)}
                              />
                            </td>
                            <td>
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.food}
                                step="50"
                                disabled={isFreeHistoricalView}
                                onChange={(e) => handleDbCellChange(absoluteIndex, 'food', e.target.value)}
                              />
                            </td>
                            <td>
                              <input 
                                type="number" 
                                className="calc-table-input"
                                value={emp.other}
                                step="50"
                                disabled={isFreeHistoricalView}
                                onChange={(e) => handleDbCellChange(absoluteIndex, 'other', e.target.value)}
                              />
                            </td>
                            <td style={{ fontWeight: 600 }}>{(emp.basic + emp.performance + emp.housing + emp.food + emp.other).toFixed(2)}</td>
                            <td>
                              <input 
                                type="text" 
                                className="calc-table-input calc-table-input-left"
                                value={emp.remark || ''}
                                style={{ width: '130px' }}
                                disabled={isFreeHistoricalView}
                                onChange={(e) => handleDbCellChange(absoluteIndex, 'remark', e.target.value)}
                              />
                            </td>
                            <td>
                              <button 
                                className="btn btn-secondary btn-sm"
                                style={{ color: 'var(--color-danger, #ef4444)', border: 'none', background: 'none' }}
                                disabled={isFreeHistoricalView}
                                onClick={() => handleDeleteEmployee(absoluteIndex)}
                              >
                                🗑️ 离职
                              </button>
                            </td>
                          </tr>
                        );
                      }
                    })
                  )}
                  {/* 合计行 */}
                  {filteredFreeEmployees.length > 0 && (
                    <tr className="calc-totals-tr">
                      {isFreeSettleView ? (
                        <>
                          <td>-</td>
                          <td style={{ textAlign: 'left' }}><strong>合计 (Totals)</strong></td>
                          <td>-</td>
                          <td>-</td>
                          <td>-</td>
                          <td>{freeTotals.sumBasic.toFixed(2)}</td>
                          <td>{freeTotals.sumPerf.toFixed(2)}</td>
                          <td>{freeTotals.sumHousing.toFixed(2)}</td>
                          <td>{freeTotals.sumFood.toFixed(2)}</td>
                          <td>{freeTotals.sumOther.toFixed(2)}</td>
                          <td style={{ fontWeight: 700 }}>{freeTotals.sumTotalSal.toFixed(2)}</td>
                          <td>{freeTotals.sumShouldH}</td>
                          <td>{freeTotals.sumActualH}</td>
                          <td style={{ fontWeight: 700 }}>{freeTotals.sumOtH >= 0 ? `+${freeTotals.sumOtH}` : freeTotals.sumOtH}</td>
                          <td>{freeTotals.sumBackpay.toFixed(2)}</td>
                          <td>0.00</td>
                          <td style={{ fontWeight: 700 }} className={freeTotals.sumOtPay < 0 ? 'negative-val' : ''}>{freeTotals.sumOtPay.toFixed(2)}</td>
                          <td>{freeTotals.sumAbsent.toFixed(1)}</td>
                          <td>{freeTotals.sumLeave.toFixed(1)}</td>
                          <td>{freeTotals.sumAbsDeduct.toFixed(2)}</td>
                          <td style={{ fontWeight: 700, fontSize: '0.88rem' }} className={freeTotals.sumNetPay < 0 ? 'negative-val' : ''}>{freeTotals.sumNetPay.toFixed(2)}</td>
                          <td>-</td>
                          <td>-</td>
                        </>
                      ) : (
                        <>
                          <td>-</td>
                          <td style={{ textAlign: 'left' }}><strong>合计 (Totals)</strong></td>
                          <td>-</td>
                          <td>-</td>
                          <td>-</td>
                          <td>{freeTotals.sumBasic.toFixed(2)}</td>
                          <td>{freeTotals.sumPerf.toFixed(2)}</td>
                          <td>{freeTotals.sumHousing.toFixed(2)}</td>
                          <td>{freeTotals.sumFood.toFixed(2)}</td>
                          <td>{freeTotals.sumOther.toFixed(2)}</td>
                          <td style={{ fontWeight: 700 }}>{freeTotals.sumTotalSal.toFixed(2)}</td>
                          <td>-</td>
                          <td>-</td>
                        </>
                      )}
                    </tr>
                  )}
                </tbody>
              </table>
            </div>

            {/* 大表底部操作 */}
            {!isFreeHistoricalView && !isFreeSettleView && (
              <div style={{ display: 'flex', gap: '10px', marginTop: '12px' }}>
                <button 
                  className="btn btn-secondary"
                  onClick={handleAddNewEmployee}
                  style={{ display: 'flex', alignItems: 'center', gap: '4px', padding: '5px 12px', fontSize: '0.78rem' }}
                >
                  ➕ 新增 Freelancer 行
                </button>
              </div>
            )}
            
            {/* 固化与导出大栏 */}
            {isFreeSettleView && (
              <div style={{ display: 'flex', justifyContent: 'space-between', marginTop: '14px', flexWrap: 'wrap', gap: '12px' }}>
                <div style={{ display: 'flex', gap: '8px' }}>
                  <button className="btn btn-secondary" onClick={handleResetFreeCalculation} style={{ padding: '6px 14px', fontSize: '0.78rem' }}>
                    🔄 重置并清空本次考勤数据
                  </button>
                </div>
                <div style={{ display: 'flex', gap: '8px' }}>
                  {!isFreeHistoricalView && (
                    <button className="btn btn-primary" onClick={archiveFreeCurrentMonth} style={{ padding: '6px 16px', fontSize: '0.78rem' }}>
                      💾 锁定本次计算并存档为月度工资
                    </button>
                  )}
                  <button className="btn btn-secondary" onClick={handleFreeCalculatorExport} style={{ padding: '6px 16px', fontSize: '0.78rem', display: 'flex', alignItems: 'center', gap: '4px' }}>
                    <FileSpreadsheet size={14} />
                    导出 Freelancer 算薪工资表
                  </button>
                </div>
              </div>
            )}
          </div>

          {/* 实时修改悬浮提示保存条 */}
          {!isFreeHistoricalView && hasDbChanges && (
            <div className="calc-save-banner">
              <span>⚠️ Freelancer 员工工资配置数据库有未同步改动（基本薪资/补贴/新增/离职）</span>
              <div style={{ display: 'flex', gap: '8px' }}>
                <button 
                  className="btn btn-primary"
                  onClick={saveDatabaseToLocal}
                  style={{ padding: '5px 14px', fontSize: '0.78rem' }}
                >
                  💾 同步并保存基础数据库改动
                </button>
                <button 
                  className="btn btn-secondary"
                  onClick={discardDatabaseChanges}
                  style={{ padding: '5px 14px', fontSize: '0.78rem' }}
                >
                  放弃改动
                </button>
              </div>
            </div>
          )}
        </div>
      )}
    </div>
  );
}

// 鲁棒的提取单元格纯文本值的辅助函数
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
