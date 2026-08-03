import React, { useState, useMemo } from 'react';
import { 
  FileSpreadsheet, 
  Upload, 
  CheckCircle, 
  HelpCircle, 
  Trash2, 
  Plus, 
  UserMinus,
  Check,
  AlertTriangle,
  FileDown,
  Lock
} from 'lucide-react';
import ExcelJS from 'exceljs';

const DEPARTMENTS = [
  'HSE', 'QAQC', 'Procurement', 'Admin', 'Civil', 'Electrical', 'Mechanical', 'Comprehensive', 'Substation'
];

export default function WeeklyCheck({ 
  personnelList, 
  mobilisationList = [],
  isLoggedIn,
  onRequireLogin,
  onConfirmReconciliation,
  addToast
}) {
  // 临时保存录入/上传的盘点名单
  const [reconList, setReconList] = useState([]); // [{ name, position, iqama, company, department }]
  const [selectedDept, setSelectedDept] = useState('HSE');
  const [isDragOver, setIsDragOver] = useState(false);
  
  // 用于手动添加人员的表单
  const [manualPerson, setManualPerson] = useState({ name: '', position: '', iqama: '', company: '' });
  
  // 比对视图状态
  const [showDiff, setShowDiff] = useState(false);
  const [selectedDiffs, setSelectedDiffs] = useState({}); // { diffId: boolean }
  
  // 减少人员的退场日期
  const [leftDates, setLeftDates] = useState({}); // { iqama: 'YYYY-MM-DD' }
  
  // 差异清单的行内编辑状态
  const [editingDiffCell, setEditingDiffCell] = useState(null); // { iqama, field }
  const [diffEditValue, setDiffEditValue] = useState('');

  const startDiffEdit = (iqama, field, currentValue) => {
    if (!isLoggedIn) {
      addToast('您当前处于只读模式，请先登录管理员账号！', 'warning');
      onRequireLogin();
      return;
    }
    setEditingDiffCell({ iqama, field });
    setDiffEditValue(currentValue || '');
  };

  const saveDiffEdit = (iqama, field, directValue) => {
    if (!editingDiffCell) return;
    const valToSave = (directValue !== undefined ? directValue : diffEditValue).trim();
    
    if (field === 'leftDate') {
      setLeftDates(prev => ({ ...prev, [iqama]: valToSave }));
    } else {
      if (field === 'iqama') {
        if (!valToSave) {
          addToast('IQAMA 号不能为空！', 'error');
          setEditingDiffCell(null);
          return;
        }
        const alreadyExists = reconList.some(item => item.iqama === valToSave && item.iqama !== iqama);
        if (alreadyExists) {
          addToast(`修改失败：IQAMA 号 [${valToSave}] 已在当前盘点名单中存在！`, 'warning');
          setEditingDiffCell(null);
          return;
        }
      }
      
      setReconList(prev => prev.map(item => {
        if (item.iqama === iqama) {
          return { ...item, [field]: valToSave };
        }
        return item;
      }));
    }
    
    setEditingDiffCell(null);
  };

  const isEditingCell = (iqama, field) => editingDiffCell && editingDiffCell.iqama === iqama && editingDiffCell.field === field;

  // 1. 下载周盘点模板 Excel
  const downloadTemplate = async () => {
    const workbook = new ExcelJS.Workbook();
    
    // 我们生成一个包含 9 个 Sheet 的模板，每个 Sheet 对应一个部门
    DEPARTMENTS.forEach(dept => {
      const sheet = workbook.addWorksheet(dept);
      sheet.columns = [
        { header: '姓名 (Name)', key: 'name', width: 15 },
        { header: '职位 (Position)', key: 'position', width: 15 },
        { header: 'IQAMA (唯一匹配码) *', key: 'iqama', width: 25 },
        { header: '公司 (Company)', key: 'company', width: 25 }
      ];
      
      // 表头样式
      const headerRow = sheet.getRow(1);
      headerRow.height = 24;
      headerRow.eachCell(cell => {
        cell.font = { name: 'Microsoft YaHei', bold: true, size: 10, color: { argb: 'FF333333' } };
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFE6ECEF' }
        };
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
        cell.border = {
          top: { style: 'thin', color: { argb: 'FFCCCCCC' } },
          bottom: { style: 'medium', color: { argb: 'FF999999' } },
          left: { style: 'thin', color: { argb: 'FFCCCCCC' } },
          right: { style: 'thin', color: { argb: 'FFCCCCCC' } }
        };
      });

      // 冻结首行
      sheet.views = [{ state: 'frozen', ySplit: 1 }];

      // 填充一行样例数据
      sheet.addRow({
        name: '张三',
        position: '安全员',
        iqama: 'IQAMA10001',
        company: 'GEPEC'
      });
    });

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = '周度人员盘点数据模板.xlsx';
    link.click();
    addToast('盘点模板下载成功', 'success');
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

  // 提取通用的 Excel 加载与解析流
  const parseAndImportExcelFile = async (file) => {
    try {
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(file);
      
      let importedData = [];

      // 检查 Sheet。支持两种模式：
      // A. 多 Sheet 模式：Sheet 名为 DEPARTMENTS 中的一项
      // B. 单 Sheet 模式：只有一个 Sheet，且表头中带有“部门”列
      const sheetNames = workbook.worksheets.map(w => w.name);
      const hasDeptSheets = sheetNames.some(name => DEPARTMENTS.includes(name));

      if (hasDeptSheets) {
        // 多 Sheet 模式
        workbook.worksheets.forEach(worksheet => {
          const deptName = worksheet.name;
          if (!DEPARTMENTS.includes(deptName)) return; // 忽略非部门 sheet

          // 解析数据
          worksheet.eachRow((row, rowNumber) => {
            if (rowNumber === 1) return; // 跳过表头
            const name = getCellValueAsString(row.getCell(1));
            const position = getCellValueAsString(row.getCell(2));
            const iqama = getCellValueAsString(row.getCell(3));
            const company = getCellValueAsString(row.getCell(4));

            if (iqama) {
              importedData.push({
                name: name,
                position: position,
                iqama: iqama,
                company: company,
                department: deptName
              });
            }
          });
        });
      } else {
        // 单 Sheet 模式
        const worksheet = workbook.worksheets[0];
        worksheet.eachRow((row, rowNumber) => {
          if (rowNumber === 1) return; // 忽略表头
          const name = getCellValueAsString(row.getCell(1));
          const position = getCellValueAsString(row.getCell(2));
          const iqama = getCellValueAsString(row.getCell(3));
          const company = getCellValueAsString(row.getCell(4));
          const department = getCellValueAsString(row.getCell(5));

          if (iqama) {
            importedData.push({
              name: name,
              position: position,
              iqama: iqama,
              company: company,
              department: DEPARTMENTS.includes(department) ? department : '' // 未匹配到部门时置空
            });
          }
        });
      }

      if (importedData.length === 0) {
        addToast('未在 Excel 中解析出有效的人员数据！', 'error');
        return;
      }

      setReconList(prev => {
        // 自动根据 IQAMA 去重
        const map = new Map();
        [...prev, ...importedData].forEach(item => {
          map.set(item.iqama, item);
        });
        return Array.from(map.values());
      });

      addToast(`成功导入 ${importedData.length} 条人员盘点记录`, 'success');
    } catch (error) {
      console.error(error);
      addToast('解析 Excel 失败，请检查文件格式！', 'error');
    }
  };

  // 2. 解析上传的 Excel
  const handleFileUpload = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    await parseAndImportExcelFile(file);
    e.target.value = '';
  };

  const handleDragOver = (e) => {
    e.preventDefault();
    setIsDragOver(true);
  };

  const handleDragLeave = () => {
    setIsDragOver(false);
  };

  const handleDrop = async (e) => {
    e.preventDefault();
    setIsDragOver(false);

    const file = e.dataTransfer.files?.[0];
    if (!file) return;

    if (!file.name.endsWith('.xlsx') && !file.name.endsWith('.xls')) {
      addToast('请上传标准的 Excel 格式文件！', 'error');
      return;
    }

    await parseAndImportExcelFile(file);
  };

  // 手动添加至当前部门
  const handleAddManual = (e) => {
    e.preventDefault();
    if (!manualPerson.iqama.trim() || !manualPerson.name.trim()) {
      addToast('姓名和 IQAMA 为必填项！', 'error');
      return;
    }
    
    const newEntry = {
      name: manualPerson.name.trim(),
      position: manualPerson.position.trim(),
      iqama: manualPerson.iqama.trim(),
      company: manualPerson.company.trim(),
      department: selectedDept
    };

    setReconList(prev => {
      if (prev.some(p => p.iqama === newEntry.iqama)) {
        addToast('此 IQAMA 已在盘点名单中！', 'warning');
        return prev;
      }
      return [...prev, newEntry];
    });

    setManualPerson({ name: '', position: '', iqama: '', company: '' });
    addToast('已添加至当前部门盘点表', 'success');
  };

  // 删除某条盘点数据
  const handleDeleteEntry = (iqama) => {
    if (!isLoggedIn) {
      addToast('您当前处于只读模式，请先登录管理员账号！', 'warning');
      onRequireLogin();
      return;
    }
    setReconList(prev => prev.filter(p => p.iqama !== iqama));
  };

  // 清空当前盘点缓存
  const handleClearRecon = () => {
    if (window.confirm('确定要清空当前的临时盘点名册吗？')) {
      setReconList([]);
      setShowDiff(false);
      setSelectedDiffs({});
    }
  };

  // 当前选中部门的名单
  const currentDeptList = useMemo(() => {
    return reconList.filter(p => p.department === selectedDept);
  }, [reconList, selectedDept]);

  // 比对引擎
  const differences = useMemo(() => {
    if (reconList.length === 0) return [];

    const diffs = [];
    const mainOnJobMap = new Map(); // 在职主表映射 iqama -> person
    
    personnelList.forEach(p => {
      if (p.onJobStatus === 'On') {
        mainOnJobMap.set(p.iqama, p);
      }
    });

    const reconMap = new Map(); // 盘点表映射 iqama -> person
    reconList.forEach(p => {
      reconMap.set(p.iqama, p);
    });

    // 1. 查找【新增人员】：盘点名单有，主表在职名册无 (或主表无此人，或主表为 Off)
    reconList.forEach(reconPerson => {
      const mainPerson = personnelList.find(p => p.iqama === reconPerson.iqama);
      if (!mainPerson || mainPerson.onJobStatus === 'Off') {
        const mobPerson = (mobilisationList || []).find(mob => mob.iqama === reconPerson.iqama);
        const entryDate = reconPerson.entryDate || (mobPerson ? mobPerson.entryDate : '') || new Date().toISOString().split('T')[0];
        
        // 自动将安全培训暂存库的人员入场时间联动回写写入到盘点记录中
        if (!reconPerson.entryDate && mobPerson && mobPerson.entryDate) {
          reconPerson.entryDate = mobPerson.entryDate;
        }
        
        // 依据当前周度比对及同步的系统时间确定备注里的月日（如 7月12日）
        let formattedComment = '周度盘点自动录入';
        try {
          const riyadhDateStr = new Date().toLocaleDateString('zh-CN', { timeZone: 'Asia/Riyadh' }); // 格式如 "2026/7/12"
          const parts = riyadhDateStr.split('/');
          if (parts.length === 3) {
            const m = parseInt(parts[1], 10);
            const d = parseInt(parts[2], 10);
            formattedComment = `${m}月${d}日周度盘点自动录入`;
          }
        } catch(err) {
          const today = new Date();
          const m = today.getMonth() + 1;
          const d = today.getDate();
          formattedComment = `${m}月${d}日周度盘点自动录入`;
        }

        const originalDesc = reconPerson.onJobDescription || '';
        const finalDesc = originalDesc ? `${formattedComment} | ${originalDesc}` : formattedComment;

        const hasMob = !!mobPerson;
        const detailsText = hasMob 
          ? `已关联安全培训暂存数据 (已自动提取护照、国籍并默认填为福里斯项目)`
          : `主表无此人员。暂存库未匹配到该人员的安全培训记录，请核对！`;

        diffs.push({
          id: `add_${reconPerson.iqama}`,
          type: '新增',
          iqama: reconPerson.iqama,
          name: reconPerson.name,
          details: detailsText,
          changeKey: 'status',
          before: mainPerson ? '离职 (Off)' : '无记录',
          after: '在职 (On)', // 在职状态展示
          hasMobData: hasMob, // 注入安全培训库关联标识
          tempPerson: {
            ...reconPerson,
            passport: mobPerson ? mobPerson.passport : (reconPerson.passport || ''),
            nationality: mobPerson ? mobPerson.nationality : (reconPerson.nationality || ''),
            company: mobPerson ? mobPerson.company : (reconPerson.company || ''),
            department: mobPerson ? mobPerson.department : (reconPerson.department || ''),
            onJobStatus: 'On',
            entryDate: entryDate,
            project: '福里斯',
            onJobDescription: finalDesc
          }
        });
      }
    });

    // 2. 查找【减少人员】：主表在职，但盘点名单无
    personnelList.forEach(mainPerson => {
      if (mainPerson.onJobStatus === 'On' && !reconMap.has(mainPerson.iqama)) {
        const todayStr = new Date().toISOString().split('T')[0];
        const leftDate = leftDates[mainPerson.iqama] || todayStr;
        
        let formattedComment = '周盘点数据缺失退场';
        try {
          const parts = leftDate.split('-');
          if (parts.length === 3) {
            const m = parseInt(parts[1], 10);
            const d = parseInt(parts[2], 10);
            formattedComment = `${m}月${d}日数据盘点退场`;
          }
        } catch(err) {
          console.error(err);
        }

        const oldDesc = mainPerson.onJobDescription || '';
        const newDesc = oldDesc ? `${oldDesc} | ${leftDate} ${formattedComment}` : `${leftDate} ${formattedComment}`;

        diffs.push({
          id: `remove_${mainPerson.iqama}`,
          type: '减少',
          iqama: mainPerson.iqama,
          name: mainPerson.name,
          details: `主表目前在职，但盘点表缺失。审核确认后将置为离职状态。`,
          changeKey: 'status',
          before: '在职 (On)',
          after: '离职 (Off)',
          leftDate: leftDate,
          tempPerson: {
            ...mainPerson,
            onJobStatus: 'Off',
            project: '退场',
            onJobDescription: newDesc
          }
        });
      }
    });

    // 3. 查找【变更】：职位、公司、部门发生变更
    reconList.forEach(reconPerson => {
      const mainPerson = mainOnJobMap.get(reconPerson.iqama);
      if (!mainPerson) return; // 主表没这个人或不在职

      // 职位变更
      if (reconPerson.position && mainPerson.position !== reconPerson.position) {
        diffs.push({
          id: `pos_${reconPerson.iqama}`,
          type: '职位变更',
          iqama: reconPerson.iqama,
          name: reconPerson.name,
          details: `职位与主表不符`,
          changeKey: 'position',
          before: mainPerson.position || '无',
          after: reconPerson.position,
          tempPerson: { ...mainPerson, position: reconPerson.position }
        });
      }

      // 公司变更
      if (reconPerson.company && mainPerson.company !== reconPerson.company) {
        diffs.push({
          id: `comp_${reconPerson.iqama}`,
          type: '公司变更',
          iqama: reconPerson.iqama,
          name: reconPerson.name,
          details: `所属公司与主表不符`,
          changeKey: 'company',
          before: mainPerson.company || '无',
          after: reconPerson.company,
          tempPerson: { ...mainPerson, company: reconPerson.company }
        });
      }

      // 部门变更
      if (reconPerson.department && mainPerson.department !== reconPerson.department) {
        diffs.push({
          id: `dept_${reconPerson.iqama}`,
          type: '部门变更',
          iqama: reconPerson.iqama,
          name: reconPerson.name,
          details: `所属部门与主表不符`,
          changeKey: 'department',
          before: mainPerson.department || '无',
          after: reconPerson.department,
          tempPerson: { ...mainPerson, department: reconPerson.department }
        });
      }
    });

    return diffs;
  }, [reconList, personnelList]);

  // 比对完成后，默认全选所有差异
  const triggerDiffAnalysis = () => {
    if (reconList.length === 0) {
      addToast('请先录入或导入盘点数据！', 'warning');
      return;
    }
    const initialSelected = {};
    differences.forEach(diff => {
      initialSelected[diff.id] = true;
    });
    setSelectedDiffs(initialSelected);
    setShowDiff(true);
  };

  // 批量审核确认
  const handleConfirmReview = () => {
    const activeDiffs = differences.filter(diff => selectedDiffs[diff.id]);
    if (activeDiffs.length === 0) {
      addToast('请选择至少一条差异进行审核确认！', 'warning');
      return;
    }

    onConfirmReconciliation(activeDiffs);
    addToast(`批量确认成功！已同步更新 ${activeDiffs.length} 项人员差异。`, 'success');
    
    // 清空状态
    setReconList([]);
    setShowDiff(false);
    setSelectedDiffs({});
  };

  // 导出差异 Excel
  const exportDiffToExcel = async () => {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('差异分析报表');

    worksheet.columns = [
      { header: '异动类型', key: 'type', width: 12 },
      { header: '姓名 (Name)', key: 'name', width: 15 },
      { header: 'IQAMA', key: 'iqama', width: 20 },
      { header: '比对说明', key: 'details', width: 35 },
      { header: '变更前 (Before)', key: 'before', width: 20 },
      { header: '变更后 (After)', key: 'after', width: 20 }
    ];

    differences.forEach(diff => {
      worksheet.addRow({
        type: diff.type,
        name: diff.name,
        iqama: diff.iqama,
        details: diff.details,
        before: diff.before,
        after: diff.after
      });
    });

    // 样式设置
    worksheet.views = [{ state: 'frozen', ySplit: 1 }];
    const headerRow = worksheet.getRow(1);
    headerRow.height = 24;
    headerRow.eachCell(cell => {
      cell.font = { name: 'Microsoft YaHei', bold: true, size: 10 };
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FFF5E6D3' } // 淡米黄色代表分析差异
      };
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFCCCCCC' } },
        bottom: { style: 'medium', color: { argb: 'FF999999' } },
        left: { style: 'thin', color: { argb: 'FFCCCCCC' } },
        right: { style: 'thin', color: { argb: 'FFCCCCCC' } }
      };
    });

    // 斑马线与行高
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
    });

    // 列宽自适应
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

    // 添加尾部时间
    const exportTime = new Date().toLocaleString('zh-CN', { timeZone: 'Asia/Riyadh' }) || new Date().toLocaleString();
    worksheet.addRow([]);
    const footerRow = worksheet.addRow([`差异生成时间: ${exportTime} (沙特时间) | 差异总数: ${differences.length}`]);
    footerRow.getCell(1).font = { name: 'Microsoft YaHei', italic: true, size: 9, color: { argb: 'FF888888' } };
    worksheet.mergeCells(`A${footerRow.number}:F${footerRow.number}`);

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = `人员盘点差异报表_${new Date().toISOString().split('T')[0]}.xlsx`;
    link.click();
    addToast('差异 Excel 导出成功', 'success');
  };

  return (
    <div>
      {/* 头部标题 */}
      <div className="header-bar">
        <h1 className="page-title">周度人员盘点 (Weekly Reconciliation)</h1>
        <div className="header-actions">
          <button className="btn btn-secondary" onClick={downloadTemplate}>
            <FileDown size={16} />
            下载盘点模板
          </button>
          {reconList.length > 0 && (
            <button className="btn btn-danger" onClick={handleClearRecon}>
              <Trash2 size={16} />
              清空盘点数据
            </button>
          )}
        </div>
      </div>

      {!showDiff ? (
        /* 主录入与编辑界面 */
        <div className="dashboard-grid">
          {/* 左侧：盘点数据在线编辑区域 */}
          <div className="card">
            <h3 style={{ marginBottom: '16px', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <span>部门在线名册</span>
              <span style={{ fontSize: '13px', fontWeight: 'normal', color: 'var(--text-secondary)' }}>
                当前盘点名册共包含 <strong>{reconList.length}</strong> 人
              </span>
            </h3>

            {/* 部门切换 Tab */}
            <div style={{ display: 'flex', flexWrap: 'wrap', gap: '6px', marginBottom: '20px' }}>
              {DEPARTMENTS.map(dept => {
                const count = reconList.filter(p => p.department === dept).length;
                return (
                  <button
                    key={dept}
                    className={`btn ${selectedDept === dept ? 'btn-primary' : 'btn-secondary'} btn-sm`}
                    onClick={() => setSelectedDept(dept)}
                    style={{ padding: '6px 12px', display: 'flex', alignItems: 'center', gap: '6px' }}
                  >
                    <span>{dept}</span>
                    <span style={{ 
                      backgroundColor: selectedDept === dept ? 'rgba(255,255,255,0.2)' : 'rgba(0,0,0,0.06)', 
                      padding: '1px 6px', 
                      borderRadius: '10px',
                      fontSize: '10px'
                    }}>
                      {count}
                    </span>
                  </button>
                );
              })}
            </div>

            {/* 名册数据表格 */}
            <div className="table-container" style={{ margin: '0 0 20px 0' }}>
              <table className="data-table">
                <thead>
                  <tr>
                    <th>姓名</th>
                    <th>职位</th>
                    <th>IQAMA</th>
                    <th>公司</th>
                    <th>所属部门</th>
                    <th style={{ textAlign: 'center' }}>操作</th>
                  </tr>
                </thead>
                <tbody>
                  {currentDeptList.length === 0 ? (
                    <tr>
                      <td colSpan="6" style={{ textAlign: 'center', padding: '24px', color: 'var(--text-muted)' }}>
                        当前【{selectedDept}】盘点名单为空，请手动录入或上传 Excel 模板进行导入
                      </td>
                    </tr>
                  ) : (
                    currentDeptList.map(person => (
                      <tr key={person.iqama}>
                        <td>{person.name}</td>
                        <td>{person.position || '-'}</td>
                        <td>{person.iqama}</td>
                        <td>{person.company || '-'}</td>
                        <td>
                          <span className="badge badge-info">{person.department}</span>
                        </td>
                        <td style={{ textAlign: 'center' }}>
                          <button
                            className="btn btn-secondary btn-sm"
                            style={{ color: 'var(--color-danger)', border: 'none', background: 'none', padding: '2px' }}
                            onClick={() => handleDeleteEntry(person.iqama)}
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

            {/* 手动添加当前部门人员表单 */}
            <form onSubmit={handleAddManual} style={{ 
              display: 'flex', 
              gap: '12px', 
              alignItems: 'flex-end',
              padding: '16px',
              backgroundColor: 'var(--bg-main)',
              borderRadius: '12px',
              border: '1px solid var(--border-color)'
            }}>
              <div className="form-group" style={{ margin: '0', flex: 1 }}>
                <label className="form-label" style={{ fontSize: '11px' }}>姓名 *</label>
                <input
                  type="text"
                  placeholder="姓名"
                  className="form-input"
                  style={{ padding: '8px 12px' }}
                  value={manualPerson.name}
                  onChange={e => setManualPerson({ ...manualPerson, name: e.target.value })}
                  required
                />
              </div>
              <div className="form-group" style={{ margin: '0', flex: 1 }}>
                <label className="form-label" style={{ fontSize: '11px' }}>职位</label>
                <input
                  type="text"
                  placeholder="职位"
                  className="form-input"
                  style={{ padding: '8px 12px' }}
                  value={manualPerson.position}
                  onChange={e => setManualPerson({ ...manualPerson, position: e.target.value })}
                />
              </div>
              <div className="form-group" style={{ margin: '0', flex: 1.2 }}>
                <label className="form-label" style={{ fontSize: '11px' }}>IQAMA *</label>
                <input
                  type="text"
                  placeholder="唯一匹配号"
                  className="form-input"
                  style={{ padding: '8px 12px' }}
                  value={manualPerson.iqama}
                  onChange={e => setManualPerson({ ...manualPerson, iqama: e.target.value })}
                  required
                />
              </div>
              <div className="form-group" style={{ margin: '0', flex: 1 }}>
                <label className="form-label" style={{ fontSize: '11px' }}>公司</label>
                <input
                  type="text"
                  placeholder="公司"
                  className="form-input"
                  style={{ padding: '8px 12px' }}
                  value={manualPerson.company}
                  onChange={e => setManualPerson({ ...manualPerson, company: e.target.value })}
                />
              </div>
              <button 
                type="submit" 
                className={`btn ${isLoggedIn ? 'btn-primary' : 'btn-primary btn-locked'}`} 
                onClick={isLoggedIn ? undefined : (e) => { e.preventDefault(); onRequireLogin(); }}
                style={{ padding: '8px 16px', display: 'flex', alignItems: 'center', gap: '6px' }}
              >
                {isLoggedIn ? <Plus size={16} /> : <Lock size={16} />}
                添加
              </button>
            </form>
          </div>

          {/* 右侧：Excel 上传与差异比对操作 */}
          <div>
            {/* 上传卡片 */}
            <div className="card" style={{ marginBottom: '24px' }}>
              <h3 style={{ marginBottom: '16px' }}>导入盘点文件</h3>
              
              <div 
                className={`upload-zone ${isLoggedIn ? '' : 'upload-zone-locked'} ${isDragOver ? 'dragover' : ''}`}
                onClick={isLoggedIn ? () => document.getElementById('excel-file-input').click() : onRequireLogin}
                onDragOver={isLoggedIn ? handleDragOver : (e) => e.preventDefault()}
                onDragLeave={isLoggedIn ? handleDragLeave : undefined}
                onDrop={isLoggedIn ? handleDrop : undefined}
              >
                {isLoggedIn ? (
                  <Upload className="upload-icon" size={32} />
                ) : (
                  <Lock className="upload-icon" size={32} style={{ color: 'var(--text-muted)' }} />
                )}
                <div className="upload-text">
                  {isLoggedIn ? '点击或拖拽 Excel 文件上传' : '管理员登录后可上传盘点单'}
                </div>
                <div className="upload-hint">
                  {isLoggedIn ? '支持多 Sheet 部门表或单 Sheet 带部门列' : '当前处于只读模式 🔒 (点击登录)'}
                </div>
              </div>
              <input
                id="excel-file-input"
                type="file"
                className="file-input"
                accept=".xlsx, .xls"
                onChange={handleFileUpload}
              />
              
              <div style={{ marginTop: '16px', fontSize: '12px', color: 'var(--text-secondary)' }}>
                <strong>提示：</strong>
                Excel 匹配将严格以 <strong>IQAMA</strong> 为唯一匹配标识。您可以直接导入包含 9 个部门 Sheet 的模板，也可以导入一张大表，系统会自动过滤并导入。
              </div>
            </div>

            {/* 比对分析入口卡片 */}
            <div className="card" style={{ 
              background: 'linear-gradient(135deg, rgba(2, 132, 199, 0.05) 0%, rgba(249, 115, 22, 0.05) 100%)',
              border: '1px dashed var(--color-primary)'
            }}>
              <h3 style={{ marginBottom: '12px' }}>差异比对引擎</h3>
              <p style={{ fontSize: '13px', color: 'var(--text-secondary)', marginBottom: '20px' }}>
                将当前录入的 <strong>{reconList.length}</strong> 人与系统的主数据库在职人员进行多维度比对（可识别新增、减少、职位/公司/部门变更）。
              </p>
              
              <button 
                className={`btn ${isLoggedIn ? 'btn-primary' : 'btn-primary btn-locked'} btn-block`} 
                onClick={isLoggedIn ? triggerDiffAnalysis : onRequireLogin}
                disabled={isLoggedIn && reconList.length === 0}
                style={{ opacity: (isLoggedIn && reconList.length === 0) ? 0.6 : 1 }}
              >
                {isLoggedIn ? <CheckCircle size={16} /> : <Lock size={16} />}
                启动差异比对 ({reconList.length} 人)
              </button>
            </div>
          </div>
        </div>
      ) : (
        /* 差异比对待审核清单界面 */
        <div className="card">
          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '20px' }}>
            <h3 style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
              <AlertTriangle size={20} style={{ color: 'var(--color-warning)' }} />
              <span>待审核差异清单</span>
              <span style={{ fontSize: '13px', fontWeight: 'normal', color: 'var(--text-secondary)', marginLeft: '12px' }}>
                共发现 <strong>{differences.length}</strong> 处不同，已勾选 <strong>{Object.values(selectedDiffs).filter(Boolean).length}</strong> 项
              </span>
            </h3>
            
            <div style={{ display: 'flex', gap: '12px' }}>
              <button className="btn btn-secondary" onClick={exportDiffToExcel}>
                <FileSpreadsheet size={16} />
                导出差异表
              </button>
              <button className="btn btn-secondary" onClick={() => setShowDiff(false)}>
                返回编辑盘点表
              </button>
              <button 
                className={`btn ${isLoggedIn ? 'btn-success' : 'btn-success btn-locked'}`} 
                onClick={isLoggedIn ? handleConfirmReview : onRequireLogin}
              >
                {isLoggedIn ? <Check size={16} /> : <Lock size={16} />}
                确认并批量更新人员库
              </button>
            </div>
          </div>

          <div style={{ display: 'flex', gap: '12px', marginBottom: '16px' }}>
            <button 
              className="btn btn-secondary btn-sm"
              onClick={() => {
                const allSelected = {};
                differences.forEach(diff => { allSelected[diff.id] = true; });
                setSelectedDiffs(allSelected);
              }}
            >
              全选
            </button>
            <button 
              className="btn btn-secondary btn-sm"
              onClick={() => {
                setSelectedDiffs({});
              }}
            >
              反选
            </button>
          </div>

          <div className="table-container" style={{ margin: '0' }}>
            <table className="data-table">
              <thead>
                <tr>
                  <th style={{ width: '40px', textAlign: 'center' }}>勾选</th>
                  <th style={{ width: '100px' }}>变更类型</th>
                  <th style={{ width: '150px' }}>姓名</th>
                  <th style={{ width: '160px' }}>IQAMA</th>
                  <th>变动详情</th>
                  <th>原属性 (Before)</th>
                  <th>新属性 (After)</th>
                </tr>
              </thead>
              <tbody>
                {differences.length === 0 ? (
                  <tr>
                    <td colSpan="7" style={{ textAlign: 'center', padding: '32px', color: 'var(--color-success)' }}>
                      🎉 主数据库在职人员与周度盘点名册完全吻合，未发现任何差异！
                    </td>
                  </tr>
                ) : (
                  differences.map(diff => {
                    let typeBadgeClass = 'badge-info';
                    let trClass = '';
                    if (diff.type === '新增') {
                      typeBadgeClass = 'badge-on';
                      trClass = 'diff-item-added';
                    } else if (diff.type === '减少') {
                      typeBadgeClass = 'badge-off';
                      trClass = 'diff-item-removed';
                    } else {
                      typeBadgeClass = 'badge-warning';
                      trClass = 'diff-item-changed';
                    }

                    return (
                      <tr key={diff.id} className={trClass}>
                        <td style={{ textAlign: 'center' }}>
                          <input
                            type="checkbox"
                            checked={!!selectedDiffs[diff.id]}
                            onChange={e => {
                              setSelectedDiffs(prev => ({
                                ...prev,
                                [diff.id]: e.target.checked
                              }));
                            }}
                          />
                        </td>
                        <td>
                          <span className={`badge ${typeBadgeClass}`}>{diff.type}</span>
                        </td>
                        <td 
                          className={diff.type !== '减少' ? 'editable-cell' : ''}
                          onClick={() => diff.type !== '减少' && startDiffEdit(diff.iqama, 'name', diff.name)}
                          style={{ fontWeight: '600' }}
                        >
                          {isEditingCell(diff.iqama, 'name') ? (
                            <input
                              className="cell-input"
                              value={diffEditValue}
                              onChange={e => setDiffEditValue(e.target.value)}
                              onBlur={() => saveDiffEdit(diff.iqama, 'name')}
                              onKeyDown={e => e.key === 'Enter' && saveDiffEdit(diff.iqama, 'name')}
                              autoFocus
                            />
                          ) : (
                            diff.name
                          )}
                        </td>
                        <td
                          className={diff.type !== '减少' ? 'editable-cell' : ''}
                          onClick={() => diff.type !== '减少' && startDiffEdit(diff.iqama, 'iqama', diff.iqama)}
                          style={{ fontWeight: '500' }}
                        >
                          {isEditingCell(diff.iqama, 'iqama') ? (
                            <input
                              className="cell-input"
                              value={diffEditValue}
                              onChange={e => setDiffEditValue(e.target.value)}
                              onBlur={() => saveDiffEdit(diff.iqama, 'iqama')}
                              onKeyDown={e => e.key === 'Enter' && saveDiffEdit(diff.iqama, 'iqama')}
                              autoFocus
                            />
                          ) : (
                            diff.iqama
                          )}
                        </td>
                        <td style={{ color: 'var(--text-secondary)' }}>
                          {diff.type === '新增' ? (() => {
                            const reconPerson = reconList.find(p => p.iqama === diff.iqama);
                            if (!reconPerson) return diff.details;
                            const todayStr = new Date().toISOString().split('T')[0];
                            return (
                              <span>
                                主表无此在职人员，将在审核后以在职状态录入主表 (
                                公司: {isEditingCell(diff.iqama, 'company') ? (
                                  <input 
                                    className="cell-input" 
                                    style={{ width: '90px', display: 'inline-block' }}
                                    value={diffEditValue} 
                                    onChange={e => setDiffEditValue(e.target.value)}
                                    onBlur={() => saveDiffEdit(diff.iqama, 'company')}
                                    onKeyDown={e => e.key === 'Enter' && saveDiffEdit(diff.iqama, 'company')}
                                    autoFocus 
                                  />
                                ) : (
                                  <strong 
                                    className="editable-cell" 
                                    style={{ cursor: 'pointer', borderBottom: '1px dashed var(--color-primary)', padding: '0 4px' }}
                                    onClick={(e) => { e.stopPropagation(); startDiffEdit(diff.iqama, 'company', reconPerson.company); }}
                                  >
                                    {reconPerson.company || '留空'}
                                  </strong>
                                )}
                                , 部门: {isEditingCell(diff.iqama, 'department') ? (
                                  <select
                                    className="cell-input"
                                    style={{ width: '100px', display: 'inline-block', padding: '1px' }}
                                    value={diffEditValue}
                                    onChange={e => saveDiffEdit(diff.iqama, 'department', e.target.value)}
                                    onBlur={() => setEditingDiffCell(null)}
                                    autoFocus
                                  >
                                    <option value="">选择部门</option>
                                    {DEPARTMENTS.map(d => <option key={d} value={d}>{d}</option>)}
                                  </select>
                                ) : (
                                  <strong 
                                    className="editable-cell" 
                                    style={{ cursor: 'pointer', borderBottom: '1px dashed var(--color-primary)', padding: '0 4px' }}
                                    onClick={(e) => { e.stopPropagation(); startDiffEdit(diff.iqama, 'department', reconPerson.department); }}
                                  >
                                    {reconPerson.department || '留空'}
                                  </strong>
                                )}
                                , 职位: {isEditingCell(diff.iqama, 'position') ? (
                                  <input 
                                    className="cell-input" 
                                    style={{ width: '100px', display: 'inline-block' }}
                                    value={diffEditValue} 
                                    onChange={e => setDiffEditValue(e.target.value)}
                                    onBlur={() => saveDiffEdit(diff.iqama, 'position')}
                                    onKeyDown={e => e.key === 'Enter' && saveDiffEdit(diff.iqama, 'position')}
                                    autoFocus 
                                  />
                                ) : (
                                  <strong 
                                    className="editable-cell" 
                                    style={{ cursor: 'pointer', borderBottom: '1px dashed var(--color-primary)', padding: '0 4px' }}
                                    onClick={(e) => { e.stopPropagation(); startDiffEdit(diff.iqama, 'position', reconPerson.position); }}
                                  >
                                    {reconPerson.position || '留空'}
                                  </strong>
                                )}
                                , 入场时间: {isEditingCell(diff.iqama, 'entryDate') ? (
                                  <input 
                                    type="date"
                                    className="cell-input" 
                                    style={{ width: '130px', display: 'inline-block' }}
                                    value={diffEditValue} 
                                    onChange={e => setDiffEditValue(e.target.value)}
                                    onBlur={() => saveDiffEdit(diff.iqama, 'entryDate')}
                                    onKeyDown={e => e.key === 'Enter' && saveDiffEdit(diff.iqama, 'entryDate')}
                                    autoFocus 
                                  />
                                ) : (
                                  <strong 
                                    className="editable-cell" 
                                    style={{ cursor: 'pointer', borderBottom: '1px dashed var(--color-primary)', padding: '0 4px' }}
                                    onClick={(e) => { e.stopPropagation(); startDiffEdit(diff.iqama, 'entryDate', diff.tempPerson.entryDate || todayStr); }}
                                  >
                                    {diff.tempPerson.entryDate || todayStr}
                                    {diff.hasMobData && (
                                      <span 
                                        style={{ 
                                          marginLeft: '4px', 
                                          fontSize: '10px', 
                                          padding: '1px 5px', 
                                          backgroundColor: '#10b981', 
                                          color: 'white', 
                                          borderRadius: '3px',
                                          fontWeight: 'bold',
                                          display: 'inline-block',
                                          verticalAlign: 'middle',
                                          lineHeight: '1.2'
                                        }}
                                        title="已关联安全培训库校准"
                                      >
                                        🛡️ 安
                                      </span>
                                    )}
                                  </strong>
                                )}
                                )
                              </span>
                            );
                          })() : diff.type === '减少' ? (
                            <span>
                              主表目前在职，但盘点表缺失。确认后将置为离职并退场 (
                              退场日期: {isEditingCell(diff.iqama, 'leftDate') ? (
                                <input 
                                  type="date"
                                  className="cell-input" 
                                  style={{ width: '130px', display: 'inline-block' }}
                                  value={diffEditValue} 
                                  onChange={e => setDiffEditValue(e.target.value)}
                                  onBlur={() => saveDiffEdit(diff.iqama, 'leftDate')}
                                  onKeyDown={e => e.key === 'Enter' && saveDiffEdit(diff.iqama, 'leftDate')}
                                  autoFocus 
                                />
                              ) : (
                                <strong 
                                  className="editable-cell" 
                                  style={{ cursor: 'pointer', borderBottom: '1px dashed var(--color-primary)', padding: '0 4px' }}
                                  onClick={(e) => { e.stopPropagation(); startDiffEdit(diff.iqama, 'leftDate', diff.leftDate); }}
                                >
                                  {diff.leftDate}
                                </strong>
                              )}
                              )
                            </span>
                          ) : diff.details}
                        </td>
                        <td style={{ textDecoration: diff.type === '减少' ? 'none' : 'line-through', color: 'var(--color-danger)' }}>
                          {diff.before}
                        </td>
                        <td 
                          className={(diff.type === '职位变更' || diff.type === '公司变更' || diff.type === '部门变更') ? 'editable-cell' : ''}
                          onClick={() => {
                            if (diff.type === '职位变更') startDiffEdit(diff.iqama, 'position', diff.after);
                            if (diff.type === '公司变更') startDiffEdit(diff.iqama, 'company', diff.after);
                            if (diff.type === '部门变更') startDiffEdit(diff.iqama, 'department', diff.after);
                          }}
                          style={{ fontWeight: '600', color: 'var(--color-success)' }}
                        >
                          {diff.type === '职位变更' && isEditingCell(diff.iqama, 'position') ? (
                            <input
                              className="cell-input"
                              value={diffEditValue}
                              onChange={e => setDiffEditValue(e.target.value)}
                              onBlur={() => saveDiffEdit(diff.iqama, 'position')}
                              onKeyDown={e => e.key === 'Enter' && saveDiffEdit(diff.iqama, 'position')}
                              autoFocus
                            />
                          ) : diff.type === '公司变更' && isEditingCell(diff.iqama, 'company') ? (
                            <input
                              className="cell-input"
                              value={diffEditValue}
                              onChange={e => setDiffEditValue(e.target.value)}
                              onBlur={() => saveDiffEdit(diff.iqama, 'company')}
                              onKeyDown={e => e.key === 'Enter' && saveDiffEdit(diff.iqama, 'company')}
                              autoFocus
                            />
                          ) : diff.type === '部门变更' && isEditingCell(diff.iqama, 'department') ? (
                            <select
                              className="cell-input"
                              style={{ padding: '2px' }}
                              value={diffEditValue}
                              onChange={e => saveDiffEdit(diff.iqama, 'department', e.target.value)}
                              onBlur={() => setEditingDiffCell(null)}
                              autoFocus
                            >
                              <option value="">选择部门</option>
                              {DEPARTMENTS.map(d => <option key={d} value={d}>{d}</option>)}
                            </select>
                          ) : (
                            diff.after
                          )}
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>

          <div style={{ marginTop: '20px', padding: '16px', backgroundColor: 'var(--bg-main)', borderRadius: '12px', fontSize: '13px' }}>
            <strong>💡 注意事项：</strong><br />
            1. **确认批量更新** 后，系统会将勾选项应用到**人员主表**中。<br />
            2. 状态为 **新增** 的人员会被直接新建入库；状态为 **减少** 的人员会设置为退场 (Off)；职位/公司/部门变更者数据将被覆写。<br />
            3. 所有变动都会生成对应的 **异动历史记录** 以及系统 **审计操作日志**。
          </div>
        </div>
      )}
    </div>
  );
}
