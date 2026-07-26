import React, { useState, useMemo } from 'react';
import { 
  Search, 
  UserPlus, 
  FileSpreadsheet, 
  Edit3, 
  Trash2, 
  Check, 
  X,
  Users, 
  UserCheck, 
  UserX,
  Briefcase,
  UserMinus,
  Download,
  Upload,
  Lock
} from 'lucide-react';
import ExcelJS from 'exceljs';

export default function PersonnelList({ 
  personnelList, 
  isLoggedIn,
  onRequireLogin,
  onAddPersonnel,
  onUpdatePersonnel,
  onDeletePersonnel,
  onImportPersonnel,
  addToast
}) {
  // 导入 Excel 引用
  const importInputRef = React.useRef(null);

  // 退场人员弹窗状态
  const [isOffModalOpen, setIsOffModalOpen] = useState(false);
  const [offForm, setOffForm] = useState({
    iqama: '',
    destinationProject: '退场',
    offDate: new Date().toISOString().split('T')[0],
    description: ''
  });
  const [offSearchTerm, setOffSearchTerm] = useState('');

  // 过滤在职员工供退场选择
  const activePersonnel = useMemo(() => {
    return personnelList.filter(p => p.onJobStatus === 'On');
  }, [personnelList]);

  // 根据搜索过滤在职员工
  const filteredActivePersonnel = useMemo(() => {
    if (!offSearchTerm.trim()) return activePersonnel;
    return activePersonnel.filter(p => 
      (p.name || '').toLowerCase().includes(offSearchTerm.toLowerCase()) ||
      (p.iqama || '').includes(offSearchTerm)
    );
  }, [activePersonnel, offSearchTerm]);

  // 处理退场登记确认
  const handleOffSubmit = (e) => {
    e.preventDefault();
    if (!offForm.iqama) {
      addToast('请选择要办理退场的人员！', 'error');
      return;
    }

    const person = personnelList.find(p => p.iqama === offForm.iqama);
    if (!person) return;

    const descString = `${offForm.offDate} 退场至 ${offForm.destinationProject}${offForm.description.trim() ? ` (备注: ${offForm.description.trim()})` : ''}`;
    const newDesc = person.onJobDescription
      ? `${person.onJobDescription} | ${descString}`
      : descString;

    onUpdatePersonnel(offForm.iqama, {
      onJobStatus: 'Off',
      project: offForm.destinationProject,
      onJobDescription: newDesc
    });

    addToast(`人员 ${person.name} 退场登记成功！`, 'success');
    setIsOffModalOpen(false);
    setOffForm({
      iqama: '',
      destinationProject: '退场',
      offDate: new Date().toISOString().split('T')[0],
      description: ''
    });
    setOffSearchTerm('');
  };

  // 下载人员库导入模板
  const downloadImportTemplate = async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('人员导入模板');
    sheet.columns = [
      { header: '姓名 (Name) *', key: 'name', width: 15 },
      { header: '职位 (Position)', key: 'position', width: 15 },
      { header: 'IQAMA (唯一匹配码) *', key: 'iqama', width: 25 },
      { header: 'Deli ID', key: 'deliId', width: 15 },
      { header: '护照号 (Passport)', key: 'passport', width: 20 },
      { header: '国籍 (Nationality)', key: 'nationality', width: 15 },
      { header: '公司 (Company)', key: 'company', width: 20 },
      { header: '部门 (Department)', key: 'department', width: 15 },
      { header: '当前项目 (Project)', key: 'project', width: 20 },
      { header: '入场时间 (YYYY-MM-DD)', key: 'entryDate', width: 15 },
      { header: '在职状态 (On/Off)', key: 'onJobStatus', width: 15 },
      { header: '说明 (Description)', key: 'onJobDescription', width: 30 }
    ];

    const headerRow = sheet.getRow(1);
    headerRow.height = 24;
    headerRow.eachCell(cell => {
      cell.font = { name: 'Microsoft YaHei', bold: true, size: 10, color: { argb: 'FF333333' } };
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FFD3ECD3' }
      };
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
    });

    sheet.views = [{ state: 'frozen', ySplit: 1 }];

    sheet.addRow({
      name: '王小二',
      position: '工程师',
      iqama: 'IQAMA30001',
      deliId: 'DL99281',
      passport: 'EE1234567',
      nationality: 'China',
      company: 'GEPEC',
      department: 'Electrical',
      project: '阿尔舒巴赫光伏项目',
      entryDate: '2026-07-12',
      onJobStatus: 'On',
      onJobDescription: '初始录入'
    });

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = '人员批量导入模板.xlsx';
    link.click();
    addToast('导入模板下载成功', 'success');
  };

  // 鲁棒的提取单元格纯文本值的函数，规避 [object Object]
  const getCellValueAsString = (cell) => {
    const val = cell.value;
    if (val === null || val === undefined) return '';

    if (typeof val === 'object') {
      // 1. 如果是 Date 对象
      if (val instanceof Date) {
        return val.toISOString().split('T')[0];
      }

      // 2. 如果是富文本
      if (val.richText !== undefined) {
        return val.richText.map(t => t.text || '').join('');
      }

      // 3. 如果是超链接或超链接富文本
      if (val.text !== undefined) {
        if (val.text && typeof val.text === 'object' && val.text.richText) {
          return val.text.richText.map(t => t.text || '').join('');
        }
        return String(val.text);
      }

      // 4. 如果是公式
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

  // 解析并导入初始库 Excel
  const handleImportExcel = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;

    try {
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(file);
      const worksheet = workbook.worksheets[0];
      
      let importedPeople = [];
      worksheet.eachRow((row, rowNumber) => {
        if (rowNumber === 1) return; // 跳过表头
        const name = getCellValueAsString(row.getCell(1));
        const position = getCellValueAsString(row.getCell(2));
        const iqama = getCellValueAsString(row.getCell(3));
        const deliId = getCellValueAsString(row.getCell(4));
        const passport = getCellValueAsString(row.getCell(5));
        const nationality = getCellValueAsString(row.getCell(6));
        const company = getCellValueAsString(row.getCell(7));
        const department = getCellValueAsString(row.getCell(8));
        const project = getCellValueAsString(row.getCell(9));
        const entryDate = getCellValueAsString(row.getCell(10));
        const onJobStatus = getCellValueAsString(row.getCell(11));
        const onJobDescription = getCellValueAsString(row.getCell(12));

        if (iqama && name) {
          let finalDeliId = deliId ? deliId.trim() : '';
          if (finalDeliId.startsWith('DL')) {
            finalDeliId = finalDeliId.substring(2);
          }
          if (!finalDeliId) {
            const iqamaStr = iqama.trim();
            const last6 = iqamaStr.slice(-6);
            if (last6.length < 6) {
              finalDeliId = last6;
            } else if (last6[0] === '0') {
              finalDeliId = iqamaStr.slice(-5);
            } else {
              finalDeliId = last6;
            }
          }

          importedPeople.push({
            name: name,
            position: position,
            iqama: iqama,
            deliId: finalDeliId,
            passport: passport,
            nationality: nationality,
            company: company,
            department: department,
            project: project,
            entryDate: entryDate || new Date().toISOString().split('T')[0],
            onJobStatus: onJobStatus === 'Off' ? 'Off' : 'On',
            onJobDescription: onJobDescription
          });
        }
      });

      if (importedPeople.length === 0) {
        addToast('未解析出有效人员数据！', 'error');
        return;
      }

      onImportPersonnel(importedPeople);
      addToast(`批量合并导入成功，共处理 ${importedPeople.length} 条人员档案`, 'success');
    } catch (error) {
      console.error(error);
      addToast('解析 Excel 失败，请检查文件格式！', 'error');
    }
    e.target.value = ''; // 清空 file input
  };

  // 筛选与搜索状态
  const [searchTerm, setSearchTerm] = useState('');
  const [filterProject, setFilterProject] = useState('All');
  const [filterCompany, setFilterCompany] = useState('All');
  const [filterDept, setFilterDept] = useState('All');
  const [filterStatus, setFilterStatus] = useState('All');
  
  // 排序状态
  const [sortField, setSortField] = useState('entryDate');
  const [sortDirection, setSortDirection] = useState('desc');

  // 新建人员弹窗状态
  const [isModalOpen, setIsModalOpen] = useState(false);
  const [newPerson, setNewPerson] = useState({
    name: '',
    position: '',
    iqama: '',
    deliId: '',
    passport: '',
    nationality: '',
    company: '',
    department: '',
    project: '',
    entryDate: new Date().toISOString().split('T')[0],
    onJobStatus: 'On',
    onJobDescription: ''
  });

  // 编辑状态（双击编辑）
  const [editingCell, setEditingCell] = useState(null); // { iqama, field }
  const [editValue, setEditValue] = useState('');

  // 动态获取下拉过滤的唯一种类列表
  const projects = useMemo(() => {
    const list = personnelList.map(p => p.project).filter(Boolean);
    return ['All', ...new Set(list)];
  }, [personnelList]);

  const companies = useMemo(() => {
    const list = personnelList.map(p => p.company).filter(Boolean);
    return ['All', ...new Set(list)];
  }, [personnelList]);

  const departments = useMemo(() => {
    const list = personnelList.map(p => p.department).filter(Boolean);
    return ['All', ...new Set(list)];
  }, [personnelList]);

  // 统计指标数据
  const stats = useMemo(() => {
    const total = personnelList.length;
    const active = personnelList.filter(p => p.onJobStatus === 'On').length;
    const off = total - active;
    const projectCount = new Set(personnelList.map(p => p.project).filter(Boolean)).size;
    return { total, active, off, projectCount };
  }, [personnelList]);

  // 排序控制
  const handleSort = (field) => {
    if (sortField === field) {
      setSortDirection(sortDirection === 'asc' ? 'desc' : 'asc');
    } else {
      setSortField(field);
      setSortDirection('asc');
    }
  };

  // 过滤和排序后的最终列表
  const filteredAndSortedList = useMemo(() => {
    return personnelList
      .filter(person => {
        // 模糊搜索：匹配姓名、IQAMA、护照
        const matchesSearch = 
          (person.name || '').toLowerCase().includes(searchTerm.toLowerCase()) ||
          (person.iqama || '').toLowerCase().includes(searchTerm.toLowerCase()) ||
          (person.passport || '').toLowerCase().includes(searchTerm.toLowerCase()) ||
          (person.nationality || '').toLowerCase().includes(searchTerm.toLowerCase());

        const matchesProject = filterProject === 'All' || person.project === filterProject;
        const matchesCompany = filterCompany === 'All' || person.company === filterCompany;
        const matchesDept = filterDept === 'All' || person.department === filterDept;
        const matchesStatus = filterStatus === 'All' || person.onJobStatus === filterStatus;

        return matchesSearch && matchesProject && matchesCompany && matchesDept && matchesStatus;
      })
      .sort((a, b) => {
        let valA = a[sortField] || '';
        let valB = b[sortField] || '';

        if (typeof valA === 'string') valA = valA.toLowerCase();
        if (typeof valB === 'string') valB = valB.toLowerCase();

        if (valA < valB) return sortDirection === 'asc' ? -1 : 1;
        if (valA > valB) return sortDirection === 'asc' ? 1 : -1;
        return 0;
      });
  }, [personnelList, searchTerm, filterProject, filterCompany, filterDept, filterStatus, sortField, sortDirection]);

  // 处理双击进入编辑
  const handleDoubleClick = (iqama, field, currentValue) => {
    if (!isLoggedIn) {
      addToast('您当前处于只读模式，请先登录管理员账号！', 'warning');
      onRequireLogin();
      return;
    }
    setEditingCell({ iqama, field });
    setEditValue(currentValue || '');
  };

  // 处理保存行内编辑
  const handleSaveCell = (iqama, field) => {
    const person = personnelList.find(p => p.iqama === iqama);
    if (!person) return;
    
    let updatedValue = editValue.trim();
    
    // IQAMA 唯一且必填校验
    if (field === 'iqama') {
      if (!updatedValue) {
        addToast('IQAMA 不能为空！', 'error');
        setEditingCell(null);
        return;
      }
      if (updatedValue !== iqama && personnelList.some(p => p.iqama === updatedValue)) {
        addToast('此 IQAMA 已存在，不能重复！', 'error');
        setEditingCell(null);
        return;
      }
    }

    // Deli ID 自愈填充：若被删空，自动应用 IQAMA 规则生成
    if (field === 'deliId') {
      if (updatedValue.startsWith('DL')) {
        updatedValue = updatedValue.substring(2);
      }
      if (!updatedValue) {
        const targetIqama = iqama.trim();
        const last6 = targetIqama.slice(-6);
        if (last6.length < 6) {
          updatedValue = last6;
        } else if (last6[0] === '0') {
          updatedValue = targetIqama.slice(-5);
        } else {
          updatedValue = last6;
        }
        addToast('Deli ID 不能为空，已自动根据 IQAMA 规则为您生成！', 'info');
      }
    }

    if (person[field] !== updatedValue) {
      onUpdatePersonnel(iqama, { [field]: updatedValue });
      addToast('数据修改已保存，并已记录日志', 'success');
    }
    setEditingCell(null);
  };

  // 新增人员提交
  const handleAddSubmit = (e) => {
    e.preventDefault();
    if (!newPerson.iqama.trim()) {
      addToast('IQAMA 为必填项！', 'error');
      return;
    }
    if (personnelList.some(p => p.iqama === newPerson.iqama.trim())) {
      addToast('IQAMA 已存在，请勿重复添加！', 'error');
      return;
    }

    const targetIqama = newPerson.iqama.trim();
    let targetDeliId = (newPerson.deliId || '').trim();
    if (targetDeliId.startsWith('DL')) {
      targetDeliId = targetDeliId.substring(2);
    }
    if (!targetDeliId && targetIqama) {
      const last6 = targetIqama.slice(-6);
      if (last6.length < 6) {
        targetDeliId = last6;
      } else if (last6[0] === '0') {
        targetDeliId = targetIqama.slice(-5);
      } else {
        targetDeliId = last6;
      }
    }

    onAddPersonnel({
      ...newPerson,
      iqama: targetIqama,
      name: newPerson.name.trim(),
      deliId: targetDeliId,
      passport: newPerson.passport.trim()
    });

    addToast('人员添加成功！', 'success');
    setIsModalOpen(false);
    // 重置表单
    setNewPerson({
      name: '',
      position: '',
      iqama: '',
      deliId: '',
      passport: '',
      nationality: '',
      company: '',
      department: '',
      project: '',
      entryDate: new Date().toISOString().split('T')[0],
      onJobStatus: 'On',
      onJobDescription: ''
    });
  };

  // 导出 Excel 逻辑
  const exportToExcel = async () => {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('人员总览');

    // 1. 设置表头与列信息
    worksheet.columns = [
      { header: '姓名 (Name)', key: 'name', width: 15 },
      { header: '职位 (Position)', key: 'position', width: 15 },
      { header: 'IQAMA', key: 'iqama', width: 20 },
      { header: 'Deli ID', key: 'deliId', width: 15 },
      { header: '护照号 (Passport)', key: 'passport', width: 20 },
      { header: '国籍 (Nationality)', key: 'nationality', width: 15 },
      { header: '公司 (Company)', key: 'company', width: 20 },
      { header: '部门 (Department)', key: 'department', width: 15 },
      { header: '当前项目 (Project)', key: 'project', width: 20 },
      { header: '入场时间 (Entry Date)', key: 'entryDate', width: 15 },
      { header: '在职状态 (On Job Status)', key: 'onJobStatus', width: 15 },
      { header: '异动/退场说明 (On Job Description)', key: 'onJobDescription', width: 35 }
    ];

    // 2. 填充数据
    filteredAndSortedList.forEach(item => {
      worksheet.addRow({
        name: item.name || '',
        position: item.position || '',
        iqama: item.iqama || '',
        deliId: item.deliId || '',
        passport: item.passport || '',
        nationality: item.nationality || '',
        company: item.company || '',
        department: item.department || '',
        project: item.project || '',
        entryDate: item.entryDate || '',
        onJobStatus: item.onJobStatus || '',
        onJobDescription: item.onJobDescription || ''
      });
    });

    // 3. 应用样式要求 (首行加粗，浅色背景表头，冻结首行，加网格线，列宽自适应，包含导出时间)
    worksheet.views = [{ state: 'frozen', ySplit: 1 }];

    const headerRow = worksheet.getRow(1);
    headerRow.height = 24;
    headerRow.eachCell((cell) => {
      // 字体加粗
      cell.font = { name: 'Microsoft YaHei', bold: true, size: 10, color: { argb: 'FF333333' } };
      // 浅色表头背景
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FFD0E2EC' } // 浅蓝灰
      };
      // 居中对齐
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
      // 边框
      cell.border = {
        top: { style: 'thin', color: { argb: 'FFCCCCCC' } },
        bottom: { style: 'medium', color: { argb: 'FF999999' } },
        left: { style: 'thin', color: { argb: 'FFCCCCCC' } },
        right: { style: 'thin', color: { argb: 'FFCCCCCC' } }
      };
    });

    // 设置数据行格式
    worksheet.eachRow((row, rowNumber) => {
      if (rowNumber === 1) return; // 跳过表头
      row.height = 20;
      row.eachCell((cell) => {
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

    // 4. 自适应列宽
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

    // 5. 在表格后追加导出时间与作者信息
    const exportTime = new Date().toLocaleString('zh-CN', { timeZone: 'Asia/Riyadh' }) || new Date().toLocaleString();
    worksheet.addRow([]); // 空一行
    const footerRow = worksheet.addRow([`导出时间: ${exportTime} (沙特时间) | 数据范围: ${filterProject === 'All' ? '全部项目' : filterProject}`]);
    footerRow.getCell(1).font = { name: 'Microsoft YaHei', italic: true, size: 9, color: { argb: 'FF888888' } };
    worksheet.mergeCells(`A${footerRow.number}:K${footerRow.number}`);

    // 写文件
    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = `光伏项目人员表_${new Date().toISOString().split('T')[0]}.xlsx`;
    link.click();
    addToast('Excel 导出成功', 'success');
  };

  return (
    <div>
      {/* 头部状态 */}
      <div className="header-bar">
        <h1 className="page-title">人员数据库 (Personnel Database)</h1>
        <div className="header-actions">
          <button className="btn btn-secondary" onClick={downloadImportTemplate} title="下载批量导入的规范模板">
            <Download size={16} />
            下载导入模板
          </button>
          <button 
            className={`btn ${isLoggedIn ? 'btn-secondary' : 'btn-secondary btn-locked'}`} 
            onClick={isLoggedIn ? () => importInputRef.current?.click() : onRequireLogin} 
            title={isLoggedIn ? "批量上传初始人员库" : "请先登录管理员账号以导入人员 Excel"}
          >
            {isLoggedIn ? <Upload size={16} /> : <Lock size={16} />}
            导入人员 Excel
          </button>
          <input
            type="file"
            ref={importInputRef}
            style={{ display: 'none' }}
            accept=".xlsx, .xls"
            onChange={handleImportExcel}
          />
          <button 
            className={`btn ${isLoggedIn ? 'btn-danger' : 'btn-danger btn-locked'}`} 
            onClick={isLoggedIn ? () => setIsOffModalOpen(true) : onRequireLogin} 
            title={isLoggedIn ? "统一办理在职人员退场登记" : "请先登录管理员账号以办理退场"}
          >
            {isLoggedIn ? <UserMinus size={16} /> : <Lock size={16} />}
            人员退场
          </button>
          <button className="btn btn-secondary" onClick={exportToExcel}>
            <FileSpreadsheet size={16} />
            导出 Excel
          </button>
          <button 
            className={`btn ${isLoggedIn ? 'btn-primary' : 'btn-primary btn-locked'}`} 
            onClick={isLoggedIn ? () => setIsModalOpen(true) : onRequireLogin}
          >
            {isLoggedIn ? <UserPlus size={16} /> : <Lock size={16} />}
            新增人员
          </button>
        </div>
      </div>

      {/* 统计看板卡片 */}
      <div className="stats-grid">
        <div className="card stat-card">
          <div>
            <div className="stat-title">总录入人数</div>
            <div className="stat-value">{stats.total}</div>
          </div>
          <div className="stat-icon-wrapper" style={{ backgroundColor: 'var(--color-primary)' }}>
            <Users size={22} />
          </div>
        </div>

        <div className="card stat-card">
          <div>
            <div className="stat-title">当前在职人员 (On)</div>
            <div className="stat-value">{stats.active}</div>
          </div>
          <div className="stat-icon-wrapper" style={{ backgroundColor: 'var(--color-success)' }}>
            <UserCheck size={22} />
          </div>
        </div>

        <div className="card stat-card">
          <div>
            <div className="stat-title">已退场人员 (Off)</div>
            <div className="stat-value">{stats.off}</div>
          </div>
          <div className="stat-icon-wrapper" style={{ backgroundColor: 'var(--color-danger)' }}>
            <UserX size={22} />
          </div>
        </div>

        <div className="card stat-card">
          <div>
            <div className="stat-title">覆盖项目数</div>
            <div className="stat-value">{stats.projectCount}</div>
          </div>
          <div className="stat-icon-wrapper" style={{ backgroundColor: 'var(--color-accent)' }}>
            <Briefcase size={22} />
          </div>
        </div>
      </div>

      {/* 筛选过滤工具栏 */}
      <div className="card" style={{ padding: '16px 20px', marginBottom: '20px' }}>
        <div className="toolbar">
          <div className="toolbar-left">
            <div className="search-input-wrapper">
              <Search className="search-icon" size={16} />
              <input
                type="text"
                placeholder="搜索姓名、IQAMA、护照或国籍..."
                className="search-input"
                value={searchTerm}
                onChange={(e) => setSearchTerm(e.target.value)}
              />
            </div>

            <select 
              className="filter-select" 
              value={filterProject} 
              onChange={(e) => setFilterProject(e.target.value)}
            >
              <option value="All">所有项目 ({projects.length - 1})</option>
              {projects.filter(p => p !== 'All').map(p => (
                <option key={p} value={p}>{p}</option>
              ))}
            </select>

            <select 
              className="filter-select" 
              value={filterCompany} 
              onChange={(e) => setFilterCompany(e.target.value)}
            >
              <option value="All">所有公司 ({companies.length - 1})</option>
              {companies.filter(c => c !== 'All').map(c => (
                <option key={c} value={c}>{c}</option>
              ))}
            </select>

            <select 
              className="filter-select" 
              value={filterDept} 
              onChange={(e) => setFilterDept(e.target.value)}
            >
              <option value="All">所有部门 ({departments.length - 1})</option>
              {departments.filter(d => d !== 'All').map(d => (
                <option key={d} value={d}>{d}</option>
              ))}
            </select>

            <select 
              className="filter-select" 
              value={filterStatus} 
              onChange={(e) => setFilterStatus(e.target.value)}
            >
              <option value="All">所有状态</option>
              <option value="On">在职 (On)</option>
              <option value="Off">退场 (Off)</option>
            </select>
          </div>

          <div className="toolbar-right">
            <span style={{ fontSize: '12px', color: 'var(--text-secondary)' }}>
              已筛选出 <strong>{filteredAndSortedList.length}</strong> 条记录
            </span>
          </div>
        </div>
      </div>

      {/* 数据表格卡片 */}
      <div className="card" style={{ padding: '0px', overflow: 'hidden' }}>
        <div className="table-container" style={{ margin: '0', borderRadius: '0', border: 'none', overflowX: 'auto', overflowY: 'auto', maxHeight: '65vh', position: 'relative' }}>
          <table className="data-table table-striped">
            <thead>
              <tr>
                <th 
                  onClick={() => handleSort('name')} 
                  className="sticky-col"
                  style={{ cursor: 'pointer' }}
                >
                  姓名 {sortField === 'name' ? (sortDirection === 'asc' ? '▲' : '▼') : ''}
                </th>
                <th onClick={() => handleSort('position')} style={{ cursor: 'pointer' }}>
                  职位 {sortField === 'position' ? (sortDirection === 'asc' ? '▲' : '▼') : ''}
                </th>
                <th onClick={() => handleSort('iqama')} style={{ cursor: 'pointer' }}>
                  IQAMA {sortField === 'iqama' ? (sortDirection === 'asc' ? '▲' : '▼') : ''}
                </th>
                <th onClick={() => handleSort('deliId')} style={{ cursor: 'pointer' }}>
                  Deli ID {sortField === 'deliId' ? (sortDirection === 'asc' ? '▲' : '▼') : ''}
                </th>
                <th onClick={() => handleSort('passport')} style={{ cursor: 'pointer' }}>
                  护照号 {sortField === 'passport' ? (sortDirection === 'asc' ? '▲' : '▼') : ''}
                </th>
                <th onClick={() => handleSort('nationality')} style={{ cursor: 'pointer' }}>
                  国籍 {sortField === 'nationality' ? (sortDirection === 'asc' ? '▲' : '▼') : ''}
                </th>
                <th onClick={() => handleSort('company')} style={{ cursor: 'pointer' }}>
                  公司 {sortField === 'company' ? (sortDirection === 'asc' ? '▲' : '▼') : ''}
                </th>
                <th onClick={() => handleSort('department')} style={{ cursor: 'pointer' }}>
                  部门 {sortField === 'department' ? (sortDirection === 'asc' ? '▲' : '▼') : ''}
                </th>
                <th onClick={() => handleSort('project')} style={{ cursor: 'pointer' }}>
                  当前项目 {sortField === 'project' ? (sortDirection === 'asc' ? '▲' : '▼') : ''}
                </th>
                <th onClick={() => handleSort('entryDate')} style={{ cursor: 'pointer' }}>
                  入场日期 {sortField === 'entryDate' ? (sortDirection === 'asc' ? '▲' : '▼') : ''}
                </th>
                <th onClick={() => handleSort('onJobStatus')} style={{ cursor: 'pointer' }}>
                  在职状态 {sortField === 'onJobStatus' ? (sortDirection === 'asc' ? '▲' : '▼') : ''}
                </th>
                <th>异动/退场说明</th>
                <th style={{ textAlign: 'center' }}>操作</th>
              </tr>
            </thead>
            <tbody>
              {filteredAndSortedList.length === 0 ? (
                <tr>
                  <td colSpan="12" style={{ textAlign: 'center', padding: '32px', color: 'var(--text-muted)' }}>
                    暂无符合过滤条件的人员数据
                  </td>
                </tr>
              ) : (
                filteredAndSortedList.map((person) => {
                  const isEditing = (field) => editingCell && editingCell.iqama === person.iqama && editingCell.field === field;

                  // 渲染单元格，双击即可行内编辑
                  const renderCell = (field, type = 'text', selectOptions = []) => {
                    const value = person[field];
                    const isSticky = field === 'name';
                    const cellClass = isSticky ? 'sticky-col' : '';

                    if (isEditing(field)) {
                      if (type === 'select') {
                        return (
                          <td className={cellClass}>
                            <select
                              className="cell-input"
                              value={editValue}
                              onChange={(e) => setEditValue(e.target.value)}
                              onBlur={() => handleSaveCell(person.iqama, field)}
                              autoFocus
                            >
                              {selectOptions.map(opt => (
                                <option key={opt} value={opt}>{opt}</option>
                              ))}
                            </select>
                          </td>
                        );
                      }
                      return (
                        <td className={cellClass}>
                          <input
                            type={type}
                            className="cell-input"
                            value={editValue}
                            onChange={(e) => setEditValue(e.target.value)}
                            onBlur={() => handleSaveCell(person.iqama, field)}
                            onKeyDown={(e) => {
                              if (e.key === 'Enter') handleSaveCell(person.iqama, field);
                              if (e.key === 'Escape') setEditingCell(null);
                            }}
                            autoFocus
                          />
                        </td>
                      );
                    }

                    // 状态徽章渲染
                    if (field === 'onJobStatus') {
                      return (
                        <td 
                          className={`editable-cell ${cellClass}`.trim()}
                          onDoubleClick={() => handleDoubleClick(person.iqama, field, value)}
                        >
                          <span className={`badge ${value === 'On' ? 'badge-on' : 'badge-off'}`}>
                            {value === 'On' ? '在职' : '退场'}
                          </span>
                        </td>
                      );
                    }

                    return (
                      <td 
                        className={`editable-cell ${cellClass}`.trim()}
                        onDoubleClick={() => handleDoubleClick(person.iqama, field, value)}
                      >
                        {value || <span style={{ color: 'var(--text-muted)', fontStyle: 'italic' }}>-</span>}
                      </td>
                    );
                  };

                  return (
                    <tr key={person.iqama}>
                      {renderCell('name')}
                      {renderCell('position')}
                      {renderCell('iqama')}
                      {renderCell('deliId')}
                      {renderCell('passport')}
                      {renderCell('nationality')}
                      {renderCell('company')}
                      {renderCell('department')}
                      {renderCell('project')}
                      {renderCell('entryDate', 'date')}
                      {renderCell('onJobStatus', 'select', ['On', 'Off'])}
                      {renderCell('onJobDescription')}
                      <td style={{ textAlign: 'center' }}>
                        <button 
                          className="btn btn-secondary btn-sm" 
                          style={{ color: 'var(--color-danger)', border: 'none', background: 'none', padding: '4px' }}
                          onClick={() => {
                            if (window.confirm(`确定要删除人员：${person.name} 吗？此操作无法恢复，且会记录审计日志！`)) {
                              onDeletePersonnel(person.iqama);
                              addToast('人员已成功删除！', 'success');
                            }
                          }}
                          title="删除该员工"
                        >
                          <Trash2 size={15} />
                        </button>
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
        <div style={{ padding: '12px 24px', fontSize: '11px', color: 'var(--text-muted)', borderTop: '1px solid var(--border-color)', backgroundColor: 'var(--bg-main)' }}>
          💡 操作小贴士：双击表格任意单元格可实现“行内即时编辑”，失焦或回车即可保存更新并产生审计日志。
        </div>
      </div>

      {/* 新增人员 Modal */}
      {isModalOpen && (
        <div className="modal-overlay">
          <div className="modal-content" style={{ width: '600px' }}>
            <div className="modal-header">
              <h3 className="modal-title">新增人员信息</h3>
              <button className="modal-close" onClick={() => setIsModalOpen(false)}>
                <X size={18} />
              </button>
            </div>
            
            <form onSubmit={handleAddSubmit}>
              <div className="modal-body" style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                <div className="form-group" style={{ gridColumn: 'span 2' }}>
                  <label className="form-label">姓名 *</label>
                  <input
                    type="text"
                    className="form-input"
                    placeholder="例如：Muhammad Ali"
                    style={{ paddingLeft: '14px' }}
                    value={newPerson.name}
                    onChange={(e) => setNewPerson({...newPerson, name: e.target.value})}
                    required
                  />
                </div>

                <div className="form-group">
                  <label className="form-label">IQAMA 号 (唯一) *</label>
                  <input
                    type="text"
                    className="form-input"
                    placeholder="唯一识别码，必填"
                    style={{ paddingLeft: '14px' }}
                    value={newPerson.iqama}
                    onChange={(e) => setNewPerson({...newPerson, iqama: e.target.value})}
                    required
                  />
                </div>

                <div className="form-group">
                  <label className="form-label">Deli ID</label>
                  <input
                    type="text"
                    className="form-input"
                    placeholder="例如：DL10091"
                    style={{ paddingLeft: '14px' }}
                    value={newPerson.deliId || ''}
                    onChange={(e) => setNewPerson({...newPerson, deliId: e.target.value})}
                  />
                </div>

                <div className="form-group">
                  <label className="form-label">护照号 (Passport)</label>
                  <input
                    type="text"
                    className="form-input"
                    placeholder="辅助字段"
                    style={{ paddingLeft: '14px' }}
                    value={newPerson.passport}
                    onChange={(e) => setNewPerson({...newPerson, passport: e.target.value})}
                  />
                </div>

                <div className="form-group">
                  <label className="form-label">职位 (Position)</label>
                  <input
                    type="text"
                    className="form-input"
                    placeholder="例如：Civil Engineer"
                    style={{ paddingLeft: '14px' }}
                    value={newPerson.position}
                    onChange={(e) => setNewPerson({...newPerson, position: e.target.value})}
                  />
                </div>

                <div className="form-group">
                  <label className="form-label">国籍 (Nationality)</label>
                  <input
                    type="text"
                    className="form-input"
                    placeholder="例如：Saudi / India"
                    style={{ paddingLeft: '14px' }}
                    value={newPerson.nationality}
                    onChange={(e) => setNewPerson({...newPerson, nationality: e.target.value})}
                  />
                </div>

                <div className="form-group">
                  <label className="form-label">所属公司 (Company)</label>
                  <input
                    type="text"
                    className="form-input"
                    placeholder="例如：GEPEC / Subcontractor A"
                    style={{ paddingLeft: '14px' }}
                    value={newPerson.company}
                    onChange={(e) => setNewPerson({...newPerson, company: e.target.value})}
                  />
                </div>

                <div className="form-group">
                  <label className="form-label">所属部门 (Department)</label>
                  <select
                    className="filter-select"
                    style={{ width: '100%', padding: '12px' }}
                    value={newPerson.department}
                    onChange={(e) => setNewPerson({...newPerson, department: e.target.value})}
                  >
                    <option value="">选择部门</option>
                    <option value="HSE">HSE</option>
                    <option value="QAQC">QAQC</option>
                    <option value="Procurement">Procurement</option>
                    <option value="Admin">Admin</option>
                    <option value="Civil">Civil</option>
                    <option value="Electrical">Electrical</option>
                    <option value="Mechanical">Mechanical</option>
                    <option value="Comprehensive">Comprehensive</option>
                    <option value="Substation">Substation</option>
                  </select>
                </div>

                <div className="form-group">
                  <label className="form-label">分配项目 (Project)</label>
                  <input
                    type="text"
                    className="form-input"
                    placeholder="例如：阿尔舒巴赫光伏项目"
                    style={{ paddingLeft: '14px' }}
                    value={newPerson.project}
                    onChange={(e) => setNewPerson({...newPerson, project: e.target.value})}
                  />
                </div>

                <div className="form-group">
                  <label className="form-label">入场时间</label>
                  <input
                    type="date"
                    className="form-input"
                    style={{ paddingLeft: '14px' }}
                    value={newPerson.entryDate}
                    onChange={(e) => setNewPerson({...newPerson, entryDate: e.target.value})}
                  />
                </div>

                <div className="form-group">
                  <label className="form-label">在职状态</label>
                  <select
                    className="filter-select"
                    style={{ width: '100%', padding: '12px' }}
                    value={newPerson.onJobStatus}
                    onChange={(e) => setNewPerson({...newPerson, onJobStatus: e.target.value})}
                  >
                    <option value="On">在职 (On)</option>
                    <option value="Off">退场 (Off)</option>
                  </select>
                </div>

                <div className="form-group" style={{ gridColumn: 'span 2' }}>
                  <label className="form-label">异动/退场说明</label>
                  <textarea
                    className="form-input"
                    placeholder="在退场或调离时录入说明"
                    style={{ paddingLeft: '14px', height: '60px', resize: 'none' }}
                    value={newPerson.onJobDescription}
                    onChange={(e) => setNewPerson({...newPerson, onJobDescription: e.target.value})}
                  />
                </div>
              </div>
              
              <div className="modal-footer">
                <button type="button" className="btn btn-secondary" onClick={() => setIsModalOpen(false)}>
                  取消
                </button>
                <button type="submit" className="btn btn-primary">
                  保存人员
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
      {/* 人员退场 Modal */}
      {isOffModalOpen && (
        <div className="modal-overlay">
          <div className="modal-content" style={{ width: '500px' }}>
            <div className="modal-header">
              <h3 className="modal-title">在职人员退场登记</h3>
              <button className="modal-close" onClick={() => setIsOffModalOpen(false)}>
                <X size={18} />
              </button>
            </div>
            
            <form onSubmit={handleOffSubmit}>
              <div className="modal-body" style={{ display: 'flex', flexDirection: 'column', gap: '16px' }}>
                <div className="form-group" style={{ marginBottom: '0' }}>
                  <label className="form-label">搜索并选择员工 *</label>
                  <input
                    type="text"
                    placeholder="输入姓名或 IQAMA 快捷搜索..."
                    className="form-input"
                    style={{ paddingLeft: '14px', marginBottom: '8px' }}
                    value={offSearchTerm}
                    onChange={(e) => setOffSearchTerm(e.target.value)}
                  />
                  <select
                    className="filter-select"
                    style={{ width: '100%', padding: '10px' }}
                    value={offForm.iqama}
                    onChange={(e) => setOffForm({ ...offForm, iqama: e.target.value })}
                    required
                  >
                    <option value="">-- 请选择退场人员 (当前在职 {activePersonnel.length} 人) --</option>
                    {filteredActivePersonnel.map(p => (
                      <option key={p.iqama} value={p.iqama}>
                        {p.name} (IQAMA: {p.iqama}) - {p.position} | {p.project}
                      </option>
                    ))}
                  </select>
                </div>

                <div className="form-group">
                  <label className="form-label">退场去向项目/状态 *</label>
                  <input
                    type="text"
                    className="form-input"
                    placeholder="例如：“退场”或去往的其它项目名称"
                    style={{ paddingLeft: '14px' }}
                    value={offForm.destinationProject}
                    onChange={(e) => setOffForm({ ...offForm, destinationProject: e.target.value })}
                    required
                  />
                </div>

                <div className="form-group">
                  <label className="form-label">退场时间 *</label>
                  <input
                    type="date"
                    className="form-input"
                    style={{ paddingLeft: '14px' }}
                    value={offForm.offDate}
                    onChange={(e) => setOffForm({ ...offForm, offDate: e.target.value })}
                    required
                  />
                </div>

                <div className="form-group">
                  <label className="form-label">说明 (On Job Description 追加备注)</label>
                  <textarea
                    className="form-input"
                    placeholder="填写退场说明，系统将自动追加到档案描述中"
                    style={{ paddingLeft: '14px', height: '60px', resize: 'none' }}
                    value={offForm.description}
                    onChange={(e) => setOffForm({ ...offForm, description: e.target.value })}
                  />
                </div>
              </div>
              
              <div className="modal-footer">
                <button type="button" className="btn btn-secondary" onClick={() => setIsOffModalOpen(false)}>
                  取消
                </button>
                <button type="submit" className="btn btn-danger">
                  确认退场
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
}
