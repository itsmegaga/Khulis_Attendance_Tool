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
  Briefcase
} from 'lucide-react';
import ExcelJS from 'exceljs';

export default function PersonnelList({ 
  personnelList, 
  onAddPersonnel, 
  onUpdatePersonnel, 
  onDeletePersonnel,
  addToast
}) {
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

    onAddPersonnel({
      ...newPerson,
      iqama: newPerson.iqama.trim(),
      name: newPerson.name.trim(),
      passport: newPerson.passport.trim()
    });

    addToast('人员添加成功！', 'success');
    setIsModalOpen(false);
    // 重置表单
    setNewPerson({
      name: '',
      position: '',
      iqama: '',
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
          <button className="btn btn-secondary" onClick={exportToExcel}>
            <FileSpreadsheet size={16} />
            导出 Excel
          </button>
          <button className="btn btn-primary" onClick={() => setIsModalOpen(true)}>
            <UserPlus size={16} />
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
        <div className="table-container" style={{ margin: '0', borderRadius: '0', border: 'none' }}>
          <table className="data-table table-striped">
            <thead>
              <tr>
                <th onClick={() => handleSort('name')} style={{ cursor: 'pointer' }}>
                  姓名 {sortField === 'name' ? (sortDirection === 'asc' ? '▲' : '▼') : ''}
                </th>
                <th onClick={() => handleSort('position')} style={{ cursor: 'pointer' }}>
                  职位 {sortField === 'position' ? (sortDirection === 'asc' ? '▲' : '▼') : ''}
                </th>
                <th onClick={() => handleSort('iqama')} style={{ cursor: 'pointer' }}>
                  IQAMA {sortField === 'iqama' ? (sortDirection === 'asc' ? '▲' : '▼') : ''}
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
                  <td colSpan="11" style={{ textAlign: 'center', padding: '32px', color: 'var(--text-muted)' }}>
                    暂无符合过滤条件的人员数据
                  </td>
                </tr>
              ) : (
                filteredAndSortedList.map((person) => {
                  const isEditing = (field) => editingCell && editingCell.iqama === person.iqama && editingCell.field === field;

                  // 渲染单元格，双击即可行内编辑
                  const renderCell = (field, type = 'text', selectOptions = []) => {
                    const value = person[field];
                    if (isEditing(field)) {
                      if (type === 'select') {
                        return (
                          <td>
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
                        <td>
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
                          className="editable-cell" 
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
                        className="editable-cell" 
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
                    <option value="安全部">安全部</option>
                    <option value="质环部">质环部</option>
                    <option value="物资部">物资部</option>
                    <option value="综合部">综合部</option>
                    <option value="土建工区">土建工区</option>
                    <option value="电气工区">电气工区</option>
                    <option value="机务工区">机务工区</option>
                    <option value="综合工区">综合工区</option>
                    <option value="升压站">升压站</option>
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
    </div>
  );
}
