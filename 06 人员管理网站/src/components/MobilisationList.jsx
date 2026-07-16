import React, { useState, useMemo } from 'react';
import { 
  ShieldCheck, 
  Upload, 
  Search, 
  Trash2, 
  FileSpreadsheet, 
  ArrowUpDown,
  BookOpen,
  Lock
} from 'lucide-react';
import ExcelJS from 'exceljs';

const DEPARTMENTS = [
  'HSE', 'QAQC', 'Procurement', 'Admin', 'Civil', 'Electrical', 'Mechanical', 'Comprehensive', 'Substation'
];

export default function MobilisationList({ 
  mobilisationList, 
  personnelList = [],
  isLoggedIn,
  onRequireLogin,
  onUpdateMobilisation,
  addToast 
}) {
  const [searchQuery, setSearchQuery] = useState('');
  const [statusFilter, setStatusFilter] = useState('All'); // All | Pending | Synced
  const [sortField, setSortField] = useState('name');
  const [sortDirection, setSortDirection] = useState('asc');
  const [isDragOver, setIsDragOver] = useState(false);
  
  // 行内编辑状态
  const [editingCell, setEditingCell] = useState(null); // { iqama, field }
  const [editValue, setEditValue] = useState('');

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

  // 提取通用解析流
  const parseAndImportExcelFile = async (file) => {
    try {
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(file);
      const worksheet = workbook.worksheets[0];

      // 公司清洗函数
      const cleanCompanyName = (companyStr) => {
        if (!companyStr) return '';
        const trimmed = companyStr.trim();
        // 匹配类似于 GPEC -MJC, GPEC-MJC, GPEC - MJC, GPEC MJC 等格式，直接提取 MJC
        if (/^GPEC\s*[-\s]*MJC$/i.test(trimmed)) {
          return 'MJC';
        }
        return trimmed;
      };

      let parsedPeople = [];
      worksheet.eachRow((row, rowNumber) => {
        // 数据从第 3 行开始 (第 1 行是总标题, 第 2 行是表头)
        if (rowNumber < 3) return;

        const name = getCellValueAsString(row.getCell(2));
        const rawCompany = getCellValueAsString(row.getCell(3));
        const company = cleanCompanyName(rawCompany);
        const position = getCellValueAsString(row.getCell(5));
        const iqama = getCellValueAsString(row.getCell(6));
        const passport = getCellValueAsString(row.getCell(8));
        const nationality = getCellValueAsString(row.getCell(11));
        const entryDate = getCellValueAsString(row.getCell(16));

        // 自动比对主人员库，检测是否重叠
        const existsInMainDB = (personnelList || []).some(dbP => dbP.iqama === iqama);

        if (iqama && name) {
          parsedPeople.push({
            name: name,
            company: company,
            position: position || 'Helper',
            iqama: iqama,
            passport: passport,
            nationality: nationality,
            entryDate: entryDate || new Date().toISOString().split('T')[0],
            department: '', // 动员清单无部门，留空由用户在暂存库中分配
            status: existsInMainDB ? 'Synced' : 'Pending', // 自动比对重叠
            syncNote: existsInMainDB ? '已存在于人员总账中' : '未关联'
          });
        }
      });

      if (parsedPeople.length === 0) {
        addToast('未解析出有效的安全培训人员数据，请检查 Excel 格式！', 'error');
        return;
      }

      // 合并去重逻辑 (基于 IQAMA)
      let countNew = 0;
      let countCovered = 0;
      let mergedList = [...mobilisationList];

      parsedPeople.forEach(newPerson => {
        const existingIndex = mergedList.findIndex(p => p.iqama === newPerson.iqama);
        const existsInMainDB = (personnelList || []).some(dbP => dbP.iqama === newPerson.iqama);
        const finalStatus = existsInMainDB ? 'Synced' : newPerson.status;
        const finalNote = existsInMainDB ? '已存在于人员总账中' : newPerson.syncNote;

        if (existingIndex !== -1) {
          const old = mergedList[existingIndex];
          mergedList[existingIndex] = {
            ...old,
            name: newPerson.name,
            company: newPerson.company,
            position: newPerson.position,
            passport: newPerson.passport,
            nationality: newPerson.nationality,
            entryDate: newPerson.entryDate,
            department: old.department || newPerson.department,
            status: finalStatus,
            syncNote: old.syncNote === '未关联' ? finalNote : old.syncNote
          };
          countCovered++;
        } else {
          mergedList.push({
            ...newPerson,
            status: finalStatus,
            syncNote: finalNote
          });
          countNew++;
        }
      });

      onUpdateMobilisation(mergedList);
      addToast(`导入完成！新增暂存人员 ${countNew} 名，覆盖更新 ${countCovered} 名。`, 'success');
    } catch (err) {
      console.error(err);
      addToast('文件解析失败，请检查是否为标准 Mobilisation List 模板！', 'error');
    }
  };

  const handleFileUpload = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    await parseAndImportExcelFile(file);
    e.target.value = ''; // 清空 file input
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

  // 单条删除
  const handleDeleteItem = (iqama) => {
    if (!isLoggedIn) {
      addToast('您当前处于只读模式，请先登录管理员账号！', 'warning');
      onRequireLogin();
      return;
    }
    if (window.confirm('确定要删除这名暂存人员的记录吗？')) {
      const newList = mobilisationList.filter(p => p.iqama !== iqama);
      onUpdateMobilisation(newList);
      addToast('已删除该暂存人员记录', 'info');
    }
  };

  // 排序
  const handleSort = (field) => {
    if (sortField === field) {
      setSortDirection(prev => (prev === 'asc' ? 'desc' : 'asc'));
    } else {
      setSortField(field);
      setSortDirection('asc');
    }
  };

  // 双击开始行内编辑
  const startEdit = (iqama, field, currentValue) => {
    if (!isLoggedIn) {
      addToast('您当前处于只读模式，请先登录管理员账号！', 'warning');
      onRequireLogin();
      return;
    }
    setEditingCell({ iqama, field });
    setEditValue(currentValue || '');
  };

  // 保存行内编辑
  const saveEdit = (iqama, field, directValue) => {
    if (!editingCell) return;
    const finalVal = (directValue !== undefined ? directValue : editValue).trim();

    const newList = mobilisationList.map(item => {
      if (item.iqama === iqama) {
        return { ...item, [field]: finalVal };
      }
      return item;
    });

    onUpdateMobilisation(newList);
    setEditingCell(null);
  };

  // 过滤和排序
  const filteredAndSortedList = useMemo(() => {
    let result = [...mobilisationList];

    // 状态过滤
    if (statusFilter !== 'All') {
      result = result.filter(p => p.status === statusFilter);
    }

    // 搜索过滤
    if (searchQuery.trim()) {
      const q = searchQuery.toLowerCase();
      result = result.filter(p => 
        p.name.toLowerCase().includes(q) || 
        p.iqama.includes(q) ||
        (p.passport && p.passport.includes(q))
      );
    }

    // 排序
    result.sort((a, b) => {
      let aVal = a[sortField] || '';
      let bVal = b[sortField] || '';

      if (typeof aVal === 'string') {
        return sortDirection === 'asc' 
          ? aVal.localeCompare(bVal, 'zh') 
          : bVal.localeCompare(aVal, 'zh');
      } else {
        return sortDirection === 'asc' ? aVal - bVal : bVal - aVal;
      }
    });

    return result;
  }, [mobilisationList, searchQuery, statusFilter, sortField, sortDirection]);

  const isEditing = (iqama, field) => editingCell && editingCell.iqama === iqama && editingCell.field === field;

  return (
    <div>
      {/* 头部标题 */}
      <div className="header-bar">
        <h1 className="page-title" style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
          <ShieldCheck size={26} style={{ color: 'var(--color-accent)' }} />
          <span>安全培训暂存库 (Safety Mobilisation Temp DB)</span>
        </h1>
      </div>

      {/* 主模块划分：上面是操作，下面是列表 */}
      <div className="dashboard-grid">
        {/* 左侧：文件导入动员清单 */}
        <div className="card">
          <h3 style={{ marginBottom: '12px', display: 'flex', alignItems: 'center', gap: '8px' }}>
            <FileSpreadsheet size={18} style={{ color: 'var(--color-primary)' }} />
            <span>安全培训清单导入</span>
          </h3>
          <p style={{ fontSize: '13px', color: 'var(--text-secondary)', marginBottom: '20px' }}>
            在此上传由安全部导出的 **GPEC - Mobilisation List.xlsx** 培训结果文件。系统会自动解析护照、国籍、入场时间等新人辅助信息并列入暂存库，用于与周度盘点做信息自动对齐闭环。
          </p>

          <div 
            className={`upload-zone ${isLoggedIn ? '' : 'upload-zone-locked'} ${isDragOver ? 'dragover' : ''}`}
            onClick={isLoggedIn ? () => document.getElementById('mob-file-input').click() : onRequireLogin}
            onDragOver={isLoggedIn ? handleDragOver : (e) => e.preventDefault()}
            onDragLeave={isLoggedIn ? handleDragLeave : undefined}
            onDrop={isLoggedIn ? handleDrop : undefined}
            style={isLoggedIn ? {} : { cursor: 'pointer' }}
          >
            {isLoggedIn ? (
              <Upload className="upload-icon" size={32} style={{ color: 'var(--color-accent)' }} />
            ) : (
              <Lock className="upload-icon" size={32} style={{ color: 'var(--text-muted)' }} />
            )}
            <div className="upload-text">
              {isLoggedIn ? '点击或拖拽上传 Mobilisation List Excel' : '管理员登录后可上传动员培训清单'}
            </div>
            <div className="upload-hint">
              {isLoggedIn ? '支持解析安全部标准的 16 列动员明细表' : '当前处于只读模式 🔒 (点击登录)'}
            </div>
          </div>
          <input
            id="mob-file-input"
            type="file"
            className="file-input"
            accept=".xlsx, .xls"
            onChange={handleFileUpload}
          />
        </div>

        {/* 右侧：说明机制看板 */}
        <div className="card" style={{ borderLeft: '3px solid var(--color-accent)' }}>
          <h3 style={{ marginBottom: '12px', display: 'flex', alignItems: 'center', gap: '8px' }}>
            <BookOpen size={18} style={{ color: 'var(--color-accent)' }} />
            <span>联动闭环逻辑说明</span>
          </h3>
          <ul style={{ fontSize: '13px', color: 'var(--text-secondary)', paddingLeft: '16px', lineHeight: '1.8' }}>
            <li>**数据导入**：管理员上传动员清单，根据 **IQAMA** 对比合并导入暂存库中，状态初始化为 `待入账`。</li>
            <li>**自动对齐**：周盘点中若发现 **新增新人**，盘点引擎会自动依 IQAMA 从本暂存库提取**护照号、国籍、公司、入场日期**进行自动补齐。</li>
            <li>**自动入账**：周度人员盘点批量同步到主人员库后，暂存库里匹配到的人员状态会自动变更为 `已入账`，并追加记录具体的同步日期。</li>
          </ul>
        </div>
      </div>

      {/* 数据列表与过滤 */}
      <div className="card">
        <div className="toolbar" style={{ marginBottom: '16px' }}>
          <div className="toolbar-left">
            <div className="search-input-wrapper">
              <Search className="search-icon" size={14} />
              <input
                type="text"
                placeholder="搜索姓名、IQAMA、护照号..."
                className="search-input"
                value={searchQuery}
                onChange={e => setSearchQuery(e.target.value)}
              />
            </div>
            
            <select
              className="filter-select"
              value={statusFilter}
              onChange={e => setStatusFilter(e.target.value)}
            >
              <option value="All">全部状态</option>
              <option value="Pending">待入账 (Pending)</option>
              <option value="Synced">已入账 (Synced)</option>
            </select>
          </div>

          <div className="toolbar-right">
            <span style={{ fontSize: '12px', color: 'var(--text-secondary)' }}>
              共暂存人员 <strong>{filteredAndSortedList.length}</strong> 人
            </span>
          </div>
        </div>

        {/* 数据展示表格 */}
        <div className="table-container" style={{ margin: '0' }}>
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
                  分配部门 {sortField === 'department' ? (sortDirection === 'asc' ? '▲' : '▼') : ''}
                </th>
                <th onClick={() => handleSort('entryDate')} style={{ cursor: 'pointer' }}>
                  入场时间 {sortField === 'entryDate' ? (sortDirection === 'asc' ? '▲' : '▼') : ''}
                </th>
                <th onClick={() => handleSort('status')} style={{ cursor: 'pointer' }}>
                  同步状态 {sortField === 'status' ? (sortDirection === 'asc' ? '▲' : '▼') : ''}
                </th>
                <th>同步状态说明</th>
                <th style={{ textAlign: 'center' }}>操作</th>
              </tr>
            </thead>
            <tbody>
              {filteredAndSortedList.length === 0 ? (
                <tr>
                  <td colSpan="11" style={{ textAlign: 'center', padding: '32px', color: 'var(--text-muted)' }}>
                    暂无符合条件的暂存人员数据
                  </td>
                </tr>
              ) : (
                filteredAndSortedList.map((item) => (
                  <tr key={item.iqama}>
                    {/* 姓名行内编辑 */}
                    <td 
                      className="editable-cell" 
                      onClick={() => startEdit(item.iqama, 'name', item.name)}
                    >
                      {isEditing(item.iqama, 'name') ? (
                        <input
                          className="cell-input"
                          value={editValue}
                          onChange={e => setEditValue(e.target.value)}
                          onBlur={() => saveEdit(item.iqama, 'name')}
                          onKeyDown={e => e.key === 'Enter' && saveEdit(item.iqama, 'name')}
                          autoFocus
                        />
                      ) : (
                        item.name
                      )}
                    </td>
                    
                    {/* 职位行内编辑 */}
                    <td 
                      className="editable-cell" 
                      onClick={() => startEdit(item.iqama, 'position', item.position)}
                    >
                      {isEditing(item.iqama, 'position') ? (
                        <input
                          className="cell-input"
                          value={editValue}
                          onChange={e => setEditValue(e.target.value)}
                          onBlur={() => saveEdit(item.iqama, 'position')}
                          onKeyDown={e => e.key === 'Enter' && saveEdit(item.iqama, 'position')}
                          autoFocus
                        />
                      ) : (
                        item.position || '-'
                      )}
                    </td>

                    <td>{item.iqama}</td>

                    {/* 护照行内编辑 */}
                    <td 
                      className="editable-cell" 
                      onClick={() => startEdit(item.iqama, 'passport', item.passport)}
                    >
                      {isEditing(item.iqama, 'passport') ? (
                        <input
                          className="cell-input"
                          value={editValue}
                          onChange={e => setEditValue(e.target.value)}
                          onBlur={() => saveEdit(item.iqama, 'passport')}
                          onKeyDown={e => e.key === 'Enter' && saveEdit(item.iqama, 'passport')}
                          autoFocus
                        />
                      ) : (
                        item.passport || '-'
                      )}
                    </td>

                    {/* 国籍行内编辑 */}
                    <td 
                      className="editable-cell" 
                      onClick={() => startEdit(item.iqama, 'nationality', item.nationality)}
                    >
                      {isEditing(item.iqama, 'nationality') ? (
                        <input
                          className="cell-input"
                          value={editValue}
                          onChange={e => setEditValue(e.target.value)}
                          onBlur={() => saveEdit(item.iqama, 'nationality')}
                          onKeyDown={e => e.key === 'Enter' && saveEdit(item.iqama, 'nationality')}
                          autoFocus
                        />
                      ) : (
                        item.nationality || '-'
                      )}
                    </td>

                    {/* 公司行内编辑 */}
                    <td 
                      className="editable-cell" 
                      onClick={() => startEdit(item.iqama, 'company', item.company)}
                    >
                      {isEditing(item.iqama, 'company') ? (
                        <input
                          className="cell-input"
                          value={editValue}
                          onChange={e => setEditValue(e.target.value)}
                          onBlur={() => saveEdit(item.iqama, 'company')}
                          onKeyDown={e => e.key === 'Enter' && saveEdit(item.iqama, 'company')}
                          autoFocus
                        />
                      ) : (
                        item.company || '-'
                      )}
                    </td>

                    {/* 部门行内编辑 (下拉框选择) */}
                    <td 
                      className="editable-cell" 
                      onClick={() => startEdit(item.iqama, 'department', item.department)}
                    >
                      {isEditing(item.iqama, 'department') ? (
                        <select
                          className="cell-input"
                          style={{ padding: '2px' }}
                          value={editValue}
                          onChange={e => saveEdit(item.iqama, 'department', e.target.value)}
                          onBlur={() => setEditingCell(null)}
                          autoFocus
                        >
                          <option value="">未分配</option>
                          {DEPARTMENTS.map(d => <option key={d} value={d}>{d}</option>)}
                        </select>
                      ) : (
                        item.department ? <span className="badge badge-info">{item.department}</span> : '-'
                      )}
                    </td>

                    {/* 入场日期行内编辑 */}
                    <td 
                      className="editable-cell" 
                      onClick={() => startEdit(item.iqama, 'entryDate', item.entryDate)}
                    >
                      {isEditing(item.iqama, 'entryDate') ? (
                        <input
                          type="date"
                          className="cell-input"
                          value={editValue}
                          onChange={e => setEditValue(e.target.value)}
                          onBlur={() => saveEdit(item.iqama, 'entryDate')}
                          onKeyDown={e => e.key === 'Enter' && saveEdit(item.iqama, 'entryDate')}
                          autoFocus
                        />
                      ) : (
                        item.entryDate || '-'
                      )}
                    </td>

                    <td>
                      {item.status === 'Synced' ? (
                        <span className="badge badge-on">已入账 (Synced)</span>
                      ) : (
                        <span className="badge badge-warning">待入账 (Pending)</span>
                      )}
                    </td>

                    <td style={{ color: 'var(--text-secondary)', fontSize: '12px' }}>
                      {item.syncNote}
                    </td>

                    <td style={{ textAlign: 'center' }}>
                      <button
                        className="btn btn-secondary btn-sm"
                        style={{ color: 'var(--color-danger)', border: 'none', background: 'none', padding: '2px' }}
                        onClick={() => handleDeleteItem(item.iqama)}
                      >
                        <Trash2 size={14} />
                      </button>
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}
