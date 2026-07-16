import React, { useState, useMemo } from 'react';
import { 
  UserMinus, 
  Upload, 
  Trash2, 
  Plus, 
  AlertCircle, 
  UserCheck, 
  Check, 
  Link, 
  UserPlus2,
  FileSpreadsheet,
  Lock
} from 'lucide-react';
import ExcelJS from 'exceljs';

export default function Transfer({ 
  personnelList, 
  isLoggedIn,
  onRequireLogin,
  onExecuteTransfer, 
  onAddPersonnel, // 用于手动关联或新建
  addToast
}) {
  // 临时存放待调离的名单
  const [transferList, setTransferList] = useState([]); // [{ name, position, iqama, passport, destinationProject, transferDate }]
  
  // 手动录入的临时表单
  const [manualForm, setManualForm] = useState({
    name: '', position: '', iqama: '', passport: '', destinationProject: '', transferDate: new Date().toISOString().split('T')[0]
  });

  // 人工关联处理状态
  const [resolvingItem, setResolvingItem] = useState(null); // 正在处理的异常 item
  const [searchPersonQuery, setSearchPersonQuery] = useState('');

  // 1. 下载调离模板
  const downloadTemplate = async () => {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet('调离人员名单');
    sheet.columns = [
      { header: '姓名 (Name) *', key: 'name', width: 15 },
      { header: '职位 (Position)', key: 'position', width: 15 },
      { header: 'IQAMA (主匹配码) *', key: 'iqama', width: 25 },
      { header: '护照号 (Passport - 辅助匹配)', key: 'passport', width: 20 },
      { header: '调离去往项目/退场 *', key: 'destinationProject', width: 25 },
      { header: '调离时间 (YYYY-MM-DD) *', key: 'transferDate', width: 20 }
    ];

    const headerRow = sheet.getRow(1);
    headerRow.height = 24;
    headerRow.eachCell(cell => {
      cell.font = { name: 'Microsoft YaHei', bold: true, size: 10, color: { argb: 'FF333333' } };
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FFF0E2EC' } // 浅紫色表头
      };
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
    });

    sheet.views = [{ state: 'frozen', ySplit: 1 }];

    sheet.addRow({
      name: 'Ali Khan',
      position: 'Driver',
      iqama: 'IQAMA20002',
      passport: 'PP998877',
      destinationProject: '利雅得二期光伏项目',
      transferDate: '2026-07-08'
    });

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const link = document.createElement('a');
    link.href = URL.createObjectURL(blob);
    link.download = '人员调离导入模板.xlsx';
    link.click();
    addToast('调离模板下载成功', 'success');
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

  // 2. 解析上传的 Excel
  const handleFileUpload = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;

    try {
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(file);
      const worksheet = workbook.worksheets[0];
      
      let importedData = [];
      worksheet.eachRow((row, rowNumber) => {
        if (rowNumber === 1) return; // 跳过表头
        const name = getCellValueAsString(row.getCell(1));
        const position = getCellValueAsString(row.getCell(2));
        const iqama = getCellValueAsString(row.getCell(3));
        const passport = getCellValueAsString(row.getCell(4));
        const destinationProject = getCellValueAsString(row.getCell(5));
        const transferDate = getCellValueAsString(row.getCell(6));

        if (iqama || name) {
          importedData.push({
            name: name,
            position: position,
            iqama: iqama,
            passport: passport,
            destinationProject: destinationProject || '退场',
            transferDate: transferDate || new Date().toISOString().split('T')[0]
          });
        }
      });

      if (importedData.length === 0) {
        addToast('未解析出有效数据', 'error');
        return;
      }

      setTransferList(prev => [...prev, ...importedData]);
      addToast(`成功导入 ${importedData.length} 条调离记录`, 'success');
    } catch (error) {
      console.error(error);
      addToast('解析失败，请检查 Excel 格式！', 'error');
    }
  };

  // 手动单条录入至待处理列表
  const handleAddManual = (e) => {
    e.preventDefault();
    if (!isLoggedIn) {
      addToast('您当前处于只读模式，请先登录管理员账号！', 'warning');
      onRequireLogin();
      return;
    }
    if (!manualForm.name.trim() || !manualForm.iqama.trim() || !manualForm.destinationProject.trim()) {
      addToast('姓名、IQAMA 和调离项目为必填项！', 'error');
      return;
    }

    setTransferList(prev => [...prev, {
      name: manualForm.name.trim(),
      position: manualForm.position.trim(),
      iqama: manualForm.iqama.trim(),
      passport: manualForm.passport.trim(),
      destinationProject: manualForm.destinationProject.trim(),
      transferDate: manualForm.transferDate
    }]);

    setManualForm({
      name: '', position: '', iqama: '', passport: '', destinationProject: '', transferDate: new Date().toISOString().split('T')[0]
    });
    addToast('已添加至待处理调离名单', 'success');
  };

  // 删除某项
  const handleDeleteItem = (index) => {
    setTransferList(prev => prev.filter((_, i) => i !== index));
  };

  // 比对引擎
  const matchResults = useMemo(() => {
    const matched = [];
    const unmatched = [];

    transferList.forEach((item, index) => {
      // 匹配规则：先以 IQAMA 匹配主表，若失败且存在 Passport，再辅以 Passport 匹配
      let dbPerson = personnelList.find(p => p.iqama === item.iqama);
      
      if (!dbPerson && item.passport) {
        dbPerson = personnelList.find(p => p.passport === item.passport);
      }

      if (dbPerson) {
        matched.push({
          index,
          item,
          dbPerson,
          status: 'success'
        });
      } else {
        unmatched.push({
          index,
          item,
          status: 'error',
          reason: 'IQAMA及护照号在主表中均未匹配到'
        });
      }
    });

    return { matched, unmatched };
  }, [transferList, personnelList]);

  // 一键执行调离
  const handleExecute = () => {
    if (!isLoggedIn) {
      addToast('您当前处于只读模式，请先登录管理员账号！', 'warning');
      onRequireLogin();
      return;
    }
    if (matchResults.matched.length === 0) {
      addToast('没有成功匹配的可调离人员！', 'warning');
      return;
    }

    onExecuteTransfer(matchResults.matched);
    addToast(`执行完成！已更新 ${matchResults.matched.length} 位人员的去往项目及状态。`, 'success');
    
    // 清空匹配成功的，保留匹配失败的供用户人工处理
    const unmatchedIndices = matchResults.unmatched.map(u => u.index);
    setTransferList(prev => prev.filter((_, i) => unmatchedIndices.includes(i)));
  };

  // 人工处理-一键新建并调离
  const handleCreateAndTransfer = (item) => {
    if (!item.iqama) {
      addToast('新建员工必须拥有 IQAMA 号！', 'error');
      return;
    }

    // 1. 在人员主表里以 Off 状态新建此人
    const formattedDesc = `${item.transferDate} 调至 ${item.destinationProject} (新建并调离)`;
    onAddPersonnel({
      name: item.name,
      position: item.position || '未知',
      iqama: item.iqama,
      passport: item.passport || '',
      nationality: '未知',
      company: '未知',
      department: '',
      project: item.destinationProject,
      entryDate: item.transferDate,
      onJobStatus: 'Off',
      onJobDescription: formattedDesc
    });

    // 2. 从待处理队列移除
    setTransferList(prev => prev.filter(x => x.iqama !== item.iqama));
    addToast(`已成功为 ${item.name} 创建主表档案，并直接执行调离退场。`, 'success');
  };

  // 人工处理-搜索主表人员进行关联
  const searchedDbPeople = useMemo(() => {
    if (!searchPersonQuery.trim()) return [];
    return personnelList.filter(p => 
      p.name.toLowerCase().includes(searchPersonQuery.toLowerCase()) ||
      p.iqama.includes(searchPersonQuery) ||
      (p.passport && p.passport.includes(searchPersonQuery))
    );
  }, [searchPersonQuery, personnelList]);

  // 人工处理-确认关联
  const handleResolveLink = (matchedDbPerson) => {
    if (!resolvingItem) return;

    // 1. 修改这个异常 item 的 IQAMA 或是其他属性，使其能够被匹配到
    setTransferList(prev => prev.map((x, idx) => {
      if (idx === resolvingItem.index) {
        return {
          ...x,
          // 用库里已有人员的真正标识去更新它
          name: matchedDbPerson.name,
          iqama: matchedDbPerson.iqama,
          passport: matchedDbPerson.passport || ''
        };
      }
      return x;
    }));

    setResolvingItem(null);
    setSearchPersonQuery('');
    addToast(`关联成功！待调离人员已绑定主库人员 ${matchedDbPerson.name}`, 'success');
  };

  return (
    <div>
      {/* 头部 */}
      <div className="header-bar">
        <h1 className="page-title">人员调离处理 (Personnel Transfer)</h1>
        <div className="header-actions">
          <button className="btn btn-secondary" onClick={downloadTemplate}>
            <FileSpreadsheet size={16} />
            下载调离模板
          </button>
          {transferList.length > 0 && (
            <button className="btn btn-danger" onClick={() => setTransferList([])}>
              <Trash2 size={16} />
              清空名单
            </button>
          )}
        </div>
      </div>

      {/* 左右分栏 */}
      <div className="dashboard-grid">
        {/* 左侧：待调离人员录入 */}
        <div className="card">
          <h3 style={{ marginBottom: '16px' }}>待调离名册维护</h3>
          
          {/* 上传区域 */}
          <div 
            className={`upload-zone ${isLoggedIn ? '' : 'upload-zone-locked'}`} 
            onClick={isLoggedIn ? () => document.getElementById('transfer-file-input').click() : onRequireLogin} 
            style={{ padding: '24px 20px', marginBottom: '20px', cursor: 'pointer' }}
          >
            {isLoggedIn ? (
              <Upload className="upload-icon" size={24} />
            ) : (
              <Lock className="upload-icon" size={24} style={{ color: 'var(--text-muted)' }} />
            )}
            <div className="upload-text" style={{ fontSize: '13px' }}>
              {isLoggedIn ? '上传调离名单 Excel' : '管理员登录后可上传调离名单'}
            </div>
          </div>
          <input
            id="transfer-file-input"
            type="file"
            className="file-input"
            accept=".xlsx, .xls"
            onChange={handleFileUpload}
          />

          {/* 表单手动录入 */}
          <form onSubmit={handleAddManual} style={{ 
            padding: '16px', 
            backgroundColor: 'var(--bg-main)', 
            borderRadius: '12px',
            border: '1px solid var(--border-color)',
            marginBottom: '20px'
          }}>
            <h4 style={{ marginBottom: '12px', fontSize: '13px' }}>手动单条录入</h4>
            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '10px', marginBottom: '12px' }}>
              <input
                type="text"
                placeholder="姓名 *"
                className="form-input"
                style={{ padding: '8px 12px' }}
                value={manualForm.name}
                onChange={e => setManualForm({ ...manualForm, name: e.target.value })}
                required
              />
              <input
                type="text"
                placeholder="职位"
                className="form-input"
                style={{ padding: '8px 12px' }}
                value={manualForm.position}
                onChange={e => setManualForm({ ...manualForm, position: e.target.value })}
              />
              <input
                type="text"
                placeholder="IQAMA 号 (主键) *"
                className="form-input"
                style={{ padding: '8px 12px' }}
                value={manualForm.iqama}
                onChange={e => setManualForm({ ...manualForm, iqama: e.target.value })}
                required
              />
              <input
                type="text"
                placeholder="护照号 (辅助)"
                className="form-input"
                style={{ padding: '8px 12px' }}
                value={manualForm.passport}
                onChange={e => setManualForm({ ...manualForm, passport: e.target.value })}
              />
              <input
                type="text"
                placeholder="调离至项目 (去向) *"
                className="form-input"
                style={{ padding: '8px 12px' }}
                value={manualForm.destinationProject}
                onChange={e => setManualForm({ ...manualForm, destinationProject: e.target.value })}
                required
              />
              <input
                type="date"
                className="form-input"
                style={{ padding: '8px 12px' }}
                value={manualForm.transferDate}
                onChange={e => setManualForm({ ...manualForm, transferDate: e.target.value })}
                required
              />
            </div>
            <button type="submit" className="btn btn-primary btn-sm btn-block">
              <Plus size={14} />
              添加至待调离队列
            </button>
          </form>

          {/* 待处理总表 */}
          <div className="table-container" style={{ margin: '0' }}>
            <table className="data-table">
              <thead>
                <tr>
                  <th>姓名</th>
                  <th>IQAMA</th>
                  <th>去往项目</th>
                  <th>调离时间</th>
                  <th style={{ textAlign: 'center' }}>操作</th>
                </tr>
              </thead>
              <tbody>
                {transferList.length === 0 ? (
                  <tr>
                    <td colSpan="5" style={{ textAlign: 'center', padding: '24px', color: 'var(--text-muted)' }}>
                      待处理调离名单为空，请先录入数据
                    </td>
                  </tr>
                ) : (
                  transferList.map((item, idx) => (
                    <tr key={idx}>
                      <td style={{ fontWeight: '500' }}>{item.name}</td>
                      <td>{item.iqama}</td>
                      <td>
                        <span className="badge badge-warning">{item.destinationProject}</span>
                      </td>
                      <td>{item.transferDate}</td>
                      <td style={{ textAlign: 'center' }}>
                        <button 
                          className="btn btn-secondary btn-sm"
                          style={{ color: 'var(--color-danger)', border: 'none', background: 'none' }}
                          onClick={() => handleDeleteItem(idx)}
                        >
                          移出
                        </button>
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        </div>

        {/* 右侧：比对结果与人工纠偏 */}
        <div>
          {/* 匹配成功区 */}
          <div className="card" style={{ marginBottom: '24px' }}>
            <h3 style={{ marginBottom: '12px', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
              <span style={{ display: 'flex', alignItems: 'center', gap: '8px', color: 'var(--color-success)' }}>
                <UserCheck size={18} />
                匹配成功清单 ({matchResults.matched.length})
              </span>
              {matchResults.matched.length > 0 && (
                <button 
                  className={`btn ${isLoggedIn ? 'btn-success' : 'btn-success btn-locked'} btn-sm`} 
                  onClick={isLoggedIn ? handleExecute : onRequireLogin}
                >
                  {isLoggedIn ? <Check size={14} /> : <Lock size={14} />}
                  一键执行调离
                </button>
              )}
            </h3>

            <div style={{ maxHeight: '200px', overflowY: 'auto', border: '1px solid var(--border-color)', borderRadius: '8px', padding: '10px' }}>
              {matchResults.matched.length === 0 ? (
                <div style={{ textAlign: 'center', color: 'var(--text-muted)', fontSize: '13px', padding: '20px' }}>
                  暂无匹配成功项
                </div>
              ) : (
                matchResults.matched.map(({ item, dbPerson }, i) => (
                  <div key={i} style={{ 
                    display: 'flex', 
                    justifyContent: 'space-between', 
                    padding: '8px', 
                    borderBottom: i === matchResults.matched.length - 1 ? 'none' : '1px solid var(--border-color)',
                    fontSize: '12px'
                  }}>
                    <div>
                      <strong>{item.name}</strong> ({item.iqama})<br />
                      <span style={{ color: 'var(--text-secondary)' }}>原项目: {dbPerson.project || '无'}</span>
                    </div>
                    <div style={{ textAlign: 'right' }}>
                      <span style={{ color: 'var(--color-accent)' }}>调至 ➔ {item.destinationProject}</span><br />
                      <span style={{ color: 'var(--text-muted)' }}>{item.transferDate}</span>
                    </div>
                  </div>
                ))
              )}
            </div>
          </div>

          {/* 匹配异常清单 */}
          <div className="card unmatched-card">
            <h3 style={{ marginBottom: '12px', color: 'var(--color-danger)', display: 'flex', alignItems: 'center', gap: '8px' }}>
              <AlertCircle size={18} />
              异常待处理清单 ({matchResults.unmatched.length})
            </h3>
            
            <div style={{ maxHeight: '280px', overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: '10px' }}>
              {matchResults.unmatched.length === 0 ? (
                <div style={{ textAlign: 'center', color: 'var(--text-muted)', fontSize: '13px', padding: '20px' }}>
                  无异常匹配项，一切吻合
                </div>
              ) : (
                matchResults.unmatched.map((unmatchedItem, i) => {
                  const { item } = unmatchedItem;
                  return (
                    <div key={i} style={{ 
                      padding: '12px', 
                      backgroundColor: 'var(--bg-main)', 
                      borderRadius: '8px',
                      border: '1px solid var(--border-color)',
                      fontSize: '12px'
                    }}>
                      <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: '8px' }}>
                        <strong>{item.name}</strong>
                        <span style={{ color: 'var(--color-danger)', fontWeight: '600' }}>无法匹配人员主库</span>
                      </div>
                      <div style={{ color: 'var(--text-secondary)', marginBottom: '8px' }}>
                        IQAMA: {item.iqama || '未填写'} | 护照: {item.passport || '未填写'}<br />
                        调至: {item.destinationProject} ({item.transferDate})
                      </div>
                      
                      <div style={{ display: 'flex', gap: '8px' }}>
                        <button 
                          className="btn btn-secondary btn-sm" 
                          style={{ fontSize: '11px', flex: 1, padding: '4px' }}
                          onClick={() => setResolvingItem(unmatchedItem)}
                        >
                          <Link size={12} />
                          手动关联已有员工
                        </button>
                        <button 
                          className="btn btn-secondary btn-sm" 
                          style={{ fontSize: '11px', flex: 1, padding: '4px', color: 'var(--color-primary)' }}
                          onClick={() => handleCreateAndTransfer(item)}
                        >
                          <UserPlus2 size={12} />
                          一键新建并调离
                        </button>
                      </div>
                    </div>
                  );
                })
              )}
            </div>
          </div>
        </div>
      </div>

      {/* 人工关联人员 Modal */}
      {resolvingItem && (
        <div className="modal-overlay">
          <div className="modal-content">
            <div className="modal-header">
              <h3 className="modal-title">关联已有主表人员</h3>
              <button className="modal-close" onClick={() => { setResolvingItem(null); setSearchPersonQuery(''); }}>
                ×
              </button>
            </div>
            <div className="modal-body">
              <p style={{ fontSize: '13px', color: 'var(--text-secondary)', marginBottom: '16px' }}>
                待处理数据 <strong>{resolvingItem.item.name}</strong> (IQAMA: {resolvingItem.item.iqama}) 未匹配到主表记录。请在库中搜寻真实员工进行关联：
              </p>
              
              <input
                type="text"
                placeholder="输入库中员工的姓名、IQAMA、护照搜寻..."
                className="form-input"
                style={{ padding: '8px 12px', marginBottom: '16px' }}
                value={searchPersonQuery}
                onChange={e => setSearchPersonQuery(e.target.value)}
              />

              <div style={{ maxHeight: '200px', overflowY: 'auto', border: '1px solid var(--border-color)', borderRadius: '8px' }}>
                {searchedDbPeople.length === 0 ? (
                  <div style={{ padding: '16px', textAlignment: 'center', color: 'var(--text-muted)', fontSize: '13px' }}>
                    没有找到匹配的员工
                  </div>
                ) : (
                  searchedDbPeople.map(p => (
                    <div 
                      key={p.iqama} 
                      onClick={() => handleResolveLink(p)}
                      style={{ 
                        padding: '10px 16px', 
                        borderBottom: '1px solid var(--border-color)', 
                        cursor: 'pointer',
                        display: 'flex',
                        justifyContent: 'space-between',
                        alignItems: 'center',
                        fontSize: '12px'
                      }}
                      className="menu-link"
                    >
                      <div>
                        <strong>{p.name}</strong> ({p.iqama})<br />
                        <span style={{ color: 'var(--text-muted)' }}>部门: {p.department} | 公司: {p.company}</span>
                      </div>
                      <button className="btn btn-secondary btn-sm" style={{ padding: '2px 8px' }}>关联</button>
                    </div>
                  ))
                )}
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
