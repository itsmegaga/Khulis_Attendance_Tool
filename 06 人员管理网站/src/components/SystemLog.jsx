import React, { useState, useMemo } from 'react';
import { 
  History, 
  FileText, 
  Search, 
  Trash2,
  ArrowUpDown
} from 'lucide-react';

export default function SystemLog({ 
  personnelHistory, 
  operationLogs, 
  onClearLogs,
  addToast
}) {
  const [activeSubTab, setActiveSubTab] = useState('history'); // 'history' | 'logs'
  const [searchTerm, setSearchTerm] = useState('');

  // 异动历史过滤与搜索
  const filteredHistory = useMemo(() => {
    return personnelHistory
      .filter(item => {
        const match = 
          (item.name || '').toLowerCase().includes(searchTerm.toLowerCase()) ||
          (item.iqama || '').toLowerCase().includes(searchTerm.toLowerCase()) ||
          (item.type || '').toLowerCase().includes(searchTerm.toLowerCase()) ||
          (item.beforeValue || '').toLowerCase().includes(searchTerm.toLowerCase()) ||
          (item.afterValue || '').toLowerCase().includes(searchTerm.toLowerCase());
        return match;
      })
      .sort((a, b) => new Date(b.changeDate) - new Date(a.changeDate));
  }, [personnelHistory, searchTerm]);

  // 操作日志过滤与搜索
  const filteredLogs = useMemo(() => {
    return operationLogs
      .filter(log => {
        const match = 
          (log.action || '').toLowerCase().includes(searchTerm.toLowerCase()) ||
          (log.operator || '').toLowerCase().includes(searchTerm.toLowerCase()) ||
          JSON.stringify(log.beforeData || {}).toLowerCase().includes(searchTerm.toLowerCase()) ||
          JSON.stringify(log.afterData || {}).toLowerCase().includes(searchTerm.toLowerCase());
        return match;
      })
      .sort((a, b) => new Date(b.timestamp) - new Date(a.timestamp));
  }, [operationLogs, searchTerm]);

  const handleClear = () => {
    if (window.confirm('您确定要清空操作日志和异动历史吗？此操作无法恢复！')) {
      onClearLogs();
      addToast('日志已清空', 'success');
    }
  };

  return (
    <div>
      {/* 标题栏 */}
      <div className="header-bar">
        <h1 className="page-title">审计日志与异动历史 (Audit Logs)</h1>
        <div className="header-actions">
          <button className="btn btn-secondary" onClick={handleClear} style={{ color: 'var(--color-danger)' }}>
            <Trash2 size={16} />
            清空日志数据
          </button>
        </div>
      </div>

      {/* 子菜单切换 Tab */}
      <div style={{ display: 'flex', gap: '12px', marginBottom: '20px', borderBottom: '1px solid var(--border-color)', paddingBottom: '10px' }}>
        <button 
          className={`btn ${activeSubTab === 'history' ? 'btn-primary' : 'btn-secondary'}`}
          onClick={() => { setActiveSubTab('history'); setSearchTerm(''); }}
          style={{ padding: '8px 16px', borderRadius: '8px' }}
        >
          <History size={16} />
          人员异动历史 ({personnelHistory.length})
        </button>
        <button 
          className={`btn ${activeSubTab === 'logs' ? 'btn-primary' : 'btn-secondary'}`}
          onClick={() => { setActiveSubTab('logs'); setSearchTerm(''); }}
          style={{ padding: '8px 16px', borderRadius: '8px' }}
        >
          <FileText size={16} />
          系统操作日志 ({operationLogs.length})
        </button>
      </div>

      {/* 搜索工具栏 */}
      <div className="card" style={{ padding: '16px 20px', marginBottom: '20px' }}>
        <div className="toolbar" style={{ margin: '0' }}>
          <div className="toolbar-left">
            <div className="search-input-wrapper" style={{ minWidth: '320px' }}>
              <Search className="search-icon" size={16} />
              <input
                type="text"
                placeholder={activeSubTab === 'history' ? "搜索姓名、IQAMA、异动类型、前值或后值..." : "搜索操作行为、操作人或操作细节..."}
                className="search-input"
                value={searchTerm}
                onChange={(e) => setSearchTerm(e.target.value)}
              />
            </div>
          </div>
          <div className="toolbar-right">
            <span style={{ fontSize: '12px', color: 'var(--text-secondary)' }}>
              共查出 <strong>{activeSubTab === 'history' ? filteredHistory.length : filteredLogs.length}</strong> 条记录
            </span>
          </div>
        </div>
      </div>

      {/* 日志与历史的表格展示 */}
      <div className="card" style={{ padding: '0px', overflow: 'hidden' }}>
        {activeSubTab === 'history' ? (
          /* 人员异动历史 */
          <div className="table-container" style={{ margin: '0', borderRadius: '0', border: 'none' }}>
            <table className="data-table table-striped">
              <thead>
                <tr>
                  <th>姓名</th>
                  <th>IQAMA</th>
                  <th>变更时间</th>
                  <th>异动类型</th>
                  <th>变更前内容</th>
                  <th>变更后内容</th>
                </tr>
              </thead>
              <tbody>
                {filteredHistory.length === 0 ? (
                  <tr>
                    <td colSpan="6" style={{ textAlign: 'center', padding: '32px', color: 'var(--text-muted)' }}>
                      暂无人员异动记录
                    </td>
                  </tr>
                ) : (
                  filteredHistory.map((item) => (
                    <tr key={item.id}>
                      <td style={{ fontWeight: '500' }}>{item.name}</td>
                      <td>{item.iqama}</td>
                      <td>{item.changeDate}</td>
                      <td>
                        <span className="badge badge-info">{item.type}</span>
                      </td>
                      <td style={{ color: 'var(--text-secondary)' }}>
                        {item.beforeValue || <span style={{ color: 'var(--text-muted)', fontStyle: 'italic' }}>无</span>}
                      </td>
                      <td style={{ fontWeight: '600', color: 'var(--color-primary)' }}>
                        {item.afterValue}
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        ) : (
          /* 操作日志 */
          <div className="table-container" style={{ margin: '0', borderRadius: '0', border: 'none' }}>
            <table className="data-table table-striped">
              <thead>
                <tr>
                  <th style={{ width: '180px' }}>操作时间</th>
                  <th style={{ width: '100px' }}>操作人</th>
                  <th style={{ width: '200px' }}>行为说明</th>
                  <th>数据快照差异</th>
                </tr>
              </thead>
              <tbody>
                {filteredLogs.length === 0 ? (
                  <tr>
                    <td colSpan="4" style={{ textAlign: 'center', padding: '32px', color: 'var(--text-muted)' }}>
                      暂无系统操作日志
                    </td>
                  </tr>
                ) : (
                  filteredLogs.map((log) => {
                    const renderDiff = () => {
                      if (!log.beforeData && !log.afterData) {
                        return <span style={{ color: 'var(--text-muted)' }}>无数据变动</span>;
                      }

                      // 如果是纯文本
                      if (typeof log.beforeData === 'string' || typeof log.afterData === 'string') {
                        return (
                          <div className="log-row">
                            <div><span style={{ color: 'var(--color-danger)' }}>[-]: </span>{log.beforeData}</div>
                            <div><span style={{ color: 'var(--color-success)' }}>[+]: </span>{log.afterData}</div>
                          </div>
                        );
                      }

                      // 如果是对象差异（如编辑人员数据）
                      const beforeObj = log.beforeData || {};
                      const afterObj = log.afterData || {};
                      
                      // 找出有差异的键
                      const changedKeys = Object.keys({ ...beforeObj, ...afterObj }).filter(
                        key => JSON.stringify(beforeObj[key]) !== JSON.stringify(afterObj[key])
                      );

                      if (changedKeys.length === 0) {
                        return <span style={{ color: 'var(--text-muted)' }}>保存数据快照无具体变化</span>;
                      }

                      return (
                        <div className="log-row" style={{ fontSize: '11px', lineHeight: '1.4' }}>
                          {changedKeys.map(key => {
                            // 排除无意义的变更
                            return (
                              <div key={key} style={{ marginBottom: '2px' }}>
                                <strong style={{ color: 'var(--text-primary)' }}>{key}: </strong>
                                <span style={{ textDecoration: 'line-through', color: 'var(--color-danger)', marginRight: '8px' }}>
                                  {String(beforeObj[key] ?? '空')}
                                </span>
                                <span style={{ color: 'var(--color-success)', fontWeight: '600' }}>
                                  {String(afterObj[key] ?? '空')}
                                </span>
                              </div>
                            );
                          })}
                        </div>
                      );
                    };

                    return (
                      <tr key={log.id}>
                        <td>{log.timestamp}</td>
                        <td>
                          <span className="badge badge-warning" style={{ fontSize: '10px' }}>{log.operator}</span>
                        </td>
                        <td style={{ fontWeight: '500' }}>{log.action}</td>
                        <td>{renderDiff()}</td>
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
}
