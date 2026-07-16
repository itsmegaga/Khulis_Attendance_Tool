import React, { useRef } from 'react';
import { 
  Download, 
  Upload, 
  Trash2, 
  Database, 
  AlertTriangle, 
  RefreshCw,
  SunDim,
  Lock
} from 'lucide-react';

export default function Settings({ 
  isLoggedIn,
  onRequireLogin,
  onExportData, 
  onImportData, 
  onResetData, 
  onLoadMockData,
  addToast
}) {
  const fileInputRef = useRef(null);

  // 处理导入 JSON 数据备份
  const handleImportFile = (e) => {
    if (!isLoggedIn) {
      addToast('您当前处于只读模式，请先登录管理员账号！', 'warning');
      onRequireLogin();
      return;
    }
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        const jsonData = JSON.parse(event.target.result);
        
        // 简单的数据完整性校验
        if (!jsonData.personnelList || !jsonData.salaryList || !jsonData.personnelHistory || !jsonData.operationLogs) {
          addToast('备份文件格式不正确，缺少核心数据库！', 'error');
          return;
        }

        if (window.confirm('警告：导入备份将覆盖当前系统中的所有人员、薪资、审计及异动记录！确定要执行恢复吗？')) {
          onImportData(jsonData);
          addToast('系统数据库已成功恢复！', 'success');
        }
      } catch (err) {
        addToast('解析备份文件失败，非法的 JSON 格式', 'error');
      }
    };
    reader.readAsText(file);
    // 重置 input 值以便能重复上传相同文件
    e.target.value = '';
  };

  // 处理重置
  const handleReset = () => {
    if (!isLoggedIn) {
      addToast('您当前处于只读模式，请先登录管理员账号！', 'warning');
      onRequireLogin();
      return;
    }
    if (window.confirm('危险：此操作将全量抹除系统中的所有数据，使系统回到初始未配置状态！确定要继续吗？')) {
      if (window.confirm('最后一次确认：您真的要清空所有数据吗？此操作不可逆！')) {
        onResetData();
        addToast('所有本地数据库已清空', 'success');
      }
    }
  };

  // 载入演示数据
  const handleLoadMock = () => {
    if (!isLoggedIn) {
      addToast('您当前处于只读模式，请先登录管理员账号！', 'warning');
      onRequireLogin();
      return;
    }
    if (window.confirm('载入演示数据将注入 5 名初始光伏现场员工以及相关的薪酬明细、异动日志。是否继续？')) {
      onLoadMockData();
      addToast('演示数据装载成功！', 'success');
    }
  };

  return (
    <div>
      <div className="header-bar">
        <h1 className="page-title">系统设置与数据安全 (Settings)</h1>
      </div>

      <div className="dashboard-grid">
        {/* 数据安全与备份控制 */}
        <div className="card">
          <h3 style={{ marginBottom: '16px', display: 'flex', alignItems: 'center', gap: '8px' }}>
            <Database size={20} className="icon-rotate" />
            数据备份与恢复
          </h3>
          <p style={{ fontSize: '13px', color: 'var(--text-secondary)', marginBottom: '24px' }}>
            为保障综合部数据资产安全，建议您定期备份数据。由于本系统采用浏览器本地沙盒持久化 (LocalStorage)，清理浏览器缓存可能导致数据丢失，导出 JSON 备份是最高效的灾备方式。
          </p>

          <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
            <button className="btn btn-primary" onClick={onExportData} style={{ justifyContent: 'flex-start' }}>
              <Download size={16} />
              一键备份 (导出所有数据为 .json)
            </button>

            <button 
              className={`btn ${isLoggedIn ? 'btn-secondary' : 'btn-secondary btn-locked'}`} 
              onClick={isLoggedIn ? () => fileInputRef.current?.click() : onRequireLogin}
              style={{ justifyContent: 'flex-start' }}
            >
              {isLoggedIn ? <Upload size={16} /> : <Lock size={16} />}
              恢复数据 (导入 .json 备份文件)
            </button>
            <input 
              type="file" 
              ref={fileInputRef} 
              style={{ display: 'none' }} 
              accept=".json"
              onChange={handleImportFile}
            />
          </div>
        </div>

        {/* 危险操作与演示数据区域 */}
        <div style={{ display: 'flex', flexDirection: 'column', gap: '24px' }}>
          {/* 演示数据 */}
          <div className="card">
            <h3 style={{ marginBottom: '12px', display: 'flex', alignItems: 'center', gap: '8px' }}>
              <SunDim size={18} style={{ color: 'var(--color-primary)' }} />
              初始化演示数据
            </h3>
            <p style={{ fontSize: '12px', color: 'var(--text-secondary)', marginBottom: '16px' }}>
              如果您是第一次使用本系统，可以一键载入沙特阿尔舒巴赫光伏现场的演示人员、部门结构、异动历史及测试薪资台账，以快速体验系统完整功能。
            </p>
            <button 
              className={`btn ${isLoggedIn ? 'btn-secondary' : 'btn-secondary btn-locked'} btn-block`} 
              onClick={isLoggedIn ? handleLoadMock : onRequireLogin}
            >
              {isLoggedIn ? <RefreshCw size={14} /> : <Lock size={14} />}
              载入光伏项目演示数据
            </button>
          </div>

          {/* 危险区 */}
          <div className="card" style={{ borderColor: 'rgba(239, 68, 68, 0.3)' }}>
            <h3 style={{ marginBottom: '12px', color: 'var(--color-danger)', display: 'flex', alignItems: 'center', gap: '8px' }}>
              <AlertTriangle size={18} />
              系统危险控制区
            </h3>
            <p style={{ fontSize: '12px', color: 'var(--text-secondary)', marginBottom: '16px' }}>
              重置系统会将所有保存在 LocalStorage 的数据（人员主表、工资表、盘点表、审计日志）永久清空。
            </p>
            <button 
              className={`btn ${isLoggedIn ? 'btn-danger' : 'btn-danger btn-locked'} btn-block`} 
              onClick={isLoggedIn ? handleReset : onRequireLogin}
            >
              {isLoggedIn ? <Trash2 size={14} /> : <Lock size={14} />}
              全量清空系统数据库
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
