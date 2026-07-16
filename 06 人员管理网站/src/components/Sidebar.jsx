import { 
  Users, 
  CalendarClock, 
  UserMinus, 
  CircleDollarSign, 
  History, 
  Database,
  LogOut,
  SunDim,
  ShieldCheck,
  LogIn
} from 'lucide-react';

export default function Sidebar({ activeTab, setActiveTab, isLoggedIn, onOpenLogin, onLogout }) {
  const menuItems = [
    { id: 'personnel', label: '人员数据库', icon: Users },
    { id: 'mobilisation', label: '安全培训暂存库', icon: ShieldCheck },
    { id: 'reconciliation', label: '周度人员盘点', icon: CalendarClock },
    { id: 'transfer', label: '人员调离处理', icon: UserMinus },
    { id: 'salary', label: '薪酬管理与统计', icon: CircleDollarSign },
    { id: 'history', label: '审计日志与异动', icon: History },
    { id: 'settings', label: '系统设置与备份', icon: Database },
  ];

  return (
    <aside className="sidebar">
      <div className="sidebar-brand">
        <div className="brand-icon">
          <SunDim size={20} />
        </div>
        <div className="brand-name">
          Khulis<br />
          <span style={{ fontSize: '11px', fontWeight: '500', color: 'var(--text-secondary)' }}>人员与薪酬管理</span>
        </div>
      </div>

      <ul className="sidebar-menu">
        {menuItems.map((item) => {
          const Icon = item.icon;
          return (
            <li key={item.id} className="menu-item">
              <a 
                className={`menu-link ${activeTab === item.id ? 'active' : ''}`}
                onClick={() => setActiveTab(item.id)}
              >
                <Icon size={18} />
                <span>{item.label}</span>
              </a>
            </li>
          );
        })}
      </ul>

      <div className="sidebar-footer" style={{ justifyContent: 'center' }}>
        {isLoggedIn ? (
          <button 
            onClick={onLogout} 
            className="btn btn-secondary btn-sm btn-block" 
            style={{ padding: '8px 12px', display: 'flex', alignItems: 'center', justifyContent: 'center', gap: '6px', color: 'var(--color-danger)' }}
            title="注销管理员账号"
          >
            <LogOut size={14} />
            <span>安全登出 (Admin)</span>
          </button>
        ) : (
          <button 
            onClick={onOpenLogin} 
            className="btn btn-primary btn-sm btn-block" 
            style={{ padding: '8px 12px', display: 'flex', alignItems: 'center', justifyContent: 'center', gap: '6px' }}
            title="登录管理员账号以修改数据"
          >
            <LogIn size={14} />
            <span>管理员登录</span>
          </button>
        )}
      </div>
    </aside>
  );
}
