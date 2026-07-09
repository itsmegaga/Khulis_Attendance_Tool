import React from 'react';
import { 
  Users, 
  CalendarClock, 
  UserMinus, 
  CircleDollarSign, 
  History, 
  Database,
  Sun,
  Moon,
  LogOut,
  SunDim
} from 'lucide-react';

export default function Sidebar({ activeTab, setActiveTab, onLogout, theme, toggleTheme }) {
  const menuItems = [
    { id: 'personnel', label: '人员数据库', icon: Users },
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
          GEPEC 光伏项目<br />
          <span style={{ fontSize: '12px', fontWeight: '500', color: 'var(--text-secondary)' }}>人员与薪酬管理</span>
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

      <div className="sidebar-footer">
        <button 
          onClick={toggleTheme} 
          className="btn btn-secondary btn-sm" 
          style={{ padding: '8px 12px', display: 'flex', alignItems: 'center', gap: '6px' }}
          title={theme === 'dark' ? '切换到明亮模式' : '切换到暗黑模式'}
        >
          {theme === 'dark' ? <Sun size={14} /> : <Moon size={14} />}
          <span>{theme === 'dark' ? '日间' : '夜间'}</span>
        </button>

        <button 
          onClick={onLogout} 
          className="btn btn-secondary btn-sm" 
          style={{ padding: '8px 12px', display: 'flex', alignItems: 'center', gap: '6px', color: 'var(--color-danger)' }}
          title="注销管理员账号"
        >
          <LogOut size={14} />
          <span>登出</span>
        </button>
      </div>
    </aside>
  );
}
