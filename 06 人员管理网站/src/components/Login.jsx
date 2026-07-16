import React, { useState } from 'react';
import { Shield, Key, User, SunDim } from 'lucide-react';

export default function Login({ onLogin }) {
  const [username, setUsername] = useState('');
  const [password, setPassword] = useState('');
  const [error, setError] = useState('');

  const handleSubmit = (e) => {
    e.preventDefault();
    if (username === 'Admin' && password === 'GEPEC9988') {
      onLogin();
    } else {
      setError('用户名或密码错误，请重试');
    }
  };

  return (
    <div className="login-container">
      <div className="login-bg-decor"></div>
      <div className="login-bg-decor-2"></div>
      
      <div className="card card-glass login-card">
        <div className="login-logo">
          <SunDim size={32} className="icon-rotate" />
        </div>
        <h2 className="login-title">Khulis 人员与薪酬管理系统</h2>
        <p className="login-subtitle">综合部数据管理中心 (Admin Control)</p>
        
        {error && (
          <div style={{
            backgroundColor: 'rgba(239, 68, 68, 0.1)',
            color: 'var(--color-danger)',
            padding: '10px',
            borderRadius: '8px',
            fontSize: '13px',
            marginBottom: '20px',
            fontWeight: '500',
            border: '1px solid rgba(239, 68, 68, 0.2)'
          }}>
            {error}
          </div>
        )}

        <form onSubmit={handleSubmit}>
          <div className="form-group">
            <label className="form-label">管理员账号</label>
            <div className="input-wrapper">
              <User className="input-icon" size={18} />
              <input
                type="text"
                className="form-input"
                placeholder="请输入用户名"
                value={username}
                onChange={(e) => setUsername(e.target.value)}
                required
              />
            </div>
          </div>

          <div className="form-group">
            <label className="form-label">访问密码</label>
            <div className="input-wrapper">
              <Key className="input-icon" size={18} />
              <input
                type="password"
                className="form-input"
                placeholder="请输入密码"
                value={password}
                onChange={(e) => setPassword(e.target.value)}
                required
              />
            </div>
          </div>

          <button type="submit" className="btn btn-primary btn-block" style={{ marginTop: '12px' }}>
            <Shield size={18} />
            安全登录
          </button>
        </form>
        
        <div style={{ marginTop: '24px', fontSize: '11px', color: 'var(--text-muted)' }}>
          提示：本系统专为综合部人员与薪酬数据维护设计
        </div>
      </div>
    </div>
  );
}
