import React, { useState } from 'react';
import { Shield, Key, User, SunDim, Sparkles } from 'lucide-react';

export default function Login({ onLogin, isModal = false }) {
  const [username, setUsername] = useState('');
  const [password, setPassword] = useState('');
  const [error, setError] = useState('');
  const [isSubmitting, setIsSubmitting] = useState(false);

  const handleSubmit = (e) => {
    e.preventDefault();
    setIsSubmitting(true);
    setError('');

    // 加一个 600ms 的逼真微交互登录过渡延时，让按钮流光更具实感
    setTimeout(() => {
      const cleanedUser = username.trim().toLowerCase();
      const cleanedPass = password.trim();

      const accounts = {
        'gaga': 'gaga99',
        'ying': 'ying88',
        'hua': 'hua77',
        'wang': 'wang66'
      };

      if (accounts[cleanedUser] && accounts[cleanedUser] === cleanedPass) {
        onLogin();
      } else {
        setError('用户名或访问密码不正确');
        setIsSubmitting(false);
      }
    }, 600);
  };

  const loginCardContent = (
    <div className={`login-card-inner ${isModal ? 'is-in-modal' : ''}`}>
      {/* 炫彩流光边框 */}
      <div className="login-card-glow"></div>
      
      <div className="login-logo-container">
        <div className="login-logo-glow-bg"></div>
        <div className="login-logo-circle">
          <SunDim size={32} className="login-logo-sun" />
        </div>
      </div>
      
      <h2 className="login-title-new">
        Khulis <span className="title-gradient-suffix">Portal</span>
      </h2>
      <p className="login-subtitle-new">
        {isModal ? '🔒 敏感写操作鉴权' : '综合部数据管理中心 (Admin Control)'}
      </p>

      {error && (
        <div className="login-error-toast">
          <Sparkles size={14} className="error-decor-icon" />
          <span>{error}</span>
        </div>
      )}

      <form onSubmit={handleSubmit} className="login-form-fields">
        <div className="form-group-custom">
          <label className="form-label-custom">管理员账号</label>
          <div className="input-wrapper-custom">
            <User className="input-icon-custom icon-user" size={18} />
            <input
              type="text"
              className="form-input-custom"
              placeholder="请输入用户名"
              value={username}
              onChange={(e) => setUsername(e.target.value)}
              required
              disabled={isSubmitting}
            />
            <div className="input-focus-line"></div>
          </div>
        </div>

        <div className="form-group-custom">
          <label className="form-label-custom">访问密码</label>
          <div className="input-wrapper-custom">
            <Key className="input-icon-custom icon-key" size={18} />
            <input
              type="password"
              className="form-input-custom"
              placeholder="请输入密码"
              value={password}
              onChange={(e) => setPassword(e.target.value)}
              required
              disabled={isSubmitting}
            />
            <div className="input-focus-line"></div>
          </div>
        </div>

        <button 
          type="submit" 
          className={`btn-login-submit ${isSubmitting ? 'submitting' : ''}`}
          disabled={isSubmitting}
        >
          <div className="btn-shine"></div>
          {isSubmitting ? (
            <div className="login-loader"></div>
          ) : (
            <>
              <Shield size={18} className="btn-shield-icon" />
              <span>验证并登录</span>
            </>
          )}
        </button>
      </form>
      
      <div className="login-footer-hint">
        🔒 仅限管理员进行新增、修改、同步及清空操作
      </div>
    </div>
  );

  // 如果是在弹窗里渲染，直接输出卡片体本身即可，防止外层 100vh 覆盖全屏导致排版灾难
  if (isModal) {
    return (
      <div className="login-modal-card-wrapper">
        {loginCardContent}
      </div>
    );
  }

  // 独立全屏界面模式下，渲染极其华丽的极光流光气泡背景装饰
  return (
    <div className="login-container-new">
      <div className="aurora-glow aurora-1"></div>
      <div className="aurora-glow aurora-2"></div>
      <div className="aurora-glow aurora-3"></div>
      <div className="grid-decor-pattern"></div>
      
      <div className="login-card-standalone">
        {loginCardContent}
      </div>
    </div>
  );
}
