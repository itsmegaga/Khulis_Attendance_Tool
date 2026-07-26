import React, { useState, useEffect } from 'react';
import Login from './components/Login';
import Sidebar from './components/Sidebar';
import PersonnelList from './components/PersonnelList';
import WeeklyCheck from './components/WeeklyCheck';
import Transfer from './components/Transfer';
import Salary from './components/Salary';
import SystemLog from './components/SystemLog';
import Settings from './components/Settings';
import MobilisationList from './components/MobilisationList';

// 初始演示数据 Mock
const MOCK_PERSONNEL = [
  { name: 'Li Ming', position: 'Project Manager', iqama: 'IQAMA2001', deliId: '1001', passport: 'PP001', nationality: 'China', company: 'GEPEC', department: 'Admin', onJobStatus: 'On', onJobDescription: '', project: '阿尔舒巴赫光伏项目', entryDate: '2025-01-10' },
  { name: 'Ali Al-Subaie', position: 'Safety Engineer', iqama: 'IQAMA2002', deliId: '1002', passport: 'PP002', nationality: 'Saudi', company: 'GEPEC', department: 'HSE', onJobStatus: 'On', onJobDescription: '', project: '阿尔舒巴赫光伏项目', entryDate: '2025-03-15' },
  { name: 'John Doe', position: 'Civil Engineer', iqama: 'IQAMA2003', deliId: '1003', passport: 'PP003', nationality: 'India', company: 'Subcontractor A', department: 'Civil', onJobStatus: 'On', onJobDescription: '', project: '阿尔舒巴赫光伏项目', entryDate: '2025-05-01' },
  { name: 'Wang Wu', position: 'Quality Inspector', iqama: 'IQAMA2004', deliId: '1004', passport: 'PP004', nationality: 'China', company: 'GEPEC', department: 'QAQC', onJobStatus: 'Off', onJobDescription: '2026-06-01 退场去往利雅得二期', project: '退场', entryDate: '2025-02-18' },
  { name: 'Mohammed Ali', position: 'Electrician', iqama: 'IQAMA2005', deliId: '1005', passport: 'PP005', nationality: 'Pakistan', company: 'Subcontractor B', department: 'Electrical', onJobStatus: 'On', onJobDescription: '', project: '阿尔舒巴赫光伏项目', entryDate: '2025-06-20' }
];

const MOCK_SALARY = [
  { iqama: 'IQAMA2001', name: 'Li Ming', month: '2026-06', cycle: '2026-05-16至2026-06-15', amount: 15000, paymentType: 'Company IQAMA', currency: 'SAR' },
  { iqama: 'IQAMA2002', name: 'Ali Al-Subaie', month: '2026-06', cycle: '2026-05-16至2026-06-15', amount: 12000, paymentType: 'Company IQAMA', currency: 'SAR' },
  { iqama: 'IQAMA2003', name: 'John Doe', month: '2026-06', cycle: '2026-05-16至2026-06-15', amount: 8000, paymentType: 'Freelancer', currency: 'SAR' },
  { iqama: 'IQAMA2005', name: 'Mohammed Ali', month: '2026-06', cycle: '2026-05-16至2026-06-15', amount: 4500, paymentType: 'Cash', currency: 'SAR' },
  { iqama: 'IQAMA2001', name: 'Li Ming', month: '2026-07', cycle: '2026-06-16至2026-07-15', amount: 15000, paymentType: 'Company IQAMA', currency: 'SAR' },
  { iqama: 'IQAMA2002', name: 'Ali Al-Subaie', month: '2026-07', cycle: '2026-06-16至2026-07-15', amount: 12000, paymentType: 'Company IQAMA', currency: 'SAR' },
  { iqama: 'IQAMA2003', name: 'John Doe', month: '2026-07', cycle: '2026-06-16至2026-07-15', amount: 8500, paymentType: 'Freelancer', currency: 'SAR' }
];

export default function App() {
  // 1. 管理员登录状态
  const [isLoggedIn, setIsLoggedIn] = useState(() => {
    return sessionStorage.getItem('admin_logged') === 'true';
  });

  // 控制内置登录 Modal 显示/隐藏的状态
  const [showLoginModal, setShowLoginModal] = useState(false);

  // 2. 当前功能 Tab 页
  const [activeTab, setActiveTab] = useState('personnel');

  // 3. UI 主题模式
  const [theme, setTheme] = useState('light');

  // 4. 右下角全局 Toasts
  const [toasts, setToasts] = useState([]);

  // 5. 核心数据库 States
  const [personnelList, setPersonnelList] = useState([]);
  const [salaryList, setSalaryList] = useState([]);
  const [personnelHistory, setPersonnelHistory] = useState([]);
  const [operationLogs, setOperationLogs] = useState([]);
  const [mobilisationList, setMobilisationList] = useState([]);

  // 加载本地 LocalStorage 数据
  useEffect(() => {
    const localPersonnel = localStorage.getItem('gepec_personnel');
    const localSalary = localStorage.getItem('gepec_salary');
    const localHistory = localStorage.getItem('gepec_history');
    const localLogs = localStorage.getItem('gepec_logs');

    if (localPersonnel) {
      const list = JSON.parse(localPersonnel);
      let needsSave = false;
      const updatedList = list.map(p => {
        let updatedPerson = { ...p };
        let personModified = false;
        const desc = p.onJobDescription || '';

        // 1. 自动校准备注为今天的周盘点自动录入
        if (desc === '周盘点系统自动录入' || desc.includes('周度盘点自动录入')) {
          if (desc !== '7月12日周度盘点自动录入') {
            updatedPerson.onJobDescription = '7月12日周度盘点自动录入';
            personModified = true;
          }
        }

        // 2. 自动校准当前项目为“福里斯”
        const finalDesc = updatedPerson.onJobDescription || '';
        if (finalDesc === '7月12日周度盘点自动录入') {
          if (updatedPerson.project !== '福里斯') {
            updatedPerson.project = '福里斯';
            personModified = true;
          }
        }

        // 3. 历史数据自愈与前缀清洗：
        // 3.1 对没有 Deli ID 的数据自动生成纯数字 ID
        if (!updatedPerson.deliId) {
          const iqamaStr = (updatedPerson.iqama || '').trim();
          if (iqamaStr) {
            const last6 = iqamaStr.slice(-6);
            if (last6.length < 6) {
              updatedPerson.deliId = last6;
            } else if (last6[0] === '0') {
              updatedPerson.deliId = iqamaStr.slice(-5);
            } else {
              updatedPerson.deliId = last6;
            }
            personModified = true;
          }
        } else if (String(updatedPerson.deliId).startsWith('DL')) {
          // 3.2 对已经带有 DL 前缀的旧数据剥离 DL 恢复纯数字以对齐新版样式
          updatedPerson.deliId = String(updatedPerson.deliId).substring(2);
          personModified = true;
        }

        if (personModified) {
          needsSave = true;
          return updatedPerson;
        }
        return p;
      });

      setPersonnelList(updatedList);
      if (needsSave) {
        localStorage.setItem('gepec_personnel', JSON.stringify(updatedList));
      }
    }
    if (localSalary) setSalaryList(JSON.parse(localSalary));
    if (localHistory) setPersonnelHistory(JSON.parse(localHistory));
    if (localLogs) setOperationLogs(JSON.parse(localLogs));
    
    // 加载并智能校准暂存库与人员库的重合状态
    const localMobilisation = localStorage.getItem('gepec_mobilisation');
    if (localMobilisation) {
      let mobList = JSON.parse(localMobilisation);
      if (localPersonnel) {
        const pList = JSON.parse(localPersonnel);
        let mobNeedsSave = false;
        const alignedMob = mobList.map(mob => {
          const exists = pList.some(p => p.iqama === mob.iqama);
          if (exists && mob.status !== 'Synced') {
            mobNeedsSave = true;
            return {
              ...mob,
              status: 'Synced',
              syncNote: mob.syncNote === '未关联' ? '已存在于人员总账中' : mob.syncNote
            };
          }
          return mob;
        });
        if (mobNeedsSave) {
          mobList = alignedMob;
          localStorage.setItem('gepec_mobilisation', JSON.stringify(alignedMob));
        }
      }
      setMobilisationList(mobList);
    }
  }, []);

  // 设置并同步主题
  useEffect(() => {
    document.documentElement.setAttribute('data-theme', 'light');
    localStorage.setItem('app_theme', 'light');
  }, []);

  // Toast 添加器
  const addToast = (message, type = 'info') => {
    const id = Date.now() + Math.random().toString(36).substr(2, 5);
    setToasts(prev => [...prev, { id, message, type }]);
    
    // 3秒后自动消失
    setTimeout(() => {
      setToasts(prev => prev.filter(t => t.id !== id));
    }, 3000);
  };

  const handleLogin = () => {
    setIsLoggedIn(true);
    sessionStorage.setItem('admin_logged', 'true');
    setShowLoginModal(false);
    addToast('管理员登录成功，欢迎访问！', 'success');
  };

  const handleLogout = () => {
    setIsLoggedIn(false);
    sessionStorage.removeItem('admin_logged');
    addToast('管理员账号已安全登出', 'info');
  };



  // 校验管理员权限，未登录则自动弹起登录框
  const checkAdminAuth = () => {
    if (!isLoggedIn) {
      addToast('您当前处于只读模式，请先登录管理员账号！', 'warning');
      setShowLoginModal(true);
      return false;
    }
    return true;
  };

  // ==================== 数据库变更的核心修改器并同步 LocalStorage ====================

  // 保存人员表
  const savePersonnelList = (newList) => {
    setPersonnelList(newList);
    localStorage.setItem('gepec_personnel', JSON.stringify(newList));
  };

  // 保存安全培训暂存表
  const saveMobilisationList = (newList) => {
    setMobilisationList(newList);
    localStorage.setItem('gepec_mobilisation', JSON.stringify(newList));
  };

  // 保存工资表
  const saveSalaryList = (newList) => {
    setSalaryList(newList);
    localStorage.setItem('gepec_salary', JSON.stringify(newList));
  };

  // 保存异动历史表
  const savePersonnelHistory = (newList) => {
    setPersonnelHistory(newList);
    localStorage.setItem('gepec_history', JSON.stringify(newList));
  };

  // 保存审计日志表
  const saveOperationLogs = (newList) => {
    setOperationLogs(newList);
    localStorage.setItem('gepec_logs', JSON.stringify(newList));
  };

  // 辅助：生成异动记录
  const createHistoryRecord = (iqama, name, type, beforeValue, afterValue) => {
    const now = new Date();
    return {
      id: `hist_${Date.now()}_${Math.random().toString(36).substr(2, 5)}`,
      iqama,
      name,
      changeDate: now.toLocaleString('zh-CN', { timeZone: 'Asia/Riyadh' }) || now.toLocaleString(),
      type,
      beforeValue,
      afterValue
    };
  };

  // 辅助：生成审计日志
  const createAuditLog = (action, beforeData, afterData) => {
    const now = new Date();
    return {
      id: `log_${Date.now()}_${Math.random().toString(36).substr(2, 5)}`,
      timestamp: now.toLocaleString('zh-CN', { timeZone: 'Asia/Riyadh' }) || now.toLocaleString(),
      operator: 'Admin',
      action,
      beforeData,
      afterData
    };
  };

  // 批量导入初始人员数据库
  const handleImportPersonnelExcel = (importedPeople) => {
    if (!checkAdminAuth()) return;
    let updatedPersonnel = [...personnelList];
    const newHistories = [];
    const auditLogs = [];

    importedPeople.forEach(person => {
      const index = updatedPersonnel.findIndex(p => p.iqama === person.iqama);
      if (index !== -1) {
        // 重复的 IQAMA，覆盖
        const old = { ...updatedPersonnel[index] };
        updatedPersonnel[index] = {
          ...updatedPersonnel[index],
          ...person
        };
        
        // 跟踪重要的属性异动并写入异动表
        const fields = ['position', 'company', 'department', 'project', 'onJobStatus'];
        fields.forEach(field => {
          if (old[field] !== person[field] && person[field] !== undefined) {
            let beforeVal = old[field] || '无';
            let afterVal = person[field];
            if (field === 'onJobStatus') {
              beforeVal = beforeVal === 'On' ? '在职 (On)' : '离职 (Off)';
              afterVal = afterVal === 'On' ? '在职 (On)' : '离职 (Off)';
            }
            newHistories.push(createHistoryRecord(
              person.iqama,
              person.name,
              field === 'project' ? '项目变更' : field === 'position' ? '职位变更' : field === 'department' ? '部门变更' : field === 'company' ? '公司变更' : '状态变更',
              beforeVal,
              afterVal
            ));
          }
        });
        
        auditLogs.push(createAuditLog(`批量导入：覆盖更新员工档案 [${person.name}]`, old, updatedPersonnel[index]));
      } else {
        // 全新插入
        updatedPersonnel.push(person);
        newHistories.push(createHistoryRecord(
          person.iqama,
          person.name,
          '状态变更',
          '未录入',
          person.onJobStatus === 'On' ? '在职 (On)' : '离职 (Off)'
        ));
        auditLogs.push(createAuditLog(`批量导入：新增员工档案 [${person.name}]`, null, person));
      }
    });

    savePersonnelList(updatedPersonnel);
    if (newHistories.length > 0) {
      savePersonnelHistory([...newHistories, ...personnelHistory]);
    }
    saveOperationLogs([...auditLogs, ...operationLogs]);
  };

  // 1. 新增人员
  const handleAddPersonnel = (person) => {
    if (!checkAdminAuth()) return;
    const newList = [...personnelList, person];
    savePersonnelList(newList);

    // 异动记录
    const histRecord = createHistoryRecord(person.iqama, person.name, '状态变更', '未入场', '入场 (On)');
    savePersonnelHistory([histRecord, ...personnelHistory]);

    // 审计日志
    const auditLog = createAuditLog('手动录入新员工档案', null, person);
    saveOperationLogs([auditLog, ...operationLogs]);
  };

  // 2. 更新人员（包含双击行内保存）
  const handleUpdatePersonnel = (iqama, updates) => {
    if (!checkAdminAuth()) return;
    let oldPerson = null;
    let newPerson = null;

    const newList = personnelList.map(p => {
      if (p.iqama === iqama) {
        oldPerson = { ...p };
        newPerson = { ...p, ...updates };
        return newPerson;
      }
      return p;
    });

    if (!oldPerson) return;
    savePersonnelList(newList);

    // 检查字段变动，生成异动记录
    const newHistories = [];
    const fieldsToTrack = [
      { key: 'project', label: '项目变更' },
      { key: 'position', label: '职位变更' },
      { key: 'department', label: '部门变更' },
      { key: 'company', label: '公司变更' },
      { key: 'onJobStatus', label: '状态变更' }
    ];

    fieldsToTrack.forEach(item => {
      if (updates[item.key] !== undefined && oldPerson[item.key] !== updates[item.key]) {
        let beforeVal = oldPerson[item.key];
        let afterVal = updates[item.key];
        
        if (item.key === 'onJobStatus') {
          beforeVal = beforeVal === 'On' ? '在职 (On)' : '退场 (Off)';
          afterVal = afterVal === 'On' ? '在职 (On)' : '退场 (Off)';
        }

        newHistories.push(createHistoryRecord(iqama, oldPerson.name, item.label, beforeVal, afterVal));
      }
    });

    if (newHistories.length > 0) {
      savePersonnelHistory([...newHistories, ...personnelHistory]);
    }

    // 记录审计日志
    const auditLog = createAuditLog(`修改员工信息 [${oldPerson.name}]`, oldPerson, newPerson);
    saveOperationLogs([auditLog, ...operationLogs]);
  };

  // 3. 删除人员
  const handleDeletePersonnel = (iqama) => {
    if (!checkAdminAuth()) return;
    const oldPerson = personnelList.find(p => p.iqama === iqama);
    if (!oldPerson) return;

    const newList = personnelList.filter(p => p.iqama !== iqama);
    savePersonnelList(newList);

    // 审计日志
    const auditLog = createAuditLog(`彻底删除员工档案 [${oldPerson.name}]`, oldPerson, null);
    saveOperationLogs([auditLog, ...operationLogs]);
  };

  // 4. 周度盘点批量确认与执行
  const handleConfirmReconciliation = (confirmedDiffs) => {
    if (!checkAdminAuth()) return;
    let updatedPersonnel = [...personnelList];
    const newHistories = [];
    const auditLogs = [];

    confirmedDiffs.forEach(diff => {
      const dbPersonIndex = updatedPersonnel.findIndex(p => p.iqama === diff.iqama);

      if (diff.type === '新增') {
        // 在主表加入新在职人员
        updatedPersonnel.push(diff.tempPerson);
        newHistories.push(createHistoryRecord(diff.iqama, diff.name, '状态变更', '无记录', '在职 (On)'));
        auditLogs.push(createAuditLog(`周盘点：确认新增员工 [${diff.name}]`, null, diff.tempPerson));
      } else if (diff.type === '减少') {
        // 主表置为离场
        if (dbPersonIndex !== -1) {
          const old = { ...updatedPersonnel[dbPersonIndex] };
          updatedPersonnel[dbPersonIndex] = {
            ...updatedPersonnel[dbPersonIndex],
            onJobStatus: 'Off',
            project: '退场',
            onJobDescription: diff.tempPerson.onJobDescription
          };
          newHistories.push(createHistoryRecord(diff.iqama, diff.name, '状态变更', '在职 (On)', '离职 (Off)'));
          auditLogs.push(createAuditLog(`周盘点：确认退场员工 [${diff.name}]`, old, updatedPersonnel[dbPersonIndex]));
        }
      } else {
        // 变更 (职位/公司/部门)
        if (dbPersonIndex !== -1) {
          const old = { ...updatedPersonnel[dbPersonIndex] };
          updatedPersonnel[dbPersonIndex] = {
            ...updatedPersonnel[dbPersonIndex],
            [diff.changeKey]: diff.after
          };
          newHistories.push(createHistoryRecord(diff.iqama, diff.name, diff.type, diff.before, diff.after));
          auditLogs.push(createAuditLog(`周盘点：确认变更员工 [${diff.name}] 的 ${diff.changeKey}`, old, updatedPersonnel[dbPersonIndex]));
        }
      }
    });

    savePersonnelList(updatedPersonnel);
    savePersonnelHistory([...newHistories, ...personnelHistory]);
    saveOperationLogs([...auditLogs, ...operationLogs]);

    // 同步更新安全培训暂存库的状态为已入账
    const riyadhDateStr = new Date().toLocaleDateString('zh-CN', { timeZone: 'Asia/Riyadh' }) || new Date().toISOString().split('T')[0];
    let syncDateComment = riyadhDateStr;
    try {
      const parts = riyadhDateStr.split('/');
      if (parts.length === 3) {
        syncDateComment = `${parts[0]}-${parts[1].padStart(2, '0')}-${parts[2].padStart(2, '0')}`;
      }
    } catch(e) {}

    let mobListChanged = false;
    const updatedMobList = mobilisationList.map(mob => {
      const isAdded = confirmedDiffs.some(diff => diff.type === '新增' && diff.iqama === mob.iqama);
      if (isAdded && mob.status !== 'Synced') {
        mobListChanged = true;
        return {
          ...mob,
          status: 'Synced',
          syncNote: `已列入人员总账，于 ${syncDateComment} 同步`
        };
      }
      return mob;
    });

    if (mobListChanged) {
      saveMobilisationList(updatedMobList);
    }
  };

  // 5. 批量执行调离
  const handleExecuteTransfer = (matchedTransfers) => {
    if (!checkAdminAuth()) return;
    let updatedPersonnel = [...personnelList];
    const newHistories = [];
    const auditLogs = [];

    matchedTransfers.forEach(({ item, dbPerson }) => {
      const dbPersonIndex = updatedPersonnel.findIndex(p => p.iqama === dbPerson.iqama);
      
      if (dbPersonIndex !== -1) {
        const old = { ...updatedPersonnel[dbPersonIndex] };
        
        // 追加 On Job Description
        const descString = item.transferDate + ' 调至 ' + item.destinationProject;
        const newDesc = old.onJobDescription 
          ? `${old.onJobDescription} | ${descString}`
          : descString;

        updatedPersonnel[dbPersonIndex] = {
          ...updatedPersonnel[dbPersonIndex],
          project: item.destinationProject,
          onJobStatus: 'Off', // 调离当前项目，置为退场状态
          onJobDescription: newDesc
        };

        // 异动
        newHistories.push(createHistoryRecord(item.iqama, old.name, '项目变更', old.project || '无', item.destinationProject));
        newHistories.push(createHistoryRecord(item.iqama, old.name, '状态变更', '在职 (On)', '离职 (Off)'));
        
        auditLogs.push(createAuditLog(`执行调离：员工 [${old.name}]`, old, updatedPersonnel[dbPersonIndex]));
      }
    });

    savePersonnelList(updatedPersonnel);
    savePersonnelHistory([...newHistories, ...personnelHistory]);
    saveOperationLogs([...auditLogs, ...operationLogs]);
  };

  // 6. 保存或覆盖薪资 (支持多条批量)
  const handleSaveSalary = (salaryEntries) => {
    if (!checkAdminAuth()) return;
    let updatedSalary = [...salaryList];
    const auditLogs = [];

    salaryEntries.forEach(entry => {
      // 检查相同周期+iqama
      const index = updatedSalary.findIndex(s => s.iqama === entry.iqama && s.cycle === entry.cycle);
      
      if (index !== -1) {
        const old = { ...updatedSalary[index] };
        updatedSalary[index] = { ...updatedSalary[index], ...entry };
        auditLogs.push(createAuditLog(`薪酬管理：覆盖原有薪资账单 [${entry.name} - ${entry.cycle}]`, old, updatedSalary[index]));
      } else {
        updatedSalary.push(entry);
        auditLogs.push(createAuditLog(`薪酬管理：新增薪资账单 [${entry.name} - ${entry.cycle}]`, null, entry));
      }
    });

    saveSalaryList(updatedSalary);
    saveOperationLogs([...auditLogs, ...operationLogs]);
  };

  // 7. 删除薪酬
  const handleDeleteSalary = (iqama, cycle) => {
    if (!checkAdminAuth()) return;
    const oldEntry = salaryList.find(s => s.iqama === iqama && s.cycle === cycle);
    if (!oldEntry) return;

    const newList = salaryList.filter(s => !(s.iqama === iqama && s.cycle === cycle));
    saveSalaryList(newList);

    // 审计日志
    const auditLog = createAuditLog(`薪酬管理：删除了薪资账单 [${oldEntry.name} - ${oldEntry.cycle}]`, oldEntry, null);
    saveOperationLogs([auditLog, ...operationLogs]);
  };

  // 7.2 批量删除指定月份/账期的全部薪酬
  const handleDeleteMonthSalary = (month) => {
    if (!checkAdminAuth()) return;
    const targets = salaryList.filter(s => s.month === month);
    const countBefore = targets.length;
    if (countBefore === 0) {
      addToast(`账期 ${month} 下没有任何已录入的薪资明细`, 'info');
      return;
    }

    const newList = salaryList.filter(s => s.month !== month);
    saveSalaryList(newList);

    // 审计日志
    const auditLog = createAuditLog(`薪酬管理：批量删除了整个账期 [${month}] 下的所有薪资数据（共 ${countBefore} 条记录）`, null, null);
    saveOperationLogs([auditLog, ...operationLogs]);
    addToast(`成功清空 [${month}] 账期共 ${countBefore} 条薪酬记录！`, 'success');
  };

  // 8. 备份导出数据 (JSON 下载)
  const handleExportData = () => {
    const databaseBackup = {
      personnelList,
      salaryList,
      personnelHistory,
      operationLogs
    };

    const dataStr = "data:text/json;charset=utf-8," + encodeURIComponent(JSON.stringify(databaseBackup, null, 2));
    const downloadAnchor = document.createElement('a');
    
    const now = new Date();
    const dateStr = now.toISOString().slice(0, 10).replace(/-/g, '');
    
    downloadAnchor.setAttribute("href", dataStr);
    downloadAnchor.setAttribute("download", `GEPEC_PV_Backup_${dateStr}.json`);
    document.body.appendChild(downloadAnchor);
    downloadAnchor.click();
    downloadAnchor.remove();
    addToast('数据备份文件导出成功', 'success');
  };

  // 9. 备份导入数据恢复
  const handleImportData = (jsonData) => {
    if (!checkAdminAuth()) return;
    savePersonnelList(jsonData.personnelList || []);
    saveSalaryList(jsonData.salaryList || []);
    savePersonnelHistory(jsonData.personnelHistory || []);
    
    // 追加一条审计日志
    const restoreLog = createAuditLog('系统通过外部 JSON 备份执行了全局恢复', null, { 
      personnelCount: (jsonData.personnelList || []).length,
      salaryCount: (jsonData.salaryList || []).length
    });
    saveOperationLogs([restoreLog, ...(jsonData.operationLogs || [])]);
  };

  // 10. 重置全部数据
  const handleResetData = () => {
    if (!checkAdminAuth()) return;
    savePersonnelList([]);
    saveSalaryList([]);
    savePersonnelHistory([]);
    saveOperationLogs([createAuditLog('初始化系统：清空了全部本地数据库', null, null)]);
  };

  // 11. 装载 Mock 演示数据
  const handleLoadMockData = () => {
    if (!checkAdminAuth()) return;
    savePersonnelList(MOCK_PERSONNEL);
    saveSalaryList(MOCK_SALARY);
    
    // 初始化一些异动历史和审计日志
    const mockHist = MOCK_PERSONNEL.map(p => 
      createHistoryRecord(p.iqama, p.name, '状态变更', '未录入', p.onJobStatus === 'On' ? '在职 (On)' : '离职 (Off)')
    );
    savePersonnelHistory(mockHist);
    
    const mockAudit = createAuditLog('装载系统预设光伏项目演示数据', null, { personnelCount: MOCK_PERSONNEL.length, salaryCount: MOCK_SALARY.length });
    saveOperationLogs([mockAudit]);
  };

  // 渲染具体子页面组件
  const renderActivePage = () => {
    switch (activeTab) {
      case 'personnel':
        return (
          <PersonnelList 
            personnelList={personnelList}
            isLoggedIn={isLoggedIn}
            onRequireLogin={() => setShowLoginModal(true)}
            onAddPersonnel={handleAddPersonnel}
            onUpdatePersonnel={handleUpdatePersonnel}
            onDeletePersonnel={handleDeletePersonnel}
            onImportPersonnel={handleImportPersonnelExcel}
            addToast={addToast}
          />
        );
      case 'mobilisation':
        return (
          <MobilisationList 
            mobilisationList={mobilisationList}
            personnelList={personnelList}
            isLoggedIn={isLoggedIn}
            onRequireLogin={() => setShowLoginModal(true)}
            onUpdateMobilisation={saveMobilisationList}
            addToast={addToast}
          />
        );
      case 'reconciliation':
        return (
          <WeeklyCheck 
            personnelList={personnelList}
            mobilisationList={mobilisationList}
            isLoggedIn={isLoggedIn}
            onRequireLogin={() => setShowLoginModal(true)}
            onConfirmReconciliation={handleConfirmReconciliation}
            addToast={addToast}
          />
        );
      case 'transfer':
        return (
          <Transfer 
            personnelList={personnelList}
            isLoggedIn={isLoggedIn}
            onRequireLogin={() => setShowLoginModal(true)}
            onExecuteTransfer={handleExecuteTransfer}
            onAddPersonnel={handleAddPersonnel}
            addToast={addToast}
          />
        );
      case 'salary':
        return (
          <Salary 
            personnelList={personnelList}
            salaryList={salaryList}
            isLoggedIn={isLoggedIn}
            onRequireLogin={() => setShowLoginModal(true)}
            onSaveSalary={handleSaveSalary}
            onDeleteSalary={handleDeleteSalary}
            onDeleteMonthSalary={handleDeleteMonthSalary}
            addToast={addToast}
          />
        );
      case 'history':
        return (
          <SystemLog 
            personnelHistory={personnelHistory}
            operationLogs={operationLogs}
            onClearLogs={() => {
              savePersonnelHistory([]);
              saveOperationLogs([]);
            }}
            addToast={addToast}
          />
        );
      case 'settings':
        return (
          <Settings 
            isLoggedIn={isLoggedIn}
            onRequireLogin={() => setShowLoginModal(true)}
            onExportData={handleExportData}
            onImportData={handleImportData}
            onResetData={handleResetData}
            onLoadMockData={handleLoadMockData}
            addToast={addToast}
          />
        );
      default:
        return <div>页面开发中...</div>;
    }
  };

  return (
    <div className="app-container">
      {/* 侧边栏菜单 */}
      <Sidebar 
        activeTab={activeTab} 
        setActiveTab={setActiveTab} 
        isLoggedIn={isLoggedIn}
        onOpenLogin={() => setShowLoginModal(true)}
        onLogout={handleLogout}
      />

      {/* 主面板工作区 */}
      <main className="main-content">
        {renderActivePage()}
      </main>

      {/* 全局悬浮 Toasts */}
      <div className="toast-container">
        {toasts.map(t => (
          <div key={t.id} className={`toast toast-${t.type}`}>
            <span>{t.message}</span>
          </div>
        ))}
      </div>

      {/* 管理员登录弹窗浮层 */}
      {showLoginModal && (
        <div className="login-modal-overlay" onClick={() => setShowLoginModal(false)}>
          <div className="login-modal-content" onClick={(e) => e.stopPropagation()}>
            <button className="login-modal-close" onClick={() => setShowLoginModal(false)}>&times;</button>
            <Login onLogin={handleLogin} isModal={true} />
          </div>
        </div>
      )}
    </div>
  );
}
