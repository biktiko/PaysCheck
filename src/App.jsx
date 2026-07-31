import React, { useState } from 'react';
import { UploadCloud, FileText, CheckCircle, XCircle, HelpCircle, Download, Search } from 'lucide-react';
import { motion, AnimatePresence } from 'framer-motion';
import { parseExcelFile, compareData, exportToExcel, compareThreeFiles, exportToExcel3Mode } from './utils';

function Dropzone({ label, onDrop, file, iconColor }) {
  const [active, setActive] = useState(false);

  const handleDragEnter = (e) => { e.preventDefault(); setActive(true); };
  const handleDragLeave = (e) => { e.preventDefault(); setActive(false); };
  const handleDragOver = (e) => { e.preventDefault(); setActive(true); };
  const handleDrop = async (e) => {
    e.preventDefault();
    setActive(false);
    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      onDrop(e.dataTransfer.files[0]);
    }
  };

  const handleChange = (e) => {
    if (e.target.files && e.target.files[0]) {
      onDrop(e.target.files[0]);
    }
  };

  return (
    <div
      className={`dropzone ${active ? 'active' : ''} ${file ? 'has-file' : ''}`}
      onDragEnter={handleDragEnter}
      onDragLeave={handleDragLeave}
      onDragOver={handleDragOver}
      onDrop={handleDrop}
      onClick={() => document.getElementById(`file-${label}`).click()}
    >
      <input 
        id={`file-${label}`} 
        type="file" 
        accept=".xlsx, .xls" 
        style={{ display: 'none' }} 
        onChange={handleChange}
      />
      {file ? (
        <motion.div initial={{ scale: 0.8, opacity: 0 }} animate={{ scale: 1, opacity: 1 }}>
          <FileText size={48} className="dropzone-icon" style={{ color: iconColor }} />
          <h3 style={{ color: iconColor }}>{file.name}</h3>
          <p>Պատրաստ է ստուգման</p>
        </motion.div>
      ) : (
        <div style={{ pointerEvents: 'none' }}>
          <UploadCloud size={48} className="dropzone-icon" />
          <h3>Ներբեռնել {label}</h3>
          <p>Քաշեք ֆայլը կամ սեղմեք</p>
        </div>
      )}
    </div>
  );
}

function StatCard({ title, value, subValue, icon: Icon, type }) {
  return (
    <motion.div className="glass-panel stat-card" initial={{ opacity: 0, y: 20 }} animate={{ opacity: 1, y: 0 }}>
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
        <span className="stat-title">{title}</span>
        <Icon size={24} className={`stat-value ${type}`} />
      </div>
      <div style={{ display: 'flex', flexDirection: 'column', gap: '0.25rem' }}>
        <div className={`stat-value ${type}`}>{value}</div>
        {subValue && (
          <div className={`stat-value ${type}`} style={{ fontSize: '1.2rem', opacity: 0.8 }}>
            {subValue}
          </div>
        )}
      </div>
    </motion.div>
  );
}

export default function App() {
  const [appMode, setAppMode] = useState('main'); // 'main' or 'sync3'
  const [transfersFile, setTransfersFile] = useState(null);
  const [payoutsFile, setPayoutsFile] = useState(null);
  const [statementFile, setStatementFile] = useState(null);
  
  const [rawTData, setRawTData] = useState(null);
  const [rawPData, setRawPData] = useState(null);
  const [rawSData, setRawSData] = useState(null);
  
  const [hasProcessed, setHasProcessed] = useState(false);
  const [activeTab, setActiveTab] = useState('matches');
  const [activeTab3, setActiveTab3] = useState('table');
  const [searchTerm, setSearchTerm] = useState('');
  const [startDate, setStartDate] = useState('');
  const [endDate, setEndDate] = useState('');
  const [isProcessing, setIsProcessing] = useState(false);
  const [ignoreName, setIgnoreName] = useState(false);
  const [useTransliteration, setUseTransliteration] = useState(false);
  const [selectedStatuses, setSelectedStatuses] = useState([]);

  const [includeFin, setIncludeFin] = useState(true);
  const [includeStat, setIncludeStat] = useState(true);
  const [includeAdm, setIncludeAdm] = useState(true);

  const handleProcess = async () => {
    if (appMode === 'main') {
      if (!transfersFile || !payoutsFile) return;
      setIsProcessing(true);
      try {
        const tData = await parseExcelFile(transfersFile, true);
        const pData = await parseExcelFile(payoutsFile, false);
        
        const statuses = new Set();
        pData.forEach(p => {
          if (p['Region'] !== 'Georgia' && p['Status']) statuses.add(p['Status']);
        });
        setSelectedStatuses(Array.from(statuses).sort());

        setRawTData(tData);
        setRawPData(pData);
        setHasProcessed(true);
        setStartDate('');
        setEndDate('');
      } catch (err) {
        alert("Ֆայլերը կարդալիս սխալ առաջացավ: Համոզվեք, որ դրանք ճիշտ Excel ֆայլեր են:");
        console.error(err);
      }
      setIsProcessing(false);
    } else {
      let missingFiles = false;
      if (includeFin && !transfersFile) missingFiles = true;
      if (includeAdm && !payoutsFile) missingFiles = true;
      if (includeStat && !statementFile && !transfersFile) missingFiles = true;

      if (missingFiles) return;

      setIsProcessing(true);
      try {
        const tData = (includeFin || includeStat) && transfersFile ? await parseExcelFile(transfersFile, true) : null;
        const sData = includeStat && statementFile ? await parseExcelFile(statementFile, true) : null;
        const pData = includeAdm && payoutsFile ? await parseExcelFile(payoutsFile, false) : [];
        
        const statuses = new Set();
        pData.forEach(p => {
          if (p['Region'] !== 'Georgia' && p['Status']) statuses.add(p['Status']);
        });
        setSelectedStatuses(Array.from(statuses).sort());

        setRawTData(tData);
        setRawSData(sData);
        setRawPData(pData);
        setHasProcessed(true);
        setStartDate('');
        setEndDate('');
      } catch (err) {
        alert("Ֆայլերը կարդալիս սխալ առաջացավ: Համոզվեք, որ դրանք ճիշտ Excel ֆայլեր են:");
        console.error(err);
      }
      setIsProcessing(false);
    }
  };

  const isInRange = (dateStr) => {
    if (!dateStr || (!startDate && !endDate)) return true;
    const d = new Date(dateStr);
    if (isNaN(d.getTime())) return false;
    d.setHours(0, 0, 0, 0);

    const start = startDate ? new Date(startDate) : new Date('1970-01-01');
    start.setHours(0, 0, 0, 0);
    
    const end = endDate ? new Date(endDate) : new Date('2099-12-31');
    end.setHours(0, 0, 0, 0);

    return d >= start && d <= end;
  };

  const availableStatuses = React.useMemo(() => {
    if (!rawPData) return [];
    const statuses = new Set();
    rawPData.forEach(p => {
      if (p['Region'] !== 'Georgia' && p['Status']) statuses.add(p['Status']);
    });
    return Array.from(statuses).sort();
  }, [rawPData]);

  // Main mode results
  const results = React.useMemo(() => {
    if (appMode !== 'main' || !rawTData || !rawPData || !hasProcessed) return null;
    const filteredPData = rawPData.filter(p => {
      if (p['Region'] === 'Georgia') return false;
      const st = p['Status'];
      if (!st) return false;
      return selectedStatuses.includes(st);
    });
    return compareData(rawTData, filteredPData, { ignoreName, useTransliteration });
  }, [appMode, rawTData, rawPData, hasProcessed, selectedStatuses, ignoreName, useTransliteration]);

  // Triple mode results
  const results3Mode = React.useMemo(() => {
    if (appMode !== 'sync3' || !hasProcessed) return null;
    const filteredPData = rawPData.filter(p => {
      if (p['Region'] === 'Georgia') return false;
      const st = p['Status'];
      if (!st) return false;
      return selectedStatuses.includes(st);
    });
    return compareThreeFiles(rawTData, rawSData, filteredPData, { 
      ignoreName, 
      useTransliteration,
      includeFin,
      includeStat,
      includeAdm
    });
  }, [appMode, rawTData, rawSData, rawPData, hasProcessed, selectedStatuses, ignoreName, useTransliteration, includeFin, includeStat, includeAdm]);

  let filteredResults = null;
  if (results) {
    filteredResults = {
      matches: results.matches.filter(m => isInRange(m.payout.modifyDay)),
      missingInPayouts: results.missingInPayouts.filter(t => isInRange(t.rawDate)),
      missingInTransfers: results.missingInTransfers.filter(p => isInRange(p.modifyDay)),
    };
  }

  let filtered3ModeResults = null;
  if (results3Mode) {
    filtered3ModeResults = {
      matches: results3Mode.matches.filter(m => {
        const dateToCheck = (m.adm && m.adm.modifyDay) ? m.adm.modifyDay : (m.fin ? m.fin.rawDate : null);
        return isInRange(dateToCheck);
      })
    };
  }

  const renderTable = () => {
    if (!filteredResults) return null;

    let dataToRender = [];
    let emptyMessage = "";

    if (activeTab === 'matches') {
      dataToRender = filteredResults.matches;
      emptyMessage = "Համընկնումներ չկան:";
    } else if (activeTab === 'missingAdmin') {
      dataToRender = filteredResults.missingInPayouts;
      emptyMessage = "Բոլոր փոխանցումները գտնվել են ադմինկայում:";
    } else if (activeTab === 'missingTransfers') {
      dataToRender = filteredResults.missingInTransfers;
      emptyMessage = "Ադմինկայի բոլոր գործարքները առկա են փոխանցումներում:";
    }

    if (searchTerm) {
      const lowerSearch = searchTerm.toLowerCase();
      dataToRender = dataToRender.filter(item => {
        const name = (item.transfer?.rawName || item.payout?.rawName || item.rawName || '').toLowerCase();
        const account = (item.transfer?.account || item.payout?.account || item.account || '').toLowerCase();
        return name.includes(lowerSearch) || account.includes(lowerSearch);
      });
    }

    if (dataToRender.length === 0) {
      return (
        <div style={{ padding: '3rem', textAlign: 'center', color: 'var(--text-secondary)' }}>
          {emptyMessage}
        </div>
      );
    }

    return (
      <div className="table-container">
        <table>
          <thead>
            <tr>
              <th>Անուն Ազգանուն</th>
              <th>Հաշվեհամար</th>
              <th>Գումար (Ֆինանսներ)</th>
              <th>Գումար (Ադմինկա)</th>
              <th>Ամսաթիվ (Ֆինանսներ)</th>
              <th>Ամսաթիվ (Ադմինկա)</th>
              <th>Կարգավիճակ</th>
            </tr>
          </thead>
          <tbody>
            {dataToRender.map((item, i) => {
              if (activeTab === 'matches') {
                return (
                  <tr key={i}>
                    <td>{item.transfer.rawName || item.payout.rawName}</td>
                    <td>{item.transfer.account || item.payout.account}</td>
                    <td>{item.transfer.rawAmount}</td>
                    <td>{item.payout.rawAmount}</td>
                    <td>{item.transfer.rawDate}</td>
                    <td>{item.payout.rawModifyDate}</td>
                    <td>
                      <span className={`badge ${item.payout.status === 'Payed' ? 'badge-success' : 'badge-warning'}`}>
                        {item.payout.status || 'N/A'}
                      </span>
                    </td>
                  </tr>
                );
              } else if (activeTab === 'missingAdmin') {
                return (
                  <tr key={i}>
                    <td>{item.rawName}</td>
                    <td>{item.account}</td>
                    <td>{item.rawAmount}</td>
                    <td>-</td>
                    <td>{item.rawDate}</td>
                    <td>-</td>
                    <td><span className="badge badge-error">Բացակայում է ադմինկայում</span></td>
                  </tr>
                );
              } else if (activeTab === 'missingTransfers') {
                return (
                  <tr key={i}>
                    <td>{item.rawName}</td>
                    <td>{item.account}</td>
                    <td>-</td>
                    <td>{item.rawAmount}</td>
                    <td>-</td>
                    <td>{item.rawModifyDate}</td>
                    <td>
                      <span className={`badge ${item.status === 'Payed' ? 'badge-success' : 'badge-warning'}`}>
                        {item.status || 'N/A'}
                      </span>
                    </td>
                  </tr>
                );
              }
              return null;
            })}
          </tbody>
        </table>
      </div>
    );
  };

  const renderTable3Mode = () => {
    if (!filtered3ModeResults) return null;

    let dataToRender = filtered3ModeResults.matches;
    
    if (searchTerm) {
      const lowerSearch = searchTerm.toLowerCase();
      dataToRender = dataToRender.filter(m => {
        const fName = (m.fin?.rawName || '').toLowerCase();
        const aName = (m.adm?.rawName || '').toLowerCase();
        const sName = (m.stat?.rawName || '').toLowerCase();
        const fAcc = (m.fin?.rawAcc || '').toLowerCase();
        const aAcc = (m.adm?.rawAcc || '').toLowerCase();
        return fName.includes(lowerSearch) || aName.includes(lowerSearch) || sName.includes(lowerSearch) || fAcc.includes(lowerSearch) || aAcc.includes(lowerSearch);
      });
    }

    if (dataToRender.length === 0) {
      return (
        <div style={{ padding: '3rem', textAlign: 'center', color: 'var(--text-secondary)' }}>
          Տվյալներ չեն գտնվել
        </div>
      );
    }

    return (
      <div className="table-container wide-table">
        <table>
          <thead>
            <tr>
              {includeFin && <th>Անուն (Ֆինանսներ)</th>}
              {includeFin && <th>Հաշվեհամար (Ֆինանսներ)</th>}
              {includeFin && <th>Գումար (Ֆինանսներ)</th>}
              {includeFin && <th>Ամսաթիվ (Ֆինանսներ)</th>}
              
              {includeStat && <th>Գումար (Քաղվածք)</th>}
              {includeStat && <th>Ստացող (Քաղվածք)</th>}
              
              {includeAdm && <th>Կարգավիճակ (Ադմինկա)</th>}
              {includeAdm && <th>Անուն (Ադմինկա)</th>}
              {includeAdm && <th>Հաշվեհամար (Ադմինկա)</th>}
              {includeAdm && <th>Գումար (Ադմինկա)</th>}
              {includeAdm && <th>Ամսաթիվ (Ադմինկա)</th>}
            </tr>
          </thead>
          <tbody>
            {dataToRender.map((m, i) => {
              return (
                <tr key={i}>
                  {includeFin && <td className={!m.fin ? 'missing-cell' : ''}>{m.fin ? m.fin.rawName : '-'}</td>}
                  {includeFin && <td className={!m.fin ? 'missing-cell' : ''}>{m.fin ? m.fin.rawAcc : '-'}</td>}
                  {includeFin && <td className={!m.fin ? 'missing-cell' : ''}>{m.fin ? m.fin.rawAmount : '-'}</td>}
                  {includeFin && <td className={!m.fin ? 'missing-cell' : ''}>{m.fin ? m.fin.rawDate : '-'}</td>}
                  
                  {includeStat && <td className={!m.stat ? 'missing-cell' : ''}>{m.stat ? m.stat.rawAmount : '-'}</td>}
                  {includeStat && <td className={!m.stat ? 'missing-cell' : ''}>{m.stat ? m.stat.rawRecipient : '-'}</td>}
                  
                  {includeAdm && (
                    <td className={!m.adm ? 'missing-cell' : ''}>
                      {m.adm ? (
                        <span className={`badge ${m.adm.status === 'Payed' ? 'badge-success' : 'badge-warning'}`}>
                          {m.adm.status || 'N/A'}
                        </span>
                      ) : '-'}
                    </td>
                  )}
                  {includeAdm && <td className={!m.adm ? 'missing-cell' : ''}>{m.adm ? m.adm.rawName : '-'}</td>}
                  {includeAdm && <td className={!m.adm ? 'missing-cell' : ''}>{m.adm ? m.adm.rawAcc : '-'}</td>}
                  {includeAdm && <td className={!m.adm ? 'missing-cell' : ''}>{m.adm ? m.adm.rawAmount : '-'}</td>}
                  {includeAdm && <td className={!m.adm ? 'missing-cell' : ''}>{m.adm ? m.adm.rawModifyDate : '-'}</td>}
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    );
  };

  const renderStats3Mode = () => {
    if (!filtered3ModeResults) return null;
    const matches = filtered3ModeResults.matches;
    const totalCount = matches.length;
    
    const getAmount = (m) => {
      if (m.fin && m.fin.amount) return m.fin.amount;
      if (m.stat && m.stat.amount) return m.stat.amount;
      if (m.adm && m.adm.amount) return m.adm.amount;
      return 0;
    };

    const formatCurrency = (val) => val.toLocaleString('en-US') + ' ֏';
    
    const totalSum = matches.reduce((acc, m) => acc + getAmount(m), 0);

    const isMatch = (m) => {
      if (includeFin && !m.fin) return false;
      if (includeStat && !m.stat) return false;
      if (includeAdm && !m.adm) return false;
      return true;
    };

    const matchedItems = matches.filter(isMatch);
    const matchedCount = matchedItems.length;
    const matchedSum = matchedItems.reduce((acc, m) => acc + getAmount(m), 0);

    const missingFinItems = includeFin ? matches.filter(m => !m.fin) : [];
    const missingFinCount = missingFinItems.length;
    const missingFinSum = missingFinItems.reduce((acc, m) => acc + getAmount(m), 0);

    const missingStatItems = includeStat ? matches.filter(m => !m.stat) : [];
    const missingStatCount = missingStatItems.length;
    const missingStatSum = missingStatItems.reduce((acc, m) => acc + getAmount(m), 0);

    const missingAdmItems = includeAdm ? matches.filter(m => !m.adm) : [];
    const missingAdmCount = missingAdmItems.length;
    const missingAdmSum = missingAdmItems.reduce((acc, m) => acc + getAmount(m), 0);

    return (
      <div className="dashboard-grid">
        <StatCard title="Ընդհանուր տողեր" value={totalCount} subValue={formatCurrency(totalSum)} icon={FileText} type="info" />
        <StatCard title="Համընկնում բոլորում" value={matchedCount} subValue={formatCurrency(matchedSum)} icon={CheckCircle} type="success" />
        {includeFin && <StatCard title="Բացակայում է Ֆինանսներում" value={missingFinCount} subValue={formatCurrency(missingFinSum)} icon={HelpCircle} type="missing" />}
        {includeStat && <StatCard title="Բացակայում է Քաղվածքում" value={missingStatCount} subValue={formatCurrency(missingStatSum)} icon={HelpCircle} type="missing" />}
        {includeAdm && <StatCard title="Բացակայում է Ադմինկայում" value={missingAdmCount} subValue={formatCurrency(missingAdmSum)} icon={XCircle} type="error" />}
      </div>
    );
  };

  return (
    <div className="container">
      <div className="header">
        <h1>Վճարումների Ստուգում</h1>
        <p>Ներբեռնեք ֆայլերը համեմատելու համար</p>
      </div>
      
      <div className="mode-switcher" style={{ display: 'flex', justifyContent: 'center', gap: '1rem', marginBottom: '2rem' }}>
        <button 
          className={`btn ${appMode === 'main' ? 'btn-primary' : ''}`}
          style={{ background: appMode === 'main' ? 'var(--accent-color)' : 'rgba(255,255,255,0.5)', color: appMode === 'main' ? '#fff' : 'var(--text-color)', border: 'none', boxShadow: appMode === 'main' ? '0 4px 12px rgba(108, 92, 231, 0.4)' : 'none' }}
          onClick={() => { setAppMode('main'); setHasProcessed(false); }}
        >
          Հիմնական ռեժիմ (2 ֆայլ)
        </button>
        <button 
          className={`btn ${appMode === 'sync3' ? 'btn-primary' : ''}`}
          style={{ background: appMode === 'sync3' ? 'var(--accent-color)' : 'rgba(255,255,255,0.5)', color: appMode === 'sync3' ? '#fff' : 'var(--text-color)', border: 'none', boxShadow: appMode === 'sync3' ? '0 4px 12px rgba(108, 92, 231, 0.4)' : 'none' }}
          onClick={() => { setAppMode('sync3'); setHasProcessed(false); }}
        >
          Եռակի ստուգում (3 ֆայլ)
        </button>
      </div>

      <div className="dropzone-container">
        <Dropzone 
          label="Transfers (Ֆինանսներ)" 
          file={transfersFile} 
          onDrop={(f) => { setTransfersFile(f); setHasProcessed(false); }} 
          iconColor="var(--accent-color)"
        />
        {appMode === 'sync3' && (
          <Dropzone 
            label="Statement (Քաղվածք) (Ոչ պարտադիր)" 
            file={statementFile} 
            onDrop={(f) => { setStatementFile(f); setHasProcessed(false); }}
            iconColor="#9b59b6"
          />
        )}
        <Dropzone 
          label="Payouts (Ադմինկա)" 
          file={payoutsFile} 
          onDrop={(f) => { setPayoutsFile(f); setHasProcessed(false); }}
          iconColor="var(--warning-color)"
        />
      </div>

      <div style={{ display: 'flex', gap: '2rem', justifyContent: 'center', marginBottom: '2rem', flexWrap: 'wrap' }}>
        <label style={{ display: 'flex', alignItems: 'center', gap: '0.5rem', cursor: 'pointer', color: 'var(--text-secondary)' }}>
          <input type="checkbox" checked={useTransliteration} onChange={(e) => { setUseTransliteration(e.target.checked); }} />
          Խելացի տառադարձում (Arm → Lat)
        </label>
        <label style={{ display: 'flex', alignItems: 'center', gap: '0.5rem', cursor: 'pointer', color: 'var(--text-secondary)' }}>
          <input type="checkbox" checked={ignoreName} onChange={(e) => { setIgnoreName(e.target.checked); }} />
          Անտեսել Անունը (Ստուգել միայն հաշվեհամարով և գումարով)
        </label>
      </div>

      {appMode === 'sync3' && (
        <div style={{ display: 'flex', gap: '2rem', justifyContent: 'center', marginBottom: '2rem', flexWrap: 'wrap', background: 'rgba(255,255,255,0.4)', padding: '1rem', borderRadius: '12px' }}>
          <label style={{ display: 'flex', alignItems: 'center', gap: '0.5rem', cursor: 'pointer', color: 'var(--text-secondary)', fontWeight: 'bold' }}>
            <input type="checkbox" checked={includeFin} onChange={(e) => setIncludeFin(e.target.checked)} />
            Ներառել Ֆինանսներ
          </label>
          <label style={{ display: 'flex', alignItems: 'center', gap: '0.5rem', cursor: 'pointer', color: 'var(--text-secondary)', fontWeight: 'bold' }}>
            <input type="checkbox" checked={includeStat} onChange={(e) => setIncludeStat(e.target.checked)} />
            Ներառել Քաղվածք
          </label>
          <label style={{ display: 'flex', alignItems: 'center', gap: '0.5rem', cursor: 'pointer', color: 'var(--text-secondary)', fontWeight: 'bold' }}>
            <input type="checkbox" checked={includeAdm} onChange={(e) => setIncludeAdm(e.target.checked)} />
            Ներառել Ադմինկա
          </label>
        </div>
      )}

      {!hasProcessed && (
        <div style={{ textAlign: 'center', marginBottom: '3rem' }}>
          <button 
            className="btn btn-primary" 
            onClick={handleProcess}
            disabled={
              isProcessing || 
              (appMode === 'main' && (!transfersFile || !payoutsFile)) ||
              (appMode === 'sync3' && (
                (includeFin && !transfersFile) ||
                (includeAdm && !payoutsFile) ||
                (includeStat && !statementFile && !transfersFile) ||
                (!includeFin && !includeStat && !includeAdm)
              ))
            }
          >
            {isProcessing ? "Մշակվում է..." : "Սկսել ստուգումը"}
          </button>
        </div>
      )}

      {hasProcessed && (appMode === 'main' ? filteredResults : filtered3ModeResults) && (
        <motion.div initial={{ opacity: 0 }} animate={{ opacity: 1 }}>
          {appMode === 'main' && (
            <div className="dashboard-grid">
              <StatCard title="Համընկնումներ" value={filteredResults.matches.length} icon={CheckCircle} type="success" />
              <StatCard title="Բացակայում է ադմինկայում" value={filteredResults.missingInPayouts.length} icon={XCircle} type="error" />
              <StatCard title="Բացակայում է ֆինանսներում" value={filteredResults.missingInTransfers.length} icon={HelpCircle} type="missing" />
            </div>
          )}



          <div className="glass-panel" style={{ padding: '2rem', overflow: 'hidden' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '1rem' }}>
              
              {appMode === 'main' ? (
                <div className="tabs">
                  <button className={`tab ${activeTab === 'matches' ? 'active' : ''}`} onClick={() => setActiveTab('matches')}>
                    Համընկնումներ
                  </button>
                  <button className={`tab ${activeTab === 'missingAdmin' ? 'active' : ''}`} onClick={() => setActiveTab('missingAdmin')}>
                    Միայն Ֆինանսներ
                  </button>
                  <button className={`tab ${activeTab === 'missingTransfers' ? 'active' : ''}`} onClick={() => setActiveTab('missingTransfers')}>
                    Միայն Ադմինկա
                  </button>
                </div>
              ) : (
                <div className="tabs">
                  <button className={`tab ${activeTab3 === 'table' ? 'active' : ''}`} onClick={() => setActiveTab3('table')}>Եռակի համեմատություն</button>
                  <button className={`tab ${activeTab3 === 'stats' ? 'active' : ''}`} onClick={() => setActiveTab3('stats')}>Վիճակագրություն</button>
                </div>
              )}
              
              <div style={{ display: 'flex', gap: '1rem', alignItems: 'center', flexWrap: 'wrap', marginBottom: '1.5rem' }}>
                <div style={{ display: 'flex', gap: '0.5rem', alignItems: 'center' }}>
                  <span style={{ fontSize: '0.8rem', color: 'var(--text-secondary)' }}>Սկիզբ:</span>
                  <input 
                    type="date" 
                    value={startDate}
                    onChange={(e) => setStartDate(e.target.value)}
                    style={{ padding: '0.4rem 0.5rem', borderRadius: '8px', border: '1px solid var(--glass-border)', background: 'rgba(255,255,255,0.8)', outline: 'none' }}
                  />
                  <span style={{ fontSize: '0.8rem', color: 'var(--text-secondary)' }}>Ավարտ:</span>
                  <input 
                    type="date" 
                    value={endDate}
                    onChange={(e) => setEndDate(e.target.value)}
                    style={{ padding: '0.4rem 0.5rem', borderRadius: '8px', border: '1px solid var(--glass-border)', background: 'rgba(255,255,255,0.8)', outline: 'none' }}
                  />
                </div>
                
                {availableStatuses.length > 0 && (
                  <div style={{ display: 'flex', gap: '0.5rem', alignItems: 'center', borderLeft: '1px solid var(--glass-border)', paddingLeft: '1rem' }}>
                    <span style={{ fontSize: '0.8rem', color: 'var(--text-secondary)' }}>Ստատուս:</span>
                    {availableStatuses.map(st => (
                      <label key={st} style={{ fontSize: '0.8rem', display: 'flex', alignItems: 'center', gap: '0.2rem', cursor: 'pointer' }}>
                        <input 
                          type="checkbox" 
                          checked={selectedStatuses.includes(st)} 
                          onChange={(e) => {
                            if (e.target.checked) {
                              setSelectedStatuses([...selectedStatuses, st]);
                            } else {
                              setSelectedStatuses(selectedStatuses.filter(s => s !== st));
                            }
                          }} 
                        />
                        {st}
                      </label>
                    ))}
                  </div>
                )}

                <div style={{ position: 'relative' }}>
                  <Search size={18} style={{ position: 'absolute', left: '10px', top: '50%', transform: 'translateY(-50%)', color: 'var(--text-secondary)' }} />
                  <input 
                    type="text" 
                    placeholder="Որոնում..." 
                    value={searchTerm}
                    onChange={(e) => setSearchTerm(e.target.value)}
                    style={{ padding: '0.5rem 1rem 0.5rem 2.5rem', borderRadius: '8px', border: '1px solid var(--glass-border)', background: 'rgba(255,255,255,0.8)', outline: 'none' }}
                  />
                </div>
                <button className="btn btn-primary" onClick={() => {
                  if (appMode === 'main') {
                    exportToExcel(filteredResults);
                  } else {
                    exportToExcel3Mode(filtered3ModeResults, 'payscheck_triple_sync.xlsx', { includeFin, includeStat, includeAdm });
                  }
                }} style={{ margin: 0 }}>
                  <Download size={18} /> Արտահանել
                </button>
              </div>
            </div>

            <AnimatePresence mode="wait">
              <motion.div 
                key={appMode + (appMode === 'main' ? activeTab : activeTab3)}
                initial={{ opacity: 0, x: 20 }}
                animate={{ opacity: 1, x: 0 }}
                exit={{ opacity: 0, x: -20 }}
                transition={{ duration: 0.2 }}
              >
                {appMode === 'main' ? renderTable() : (activeTab3 === 'stats' ? renderStats3Mode() : renderTable3Mode())}
              </motion.div>
            </AnimatePresence>
          </div>
        </motion.div>
      )}
    </div>
  );
}
