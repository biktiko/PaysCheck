import React, { useState } from 'react';
import { UploadCloud, FileText, CheckCircle, XCircle, HelpCircle, Download, Search } from 'lucide-react';
import { motion, AnimatePresence } from 'framer-motion';
import { parseExcelFile, compareData, exportToExcel } from './utils';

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

function StatCard({ title, value, icon: Icon, type }) {
  return (
    <motion.div className="glass-panel stat-card" initial={{ opacity: 0, y: 20 }} animate={{ opacity: 1, y: 0 }}>
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
        <span className="stat-title">{title}</span>
        <Icon size={24} className={`stat-value ${type}`} />
      </div>
      <div className={`stat-value ${type}`}>{value}</div>
    </motion.div>
  );
}

export default function App() {
  const [transfersFile, setTransfersFile] = useState(null);
  const [payoutsFile, setPayoutsFile] = useState(null);
  const [rawTData, setRawTData] = useState(null);
  const [rawPData, setRawPData] = useState(null);
  const [hasProcessed, setHasProcessed] = useState(false);
  const [activeTab, setActiveTab] = useState('matches');
  const [searchTerm, setSearchTerm] = useState('');
  const [startDate, setStartDate] = useState('');
  const [endDate, setEndDate] = useState('');
  const [isProcessing, setIsProcessing] = useState(false);
  const [ignoreName, setIgnoreName] = useState(false);
  const [useTransliteration, setUseTransliteration] = useState(false);
  const [selectedStatuses, setSelectedStatuses] = useState([]);

  const handleProcess = async () => {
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

  const results = React.useMemo(() => {
    if (!rawTData || !rawPData || !hasProcessed) return null;
    const filteredPData = rawPData.filter(p => {
      if (p['Region'] === 'Georgia') return false;
      const st = p['Status'];
      if (!st) return false;
      return selectedStatuses.includes(st);
    });
    return compareData(rawTData, filteredPData, { ignoreName, useTransliteration });
  }, [rawTData, rawPData, hasProcessed, selectedStatuses, ignoreName, useTransliteration]);

  let filteredResults = null;
  if (results) {
    filteredResults = {
      matches: results.matches.filter(m => isInRange(m.payout.modifyDay)),
      missingInPayouts: results.missingInPayouts.filter(t => isInRange(t.rawDate)),
      missingInTransfers: results.missingInTransfers.filter(p => isInRange(p.modifyDay)),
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

  return (
    <div className="container">
      <div className="header">
        <h1>Վճարումների Ստուգում</h1>
        <p>Ներբեռնեք ֆինանսների հաշվետվությունը (Transfers) և ադմինիստրատիվ համակարգի արտահանումը (Payouts)</p>
      </div>

      <div className="dropzone-container">
        <Dropzone 
          label="Transfers (Ֆինանսներ)" 
          file={transfersFile} 
          onDrop={(f) => { setTransfersFile(f); setHasProcessed(false); }} 
          iconColor="var(--accent-color)"
        />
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

      {!hasProcessed && (
        <div style={{ textAlign: 'center', marginBottom: '3rem' }}>
          <button 
            className="btn btn-primary" 
            onClick={handleProcess}
            disabled={!transfersFile || !payoutsFile || isProcessing}
          >
            {isProcessing ? "Մշակվում է..." : "Սկսել ստուգումը"}
          </button>
        </div>
      )}

      {filteredResults && (
        <motion.div initial={{ opacity: 0 }} animate={{ opacity: 1 }}>
          <div className="dashboard-grid">
            <StatCard title="Համընկնումներ" value={filteredResults.matches.length} icon={CheckCircle} type="success" />
            <StatCard title="Բացակայում է ադմինկայում" value={filteredResults.missingInPayouts.length} icon={XCircle} type="error" />
            <StatCard title="Բացակայում է ֆինանսներում" value={filteredResults.missingInTransfers.length} icon={HelpCircle} type="missing" />
          </div>

          <div className="glass-panel" style={{ padding: '2rem', overflow: 'hidden' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '1rem' }}>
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
                <button className="btn btn-primary" onClick={() => exportToExcel(filteredResults)} style={{ margin: 0 }}>
                  <Download size={18} /> Արտահանել տվյալները
                </button>
              </div>
            </div>

            <AnimatePresence mode="wait">
              <motion.div 
                key={activeTab}
                initial={{ opacity: 0, x: 20 }}
                animate={{ opacity: 1, x: 0 }}
                exit={{ opacity: 0, x: -20 }}
                transition={{ duration: 0.2 }}
              >
                {renderTable()}
              </motion.div>
            </AnimatePresence>
          </div>
        </motion.div>
      )}
    </div>
  );
}
