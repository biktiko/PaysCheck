import * as XLSX from 'xlsx';

export const transliterateArmToLat = (str) => {
  if (!str) return '';
  let s = str.toLowerCase();
  
  // Fix multi-character vowels and common alternative transliterations
  s = s.replace(/ու/g, 'u');
  s = s.replace(/և/g, 'ev');
  
  // Optional: Normalize some common Latin variations if needed
  // s = s.replace(/kh/g, 'x'); // Uncomment if people mix x and kh

  const map = {
    'ա': 'a', 'բ': 'b', 'գ': 'g', 'դ': 'd', 'ե': 'e', 'զ': 'z', 'է': 'e', 'ը': 'e',
    'թ': 't', 'ժ': 'zh', 'ի': 'i', 'լ': 'l', 'խ': 'kh', 'ծ': 'ts', 'կ': 'k', 'հ': 'h',
    'ձ': 'dz', 'ղ': 'gh', 'ճ': 'ch', 'մ': 'm', 'յ': 'y', 'ն': 'n', 'շ': 'sh', 'ո': 'o',
    'չ': 'ch', 'պ': 'p', 'ջ': 'j', 'ռ': 'r', 'ս': 's', 'վ': 'v', 'տ': 't', 'ր': 'r',
    'ց': 'ts', 'ւ': 'v', 'փ': 'p', 'ք': 'k', 'օ': 'o', 'ֆ': 'f'
  };
  return s.split('').map(char => map[char] || char).join('');
};

// Utility to clean strings (names)
export const cleanString = (str) => {
  if (str === undefined || str === null) return '';
  return String(str).trim().toLowerCase();
};

// Utility to clean bank accounts (remove spaces, dashes, and trailing zeros)
export const cleanAccount = (acc) => {
  if (acc === undefined || acc === null) return '';
  let str = String(acc).replace(/[\s-]/g, '').trim();
  // Handle bank bug where 220... (15 digits) loses the second 2 and becomes 20... (14 digits)
  if (str.length === 14 && str.startsWith('20')) {
    str = '2' + str;
  }
  return str.replace(/0+$/, '');
};

// Utility to clean amounts (extract digits)
export const cleanAmount = (amountStr) => {
  if (amountStr === undefined || amountStr === null) return 0;
  // Remove decimal part like .00 or ,00 or .5 at the end
  let s = String(amountStr).replace(/[.,]\d{1,2}$/, ''); 
  const match = s.match(/\d+/g);
  if (match) {
    return parseInt(match.join(''), 10);
  }
  return 0;
};

// Utility to handle Excel serial dates
export const formatExcelDate = (dateVal) => {
  if (!dateVal) return '';
  if (typeof dateVal === 'number') {
    const d = new Date(Math.round((dateVal - 25569) * 86400 * 1000));
    if (!isNaN(d.getTime())) {
      const month = String(d.getMonth() + 1).padStart(2, '0');
      const day = String(d.getDate()).padStart(2, '0');
      const year = d.getFullYear();
      return `${month}/${day}/${year}`; 
    }
  }
  return String(dateVal);
};

// Parse Excel file and return JSON
export const parseExcelFile = (file, asArray = false) => {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = e.target.result;
        const workbook = XLSX.read(data, { type: 'binary' });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        
        const options = asArray ? { header: 1, defval: '' } : { defval: '' };
        const json = XLSX.utils.sheet_to_json(worksheet, options);
        resolve(json);
      } catch (err) {
        reject(err);
      }
    };
    reader.onerror = (err) => reject(err);
    reader.readAsBinaryString(file);
  });
};

// Compare the two lists
export const compareData = (transfersRaw, payouts, options = {}) => {
  const { ignoreName = false, useTransliteration = false } = options;
  const matches = [];
  const missingInPayouts = []; 
  const missingInTransfers = []; 

  // transfersRaw is array of arrays (header: 1)
  // Remove the header row (index 0) if it looks like headers
  const transfers = transfersRaw.slice(1);

  // Normalize data first
  const tData = transfers.map(row => {
    // Assuming column 0 = Name, 1 = Account, 2 = Amount
    const rawName = row[0] || '';
    const rawAcc = row[1] || '';
    const rawAmount = row[2] || '';
    const rawDate = formatExcelDate(row[3]);

    return {
      original: row,
      name: cleanString(rawName),
      rawName: rawName,
      account: cleanAccount(rawAcc),
      amount: cleanAmount(rawAmount),
      rawAmount: rawAmount,
      rawDate: rawDate
    };
  }).filter(t => t.name !== '' || t.account !== ''); // Ignore completely empty rows

  const pData = payouts
    .filter(p => p['Region'] !== 'Georgia')
    .map(p => {
      const rawModifyDate = formatExcelDate(p['Modify Date']);
      const modifyDay = rawModifyDate.split(' ')[0] || '';
      
      return {
        original: p,
        name: cleanString(p['Winner Full Name']),
        rawName: p['Winner Full Name'] || '',
        account: cleanAccount(p['Bank Account (IBAN)']),
        amount: cleanAmount(p['Prize Name']),
        rawAmount: p['Prize Name'] || '',
        status: p['Status'],
        rawModifyDate: rawModifyDate,
        modifyDay: modifyDay
      };
    }).filter(p => p.name !== '' || p.account !== '');

  // We group by Name OR Account, but actually the user said:
  // "идентификация должна проходить по ФИО+банкоский счет+сумма"
  // So the identity is the combination of Name + Account.
  // We'll use Name+Account as the group key.
  // If one of them is missing, we use whatever is available to form the key.
  
  const getGroupKey = (name, account) => {
    if (ignoreName && account === '') return `EMPTY_ACC_${Math.random()}`; // Do not group empty accounts if ignoring name
    let finalName = name;
    if (useTransliteration) finalName = transliterateArmToLat(name);
    if (ignoreName) finalName = 'IGNORED';
    return `${finalName}___${account}`;
  };
  
  const groups = new Map();

  tData.forEach(t => {
    const key = getGroupKey(t.name, t.account);
    if (!groups.has(key)) groups.set(key, { transfers: [], payouts: [] });
    groups.get(key).transfers.push(t);
  });

  pData.forEach(p => {
    // To maximize matches if there's a slight discrepancy (like name exists, account empty),
    // we use the same key formula.
    const key = getGroupKey(p.name, p.account);
    if (!groups.has(key)) groups.set(key, { transfers: [], payouts: [] });
    groups.get(key).payouts.push(p);
  });

  groups.forEach((group, key) => {
    let tList = [...group.transfers];
    let pList = [...group.payouts];

    // 1. Find exact matches (Name + Account + Amount)
    for (let i = tList.length - 1; i >= 0; i--) {
      const t = tList[i];
      const pIdx = pList.findIndex(p => p.amount === t.amount);
      if (pIdx !== -1) {
        // Match found!
        matches.push({ transfer: t, payout: pList[pIdx] });
        tList.splice(i, 1);
        pList.splice(pIdx, 1);
      }
    }

    // 2. Whatever is left in tList is missing in payouts (admin)
    tList.forEach(t => missingInPayouts.push(t));

    // 3. Whatever is left in pList is missing in transfers (finance)
    pList.forEach(p => missingInTransfers.push(p));
  });

  return { matches, missingInPayouts, missingInTransfers };
};

// Export to XLSX
export const exportToExcel = (results, filename = 'payscheck_results.xlsx') => {
  const wb = XLSX.utils.book_new();

  const headers = ['Կատեգորիա', 'Անուն (Ֆինանսներ)', 'Անուն (Ադմինկա)', 'Հաշվեհամար', 'Գումար (Ֆինանսներ)', 'Գումար (Ադմինկա)', 'Ամսաթիվ (Ֆինանսներ)', 'Ամսաթիվ (Ադմինկա)', 'Կարգավիճակ'];

  // Sheet 1: Համընկնումներ
  const matchesData = [headers];
  results.matches.forEach(m => {
    matchesData.push(["ՀԱՄԸՆԿՆՈՒՄ", m.transfer.rawName || '', m.payout.rawName || '', m.transfer.account || m.payout.account, m.transfer.rawAmount || '', m.payout.rawAmount || '', m.transfer.rawDate || '', m.payout.rawModifyDate || '', m.payout.status || '']);
  });
  const ws1 = XLSX.utils.aoa_to_sheet(matchesData);
  XLSX.utils.book_append_sheet(wb, ws1, "Համընկնումներ");

  // Sheet 2: Միայն Ֆինանսներ (Missing in Payouts)
  const financeOnlyData = [headers];
  results.missingInPayouts.forEach(t => {
    financeOnlyData.push(["ԲԱՑԱԿԱՅՈՒՄ Է ԱԴՄԻՆԿԱՅՈՒՄ", t.rawName || '', '', t.account, t.rawAmount || '', '', t.rawDate || '', '', '']);
  });
  const ws2 = XLSX.utils.aoa_to_sheet(financeOnlyData);
  XLSX.utils.book_append_sheet(wb, ws2, "Միայն Ֆինանսներ");

  // Sheet 3: Միայն Ադմինկա (Missing in Transfers)
  const adminOnlyData = [headers];
  results.missingInTransfers.forEach(p => {
    adminOnlyData.push(["ԲԱՑԱԿԱՅՈՒՄ Է ՖԻՆԱՆՍՆԵՐՈՒՄ", '', p.rawName || '', p.account, '', p.rawAmount || '', '', p.rawModifyDate || '', p.status || '']);
  });
  const ws3 = XLSX.utils.aoa_to_sheet(adminOnlyData);
  XLSX.utils.book_append_sheet(wb, ws3, "Միայն Ադմինկա");

  XLSX.writeFile(wb, filename);
};

// Function for statement parsing
export const parseStatementRecipient = (recipientStr) => {
  if (!recipientStr) return { account: '', name: '' };
  const str = String(recipientStr);
  const accountMatch = str.match(/\d{12,22}/);
  const account = accountMatch ? accountMatch[0] : '';
  
  let name = str;
  if (account) {
    name = name.replace(account, '');
  }
  name = name.replace(/ստացող/gi, '').trim();
  
  return { account, name };
};

export const compareThreeFiles = (transfersRaw, statementRaw, payouts, options = {}) => {
  const { 
    ignoreName = false, 
    useTransliteration = false,
    includeFin = true,
    includeStat = true,
    includeAdm = true
  } = options;
  const matches = [];

  const getGroupKey = (acc, name, amount) => {
    let finalAcc = cleanAccount(acc);
    if (ignoreName && !finalAcc) return `EMPTY_ACC_${Math.random()}`;
    let finalName = cleanString(name);
    if (useTransliteration) finalName = transliterateArmToLat(finalName);
    if (ignoreName) finalName = 'IGNORED';
    
    if (finalAcc) {
      return `ACC_${finalAcc}_${amount}`;
    }
    return `NAME_${finalName}_${amount}`;
  };

  const groups = new Map();

  let isCombined = false;
  if (transfersRaw && transfersRaw.length > 0 && !statementRaw) {
    isCombined = true;
  }

  const tDataRaw = [];
  const sDataRaw = [];
  const transfers = transfersRaw && transfersRaw.length > 0 ? transfersRaw.slice(1) : [];

  const returnsList = [];
  const returnsByAccount = {};

  if (isCombined) {
    transfers.forEach(row => {
      const rawName = row[0] || '';
      const rawAcc = row[1] || '';
      const rawAmountFin = row[2] || '';
      const rawDate = row[3] || '';
      const rawAmountStat = row[4] || '';
      const rawRecipient = row[5] || '';

      const isFinEmpty = !rawName && !rawAcc && !rawAmountFin && !rawDate;
      const isStatEmpty = !rawAmountStat && !rawRecipient;
      const isReturn = String(rawDate).toLowerCase().includes('վերադարձ');

      if (!isFinEmpty) {
        const finItem = {
          type: 'fin',
          rawName, name: cleanString(rawName),
          rawAcc, account: cleanAccount(rawAcc),
          rawAmount: rawAmountFin, amount: cleanAmount(rawAmountFin),
          rawDate: formatExcelDate(rawDate)
        };
        if (isReturn) {
          returnsList.push(finItem);
        } else {
          tDataRaw.push(finItem);
        }
      }

      if (!isStatEmpty) {
        const { account: sRawAcc, name: sRawName } = parseStatementRecipient(rawRecipient);
        sDataRaw.push({
          type: 'stat',
          rawRecipient,
          rawName: sRawName, name: cleanString(sRawName),
          rawAcc: sRawAcc, account: cleanAccount(sRawAcc),
          rawAmount: rawAmountStat, amount: cleanAmount(rawAmountStat)
        });
      }
    });
  } else {
    transfers.forEach(row => {
      const rawName = row[0] || '';
      const rawAcc = row[1] || '';
      const rawAmount = row[2] || '';
      const rawDateStr = row[3] || '';
      const isReturn = String(rawDateStr).toLowerCase().includes('վերադարձ');
      
      const finItem = {
        type: 'fin',
        rawName, name: cleanString(rawName),
        rawAcc, account: cleanAccount(rawAcc),
        rawAmount, amount: cleanAmount(rawAmount),
        rawDate: formatExcelDate(rawDateStr)
      };
      
      if (isReturn) {
        returnsList.push(finItem);
      } else {
        tDataRaw.push(finItem);
      }
    });

    if (statementRaw && statementRaw.length > 0) {
      const statements = statementRaw.slice(1);
      statements.forEach(row => {
        const rawAmount = row[0] || '';
        const rawRecipient = row[1] || '';
        const { account: rawAcc, name: rawName } = parseStatementRecipient(rawRecipient);
        sDataRaw.push({
          type: 'stat',
          rawRecipient,
          rawName, name: cleanString(rawName),
          rawAcc, account: cleanAccount(rawAcc),
          rawAmount, amount: cleanAmount(rawAmount)
        });
      });
    }
  }

  // Process returns
  returnsList.forEach(r => {
    if (r.account) {
      if (!returnsByAccount[r.account]) returnsByAccount[r.account] = { name: r.rawName, count: 0, sum: 0 };
      returnsByAccount[r.account].count += 1;
      returnsByAccount[r.account].sum += r.amount;
    }
  });

  const finalSDataRaw = [];
  const unmatchedReturns = [...returnsList];
  
  sDataRaw.forEach(s => {
    const matchIdx = unmatchedReturns.findIndex(r => r.account === s.account && r.amount === s.amount);
    if (matchIdx !== -1) {
      // It's a returned transaction in statement, ignore it for comparison
      unmatchedReturns.splice(matchIdx, 1);
    } else {
      finalSDataRaw.push(s);
    }
  });

  const tData = includeFin ? tDataRaw.filter(t => t.name !== '' || t.account !== '') : [];
  const sData = includeStat ? finalSDataRaw.filter(s => s.name !== '' || s.account !== '') : [];

  // 3. Admin
  const pData = payouts
    .filter(p => p['Region'] !== 'Georgia')
    .map(p => {
      const rawModifyDate = formatExcelDate(p['Modify Date']);
      const modifyDay = rawModifyDate.split(' ')[0] || '';
      return {
        type: 'adm',
        rawName: p['Winner Full Name'] || '', name: cleanString(p['Winner Full Name']),
        rawAcc: p['Bank Account (IBAN)'] || '', account: cleanAccount(p['Bank Account (IBAN)']),
        rawAmount: p['Prize Name'] || '', amount: cleanAmount(p['Prize Name']),
        status: p['Status'],
        rawModifyDate, modifyDay
      };
    }).filter(p => p.name !== '' || p.account !== '');

  const finalPData = includeAdm ? pData : [];

  tData.forEach(t => {
    const key = getGroupKey(t.rawAcc, t.rawName, t.amount);
    if (!groups.has(key)) groups.set(key, { fin: [], stat: [], adm: [] });
    groups.get(key).fin.push(t);
  });

  sData.forEach(s => {
    const key = getGroupKey(s.rawAcc, s.rawName, s.amount);
    if (!groups.has(key)) groups.set(key, { fin: [], stat: [], adm: [] });
    groups.get(key).stat.push(s);
  });

  finalPData.forEach(a => {
    const key = getGroupKey(a.rawAcc, a.rawName, a.amount);
    if (!groups.has(key)) groups.set(key, { fin: [], stat: [], adm: [] });
    groups.get(key).adm.push(a);
  });

  groups.forEach((group, key) => {
    const maxLen = Math.max(group.fin.length, group.stat.length, group.adm.length);
    for (let i = 0; i < maxLen; i++) {
      matches.push({
        fin: group.fin[i] || null,
        stat: group.stat[i] || null,
        adm: group.adm[i] || null
      });
    }
  });

  return { matches, returnsByAccount };
};

export const exportToExcel3Mode = (results, filename = 'payscheck_triple_sync.xlsx', options = {}) => {
  const { includeFin = true, includeStat = true, includeAdm = true } = options;
  const wb = XLSX.utils.book_new();
  
  const headers = [];
  if (includeFin) {
    headers.push('Անուն (Ֆինանսներ)', 'Հաշվեհամար (Ֆինանսներ)', 'Գումար (Ֆինանսներ)', 'Ամսաթիվ (Ֆինանսներ)');
  }
  if (includeStat) {
    headers.push('Գումար (Քաղվածք)', 'Ստացող (Քաղվածք)');
  }
  if (includeAdm) {
    headers.push('Կարգավիճակ (Ադմինկա)', 'Անուն (Ադմինկա)', 'Հաշվեհամար (Ադմինկա)', 'Գումար (Ադմինկա)', 'Ամսաթիվ (Ադմինկա)');
  }

  const data = [headers];
  results.matches.forEach(m => {
    const row = [];
    if (includeFin) {
      row.push(
        m.fin ? m.fin.rawName : 'ԲԱՑԱԿԱՅՈՒՄ Է',
        m.fin ? m.fin.rawAcc : 'ԲԱՑԱԿԱՅՈՒՄ Է',
        m.fin ? m.fin.rawAmount : 'ԲԱՑԱԿԱՅՈՒՄ Է',
        m.fin ? m.fin.rawDate : 'ԲԱՑԱԿԱՅՈՒՄ Է'
      );
    }
    if (includeStat) {
      row.push(
        m.stat ? m.stat.rawAmount : 'ԲԱՑԱԿԱՅՈՒՄ Է',
        m.stat ? m.stat.rawRecipient : 'ԲԱՑԱԿԱՅՈՒՄ Է'
      );
    }
    if (includeAdm) {
      row.push(
        m.adm ? m.adm.status : 'ԲԱՑԱԿԱՅՈՒՄ Է',
        m.adm ? m.adm.rawName : 'ԲԱՑԱԿԱՅՈՒՄ Է',
        m.adm ? m.adm.rawAcc : 'ԲԱՑԱԿԱՅՈՒՄ Է',
        m.adm ? m.adm.rawAmount : 'ԲԱՑԱԿԱՅՈՒՄ Է',
        m.adm ? m.adm.rawModifyDate : 'ԲԱՑԱԿԱՅՈՒՄ Է'
      );
    }
    data.push(row);
  });

  const ws = XLSX.utils.aoa_to_sheet(data);
  XLSX.utils.book_append_sheet(wb, ws, "Եռակի Ստուգում");

  // Generate second sheet (Summary of differences between Statement and Admin per person)
  if (includeStat && includeAdm) {
    const summary = {};
    results.matches.forEach(m => {
      // Find raw and cleaned name/account from available sources
      const rawName = (m.adm && m.adm.rawName) || (m.fin && m.fin.rawName) || (m.stat && (m.stat.rawName || m.stat.rawRecipient)) || 'Անհայտ';
      const rawAccount = (m.adm && m.adm.rawAcc) || (m.fin && m.fin.rawAcc) || (m.stat && m.stat.rawAcc) || 'Անհայտ';
      
      const cleanName = (m.adm && m.adm.name) || (m.fin && m.fin.name) || (m.stat && m.stat.name) || 'Անհայտ';
      const cleanAcc = (m.adm && m.adm.account) || (m.fin && m.fin.account) || (m.stat && m.stat.account) || 'Անհայտ';
      
      const key = (cleanAcc && cleanAcc !== 'Անհայտ') ? cleanAcc : cleanName;

      if (!summary[key]) {
        summary[key] = {
          name: rawName, 
          account: rawAccount,
          inStatNotAdmCount: 0,
          inStatNotAdmSum: 0,
          inAdmNotStatCount: 0,
          inAdmNotStatSum: 0,
          returnsCount: 0,
          returnsSum: 0
        };
      }

      if (m.stat && !m.adm) {
        summary[key].inStatNotAdmCount += 1;
        summary[key].inStatNotAdmSum += (m.stat.amount || 0);
      }
      if (m.adm && !m.stat) {
        summary[key].inAdmNotStatCount += 1;
        summary[key].inAdmNotStatSum += (m.adm.amount || 0);
      }
    });
    if (results.returnsByAccount) {
      Object.keys(results.returnsByAccount).forEach(acc => {
        const key = acc;
        if (!summary[key]) {
          summary[key] = {
            name: results.returnsByAccount[acc].name || 'Անհայտ',
            account: acc,
            inStatNotAdmCount: 0,
            inStatNotAdmSum: 0,
            inAdmNotStatCount: 0,
            inAdmNotStatSum: 0,
            returnsCount: 0,
            returnsSum: 0
          };
        }
        summary[key].returnsCount = results.returnsByAccount[acc].count;
        summary[key].returnsSum = results.returnsByAccount[acc].sum;
      });
    }

    const summaryHeaders = [
      'Անուն',
      'Հաշվեհամար',
      'Կա Քաղվածքում, չկա Ադմինկայում (Քանակ)',
      'Կա Քաղվածքում, չկա Ադմինկայում (Գումար)',
      'Կա Ադմինկայում, չկա Քաղվածքում (Քանակ)',
      'Կա Ադմինկայում, չկա Քաղվածքում (Գումար)',
      'Վերադարձներ (Քանակ)',
      'Վերադարձներ (Գումար)'
    ];
    const summaryData = [summaryHeaders];

    Object.values(summary).forEach(row => {
      if (row.inStatNotAdmCount > 0 || row.inAdmNotStatCount > 0 || row.returnsCount > 0) {
        summaryData.push([
          row.name,
          row.account,
          row.inStatNotAdmCount,
          row.inStatNotAdmSum,
          row.inAdmNotStatCount,
          row.inAdmNotStatSum,
          row.returnsCount,
          row.returnsSum
        ]);
      }
    });

    if (summaryData.length > 1) {
      const ws2 = XLSX.utils.aoa_to_sheet(summaryData);
      XLSX.utils.book_append_sheet(wb, ws2, "Տարբերությունների ամփոփում");
    }
  }

  XLSX.writeFile(wb, filename);
};
