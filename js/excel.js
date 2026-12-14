(function(root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.ExcelTools = factory();
  }
})(typeof self !== 'undefined' ? self : this, function() {
  'use strict';

  function cleanStr(v) {
    return String(v === undefined || v === null ? '' : v).trim();
  }

  function normalizeSectionTitle(raw) {
    let s = cleanStr(raw);
    s = s.replace(/^新學期的/, '');
    s = s.replace(/[，,、\s]*(我提名|提名).*$/, '');
    s = s.replace(/[。．.!！…:：]+$/g, '');
    return s.trim();
  }

  function isSubsequence(shortStr, longStr) {
    if (!shortStr || !longStr || shortStr.length < 2) return false;
    let i = 0;
    for (let j = 0; j < longStr.length && i < shortStr.length; j++) {
      if (shortStr[i] === longStr[j]) i++;
    }
    return i === shortStr.length;
  }

  function matchPositionTitle(rawTitle, positions) {
    const cleaned = normalizeSectionTitle(rawTitle);
    if (!cleaned) return null;

    // 1. 完全相符
    const exact = positions.find(function(p) { return p.name === cleaned; });
    if (exact) return exact;

    // 2. 去掉「股長」後完全相符
    const stripRole = function(s) { return s.replace(/股長$/, ''); };
    const noRole = stripRole(cleaned);
    const roleMatch = positions.find(function(p) { return stripRole(p.name) === noRole; });
    if (roleMatch) return roleMatch;

    // 3. 子字串相符（如「營養特攻」或「安全管理」）
    const subMatches = positions.filter(function(p) {
      return p.name.indexOf(cleaned) !== -1 || cleaned.indexOf(p.name) !== -1;
    });
    if (subMatches.length === 1) return subMatches[0];

    // 4. 按順序字元子序列相符（如「教安」→「教室安全管理股長」）
    const seqMatches = positions.filter(function(p) {
      return isSubsequence(noRole, p.name);
    });
    if (seqMatches.length === 1) return seqMatches[0];
    if (seqMatches.length > 1) {
      // 優先首字相同者
      const firstCharMatches = seqMatches.filter(function(p) { return p.name[0] === noRole[0]; });
      if (firstCharMatches.length === 1) return firstCharMatches[0];
    }

    return null;
  }

  function parseVotersRows(rows) {
    const warnings = [];
    if (!Array.isArray(rows) || rows.length === 0) {
      return { voters: [], warnings: ['投票者名單檔案是空的'] };
    }

    let startIdx = 0;
    let seatCol = 0;
    let nameCol = 1;
    let emailCol = 2;

    const firstRow = rows[0].map(cleanStr);
    const hasHeader = firstRow.some(function(cell) {
      return /座號|姓名|email|信箱|帳號/i.test(cell);
    });
    if (hasHeader) {
      startIdx = 1;
      firstRow.forEach(function(cell, idx) {
        if (/座號|編號|no/i.test(cell)) seatCol = idx;
        else if (/姓名|名字|name/i.test(cell)) nameCol = idx;
        else if (/email|信箱|google|帳號/i.test(cell)) emailCol = idx;
      });
    }

    const voters = [];
    const seenSeats = {};
    const seenNames = {};
    for (let i = startIdx; i < rows.length; i++) {
      const row = rows[i] || [];
      const rawSeat = cleanStr(row[seatCol]);
      const name = cleanStr(row[nameCol]);
      const email = cleanStr(row[emailCol]).toLowerCase();
      if (!rawSeat && !name) continue;

      const seat = Number(rawSeat);
      if (!seat || isNaN(seat)) {
        warnings.push('第 ' + (i + 1) + ' 列座號格式無效：' + rawSeat);
        continue;
      }
      if (!name) {
        warnings.push('第 ' + (i + 1) + ' 列（座號 ' + seat + '）缺少姓名');
        continue;
      }
      if (seenSeats[seat]) {
        warnings.push('座號 ' + seat + ' 重複出現，已略過第 ' + (i + 1) + ' 列');
        continue;
      }
      if (seenNames[name]) {
        warnings.push('姓名「' + name + '」重複出現，建議加上區分符號');
      }
      seenSeats[seat] = true;
      seenNames[name] = true;
      voters.push({ seat: seat, name: name, email: email });
    }

    voters.sort(function(a, b) { return a.seat - b.seat; });
    return { voters: voters, warnings: warnings };
  }

  function parsePositionsRows(rows) {
    const warnings = [];
    if (!Array.isArray(rows) || rows.length === 0) {
      return { positions: [], warnings: ['幹部名稱檔案是空的'] };
    }

    let startIdx = 0;
    let orderCol = 0;
    let nameCol = 1;

    const firstRow = rows[0].map(cleanStr);
    const nonEmptyCols = firstRow.filter(Boolean).length;
    const hasHeader = firstRow.some(function(cell) {
      return /序號|順序|幹部|職稱|名稱/i.test(cell);
    });

    if (hasHeader) {
      startIdx = 1;
      firstRow.forEach(function(cell, idx) {
        if (/序號|順序|編號/i.test(cell)) orderCol = idx;
        else if (/幹部|職稱|名稱/i.test(cell)) nameCol = idx;
      });
    } else if (nonEmptyCols === 1) {
      orderCol = -1;
      nameCol = 0;
    }

    const rawList = [];
    for (let i = startIdx; i < rows.length; i++) {
      const row = rows[i] || [];
      const name = cleanStr(row[nameCol]);
      if (!name) continue;
      const orderVal = orderCol >= 0 ? Number(cleanStr(row[orderCol])) : (rawList.length + 1);
      rawList.push({
        order: (!isNaN(orderVal) && orderVal > 0) ? orderVal : (rawList.length + 1),
        name: name
      });
    }

    rawList.sort(function(a, b) { return a.order - b.order; });
    const positions = rawList.map(function(p, idx) {
      return {
        id: String(idx + 1),
        order: idx + 1,
        name: p.name
      };
    });
    return { positions: positions, warnings: warnings };
  }

  function parseCandidateToken(raw, votersByName) {
    const text = cleanStr(raw);
    if (!text) return null;
    const m = text.match(/^(\d+)[\s.、．\-]+(.+)$/);
    let parsedSeat = null;
    let name = text;
    if (m) {
      parsedSeat = Number(m[1]);
      name = cleanStr(m[2]);
    }
    const matched = votersByName[name];
    return {
      seat: matched ? matched.seat : parsedSeat,
      name: name,
      matchedVoter: !!matched,
      seatChanged: !!(matched && parsedSeat !== null && matched.seat !== parsedSeat)
    };
  }

  function parseCandidatesRows(rows, positions, voters) {
    const warnings = [];
    const unmatchedSections = [];
    if (!Array.isArray(rows) || rows.length === 0) {
      return { candidates: [], unmatchedSections: [], warnings: ['候選人名單檔案是空的'] };
    }

    const votersByName = {};
    (voters || []).forEach(function(v) { votersByName[cleanStr(v.name)] = v; });

    // 判斷是否為表格格式（第一列含「幹部」與「姓名/候選人」欄）
    const firstRow = rows[0].map(cleanStr);
    const posColIdx = firstRow.findIndex(function(c) { return /幹部|職稱/i.test(c); });
    const candColIdx = firstRow.findIndex(function(c) { return /姓名|候選/i.test(c); });
    const seatColIdx = firstRow.findIndex(function(c) { return /座號/i.test(c); });

    const candidates = [];
    const seenKeys = {};

    if (posColIdx !== -1 && candColIdx !== -1) {
      for (let i = 1; i < rows.length; i++) {
        const row = rows[i] || [];
        const rawPos = cleanStr(row[posColIdx]);
        const rawCand = cleanStr(row[candColIdx]);
        if (!rawPos && !rawCand) continue;
        const pos = matchPositionTitle(rawPos, positions);
        if (!pos) {
          if (rawPos && unmatchedSections.indexOf(rawPos) === -1) unmatchedSections.push(rawPos);
          continue;
        }
        const rawSeat = seatColIdx !== -1 ? cleanStr(row[seatColIdx]) : '';
        const tokenText = rawSeat ? (rawSeat + ' ' + rawCand) : rawCand;
        const parsed = parseCandidateToken(tokenText, votersByName);
        if (!parsed) continue;
        const key = pos.id + '::' + parsed.name;
        if (!seenKeys[key]) {
          seenKeys[key] = true;
          candidates.push({
            positionId: pos.id,
            positionName: pos.name,
            seat: parsed.seat,
            name: parsed.name,
            matchedVoter: parsed.matchedVoter,
            seatChanged: parsed.seatChanged
          });
        }
      }
      return { candidates: candidates, unmatchedSections: unmatchedSections, warnings: warnings };
    }

    // 分組提名格式（例如：新學期的班長，我提名... / 1 何宇晟）
    let currentPos = null;
    for (let i = 0; i < rows.length; i++) {
      const row = rows[i] || [];
      const cell = cleanStr(row[0]);
      if (!cell) continue;

      const isSectionHeader = /提名/.test(cell) || (!/^\d+/.test(cell) && !votersByName[cell] && !!matchPositionTitle(cell, positions));
      if (isSectionHeader) {
        const matchedPos = matchPositionTitle(cell, positions);
        if (matchedPos) {
          currentPos = matchedPos;
        } else {
          currentPos = null;
          unmatchedSections.push(cell);
          warnings.push('無法對應幹部標題：「' + cell + '」');
        }
        continue;
      }

      if (!currentPos) continue;

      // 若同一列第2欄是姓名（例如 A欄座號、B欄姓名）
      const secondCell = cleanStr(row[1]);
      const combined = (/^\d+$/.test(cell) && secondCell) ? (cell + ' ' + secondCell) : cell;
      const parsed = parseCandidateToken(combined, votersByName);
      if (!parsed) continue;

      if (!parsed.matchedVoter && voters && voters.length > 0) {
        warnings.push('候選人「' + parsed.name + '」（' + currentPos.name + '）不在目前的投票者名單中');
      }

      const key = currentPos.id + '::' + parsed.name;
      if (!seenKeys[key]) {
        seenKeys[key] = true;
        candidates.push({
          positionId: currentPos.id,
          positionName: currentPos.name,
          seat: parsed.seat,
          name: parsed.name,
          matchedVoter: parsed.matchedVoter,
          seatChanged: parsed.seatChanged
        });
      }
    }

    return { candidates: candidates, unmatchedSections: unmatchedSections, warnings: warnings };
  }

  function exportResultsToWorkbook(XLSX, positions, voters) {
    const wb = XLSX.utils.book_new();
    const summaryRows = [['序號', '幹部名稱', '當選座號', '當選姓名', '得票數', '總有效票數', '決勝輪次', '狀態']];
    (positions || []).forEach(function(p) {
      summaryRows.push([
        p.order,
        p.name,
        p.winnerSeat !== null && p.winnerSeat !== undefined ? p.winnerSeat : '',
        p.winnerName || '',
        p.winVotes !== null && p.winVotes !== undefined ? p.winVotes : '',
        p.totalBallots !== null && p.totalBallots !== undefined ? p.totalBallots : '',
        p.winRound || '',
        p.status === 'elected' ? '已當選' : '未開票'
      ]);
    });
    const wsSummary = XLSX.utils.aoa_to_sheet(summaryRows);
    XLSX.utils.book_append_sheet(wb, wsSummary, '當選名單總表');

    if (Array.isArray(voters) && voters.length > 0) {
      const voterRows = [['座號', '姓名', '出席狀態', '綁定信箱']];
      voters.forEach(function(v) {
        voterRows.push([v.seat, v.name, v.absent ? '缺席' : '出席', v.email || '']);
      });
      const wsVoters = XLSX.utils.aoa_to_sheet(voterRows);
      XLSX.utils.book_append_sheet(wb, wsVoters, '投票者出席紀錄');
    }

    const fileName = '班級幹部當選名單_' + new Date().toISOString().slice(0, 10) + '.xlsx';
    XLSX.writeFile(wb, fileName);
  }

  return {
    normalizeSectionTitle: normalizeSectionTitle,
    matchPositionTitle: matchPositionTitle,
    parseVotersRows: parseVotersRows,
    parsePositionsRows: parsePositionsRows,
    parseCandidatesRows: parseCandidatesRows,
    exportResultsToWorkbook: exportResultsToWorkbook
  };
});
