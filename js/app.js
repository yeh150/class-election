(function(root) {
  'use strict';

  const API = root.ElectionAPI;
  const Excel = root.ExcelTools;

  const state = {
    mode: 'student', // 'student' | 'board' | 'admin'
    isAdminEntry: false,
    adminTab: 'control', // 'control' | 'voters' | 'positions' | 'import'
    publicState: null,
    adminData: null,
    connected: false,
    connError: '',

    // Student state
    googleUser: null, // { email, name }
    identifyData: null, // { boundVoter, unboundVoters, userEmail }
    selectedBindSeat: '',
    selectedCandidate: '',
    submittingVote: false,

    // Admin filter / editor state
    voterFilter: 'all', // 'all' | 'unvoted' | 'absent' | 'bound'
    voterSearch: '',
    selectedPosId: '',

    // Excel import staging
    importDraft: {
      voters: null,
      votersWarnings: [],
      positions: null,
      positionsWarnings: [],
      candidatesRawRows: null,
      candidates: null,
      candidatesWarnings: []
    },

    // Kiosk Proxy state
    proxySession: null, // { proxyToken, voter, positionId, positionName, roundNo, candidates, completed, selectedCandidate }
    pollTimer: null
  };

  // ==========================================
  // DOM & Helpers
  // ==========================================

  function $(sel) { return document.querySelector(sel); }
  function $all(sel) { return Array.prototype.slice.call(document.querySelectorAll(sel)); }

  function esc(str) {
    return String(str === undefined || str === null ? '' : str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  let toastTimer = null;
  function showToast(msg, duration) {
    const el = $('#toast');
    el.textContent = msg;
    el.classList.remove('hidden');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function() { el.classList.add('hidden'); }, duration || 2800);
  }

  function decodeJwtPayload(token) {
    try {
      const base64Url = token.split('.')[1];
      const base64 = base64Url.replace(/-/g, '+').replace(/_/g, '/');
      const jsonPayload = decodeURIComponent(atob(base64).split('').map(function(c) {
        return '%' + ('00' + c.charCodeAt(0).toString(16)).slice(-2);
      }).join(''));
      return JSON.parse(jsonPayload);
    } catch (e) {
      return null;
    }
  }

  function isTokenFresh(token) {
    if (!token) return false;
    const p = decodeJwtPayload(token);
    if (!p || !p.exp) return false;
    return p.exp * 1000 > Date.now() + 30000;
  }

  function getSeatLabel(seat) {
    return (seat !== null && seat !== undefined && seat !== '') ? (seat + '號 ') : '';
  }

  // ==========================================
  // Modal Engine
  // ==========================================

  function showModal(html) {
    const rootEl = $('#modal-root');
    rootEl.innerHTML = '<div class="modal-backdrop"><div class="modal-box">' + html + '</div></div>';
    rootEl.classList.remove('hidden');
  }

  function closeModal() {
    const rootEl = $('#modal-root');
    rootEl.innerHTML = '';
    rootEl.classList.add('hidden');
  }

  function showConfirmModal(title, message, confirmText, confirmClass, onConfirm) {
    showModal(
      '<h3 style="margin-top:0;">' + esc(title) + '</h3>' +
      '<p>' + esc(message) + '</p>' +
      '<div style="display:flex;gap:10px;justify-content:flex-end;margin-top:18px;">' +
        '<button id="mdl-cancel" class="btn btn-outline">取消</button>' +
        '<button id="mdl-ok" class="btn ' + (confirmClass || 'btn-primary') + '">' + esc(confirmText || '確定') + '</button>' +
      '</div>'
    );
    $('#mdl-cancel').onclick = closeModal;
    $('#mdl-ok').onclick = function() {
      closeModal();
      if (onConfirm) onConfirm();
    };
  }

  // ==========================================
  // Connection & Polling
  // ==========================================

  function updateConnectionBadge() {
    const badge = $('#conn-badge');
    const cfg = API.getConfig();
    $('#brand-title').textContent = cfg.classTitle || '班級幹部即時投開票系統';
    if (!cfg.gasUrl) {
      badge.textContent = '尚未設定連線';
      badge.className = 'conn-badge err';
      return;
    }
    if (state.connected) {
      badge.textContent = '即時連線中';
      badge.className = 'conn-badge ok';
    } else if (state.connError) {
      badge.textContent = '連線異常';
      badge.className = 'conn-badge err';
    } else {
      badge.textContent = '連線中…';
      badge.className = 'conn-badge';
    }
  }

  async function refreshPublicState(forceRender) {
    const cfg = API.getConfig();
    if (!cfg.gasUrl) {
      state.connected = false;
      updateConnectionBadge();
      if (forceRender) renderCurrentView();
      return;
    }

    try {
      const prevVersion = state.publicState ? state.publicState.version : null;
      const pub = await API.apiGet('publicState');
      state.publicState = pub;
      state.connected = true;
      state.connError = '';
      updateConnectionBadge();

      // 若仍在投票且投票狀態已變化，清除前輪已選候選人
      if (prevVersion !== pub.version) {
        if (pub.status !== 'voting') {
          state.selectedCandidate = '';
        }
        // 學生已登入時同步更新是否已投狀態
        const tok = API.getGoogleToken();
        if (state.mode === 'student' && isTokenFresh(tok)) {
          await refreshStudentIdentity(true);
        }
        // 管理員模式時同步後台資料
        if (state.mode === 'admin' && API.getAdminToken()) {
          await refreshAdminData(true);
        }
        renderCurrentView();
      } else if (forceRender) {
        renderCurrentView();
      }
    } catch (err) {
      state.connected = false;
      state.connError = err.message;
      updateConnectionBadge();
      if (forceRender) renderCurrentView();
    }
  }

  function startPolling() {
    clearInterval(state.pollTimer);
    state.pollTimer = setInterval(function() {
      if (state.proxySession) return;
      refreshPublicState(false);
    }, 2800);
  }

  // ==========================================
  // Mode Switching
  // ==========================================

  function setMode(mode) {
    if (!state.isAdminEntry && mode === 'admin') {
      mode = 'student';
    }
    state.mode = mode;
    $all('.nav-pill[data-mode]').forEach(function(btn) {
      btn.classList.toggle('active', btn.getAttribute('data-mode') === mode);
    });
    $('#view-student').classList.toggle('hidden', mode !== 'student');
    $('#view-board').classList.toggle('hidden', mode !== 'board');
    $('#view-admin').classList.toggle('hidden', mode !== 'admin');

    if (mode === 'admin' && API.getAdminToken()) {
      refreshAdminData(true);
    } else if (mode === 'student' && isTokenFresh(API.getGoogleToken())) {
      refreshStudentIdentity(false).then(renderCurrentView);
    } else {
      renderCurrentView();
    }
  }

  function renderCurrentView() {
    if (state.proxySession) {
      renderProxyView();
      return;
    }
    if (state.mode === 'student') renderStudentView();
    else if (state.mode === 'board') renderBoardView();
    else if (state.mode === 'admin') renderAdminView();
  }

  // ==========================================
  // Google Sign-In
  // ==========================================

  function renderGoogleSignInButton(containerId) {
    const cfg = API.getConfig();
    const el = document.getElementById(containerId);
    if (!el) return;
    if (!cfg.googleClientId) {
      el.innerHTML = state.isAdminEntry
        ? '<div class="alert alert-warning">尚未設定 Google OAuth 用戶端 ID（GOOGLE_CLIENT_ID），請點右上角 ⚙️ 完成設定。</div>'
        : '<div class="alert alert-warning">系統尚未完成 Google 登入設定，請聯絡老師確認。</div>';
      return;
    }

    function tryInit(attempts) {
      if (root.google && root.google.accounts && root.google.accounts.id) {
        root.google.accounts.id.initialize({
          client_id: cfg.googleClientId,
          callback: handleGoogleCredential,
          ux_mode: 'popup'
        });
        el.innerHTML = '';
        root.google.accounts.id.renderButton(el, {
          theme: 'filled_blue',
          size: 'large',
          text: 'signin_with',
          shape: 'pill',
          width: 280
        });
      } else if (attempts < 20) {
        setTimeout(function() { tryInit(attempts + 1); }, 250);
      } else {
        el.innerHTML = '<div class="alert alert-danger">Google 登入元件載入失敗，請檢查網路連線並重新整理。</div>';
      }
    }
    tryInit(0);
  }

  async function handleGoogleCredential(response) {
    if (!response || !response.credential) return;
    const idToken = response.credential;
    const payload = decodeJwtPayload(idToken);
    API.setGoogleToken(idToken);
    state.googleUser = payload ? { email: payload.email, name: payload.name } : null;
    try {
      await refreshStudentIdentity(false);
      renderStudentView();
    } catch (err) {
      showToast(err.message);
      API.setGoogleToken('');
      state.googleUser = null;
      state.identifyData = null;
      renderStudentView();
    }
  }

  async function refreshStudentIdentity(silent) {
    const idToken = API.getGoogleToken();
    if (!isTokenFresh(idToken)) {
      API.setGoogleToken('');
      state.googleUser = null;
      state.identifyData = null;
      return;
    }
    try {
      const res = await API.apiPost('studentIdentify', { idToken: idToken });
      state.identifyData = res;
      if (!state.googleUser && res.userEmail) {
        state.googleUser = { email: res.userEmail, name: '' };
      }
    } catch (err) {
      if (!silent) throw err;
      if (/憑證/.test(err.message)) {
        API.setGoogleToken('');
        state.googleUser = null;
        state.identifyData = null;
      }
    }
  }

  function signOutStudent() {
    API.setGoogleToken('');
    state.googleUser = null;
    state.identifyData = null;
    state.selectedBindSeat = '';
    state.selectedCandidate = '';
    if (root.google && root.google.accounts && root.google.accounts.id) {
      root.google.accounts.id.disableAutoSelect();
    }
    renderStudentView();
  }

  // ==========================================
  // Student View
  // ==========================================

  function renderTalliesHtml(result) {
    if (!result || !Array.isArray(result.tallies)) return '';
    const maxVotes = Math.max(1, result.tallies.reduce(function(m, t) { return Math.max(m, t.votes); }, 0));
    const tiedSet = {};
    (result.tiedNames || []).forEach(function(n) { tiedSet[n] = true; });

    return result.tallies.map(function(t) {
      const pct = Math.round((t.votes / maxVotes) * 100);
      const isWinner = result.status === 'elected' && t.name === result.winnerName;
      const isTied = result.status === 'tie' && tiedSet[t.name];
      const cls = isWinner ? 'winner' : (isTied ? 'tied' : '');
      return (
        '<div class="tally-row ' + cls + '">' +
          '<div class="tally-head">' +
            '<span>' + esc(getSeatLabel(t.seat) + t.name) + (isWinner ? ' 👑 當選' : (isTied ? ' 🔥 平手' : '')) + '</span>' +
            '<span>' + t.votes + ' 票</span>' +
          '</div>' +
          '<div class="tally-bar-bg"><div class="tally-bar-fill" style="width:' + pct + '%;"></div></div>' +
        '</div>'
      );
    }).join('');
  }

  function renderElectedSummaryHtml(positions) {
    const elected = (positions || []).filter(function(p) { return p.status === 'elected'; });
    if (elected.length === 0) return '';
    return (
      '<div class="card">' +
        '<div class="card-title"><span>🏅 已當選幹部名單</span><span class="badge badge-success">' + elected.length + ' / ' + positions.length + ' 項</span></div>' +
        '<div class="winner-cards">' +
          elected.map(function(p) {
            return (
              '<div class="winner-card">' +
                '<div class="winner-role">' + esc(p.order + '. ' + p.name) + '</div>' +
                '<div class="winner-person">' + esc(getSeatLabel(p.winnerSeat) + p.winnerName) + '</div>' +
                '<div class="muted">' + (p.totalBallots > 0 ? ('得票 ' + p.winVotes + ' / ' + p.totalBallots + ' 票（第 ' + p.winRound + ' 輪）') : '唯一候選人直接當選') + '</div>' +
              '</div>'
            );
          }).join('') +
        '</div>' +
      '</div>'
    );
  }

  function renderStudentView() {
    const container = $('#view-student');
    const cfg = API.getConfig();
    if (!cfg.gasUrl) {
      if (state.isAdminEntry) {
        container.innerHTML =
          '<div class="narrow card">' +
            '<h2 style="margin-top:0;">尚未設定連線</h2>' +
            '<p class="muted">請先點右上角 <b>⚙️ 設定</b>，填入 GAS 網頁應用程式網址與 Google OAuth 用戶端 ID。</p>' +
            '<button class="btn btn-primary" id="stu-open-cfg">開啟連線設定</button>' +
          '</div>';
        $('#stu-open-cfg').onclick = openSettingsModal;
      } else {
        container.innerHTML =
          '<div class="narrow card">' +
            '<h2 style="margin-top:0;">系統準備中</h2>' +
            '<p class="muted">投票系統尚未完成連線設定，請稍候或向老師確認。</p>' +
          '</div>';
      }
      return;
    }

    if (!state.publicState) {
      container.innerHTML = '<div class="narrow card"><p class="muted">正在讀取投票狀態…</p></div>';
      return;
    }

    const pub = state.publicState;
    const tok = API.getGoogleToken();
    const signedIn = isTokenFresh(tok) && state.identifyData;

    if (!signedIn) {
      let statusBanner = '';
      if (pub.status === 'voting' && pub.currentPosition) {
        statusBanner = '<div class="alert alert-info">目前正在進行：<b>' + esc(pub.currentPosition.name) + '</b>' + (pub.currentRoundNo > 1 ? '（第 ' + pub.currentRoundNo + ' 輪 PK）' : '') + '</div>';
      } else if (pub.status === 'completed') {
        statusBanner = '<div class="alert alert-success">本次班級幹部選舉已全部完成！</div>';
      } else {
        statusBanner = '<div class="alert alert-info">請先使用個人 Google 帳號登入以驗證班級身分。</div>';
      }

      container.innerHTML =
        '<div class="narrow">' +
          '<div class="card" style="text-align:center;">' +
            '<h2 style="margin-top:0;">學生投票登入</h2>' +
            statusBanner +
            '<p class="muted">為確保一人一票且防止冒投，請使用自己的 Google 帳號登入。<br><b>投票採完全無記名，不會公開您投給誰。</b></p>' +
            '<div id="google-signin-slot" style="display:flex;justify-content:center;margin:20px 0;"></div>' +
            '<p class="muted" style="font-size:0.82rem;">💡 若從 Google Classroom 內建瀏覽器無法彈出登入視窗，請點右上角「在 Safari / Chrome 中開啟」。</p>' +
          '</div>' +
          (pub.status === 'completed' ? renderElectedSummaryHtml(pub.positions) : '') +
        '</div>';
      renderGoogleSignInButton('google-signin-slot');
      return;
    }

    const idData = state.identifyData;
    const voter = idData.boundVoter;

    // 尚未綁定座號
    if (!voter) {
      const options = (idData.unboundVoters || []).map(function(v) {
        return '<option value="' + v.seat + '"' + (String(state.selectedBindSeat) === String(v.seat) ? ' selected' : '') + '>' + esc(v.seat + '號 ' + v.name) + '</option>';
      }).join('');

      container.innerHTML =
        '<div class="narrow card">' +
          '<div class="card-title"><span>🔗 首次登入身分綁定</span><button id="btn-stu-logout" class="btn btn-sm btn-outline">切換帳號</button></div>' +
          '<div class="alert alert-info">已登入 Google：<b>' + esc(idData.userEmail) + '</b></div>' +
          (idData.unboundVoters.length === 0
            ? '<div class="alert alert-warning">目前沒有可供綁定的座號（可能全班皆已綁定或尚未匯入名單），請向老師確認。</div>'
            : '<p class="muted">請選擇您自己的座號與姓名。綁定後此 Google 帳號將專屬於該座號，無法代投其他人。</p>' +
              '<div class="form-group">' +
                '<label class="form-label">選擇您的座號與姓名</label>' +
                '<select id="bind-seat-select" class="select">' +
                  '<option value="">-- 請選擇 --</option>' + options +
                '</select>' +
              '</div>' +
              '<button id="btn-confirm-bind" class="btn btn-primary btn-lg">確認綁定我的座號</button>'
          ) +
        '</div>';

      $('#btn-stu-logout').onclick = signOutStudent;
      const sel = $('#bind-seat-select');
      if (sel) {
        sel.onchange = function() { state.selectedBindSeat = sel.value; };
      }
      const btnBind = $('#btn-confirm-bind');
      if (btnBind) {
        btnBind.onclick = function() {
          if (!state.selectedBindSeat) { showToast('請先選擇您的座號'); return; }
          const picked = idData.unboundVoters.find(function(v) { return String(v.seat) === String(state.selectedBindSeat); });
          showConfirmModal(
            '確認身分綁定',
            '確定將 Google 帳號（' + idData.userEmail + '）綁定為「' + picked.seat + '號 ' + picked.name + '」嗎？綁定後僅老師可於後台解除。',
            '確認綁定',
            'btn-primary',
            async function() {
              try {
                await API.apiPost('studentBind', { idToken: API.getGoogleToken(), seat: picked.seat });
                showToast('綁定成功！');
                await refreshStudentIdentity(false);
                renderStudentView();
              } catch (err) {
                showToast(err.message);
              }
            }
          );
        };
      }
      return;
    }

    // 已綁定座號：顯示頂部個人卡片
    const headerCard =
      '<div class="card" style="padding:14px 18px;">' +
        '<div style="display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;">' +
          '<div>' +
            '<div style="font-weight:800;font-size:1.05rem;">👤 ' + esc(voter.seat + '號 ' + voter.name) + '</div>' +
            '<div class="muted" style="font-size:0.82rem;">' + esc(idData.userEmail) + '</div>' +
          '</div>' +
          '<button id="btn-stu-logout" class="btn btn-sm btn-outline">切換帳號</button>' +
        '</div>' +
      '</div>';

    let bodyHtml = '';

    if (voter.absent) {
      bodyHtml =
        '<div class="card">' +
          '<div class="alert alert-warning" style="margin:0;">老師已將您標記為「<b>缺席</b>」，本次選舉無須投票。若您已在現場，請告知老師幫您恢復為出席。</div>' +
        '</div>';
    } else if (pub.status === 'completed') {
      bodyHtml =
        '<div class="card" style="text-align:center;">' +
          '<h2 style="margin-top:0;color:var(--success);">🎉 全班幹部選舉圓滿完成！</h2>' +
          '<p class="muted">感謝全體同學的參與，以下為最終當選名單。</p>' +
        '</div>';
    } else if (pub.status === 'setup') {
      const posName = pub.currentPosition ? pub.currentPosition.name : '下一項幹部';
      bodyHtml =
        '<div class="card" style="text-align:center;padding:28px 20px;">' +
          '<div style="font-size:2.2rem;">⏳</div>' +
          '<h2 style="margin:8px 0;">請稍候開投</h2>' +
          '<p class="muted">老師即將開啟「<b>' + esc(posName) + '</b>」投票，畫面會自動更新。</p>' +
        '</div>';
    } else if (pub.status === 'voting' && pub.currentPosition) {
      const pos = pub.currentPosition;
      const pct = pub.turnout.presentCount > 0 ? Math.round((pub.turnout.votedCount / pub.turnout.presentCount) * 100) : 0;

      if (voter.hasVotedCurrentRound) {
        bodyHtml =
          '<div class="card" style="text-align:center;padding:28px 20px;">' +
            '<div style="font-size:2.6rem;">✅</div>' +
            '<h2 style="margin:8px 0;color:var(--success);">已完成本輪投票！</h2>' +
            '<p>您已投出「<b>' + esc(pos.name) + (pub.currentRoundNo > 1 ? '（第 ' + pub.currentRoundNo + ' 輪 PK）' : '') + '</b>」的無記名選票。</p>' +
            '<div style="margin:18px 0 8px;">全班投票進度：<b>' + pub.turnout.votedCount + ' / ' + pub.turnout.presentCount + ' 人</b></div>' +
            '<div class="progress-wrap"><div class="progress-fill" style="width:' + pct + '%;"></div></div>' +
            '<p class="muted" style="margin-top:12px;">請靜候老師截止投票並公布結果。</p>' +
          '</div>';
      } else {
        const candHtml = (pub.activeCandidates || []).map(function(c) {
          const isSel = state.selectedCandidate === c.name;
          return (
            '<div class="candidate-card ' + (isSel ? 'selected' : '') + '" data-cand="' + esc(c.name) + '">' +
              '<div class="candidate-radio"></div>' +
              '<div>' +
                (c.seat ? '<div class="candidate-seat">' + c.seat + ' 號</div>' : '') +
                '<div class="candidate-name">' + esc(c.name) + '</div>' +
              '</div>' +
            '</div>'
          );
        }).join('');

        bodyHtml =
          '<div class="card">' +
            '<div class="card-title">' +
              '<span>🗳️ ' + esc(pos.order + '. ' + pos.name) + '</span>' +
              (pub.currentRoundNo > 1
                ? '<span class="badge badge-warning">🔥 同票第 ' + pub.currentRoundNo + ' 輪 PK</span>'
                : '<span class="badge badge-primary">第 1 輪投票</span>') +
            '</div>' +
            '<p class="muted" style="margin-top:0;">請點選一位候選人後送出（採無記名投票，不設棄權選項）。</p>' +
            '<div class="candidate-grid">' + candHtml + '</div>' +
            '<button id="btn-submit-vote" class="btn btn-primary btn-lg" ' + (state.selectedCandidate && !state.submittingVote ? '' : 'disabled') + '>' +
              (state.submittingVote ? '送出選票中，請稍候…' : (state.selectedCandidate ? '投給「' + esc(state.selectedCandidate) + '」（無記名送出）' : '請先點選一位候選人')) +
            '</button>' +
          '</div>';
      }
    } else if (pub.status === 'round_closed' && pub.lastRoundResult) {
      const res = pub.lastRoundResult;
      let banner = '';
      if (res.status === 'auto_elected') {
        banner = '<div class="alert alert-success">🎉 僅剩 1 位候選人，由 <b>' + esc(getSeatLabel(res.winnerSeat) + res.winnerName) + '</b> 直接當選「' + esc(res.positionName) + '」！</div>';
      } else if (res.status === 'elected') {
        banner = '<div class="alert alert-success">🎉 恭喜 <b>' + esc(getSeatLabel(res.winnerSeat) + res.winnerName) + '</b> 當選「' + esc(res.positionName) + '」！</div>';
      } else if (res.status === 'tie') {
        banner = '<div class="alert alert-warning">⚡ 最高票平手（' + esc((res.tiedNames || []).join('、')) + '），請等老師開啟下一輪 PK 重投！</div>';
      }
      bodyHtml =
        '<div class="card">' +
          '<div class="card-title"><span>📊 開票結果：' + esc(res.positionName) + '</span><span class="badge">第 ' + res.roundNo + ' 輪</span></div>' +
          banner +
          renderTalliesHtml(res) +
        '</div>';
    }

    container.innerHTML = '<div class="narrow">' + headerCard + bodyHtml + renderElectedSummaryHtml(pub.positions) + '</div>';

    const logoutBtn = $('#btn-stu-logout');
    if (logoutBtn) logoutBtn.onclick = signOutStudent;

    $all('#view-student .candidate-card').forEach(function(card) {
      card.onclick = function() {
        state.selectedCandidate = card.getAttribute('data-cand');
        renderStudentView();
      };
    });

    const btnVote = $('#btn-submit-vote');
    if (btnVote) {
      btnVote.onclick = function() {
        if (!state.selectedCandidate || state.submittingVote) return;
        const choice = state.selectedCandidate;
        const pos = pub.currentPosition;
        showConfirmModal(
          '確認投出無記名選票',
          '確定要投給「' + choice + '」嗎？送出後即無法更改或撤回。',
          '確定投票',
          'btn-primary',
          async function() {
            state.submittingVote = true;
            renderStudentView();
            try {
              await API.apiPost('studentVote', {
                idToken: API.getGoogleToken(),
                positionId: pos.id,
                roundNo: pub.currentRoundNo,
                candidateName: choice
              });
              state.selectedCandidate = '';
              showToast('投票成功！');
              await refreshStudentIdentity(false);
              await refreshPublicState(true);
            } catch (err) {
              showToast(err.message);
            } finally {
              state.submittingVote = false;
              renderStudentView();
            }
          }
        );
      };
    }
  }

  // ==========================================
  // Projection Board View
  // ==========================================

  function renderBoardView() {
    const container = $('#view-board');
    const pub = state.publicState;
    if (!pub) {
      container.innerHTML = '<div class="card"><p class="muted">尚未連線或讀取中…</p></div>';
      return;
    }

    let mainCard = '';
    if (pub.status === 'voting' && pub.currentPosition) {
      const pct = pub.turnout.presentCount > 0 ? Math.round((pub.turnout.votedCount / pub.turnout.presentCount) * 100) : 0;
      mainCard =
        '<div class="card">' +
          '<div class="card-title">' +
            '<span style="font-size:1.4rem;">🗳️ 正在投票：' + esc(pub.currentPosition.order + '. ' + pub.currentPosition.name) + '</span>' +
            (pub.currentRoundNo > 1 ? '<span class="badge badge-warning">同票第 ' + pub.currentRoundNo + ' 輪 PK</span>' : '<span class="badge badge-primary">進行中</span>') +
          '</div>' +
          '<div style="font-size:1.2rem;margin:10px 0;">已投票人數：<b>' + pub.turnout.votedCount + ' / ' + pub.turnout.presentCount + ' 人</b>（缺席 ' + pub.turnout.absentCount + ' 人）</div>' +
          '<div class="progress-wrap" style="height:18px;"><div class="progress-fill" style="width:' + pct + '%;"></div></div>' +
          '<div style="margin-top:14px;"><b>本輪候選人：</b>' +
            (pub.activeCandidates || []).map(function(c) {
              return '<span class="badge" style="margin:4px;font-size:0.95rem;padding:6px 12px;">' + esc(getSeatLabel(c.seat) + c.name) + '</span>';
            }).join('') +
          '</div>' +
        '</div>';
    } else if (pub.status === 'round_closed' && pub.lastRoundResult) {
      const res = pub.lastRoundResult;
      mainCard =
        '<div class="card">' +
          '<div class="card-title"><span style="font-size:1.4rem;">📊 開票結果：' + esc(res.positionName) + '</span><span class="badge">第 ' + res.roundNo + ' 輪</span></div>' +
          (res.status === 'elected' ? '<div class="alert alert-success" style="font-size:1.15rem;">🎉 恭喜 <b>' + esc(getSeatLabel(res.winnerSeat) + res.winnerName) + '</b> 當選！</div>' : '') +
          (res.status === 'auto_elected' ? '<div class="alert alert-success" style="font-size:1.15rem;">🎉 僅剩 1 位候選人，<b>' + esc(getSeatLabel(res.winnerSeat) + res.winnerName) + '</b> 直接當選！</div>' : '') +
          (res.status === 'tie' ? '<div class="alert alert-warning" style="font-size:1.15rem;">⚡ 最高票平手：<b>' + esc((res.tiedNames || []).join('、')) + '</b>，即將進行 PK 重投！</div>' : '') +
          renderTalliesHtml(res) +
        '</div>';
    } else if (pub.status === 'completed') {
      mainCard =
        '<div class="card" style="text-align:center;">' +
          '<h2 style="margin:0;color:var(--success);font-size:1.7rem;">🏆 全班幹部當選總名單</h2>' +
          '<p class="muted">全數幹部已選舉完畢！</p>' +
        '</div>';
    } else {
      mainCard =
        '<div class="card">' +
          '<h2 style="margin-top:0;">⏳ 等待老師開始投票</h2>' +
          '<p class="muted">下一項幹部：<b>' + esc(pub.currentPosition ? pub.currentPosition.name : '尚未設定') + '</b></p>' +
        '</div>';
    }

    container.innerHTML = mainCard + renderElectedSummaryHtml(pub.positions);
  }

  // ==========================================
  // Admin View
  // ==========================================

  async function refreshAdminData(silent) {
    if (!API.getAdminToken()) return;
    try {
      const data = await API.adminPost('adminGetState', {});
      state.adminData = data;
      state.publicState = data.publicState;
      if (!state.selectedPosId && data.positions && data.positions.length > 0) {
        const cur = data.publicState.currentPosition;
        state.selectedPosId = cur ? cur.id : data.positions[0].id;
      }
      if (!silent) renderAdminView();
    } catch (err) {
      if (err.authError) {
        showToast(err.message);
        renderAdminView();
      } else if (!silent) {
        showToast(err.message);
      }
    }
  }

  function renderAdminView() {
    const container = $('#view-admin');
    const cfg = API.getConfig();
    if (!cfg.gasUrl) {
      container.innerHTML =
        '<div class="narrow card">' +
          '<h2 style="margin-top:0;">尚未設定後端連線</h2>' +
          '<p class="muted">請先點右上角 <b>⚙️</b> 設定 GAS 網頁應用程式網址。</p>' +
          '<button id="adm-open-cfg" class="btn btn-primary">開啟連線設定</button>' +
        '</div>';
      $('#adm-open-cfg').onclick = openSettingsModal;
      return;
    }

    if (!API.getAdminToken()) {
      container.innerHTML =
        '<div class="narrow card">' +
          '<h2 style="margin-top:0;">🔐 老師管理後台登入</h2>' +
          '<p class="muted">請輸入管理員密碼（系統初始預設密碼為 <code>1234</code>，登入後可於「匯入與設定」分頁修改）。</p>' +
          '<div class="form-group">' +
            '<label class="form-label">管理員密碼</label>' +
            '<input id="adm-pw-input" type="password" class="input" placeholder="請輸入管理員密碼" />' +
          '</div>' +
          '<button id="btn-adm-login" class="btn btn-primary btn-lg">登入管理後台</button>' +
        '</div>';

      const doLogin = async function() {
        const pw = $('#adm-pw-input').value;
        try {
          const res = await API.apiPost('adminLogin', { password: pw });
          API.setAdminToken(res.adminToken);
          showToast('已登入管理後台');
          await refreshAdminData(false);
        } catch (err) {
          showToast(err.message);
        }
      };
      $('#btn-adm-login').onclick = doLogin;
      $('#adm-pw-input').onkeydown = function(e) { if (e.key === 'Enter') doLogin(); };
      return;
    }

    if (!state.adminData) {
      container.innerHTML = '<div class="card"><p class="muted">正在載入後台資料…</p></div>';
      refreshAdminData(false);
      return;
    }

    // 避免在老師打字搜尋或編輯欄位時重繪打斷游標
    const activeEl = document.activeElement;
    if (activeEl && container.contains(activeEl) && (activeEl.tagName === 'INPUT' || activeEl.tagName === 'SELECT')) {
      return;
    }

    const tabsHtml =
      '<div class="tabs">' +
        '<button class="tab-btn ' + (state.adminTab === 'control' ? 'active' : '') + '" data-tab="control">🎛️ 投開票控制</button>' +
        '<button class="tab-btn ' + (state.adminTab === 'voters' ? 'active' : '') + '" data-tab="voters">👥 投票名單與現場代投</button>' +
        '<button class="tab-btn ' + (state.adminTab === 'positions' ? 'active' : '') + '" data-tab="positions">📋 幹部與候選人</button>' +
        '<button class="tab-btn ' + (state.adminTab === 'import' ? 'active' : '') + '" data-tab="import">📥 匯入 / 匯出與設定</button>' +
        '<button id="btn-adm-logout" class="btn btn-outline btn-sm" style="margin-left:auto;">登出後台</button>' +
      '</div>';

    let tabBody = '';
    if (state.adminTab === 'control') tabBody = buildAdminControlTab();
    else if (state.adminTab === 'voters') tabBody = buildAdminVotersTab();
    else if (state.adminTab === 'positions') tabBody = buildAdminPositionsTab();
    else if (state.adminTab === 'import') tabBody = buildAdminImportTab();

    container.innerHTML = tabsHtml + tabBody;

    $all('#view-admin .tab-btn[data-tab]').forEach(function(btn) {
      btn.onclick = function() {
        state.adminTab = btn.getAttribute('data-tab');
        renderAdminView();
      };
    });
    $('#btn-adm-logout').onclick = function() {
      API.setAdminToken('');
      state.adminData = null;
      renderAdminView();
    };

    bindAdminTabEvents();
  }

  function getEligibleForPosition(posId) {
    const d = state.adminData;
    const seen = {};
    return (d.candidates || [])
      .filter(function(c) { return String(c.positionId) === String(posId); })
      .filter(function(c) {
        if (seen[c.name]) return false;
        seen[c.name] = true;
        return !d.electedMap[c.name];
      });
  }

  function buildAdminControlTab() {
    const d = state.adminData;
    const pub = d.publicState;
    const pos = pub.currentPosition;
    const positions = d.positions || [];

    const stripHtml =
      '<div class="card">' +
        '<div class="card-title"><span>幹部開票進度</span><span class="badge">' + positions.filter(function(p) { return p.status === 'elected'; }).length + ' / ' + positions.length + ' 已選出</span></div>' +
        '<div class="pos-strip">' +
          positions.map(function(p) {
            const isCur = pos && p.id === pos.id && pub.status !== 'completed';
            const cls = p.status === 'elected' ? 'elected' : (isCur ? 'active' : '');
            return '<div class="pos-chip ' + cls + '">' + esc(p.order + '. ' + p.name) + (p.winnerName ? (' ✅ ' + esc(p.winnerName)) : '') + '</div>';
          }).join('') +
        '</div>' +
      '</div>';

    if (positions.length === 0 || (d.voters || []).length === 0) {
      return (
        '<div class="card">' +
          '<div class="alert alert-warning">尚未匯入投票者名單與幹部清單！請先切換到「📥 匯入 / 匯出與設定」上傳 Excel 檔，或在分頁手動新增。</div>' +
          '<button id="btn-goto-import" class="btn btn-primary">前往匯入 Excel 名單</button>' +
        '</div>' + stripHtml
      );
    }

    let controlHtml = '';
    if (pub.status === 'completed') {
      controlHtml =
        '<div class="card">' +
          '<div class="alert alert-success">🏆 所有幹部均已選舉完畢！</div>' +
          '<div style="display:flex;gap:10px;flex-wrap:wrap;">' +
            '<button id="btn-export-xlsx" class="btn btn-success">📥 下載當選名單 Excel</button>' +
            '<button id="btn-goto-board" class="btn btn-outline">📺 開啟全班投影總表</button>' +
          '</div>' +
        '</div>' +
        renderElectedSummaryHtml(positions);
    } else if (pub.status === 'setup' && pos) {
      const posAllCands = (d.candidates || []).filter(function(c) { return String(c.positionId) === String(pos.id); });
      const eligible = getEligibleForPosition(pos.id);
      const excluded = posAllCands.filter(function(c) { return !!d.electedMap[c.name]; });

      let candPreview = '';
      if (eligible.length === 0) {
        candPreview =
          '<div class="alert alert-danger">「' + esc(pos.name) + '」目前可用候選人為 <b>0 位</b>（可能已被前面當選剔除或尚未提名），請新增候選人後再開投！</div>' +
          '<button id="btn-quick-edit-cands" class="btn btn-warning">＋ 立即為「' + esc(pos.name) + '」新增候選人</button>';
      } else if (eligible.length === 1) {
        candPreview =
          '<div class="alert alert-info">「' + esc(pos.name) + '」扣除已當選同學後，<b>僅剩 1 位候選人：' + esc(getSeatLabel(eligible[0].seat) + eligible[0].name) + '</b>，依規則將直接當選。</div>' +
          '<button id="btn-start-pos" class="btn btn-success btn-lg">✅ 確認由「' + esc(eligible[0].name) + '」直接當選</button>';
      } else {
        candPreview =
          '<div style="margin-bottom:14px;"><b>本項可用候選人（' + eligible.length + ' 位）：</b><br>' +
            eligible.map(function(c) {
              return '<span class="badge badge-primary" style="margin:4px 4px 0 0;font-size:0.9rem;padding:5px 10px;">' + esc(getSeatLabel(c.seat) + c.name) + '</span>';
            }).join('') +
          '</div>' +
          '<div style="display:flex;gap:10px;flex-wrap:wrap;">' +
            '<button id="btn-start-pos" class="btn btn-primary btn-lg" style="flex:1;">▶ 開啟「' + esc(pos.name) + '」投票</button>' +
            '<button id="btn-quick-edit-cands" class="btn btn-outline">✏️ 微調候選人</button>' +
          '</div>';
      }

      const excludedHtml = excluded.length > 0
        ? '<p class="muted" style="margin-top:12px;">已自動排除重複當選者：' + excluded.map(function(c) { return esc(c.name) + '（已當選' + esc(d.electedMap[c.name]) + '）'; }).join('、') + '</p>'
        : '';

      controlHtml =
        '<div class="card">' +
          '<div class="card-title"><span>準備開投：第 ' + pos.order + ' 項 — ' + esc(pos.name) + '</span><span class="badge">出席 ' + pub.turnout.presentCount + ' 人（缺席 ' + pub.turnout.absentCount + ' 人）</span></div>' +
          candPreview +
          excludedHtml +
        '</div>';
    } else if (pub.status === 'voting' && pos) {
      const pct = pub.turnout.presentCount > 0 ? Math.round((pub.turnout.votedCount / pub.turnout.presentCount) * 100) : 0;
      const unvoted = (d.voters || []).filter(function(v) { return !v.absent && !v.hasVotedCurrentRound; });
      const unvotedHtml = unvoted.length === 0
        ? '<div class="alert alert-success">🎉 全體出席同學（' + pub.turnout.presentCount + ' 人）皆已投票完畢！可以開票囉！</div>'
        : '<div style="margin-top:14px;"><b>尚未投票同學（' + unvoted.length + ' 人）— 若手機/網路故障可點右側現場代投：</b>' +
            '<div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(230px,1fr));gap:8px;margin-top:8px;">' +
              unvoted.map(function(v) {
                return (
                  '<div style="display:flex;align-items:center;justify-content:space-between;padding:8px 10px;border:1px solid var(--border);border-radius:10px;background:var(--surface-alt);">' +
                    '<span><b>' + v.seat + '號 ' + esc(v.name) + '</b></span>' +
                    '<button class="btn btn-sm btn-warning btn-proxy-vote" data-seat="' + v.seat + '">🤝 現場代投</button>' +
                  '</div>'
                );
              }).join('') +
            '</div>' +
          '</div>';

      controlHtml =
        '<div class="card">' +
          '<div class="card-title">' +
            '<span>🟢 投票進行中：' + esc(pos.order + '. ' + pos.name) + '</span>' +
            (pub.currentRoundNo > 1 ? '<span class="badge badge-warning">🔥 第 ' + pub.currentRoundNo + ' 輪 PK 重投</span>' : '<span class="badge badge-primary">第 1 輪</span>') +
          '</div>' +
          '<div style="font-size:1.1rem;">已投票：<b>' + pub.turnout.votedCount + ' / ' + pub.turnout.presentCount + ' 人</b>（缺席 ' + pub.turnout.absentCount + ' 人）</div>' +
          '<div class="progress-wrap"><div class="progress-fill" style="width:' + pct + '%;"></div></div>' +
          '<div style="margin:14px 0;">' +
            '<button id="btn-close-tally" class="btn btn-danger btn-lg">⏹ 截止投票並立即開票</button>' +
          '</div>' +
          unvotedHtml +
        '</div>';
    } else if (pub.status === 'round_closed' && pub.lastRoundResult) {
      const res = pub.lastRoundResult;
      const isTie = res.status === 'tie';
      const remainingPending = positions.filter(function(p) { return p.status !== 'elected'; }).length;
      controlHtml =
        '<div class="card">' +
          '<div class="card-title"><span>📊 開票結果：' + esc(res.positionName) + '</span><span class="badge">第 ' + res.roundNo + ' 輪</span></div>' +
          (res.status === 'auto_elected' ? '<div class="alert alert-success">🎉 僅剩 1 位候選人，<b>' + esc(getSeatLabel(res.winnerSeat) + res.winnerName) + '</b> 直接當選！已自動從後續候選人移除。</div>' : '') +
          (res.status === 'elected' ? '<div class="alert alert-success">🎉 恭喜 <b>' + esc(getSeatLabel(res.winnerSeat) + res.winnerName) + '</b> 當選「' + esc(res.positionName) + '」！已自動從後續候選人移除。</div>' : '') +
          (isTie ? '<div class="alert alert-warning">⚡ 最高票同票平手：<b>' + esc((res.tiedNames || []).join('、')) + '</b>！請針對同票候選人再投票一次。</div>' : '') +
          renderTalliesHtml(res) +
          '<div style="margin-top:16px;">' +
            (isTie
              ? '<button id="btn-start-runoff" class="btn btn-warning btn-lg">🔥 開啟第 ' + (res.roundNo + 1) + ' 輪同票 PK 重投</button>'
              : '<button id="btn-next-pos" class="btn btn-success btn-lg">' + (remainingPending > 0 ? '➡ 確認當選人，準備下一項幹部' : '🏆 完成全部開票，顯示所有當選名單') + '</button>'
            ) +
          '</div>' +
        '</div>';
    }

    return controlHtml + stripHtml;
  }

  function buildAdminVotersTab() {
    const d = state.adminData;
    const voters = d.voters || [];
    const pub = d.publicState;
    const isVoting = pub.status === 'voting';

    const presentCount = voters.filter(function(v) { return !v.absent; }).length;
    const absentCount = voters.length - presentCount;
    const unvotedCount = voters.filter(function(v) { return !v.absent && !v.hasVotedCurrentRound; }).length;
    const boundCount = voters.filter(function(v) { return v.bound; }).length;

    const filtered = voters.filter(function(v) {
      if (state.voterFilter === 'unvoted' && (v.absent || v.hasVotedCurrentRound)) return false;
      if (state.voterFilter === 'absent' && !v.absent) return false;
      if (state.voterFilter === 'bound' && !v.bound) return false;
      if (state.voterSearch) {
        const q = state.voterSearch.trim().toLowerCase();
        if (String(v.seat).indexOf(q) === -1 && v.name.toLowerCase().indexOf(q) === -1 && (v.email || '').indexOf(q) === -1) return false;
      }
      return true;
    });

    return (
      '<div class="card">' +
        '<div class="card-title">' +
          '<span>👥 投票者名單管理（共 ' + voters.length + ' 人）</span>' +
          '<div style="display:flex;gap:6px;flex-wrap:wrap;">' +
            '<span class="badge badge-success">出席 ' + presentCount + '</span>' +
            '<span class="badge badge-warning">缺席 ' + absentCount + '</span>' +
            '<span class="badge badge-primary">已綁定 Google ' + boundCount + '</span>' +
            (isVoting ? '<span class="badge badge-danger">本輪未投 ' + unvotedCount + '</span>' : '') +
          '</div>' +
        '</div>' +
        '<div style="display:flex;gap:8px;flex-wrap:wrap;margin-bottom:14px;">' +
          '<button class="btn btn-sm ' + (state.voterFilter === 'all' ? 'btn-primary' : 'btn-outline') + '" data-vfilter="all">全部</button>' +
          '<button class="btn btn-sm ' + (state.voterFilter === 'unvoted' ? 'btn-primary' : 'btn-outline') + '" data-vfilter="unvoted">本輪未投</button>' +
          '<button class="btn btn-sm ' + (state.voterFilter === 'absent' ? 'btn-primary' : 'btn-outline') + '" data-vfilter="absent">缺席名單</button>' +
          '<button class="btn btn-sm ' + (state.voterFilter === 'bound' ? 'btn-primary' : 'btn-outline') + '" data-vfilter="bound">已綁定帳號</button>' +
          '<input id="voter-search" class="input" style="max-width:220px;padding:6px 10px;font-size:0.9rem;margin-left:auto;" placeholder="搜尋座號 / 姓名" value="' + esc(state.voterSearch) + '" />' +
        '</div>' +
        '<div style="display:flex;gap:8px;flex-wrap:wrap;margin-bottom:14px;padding:10px;background:var(--surface-alt);border-radius:10px;">' +
          '<input id="new-voter-seat" type="number" class="input" style="width:90px;padding:7px 10px;" placeholder="座號" />' +
          '<input id="new-voter-name" type="text" class="input" style="width:150px;padding:7px 10px;" placeholder="姓名" />' +
          '<input id="new-voter-email" type="email" class="input" style="flex:1;min-width:160px;padding:7px 10px;" placeholder="Google信箱（選填）" />' +
          '<button id="btn-add-voter" class="btn btn-primary btn-sm">＋ 新增同學</button>' +
        '</div>' +
        '<div class="table-wrap">' +
          '<table>' +
            '<thead><tr><th>座號</th><th>姓名</th><th>Google 綁定</th><th>出席狀態</th>' + (isVoting ? '<th>本輪狀態</th>' : '') + '<th>操作</th></tr></thead>' +
            '<tbody>' +
              filtered.map(function(v) {
                const voteBadge = v.absent
                  ? '<span class="badge">免投（缺席）</span>'
                  : (v.hasVotedCurrentRound ? '<span class="badge badge-success">✅ 已投票</span>' : '<span class="badge badge-danger">⏳ 未投票</span>');
                return (
                  '<tr>' +
                    '<td><b>' + v.seat + '</b></td>' +
                    '<td><b>' + esc(v.name) + '</b></td>' +
                    '<td>' + (v.bound ? '<span class="badge badge-primary">' + esc(v.email || '已綁定') + '</span>' : (v.email ? '<span class="muted">預設：' + esc(v.email) + '</span>' : '<span class="muted">未綁定</span>')) + '</td>' +
                    '<td>' +
                      '<button class="btn btn-sm ' + (v.absent ? 'btn-warning' : 'btn-outline') + ' btn-toggle-absent" data-seat="' + v.seat + '" data-absent="' + (!v.absent) + '">' +
                        (v.absent ? '🚫 缺席（點此恢復）' : '✅ 出席（點此設缺席）') +
                      '</button>' +
                    '</td>' +
                    (isVoting ? '<td>' + voteBadge + '</td>' : '') +
                    '<td><div class="row-actions">' +
                      (isVoting && !v.absent && !v.hasVotedCurrentRound ? '<button class="btn btn-sm btn-warning btn-proxy-vote" data-seat="' + v.seat + '">🤝 現場代投</button>' : '') +
                      (v.bound ? '<button class="btn btn-sm btn-outline btn-unbind" data-seat="' + v.seat + '">解除綁定</button>' : '') +
                      '<button class="btn btn-sm btn-outline btn-del-voter" data-seat="' + v.seat + '" style="color:var(--danger);">刪除</button>' +
                    '</div></td>' +
                  '</tr>'
                );
              }).join('') +
            '</tbody>' +
          '</table>' +
        '</div>' +
      '</div>'
    );
  }

  function buildAdminPositionsTab() {
    const d = state.adminData;
    const positions = d.positions || [];
    const isVoting = d.publicState.status === 'voting';

    if (!state.selectedPosId && positions.length > 0) {
      state.selectedPosId = positions[0].id;
    }
    const selPos = positions.find(function(p) { return String(p.id) === String(state.selectedPosId); }) || positions[0];
    const selCands = selPos ? (d.candidates || []).filter(function(c) { return String(c.positionId) === String(selPos.id); }) : [];

    return (
      '<div class="grid-2">' +
        '<div class="card">' +
          '<div class="card-title"><span>📋 幹部名稱與重要性順序</span></div>' +
          '<p class="muted" style="margin-top:0;">由上而下依序開票，前項當選者會自動從後面候選人名單中移除。</p>' +
          '<div style="display:flex;gap:8px;margin-bottom:12px;">' +
            '<input id="new-pos-name" class="input" style="padding:7px 10px;" placeholder="新增幹部名稱，例如：體育股長" ' + (isVoting ? 'disabled' : '') + ' />' +
            '<button id="btn-add-pos" class="btn btn-primary btn-sm" ' + (isVoting ? 'disabled' : '') + '>＋ 新增</button>' +
          '</div>' +
          '<div style="display:flex;flex-direction:column;gap:8px;">' +
            positions.map(function(p, idx) {
              const isSel = selPos && p.id === selPos.id;
              const locked = p.status === 'elected' || isVoting;
              return (
                '<div style="display:flex;align-items:center;gap:6px;padding:8px 10px;border-radius:10px;border:1px solid ' + (isSel ? 'var(--primary)' : 'var(--border)') + ';background:' + (isSel ? 'var(--primary-soft)' : '#fff') + ';">' +
                  '<button class="btn btn-sm btn-outline btn-sel-pos" data-id="' + esc(p.id) + '" style="flex:1;justify-content:flex-start;border:none;background:transparent;">' +
                    '<b>' + (idx + 1) + '. ' + esc(p.name) + '</b>' +
                    (p.winnerName ? ' <span class="badge badge-success">✅ ' + esc(p.winnerName) + '</span>' : '') +
                  '</button>' +
                  '<button class="btn btn-sm btn-outline btn-move-pos" data-idx="' + idx + '" data-dir="-1" ' + (idx === 0 || locked || (positions[idx - 1] && positions[idx - 1].status === 'elected') ? 'disabled' : '') + '>↑</button>' +
                  '<button class="btn btn-sm btn-outline btn-move-pos" data-idx="' + idx + '" data-dir="1" ' + (idx === positions.length - 1 || locked ? 'disabled' : '') + '>↓</button>' +
                  '<button class="btn btn-sm btn-outline btn-del-pos" data-id="' + esc(p.id) + '" style="color:var(--danger);" ' + (locked ? 'disabled' : '') + '>✕</button>' +
                '</div>'
              );
            }).join('') +
          '</div>' +
        '</div>' +
        '<div class="card">' +
          '<div class="card-title"><span>🎯 候選人名單：' + (selPos ? esc(selPos.name) : '無') + '</span>' +
            (selPos ? '<button id="btn-pick-cands" class="btn btn-primary btn-sm" ' + (selPos.status === 'elected' || (isVoting && d.publicState.currentPosition && d.publicState.currentPosition.id === selPos.id) ? 'disabled' : '') + '>＋ 勾選班級同學</button>' : '') +
          '</div>' +
          (selPos
            ? (selCands.length === 0
                ? '<div class="alert alert-warning">此幹部目前沒有候選人，請點右上方「＋ 勾選班級同學」加入。</div>'
                : '<div style="display:flex;flex-direction:column;gap:8px;">' +
                    selCands.map(function(c) {
                      const alreadyWon = d.electedMap[c.name];
                      const canEdit = selPos.status !== 'elected' && !(isVoting && d.publicState.currentPosition && d.publicState.currentPosition.id === selPos.id);
                      return (
                        '<div style="display:flex;align-items:center;justify-content:space-between;padding:8px 12px;border:1px solid var(--border);border-radius:10px;">' +
                          '<div>' +
                            '<span style="' + (alreadyWon ? 'text-decoration:line-through;color:var(--text-muted);' : 'font-weight:700;') + '">' + esc(getSeatLabel(c.seat) + c.name) + '</span>' +
                            (alreadyWon ? ' <span class="badge badge-success">已當選「' + esc(alreadyWon) + '」自動剔除</span>' : '') +
                          '</div>' +
                          (canEdit ? '<button class="btn btn-sm btn-outline btn-del-cand" data-name="' + esc(c.name) + '" style="color:var(--danger);">移除</button>' : '') +
                        '</div>'
                      );
                    }).join('') +
                  '</div>'
              )
            : '<p class="muted">請先新增幹部。</p>'
          ) +
        '</div>' +
      '</div>'
    );
  }

  function buildAdminImportTab() {
    const d = state.adminData;
    const draft = state.importDraft;
    const votersCount = draft.voters ? draft.voters.length : (d.voters || []).length;
    const posCount = draft.positions ? draft.positions.length : (d.positions || []).length;
    const candCount = draft.candidates ? draft.candidates.length : (d.candidates || []).length;

    const previewWarnings = []
      .concat(draft.votersWarnings || [])
      .concat(draft.positionsWarnings || [])
      .concat(draft.candidatesWarnings || []);

    const hasDraft = !!(draft.voters || draft.positions || draft.candidates);

    return (
      '<div class="grid-2">' +
        '<div class="card">' +
          '<div class="card-title"><span>📥 上傳匯入 Excel 名單 (.xlsx)</span></div>' +
          '<p class="muted" style="margin-top:0;">直接支援您的「投票者名單.xlsx」、「幹部名稱.xlsx」、「候選人名單.xlsx」格式，也可只上傳其中一兩份進行更新。</p>' +
          '<div class="form-group">' +
            '<label class="form-label">1. 投票者名單 (.xlsx) — 含座號、姓名（可選填 Email）</label>' +
            '<input id="file-voters" type="file" accept=".xlsx,.xls,.csv" class="input" />' +
          '</div>' +
          '<div class="form-group">' +
            '<label class="form-label">2. 幹部名稱 (.xlsx) — 含序號、幹部名稱</label>' +
            '<input id="file-positions" type="file" accept=".xlsx,.xls,.csv" class="input" />' +
          '</div>' +
          '<div class="form-group">' +
            '<label class="form-label">3. 候選人名單 (.xlsx) — 支援「新學期的○○，我提名...」格式</label>' +
            '<input id="file-candidates" type="file" accept=".xlsx,.xls,.csv" class="input" />' +
          '</div>' +
          '<div class="alert alert-info">' +
            '目前預備套用內容：<b>投票者 ' + votersCount + ' 人</b>、<b>幹部 ' + posCount + ' 項</b>、<b>候選提名 ' + candCount + ' 筆</b>' +
          '</div>' +
          (previewWarnings.length > 0
            ? '<div class="alert alert-warning"><b>匯入提醒：</b><ul style="margin:6px 0 0;padding-left:18px;">' +
                previewWarnings.slice(0, 12).map(function(w) { return '<li>' + esc(w) + '</li>'; }).join('') +
                (previewWarnings.length > 12 ? '<li>…還有 ' + (previewWarnings.length - 12) + ' 則提醒</li>' : '') +
              '</ul></div>'
            : '') +
          '<label style="display:flex;align-items:center;gap:8px;margin-bottom:12px;cursor:pointer;">' +
            '<input id="chk-keep-bindings" type="checkbox" checked /> <span>保留同姓名同學既有的 Google 帳號綁定</span>' +
          '</label>' +
          '<button id="btn-apply-import" class="btn btn-primary btn-lg" ' + (hasDraft ? '' : 'disabled') + '>💾 確認匯入並寫入系統（會重置目前投票進度）</button>' +
        '</div>' +

        '<div>' +
          '<div class="card">' +
            '<div class="card-title"><span>📤 匯出與重置</span></div>' +
            '<div style="display:flex;flex-direction:column;gap:10px;">' +
              '<button id="btn-export-xlsx-2" class="btn btn-success">📥 下載選舉結果 Excel 總表</button>' +
              '<button id="btn-reset-votes" class="btn btn-outline" style="color:var(--warning);border-color:var(--warning);">🔄 清空選票重新選舉（保留名單與 Google 綁定）</button>' +
              '<button id="btn-reset-all-bindings" class="btn btn-outline" style="color:var(--danger);border-color:var(--danger);">⚠️ 清空選票並解除全班 Google 綁定</button>' +
            '</div>' +
          '</div>' +

          '<div class="card">' +
            '<div class="card-title"><span>🔐 安全與 Google 登入設定</span></div>' +
            '<div class="form-group">' +
              '<label class="form-label">後端驗證用 Google Client ID</label>' +
              '<input id="adm-client-id" class="input" value="' + esc(d.googleClientId || API.getConfig().googleClientId || '') + '" placeholder="xxx.apps.googleusercontent.com" />' +
            '</div>' +
            '<button id="btn-save-backend-cid" class="btn btn-outline btn-sm" style="margin-bottom:14px;">儲存 Google Client ID 至後端</button>' +
            '<hr style="border:none;border-top:1px solid var(--border);margin:14px 0;">' +
            '<div class="form-group">' +
              '<label class="form-label">修改管理員密碼</label>' +
              '<div style="display:flex;gap:8px;flex-wrap:wrap;">' +
                '<input id="pw-old" type="password" class="input" style="flex:1;min-width:120px;" placeholder="舊密碼" />' +
                '<input id="pw-new" type="password" class="input" style="flex:1;min-width:120px;" placeholder="新密碼（至少4字）" />' +
                '<button id="btn-change-pw" class="btn btn-primary btn-sm">更新密碼</button>' +
              '</div>' +
            '</div>' +
          '</div>' +
        '</div>' +
      '</div>'
    );
  }

  function bindAdminTabEvents() {
    const d = state.adminData;

    const btnGotoImport = $('#btn-goto-import');
    if (btnGotoImport) btnGotoImport.onclick = function() { state.adminTab = 'import'; renderAdminView(); };

    const btnGotoBoard = $('#btn-goto-board');
    if (btnGotoBoard) btnGotoBoard.onclick = function() { setMode('board'); };

    const btnExp = $('#btn-export-xlsx') || $('#btn-export-xlsx-2');
    if (btnExp) btnExp.onclick = function() { Excel.exportResultsToWorkbook(root.XLSX, d.positions, d.voters); };
    const btnExp2 = $('#btn-export-xlsx-2');
    if (btnExp2) btnExp2.onclick = function() { Excel.exportResultsToWorkbook(root.XLSX, d.positions, d.voters); };

    const btnStartPos = $('#btn-start-pos');
    if (btnStartPos) {
      btnStartPos.onclick = async function() {
        try {
          const res = await API.adminPost('adminStartPosition', {});
          showToast(res.autoElected ? '僅剩 1 位候選人，已自動當選！' : '已開啟本項幹部投票！');
          await refreshAdminData(false);
        } catch (err) {
          showToast(err.message);
        }
      };
    }

    const btnQuickCands = $('#btn-quick-edit-cands');
    if (btnQuickCands && d.publicState.currentPosition) {
      btnQuickCands.onclick = function() {
        openCandidatePickerModal(d.publicState.currentPosition.id);
      };
    }

    const btnCloseTally = $('#btn-close-tally');
    if (btnCloseTally) {
      btnCloseTally.onclick = function() {
        const pub = d.publicState;
        const msg = pub.turnout.votedCount < pub.turnout.presentCount
          ? '目前還有 ' + (pub.turnout.presentCount - pub.turnout.votedCount) + ' 位出席同學尚未投票，確定要現在截止並開票嗎？'
          : '確定截止本輪投票並立即開票嗎？';
        showConfirmModal('確認截止並開票', msg, '截止開票', 'btn-danger', async function() {
          try {
            const res = await API.adminPost('adminCloseAndTally', {});
            showToast(res.tie ? '出現平手！請開啟同票 PK 重投' : '開票完成！');
            await refreshAdminData(false);
          } catch (err) {
            showToast(err.message);
          }
        });
      };
    }

    const btnRunoff = $('#btn-start-runoff');
    if (btnRunoff) {
      btnRunoff.onclick = async function() {
        try {
          await API.adminPost('adminStartRunoff', {});
          showToast('已開啟同票 PK 重投！');
          await refreshAdminData(false);
        } catch (err) {
          showToast(err.message);
        }
      };
    }

    const btnNextPos = $('#btn-next-pos');
    if (btnNextPos) {
      btnNextPos.onclick = async function() {
        try {
          const res = await API.adminPost('adminNextPosition', {});
          showToast(res.completed ? '全部幹部當選名單已完成！' : '已進入下一項幹部');
          await refreshAdminData(false);
        } catch (err) {
          showToast(err.message);
        }
      };
    }

    // 現場代投按鈕（同時存在於控制頁與名單頁）
    $all('.btn-proxy-vote').forEach(function(btn) {
      btn.onclick = async function() {
        const seat = Number(btn.getAttribute('data-seat'));
        try {
          const res = await API.adminPost('adminIssueProxyToken', { seat: seat });
          // 重要：立即清除後台登入 Token，防止學生切回後台
          API.setAdminToken('');
          state.adminData = null;
          state.proxySession = {
            proxyToken: res.proxyToken,
            voter: res.voter,
            positionId: res.positionId,
            positionName: res.positionName,
            roundNo: res.roundNo,
            candidates: d.publicState.activeCandidates || [],
            selectedCandidate: '',
            completed: false
          };
          enterProxyKioskMode();
        } catch (err) {
          showToast(err.message);
        }
      };
    });

    // Voters Tab events
    $all('[data-vfilter]').forEach(function(btn) {
      btn.onclick = function() {
        state.voterFilter = btn.getAttribute('data-vfilter');
        renderAdminView();
      };
    });
    const searchEl = $('#voter-search');
    if (searchEl) {
      searchEl.oninput = function() {
        state.voterSearch = searchEl.value;
        const q = state.voterSearch.trim().toLowerCase();
        $all('#view-admin tbody tr').forEach(function(tr) {
          const txt = tr.textContent.toLowerCase();
          tr.style.display = (!q || txt.indexOf(q) !== -1) ? '' : 'none';
        });
      };
    }
    const btnAddVoter = $('#btn-add-voter');
    if (btnAddVoter) {
      btnAddVoter.onclick = async function() {
        const seat = Number($('#new-voter-seat').value);
        const name = $('#new-voter-name').value.trim();
        const email = $('#new-voter-email').value.trim();
        if (!seat || !name) { showToast('請輸入座號與姓名'); return; }
        try {
          await API.adminPost('adminAddVoter', { seat: seat, name: name, email: email });
          showToast('已新增同學：' + seat + '號 ' + name);
          await refreshAdminData(false);
        } catch (err) { showToast(err.message); }
      };
    }
    $all('.btn-toggle-absent').forEach(function(btn) {
      btn.onclick = async function() {
        const seat = Number(btn.getAttribute('data-seat'));
        const absent = btn.getAttribute('data-absent') === 'true';
        try {
          await API.adminPost('adminToggleAbsent', { seat: seat, absent: absent });
          showToast(absent ? '已標記為缺席' : '已恢復為出席');
          await refreshAdminData(false);
        } catch (err) { showToast(err.message); }
      };
    });
    $all('.btn-unbind').forEach(function(btn) {
      btn.onclick = function() {
        const seat = Number(btn.getAttribute('data-seat'));
        showConfirmModal('解除 Google 綁定', '確定要解除 ' + seat + ' 號同學目前的 Google 帳號綁定嗎？解除後可讓該生重新綁定正確帳號。', '解除綁定', 'btn-warning', async function() {
          try {
            await API.adminPost('adminUnbindVoter', { seat: seat, clearEmail: false });
            showToast('已解除綁定');
            await refreshAdminData(false);
          } catch (err) { showToast(err.message); }
        });
      };
    });
    $all('.btn-del-voter').forEach(function(btn) {
      btn.onclick = function() {
        const seat = Number(btn.getAttribute('data-seat'));
        showConfirmModal('刪除投票者', '確定要刪除座號 ' + seat + ' 嗎？', '刪除', 'btn-danger', async function() {
          try {
            await API.adminPost('adminDeleteVoter', { seat: seat });
            showToast('已刪除');
            await refreshAdminData(false);
          } catch (err) { showToast(err.message); }
        });
      };
    });

    // Positions & Candidates Tab events
    $all('.btn-sel-pos').forEach(function(btn) {
      btn.onclick = function() {
        state.selectedPosId = btn.getAttribute('data-id');
        renderAdminView();
      };
    });
    const btnAddPos = $('#btn-add-pos');
    if (btnAddPos) {
      btnAddPos.onclick = async function() {
        const name = $('#new-pos-name').value.trim();
        if (!name) { showToast('請輸入幹部名稱'); return; }
        const list = d.positions.concat([{ id: 'pos_' + Date.now(), name: name }]);
        try {
          await API.adminPost('adminUpdatePositions', { positions: list });
          showToast('已新增幹部：' + name);
          await refreshAdminData(false);
        } catch (err) { showToast(err.message); }
      };
    }
    $all('.btn-move-pos').forEach(function(btn) {
      btn.onclick = async function() {
        const idx = Number(btn.getAttribute('data-idx'));
        const dir = Number(btn.getAttribute('data-dir'));
        const copy = d.positions.slice();
        const tmp = copy[idx];
        copy[idx] = copy[idx + dir];
        copy[idx + dir] = tmp;
        try {
          await API.adminPost('adminUpdatePositions', { positions: copy });
          await refreshAdminData(false);
        } catch (err) { showToast(err.message); }
      };
    });
    $all('.btn-del-pos').forEach(function(btn) {
      btn.onclick = function() {
        const id = btn.getAttribute('data-id');
        showConfirmModal('刪除幹部', '確定要刪除此幹部項目嗎？', '刪除', 'btn-danger', async function() {
          const filtered = d.positions.filter(function(p) { return String(p.id) !== String(id); });
          try {
            await API.adminPost('adminUpdatePositions', { positions: filtered });
            if (String(state.selectedPosId) === String(id)) state.selectedPosId = '';
            await refreshAdminData(false);
          } catch (err) { showToast(err.message); }
        });
      };
    });
    const btnPickCands = $('#btn-pick-cands');
    if (btnPickCands) {
      btnPickCands.onclick = function() { openCandidatePickerModal(state.selectedPosId); };
    }
    $all('.btn-del-cand').forEach(function(btn) {
      btn.onclick = async function() {
        const name = btn.getAttribute('data-name');
        const nextList = (d.candidates || [])
          .filter(function(c) { return String(c.positionId) === String(state.selectedPosId) && c.name !== name; });
        try {
          await API.adminPost('adminUpdateCandidates', { positionId: state.selectedPosId, candidates: nextList });
          showToast('已移除候選人：' + name);
          await refreshAdminData(false);
        } catch (err) { showToast(err.message); }
      };
    });

    // Import & Settings Tab events
    bindImportFileInput('#file-voters', 'voters');
    bindImportFileInput('#file-positions', 'positions');
    bindImportFileInput('#file-candidates', 'candidates');

    const btnApplyImport = $('#btn-apply-import');
    if (btnApplyImport) {
      btnApplyImport.onclick = function() {
        showConfirmModal('確認套用匯入名單', '套用新名單會重置目前的投票進度與票箱紀錄，確定繼續嗎？', '確認匯入', 'btn-primary', async function() {
          const draft = state.importDraft;
          const voters = draft.voters || d.voters || [];
          const positions = draft.positions || d.positions || [];
          const candidates = draft.candidates || d.candidates || [];
          const resetBindings = !$('#chk-keep-bindings').checked;
          try {
            await API.adminPost('adminSaveRoster', {
              voters: voters,
              positions: positions,
              candidates: candidates,
              resetBindings: resetBindings
            });
            state.importDraft = { voters: null, votersWarnings: [], positions: null, positionsWarnings: [], candidatesRawRows: null, candidates: null, candidatesWarnings: [] };
            state.selectedPosId = positions[0] ? positions[0].id : '';
            showToast('名單匯入成功！');
            await refreshAdminData(false);
          } catch (err) {
            showToast(err.message);
          }
        });
      };
    }

    const btnResetVotes = $('#btn-reset-votes');
    if (btnResetVotes) {
      btnResetVotes.onclick = function() {
        showConfirmModal('清空選票重新選舉', '確定要清空所有投票紀錄並從第 1 項幹部重頭開始嗎？（名單與 Google 綁定會保留）', '確定重置', 'btn-warning', async function() {
          try {
            await API.adminPost('adminResetElection', { clearBindings: false });
            showToast('已重置投票紀錄');
            await refreshAdminData(false);
          } catch (err) { showToast(err.message); }
        });
      };
    }

    const btnResetAll = $('#btn-reset-all-bindings');
    if (btnResetAll) {
      btnResetAll.onclick = function() {
        showConfirmModal('清空選票與所有綁定', '確定要清空所有票箱並解除全班 Google 帳號綁定嗎？', '全部重置', 'btn-danger', async function() {
          try {
            await API.adminPost('adminResetElection', { clearBindings: true });
            showToast('已全部重置');
            await refreshAdminData(false);
          } catch (err) { showToast(err.message); }
        });
      };
    }

    const btnSaveCid = $('#btn-save-backend-cid');
    if (btnSaveCid) {
      btnSaveCid.onclick = async function() {
        const cid = $('#adm-client-id').value.trim();
        try {
          await API.adminPost('adminSaveSettings', { googleClientId: cid });
          API.saveOverrides({ googleClientId: cid });
          showToast('已儲存 Google Client ID');
          await refreshAdminData(false);
        } catch (err) { showToast(err.message); }
      };
    }

    const btnChgPw = $('#btn-change-pw');
    if (btnChgPw) {
      btnChgPw.onclick = async function() {
        const oldPassword = $('#pw-old').value;
        const newPassword = $('#pw-new').value;
        try {
          await API.adminPost('adminChangePassword', { oldPassword: oldPassword, newPassword: newPassword });
          showToast('管理員密碼已更新！');
          $('#pw-old').value = '';
          $('#pw-new').value = '';
        } catch (err) { showToast(err.message); }
      };
    }
  }

  function bindImportFileInput(selector, kind) {
    const input = $(selector);
    if (!input) return;
    input.onchange = function(e) {
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      if (!root.XLSX) {
        showToast('Excel 解析元件尚未載入，請檢查網路');
        return;
      }
      const reader = new FileReader();
      reader.onload = function(evt) {
        try {
          const wb = root.XLSX.read(evt.target.result, { type: 'array' });
          const ws = wb.Sheets[wb.SheetNames[0]];
          const rows = root.XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
          const d = state.adminData;
          const draft = state.importDraft;

          if (kind === 'voters') {
            const parsed = Excel.parseVotersRows(rows);
            draft.voters = parsed.voters;
            draft.votersWarnings = parsed.warnings;
          } else if (kind === 'positions') {
            const parsed = Excel.parsePositionsRows(rows);
            draft.positions = parsed.positions;
            draft.positionsWarnings = parsed.warnings;
          } else if (kind === 'candidates') {
            draft.candidatesRawRows = rows;
          }

          // 若已有候選人原始列，用最新的 positions 與 voters 重新比對
          if (draft.candidatesRawRows) {
            const curPos = draft.positions || d.positions || [];
            const curVoters = draft.voters || d.voters || [];
            const parsedC = Excel.parseCandidatesRows(draft.candidatesRawRows, curPos, curVoters);
            draft.candidates = parsedC.candidates;
            draft.candidatesWarnings = parsedC.warnings;
          }

          showToast('已讀取 ' + file.name + '，請確認下方預覽並按「確認匯入」');
          renderAdminView();
        } catch (err) {
          showToast('讀取檔案失敗：' + err.message);
        }
      };
      reader.readAsArrayBuffer(file);
    };
  }

  function openCandidatePickerModal(positionId) {
    const d = state.adminData;
    const pos = d.positions.find(function(p) { return String(p.id) === String(positionId); });
    if (!pos) return;
    const existingSet = {};
    (d.candidates || [])
      .filter(function(c) { return String(c.positionId) === String(positionId); })
      .forEach(function(c) { existingSet[c.name] = true; });

    const listHtml = (d.voters || []).map(function(v) {
      const won = d.electedMap[v.name];
      const checked = !!existingSet[v.name];
      return (
        '<label style="display:flex;align-items:center;gap:8px;padding:7px 10px;border:1px solid var(--border);border-radius:8px;cursor:pointer;">' +
          '<input type="checkbox" class="cand-pick-chk" value="' + esc(v.name) + '" data-seat="' + v.seat + '" ' + (checked ? 'checked' : '') + ' />' +
          '<span style="flex:1;"><b>' + v.seat + '號 ' + esc(v.name) + '</b></span>' +
          (won ? '<span class="badge badge-success">已當選' + esc(won) + '</span>' : '') +
        '</label>'
      );
    }).join('');

    showModal(
      '<h3 style="margin-top:0;">勾選「' + esc(pos.name) + '」候選人</h3>' +
      '<div style="display:grid;grid-template-columns:repeat(auto-fill,minmax(200px,1fr));gap:8px;max-height:55vh;overflow-y:auto;">' + listHtml + '</div>' +
      '<div style="display:flex;gap:10px;justify-content:flex-end;margin-top:16px;">' +
        '<button id="mdl-cancel" class="btn btn-outline">取消</button>' +
        '<button id="mdl-save-cands" class="btn btn-primary">儲存候選人</button>' +
      '</div>'
    );
    $('#mdl-cancel').onclick = closeModal;
    $('#mdl-save-cands').onclick = async function() {
      const selected = $all('.cand-pick-chk:checked').map(function(chk) {
        return { name: chk.value, seat: Number(chk.getAttribute('data-seat')) };
      });
      closeModal();
      try {
        await API.adminPost('adminUpdateCandidates', { positionId: positionId, candidates: selected });
        showToast('已更新「' + pos.name + '」候選人');
        await refreshAdminData(false);
      } catch (err) { showToast(err.message); }
    };
  }

  // ==========================================
  // Kiosk On-Site Assisted Voting (Proxy Mode)
  // ==========================================

  function enterProxyKioskMode() {
    $('#topbar').classList.add('hidden');
    $('#main-container').classList.add('hidden');
    $('#view-proxy').classList.remove('hidden');
    renderProxyView();
  }

  function exitProxyKioskMode() {
    state.proxySession = null;
    $('#view-proxy').classList.add('hidden');
    $('#topbar').classList.remove('hidden');
    $('#main-container').classList.remove('hidden');
    refreshAdminData(false);
  }

  function promptAdminReturnFromProxy() {
    showModal(
      '<h3 style="margin-top:0;">🔐 老師驗證返回後台</h3>' +
      '<p class="muted">為保護投票隱私與後台安全，請老師輸入管理員密碼以返回管理介面。</p>' +
      '<div class="form-group">' +
        '<input id="proxy-adm-pw" type="password" class="input" placeholder="請輸入管理員密碼" autofocus />' +
      '</div>' +
      '<div style="display:flex;gap:10px;justify-content:flex-end;">' +
        '<button id="mdl-cancel" class="btn btn-outline">取消</button>' +
        '<button id="mdl-unlock" class="btn btn-primary">確認返回後台</button>' +
      '</div>'
    );
    $('#mdl-cancel').onclick = closeModal;
    const doUnlock = async function() {
      const pw = $('#proxy-adm-pw').value;
      try {
        const res = await API.apiPost('adminLogin', { password: pw });
        API.setAdminToken(res.adminToken);
        closeModal();
        exitProxyKioskMode();
      } catch (err) {
        showToast(err.message);
      }
    };
    $('#mdl-unlock').onclick = doUnlock;
    $('#proxy-adm-pw').onkeydown = function(e) { if (e.key === 'Enter') doUnlock(); };
  }

  function renderProxyView() {
    const p = state.proxySession;
    const container = $('#view-proxy');
    if (!p) return;

    if (p.completed) {
      container.innerHTML =
        '<div class="proxy-card" style="text-align:center;">' +
          '<div style="font-size:3rem;">✅</div>' +
          '<h2 style="color:var(--success);margin:10px 0;">已完成投票！</h2>' +
          '<p style="font-size:1.1rem;"><b>' + esc(p.voter.seat + '號 ' + p.voter.name) + '</b> 的無記名選票已投入票箱。</p>' +
          '<div class="alert alert-info">請將 iPad 交還給老師，勿離開此頁面。</div>' +
          '<button id="btn-proxy-return-admin" class="btn btn-primary btn-lg" style="margin-top:12px;">🔐 老師輸入密碼返回後台</button>' +
        '</div>';
      $('#btn-proxy-return-admin').onclick = promptAdminReturnFromProxy;
      return;
    }

    const candHtml = (p.candidates || []).map(function(c) {
      const isSel = p.selectedCandidate === c.name;
      return (
        '<div class="candidate-card ' + (isSel ? 'selected' : '') + '" data-cand="' + esc(c.name) + '">' +
          '<div class="candidate-radio"></div>' +
          '<div>' +
            (c.seat ? '<div class="candidate-seat">' + c.seat + ' 號</div>' : '') +
            '<div class="candidate-name">' + esc(c.name) + '</div>' +
          '</div>' +
        '</div>'
      );
    }).join('');

    container.innerHTML =
      '<div class="proxy-card">' +
        '<div style="display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:10px;">' +
          '<span class="badge badge-warning">🤝 現場協助投票模式</span>' +
          '<button id="btn-proxy-cancel" class="btn btn-sm btn-outline">返回後台（需密碼）</button>' +
        '</div>' +
        '<h2 style="margin:6px 0;">' + esc(p.positionName) + (p.roundNo > 1 ? '（第 ' + p.roundNo + ' 輪 PK）' : '') + '</h2>' +
        '<div class="alert alert-info">請 <b>' + esc(p.voter.seat + '號 ' + p.voter.name) + '</b> 同學親自點選您想投給的候選人，送出後畫面會自動隱藏選項。</div>' +
        '<div class="candidate-grid">' + candHtml + '</div>' +
        '<button id="btn-proxy-submit" class="btn btn-primary btn-lg" ' + (p.selectedCandidate ? '' : 'disabled') + '>' +
          (p.selectedCandidate ? '確認投給「' + esc(p.selectedCandidate) + '」（無記名送出）' : '請先點選一位候選人') +
        '</button>' +
      '</div>';

    $all('#view-proxy .candidate-card').forEach(function(card) {
      card.onclick = function() {
        p.selectedCandidate = card.getAttribute('data-cand');
        renderProxyView();
      };
    });

    $('#btn-proxy-cancel').onclick = promptAdminReturnFromProxy;
    $('#btn-proxy-submit').onclick = async function() {
      if (!p.selectedCandidate) return;
      const choice = p.selectedCandidate;
      const btn = $('#btn-proxy-submit');
      btn.disabled = true;
      btn.textContent = '送出選票中…';
      try {
        await API.apiPost('proxyVote', {
          proxyToken: p.proxyToken,
          seat: p.voter.seat,
          positionId: p.positionId,
          roundNo: p.roundNo,
          candidateName: choice
        });
        p.selectedCandidate = '';
        p.proxyToken = '';
        p.completed = true;
        renderProxyView();
      } catch (err) {
        showToast(err.message);
        renderProxyView();
      }
    };
  }

  // ==========================================
  // Connection Settings Modal
  // ==========================================

  function openSettingsModal() {
    const cfg = API.getConfig();
    showModal(
      '<h3 style="margin-top:0;">⚙️ 系統連線設定</h3>' +
      '<p class="muted">若已在 GitHub 的 <code>config.js</code> 填好以下資訊，所有同學開啟連結即自動套用；此處也可單機測試或產生設定檔。</p>' +
      '<div class="form-group">' +
        '<label class="form-label">GAS 網頁應用程式網址（/exec 結尾）</label>' +
        '<input id="cfg-gas-url" class="input" value="' + esc(cfg.gasUrl) + '" placeholder="https://script.google.com/macros/s/xxx/exec" />' +
      '</div>' +
      '<div class="form-group">' +
        '<label class="form-label">Google OAuth 用戶端 ID（GOOGLE_CLIENT_ID）</label>' +
        '<input id="cfg-google-cid" class="input" value="' + esc(cfg.googleClientId) + '" placeholder="xxx.apps.googleusercontent.com" />' +
      '</div>' +
      '<div class="form-group">' +
        '<label class="form-label">系統標題</label>' +
        '<input id="cfg-title" class="input" value="' + esc(cfg.classTitle) + '" />' +
      '</div>' +
      '<div id="cfg-test-msg" class="muted" style="margin-bottom:12px;"></div>' +
      '<div style="display:flex;gap:8px;flex-wrap:wrap;justify-content:flex-end;">' +
        '<button id="cfg-download" class="btn btn-outline btn-sm">下載 config.js</button>' +
        '<button id="mdl-cancel" class="btn btn-outline">關閉</button>' +
        '<button id="cfg-save" class="btn btn-primary">儲存並測試連線</button>' +
      '</div>'
    );

    $('#mdl-cancel').onclick = closeModal;
    $('#cfg-download').onclick = function() {
      const gasUrl = $('#cfg-gas-url').value.trim();
      const cid = $('#cfg-google-cid').value.trim();
      const title = $('#cfg-title').value.trim() || '班級幹部即時投開票系統';
      const content =
        'window.ELECTION_CONFIG = {\n' +
        '  GAS_WEBAPP_URL: ' + JSON.stringify(gasUrl) + ',\n' +
        '  GOOGLE_CLIENT_ID: ' + JSON.stringify(cid) + ',\n' +
        '  CLASS_TITLE: ' + JSON.stringify(title) + '\n' +
        '};\n';
      const blob = new Blob([content], { type: 'application/javascript;charset=utf-8' });
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = 'config.js';
      a.click();
    };
    $('#cfg-save').onclick = async function() {
      const gasUrl = $('#cfg-gas-url').value.trim();
      const googleClientId = $('#cfg-google-cid').value.trim();
      const classTitle = $('#cfg-title').value.trim() || '班級幹部即時投開票系統';
      API.saveOverrides({ gasUrl: gasUrl, googleClientId: googleClientId, classTitle: classTitle });
      $('#cfg-test-msg').textContent = '正在測試 GAS 連線…';
      try {
        await API.apiGet('ping');
        $('#cfg-test-msg').innerHTML = '<span style="color:var(--success);font-weight:700;">✅ 連線成功！工作表已自動初始化。</span>';
        await refreshPublicState(true);
      } catch (err) {
        $('#cfg-test-msg').innerHTML = '<span style="color:var(--danger);font-weight:700;">❌ 連線失敗：' + esc(err.message) + '</span>';
      }
    };
  }

  // ==========================================
  // Init
  // ==========================================

  function init() {
    $all('.nav-pill[data-mode]').forEach(function(btn) {
      btn.onclick = function() { setMode(btn.getAttribute('data-mode')); };
    });
    $('#btn-open-settings').onclick = openSettingsModal;

    const cachedTok = API.getGoogleToken();
    if (isTokenFresh(cachedTok)) {
      const p = decodeJwtPayload(cachedTok);
      if (p) state.googleUser = { email: p.email, name: p.name };
    } else {
      API.setGoogleToken('');
    }

    // 支援網址參數 ?mode=admin 或 ?mode=board（僅管理網址顯示老師後台與連線設定按鈕）
    const params = new URLSearchParams(location.search);
    const initialMode = params.get('mode');
    state.isAdminEntry = (initialMode === 'admin' || params.get('admin') === '1' || !!API.getAdminToken());
    $('#btn-nav-admin').classList.toggle('hidden', !state.isAdminEntry);
    $('#btn-open-settings').classList.toggle('hidden', !state.isAdminEntry);

    if (initialMode === 'board' || initialMode === 'student' || (initialMode === 'admin' && state.isAdminEntry)) {
      state.mode = initialMode;
    } else {
      state.mode = 'student';
    }

    setMode(state.mode);
    refreshPublicState(true);
    startPolling();
  }

  document.addEventListener('DOMContentLoaded', init);
})(window);
