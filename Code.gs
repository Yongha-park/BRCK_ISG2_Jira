// ============================================================================
// Code.gs — 전체 (기존 + 신규 함수 통합본)
// 신규: Sprints, IssueLinks, Worklogs, bulkUpdateIssueStatus, @멘션 이메일
// ============================================================================

// ─── 시스템 필수 ───────────────────────────────────────────────────────────
function doGet(e) {
  return HtmlService.createTemplateFromFile('index').evaluate()
    .setTitle('BRCK ISG2 이슈 트래킹 시스템')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
function setupAuth() {
  DriveApp.getRootFolder();
  SpreadsheetApp.getActiveSpreadsheet();
  Logger.log('권한 승인 완료!');
}

// ─── 공통 보안/유틸 ──────────────────────────────────────────────────────────
function makeId(prefix) {
  return prefix + '-' + Utilities.getUuid();
}
function _toHex(bytes) {
  return bytes.map(function(b) {
    const v = (b < 0) ? b + 256 : b;
    return ('0' + v.toString(16)).slice(-2);
  }).join('');
}
function hashPassword(raw) {
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(raw), Utilities.Charset.UTF_8);
  return 'sha256$' + _toHex(digest);
}
function verifyPassword(raw, stored) {
  if (!stored) return false;
  const candidate = String(raw || '');
  const saved = String(stored);
  if (saved.indexOf('sha256$') === 0) return hashPassword(candidate) === saved;
  // 레거시 호환(마이그레이션 전)
  return saved === candidate || saved === "'" + candidate;
}
function requireRole(payload, roles) {
  const role = payload && payload.actorRole ? String(payload.actorRole) : '';
  if (!role || roles.indexOf(role) === -1) {
    return { ok: false, error: { success: false, msg: '권한이 없습니다.' } };
  }
  return { ok: true };
}
function requireSelfOrRole(payload, roles) {
  const roleCheck = requireRole(payload, roles);
  if (roleCheck.ok) return roleCheck;
  const actorEmail = payload && payload.actorEmail ? String(payload.actorEmail) : '';
  const targetEmail = payload && payload.email ? String(payload.email) : '';
  if (actorEmail && targetEmail && actorEmail === targetEmail) return { ok: true };
  return roleCheck;
}
function getOrCreateAppFolder(folderName) {
  const root = DriveApp.getRootFolder();
  const folders = root.getFoldersByName(folderName);
  if (folders.hasNext()) return folders.next();
  return root.createFolder(folderName);
}
function validateAndBuildBlob(payload) {
  const allowed = {
    'application/pdf': true,
    'image/png': true,
    'image/jpeg': true,
    'image/jpg': true,
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': true,
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document': true,
    'application/vnd.openxmlformats-officedocument.presentationml.presentation': true,
    'text/plain': true
  };
  const maxBytes = 10 * 1024 * 1024; // 10MB
  if (!payload || !payload.base64Data || !payload.mimeType || !payload.fileName) {
    throw new Error('파일 업로드 파라미터가 올바르지 않습니다.');
  }
  if (!allowed[payload.mimeType]) throw new Error('허용되지 않는 파일 형식입니다.');
  const decoded = Utilities.base64Decode(payload.base64Data);
  if (decoded.length > maxBytes) throw new Error('파일 크기 제한(10MB)을 초과했습니다.');
  return Utilities.newBlob(decoded, payload.mimeType, payload.fileName);
}

// ─── 헤더 자동 보장 ──────────────────────────────────────────────────────────
function ensureHeaders(sheetName, requiredHeaders) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet) return;
  const range = sheet.getRange(1, 1, 1, sheet.getLastColumn() || 1);
  let existing = range.getValues()[0].map(h => String(h).trim());
  if (existing.length === 1 && existing[0] === '') existing = [];
  let added = false;
  requiredHeaders.forEach(h => {
    if (!existing.includes(h)) { existing.push(h); added = true; }
  });
  if (added) {
    sheet.getRange(1, 1, 1, existing.length).setValues([existing]);
    SpreadsheetApp.flush();
  }
}

// ─── 시트 자동 생성 + 헤더 보장 ──────────────────────────────────────────────
function autoHealSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const needed = [
    'Milestones','ResourceAllocations','Comments','IssueFiles',
    'ProjectHistory','ProjectFiles','Sprints','IssueLinks','Worklogs'
  ];
  needed.forEach(n => { if (!ss.getSheetByName(n)) ss.insertSheet(n); });

  ensureHeaders('Projects', [
    'project_id','ref_number','client_name','project_name','owner','approver',
    'assignees','status','contract_start','contract_end','actual_start','actual_end',
    'description','progress','created_at','category','project_link',
    'currency','revenue','total_cost','is_incentive','custom_costs'
  ]);
  ensureHeaders('Issues', [
    'issue_id','ref_number','project_id','title','description','type','priority',
    'status','assignees','reporter','due_date','created_at','updated_at',
    'root_cause','resolution','sprint_id','story_points','blocks_issues','blocked_by_issues'
  ]);
  ensureHeaders('Meetings', [
    'meeting_id','project_id','title','meeting_date','attendees',
    'content','writer','created_at','meeting_type','location'
  ]);
  ensureHeaders('Milestones',         ['milestone_id','project_id','title','date','created_at']);
  ensureHeaders('ResourceAllocations',['resource_id','project_id','email','start_date','end_date','allocation_pct','rank']);
  ensureHeaders('Comments',           ['comment_id','issue_id','project_id','writer','content','created_at','mentions']);
  ensureHeaders('IssueFiles',         ['file_id','issue_id','file_name','file_url','uploader_name','uploaded_at']);
  ensureHeaders('ProjectHistory',     ['history_id','project_id','changer_name','change_msg','changed_at']);
  ensureHeaders('ProjectFiles',       ['file_id','project_id','file_name','file_url','uploader_name','uploaded_at']);
  ensureHeaders('Sprints', [
    'sprint_id','project_id','name','goal','status',
    'start_date','end_date','actual_start','actual_end','created_by','created_at'
  ]);
  ensureHeaders('IssueLinks',  ['link_id','issue_id','link_type','target_id','created_at']);
  ensureHeaders('Worklogs',    ['worklog_id','issue_id','project_id','worker','minutes','note','logged_at','created_at']);
}

// ─── 시트 데이터 읽기 ─────────────────────────────────────────────────────────
function getSheetData(sheetName) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  const headers = data[0].map(h => String(h).trim());
  return data.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => {
      let val = row[i];
      if (val !== null && typeof val === 'object') {
        val = (typeof val.getTime === 'function') ? val.toISOString() : String(val);
      }
      if (typeof val === 'string') val = val.trim();
      if (h) obj[h] = val;
    });
    return obj;
  });
}

// ─── 전체 대시보드 데이터 (신규 시트 포함) ───────────────────────────────────
function getAllDashboardData(role) {
  autoHealSheets();
  return {
    projects:       getSheetData('Projects'),
    issues:         getSheetData('Issues'),
    meetings:       getSheetData('Meetings'),
    projectHistory: getSheetData('ProjectHistory'),
    projectFiles:   getSheetData('ProjectFiles'),
    milestones:     getSheetData('Milestones'),
    users:          getSheetData('Users'),
    unitCosts:      getSheetData('UnitCosts'),
    sales:          getSheetData('Sales'),
    salesTargets:   getSheetData('SalesTargets'),
    resources:      getSheetData('ResourceAllocations'),
    comments:       getSheetData('Comments'),
    issueFiles:     getSheetData('IssueFiles'),
    sprints:        getSheetData('Sprints'),
    issueLinks:     getSheetData('IssueLinks'),
    worklogs:       getSheetData('Worklogs')
  };
}

// ─── 유저 ────────────────────────────────────────────────────────────────────
function loginUser(payload) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  if (!sheet) return { success: false, msg: 'Users 시트가 없습니다.' };
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const pwIdx = headers.indexOf('password');
  for (let i = 1; i < data.length; i++) {
    if (data[i][headers.indexOf('email')] === payload.email) {
      const pw = String(data[i][pwIdx] || '');
      if (verifyPassword(payload.password, pw)) {
        // 레거시 비밀번호 포맷 자동 마이그레이션
        if (pw.indexOf('sha256$') !== 0 && pwIdx !== -1) {
          sheet.getRange(i + 1, pwIdx + 1).setValue(hashPassword(payload.password));
        }
        return { success: true, user: {
          email: data[i][headers.indexOf('email')],
          name:  data[i][headers.indexOf('name')],
          role:  data[i][headers.indexOf('role')] || 'Pending'
        }};
      }
      return { success: false, msg: '비밀번호가 일치하지 않습니다.' };
    }
  }
  return { success: false, msg: '등록되지 않은 아이디입니다.' };
}
function saveUser(payload) {
  const auth = requireRole(payload, ['Admin']);
  if (!auth.ok) return auth.error;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  const data  = sheet.getDataRange().getValues();
  const headers = data[0];
  for (let i = 1; i < data.length; i++) {
    if (data[i][headers.indexOf('email')] === payload.email) {
      const row = [...data[i]];
      if (payload.company_email) row[headers.indexOf('company_email')] = payload.company_email;
      if (payload.name)          row[headers.indexOf('name')]          = payload.name;
      if (payload.position)      row[headers.indexOf('position')]      = payload.position;
      if (payload.role)          row[headers.indexOf('role')]          = payload.role;
      if (payload.password)      row[headers.indexOf('password')]      = hashPassword(payload.password);
      sheet.getRange(i + 1, 1, 1, headers.length).setValues([row]);
      return { success: true, action: 'updated' };
    }
  }
  const newRow = [];
  headers.forEach(h => {
    if      (h === 'email')         newRow.push(payload.email);
    else if (h === 'company_email') newRow.push(payload.company_email || payload.email);
    else if (h === 'name')          newRow.push(payload.name     || '');
    else if (h === 'position')      newRow.push(payload.position || '');
    else if (h === 'role')          newRow.push(payload.role     || 'Pending');
    else if (h === 'password')      newRow.push(payload.password ? hashPassword(payload.password) : '');
    else if (h === 'created_at')    newRow.push(new Date());
    else                            newRow.push('');
  });
  sheet.appendRow(newRow);
  return { success: true, action: 'inserted' };
}
function deleteUser(payload) {
  const auth = requireRole(payload, ['Admin']);
  if (!auth.ok) return auth.error;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  const data  = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === payload.email) { sheet.deleteRow(i + 1); SpreadsheetApp.flush(); return { success: true }; }
  }
  return { success: false, msg: '대상 사용자를 찾을 수 없습니다.' };
}
function updateProfile(payload) {
  const auth = requireSelfOrRole(payload, ['Admin']);
  if (!auth.ok) return auth.error;
  const local = Object.assign({}, payload);
  // 자기 프로필 수정 시 역할 변경은 관리자만 허용
  if (!(payload && payload.actorRole === 'Admin')) delete local.role;
  return saveUser(Object.assign(local, { actorRole: 'Admin' }));
}

// ─── 프로젝트 ────────────────────────────────────────────────────────────────
function createProject(payload) {
  const auth = requireRole(payload, ['Admin', 'PM']);
  if (!auth.ok) return auth.error;
  autoHealSheets();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Projects');
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
  const projectId = makeId('PRJ');
  const row = new Array(headers.length).fill('');
  headers.forEach((h, i) => {
    const map = {
      project_id: projectId, ref_number: payload.ref_number, client_name: payload.client_name,
      project_name: payload.project_name, owner: payload.owner, approver: payload.approver,
      assignees: payload.assignees, status: payload.status,
      contract_start: payload.contract_start, contract_end: payload.contract_end,
      actual_start: payload.actual_start, actual_end: payload.actual_end,
      description: payload.description, progress: 0,
      created_at: payload.created_at || new Date(),
      category: payload.category, project_link: payload.project_link
    };
    if (map[h] !== undefined) row[i] = map[h];
  });
  sheet.appendRow(row);
  SpreadsheetApp.flush();
  _addHistory(projectId, payload.uploaderName,
    '📢 [프로젝트 배정] \'' + payload.project_name + '\'\n(PM: ' + payload.owner + ', 담당: ' + (payload.assignees || '없음') + ')');
  return { success: true, projectId: projectId };
}
function updateProjectInfo(payload) {
  const auth = requireRole(payload, ['Admin', 'PM']);
  if (!auth.ok) return auth.error;
  autoHealSheets();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Projects');
  const data  = sheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim());
  for (let i = 1; i < data.length; i++) {
    if (data[i][headers.indexOf('project_id')] === payload.projectId) {
      const row = [...data[i]];
      const fields = [
        'status','owner','approver','assignees','contract_start','contract_end',
        'actual_start','actual_end','progress','category','project_link',
        'currency','revenue','total_cost','is_incentive','custom_costs'
      ];
      fields.forEach(f => { if (payload[f] !== undefined) row[headers.indexOf(f)] = payload[f]; });
      sheet.getRange(i + 1, 1, 1, row.length).setValues([row]);
      SpreadsheetApp.flush();
      return { success: true };
    }
  }
  return { success: false, msg: '대상 프로젝트를 찾을 수 없습니다.' };
}
function deleteProject(payload) {
  const auth = requireRole(payload, ['Admin']);
  if (!auth.ok) return auth.error;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Projects');
  const data  = sheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim());
  for (let i = 1; i < data.length; i++) {
    if (data[i][headers.indexOf('project_id')] === payload.projectId) {
      sheet.deleteRow(i + 1); SpreadsheetApp.flush(); return { success: true };
    }
  }
  return { success: false, msg: '대상 프로젝트를 찾을 수 없습니다.' };
}
function uploadProjectFile(payload) {
  try {
    const auth = requireRole(payload, ['Admin', 'PM']);
    if (!auth.ok) return auth.error;
    autoHealSheets();
    const folder = getOrCreateAppFolder('ISG2_ProjectFiles');
    const blob   = validateAndBuildBlob(payload);
    const file   = folder.createFile(blob);
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName('ProjectFiles')
      .appendRow([makeId('PFILE'), payload.projectId, payload.fileName, file.getUrl(), payload.uploaderName, new Date()]);
    _addHistory(payload.projectId, payload.uploaderName, '📎 [산출물/계약서 첨부] ' + payload.fileName);
    SpreadsheetApp.flush();
    return { success: true, fileUrl: file.getUrl() };
  } catch(e) { return { success: false, msg: e.toString() }; }
}
function createMilestone(payload) {
  const auth = requireRole(payload, ['Admin', 'PM']);
  if (!auth.ok) return auth.error;
  autoHealSheets();
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Milestones')
    .appendRow([makeId('MILE'), payload.project_id, payload.title, payload.date, new Date()]);
  SpreadsheetApp.flush();
  return { success: true };
}
function deleteMilestone(payload) {
  const auth = requireRole(payload, ['Admin', 'PM']);
  if (!auth.ok) return auth.error;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Milestones');
  const data  = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === payload.milestone_id) {
      sheet.deleteRow(i + 1);
      SpreadsheetApp.flush();
      return { success: true };
    }
  }
  return { success: false, msg: '대상 마일스톤을 찾을 수 없습니다.' };
}

// ─── 이슈 ────────────────────────────────────────────────────────────────────
function createIssue(payload) {
  const auth = requireRole(payload, ['Admin', 'PM', 'Member']);
  if (!auth.ok) return auth.error;
  autoHealSheets();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Issues');
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
  const issueId = makeId('ISS');
  const row = new Array(headers.length).fill('');
  headers.forEach((h, i) => {
    const map = {
      issue_id: issueId, ref_number: payload.ref_number, project_id: payload.project_id,
      title: payload.title, description: payload.description, type: payload.type,
      priority: payload.priority, status: payload.status, assignees: payload.assignees,
      reporter: payload.reporter, due_date: payload.due_date,
      created_at: payload.created_at || new Date(), updated_at: new Date(),
      root_cause: payload.root_cause || '', resolution: payload.resolution || '',
      sprint_id: payload.sprint_id || '', story_points: payload.story_points || 0,
      blocks_issues: '', blocked_by_issues: ''
    };
    if (map[h] !== undefined) row[i] = map[h];
  });
  sheet.appendRow(row);
  SpreadsheetApp.flush();
  _addHistory(payload.project_id, payload.reporter,
    '🎯 [신규 이슈] \'' + payload.title + '\' (담당: ' + (payload.assignees || '미지정') + ')');
  return { success: true, issueId: issueId };
}
function updateIssue(payload) {
  const auth = requireRole(payload, ['Admin', 'PM', 'Member']);
  if (!auth.ok) return auth.error;
  autoHealSheets();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Issues');
  const data  = sheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim());
  let oldStatus = '', oldProjectId = '', issueTitle = '';
  for (let i = 1; i < data.length; i++) {
    if (data[i][headers.indexOf('issue_id')] === payload.issueId) {
      oldStatus    = data[i][headers.indexOf('status')];
      oldProjectId = data[i][headers.indexOf('project_id')];
      issueTitle   = payload.title || data[i][headers.indexOf('title')];
      const row    = [...data[i]];
      const fields = [
        'project_id','title','status','assignees','due_date','type','priority',
        'description','root_cause','resolution','sprint_id','story_points'
      ];
      fields.forEach(f => { if (payload[f] !== undefined) row[headers.indexOf(f)] = payload[f]; });
      row[headers.indexOf('updated_at')] = new Date();
      sheet.getRange(i + 1, 1, 1, row.length).setValues([row]);
      SpreadsheetApp.flush();
      const targetProject = payload.project_id || oldProjectId;
      if (targetProject && payload.changerName) {
        let msg = '✏️ [이슈 수정] \'' + issueTitle + '\'';
        if (oldProjectId && payload.project_id && oldProjectId !== payload.project_id) {
          msg = '🔄 [이슈 이동] \'' + issueTitle + '\' 재배정';
        } else if (oldStatus && payload.status && oldStatus !== payload.status) {
          msg = '🔄 [상태 변경] \'' + issueTitle + '\' : ' + oldStatus + ' → ' + payload.status;
        }
        _addHistory(targetProject, payload.changerName, msg);
      }
      return { success: true };
    }
  }
  return { success: false, msg: '대상 이슈를 찾을 수 없습니다.' };
}
function updateIssueStatus(payload) {
  return updateIssue({
    issueId: payload.issueId,
    status: payload.newStatus,
    changerName: payload.changerName,
    actorRole: payload.actorRole
  });
}
function deleteIssue(payload) {
  const auth = requireRole(payload, ['Admin', 'PM']);
  if (!auth.ok) return auth.error;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Issues');
  const data  = sheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim());
  for (let i = 1; i < data.length; i++) {
    if (data[i][headers.indexOf('issue_id')] === payload.issueId) {
      sheet.deleteRow(i + 1); SpreadsheetApp.flush(); return { success: true };
    }
  }
  return { success: false, msg: '대상 이슈를 찾을 수 없습니다.' };
}

// ─── 이슈 일괄 상태 변경 ─────────────────────────────────────────────────────
function bulkUpdateIssueStatus(payload) {
  const auth = requireRole(payload, ['Admin', 'PM']);
  if (!auth.ok) return auth.error;
  // payload: { issueIds: [...], newStatus: '...', changerName: '...' }
  if (!payload.issueIds || !payload.issueIds.length) return { success: false, msg: '대상 이슈 없음' };
  autoHealSheets();
  const sheet   = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Issues');
  const data    = sheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim());
  const idIdx     = headers.indexOf('issue_id');
  const statusIdx = headers.indexOf('status');
  const updIdx    = headers.indexOf('updated_at');
  const idSet     = new Set(payload.issueIds);
  const updated   = [];
  const issueSnapshotById = {};

  for (let i = 1; i < data.length; i++) {
    if (idSet.has(data[i][idIdx])) {
      issueSnapshotById[data[i][idIdx]] = {
        project_id: data[i][headers.indexOf('project_id')],
        title: data[i][headers.indexOf('title')]
      };
      sheet.getRange(i + 1, statusIdx + 1).setValue(payload.newStatus);
      if (updIdx !== -1) sheet.getRange(i + 1, updIdx + 1).setValue(new Date());
      updated.push(data[i][idIdx]);
    }
  }
  SpreadsheetApp.flush();

  // 히스토리 기록 (프로젝트별 묶음)
  const projCache = {};
  updated.forEach(id => {
    const iss = issueSnapshotById[id];
    if (iss && iss.project_id) {
      if (!projCache[iss.project_id]) projCache[iss.project_id] = [];
      projCache[iss.project_id].push(iss.title);
    }
  });
  Object.keys(projCache).forEach(pid => {
    _addHistory(pid, payload.changerName,
      '📋 [일괄 상태 변경] ' + projCache[pid].length + '건 → ' + payload.newStatus);
  });

  return { success: true, updatedCount: updated.length };
}

// ─── 댓글 + @멘션 이메일 알림 ───────────────────────────────────────────────
function addComment(payload) {
  const auth = requireRole(payload, ['Admin', 'PM', 'Member']);
  if (!auth.ok) return auth.error;
  // payload: { issue_id, project_id, writer, content, mentions: [...emails] }
  autoHealSheets();
  const id = makeId('COM');
  const mentionsStr = (payload.mentions || []).join(',');
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Comments')
    .appendRow([id, payload.issue_id, payload.project_id || '', payload.writer, payload.content, new Date(), mentionsStr]);

  const preview = (payload.content || '').length > 30
    ? payload.content.substring(0, 30) + '...'
    : payload.content;
  _addHistory(payload.project_id, payload.writer, '💬 [이슈 댓글] ' + preview);
  SpreadsheetApp.flush();

  // @멘션 이메일 알림
  if (payload.mentions && payload.mentions.length > 0) {
    _sendMentionEmails(payload.mentions, payload.writer, payload.content, payload.issue_id);
  }

  return { success: true, commentId: id };
}

// ─── 파일 ────────────────────────────────────────────────────────────────────
function uploadIssueFile(payload) {
  try {
    const auth = requireRole(payload, ['Admin', 'PM', 'Member']);
    if (!auth.ok) return auth.error;
    autoHealSheets();
    const folder = getOrCreateAppFolder('ISG2_IssueFiles');
    const blob   = validateAndBuildBlob(payload);
    const file   = folder.createFile(blob);
    const id     = makeId('IFILE');
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName('IssueFiles')
      .appendRow([id, payload.issueId, payload.fileName, file.getUrl(), payload.uploaderName, new Date()]);
    _addHistory(payload.projectId, payload.uploaderName, '📎 [이슈 파일 첨부] ' + payload.fileName);
    SpreadsheetApp.flush();
    return { success: true, fileUrl: file.getUrl() };
  } catch(e) { return { success: false, msg: e.toString() }; }
}
function deleteProjectFile(payload) {
  const auth = requireRole(payload, ['Admin', 'PM']);
  if (!auth.ok) return auth.error;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('ProjectFiles');
  const data  = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === payload.file_id) {
      sheet.deleteRow(i + 1);
      SpreadsheetApp.flush();
      return { success: true };
    }
  }
  SpreadsheetApp.flush(); return { success: false, msg: '대상 파일을 찾을 수 없습니다.' };
}
function deleteIssueFile(payload) {
  const auth = requireRole(payload, ['Admin', 'PM', 'Member']);
  if (!auth.ok) return auth.error;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('IssueFiles');
  const data  = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === payload.file_id) {
      sheet.deleteRow(i + 1);
      SpreadsheetApp.flush();
      return { success: true };
    }
  }
  SpreadsheetApp.flush(); return { success: false, msg: '대상 파일을 찾을 수 없습니다.' };
}

// ─── 회의록 ──────────────────────────────────────────────────────────────────
function createMeeting(payload) {
  const auth = requireRole(payload, ['Admin', 'PM', 'Member']);
  if (!auth.ok) return auth.error;
  autoHealSheets();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Meetings');
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
  const meetingId = makeId('MTG');
  const row = new Array(headers.length).fill('');
  headers.forEach((h, i) => {
    const map = {
      meeting_id: meetingId, project_id: payload.project_id, title: payload.title,
      meeting_date: payload.meeting_date, attendees: payload.attendees, content: payload.content,
      writer: payload.writer, created_at: new Date(), meeting_type: payload.meeting_type,
      location: payload.location
    };
    if (map[h] !== undefined) row[i] = map[h];
  });
  sheet.appendRow(row); SpreadsheetApp.flush();
  return { success: true, meetingId: meetingId };
}
function updateMeeting(payload) {
  const auth = requireRole(payload, ['Admin', 'PM', 'Member']);
  if (!auth.ok) return auth.error;
  autoHealSheets();
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Meetings');
  const data  = sheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim());
  for (let i = 1; i < data.length; i++) {
    if (data[i][headers.indexOf('meeting_id')] === payload.meeting_id) {
      const row = [...data[i]];
      ['project_id','title','meeting_date','attendees','content','meeting_type','location'].forEach(f => {
        if (payload[f] !== undefined) row[headers.indexOf(f)] = payload[f];
      });
      sheet.getRange(i + 1, 1, 1, row.length).setValues([row]);
      SpreadsheetApp.flush();
      return { success: true };
    }
  }
  return { success: false, msg: '대상 회의록을 찾을 수 없습니다.' };
}
function deleteMeeting(payload) {
  const auth = requireRole(payload, ['Admin', 'PM']);
  if (!auth.ok) return auth.error;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Meetings');
  const data  = sheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim());
  for (let i = 1; i < data.length; i++) {
    if (data[i][headers.indexOf('meeting_id')] === payload.meeting_id) {
      sheet.deleteRow(i + 1); SpreadsheetApp.flush(); return { success: true };
    }
  }
  return { success: false, msg: '대상 회의록을 찾을 수 없습니다.' };
}

// ─── 단가표 / 리소스 ─────────────────────────────────────────────────────────
function saveUnitCost(payload) {
  const auth = requireRole(payload, ['Admin', 'PM']);
  if (!auth.ok) return auth.error;
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName('UnitCosts')
    .appendRow([makeId('COST'), payload.project_id, payload.grade, payload.monthly_cost]);
  SpreadsheetApp.flush(); return { success: true };
}
function deleteUnitCost(payload) {
  const auth = requireRole(payload, ['Admin', 'PM']);
  if (!auth.ok) return auth.error;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('UnitCosts');
  const data  = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === payload.cost_id) {
      sheet.deleteRow(i + 1);
      SpreadsheetApp.flush();
      return { success: true };
    }
  }
  SpreadsheetApp.flush(); return { success: false, msg: '대상 단가를 찾을 수 없습니다.' };
}
function batchUpdateProjectAllocations(payload) {
  const auth = requireRole(payload, ['Admin', 'PM']);
  if (!auth.ok) return auth.error;
  autoHealSheets();
  const sheet   = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('ResourceAllocations');
  const data    = sheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim());
  payload.allocations.forEach(alloc => {
    let found = false;
    for (let i = 1; i < data.length; i++) {
      if (data[i][headers.indexOf('project_id')] === payload.projectId &&
          data[i][headers.indexOf('email')]      === alloc.email) {
        const row = [...data[i]];
        row[headers.indexOf('start_date')]    = alloc.start_date;
        row[headers.indexOf('end_date')]      = alloc.end_date;
        row[headers.indexOf('allocation_pct')]= alloc.pct;
        if (headers.includes('rank')) row[headers.indexOf('rank')] = alloc.rank || 'S';
        sheet.getRange(i + 1, 1, 1, row.length).setValues([row]);
        found = true; break;
      }
    }
    if (!found) {
      const newRow = new Array(headers.length).fill('');
      headers.forEach((h, idx) => {
        const map = {
          resource_id:    makeId('RES'),
          project_id:     payload.projectId,
          email:          alloc.email,
          start_date:     alloc.start_date,
          end_date:       alloc.end_date,
          allocation_pct: alloc.pct,
          rank:           alloc.rank || 'S'
        };
        if (map[h] !== undefined) newRow[idx] = map[h];
      });
      sheet.appendRow(newRow);
    }
  });
  SpreadsheetApp.flush(); return { success: true };
}

// ============================================================================
// ★ 신규 함수 ★
// ============================================================================

// ─── 스프린트 ────────────────────────────────────────────────────────────────
/**
 * 스프린트 생성
 * payload: { project_id, name, goal, start_date, end_date, status, created_by }
 * returns: { success, sprintId }
 */
function createSprint(payload) {
  const auth = requireRole(payload, ['Admin', 'PM']);
  if (!auth.ok) return auth.error;
  autoHealSheets();
  const sheet   = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Sprints');
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h).trim());
  const sprintId = makeId('SP');
  const row      = new Array(headers.length).fill('');
  headers.forEach((h, i) => {
    const map = {
      sprint_id:  sprintId,
      project_id: payload.project_id,
      name:       payload.name,
      goal:       payload.goal       || '',
      status:     payload.status     || 'Planned',
      start_date: payload.start_date || '',
      end_date:   payload.end_date   || '',
      actual_start: '',
      actual_end:   '',
      created_by: payload.created_by || '',
      created_at: new Date()
    };
    if (map[h] !== undefined) row[i] = map[h];
  });
  sheet.appendRow(row);
  SpreadsheetApp.flush();
  _addHistory(payload.project_id, payload.created_by,
    '🏃 [스프린트 생성] \'' + payload.name + '\' (' + payload.start_date + ' ~ ' + payload.end_date + ')');
  return { success: true, sprintId: sprintId };
}

/**
 * 스프린트 상태 변경 (시작 / 완료)
 * payload: { sprintId, status, actual_start?, actual_end? }
 */
function updateSprintStatus(payload) {
  const auth = requireRole(payload, ['Admin', 'PM']);
  if (!auth.ok) return auth.error;
  autoHealSheets();
  const sheet   = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Sprints');
  const data    = sheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim());
  for (let i = 1; i < data.length; i++) {
    if (data[i][headers.indexOf('sprint_id')] === payload.sprintId) {
      const row = [...data[i]];
      row[headers.indexOf('status')] = payload.status;
      if (payload.actual_start) row[headers.indexOf('actual_start')] = payload.actual_start;
      if (payload.actual_end)   row[headers.indexOf('actual_end')]   = payload.actual_end;
      sheet.getRange(i + 1, 1, 1, row.length).setValues([row]);
      SpreadsheetApp.flush();

      const projectId  = data[i][headers.indexOf('project_id')];
      const sprintName = data[i][headers.indexOf('name')];
      const actor      = payload.changerName || 'System';
      if (payload.status === 'Active') {
        _addHistory(projectId, actor, '🚀 [스프린트 시작] \'' + sprintName + '\'');
      } else if (payload.status === 'Closed') {
        _addHistory(projectId, actor, '✅ [스프린트 완료] \'' + sprintName + '\'');
      }
      return { success: true };
    }
  }
  return { success: false, msg: '스프린트를 찾을 수 없습니다.' };
}

/**
 * 이슈를 스프린트에 배정
 * payload: { issueId, sprintId }
 */
function assignIssueToSprint(payload) {
  const auth = requireRole(payload, ['Admin', 'PM', 'Member']);
  if (!auth.ok) return auth.error;
  autoHealSheets();
  const sheet   = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Issues');
  const data    = sheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim());
  for (let i = 1; i < data.length; i++) {
    if (data[i][headers.indexOf('issue_id')] === payload.issueId) {
      const row = [...data[i]];
      row[headers.indexOf('sprint_id')]  = payload.sprintId;
      row[headers.indexOf('updated_at')] = new Date();
      sheet.getRange(i + 1, 1, 1, row.length).setValues([row]);
      SpreadsheetApp.flush();

      // 히스토리
      const projectId = data[i][headers.indexOf('project_id')];
      const title     = data[i][headers.indexOf('title')];
      const sprint    = getSheetData('Sprints').find(s => s.sprint_id === payload.sprintId);
      if (projectId) {
        _addHistory(projectId, 'System',
          '📋 [스프린트 배정] \'' + title + '\' → \'' + (sprint ? sprint.name : payload.sprintId) + '\'');
      }
      return { success: true };
    }
  }
  return { success: false, msg: '이슈를 찾을 수 없습니다.' };
}

// ─── 이슈 링크 (Blocks / Blocked-by) ─────────────────────────────────────────
/**
 * 이슈 링크 추가
 * payload: { issueId, linkType: 'blocks'|'blocked_by', targetId }
 */
function addIssueLink(payload) {
  const auth = requireRole(payload, ['Admin', 'PM', 'Member']);
  if (!auth.ok) return auth.error;
  autoHealSheets();
  const linkId = makeId('LNK');

  // IssueLinks 시트에 기록
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName('IssueLinks')
    .appendRow([linkId, payload.issueId, payload.linkType, payload.targetId, new Date()]);

  // Issues 시트의 blocks_issues / blocked_by_issues 컬럼 갱신
  _updateIssueLinkColumns(payload.issueId, payload.linkType, payload.targetId);

  SpreadsheetApp.flush();
  return { success: true, linkId: linkId };
}

function _updateIssueLinkColumns(issueId, linkType, targetId) {
  const sheet   = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Issues');
  const data    = sheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h).trim());
  const colName = (linkType === 'blocks') ? 'blocks_issues' : 'blocked_by_issues';
  const colIdx  = headers.indexOf(colName);
  if (colIdx === -1) return; // 컬럼 없으면 스킵

  for (let i = 1; i < data.length; i++) {
    if (data[i][headers.indexOf('issue_id')] === issueId) {
      const current = String(data[i][colIdx] || '').trim();
      const ids     = current ? current.split(',').map(s => s.trim()) : [];
      if (!ids.includes(targetId)) {
        ids.push(targetId);
        sheet.getRange(i + 1, colIdx + 1).setValue(ids.join(','));
      }
      break;
    }
  }
}

// ─── 워크로그 ────────────────────────────────────────────────────────────────
/**
 * 워크로그 기록
 * payload: { issue_id, project_id, worker, minutes, note, logged_at }
 */
function addWorklog(payload) {
  const auth = requireRole(payload, ['Admin', 'PM', 'Member']);
  if (!auth.ok) return auth.error;
  autoHealSheets();
  const worklogId = makeId('WL');
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Worklogs')
    .appendRow([
      worklogId,
      payload.issue_id,
      payload.project_id  || '',
      payload.worker,
      payload.minutes     || 0,
      payload.note        || '',
      payload.logged_at   || new Date().toISOString().split('T')[0],
      new Date()
    ]);

  // 히스토리
  if (payload.project_id) {
    const h = Math.floor((payload.minutes || 0) / 60);
    const m = (payload.minutes || 0) % 60;
    const timeStr = (h > 0 ? h + 'h ' : '') + m + 'm';
    _addHistory(payload.project_id, payload.worker,
      '⏱️ [워크로그] ' + timeStr + (payload.note ? ' — ' + payload.note : ''));
  }

  SpreadsheetApp.flush();
  return { success: true, worklogId: worklogId };
}

// ============================================================================
// 내부 헬퍼
// ============================================================================

/** ProjectHistory에 한 줄 추가 */
function _addHistory(projectId, changer, msg) {
  if (!projectId) return;
  const histSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('ProjectHistory');
  if (!histSheet) return;
  histSheet.appendRow([makeId('PHIST'), projectId, changer || 'System', msg, new Date()]);
  SpreadsheetApp.flush();
}

/** @멘션 이메일 발송 */
function _sendMentionEmails(emails, sender, content, issueId) {
  if (!emails || emails.length === 0) return;
  const appUrl = ScriptApp.getService().getUrl();
  const subject = '[ISG2 멘션 알림] ' + sender + ' 님이 댓글에서 회원님을 언급했습니다';
  const body    = sender + ' 님이 이슈 댓글에서 회원님을 멘션했습니다.\n\n'
    + '내용: ' + content + '\n\n'
    + '시스템 바로가기: ' + appUrl;
  emails.forEach(email => {
    if (!email || email === '') return;
    try {
      MailApp.sendEmail(email, subject, body);
    } catch(e) {
      Logger.log('멘션 이메일 발송 실패 (' + email + '): ' + e.toString());
    }
  });
}

// ─── D-Day 알림 트리거 (매일 오전 9시 실행) ──────────────────────────────────
/**
 * 실행 방법: GAS 편집기 → 트리거 → createDailyTrigger() 1회 실행
 */
function createDailyTrigger() {
  // 기존 트리거 제거 (중복 방지)
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'sendDueDateAlerts') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sendDueDateAlerts')
    .timeBased().atHour(9).everyDays(1).create();
  Logger.log('D-Day 알림 트리거가 설정되었습니다 (매일 09:00).');
}

/**
 * D-3 / D-Day 이슈 자동 이메일 알림 (트리거에 의해 자동 실행)
 */
function sendDueDateAlerts() {
  autoHealSheets();
  const issues = getSheetData('Issues');
  const users  = getSheetData('Users');
  const today  = new Date();
  today.setHours(0, 0, 0, 0);

  issues.forEach(issue => {
    if (!issue.due_date || issue.status === 'Done' || issue.status === 'Closed') return;
    const dueDate = new Date(issue.due_date);
    dueDate.setHours(0, 0, 0, 0);
    const diff = Math.round((dueDate - today) / 86400000);
    if (diff !== 0 && diff !== 1 && diff !== 3) return; // D-3, D-1, D-Day만 발송

    const assigneeNames = String(issue.assignees || '').split(',').map(s => s.trim()).filter(Boolean);
    const recipients    = [];
    assigneeNames.forEach(name => {
      const u = users.find(x => x.name === name);
      if (u && u.email) recipients.push(u.email);
    });
    if (recipients.length === 0) return;

    const label   = diff === 0 ? 'D-Day' : 'D-' + diff;
    const subject = '[ISG2 마감 알림] [' + label + '] ' + issue.title;
    const body    = '이슈 \'' + issue.title + '\' 의 마감이 ' + (diff === 0 ? '오늘' : diff + '일 후') + '입니다.\n\n'
      + '번호:  ' + (issue.ref_number || '-') + '\n'
      + '상태:  ' + issue.status + '\n'
      + '마감일: ' + issue.due_date + '\n\n'
      + '담당자: ' + issue.assignees + '\n\n'
      + '시스템에서 확인: ' + ScriptApp.getService().getUrl();
    recipients.forEach(email => {
      try { MailApp.sendEmail(email, subject, body); }
      catch(e) { Logger.log('알림 발송 실패 (' + email + '): ' + e.toString()); }
    });
    Logger.log(label + ' 알림 발송: ' + issue.title + ' → ' + recipients.join(', '));
  });
}
