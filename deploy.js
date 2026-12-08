/**
 * 自動部署：定時檢查 GitHub main 分支，有新提交就更新本專案的程式碼與網頁部署。
 *
 * 首次安裝（只需做一次）：
 * 1. 到 https://script.google.com/home/usersettings 開啟「Google Apps Script API」。
 * 2. 把本檔案與 appsscript.json 的新版內容貼到 Apps Script 編輯器並儲存。
 * 3. 在編輯器上方選擇函式 setupAutoDeploy，按「執行」並完成授權。
 *
 * 之後只要 GitHub main 有新提交，最慢約 10 分鐘就會自動上線。
 * 注意：在 Apps Script 網頁編輯器直接修改的內容，會在下一次自動部署時被 GitHub 的版本覆蓋。
 */

const AUTO_DEPLOY_CONFIG = {
  owner: 'af7422-gif',
  repo: 'Ntpc-BCG',
  branch: 'main',
  // GitHub 上要部署的檔案；新增程式檔時要加到這裡。
  files: ['appsscript.json', 'code.js', 'Index.html', 'deploy.js'],
  intervalMinutes: 10
};

const AUTO_DEPLOY_SHA_KEY = 'AUTO_DEPLOY_LAST_SHA';
const AUTO_DEPLOY_ID_KEY = 'AUTO_DEPLOY_DEPLOYMENT_ID';

function setupAutoDeploy() {
  ScriptApp.getProjectTriggers()
    .filter(trigger => trigger.getHandlerFunction() === 'syncFromGitHub')
    .forEach(trigger => ScriptApp.deleteTrigger(trigger));
  ScriptApp.newTrigger('syncFromGitHub')
    .timeBased()
    .everyMinutes(AUTO_DEPLOY_CONFIG.intervalMinutes)
    .create();
  const deploymentId = findWebAppDeploymentId_();
  console.log(`自動部署已啟用，每 ${AUTO_DEPLOY_CONFIG.intervalMinutes} 分鐘檢查一次。網頁部署 ID：${deploymentId}`);
  return syncFromGitHub();
}

function disableAutoDeploy() {
  ScriptApp.getProjectTriggers()
    .filter(trigger => trigger.getHandlerFunction() === 'syncFromGitHub')
    .forEach(trigger => ScriptApp.deleteTrigger(trigger));
  console.log('自動部署已停用。');
}

function syncFromGitHub() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return 'BUSY';
  try {
    const properties = PropertiesService.getScriptProperties();
    const sha = getLatestCommitSha_();
    if (!sha) {
      console.warn('暫時無法取得 GitHub 最新版本，下次再試。');
      return 'SKIPPED';
    }
    if (properties.getProperty(AUTO_DEPLOY_SHA_KEY) === sha) return 'UP_TO_DATE';

    const files = AUTO_DEPLOY_CONFIG.files.map(path => toScriptFile_(path, fetchRawFile_(sha, path)));
    const scriptId = ScriptApp.getScriptId();
    callScriptApi_('put', `projects/${scriptId}/content`, { files });

    const shortSha = sha.slice(0, 7);
    const version = callScriptApi_('post', `projects/${scriptId}/versions`, {
      description: `GitHub ${AUTO_DEPLOY_CONFIG.branch} ${shortSha}`
    });
    const deploymentId = findWebAppDeploymentId_();
    callScriptApi_('put', `projects/${scriptId}/deployments/${deploymentId}`, {
      deploymentConfig: {
        scriptId,
        versionNumber: version.versionNumber,
        manifestFileName: 'appsscript',
        description: `GitHub ${AUTO_DEPLOY_CONFIG.branch} ${shortSha}`
      }
    });

    properties.setProperty(AUTO_DEPLOY_SHA_KEY, sha);
    console.log(`已部署 GitHub ${shortSha}（版本 ${version.versionNumber}）。`);
    return 'DEPLOYED';
  } finally {
    lock.releaseLock();
  }
}

function getLatestCommitSha_() {
  const { owner, repo, branch } = AUTO_DEPLOY_CONFIG;
  const apiResponse = UrlFetchApp.fetch(
    `https://api.github.com/repos/${owner}/${repo}/commits/${encodeURIComponent(branch)}`,
    { muteHttpExceptions: true, headers: { Accept: 'application/vnd.github.sha' } }
  );
  const apiSha = apiResponse.getContentText().trim();
  if (apiResponse.getResponseCode() === 200 && /^[0-9a-f]{40}$/.test(apiSha)) return apiSha;

  // GitHub API 對 Google 共用 IP 常有次數限制，改用 git 協定查詢分支位置。
  const refsResponse = UrlFetchApp.fetch(
    `https://github.com/${owner}/${repo}.git/info/refs?service=git-upload-pack`,
    { muteHttpExceptions: true }
  );
  if (refsResponse.getResponseCode() !== 200) return '';
  const target = ` refs/heads/${branch}`;
  const line = refsResponse.getContentText().split('\n').find(text => text.endsWith(target));
  const match = line && line.slice(0, -target.length).match(/([0-9a-f]{40})$/);
  return match ? match[1] : '';
}

function fetchRawFile_(sha, path) {
  const { owner, repo } = AUTO_DEPLOY_CONFIG;
  const url = `https://raw.githubusercontent.com/${owner}/${repo}/${sha}/${path.split('/').map(encodeURIComponent).join('/')}`;
  const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  if (response.getResponseCode() !== 200) {
    throw new Error(`無法下載 ${path}（HTTP ${response.getResponseCode()}），本次不部署。`);
  }
  return response.getContentText('UTF-8');
}

function toScriptFile_(path, source) {
  const fileName = path.split('/').pop();
  if (fileName === 'appsscript.json') {
    JSON.parse(source);
    return { name: 'appsscript', type: 'JSON', source };
  }
  const match = fileName.match(/^(.+)\.(js|gs|html)$/i);
  if (!match) throw new Error(`不支援的檔案類型：${path}`);
  return {
    name: match[1],
    type: match[2].toLowerCase() === 'html' ? 'HTML' : 'SERVER_JS',
    source
  };
}

function findWebAppDeploymentId_() {
  const properties = PropertiesService.getScriptProperties();
  const savedId = properties.getProperty(AUTO_DEPLOY_ID_KEY);
  if (savedId) return savedId;

  const result = callScriptApi_('get', `projects/${ScriptApp.getScriptId()}/deployments?pageSize=50`);
  const webAppDeployments = (result.deployments || []).filter(deployment =>
    deployment.deploymentConfig && deployment.deploymentConfig.versionNumber &&
    (deployment.entryPoints || []).some(entryPoint => entryPoint.entryPointType === 'WEB_APP')
  );
  if (webAppDeployments.length !== 1) {
    throw new Error(
      `找到 ${webAppDeployments.length} 個網頁應用程式部署，無法判斷要更新哪一個。` +
      `請到「專案設定」→「指令碼屬性」新增 ${AUTO_DEPLOY_ID_KEY}，值為要更新的部署 ID。`
    );
  }
  const deploymentId = webAppDeployments[0].deploymentId;
  properties.setProperty(AUTO_DEPLOY_ID_KEY, deploymentId);
  return deploymentId;
}

function callScriptApi_(method, path, payload) {
  const options = {
    method,
    muteHttpExceptions: true,
    headers: { Authorization: `Bearer ${ScriptApp.getOAuthToken()}` }
  };
  if (payload) {
    options.contentType = 'application/json';
    options.payload = JSON.stringify(payload);
  }
  const response = UrlFetchApp.fetch(`https://script.googleapis.com/v1/${path}`, options);
  const code = response.getResponseCode();
  const body = response.getContentText();
  if (code < 200 || code >= 300) {
    if (code === 403 && /usersettings|has not been used|disabled/i.test(body)) {
      throw new Error('Apps Script API 尚未開啟，請到 https://script.google.com/home/usersettings 開啟後再試。');
    }
    throw new Error(`Apps Script API 錯誤（HTTP ${code}）：${body}`);
  }
  return body ? JSON.parse(body) : {};
}
