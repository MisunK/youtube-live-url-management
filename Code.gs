/**
 * Setup
 * 1. Run setupYouTubeLiveSheet() once.
 * 2. Configure YouTube OAuth Client once.
 * 3. Authorize YouTube Brand Channel once and choose the brand channel.
 * 4. Fill rows, then set ACTION to CREATE or run a menu action.
 */
const YT_LIVE_CONFIG = {
  SHEET_NAME: '시트1',
  HEADER_ROW: 1,
  ACTION_CREATE_VALUES: ['CREATE', 'Y', 'YES', 'TRUE', '1', 'GENERATE', 'MAKE'],
  ACTION_UPDATE_VALUES: ['UPDATE', 'U'],
  ACTION_VALIDATION_VALUES: ['CREATE', 'UPDATE', 'DONE', 'DONE_WITH_WARNING'],
  ACTION_DONE_VALUE: 'DONE',
  ACTION_DONE_WITH_WARNING_VALUE: 'DONE_WITH_WARNING',
  MENU_NAME: 'YouTube Live',
  VIDEO_CATEGORY_ID: '22', // People & Blogs
  VIDEO_TAGS: ['Sunim', 'Ven. Pomnyun', 'Pomnyun'],
  YOUTUBE_OAUTH_SERVICE_NAME: 'YouTubeBrandAccount',
  YOUTUBE_OAUTH_CLIENT_ID_PROPERTY: 'YOUTUBE_OAUTH_CLIENT_ID',
  YOUTUBE_OAUTH_CLIENT_SECRET_PROPERTY: 'YOUTUBE_OAUTH_CLIENT_SECRET',
  YOUTUBE_SCOPE: 'https://www.googleapis.com/auth/youtube',
  REQUIRED_HEADERS: ['ACTION', 'TITLE', 'START_AT', 'WATCH_URL'],
  HEADER_ALIASES: {
    ACTION: ['ACTION', 'ACTION_STATUS', 'CREATE', 'REQUEST', '액션', '생성'],
    TITLE: ['TITLE', 'SUBJECT', '제목'],
    DESCRIPTION: ['DESCRIPTION', 'DESC', '설명', '메모'],
    START_AT: ['START_AT', 'START', 'SCHEDULED_START', 'START_TIME', '시작일시', '방송시작'],
    PRIVACY: ['PRIVACY', 'VISIBILITY', '공개범위'],
    THUMBNAIL_URL: ['THUMBNAIL_URL', 'THUMBNAIL', 'COVER_URL', 'IMAGE_URL', '표지', '썸네일'],
    WATCH_URL: ['WATCH_URL', 'LIVE_URL', 'YOUTUBE_URL', 'LINK', '링크', '방송링크'],
    BROADCAST_ID: ['BROADCAST_ID', 'VIDEO_ID', '방송ID'],
    STATUS: ['STATUS', 'STATE', '상태'],
    RESULT: ['RESULT', 'MESSAGE', '비고', '결과']
  },
  AUDIT_SHEET_NAME: 'Audit Log',
  AUDIT_PROTECTION_DESCRIPTION: 'Protected audit log for YouTube live CREATE/UPDATE actions',
  AUDIT_HEADERS: [
    'TIMESTAMP',
    'ACTOR',
    'ACTION',
    'ROW',
    'TITLE',
    'BROADCAST_ID',
    'WATCH_URL',
    'STATUS',
    'RESULT',
    'BEFORE_JSON',
    'AFTER_JSON',
    'CHANGES_JSON'
  ]
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu(YT_LIVE_CONFIG.MENU_NAME)
    .addItem('Setup Sheet', 'setupYouTubeLiveSheet')
    .addItem('Setup Audit Log', 'setupAuditLog')
    .addItem('Test Audit Log', 'testAuditLog')
    .addItem('Run Action For Active Row', 'runActionForActiveRow')
    .addItem('Run Pending Row Actions', 'runPendingRowActions')
    .addItem('Debug Authorized Channel', 'debugAuthorizedYouTubeChannel')
    .addSeparator()
    .addItem('Configure YouTube OAuth Client', 'configureYouTubeBrandOAuthClient')
    .addItem('Authorize YouTube Brand Channel', 'authorizeYouTubeBrandChannel')
    .addItem('Reset YouTube Brand Authorization', 'resetYouTubeBrandAuthorization')
    .addItem('Show YouTube OAuth Redirect URI', 'showYouTubeOAuthRedirectUri')
    .addSeparator()
    .addItem('Install Edit Trigger', 'installYouTubeLiveEditTrigger')
    .addToUi();
}

function setupYouTubeLiveSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const existingSheet = ss.getSheetByName(YT_LIVE_CONFIG.SHEET_NAME);
  const sheet = existingSheet || ss.insertSheet(YT_LIVE_CONFIG.SHEET_NAME);
  const headers = [[
    'ACTION',
    'TITLE',
    'DESCRIPTION',
    'START_AT',
    'PRIVACY',
    'THUMBNAIL_URL',
    'WATCH_URL',
    'BROADCAST_ID',
    'STATUS',
    'RESULT'
  ]];
  const notesByHeader = {
    ACTION: 'User input. Set CREATE or UPDATE, then run the row action or use the edit trigger.',
    TITLE: 'User input. YouTube live title.',
    DESCRIPTION: 'User input. Optional description.',
    START_AT: 'User input. Scheduled start date/time.',
    PRIVACY: 'User input. private / unlisted / public. CREATE defaults to unlisted if blank. UPDATE keeps current privacy if blank.',
    THUMBNAIL_URL: 'User input. Optional public http(s) image URL for the YouTube thumbnail. JPG, JPEG, or PNG only.',
    WATCH_URL: 'Script output. Generated YouTube watch URL.',
    BROADCAST_ID: 'Script output. Generated YouTube broadcast ID.',
    STATUS: 'Script output. Processing status.',
    RESULT: 'Script output. Success or error message.'
  };

  let headerMap = existingSheet ? tryGetHeaderMap_(sheet) : null;
  if (!headerMap) {
    sheet.getRange(YT_LIVE_CONFIG.HEADER_ROW, 1, 1, headers[0].length).setValues(headers);
    headerMap = getHeaderMapOrThrow_(sheet);
  }
  Object.keys(notesByHeader).forEach(function(headerName) {
    if (headerMap[headerName]) {
      sheet.getRange(YT_LIVE_CONFIG.HEADER_ROW, headerMap[headerName]).setNote(notesByHeader[headerName]);
    }
  });
  sheet.setFrozenRows(YT_LIVE_CONFIG.HEADER_ROW);

  const maxDataRows = Math.max(sheet.getMaxRows() - YT_LIVE_CONFIG.HEADER_ROW, 1);
  const actionRange = sheet.getRange(YT_LIVE_CONFIG.HEADER_ROW + 1, headerMap.ACTION, maxDataRows, 1);

  if (headerMap.PRIVACY) {
    sheet
      .getRange(YT_LIVE_CONFIG.HEADER_ROW + 1, headerMap.PRIVACY, maxDataRows, 1)
      .setDataValidation(
        SpreadsheetApp.newDataValidation()
          .requireValueInList(['Private', 'Unlisted', 'Public'], true)
          .setAllowInvalid(false)
          .build()
      );
  }

  actionRange.setDataValidation(
    buildActionValidationRule_()
  );

  sheet
    .getRange(YT_LIVE_CONFIG.HEADER_ROW + 1, headerMap.START_AT, maxDataRows, 1)
    .setNumberFormat('yyyy-mm-dd hh:mm');
  sheet.autoResizeColumns(1, Math.max(sheet.getLastColumn(), headers[0].length));
  setupAuditLogSheet_(ss);
}

function setupAuditLog() {
  setupAuditLogSheet_(SpreadsheetApp.getActiveSpreadsheet());
}

function testAuditLog() {
  const sheet = getTargetSheet_();
  const headerMap = getHeaderMapOrThrow_(sheet);
  const row = Math.max(sheet.getActiveCell().getRow(), YT_LIVE_CONFIG.HEADER_ROW + 1);
  const snapshot = buildSheetRowAuditSnapshot_(sheet, row, headerMap);
  const result = appendAuditLogSafe_(sheet, row, headerMap, {
    action: 'TEST',
    status: 'TEST',
    result: 'Audit log test entry.',
    before: snapshot,
    after: snapshot,
    changes: {}
  });

  SpreadsheetApp.getUi().alert(
    result.ok
      ? 'Audit Log test row was written.'
      : 'Audit Log test failed: ' + result.error
  );
}

function installYouTubeLiveEditTrigger() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const triggers = ScriptApp.getProjectTriggers();

  for (let i = 0; i < triggers.length; i += 1) {
    if (triggers[i].getHandlerFunction() === 'handleYouTubeLiveEdit') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }

  ScriptApp.newTrigger('handleYouTubeLiveEdit')
    .forSpreadsheet(ss)
    .onEdit()
    .create();
}

function handleYouTubeLiveEdit(e) {
  if (!e || !e.range) {
    return;
  }

  const sheet = e.range.getSheet();
  if (e.range.getRow() <= YT_LIVE_CONFIG.HEADER_ROW) {
    return;
  }

  const headerMap = tryGetHeaderMap_(sheet);
  if (!headerMap || e.range.getColumn() !== headerMap.ACTION) {
    return;
  }

  if (!getActionType_(e.value)) {
    return;
  }

  runRowAction_(sheet, e.range.getRow(), headerMap);
}

function runActionForActiveRow() {
  const sheet = SpreadsheetApp.getActiveSheet();
  const row = sheet.getActiveCell().getRow();

  if (row <= YT_LIVE_CONFIG.HEADER_ROW) {
    throw new Error('Select a data row first.');
  }

  const headerMap = getHeaderMapOrThrow_(sheet);
  runRowAction_(sheet, row, headerMap);
}

function runPendingRowActions() {
  const sheet = getTargetSheet_();
  const headerMap = getHeaderMapOrThrow_(sheet);
  const lastRow = sheet.getLastRow();
  let processedCount = 0;

  for (let row = YT_LIVE_CONFIG.HEADER_ROW + 1; row <= lastRow; row += 1) {
    const action = getCellDisplayValue_(sheet, row, headerMap.ACTION);
    if (!getActionType_(action)) {
      continue;
    }

    try {
      runRowAction_(sheet, row, headerMap);
      processedCount += 1;
    } catch (err) {
      writeRowResult_(sheet, row, headerMap, 'ERROR', cleanErrorMessage_(err));
    }
  }

  SpreadsheetApp.getActiveSpreadsheet().toast('Processed ' + processedCount + ' row action(s).');
}

function configureYouTubeBrandOAuthClient() {
  const ui = SpreadsheetApp.getUi();
  const redirectUri = getYouTubeOAuthRedirectUri_();
  const clientIdResponse = ui.prompt(
    'YouTube OAuth Client ID',
    'Paste the OAuth 2.0 Web application client ID. Add this authorized redirect URI in Google Cloud first:\n\n' +
      redirectUri,
    ui.ButtonSet.OK_CANCEL
  );

  if (clientIdResponse.getSelectedButton() !== ui.Button.OK) {
    return;
  }

  const clientId = clientIdResponse.getResponseText().trim();
  if (!clientId) {
    throw new Error('OAuth client ID is required.');
  }

  const clientSecretResponse = ui.prompt(
    'YouTube OAuth Client Secret',
    'Paste the OAuth 2.0 Web application client secret for this client ID.',
    ui.ButtonSet.OK_CANCEL
  );

  if (clientSecretResponse.getSelectedButton() !== ui.Button.OK) {
    return;
  }

  const clientSecret = clientSecretResponse.getResponseText().trim();
  if (!clientSecret) {
    throw new Error('OAuth client secret is required.');
  }

  PropertiesService.getScriptProperties().setProperties({
    [YT_LIVE_CONFIG.YOUTUBE_OAUTH_CLIENT_ID_PROPERTY]: clientId,
    [YT_LIVE_CONFIG.YOUTUBE_OAUTH_CLIENT_SECRET_PROPERTY]: clientSecret
  });

  resetYouTubeBrandAuthorization_();
  ui.alert('YouTube OAuth client saved. Now run "Authorize YouTube Brand Channel" and choose the Ven. Pomnyun Sunim brand channel.');
}

function authorizeYouTubeBrandChannel() {
  const service = getYouTubeBrandOAuthService_();
  if (service.hasAccess()) {
    const channel = getAuthorizedChannelDebugInfo_();
    SpreadsheetApp.getUi().alert(
      'YouTube Brand OAuth is already authorized.\n\nChannel: ' +
        channel.title +
        '\nChannel ID: ' +
        channel.id +
        '\n\nUse "Reset YouTube Brand Authorization" first if this is the wrong channel.'
    );
    return;
  }

  showAuthorizationUrlDialog_(service.getAuthorizationUrl());
}

function showYouTubeOAuthRedirectUri() {
  SpreadsheetApp.getUi().alert(
    'Add this URI as an Authorized redirect URI on the OAuth 2.0 Web application client:\n\n' +
      getYouTubeOAuthRedirectUri_()
  );
}

function resetYouTubeBrandAuthorization() {
  resetYouTubeBrandAuthorization_();
  SpreadsheetApp.getUi().alert('YouTube Brand OAuth token reset. Run "Authorize YouTube Brand Channel" again.');
}

function youtubeBrandAuthCallback(request) {
  const service = getYouTubeBrandOAuthService_();
  const authorized = service.handleCallback(request);
  const message = authorized
    ? 'YouTube Brand Account authorization is complete. Return to the spreadsheet and run Debug Authorized Channel.'
    : 'YouTube Brand Account authorization was denied. Return to the spreadsheet and try again.';

  return HtmlService.createHtmlOutput(
    '<!doctype html><html><body style="font-family:Arial,sans-serif;padding:24px">' +
      '<p>' +
      escapeHtml_(message) +
      '</p>' +
      '</body></html>'
  );
}

function getYouTubeBrandOAuthService_() {
  if (typeof OAuth2 === 'undefined') {
    throw new Error('OAuth2 library is not installed. Check appsscript.json dependencies and redeploy/save the Apps Script project.');
  }

  const config = getYouTubeOAuthClientConfig_();
  return OAuth2.createService(YT_LIVE_CONFIG.YOUTUBE_OAUTH_SERVICE_NAME)
    .setAuthorizationBaseUrl('https://accounts.google.com/o/oauth2/v2/auth')
    .setTokenUrl('https://oauth2.googleapis.com/token')
    .setClientId(config.clientId)
    .setClientSecret(config.clientSecret)
    .setCallbackFunction('youtubeBrandAuthCallback')
    .setPropertyStore(PropertiesService.getUserProperties())
    .setCache(CacheService.getUserCache())
    .setLock(LockService.getUserLock())
    .setScope(YT_LIVE_CONFIG.YOUTUBE_SCOPE)
    .setParam('access_type', 'offline')
    .setParam('prompt', 'consent')
    .setParam('include_granted_scopes', 'true');
}

function getYouTubeOAuthClientConfig_() {
  const props = PropertiesService.getScriptProperties();
  const allProperties = props.getProperties();
  const clientId = getScriptPropertyOrDetected_(
    allProperties,
    YT_LIVE_CONFIG.YOUTUBE_OAUTH_CLIENT_ID_PROPERTY,
    function(value) {
      return /\.apps\.googleusercontent\.com$/.test(value);
    }
  );
  const clientSecret = getScriptPropertyOrDetected_(
    allProperties,
    YT_LIVE_CONFIG.YOUTUBE_OAUTH_CLIENT_SECRET_PROPERTY,
    function(value) {
      return /^GOCSPX-/.test(value);
    }
  );

  if (!clientId || !clientSecret) {
    throw new Error(
      'YouTube OAuth client is not configured. Run "Configure YouTube OAuth Client" first. Redirect URI: ' +
        getYouTubeOAuthRedirectUri_()
    );
  }

  return {
    clientId: clientId,
    clientSecret: clientSecret
  };
}

function getScriptPropertyOrDetected_(properties, propertyName, detector) {
  const configuredValue = String(properties[propertyName] || '').trim();
  if (configuredValue) {
    return configuredValue;
  }

  const keys = Object.keys(properties);
  for (let i = 0; i < keys.length; i += 1) {
    const value = String(properties[keys[i]] || '').trim();
    if (detector(value)) {
      return value;
    }
  }

  return '';
}

function getYouTubeOAuthRedirectUri_() {
  return 'https://script.google.com/macros/d/' + ScriptApp.getScriptId() + '/usercallback';
}

function getYouTubeBrandAccessToken_() {
  const service = getYouTubeBrandOAuthService_();
  if (!service.hasAccess()) {
    throw new Error('YouTube Brand Account is not authorized. Run "Authorize YouTube Brand Channel" from the YouTube Live menu first.');
  }

  return service.getAccessToken();
}

function assertYouTubeBrandAuthorized_() {
  getYouTubeBrandAccessToken_();
}

function resetYouTubeBrandAuthorization_() {
  getYouTubeBrandOAuthService_().reset();
}

function showAuthorizationUrlDialog_(authorizationUrl) {
  const html = HtmlService.createHtmlOutput(
    '<!doctype html><html><body style="font-family:Arial,sans-serif;padding:18px;line-height:1.45">' +
      '<p>Click the link below, choose the Ven. Pomnyun Sunim YouTube brand channel, then approve YouTube access.</p>' +
      '<p><a href="' +
      escapeHtml_(authorizationUrl) +
      '" target="_blank" rel="noopener">Authorize YouTube Brand Channel</a></p>' +
      '<p>After approval, return here and run Debug Authorized Channel.</p>' +
      '</body></html>'
  ).setWidth(520).setHeight(220);
  SpreadsheetApp.getUi().showModalDialog(html, 'Authorize YouTube Brand Channel');
}

function debugAuthorizedYouTubeChannel() {
  const lines = [];
  lines.push('Execution context');
  lines.push('Effective User: ' + getSafeEmail_(Session.getEffectiveUser));
  lines.push('Active User: ' + getSafeEmail_(Session.getActiveUser));

  const tokenInfo = getOAuthTokenDebugInfo_();
  lines.push('Apps Script OAuth Token: ' + tokenInfo.summary);
  lines.push('YouTube OAuth Redirect URI: ' + getYouTubeOAuthRedirectUri_());

  let service;
  try {
    service = getYouTubeBrandOAuthService_();
  } catch (err) {
    lines.push('YouTube Brand OAuth: CONFIG ERROR - ' + cleanErrorMessage_(err));
    const message = lines.join('\n');
    Logger.log(message);
    SpreadsheetApp.getUi().alert(message);
    return;
  }

  lines.push('YouTube Brand OAuth Access: ' + (service.hasAccess() ? 'OK' : 'NOT AUTHORIZED'));

  if (!service.hasAccess()) {
    lines.push('Run YouTube Live > Authorize YouTube Brand Channel and choose the brand channel.');
    const message = lines.join('\n');
    Logger.log(message);
    SpreadsheetApp.getUi().alert(message);
    return;
  }

  const brandTokenInfo = getYouTubeBrandTokenDebugInfo_(service);
  lines.push('YouTube Brand OAuth Token: ' + brandTokenInfo.summary);

  const channel = getAuthorizedChannelDebugInfo_();
  lines.push('Authorized YouTube brand channel');
  lines.push('Title: ' + channel.title);
  lines.push('Channel ID: ' + channel.id);
  lines.push('Custom URL: ' + channel.customUrl);
  lines.push('Published At: ' + channel.publishedAt);
  lines.push('Privacy Status: ' + channel.privacyStatus);
  lines.push('Is Linked: ' + channel.isLinked);
  lines.push('Long Uploads Status: ' + channel.longUploadsStatus);
  lines.push('Channel Items Returned: ' + channel.itemCount);

  if (channel.lookupError) {
    lines.push('Brand channels.list(mine=true): ERROR - ' + channel.lookupError);
  } else {
    lines.push('Brand channels.list(mine=true): OK');
  }

  const rawBroadcastLookup = getLiveBroadcastsRawDebugInfo_();
  lines.push(
    'Brand liveBroadcasts.list(mine=true): ' +
      (rawBroadcastLookup.error ? 'ERROR - ' + rawBroadcastLookup.error : 'OK (' + rawBroadcastLookup.itemCount + ' item(s) returned)')
  );

  const message = lines.join('\n');
  Logger.log(message);
  SpreadsheetApp.getUi().alert(message);
}

function runRowAction_(sheet, row, headerMap) {
  const actionType = getActionType_(getCellDisplayValue_(sheet, row, headerMap.ACTION));

  if (!actionType) {
    throw new Error('ACTION must be CREATE or UPDATE.');
  }

  if (actionType === 'CREATE') {
    createYouTubeLiveForRow_(sheet, row, headerMap);
    return;
  }

  if (actionType === 'UPDATE') {
    updateYouTubeLiveForRow_(sheet, row, headerMap);
    return;
  }

  throw new Error('Unsupported ACTION: ' + actionType);
}

function createYouTubeLiveForRow_(sheet, row, headerMap) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  let auditBefore = null;
  let auditAfter = null;

  try {
    auditBefore = buildSheetRowAuditSnapshot_(sheet, row, headerMap);
    assertYouTubeBrandAuthorized_();
    const existingUrl = getOptionalCellDisplayValue_(sheet, row, headerMap.WATCH_URL);
    const existingBroadcastId = getOptionalCellDisplayValue_(sheet, row, headerMap.BROADCAST_ID);
    if (existingUrl || existingBroadcastId) {
      writeRowResult_(sheet, row, headerMap, 'SKIPPED', 'Live link already exists for this row.');
      markActionDone_(sheet, row, headerMap);
      auditAfter = buildSheetRowAuditSnapshot_(sheet, row, headerMap);
      appendAuditLogSafe_(sheet, row, headerMap, {
        action: 'CREATE',
        status: 'SKIPPED',
        result: 'Live link already exists for this row.',
        before: auditBefore,
        after: auditAfter,
        changes: diffAuditSnapshots_(auditBefore, auditAfter)
      });
      return;
    }

    const rowData = readRowData_(sheet, row, headerMap);
    const privacyStatus = rowData.privacy || 'unlisted';
    writeRowResult_(sheet, row, headerMap, 'PROCESSING', 'Creating YouTube live broadcast...');

    const broadcastResponse = requestYouTubeApiJson_(
      'liveBroadcasts',
      {part: 'id,snippet,status,contentDetails'},
      'post',
      {
        snippet: {
          title: rowData.title,
          description: rowData.description,
          scheduledStartTime: rowData.startAt.toISOString()
        },
        status: {
          privacyStatus: privacyStatus,
          selfDeclaredMadeForKids: false
        },
        contentDetails: {
          enableAutoStart: false,
          enableAutoStop: false,
          enableDvr: true,
          enableEmbed: true
        }
      }
    );
    assertYouTubeApiSuccess_(broadcastResponse, 'liveBroadcasts.insert');
    const broadcast = broadcastResponse.json;

    const watchUrl = 'https://www.youtube.com/watch?v=' + broadcast.id;
    sheet.getRange(row, headerMap.WATCH_URL).setValue(watchUrl);

    if (headerMap.BROADCAST_ID) {
      sheet.getRange(row, headerMap.BROADCAST_ID).setValue(broadcast.id);
    }

    const warnings = [];

    try {
      applyVideoDefaults_(broadcast.id, rowData, privacyStatus);
    } catch (metadataErr) {
      warnings.push('category/privacy update failed: ' + cleanErrorMessage_(metadataErr));
    }

    try {
      applyThumbnailIfPresent_(broadcast.id, rowData.thumbnailUrl);
    } catch (thumbnailErr) {
      warnings.push('thumbnail update failed: ' + cleanErrorMessage_(thumbnailErr));
    }

    if (warnings.length > 0) {
      const warningMessage = 'Broadcast created, but ' + warnings.join(' | ');
      writeRowResult_(
        sheet,
        row,
        headerMap,
        'CREATED_WITH_WARNING',
        warningMessage
      );
      markActionDone_(sheet, row, headerMap, YT_LIVE_CONFIG.ACTION_DONE_WITH_WARNING_VALUE);
      auditAfter = buildSheetRowAuditSnapshot_(sheet, row, headerMap, broadcast);
      appendAuditLogSafe_(sheet, row, headerMap, {
        action: 'CREATE',
        status: 'CREATED_WITH_WARNING',
        result: warningMessage,
        before: auditBefore,
        after: auditAfter,
        changes: diffAuditSnapshots_(auditBefore, auditAfter)
      });
      return;
    }

    writeRowResult_(sheet, row, headerMap, 'CREATED', 'Broadcast created successfully.');
    markActionDone_(sheet, row, headerMap);
    auditAfter = buildSheetRowAuditSnapshot_(sheet, row, headerMap, broadcast);
    appendAuditLogSafe_(sheet, row, headerMap, {
      action: 'CREATE',
      status: 'CREATED',
      result: 'Broadcast created successfully.',
      before: auditBefore,
      after: auditAfter,
      changes: diffAuditSnapshots_(auditBefore, auditAfter)
    });
  } catch (err) {
    const debugMessage = appendAuthorizedChannelDebugToMessage_(cleanErrorMessage_(err));
    writeRowResult_(sheet, row, headerMap, 'ERROR', debugMessage);
    auditAfter = buildSheetRowAuditSnapshot_(sheet, row, headerMap);
    appendAuditLogSafe_(sheet, row, headerMap, {
      action: 'CREATE',
      status: 'ERROR',
      result: debugMessage,
      before: auditBefore,
      after: auditAfter,
      changes: diffAuditSnapshots_(auditBefore, auditAfter)
    });
    throw new Error(debugMessage);
  } finally {
    lock.releaseLock();
  }
}

function updateYouTubeLiveForRow_(sheet, row, headerMap) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  let auditBefore = null;
  let auditAfter = null;

  try {
    auditBefore = buildSheetRowAuditSnapshot_(sheet, row, headerMap);
    assertYouTubeBrandAuthorized_();
    const rowData = readRowData_(sheet, row, headerMap);
    const videoId = resolveBroadcastIdForRow_(sheet, row, headerMap);

    if (!videoId) {
      throw new Error('UPDATE requires BROADCAST_ID or WATCH_URL.');
    }

    writeRowResult_(sheet, row, headerMap, 'PROCESSING', 'Updating YouTube live broadcast...');

    const currentBroadcast = getLiveBroadcastById_(videoId);
    auditBefore = buildBroadcastAuditSnapshot_(currentBroadcast, auditBefore);
    const privacyStatus = rowData.privacy || getCurrentBroadcastPrivacy_(currentBroadcast);

    const updateResponse = requestYouTubeApiJson_(
      'liveBroadcasts',
      {part: 'snippet,status'},
      'put',
      {
        id: videoId,
        snippet: buildUpdatedBroadcastSnippet_(currentBroadcast.snippet || {}, rowData),
        status: {
          privacyStatus: privacyStatus
        }
      }
    );
    assertYouTubeApiSuccess_(updateResponse, 'liveBroadcasts.update');

    const warnings = [];

    try {
      applyVideoDefaults_(videoId, rowData, privacyStatus);
    } catch (metadataErr) {
      warnings.push('category/privacy update failed: ' + cleanErrorMessage_(metadataErr));
    }

    try {
      applyThumbnailIfPresent_(videoId, rowData.thumbnailUrl);
    } catch (thumbnailErr) {
      warnings.push('thumbnail update failed: ' + cleanErrorMessage_(thumbnailErr));
    }

    sheet.getRange(row, headerMap.WATCH_URL).setValue('https://www.youtube.com/watch?v=' + videoId);

    if (headerMap.BROADCAST_ID) {
      sheet.getRange(row, headerMap.BROADCAST_ID).setValue(videoId);
    }

    if (warnings.length > 0) {
      const warningMessage = 'Broadcast updated, but ' + warnings.join(' | ');
      writeRowResult_(
        sheet,
        row,
        headerMap,
        'UPDATED_WITH_WARNING',
        warningMessage
      );
      markActionDone_(sheet, row, headerMap, YT_LIVE_CONFIG.ACTION_DONE_WITH_WARNING_VALUE);
      auditAfter = buildSheetRowAuditSnapshot_(sheet, row, headerMap);
      appendAuditLogSafe_(sheet, row, headerMap, {
        action: 'UPDATE',
        status: 'UPDATED_WITH_WARNING',
        result: warningMessage,
        before: auditBefore,
        after: auditAfter,
        changes: diffAuditSnapshots_(auditBefore, auditAfter)
      });
      return;
    }

    writeRowResult_(sheet, row, headerMap, 'UPDATED', 'Broadcast updated successfully.');
    markActionDone_(sheet, row, headerMap);
    auditAfter = buildSheetRowAuditSnapshot_(sheet, row, headerMap);
    appendAuditLogSafe_(sheet, row, headerMap, {
      action: 'UPDATE',
      status: 'UPDATED',
      result: 'Broadcast updated successfully.',
      before: auditBefore,
      after: auditAfter,
      changes: diffAuditSnapshots_(auditBefore, auditAfter)
    });
  } catch (err) {
    const debugMessage = appendAuthorizedChannelDebugToMessage_(cleanErrorMessage_(err));
    writeRowResult_(sheet, row, headerMap, 'ERROR', debugMessage);
    auditAfter = buildSheetRowAuditSnapshot_(sheet, row, headerMap);
    appendAuditLogSafe_(sheet, row, headerMap, {
      action: 'UPDATE',
      status: 'ERROR',
      result: debugMessage,
      before: auditBefore,
      after: auditAfter,
      changes: diffAuditSnapshots_(auditBefore, auditAfter)
    });
    throw new Error(debugMessage);
  } finally {
    lock.releaseLock();
  }
}

function readRowData_(sheet, row, headerMap) {
  const values = sheet.getRange(row, 1, 1, sheet.getLastColumn()).getValues()[0];
  const title = getRowValueByColumn_(values, headerMap.TITLE);
  const description = getRowValueByColumn_(values, headerMap.DESCRIPTION);
  const startAt = parseDateValue_(getRowValueByColumn_(values, headerMap.START_AT), 'START_AT');
  const privacy = normalizePrivacyValue_(getRowValueByColumn_(values, headerMap.PRIVACY), '');
  const thumbnailUrl = normalizeThumbnailUrl_(getRowValueByColumn_(values, headerMap.THUMBNAIL_URL));

  if (!title) {
    throw new Error('TITLE is required.');
  }

  return {
    title: String(title).trim(),
    description: description ? String(description).trim() : '',
    startAt: startAt,
    privacy: privacy,
    thumbnailUrl: thumbnailUrl
  };
}

function getTargetSheet_() {
  const activeSheet = SpreadsheetApp.getActiveSheet();
  const activeHeaderMap = tryGetHeaderMap_(activeSheet);
  if (activeHeaderMap) {
    return activeSheet;
  }

  const namedSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(YT_LIVE_CONFIG.SHEET_NAME);
  if (!namedSheet) {
    throw new Error('No target sheet found. Run setupYouTubeLiveSheet() first or add the required headers.');
  }

  return namedSheet;
}

function getHeaderMapOrThrow_(sheet) {
  const headerMap = tryGetHeaderMap_(sheet);
  if (!headerMap) {
    throw new Error('Sheet must contain these headers: ' + YT_LIVE_CONFIG.REQUIRED_HEADERS.join(', '));
  }
  return headerMap;
}

function tryGetHeaderMap_(sheet) {
  const lastColumn = sheet.getLastColumn();
  if (lastColumn < 1) {
    return null;
  }

  const headers = sheet
    .getRange(YT_LIVE_CONFIG.HEADER_ROW, 1, 1, lastColumn)
    .getDisplayValues()[0]
    .map(normalizeHeader_);

  const headerMap = {};
  const keys = Object.keys(YT_LIVE_CONFIG.HEADER_ALIASES);

  for (let i = 0; i < keys.length; i += 1) {
    const key = keys[i];
    const aliases = YT_LIVE_CONFIG.HEADER_ALIASES[key];
    const normalizedAliases = aliases.map(normalizeHeader_);
    const columnIndex = headers.findIndex(function(header) {
      return normalizedAliases.indexOf(header) !== -1;
    });

    if (columnIndex !== -1) {
      headerMap[key] = columnIndex + 1;
    }
  }

  for (let i = 0; i < YT_LIVE_CONFIG.REQUIRED_HEADERS.length; i += 1) {
    if (!headerMap[YT_LIVE_CONFIG.REQUIRED_HEADERS[i]]) {
      return null;
    }
  }

  return headerMap;
}

function normalizeHeader_(value) {
  return String(value || '')
    .trim()
    .replace(/\s+/g, '_')
    .toUpperCase();
}

function parseDateValue_(value, label) {
  if (Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime())) {
    return value;
  }

  const text = String(value || '').trim();
  if (!text) {
    throw new Error(label + ' is required.');
  }

  const parsed = new Date(text);
  if (isNaN(parsed.getTime())) {
    throw new Error(label + ' must be a valid date/time cell.');
  }

  return parsed;
}

function normalizePrivacyValue_(value, defaultValue) {
  const fallback = typeof defaultValue === 'undefined' ? 'unlisted' : defaultValue;
  const normalized = String(value || fallback).trim().toLowerCase();
  if (!normalized) {
    return '';
  }

  if (['private', 'public', 'unlisted'].indexOf(normalized) === -1) {
    throw new Error('PRIVACY must be one of: private, unlisted, public.');
  }
  return normalized;
}

function normalizeThumbnailUrl_(value) {
  const text = String(value || '').trim();
  if (!text) {
    return '';
  }

  if (/^https?:\/\//i.test(text)) {
    return text;
  }

  throw new Error('THUMBNAIL_URL must be a public http(s) image URL.');
}

function getActionType_(value) {
  const normalized = String(value || '').trim().toUpperCase();
  if (YT_LIVE_CONFIG.ACTION_CREATE_VALUES.indexOf(normalized) !== -1) {
    return 'CREATE';
  }

  if (YT_LIVE_CONFIG.ACTION_UPDATE_VALUES.indexOf(normalized) !== -1) {
    return 'UPDATE';
  }

  return '';
}

function getRowValueByColumn_(rowValues, columnNumber) {
  if (!columnNumber) {
    return '';
  }
  return rowValues[columnNumber - 1];
}

function getCellDisplayValue_(sheet, row, column) {
  return String(sheet.getRange(row, column).getDisplayValue() || '').trim();
}

function getOptionalCellDisplayValue_(sheet, row, column) {
  if (!column) {
    return '';
  }
  return getCellDisplayValue_(sheet, row, column);
}

function writeRowResult_(sheet, row, headerMap, status, result) {
  if (headerMap.STATUS) {
    sheet.getRange(row, headerMap.STATUS).setValue(status);
  }

  if (headerMap.RESULT) {
    sheet.getRange(row, headerMap.RESULT).setValue(result);
  }
}

function buildActionValidationRule_() {
  return SpreadsheetApp.newDataValidation()
    .requireValueInList(YT_LIVE_CONFIG.ACTION_VALIDATION_VALUES, true)
    .setAllowInvalid(true)
    .build();
}

function markActionDone_(sheet, row, headerMap, actionValue) {
  if (headerMap.ACTION) {
    sheet
      .getRange(row, headerMap.ACTION)
      .setValue(actionValue || YT_LIVE_CONFIG.ACTION_DONE_VALUE);
  }
}

function setupAuditLogSheet_(ss) {
  const existingSheet = ss.getSheetByName(YT_LIVE_CONFIG.AUDIT_SHEET_NAME);
  const auditSheet = existingSheet || ss.insertSheet(YT_LIVE_CONFIG.AUDIT_SHEET_NAME);

  auditSheet
    .getRange(1, 1, 1, YT_LIVE_CONFIG.AUDIT_HEADERS.length)
    .setValues([YT_LIVE_CONFIG.AUDIT_HEADERS]);
  auditSheet.setFrozenRows(1);
  auditSheet.getRange(1, 1, 1, YT_LIVE_CONFIG.AUDIT_HEADERS.length).setFontWeight('bold');
  auditSheet.autoResizeColumns(1, YT_LIVE_CONFIG.AUDIT_HEADERS.length);

  const protections = auditSheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);
  const hasAuditProtection = protections.some(function(protection) {
    return protection.getDescription() === YT_LIVE_CONFIG.AUDIT_PROTECTION_DESCRIPTION;
  });

  if (!hasAuditProtection) {
    const protection = auditSheet.protect();
    protection.setDescription(YT_LIVE_CONFIG.AUDIT_PROTECTION_DESCRIPTION);
    protection.setWarningOnly(false);
    restrictAuditProtectionEditors_(protection);
  } else {
    protections.forEach(function(protection) {
      if (protection.getDescription() === YT_LIVE_CONFIG.AUDIT_PROTECTION_DESCRIPTION) {
        restrictAuditProtectionEditors_(protection);
      }
    });
  }

  return auditSheet;
}

function getAuditLogSheetForAppend_(ss) {
  return ss.getSheetByName(YT_LIVE_CONFIG.AUDIT_SHEET_NAME) || setupAuditLogSheet_(ss);
}

function restrictAuditProtectionEditors_(protection) {
  if (!protection.canEdit()) {
    return;
  }

  const effectiveUser = Session.getEffectiveUser();
  const effectiveEmail = effectiveUser && effectiveUser.getEmail ? effectiveUser.getEmail() : '';
  if (effectiveEmail) {
    protection.addEditor(effectiveEmail);
  }

  const editorsToRemove = protection.getEditors()
    .map(function(user) {
      return user.getEmail();
    })
    .filter(function(email) {
      return email && email !== effectiveEmail;
    });

  if (editorsToRemove.length > 0) {
    protection.removeEditors(editorsToRemove);
  }

  if (protection.canDomainEdit()) {
    protection.setDomainEdit(false);
  }
}

function appendAuditLogSafe_(sourceSheet, sourceRow, headerMap, event) {
  try {
    const ss = sourceSheet.getParent();
    const auditSheet = getAuditLogSheetForAppend_(ss);
    const after = event.after || {};
    const before = event.before || {};
    auditSheet.appendRow([
      new Date(),
      getAuditActor_(),
      event.action || '',
      sourceRow,
      after.title || before.title || getOptionalCellDisplayValue_(sourceSheet, sourceRow, headerMap.TITLE),
      after.broadcastId || before.broadcastId || getOptionalCellDisplayValue_(sourceSheet, sourceRow, headerMap.BROADCAST_ID),
      after.watchUrl || before.watchUrl || getOptionalCellDisplayValue_(sourceSheet, sourceRow, headerMap.WATCH_URL),
      event.status || '',
      event.result || '',
      stringifyAuditValue_(before),
      stringifyAuditValue_(after),
      stringifyAuditValue_(event.changes || {})
    ]);
    return {ok: true, error: ''};
  } catch (auditErr) {
    const message = cleanErrorMessage_(auditErr);
    Logger.log('Audit log write failed: ' + message);
    markAuditFailureOnSourceRow_(sourceSheet, sourceRow, headerMap, message);
    return {ok: false, error: message};
  }
}

function markAuditFailureOnSourceRow_(sourceSheet, sourceRow, headerMap, message) {
  if (!headerMap.RESULT) {
    return;
  }

  const currentResult = getOptionalCellDisplayValue_(sourceSheet, sourceRow, headerMap.RESULT);
  const auditMessage = 'AUDIT_LOG_FAILED: ' + message;
  sourceSheet
    .getRange(sourceRow, headerMap.RESULT)
    .setValue(currentResult ? currentResult + ' | ' + auditMessage : auditMessage);
}

function buildSheetRowAuditSnapshot_(sheet, row, headerMap, broadcast) {
  const snapshot = {
    sheetName: sheet.getName(),
    row: row,
    title: getOptionalCellDisplayValue_(sheet, row, headerMap.TITLE),
    description: getOptionalCellDisplayValue_(sheet, row, headerMap.DESCRIPTION),
    startAt: getOptionalCellDisplayValue_(sheet, row, headerMap.START_AT),
    privacy: getOptionalCellDisplayValue_(sheet, row, headerMap.PRIVACY),
    thumbnailUrl: getOptionalCellDisplayValue_(sheet, row, headerMap.THUMBNAIL_URL),
    watchUrl: getOptionalCellDisplayValue_(sheet, row, headerMap.WATCH_URL),
    broadcastId: getOptionalCellDisplayValue_(sheet, row, headerMap.BROADCAST_ID),
    status: getOptionalCellDisplayValue_(sheet, row, headerMap.STATUS),
    result: getOptionalCellDisplayValue_(sheet, row, headerMap.RESULT)
  };

  if (broadcast) {
    snapshot.broadcast = buildBroadcastFieldsForAudit_(broadcast);
  }

  return snapshot;
}

function buildBroadcastAuditSnapshot_(broadcast, rowSnapshot) {
  const broadcastFields = buildBroadcastFieldsForAudit_(broadcast);
  return {
    sheetName: rowSnapshot ? rowSnapshot.sheetName : '',
    row: rowSnapshot ? rowSnapshot.row : '',
    title: broadcastFields.title,
    description: broadcastFields.description,
    startAt: broadcastFields.scheduledStartTime,
    privacy: broadcastFields.privacyStatus,
    thumbnailUrl: rowSnapshot ? rowSnapshot.thumbnailUrl : '',
    watchUrl: rowSnapshot && rowSnapshot.watchUrl ? rowSnapshot.watchUrl : 'https://www.youtube.com/watch?v=' + broadcastFields.id,
    broadcastId: broadcastFields.id,
    status: rowSnapshot ? rowSnapshot.status : '',
    result: rowSnapshot ? rowSnapshot.result : '',
    broadcast: broadcastFields
  };
}

function buildBroadcastFieldsForAudit_(broadcast) {
  const snippet = broadcast && broadcast.snippet ? broadcast.snippet : {};
  const status = broadcast && broadcast.status ? broadcast.status : {};
  return {
    id: broadcast && broadcast.id ? broadcast.id : '',
    title: snippet.title || '',
    description: snippet.description || '',
    scheduledStartTime: snippet.scheduledStartTime || '',
    scheduledEndTime: snippet.scheduledEndTime || '',
    privacyStatus: status.privacyStatus || '',
    lifeCycleStatus: status.lifeCycleStatus || '',
    recordingStatus: status.recordingStatus || ''
  };
}

function diffAuditSnapshots_(beforeSnapshot, afterSnapshot) {
  const beforeFlat = flattenAuditObject_(beforeSnapshot || {});
  const afterFlat = flattenAuditObject_(afterSnapshot || {});
  const changes = {};
  const keys = Object.keys(beforeFlat).concat(Object.keys(afterFlat));
  const seen = {};

  for (let i = 0; i < keys.length; i += 1) {
    const key = keys[i];
    if (seen[key]) {
      continue;
    }
    seen[key] = true;

    const beforeValue = typeof beforeFlat[key] === 'undefined' ? '' : beforeFlat[key];
    const afterValue = typeof afterFlat[key] === 'undefined' ? '' : afterFlat[key];
    if (String(beforeValue) !== String(afterValue)) {
      changes[key] = {
        before: beforeValue,
        after: afterValue
      };
    }
  }

  return changes;
}

function flattenAuditObject_(value, prefix, output) {
  const flattened = output || {};
  const base = prefix || '';

  if (!value || typeof value !== 'object' || Object.prototype.toString.call(value) === '[object Date]') {
    flattened[base] = value;
    return flattened;
  }

  const keys = Object.keys(value);
  for (let i = 0; i < keys.length; i += 1) {
    const key = keys[i];
    const nextPrefix = base ? base + '.' + key : key;
    flattenAuditObject_(value[key], nextPrefix, flattened);
  }

  return flattened;
}

function stringifyAuditValue_(value) {
  if (!value) {
    return '';
  }

  return JSON.stringify(value);
}

function getAuditActor_() {
  const activeUser = getSafeEmail_(Session.getActiveUser);
  const effectiveUser = getSafeEmail_(Session.getEffectiveUser);
  if (activeUser && activeUser !== '(blank)' && activeUser !== '(unavailable)' && activeUser.indexOf('lookup failed') === -1) {
    return activeUser === effectiveUser ? activeUser : activeUser + ' (effective: ' + effectiveUser + ')';
  }

  return effectiveUser;
}

function cleanErrorMessage_(err) {
  if (!err) {
    return 'Unknown error';
  }

  const message = err.message ? err.message : String(err);
  return message.replace(/^Exception:\s*/, '').trim();
}

function escapeHtml_(value) {
  return String(value || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function getSafeEmail_(getter) {
  try {
    const user = getter.call(Session);
    return user && user.getEmail ? user.getEmail() || '(blank)' : '(unavailable)';
  } catch (err) {
    return '(lookup failed: ' + cleanErrorMessage_(err) + ')';
  }
}

function getOAuthTokenDebugInfo_() {
  try {
    const response = UrlFetchApp.fetch(
      'https://www.googleapis.com/oauth2/v1/tokeninfo?access_token=' + encodeURIComponent(ScriptApp.getOAuthToken()),
      {muteHttpExceptions: true}
    );
    const code = response.getResponseCode();
    const text = response.getContentText();
    let parsed = null;

    try {
      parsed = JSON.parse(text);
    } catch (parseErr) {
      parsed = null;
    }

    if (code < 200 || code >= 300) {
      return {summary: 'ERROR HTTP ' + code + ': ' + text};
    }

    return {
      summary:
        'OK; scopes=' +
        (parsed && parsed.scope ? parsed.scope : '(unknown)') +
        '; audience=' +
        (parsed && (parsed.audience || parsed.issued_to) ? (parsed.audience || parsed.issued_to) : '(unknown)') +
        '; expiresIn=' +
        (parsed && parsed.expires_in ? parsed.expires_in : '(unknown)')
    };
  } catch (err) {
    return {summary: 'lookup failed: ' + cleanErrorMessage_(err)};
  }
}

function getYouTubeBrandTokenDebugInfo_(service) {
  try {
    const response = UrlFetchApp.fetch(
      'https://www.googleapis.com/oauth2/v1/tokeninfo?access_token=' + encodeURIComponent(service.getAccessToken()),
      {muteHttpExceptions: true}
    );
    const code = response.getResponseCode();
    const text = response.getContentText();
    let parsed = null;

    try {
      parsed = JSON.parse(text);
    } catch (parseErr) {
      parsed = null;
    }

    if (code < 200 || code >= 300) {
      return {summary: 'ERROR HTTP ' + code + ': ' + text};
    }

    return {
      summary:
        'OK; scopes=' +
        (parsed && parsed.scope ? parsed.scope : '(unknown)') +
        '; audience=' +
        (parsed && (parsed.audience || parsed.issued_to) ? (parsed.audience || parsed.issued_to) : '(unknown)') +
        '; expiresIn=' +
        (parsed && parsed.expires_in ? parsed.expires_in : '(unknown)')
    };
  } catch (err) {
    return {summary: 'lookup failed: ' + cleanErrorMessage_(err)};
  }
}

function getAuthorizedChannelDebugInfo_() {
  try {
    const response = fetchYouTubeApiJson_('channels', {
      part: 'id,snippet,status',
      mine: 'true',
      maxResults: '10'
    });
    if (response.error) {
      throw new Error(response.error);
    }

    const item = response.json && response.json.items && response.json.items.length ? response.json.items[0] : null;
    const itemCount = response.json && response.json.items ? response.json.items.length : 0;

    if (!item) {
      return {
        title: '(none)',
        id: '(none)',
        customUrl: '(none)',
        publishedAt: '(none)',
        privacyStatus: '(unknown)',
        isLinked: '(unknown)',
        longUploadsStatus: '(unknown)',
        itemCount: itemCount,
        lookupError: ''
      };
    }

    return {
      title: item.snippet && item.snippet.title ? item.snippet.title : '(none)',
      id: item.id || '(none)',
      customUrl: item.snippet && item.snippet.customUrl ? item.snippet.customUrl : '(none)',
      publishedAt: item.snippet && item.snippet.publishedAt ? item.snippet.publishedAt : '(none)',
      privacyStatus: item.status && item.status.privacyStatus ? item.status.privacyStatus : '(unknown)',
      isLinked: item.status && typeof item.status.isLinked === 'boolean' ? String(item.status.isLinked) : '(unknown)',
      longUploadsStatus:
        item.status && item.status.longUploadsStatus ? item.status.longUploadsStatus : '(unknown)',
      itemCount: itemCount,
      lookupError: ''
    };
  } catch (err) {
    return {
      title: '(none)',
      id: '(none)',
      customUrl: '(none)',
      publishedAt: '(none)',
      privacyStatus: '(unknown)',
      isLinked: '(unknown)',
      longUploadsStatus: '(unknown)',
      itemCount: 0,
      lookupError: cleanErrorMessage_(err)
    };
  }
}

function getAuthorizedChannelRawDebugInfo_() {
  try {
    const response = fetchYouTubeApiJson_('channels', {
      part: 'id,snippet,status',
      mine: 'true',
      maxResults: '10'
    });
    const item = response.json && response.json.items && response.json.items.length ? response.json.items[0] : null;
    const itemCount = response.json && response.json.items ? response.json.items.length : 0;

    return {
      httpStatus: response.httpStatus,
      itemCount: itemCount,
      title: item && item.snippet && item.snippet.title ? item.snippet.title : '(none)',
      id: item && item.id ? item.id : '(none)',
      customUrl: item && item.snippet && item.snippet.customUrl ? item.snippet.customUrl : '(none)',
      error: response.error || ''
    };
  } catch (err) {
    return {
      httpStatus: '(failed)',
      itemCount: 0,
      title: '(none)',
      id: '(none)',
      customUrl: '(none)',
      error: cleanErrorMessage_(err)
    };
  }
}

function getLiveBroadcastsRawDebugInfo_() {
  try {
    const response = fetchYouTubeApiJson_('liveBroadcasts', {
      part: 'id,snippet,status',
      mine: 'true',
      maxResults: '1',
      broadcastType: 'all'
    });
    const itemCount = response.json && response.json.items ? response.json.items.length : 0;

    return {
      itemCount: itemCount,
      error: response.error || ''
    };
  } catch (err) {
    return {
      itemCount: 0,
      error: cleanErrorMessage_(err)
    };
  }
}

function fetchYouTubeApiJson_(resourcePath, params) {
  return requestYouTubeApiJson_(resourcePath, params, 'get');
}

function requestYouTubeApiJson_(resourcePath, params, method, body) {
  const safeParams = params || {};
  const query = Object.keys(safeParams)
    .map(function(key) {
      return encodeURIComponent(key) + '=' + encodeURIComponent(safeParams[key]);
    })
    .join('&');
  const url = 'https://www.googleapis.com/youtube/v3/' + resourcePath + (query ? '?' + query : '');
  const options = {
    method: method || 'get',
    headers: {
      Authorization: 'Bearer ' + getYouTubeBrandAccessToken_()
    },
    muteHttpExceptions: true
  };

  if (body) {
    options.contentType = 'application/json';
    options.payload = JSON.stringify(body);
  }

  const response = UrlFetchApp.fetch(url, options);
  const httpStatus = response.getResponseCode();
  const text = response.getContentText();
  let json = null;

  try {
    json = JSON.parse(text);
  } catch (err) {
    json = null;
  }

  if (httpStatus < 200 || httpStatus >= 300) {
    return {
      httpStatus: httpStatus,
      json: json,
      error:
        'HTTP ' +
        httpStatus +
        ': ' +
        (json && json.error && json.error.message ? json.error.message : text)
    };
  }

  return {
    httpStatus: httpStatus,
    json: json,
    error: ''
  };
}

function assertYouTubeApiSuccess_(response, operationName) {
  if (response.error) {
    throw new Error(operationName + ' failed: ' + response.error);
  }

  if (!response.json) {
    throw new Error(operationName + ' returned an empty or non-JSON response.');
  }
}

function appendAuthorizedChannelDebugToMessage_(message) {
  try {
    const channel = getAuthorizedChannelDebugInfo_();
    return (
      message +
      ' | effectiveUser=' +
      getSafeEmail_(Session.getEffectiveUser) +
      ' | authorizedChannelTitle=' +
      channel.title +
      ' | authorizedChannelId=' +
      channel.id +
      ' | authorizedCustomUrl=' +
      channel.customUrl +
      ' | brandChannelItemCount=' +
      channel.itemCount
    );
  } catch (debugErr) {
    return message + ' | authorizedChannelLookupFailed=' + cleanErrorMessage_(debugErr);
  }
}

function applyVideoDefaults_(videoId, rowData, privacyStatus) {
  const response = fetchYouTubeApiJson_('videos', {part: 'snippet,status', id: videoId});
  assertYouTubeApiSuccess_(response, 'videos.list');
  const item = response.json && response.json.items && response.json.items.length ? response.json.items[0] : null;

  if (!item || !item.snippet) {
    throw new Error('Created broadcast video metadata could not be loaded.');
  }

  const snippet = {
    title: rowData.title,
    description: rowData.description,
    categoryId: YT_LIVE_CONFIG.VIDEO_CATEGORY_ID,
    tags: YT_LIVE_CONFIG.VIDEO_TAGS.slice()
  };

  if (item.snippet.defaultLanguage) {
    snippet.defaultLanguage = item.snippet.defaultLanguage;
  }

  if (item.snippet.defaultAudioLanguage) {
    snippet.defaultAudioLanguage = item.snippet.defaultAudioLanguage;
  }

  const status = {
    privacyStatus: privacyStatus || (item.status && item.status.privacyStatus) || 'unlisted',
    selfDeclaredMadeForKids: false
  };

  if (item.status && typeof item.status.license !== 'undefined') {
    status.license = item.status.license;
  }

  if (item.status && typeof item.status.embeddable !== 'undefined') {
    status.embeddable = item.status.embeddable;
  }

  if (item.status && typeof item.status.publicStatsViewable !== 'undefined') {
    status.publicStatsViewable = item.status.publicStatsViewable;
  }

  if (item.status && typeof item.status.containsSyntheticMedia !== 'undefined') {
    status.containsSyntheticMedia = item.status.containsSyntheticMedia;
  }

  if (item.status && item.status.publishAt) {
    status.publishAt = item.status.publishAt;
  }

  const updateResponse = requestYouTubeApiJson_(
    'videos',
    {part: 'snippet,status'},
    'put',
    {
      id: videoId,
      snippet: snippet,
      status: status
    }
  );
  assertYouTubeApiSuccess_(updateResponse, 'videos.update');
}

function applyThumbnailIfPresent_(videoId, thumbnailUrl) {
  if (!thumbnailUrl) {
    return;
  }

  let blob = getThumbnailBlob_(thumbnailUrl);
  if (!blob || !blob.getBytes || blob.getBytes().length === 0) {
    throw new Error('thumbnail source returned an empty body');
  }

  blob = normalizeThumbnailBlob_(blob, thumbnailUrl);
  assertThumbnailSize_(blob);
  uploadThumbnailViaHttp_(videoId, blob);
  verifyCustomThumbnailSet_(videoId);
}

function getThumbnailBlob_(thumbnailUrl) {
  const response = UrlFetchApp.fetch(thumbnailUrl, {
    followRedirects: true,
    muteHttpExceptions: true
  });
  const responseCode = response.getResponseCode();

  if (responseCode < 200 || responseCode >= 300) {
    throw new Error('thumbnail URL fetch failed with HTTP ' + responseCode);
  }

  return response.getBlob();
}

function normalizeThumbnailBlob_(blob, thumbnailUrl) {
  const contentType = String(blob.getContentType() || '').toLowerCase();

  if (
    contentType === 'image/jpeg' ||
    contentType === 'image/jpg' ||
    contentType === 'image/png' ||
    contentType === 'application/octet-stream'
  ) {
    return ensureThumbnailBlobName_(blob, thumbnailUrl, contentType);
  }

  const extension = inferThumbnailExtension_(thumbnailUrl);
  if (extension === 'jpg' || extension === 'jpeg') {
    return ensureThumbnailBlobName_(blob.setContentType('image/jpeg'), thumbnailUrl, 'image/jpeg');
  }

  if (extension === 'png') {
    return ensureThumbnailBlobName_(blob.setContentType('image/png'), thumbnailUrl, 'image/png');
  }

  throw new Error('thumbnail image must be JPG, JPEG, or PNG');
}

function ensureThumbnailBlobName_(blob, thumbnailUrl, contentType) {
  const currentName = blob.getName ? blob.getName() : '';
  if (currentName) {
    return blob;
  }

  const extension = inferThumbnailExtension_(thumbnailUrl) || (contentType === 'image/png' ? 'png' : 'jpg');
  return blob.setName('thumbnail.' + extension);
}

function inferThumbnailExtension_(thumbnailUrl) {
  const match = String(thumbnailUrl || '').match(/\.([a-zA-Z0-9]+)(?:$|[?#])/);
  return match && match[1] ? match[1].toLowerCase() : '';
}

function assertThumbnailSize_(blob) {
  const bytes = blob && blob.getBytes ? blob.getBytes().length : 0;
  const maxBytes = 2 * 1024 * 1024;
  if (bytes > maxBytes) {
    throw new Error('thumbnail image exceeds 2MB');
  }
}

function uploadThumbnailViaHttp_(videoId, blob) {
  const url = 'https://www.googleapis.com/upload/youtube/v3/thumbnails/set?videoId=' + encodeURIComponent(videoId);
  const response = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: blob.getContentType(),
    payload: blob.getBytes(),
    headers: {
      Authorization: 'Bearer ' + getYouTubeBrandAccessToken_()
    },
    muteHttpExceptions: true
  });

  const responseCode = response.getResponseCode();
  const responseText = response.getContentText();

  if (responseCode < 200 || responseCode >= 300) {
    throw new Error('thumbnail upload failed with HTTP ' + responseCode + ': ' + responseText);
  }

  let parsed;
  try {
    parsed = JSON.parse(responseText);
  } catch (err) {
    throw new Error('thumbnail upload returned a non-JSON response');
  }

  if (!parsed || !parsed.items || !parsed.items.length) {
    throw new Error('thumbnail upload response did not include thumbnail items');
  }
}

function verifyCustomThumbnailSet_(videoId) {
  const response = fetchYouTubeApiJson_('videos', {part: 'contentDetails', id: videoId});
  assertYouTubeApiSuccess_(response, 'videos.list(contentDetails)');
  const item = response.json && response.json.items && response.json.items.length ? response.json.items[0] : null;

  if (!item) {
    throw new Error('thumbnail verification failed: video not found');
  }

  const hasCustomThumbnail =
    item.contentDetails && typeof item.contentDetails.hasCustomThumbnail === 'boolean'
      ? item.contentDetails.hasCustomThumbnail
      : false;

  if (!hasCustomThumbnail) {
    throw new Error('thumbnail upload completed but YouTube has not marked a custom thumbnail yet');
  }
}

function getLiveBroadcastById_(broadcastId) {
  const response = fetchYouTubeApiJson_('liveBroadcasts', {part: 'id,snippet,status,contentDetails', id: broadcastId});
  assertYouTubeApiSuccess_(response, 'liveBroadcasts.list');
  const item = response.json && response.json.items && response.json.items.length ? response.json.items[0] : null;

  if (!item) {
    throw new Error('Broadcast not found: ' + broadcastId);
  }

  return item;
}

function buildUpdatedBroadcastSnippet_(currentSnippet, rowData) {
  const snippet = {
    title: rowData.title,
    description: rowData.description,
    scheduledStartTime: rowData.startAt.toISOString()
  };

  if (currentSnippet.scheduledEndTime) {
    snippet.scheduledEndTime = currentSnippet.scheduledEndTime;
  }

  return snippet;
}

function getCurrentBroadcastPrivacy_(broadcast) {
  if (broadcast && broadcast.status && broadcast.status.privacyStatus) {
    return broadcast.status.privacyStatus;
  }

  return 'unlisted';
}

function resolveBroadcastIdForRow_(sheet, row, headerMap) {
  const directId = getOptionalCellDisplayValue_(sheet, row, headerMap.BROADCAST_ID);
  if (directId) {
    return directId;
  }

  const watchUrl = getOptionalCellDisplayValue_(sheet, row, headerMap.WATCH_URL);
  if (!watchUrl) {
    return '';
  }

  return extractVideoIdFromValue_(watchUrl);
}

function extractVideoIdFromValue_(value) {
  const text = String(value || '').trim();
  if (!text) {
    return '';
  }

  const match = text.match(/[?&]v=([^&#]+)/);
  if (match && match[1]) {
    return match[1];
  }

  if (/^[A-Za-z0-9_-]+$/.test(text)) {
    return text;
  }

  return '';
}
