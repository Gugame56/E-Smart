/**
 * RPC Bridge for Vercel Frontend -> Google Apps Script Backend
 * Allows the Vercel /api/gas proxy to invoke public Apps Script functions via POST JSON.
 */

var RPC_BLOCKED_FUNCTIONS_ = {
  doGet: true,
  doPost: true,
  authorize: true,
  START_HERE_AUTHORIZE: true,
  setVercelBridgeSecret: true,
  executeCloneESmartOffice_: true
};

function rpcJsonResponse_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Optional one-time helper: run once from Apps Script Editor to store GAS_API_SECRET.
 * Example: setVercelBridgeSecret('your-long-random-secret')
 */
function setVercelBridgeSecret(secret) {
  var value = String(secret || '').trim();
  if (!value) {
    throw new Error('Secret must be a non-empty string.');
  }
  PropertiesService.getScriptProperties().setProperty('GAS_API_SECRET', value);
  return { ok: true, message: 'GAS_API_SECRET saved in Script Properties.' };
}

function doPost(e) {
  try {
    var rawBody = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var payload = JSON.parse(rawBody);

    var expectedSecret = PropertiesService.getScriptProperties().getProperty('GAS_API_SECRET');
    if (!expectedSecret) {
      return rpcJsonResponse_({
        ok: false,
        error: 'GAS_API_SECRET is not configured in Apps Script Script Properties.'
      });
    }

    if (String(payload.secret || '') !== String(expectedSecret)) {
      return rpcJsonResponse_({
        ok: false,
        error: 'Unauthorized: invalid GAS_API_SECRET.'
      });
    }

    var fnName = typeof payload.fn === 'string' ? payload.fn.trim() : '';
    if (!fnName || RPC_BLOCKED_FUNCTIONS_[fnName] || fnName.indexOf('_') === 0 || fnName.slice(-1) === '_') {
      return rpcJsonResponse_({
        ok: false,
        error: 'Function is not allowed: ' + fnName
      });
    }

    var targetFn = globalThis[fnName];
    if (typeof targetFn !== 'function') {
      return rpcJsonResponse_({
        ok: false,
        error: 'Function not found: ' + fnName
      });
    }

    var args = Array.isArray(payload.args) ? payload.args : [];
    var result = targetFn.apply(null, args);

    return rpcJsonResponse_({
      ok: true,
      result: result === undefined ? null : result
    });
  } catch (err) {
    return rpcJsonResponse_({
      ok: false,
      error: (err && err.message) ? err.message : String(err)
    });
  }
}
