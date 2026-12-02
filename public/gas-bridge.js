(function () {
  if (window.google && window.google.script && window.google.script.run) {
    return;
  }

  function serializeForm(form) {
    const data = {};
    const fd = new FormData(form);
    for (const [key, value] of fd.entries()) {
      const normalized = value instanceof File ? value.name : value;
      if (Object.prototype.hasOwnProperty.call(data, key)) {
        if (Array.isArray(data[key])) {
          data[key].push(normalized);
        } else {
          data[key] = [data[key], normalized];
        }
      } else {
        data[key] = normalized;
      }
    }
    return data;
  }

  function serializeArgs(args) {
    return args.map(function (arg) {
      if (typeof HTMLFormElement !== 'undefined' && arg instanceof HTMLFormElement) {
        return serializeForm(arg);
      }
      return arg === undefined ? null : arg;
    });
  }

  function invokeGasFunction(fnName, args, opts) {
    return fetch('/api/gas', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        fn: fnName,
        args: serializeArgs(args)
      })
    })
      .then(function (response) {
        return response.text().then(function (text) {
          let parsed = null;
          try {
            parsed = text ? JSON.parse(text) : null;
          } catch (e) {
            throw new Error('Invalid JSON response from /api/gas (HTTP ' + response.status + ')');
          }
          if (!response.ok || !parsed || parsed.ok === false) {
            const msg = (parsed && parsed.error) || ('GAS proxy error (HTTP ' + response.status + ')');
            throw new Error(msg);
          }
          return parsed.result;
        });
      })
      .then(function (result) {
        if (typeof opts.onSuccess === 'function') {
          opts.onSuccess(result, opts.userObject);
        }
        return result;
      })
      .catch(function (err) {
        if (typeof opts.onFailure === 'function') {
          opts.onFailure(err, opts.userObject);
          return undefined;
        }
        console.error('[gas-bridge] Unhandled error in ' + fnName + ':', err);
        throw err;
      });
  }

  function createRunner(opts) {
    const config = opts || {};
    return new Proxy(
      {},
      {
        get: function (_target, prop) {
          if (typeof prop === 'symbol' || prop === 'then' || prop === 'catch' || prop === 'finally' || prop === 'toJSON') {
            return undefined;
          }
          if (prop === 'withSuccessHandler') {
            return function (fn) {
              return createRunner({
                onSuccess: fn,
                onFailure: config.onFailure,
                userObject: config.userObject
              });
            };
          }
          if (prop === 'withFailureHandler') {
            return function (fn) {
              return createRunner({
                onSuccess: config.onSuccess,
                onFailure: fn,
                userObject: config.userObject
              });
            };
          }
          if (prop === 'withUserObject') {
            return function (obj) {
              return createRunner({
                onSuccess: config.onSuccess,
                onFailure: config.onFailure,
                userObject: obj
              });
            };
          }
          return function () {
            const args = Array.prototype.slice.call(arguments);
            return invokeGasFunction(prop, args, config);
          };
        }
      }
    );
  }

  function buildLocationObject() {
    const searchParams = new URLSearchParams(window.location.search);
    const parameter = {};
    const parameters = {};
    searchParams.forEach(function (val, key) {
      if (!Object.prototype.hasOwnProperty.call(parameter, key)) {
        parameter[key] = val;
      }
      if (!Object.prototype.hasOwnProperty.call(parameters, key)) {
        parameters[key] = [];
      }
      parameters[key].push(val);
    });
    return {
      hash: (window.location.hash || '').replace(/^#/, ''),
      parameter: parameter,
      parameters: parameters
    };
  }

  function buildHistoryUrl(params, hash) {
    const url = new URL(window.location.href);
    if (params && typeof params === 'object') {
      url.search = '';
      Object.keys(params).forEach(function (key) {
        const val = params[key];
        if (Array.isArray(val)) {
          val.forEach(function (item) {
            if (item !== undefined && item !== null) url.searchParams.append(key, String(item));
          });
        } else if (val !== undefined && val !== null) {
          url.searchParams.set(key, String(val));
        }
      });
    }
    if (typeof hash === 'string') {
      url.hash = hash ? (hash.charAt(0) === '#' ? hash : '#' + hash) : '';
    }
    return url.pathname + url.search + url.hash;
  }

  let historyChangeHandler = null;
  window.addEventListener('popstate', function (event) {
    if (typeof historyChangeHandler === 'function') {
      historyChangeHandler({
        state: event.state,
        location: buildLocationObject()
      });
    }
  });

  window.google = window.google || {};
  window.google.script = {
    run: createRunner({}),
    url: {
      getLocation: function (callback) {
        if (typeof callback !== 'function') return;
        Promise.resolve().then(function () {
          callback(buildLocationObject());
        });
      }
    },
    history: {
      push: function (stateObject, params, hash) {
        window.history.pushState(stateObject === undefined ? null : stateObject, '', buildHistoryUrl(params, hash));
      },
      replace: function (stateObject, params, hash) {
        window.history.replaceState(stateObject === undefined ? null : stateObject, '', buildHistoryUrl(params, hash));
      },
      setChangeHandler: function (callback) {
        historyChangeHandler = typeof callback === 'function' ? callback : null;
      }
    }
  };
})();
