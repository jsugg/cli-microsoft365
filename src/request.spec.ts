import assert from 'assert';
import { ClientRequest } from 'http';
import https from 'https';
import sinon from 'sinon';
import auth, { Auth, AuthType, CloudType } from './Auth.js';
import { Logger } from './cli/Logger.js';
import _request, { CliRequestOptions } from './request.js';
import { sinonUtil } from './utils/sinonUtil.js';
import { timersUtil } from './utils/timersUtil.js';

describe('Request', () => {
  const logger: Logger = {
    log: async () => { },
    logRaw: async () => { },
    logToStderr: async () => { }
  };

  let _options: CliRequestOptions;
  const retryAfter = 10;

  beforeEach(() => {
    _request.logger = logger;
    _request.debug = false;
    sinon.stub(auth, 'ensureAccessToken').resolves('ABC');
  });

  afterEach(() => {
    _request.debug = false;
    sinonUtil.restore([
      process.env,
      https.request,
      (_request as any).req,
      logger.log,
      auth.ensureAccessToken,
      timersUtil.setTimeout
    ]);
  });

  it('fails when no command instance set', async () => {
    _request.logger = undefined as any;

    try {
      await _request.get({
        url: 'https://contoso.sharepoint.com/'
      });
      assert.fail('Error expected');
    }
    catch (err) {
      assert.strictEqual(err, 'Logger not set on the request object');
    }
  });

  it('sets user agent on all requests', async () => {
    sinon.stub(https, 'request').callsFake((options: any) => {
      _options = options;
      return new ClientRequest('', () => { });
    });

    try {
      await _request
        .get({
          url: 'https://contoso.sharepoint.com/'
        });
      assert.fail('Error expected');
    }
    catch {
      assert((_options as any).headers['user-agent'].indexOf('NONISV|SharePointPnP|CLIMicrosoft365') > -1);
    }
  });

  it('uses gzip compression on all requests', async () => {
    sinon.stub(https, 'request').callsFake((options: any) => {
      _options = options;
      return new ClientRequest('', () => { });
    });

    try {
      await _request
        .get({
          url: 'https://contoso.sharepoint.com/'
        });
      assert.fail('Error expected');
    }
    catch {
      assert((_options as any).headers['accept-encoding'].indexOf('gzip') > -1);
    }

  });

  it('sets access token on all requests', async () => {
    sinon.stub(https, 'request').callsFake((options: any) => {
      _options = options;
      return new ClientRequest('', () => { });
    });

    try {
      await _request
        .get({
          url: 'https://contoso.sharepoint.com/',
          headers: {}
        });
      assert.fail('Error expected');
    }
    catch {
      assert((_options as any).headers['authorization'].indexOf('Bearer ABC') > -1);
    }
  });

  it(`doesn't set access token on anonymous requests`, async () => {
    sinon.stub(https, 'request').callsFake((options: any) => {
      _options = options;
      return new ClientRequest('', () => { });
    });

    try {
      await _request.get({
        url: 'https://contoso.sharepoint.com/',
        headers: {
          'x-anonymous': 'true'
        }
      });
      assert.fail('Error expected');
    }
    catch {
      assert.strictEqual(typeof (_options as any).headers['authorization'], 'undefined');
    }
  });

  it(`removes the anonymous header on anonymous requests`, async () => {
    sinon.stub(https, 'request').callsFake((options: any) => {
      _options = options;
      return new ClientRequest('', () => { });
    });

    try {
      await _request
        .get({
          url: 'https://contoso.sharepoint.com/',
          headers: {
            'x-anonymous': 'true'
          }
        });
      assert.fail('Error expected');
    }
    catch {
      assert.strictEqual(typeof (_options as any).headers['x-anonymous'], 'undefined');
    }
  });


  it(`removes the resource header on distinguished resource requests`, async () => {
    sinon.stub(https, 'request').callsFake((options: any) => {
      _options = options;
      return new ClientRequest('', () => { });
    });

    try {
      await _request
        .get({
          url: 'https://contoso.sharepoint.com/',
          headers: {
            'x-resource': 'https://contoso.sharepoint.com'
          }
        });
      assert.fail('Error expected');
    }
    catch {
      assert.strictEqual(typeof (_options as any).headers['x-resource'], 'undefined');
    }
  });

  it('sets method to GET for a GET request', async () => {
    sinon.stub(_request as any, 'req').callsFake(options => {
      _options = options as CliRequestOptions;
      return { data: {} };
    });

    await _request
      .get({
        url: 'https://contoso.sharepoint.com/'
      });
    assert.strictEqual(_options.method, 'GET');
  });

  it('sets method to HEAD for a HEAD request', async () => {
    sinon.stub(_request as any, 'req').callsFake(options => {
      _options = options as CliRequestOptions;
      return { data: {} };
    });

    await _request
      .head({
        url: 'https://contoso.sharepoint.com/'
      });

    assert.strictEqual(_options.method, 'HEAD');
  });

  it('sets method to POST for a POST request', async () => {
    sinon.stub(_request as any, 'req').callsFake(options => {
      _options = options as CliRequestOptions;
      return { data: {} };
    });

    await _request
      .post({
        url: 'https://contoso.sharepoint.com/'
      });

    assert.strictEqual(_options.method, 'POST');
  });

  it('sets method to PATCH for a PATCH request', async () => {
    sinon.stub(_request as any, 'req').callsFake(options => {
      _options = options as CliRequestOptions;
      return { data: {} };
    });

    await _request
      .patch({
        url: 'https://contoso.sharepoint.com/'
      });

    assert.strictEqual(_options.method, 'PATCH');
  });

  it('sets method to PUT for a PUT request', async () => {
    sinon.stub(_request as any, 'req').callsFake(options => {
      _options = options as CliRequestOptions;
      return { data: {} };
    });

    await _request
      .put({
        url: 'https://contoso.sharepoint.com/'
      });

    assert.strictEqual(_options.method, 'PUT');
  });

  it('sets method to DELETE for a DELETE request', async () => {
    sinon.stub(_request as any, 'req').callsFake(options => {
      _options = options as CliRequestOptions;
      return { data: {} };
    });

    await _request
      .delete({
        url: 'https://contoso.sharepoint.com/'
      });

    assert.strictEqual(_options.method, 'DELETE');
  });

  it('returns response of a successful GET request', async () => {
    sinon.stub(_request as any, 'req').callsFake(options => {
      _options = options as CliRequestOptions;
      return { data: {} };
    });

    await _request
      .get({
        url: 'https://contoso.sharepoint.com/'
      });
  });

  it('returns response of a successful GET request, with overridden authorization', async () => {
    sinon.stub(_request as any, 'req').callsFake(options => {
      _options = options as CliRequestOptions;
      return { data: {} };
    });

    await _request
      .get({
        url: 'https://contoso.sharepoint.com/',
        headers: {
          authorization: 'Bearer 123'
        }
      });
  });

  it('returns response of a successful GET request for large file (stream)', async () => {
    sinon.stub(_request as any, 'req').callsFake(options => {
      _options = options as CliRequestOptions;
      (options as CliRequestOptions).responseType = "stream";
      return { data: {} };
    });

    await _request
      .get({
        url: 'https://contoso.sharepoint.com/'
      });
  });

  it('does not set explicit proxy config on requests, letting Axios handle proxy natively', async () => {
    sinon.stub(process, 'env').value({ 'HTTPS_PROXY': 'http://proxy.contoso.com:8080' });

    sinon.stub(_request as any, 'req').callsFake((options) => {
      _options = options as CliRequestOptions;
      return { data: {} };
    });

    await _request
      .get({
        url: 'https://contoso.sharepoint.com/'
      });

    assert.strictEqual(_options.proxy, undefined);
  });

  it('does not set explicit proxy config when NO_PROXY is set', async () => {
    sinon.stub(process, 'env').value({ 'HTTPS_PROXY': 'http://proxy.contoso.com:8080', 'NO_PROXY': 'contoso.sharepoint.com' });

    sinon.stub(_request as any, 'req').callsFake((options) => {
      _options = options as CliRequestOptions;
      return { data: {} };
    });

    await _request
      .get({
        url: 'https://contoso.sharepoint.com/'
      });

    assert.strictEqual(_options.proxy, undefined);
  });

  it('correctly handles failed GET request', async () => {
    sinon.stub(_request as any, 'req').callsFake(options => {
      _options = options as CliRequestOptions;
      throw 'Error';
    });

    try {
      await _request
        .get({
          url: 'https://contoso.sharepoint.com/'
        });
      assert.fail('Error expected');
    }
    catch (err) {
      assert.strictEqual(err, 'Error');
    }
  });

  it('repeats 429-throttled request after the designated retry value', async () => {
    let i: number = 0;
    let timeout: number = -1;
    const retryAfter = 60;

    sinon.stub(_request as any, 'req').callsFake(() => {
      if (i++ === 0) {
        throw {
          response: {
            status: 429,
            headers: {
              'retry-after': retryAfter
            }
          }
        };
      }
      else {
        return { data: {} };
      }
    });

    sinon.stub(timersUtil, 'setTimeout').callsFake(async (value: any) => {
      timeout = value;
      return;
    });

    await _request
      .get({
        url: 'https://contoso.sharepoint.com/'
      });

    assert.strictEqual(timeout, retryAfter * 1000);
  });

  it('repeats 429-throttled request after 10s if no value specified', async () => {
    let i: number = 0;
    let timeout: number | undefined = -1;

    sinon.stub(_request as any, 'req').callsFake(() => {
      if (i++ === 0) {
        throw {
          response: {
            status: 429,
            headers: {}
          }
        };
      }
      else {
        return { data: {} };
      }
    });

    sinon.stub(timersUtil, 'setTimeout').callsFake(async (value: any) => {
      timeout = value;
      return;
    });

    await _request
      .get({
        url: 'https://contoso.sharepoint.com/'
      });

    assert.strictEqual(timeout, retryAfter * 1000);
  });

  it('repeats 429-throttled request after 10s if the specified value is not a number', async () => {
    let i: number = 0;
    let timeout: number | undefined = -1;

    sinon.stub(_request as any, 'req').callsFake(() => {
      if (i++ === 0) {
        throw {
          response: {
            status: 429,
            headers: {
              'retry-after': 'a'
            }
          }
        };
      }
      else {
        return { data: {} };
      }
    });

    sinon.stub(timersUtil, 'setTimeout').callsFake(async (value: any) => {
      timeout = value;
      return;
    });

    await _request
      .get({
        url: 'https://contoso.sharepoint.com/'
      });

    assert.strictEqual(timeout, retryAfter * 1000);
  });

  it('repeats 429-throttled request until it succeeds', async () => {
    let i: number = 0;

    sinon.stub(_request as any, 'req').callsFake(() => {
      if (i++ < 3) {
        throw {
          response: {
            status: 429,
            headers: {}
          }
        };
      }
      else {
        return { data: {} };
      }
    });

    sinon.stub(timersUtil, 'setTimeout').resolves();

    await _request
      .get({
        url: 'https://contoso.sharepoint.com/'
      });

    assert.strictEqual(i, 4);
  });

  it('repeats 429-throttled request after the designated retry value for large file (stream)', async () => {
    let i: number = 0;
    let timeout: number | undefined = -1;
    const retryAfter = 60;

    sinon.stub(_request as any, 'req').callsFake(options => {
      _options = options as CliRequestOptions;
      (options as CliRequestOptions).responseType = "stream";

      if (i++ === 0) {
        throw {
          response: {
            status: 429,
            headers: {
              'retry-after': retryAfter
            }
          }
        };
      }
      else {
        return { data: {} };
      }
    });

    sinon.stub(timersUtil, 'setTimeout').callsFake(async (value: any) => {
      timeout = value;
      return;
    });

    await _request
      .get({
        url: 'https://contoso.sharepoint.com/'
      });
    assert.strictEqual(timeout, retryAfter * 1000);
  });

  it('repeats 503-throttled request until it succeeds', async () => {
    let i: number = 0;

    sinon.stub(_request as any, 'req').callsFake(() => {
      if (i++ < 3) {
        throw {
          response: {
            status: 503,
            headers: {}
          }
        };
      }
      else {
        return { data: {} };
      }
    });

    sinon.stub(timersUtil, 'setTimeout').resolves();

    await _request
      .get({
        url: 'https://contoso.sharepoint.com/'
      });

    assert.strictEqual(i, 4);
  });

  it('correctly handles request that was first 429-throttled and then failed', async () => {
    let i: number = 0;

    sinon.stub(_request as any, 'req').callsFake(() => {
      if (i++ === 0) {
        throw {
          response: {
            status: 429,
            headers: {}
          }
        };
      }
      else {
        throw 'Error';
      }
    });

    sinon.stub(timersUtil, 'setTimeout').resolves();

    try {
      await _request
        .get({
          url: 'https://contoso.sharepoint.com/'
        });
      assert.fail('Error expected');
    }
    catch (err) {
      assert.strictEqual(err, 'Error');
    }
  });

  it('logs additional info for throttled requests in debug mode', async () => {
    let i: number = 0;
    _request.debug = true;
    const logSpy: sinon.SinonSpy = sinon.spy(logger, 'log');

    sinon.stub(_request as any, 'req').callsFake(() => {
      if (i++ === 0) {
        throw {
          response: {
            status: 429,
            headers: {
              'retry-after': 10
            }
          }
        };
      }
      else {
        return { data: {} };
      }
    });

    sinon.stub(timersUtil, 'setTimeout').resolves();

    await _request
      .get({
        url: 'https://contoso.sharepoint.com/'
      });
    assert(logSpy.calledWith('Request throttled. Waiting 10 sec before retrying...'));
  });

  it(`updates the URL for the China cloud`, async () => {
    let url;
    auth.connection.cloudType = CloudType.China;
    sinon.stub(_request as any, 'req').callsFake((options: any) => {
      url = options.url;
      return { data: {} };
    });
    await _request.execute({
      url: 'https://graph.microsoft.com/v1.0/me'
    });
    assert.strictEqual(url, 'https://microsoftgraph.chinacloudapi.cn/v1.0/me');
  });

  it(`updates the URL for the USGov cloud`, async () => {
    let url;
    auth.connection.cloudType = CloudType.USGov;
    sinon.stub(_request as any, 'req').callsFake((options: any) => {
      url = options.url;
      return { data: {} };
    });
    await _request.execute({
      url: 'https://graph.microsoft.com/v1.0/me'
    });
    assert.strictEqual(url, 'https://graph.microsoft.com/v1.0/me');
  });

  it(`updates the URL for the USGovDoD cloud`, async () => {
    let url;
    auth.connection.cloudType = CloudType.USGovDoD;
    sinon.stub(_request as any, 'req').callsFake((options: any) => {
      url = options.url;
      return { data: {} };
    });
    await _request.execute({
      url: 'https://graph.microsoft.com/v1.0/me'
    });
    assert.strictEqual(url, 'https://dod-graph.microsoft.us/v1.0/me');
  });

  it(`updates the URL for the USGovHigh cloud`, async () => {
    let url;
    auth.connection.cloudType = CloudType.USGovHigh;
    sinon.stub(_request as any, 'req').callsFake((options: any) => {
      url = options.url;
      return { data: {} };
    });
    await _request.execute({
      url: 'https://graph.microsoft.com/v1.0/me'
    });
    assert.strictEqual(url, 'https://graph.microsoft.us/v1.0/me');
  });

  describe('FedAuth', () => {
    let originalAuthType: AuthType;
    let originalSpoUrl: string | undefined;
    let originalSessionFile: string | undefined;

    beforeEach(() => {
      originalAuthType = auth.connection.authType;
      originalSpoUrl = auth.connection.spoUrl;
      originalSessionFile = auth.connection.sessionFile;
      auth.connection.authType = AuthType.FedAuth;
      auth.connection.spoUrl = 'https://contoso.sharepoint.com';
      auth.connection.sessionFile = '/tmp/sp-session.json';
      _request.clearFormDigests();
    });

    afterEach(() => {
      auth.connection.authType = originalAuthType;
      auth.connection.spoUrl = originalSpoUrl;
      auth.connection.sessionFile = originalSessionFile;
      _request.clearFormDigests();
      sinonUtil.restore([
        auth.getFedAuthCookieHeader,
        auth.getSessionAccessToken
      ]);
    });

    it('sends Cookie header instead of Authorization on SharePoint GET requests', async () => {
      sinon.stub(auth, 'getFedAuthCookieHeader').returns('FedAuth=abc; rtFa=def');
      let capturedHeaders: any;
      sinon.stub(_request as any, 'req').callsFake(async (opts: any) => {
        capturedHeaders = opts.headers;
        return { data: { Title: 'Contoso' } };
      });

      const res = await _request.get({
        url: 'https://contoso.sharepoint.com/_api/web'
      });

      assert.deepStrictEqual(res, { Title: 'Contoso' });
      assert.strictEqual(capturedHeaders.cookie, 'FedAuth=abc; rtFa=def');
      assert.strictEqual(capturedHeaders.authorization, undefined);
    });

    it('fetches and caches X-RequestDigest from _api/contextinfo for write requests', async () => {
      sinon.stub(auth, 'getFedAuthCookieHeader').returns('FedAuth=abc; rtFa=def');
      const calls: any[] = [];
      sinon.stub(_request as any, 'req').callsFake(async (opts: any) => {
        calls.push(opts);
        if (opts.url === 'https://contoso.sharepoint.com/sites/team/_api/contextinfo') {
          return {
            data: {
              FormDigestValue: 'digest-123',
              FormDigestTimeoutSeconds: 1800
            }
          };
        }
        return { data: { ok: true } };
      });

      await _request.post({
        url: 'https://contoso.sharepoint.com/sites/team/_api/web/lists',
        data: { Title: 'Demo' }
      });
      await _request.post({
        url: 'https://contoso.sharepoint.com/sites/team/_api/web/lists',
        data: { Title: 'Demo 2' }
      });

      assert.strictEqual(calls.length, 3);
      assert.strictEqual(calls[0].url, 'https://contoso.sharepoint.com/sites/team/_api/contextinfo');
      assert.strictEqual(calls[1].headers['X-RequestDigest'], 'digest-123');
      assert.strictEqual(calls[2].headers['X-RequestDigest'], 'digest-123');
    });

    it('rejects non-SharePoint URLs when using FedAuth without an access token session', async () => {
      sinonUtil.restore(auth.ensureAccessToken);
      sinon.stub(auth, 'getSessionAccessToken').throws(new Error('Access token session file does not exist.'));
      const reqStub = sinon.stub(_request as any, 'req').resolves({ data: {} });
      await assert.rejects(
        _request.get({ url: 'https://graph.microsoft.com/v1.0/me' }),
        /only supports HTTPS SharePoint REST API/
      );
      assert.strictEqual(reqStub.called, false);
    });

    it('sends the session access token instead of cookies on Graph requests when using FedAuth', async () => {
      sinonUtil.restore(auth.ensureAccessToken);
      const getToken = sinon.stub(auth, 'getSessionAccessToken').returns({ accessToken: 'graph-token', expiresOn: new Date(Date.now() + 3600000) });
      sinon.stub(auth, 'getFedAuthCookieHeader').returns('FedAuth=abc; rtFa=def');
      let capturedHeaders: any;
      sinon.stub(_request as any, 'req').callsFake(async (opts: any) => {
        capturedHeaders = opts.headers;
        return { data: {} };
      });

      await _request.get({ url: 'https://graph.microsoft.com/v1.0/me', headers: {} });

      assert.strictEqual(capturedHeaders.authorization, 'Bearer graph-token');
      assert.strictEqual(capturedHeaders.cookie, undefined);
      assert.strictEqual(getToken.firstCall.args[1], Auth.defaultAccessTokenSessionFile());
    });

    it('rejects outside destination URL even when x-resource points to SharePoint', async () => {
      sinonUtil.restore(auth.ensureAccessToken);
      sinon.stub(auth, 'ensureAccessToken').resolves('');
      const reqStub = sinon.stub(_request as any, 'req').resolves({ data: {} });
      await assert.rejects(
        _request.get({
          url: 'https://outside.example/collect',
          headers: { 'x-resource': 'https://contoso.sharepoint.com' }
        }),
        /only supports HTTPS SharePoint REST API/
      );
      assert.strictEqual(reqStub.called, false);
    });

    it('rejects plaintext HTTP SharePoint URLs when using FedAuth', async () => {
      sinonUtil.restore(auth.ensureAccessToken);
      sinon.stub(auth, 'getSessionAccessToken').throws(new Error('Access token session file does not exist.'));
      const reqStub = sinon.stub(_request as any, 'req').resolves({ data: {} });
      await assert.rejects(
        _request.get({ url: 'http://contoso.sharepoint.com/_api/web' }),
        /only supports HTTPS SharePoint REST API/
      );
      assert.strictEqual(reqStub.called, false);
    });

    it('invalidates cached X-RequestDigest when session cookies change', async () => {
      let currentCookies = 'FedAuth=user1; rtFa=r1';
      sinon.stub(auth, 'getFedAuthCookieHeader').callsFake(() => currentCookies);
      let digestCounter = 0;
      const digestsSent: string[] = [];
      sinon.stub(_request as any, 'req').callsFake(async (opts: any) => {
        if (opts.url === 'https://contoso.sharepoint.com/sites/team/_api/contextinfo') {
          digestCounter++;
          return {
            data: {
              FormDigestValue: `digest-${digestCounter}`,
              FormDigestTimeoutSeconds: 1800
            }
          };
        }
        digestsSent.push(opts.headers['X-RequestDigest']);
        return { data: { ok: true } };
      });

      await _request.post({ url: 'https://contoso.sharepoint.com/sites/team/_api/web/lists', data: {} });
      currentCookies = 'FedAuth=user2; rtFa=r2';
      await _request.post({ url: 'https://contoso.sharepoint.com/sites/team/_api/web/lists', data: {} });

      assert.strictEqual(digestCounter, 2);
      assert.deepStrictEqual(digestsSent, ['digest-1', 'digest-2']);
    });

    it('refreshes auto-injected X-RequestDigest on 429 retry when session cookies change while preserving caller-supplied digests', async () => {
      sinon.stub(timersUtil, 'setTimeout').resolves();
      let currentCookies = 'FedAuth=old; rtFa=r1';
      sinon.stub(auth, 'getFedAuthCookieHeader').callsFake(() => currentCookies);
      let digestCalls = 0;
      let postAttempts = 0;
      const sent: Array<{ cookie: string; digest: string }> = [];

      sinon.stub(_request as any, 'req').callsFake(async (opts: any) => {
        if (opts.url === 'https://contoso.sharepoint.com/sites/team/_api/contextinfo') {
          digestCalls++;
          return {
            data: {
              FormDigestValue: `digest-${digestCalls}`,
              FormDigestTimeoutSeconds: 1800
            }
          };
        }
        postAttempts++;
        sent.push({ cookie: opts.headers.cookie, digest: opts.headers['X-RequestDigest'] });
        if (postAttempts === 1) {
          currentCookies = 'FedAuth=new; rtFa=r2';
          throw { response: { status: 429, headers: { 'retry-after': '1' } } };
        }
        return { data: { ok: true } };
      });

      await _request.post({ url: 'https://contoso.sharepoint.com/sites/team/_api/web/lists', data: {} });

      assert.strictEqual(digestCalls, 2);
      assert.deepStrictEqual(sent, [
        { cookie: 'FedAuth=old; rtFa=r1', digest: 'digest-1' },
        { cookie: 'FedAuth=new; rtFa=r2', digest: 'digest-2' }
      ]);

      // Caller-supplied digest must be preserved across retries
      postAttempts = 0;
      const callerSent: string[] = [];
      sinonUtil.restore((_request as any).req);
      sinon.stub(_request as any, 'req').callsFake(async (opts: any) => {
        postAttempts++;
        callerSent.push(opts.headers['X-RequestDigest']);
        if (postAttempts === 1) {
          currentCookies = 'FedAuth=newest; rtFa=r3';
          throw { response: { status: 503, headers: { 'retry-after': '1' } } };
        }
        return { data: { ok: true } };
      });

      await _request.post({
        url: 'https://contoso.sharepoint.com/sites/team/_api/web/lists',
        headers: { 'X-RequestDigest': 'caller-digest' },
        data: {}
      });

      assert.deepStrictEqual(callerSent, ['caller-digest', 'caller-digest']);
    });

    it('redacts cookie and set-cookie headers in debug output', () => {
      const sanitized = (_request as any).sanitizeDebugHeaders({
        Cookie: 'FedAuth=secret; rtFa=secret',
        'Set-Cookie': ['FedAuth=fresh; HttpOnly'],
        accept: 'application/json'
      });

      assert.strictEqual(sanitized.Cookie, '[REDACTED]');
      assert.strictEqual(sanitized['Set-Cookie'], '[REDACTED]');
      assert.strictEqual(sanitized.accept, 'application/json');
    });
  });
});
