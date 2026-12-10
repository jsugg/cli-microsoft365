import Axios, { AxiosError, AxiosInstance, AxiosRequestConfig, AxiosResponse } from 'axios';
import crypto from 'crypto';
import { Stream } from 'stream';
import auth, { Auth, AuthType, CloudType } from './Auth.js';
import { Logger } from './cli/Logger.js';
import { app } from './utils/app.js';
import { formatting } from './utils/formatting.js';
import { timings } from './cli/timings.js';
import { timersUtil } from './utils/timersUtil.js';

export interface CliRequestOptions extends AxiosRequestConfig {
  fullResponse?: boolean;
}

class Request {
  private req: AxiosInstance;
  private _logger?: Logger;
  private _debug: boolean = false;
  private formDigests: Map<string, { value: string; expiresAt: number }> = new Map();
  private autoDigestOptions: WeakSet<object> = new WeakSet();

  public clearFormDigests(): void {
    this.formDigests.clear();
  }

  public set debug(debug: boolean) {
    // if the value to set is the same as current value return early to avoid
    // instantiating interceptors multiple times. This can happen when calling
    // one command from another
    if (this._debug === debug) {
      return;
    }

    this._debug = debug;

    if (this._debug) {
      this.req.interceptors.request.use(async config => {
        if (this._logger) {
          await this._logger.logToStderr('Request:');
          const properties: string[] = ['url', 'method', 'headers', 'responseType', 'decompress'];
          if (config.responseType !== 'stream') {
            properties.push('data');
          }
          const filtered = formatting.filterObject(config, properties);
          if (filtered.headers) {
            filtered.headers = this.sanitizeDebugHeaders(filtered.headers);
          }
          await this._logger.logToStderr(JSON.stringify(filtered, null, 2));
        }
        return config;
      });
      // since we're stubbing requests, response interceptor is never called in
      // tests, so let's exclude it from coverage
      /* c8 ignore next 32 */
      this.req.interceptors.response.use(async (response: AxiosResponse): Promise<AxiosResponse> => {
        if (this._logger) {
          await this._logger.logToStderr('Response:');
          const properties: string[] = ['status', 'statusText', 'headers'];
          if (response.headers['content-type'] &&
            response.headers['content-type'].toString().indexOf('json') > -1) {
            properties.push('data');
          }
          const filtered = formatting.filterObject(response, properties);
          if (filtered.headers) {
            filtered.headers = this.sanitizeDebugHeaders(filtered.headers);
          }
          await this._logger.logToStderr(JSON.stringify({
            url: response.config.url,
            ...filtered
          }, null, 2));
        }
        return response;
      }, async (error: AxiosError): Promise<void> => {
        if (this._logger) {
          const properties: string[] = ['status', 'statusText', 'headers'];
          await this._logger.logToStderr('Request error:');
          const filtered = formatting.filterObject(error.response, properties);
          if (filtered?.headers) {
            filtered.headers = this.sanitizeDebugHeaders(filtered.headers);
          }
          await this._logger.logToStderr(JSON.stringify({
            url: error.config?.url,
            ...filtered,
            error: (error as any).error
          }, null, 2));
        }
        throw error;
      });
    }
  }

  public get logger(): Logger | undefined {
    return this._logger;
  }

  public set logger(logger: Logger | undefined) {
    this._logger = logger;
  }

  constructor() {
    this.req = Axios.create({
      headers: {
        'user-agent': `NONISV|SharePointPnP|CLIMicrosoft365/${app.packageJson().version}`,
        'accept-encoding': 'gzip, deflate',
        'X-ClientService-ClientTag': `M365CLI:${app.packageJson().version}`
      },
      decompress: true,
      responseType: 'text',
      /* c8 ignore next */
      transformResponse: [data => data],
      maxBodyLength: Infinity,
      maxContentLength: Infinity
    });
    // since we're stubbing requests, request interceptor is never called in
    // tests, so let's exclude it from coverage
    /* c8 ignore next 7 */
    this.req.interceptors.request.use(config => {
      if (config.responseType === 'json') {
        config.transformResponse = Axios.defaults.transformResponse;
      }

      return config;
    });
    // since we're stubbing requests, response interceptor is never called in
    // tests, so let's exclude it from coverage
    /* c8 ignore next 15 */
    this.req.interceptors.response.use(
      (response: AxiosResponse) => response,
      (error: AxiosError<any>): void => {
        if (error &&
          error.response &&
          error.response.data &&
          !(error.response.data instanceof Stream)) {
          // move error details from response.data to error property to make
          // it compatible with our code
          (error as any).error = JSON.parse(JSON.stringify(error.response.data));
        }

        throw error;
      }
    );
  }

  public post<TResponse>(options: CliRequestOptions): Promise<TResponse> {
    options.method = 'POST';
    return this.execute(options);
  }

  public get<TResponse>(options: CliRequestOptions): Promise<TResponse> {
    options.method = 'GET';
    return this.execute(options);
  }

  public patch<TResponse>(options: CliRequestOptions): Promise<TResponse> {
    options.method = 'PATCH';
    return this.execute(options);
  }

  public put<TResponse>(options: CliRequestOptions): Promise<TResponse> {
    options.method = 'PUT';
    return this.execute(options);
  }

  public delete<TResponse>(options: CliRequestOptions): Promise<TResponse> {
    options.method = 'DELETE';
    return this.execute(options);
  }

  public head<TResponse>(options: CliRequestOptions): Promise<TResponse> {
    options.method = 'HEAD';
    return this.execute(options);
  }

  public async execute<TResponse>(options: CliRequestOptions): Promise<TResponse> {
    const start = process.hrtime.bigint();

    if (!this._logger) {
      throw 'Logger not set on the request object';
    }

    this.updateRequestForCloudType(options, auth.connection.cloudType);
    this.removeDoubleSlashes(options);

    try {
      const isAnonymous = Boolean(options.headers && options.headers['x-anonymous']);

      if (!isAnonymous && auth.connection.authType === AuthType.FedAuth && Auth.isSharePointUrl(options.url as string, auth.connection.spoUrl)) {
        const resourceUrl = options.headers && options.headers['x-resource'] ? options.headers['x-resource'] as string : undefined;
        if (resourceUrl && !Auth.isSharePointUrl(resourceUrl, auth.connection.spoUrl)) {
          throw new Error(`Authentication type 'fedAuth' only supports HTTPS SharePoint REST API (/_api/...) requests to the authenticated SharePoint origin and cannot be used with '${resourceUrl}'.`);
        }

        const cookieHeader = auth.getFedAuthCookieHeader();
        options.headers = options.headers || {};

        if (options.headers['x-resource']) {
          delete options.headers['x-resource'];
        }

        options.headers.cookie = cookieHeader;

        const method = (options.method || 'GET').toUpperCase();
        const isWriteMethod = method === 'POST' || method === 'PUT' || method === 'PATCH' || method === 'MERGE' || method === 'DELETE';
        const isContextInfoRequest = /\/_api\/contextinfo(\?|$)/i.test(options.url || '');

        const hasCallerDigest = this.hasHeader(options.headers, 'x-requestdigest') && !this.autoDigestOptions.has(options);
        if (isWriteMethod && !isContextInfoRequest && !hasCallerDigest) {
          const siteUrl = this.getSiteUrlForContextInfo(options.url!);
          options.headers['X-RequestDigest'] = await this.getFedAuthRequestDigest(siteUrl, cookieHeader);
          this.autoDigestOptions.add(options);
        }
      }
      else {
        let accessToken = '';

        if (isAnonymous) {
          accessToken = '';
        }
        else {
          const url = options.headers && options.headers['x-resource'] ? options.headers['x-resource'] : options.url;
          const resource: string = Auth.getResourceFromUrl(url as string);
          accessToken = await auth.ensureAccessToken(resource, this._logger as Logger, this._debug);
          if (accessToken === '' && auth.connection.authType === AuthType.FedAuth) {
            throw new Error(`Authentication type 'fedAuth' only supports HTTPS SharePoint REST API (/_api/...) requests to the authenticated SharePoint origin and cannot be used with '${options.url}'.`);
          }
        }

        if (options.headers) {
          if (options.headers['x-anonymous']) {
            delete options.headers['x-anonymous'];
          }
          if (options.headers['x-resource']) {
            delete options.headers['x-resource'];
          }
          if (accessToken !== '') {
            options.headers.authorization = `Bearer ${accessToken}`;
          }
        }
      }

      const res = await this.req(options);

      const end = process.hrtime.bigint();
      timings.api.push(Number(end - start));

      return options.responseType === 'stream' || options.fullResponse ?
        res as any :
        res.data;
    }
    catch (error: any) {
      const end = process.hrtime.bigint();
      timings.api.push(Number(end - start));

      if (error && error.response && (error.response.status === 429 || error.response.status === 503)) {
        let retryAfter: number = parseInt(error.response.headers['retry-after'] || '10');

        if (isNaN(retryAfter)) {
          retryAfter = 10;
        }

        if (this._debug) {
          await (this._logger as Logger).log(`Request throttled. Waiting ${retryAfter} sec before retrying...`);
        }

        await timersUtil.setTimeout(retryAfter * 1000);
        return this.execute(options);
      }

      throw error;
    }
  }

  private sanitizeDebugHeaders(headers: Record<string, any>): Record<string, any> {
    const sanitized: Record<string, any> = { ...headers };
    for (const key of Object.keys(sanitized)) {
      const lower = key.toLowerCase();
      if (lower === 'cookie' || lower === 'set-cookie') {
        sanitized[key] = '[REDACTED]';
      }
    }
    return sanitized;
  }

  private hasHeader(headers: Record<string, any>, name: string): boolean {
    const lowerName = name.toLowerCase();
    return Object.keys(headers).some(key => key.toLowerCase() === lowerName && headers[key] !== undefined && headers[key] !== '');
  }

  private getSiteUrlForContextInfo(requestUrl: string): string {
    const match = requestUrl.match(/^(https?:\/\/.+?)\/(?:_api|_vti_bin)(?:\/|$)/i);
    if (match) {
      return match[1];
    }
    const parsed = new URL(requestUrl);
    return `${parsed.protocol}//${parsed.host}`;
  }

  private async getFedAuthRequestDigest(siteUrl: string, cookieHeader: string): Promise<string> {
    const cookieFingerprint = crypto.createHash('sha256').update(cookieHeader).digest('hex');
    const cacheKey = `${siteUrl.toLowerCase()}|${auth.connection.sessionFile || ''}|${cookieFingerprint}`;
    const cached = this.formDigests.get(cacheKey);
    if (cached && cached.expiresAt > Date.now()) {
      return cached.value;
    }

    const res = await this.req({
      url: `${siteUrl}/_api/contextinfo`,
      method: 'POST',
      headers: {
        accept: 'application/json;odata=nometadata',
        cookie: cookieHeader
      },
      data: '',
      responseType: 'json'
    });

    const payload = typeof res.data === 'string' ? JSON.parse(res.data) : res.data;
    const contextInfo = payload?.d?.GetContextWebInformation || payload;
    const digestValue: string | undefined = contextInfo?.FormDigestValue;
    const timeoutSeconds: number = typeof contextInfo?.FormDigestTimeoutSeconds === 'number'
      ? contextInfo.FormDigestTimeoutSeconds
      : 1800;

    if (!digestValue) {
      throw new Error(`Failed to retrieve X-RequestDigest from '${siteUrl}/_api/contextinfo'.`);
    }

    const ttlMs = Math.max(0, (timeoutSeconds - 30) * 1000);
    this.formDigests.set(cacheKey, {
      value: digestValue,
      expiresAt: Date.now() + ttlMs
    });

    return digestValue;
  }

  private updateRequestForCloudType(options: AxiosRequestConfig, cloudType: CloudType): void {
    const url = new URL(options.url!);
    const hostname = `${url.protocol}//${url.hostname}`;
    const cloudUrl: string = Auth.getEndpointForResource(hostname, cloudType);
    options.url = options.url!.replace(hostname, cloudUrl);
  }

  private removeDoubleSlashes(options: AxiosRequestConfig): void {
    options.url = options.url!.substring(0, 8) +
      options.url!.substring(8).replace('//', '/');
  }
}

export default new Request();
