import { AzureCloudInstance, DeviceCodeResponse } from '@azure/msal-common';
import * as Msal from '@azure/msal-node';
import assert from 'assert';
import type clipboard from 'clipboardy';
import fs from 'fs';
import type NodeForge from 'node-forge';
import os from 'os';
import path from 'path';
import type { AuthServer } from './AuthServer.js';
import { CommandError } from './Command.js';
import { FileTokenStorage } from './auth/FileTokenStorage.js';
import { MsalNetworkClient } from './auth/MsalNetworkClient.js';
import { TokenStorage } from './auth/TokenStorage.js';
import { msalCachePlugin } from './auth/msalCachePlugin.js';
import { Logger } from './cli/Logger.js';
import { cli } from './cli/cli.js';
import { ConnectionDetails } from './m365/commands/ConnectionDetails.js';
import request, { CliRequestOptions } from './request.js';
import { settingsNames } from './settingsNames.js';
import * as accessTokenUtil from './utils/accessToken.js';
import { browserUtil } from './utils/browserUtil.js';

interface Hash<TValue> {
  [key: string]: TValue;
}

export interface AccessToken {
  expiresOn: Date | string | null;
  accessToken: string;
}

export interface FedAuthSessionCookie {
  name: string;
  value: string;
  expires?: number | null;
}

export interface FedAuthSessionFile {
  base?: string;
  account?: string;
  saved_at?: number;
  cookies: FedAuthSessionCookie[];
}

export interface AccessTokenSessionEntry {
  resource: string;
  accessToken: string;
  expiresOn: string | number;
}

export interface AccessTokenSessionFile {
  account?: string;
  tokens: AccessTokenSessionEntry[];
}

export interface InteractiveAuthorizationCodeResponse {
  code: string;
  redirectUri: string;
}

export interface InteractiveAuthorizationErrorResponse {
  error: string;
  errorDescription: string;
}

export enum CloudType {
  Public = 'Public',
  USGov = 'USGov',
  USGovHigh = 'USGovHigh',
  USGovDoD = 'USGovDoD',
  China = 'China'
}

export class Connection {
  active: boolean = false;
  // The name of the connection as specified by the user. 
  // If not specified, the localAccountId of the identity is used.
  name?: string;
  // The userName or Application Name of the Identity.  
  identityName?: string;
  // The localAccountId of the account in the MSAL Token Store
  // or application identities, no account is available. 
  // In those scenario's the 'oid' claim from the access token is used.
  identityId?: string;
  // The id of the tenant where the identity is located
  identityTenantId?: string;
  authType: AuthType = AuthType.DeviceCode;
  userName?: string;
  password?: string;
  secret?: string;
  certificateType: CertificateType = CertificateType.Unknown;
  certificate?: string;
  thumbprint?: string;
  accessTokens: Hash<AccessToken>;
  spoUrl?: string;
  // SharePoint tenantId used to execute CSOM requests
  spoTenantId?: string;
  // Path to the session JSON file (FedAuth cookies or stored access tokens)
  sessionFile?: string;
  // ID of the Microsoft Entra ID app used to authenticate
  appId?: string;
  // ID of the tenant where the Microsoft Entra app is registered; common if multi-tenant
  tenant: string = 'common';
  cloudType: CloudType = CloudType.Public;

  constructor() {
    this.accessTokens = {};
    this.cloudType = CloudType.Public;
  }

  public deactivate(): void {
    this.active = false;
    this.name = undefined;
    this.identityName = undefined;
    this.identityId = undefined;
    this.identityTenantId = undefined;
    this.accessTokens = {};
    this.authType = AuthType.DeviceCode;
    this.userName = undefined;
    this.password = undefined;
    this.certificateType = CertificateType.Unknown;
    this.cloudType = CloudType.Public;
    this.certificate = undefined;
    this.thumbprint = undefined;
    this.spoUrl = undefined;
    this.spoTenantId = undefined;
    this.sessionFile = undefined;
    this.appId = cli.getClientId();
    this.tenant = cli.getTenant();
  }
}

export enum AuthType {
  DeviceCode = 'deviceCode',
  Password = 'password',
  Certificate = 'certificate',
  Identity = 'identity',
  FederatedIdentity = 'federatedIdentity',
  Browser = 'browser',
  Secret = 'secret',
  FedAuth = 'fedAuth',
  AccessToken = 'accessToken'
}

export enum CertificateType {
  Unknown,
  Base64,
  Binary
}

export class Auth {
  private _clipboardy: typeof clipboard | undefined;
  private _authServer: AuthServer | undefined;
  private deviceCodeRequest?: Msal.DeviceCodeRequest;
  private _connection: Connection;
  private clientApplication: Msal.PublicClientApplication | Msal.ConfidentialClientApplication | undefined;
  private static cloudEndpoints: { [key: string]: any } = {};

  // A list of all connections, including the active one
  private _allConnections: Connection[] | undefined;

  // Retrieves the connections from the file store if it's not already loaded
  public async getAllConnections(): Promise<Connection[]> {
    if (this._allConnections === undefined) {
      try {
        this._allConnections = await this.getAllConnectionsFromStorage();
      }
      catch {
        this._allConnections = [];
      }
    }
    return this._allConnections;
  }

  public get connection(): Connection {
    return this._connection;
  }

  public get defaultResource(): string {
    if (this._connection.authType === AuthType.FedAuth && this._connection.spoUrl) {
      return this._connection.spoUrl;
    }
    return Auth.getEndpointForResource('https://graph.microsoft.com', this._connection.cloudType);
  }

  public static defaultFedAuthSessionFile(): string {
    const xdgConfigHome = process.env.XDG_CONFIG_HOME || path.join(os.homedir(), '.config');
    return path.join(xdgConfigHome, 'insights', 'sharepoint-session.json');
  }

  public static defaultAccessTokenSessionFile(): string {
    const xdgConfigHome = process.env.XDG_CONFIG_HOME || path.join(os.homedir(), '.config');
    return path.join(xdgConfigHome, 'm365', 'access-token-session.json');
  }

  public static resolveSessionFilePath(sessionFile?: string, authType: AuthType = AuthType.FedAuth): string {
    const rawPath = sessionFile || (authType === AuthType.AccessToken ? Auth.defaultAccessTokenSessionFile() : Auth.defaultFedAuthSessionFile());
    if (rawPath === '~') {
      return os.homedir();
    }
    if (rawPath.startsWith('~/') || rawPath.startsWith('~\\')) {
      return path.join(os.homedir(), rawPath.slice(2));
    }
    return path.resolve(rawPath);
  }

  public static isSharePointUrl(url: string, spoUrl?: string): boolean {
    let parsed: URL;
    try {
      parsed = new URL(url);
    }
    catch {
      return false;
    }

    if (parsed.protocol !== 'https:') {
      return false;
    }

    const hostname = parsed.hostname.toLowerCase();
    if (hostname === 'graph.microsoft.com' ||
      hostname === 'graph.microsoft.us' ||
      hostname === 'dod-graph.microsoft.us' ||
      hostname === 'microsoftgraph.chinacloudapi.cn') {
      return false;
    }

    if (spoUrl) {
      try {
        const parsedSpo = new URL(spoUrl);
        if (parsedSpo.protocol !== 'https:') {
          return false;
        }
        return parsed.origin.toLowerCase() === parsedSpo.origin.toLowerCase();
      }
      catch {
        return false;
      }
    }

    return hostname.endsWith('.sharepoint.com') ||
      hostname.endsWith('.sharepoint.us') ||
      hostname.endsWith('.sharepoint.cn') ||
      hostname.endsWith('.sharepoint-df.ms') ||
      hostname.endsWith('.sharepoint.de');
  }

  public static buildFedAuthIdentityId(account: string, spoUrl?: string, sessionFile?: string): string {
    const origin = spoUrl ? spoUrl.replace(/\/+$/, '').toLowerCase() : '';
    const resolvedFile = sessionFile ? Auth.resolveSessionFilePath(sessionFile) : '';
    return `fedAuth:${account}|${origin}|${resolvedFile}`;
  }

  public readFedAuthSession(sessionFile?: string): FedAuthSessionFile {
    const filePath = Auth.resolveSessionFilePath(sessionFile || this.connection.sessionFile);
    if (!fs.existsSync(filePath)) {
      throw new Error(`SharePoint session file '${filePath}' does not exist.`);
    }

    let parsed: any;
    try {
      parsed = JSON.parse(fs.readFileSync(filePath, 'utf8'));
    }
    catch {
      throw new Error(`Invalid SharePoint session file '${filePath}': failed to parse JSON.`);
    }

    if (!parsed || !Array.isArray(parsed.cookies)) {
      throw new Error(`Invalid SharePoint session file '${filePath}': expected a "cookies" array.`);
    }

    const nowSeconds = Date.now() / 1000;
    const validCookies: FedAuthSessionCookie[] = [];

    for (const row of parsed.cookies) {
      if (!row || typeof row !== 'object' || typeof row.name !== 'string' || typeof row.value !== 'string') {
        throw new Error(`Invalid SharePoint session file '${filePath}': each cookie must have string "name" and "value".`);
      }
      if (/[\r\n;=]/.test(row.name) || /[\r\n;]/.test(row.value)) {
        throw new Error(`Invalid SharePoint session file '${filePath}': cookie contains illegal header characters.`);
      }
      if (row.expires !== undefined && row.expires !== null && typeof row.expires !== 'number') {
        throw new Error(`Invalid SharePoint session file '${filePath}': cookie "expires" must be a number.`);
      }
      if (!row.expires || row.expires < 0 || row.expires > nowSeconds) {
        validCookies.push({
          name: row.name,
          value: row.value,
          expires: row.expires
        });
      }
    }

    if (validCookies.length === 0 || !validCookies.some(c => c.name === 'FedAuth')) {
      throw new Error(`SharePoint session in '${filePath}' has expired or is missing the FedAuth cookie. Please refresh your SharePoint session.`);
    }

    return {
      base: typeof parsed.base === 'string' ? parsed.base.replace(/\/+$/, '') : undefined,
      account: typeof parsed.account === 'string' ? parsed.account : undefined,
      saved_at: typeof parsed.saved_at === 'number' ? parsed.saved_at : undefined,
      cookies: validCookies
    };
  }

  public readAccessTokenSession(sessionFile?: string): AccessTokenSessionFile {
    const filePath = Auth.resolveSessionFilePath(sessionFile || this.connection.sessionFile, AuthType.AccessToken);
    if (!fs.existsSync(filePath)) {
      throw new Error(`Access token session file '${filePath}' does not exist.`);
    }

    let parsed: any;
    try {
      parsed = JSON.parse(fs.readFileSync(filePath, 'utf8'));
    }
    catch {
      throw new Error(`Invalid access token session file '${filePath}': failed to parse JSON.`);
    }

    if (!parsed || !Array.isArray(parsed.tokens)) {
      throw new Error(`Invalid access token session file '${filePath}': expected a "tokens" array.`);
    }

    for (const row of parsed.tokens) {
      if (!row || typeof row !== 'object' || typeof row.resource !== 'string' || typeof row.accessToken !== 'string' ||
        (typeof row.expiresOn !== 'string' && typeof row.expiresOn !== 'number')) {
        throw new Error(`Invalid access token session file '${filePath}': each token must have string "resource" and "accessToken" and an "expiresOn".`);
      }
    }

    return {
      account: typeof parsed.account === 'string' ? parsed.account : undefined,
      tokens: parsed.tokens
    };
  }

  public getSessionAccessToken(resource: string, sessionFile?: string): AccessToken {
    const filePath = Auth.resolveSessionFilePath(sessionFile || this.connection.sessionFile, AuthType.AccessToken);
    const session = this.readAccessTokenSession(filePath);
    let origin: string;
    try {
      origin = new URL(resource).origin.toLowerCase();
    }
    catch {
      throw new Error(`Authentication type 'accessToken' cannot be used with '${resource}'.`);
    }

    const matching = session.tokens.filter(t => {
      try {
        return new URL(t.resource).origin.toLowerCase() === origin;
      }
      catch {
        return false;
      }
    });
    if (matching.length === 0) {
      throw new Error(`Access token session in '${filePath}' has no token for '${origin}'.`);
    }

    const skewMs = 60 * 1000;
    const now = Date.now();
    const valid = matching
      .map(t => ({ accessToken: t.accessToken, expiresOn: typeof t.expiresOn === 'number' ? new Date(t.expiresOn * 1000) : new Date(t.expiresOn) }))
      .filter(t => !isNaN(t.expiresOn.getTime()) && t.expiresOn.getTime() - skewMs > now)
      .sort((a, b) => b.expiresOn.getTime() - a.expiresOn.getTime());
    if (valid.length === 0) {
      throw new Error(`Access token session in '${filePath}' has expired for '${origin}'. Please refresh the session file.`);
    }

    return valid[0];
  }

  public getFedAuthCookieHeader(sessionFile?: string): string {
    const session = this.readFedAuthSession(sessionFile);
    return session.cookies.map(c => `${c.name}=${c.value}`).join('; ');
  }

  constructor() {
    this._connection = new Connection();
  }

  // we need to init cloud endpoints here, because we're using CloudType enum
  // as indexers, which we can't do in the static initializer
  // it also needs to be a separate method that we call here, because in tests
  // we're mocking auth and calling its constructor
  public static initialize(): void {
    this.cloudEndpoints[CloudType.USGov] = {
      'https://graph.microsoft.com': 'https://graph.microsoft.com',
      'https://management.azure.com/': 'https://management.usgovcloudapi.net/',
      'https://login.microsoftonline.com': 'https://login.microsoftonline.com'
    };
    this.cloudEndpoints[CloudType.USGovHigh] = {
      'https://graph.microsoft.com': 'https://graph.microsoft.us',
      'https://management.azure.com/': 'https://management.usgovcloudapi.net/',
      'https://login.microsoftonline.com': 'https://login.microsoftonline.us'
    };
    this.cloudEndpoints[CloudType.USGovDoD] = {
      'https://graph.microsoft.com': 'https://dod-graph.microsoft.us',
      'https://management.azure.com/': 'https://management.usgovcloudapi.net/',
      'https://login.microsoftonline.com': 'https://login.microsoftonline.us'
    };
    this.cloudEndpoints[CloudType.China] = {
      'https://graph.microsoft.com': 'https://microsoftgraph.chinacloudapi.cn',
      'https://management.azure.com/': 'https://management.chinacloudapi.cn',
      'https://login.microsoftonline.com': 'https://login.chinacloudapi.cn'
    };
  }

  public async restoreAuth(): Promise<void> {
    // check if auth has been restored previously
    if (this._connection.active) {
      return;
    }

    try {
      const connection: Connection = await this.getConnectionInfoFromStorage();
      this._connection = Object.assign(this._connection, connection);
      if (this._connection.authType === AuthType.AccessToken) {
        try {
          this._connection.accessTokens[this.defaultResource] = this.getSessionAccessToken(this.defaultResource);
        }
        catch {
          // ensureAccessToken reports the session error when a command needs a token
        }
      }
      else if (this._connection.authType === AuthType.FedAuth) {
        // Graph commands read the signed-in user from the Graph or the default resource's token
        try {
          const graph = Auth.getEndpointForResource('https://graph.microsoft.com', this._connection.cloudType);
          const token = this.getSessionAccessToken(graph, Auth.defaultAccessTokenSessionFile());
          this._connection.accessTokens[graph] = token;
          this._connection.accessTokens[this.defaultResource] = token;
        }
        catch {
          // ensureAccessToken reports the session error when a command needs a token
        }
      }
    }
    catch {
      // Do nothing
    }
  }

  public async ensureAccessToken(resource: string, logger: Logger, debug: boolean = false, fetchNew: boolean = false): Promise<string> {
    if (this.connection.authType === AuthType.FedAuth) {
      if (!Auth.isSharePointUrl(resource, this.connection.spoUrl)) {
        const tokenFile = Auth.defaultAccessTokenSessionFile();
        try {
          const token = this.getSessionAccessToken(resource, tokenFile);
          this.connection.accessTokens[resource] = token;
          if (debug) {
            await logger.logToStderr(`Using access token session from '${tokenFile}' for '${resource}', valid until ${(token.expiresOn as Date).toISOString()}.`);
          }
          return token.accessToken;
        }
        catch (err: any) {
          throw new Error(`Authentication type 'fedAuth' only supports HTTPS SharePoint REST API (/_api/...) requests to the authenticated SharePoint origin, and no access token is usable for '${resource}': ${err.message}`);
        }
      }

      const sessionFile = Auth.resolveSessionFilePath(this.connection.sessionFile);
      const session = this.readFedAuthSession(sessionFile);

      this.connection.sessionFile = sessionFile;
      if (!this.connection.spoUrl && session.base) {
        this.connection.spoUrl = session.base;
      }
      this.connection.active = true;
      this.connection.identityName = session.account || this.connection.identityName || 'fedAuth';
      this.connection.identityId = Auth.buildFedAuthIdentityId(
        this.connection.identityName,
        this.connection.spoUrl,
        sessionFile
      );
      this.connection.name = this.connection.name || this.connection.identityName;

      if (debug) {
        await logger.logToStderr(`Using FedAuth cookie session from '${sessionFile}' for '${resource}'.`);
      }

      try {
        await this.storeConnectionInfo();
      }
      catch (ex: any) {
        if (debug) {
          await logger.logToStderr(new CommandError(ex));
        }
      }

      return '';
    }

    if (this.connection.authType === AuthType.AccessToken) {
      const sessionFile = Auth.resolveSessionFilePath(this.connection.sessionFile, AuthType.AccessToken);
      const token = this.getSessionAccessToken(resource, sessionFile);
      this.connection.sessionFile = sessionFile;
      this.connection.accessTokens[resource] = token;
      this.connection.active = true;
      this.connection.identityName = accessTokenUtil.accessToken.getUserNameFromAccessToken(token.accessToken) || this.connection.identityName || 'accessToken';
      this.connection.identityId = `accessToken:${accessTokenUtil.accessToken.getUserIdFromAccessToken(token.accessToken) || this.connection.identityName}|${sessionFile}`;
      this.connection.identityTenantId = accessTokenUtil.accessToken.getTenantIdFromAccessToken(token.accessToken) || this.connection.identityTenantId;
      this.connection.name = this.connection.name || this.connection.identityName;

      try {
        await this.storeConnectionInfo();
      }
      catch (ex: any) {
        if (debug) {
          await logger.logToStderr(new CommandError(ex));
        }
      }

      if (debug) {
        await logger.logToStderr(`Using access token session from '${sessionFile}' for '${resource}', valid until ${(token.expiresOn as Date).toISOString()}.`);
      }

      return token.accessToken;
    }

    const now: Date = new Date();
    const accessToken: AccessToken | undefined = this.connection.accessTokens[resource];
    const expiresOn: Date = accessToken && accessToken.expiresOn ?
      // if expiresOn is serialized from the service file, it's set as a string
      // if it's coming from MSAL, it's a Date
      typeof accessToken.expiresOn === 'string' ? new Date(accessToken.expiresOn) : accessToken.expiresOn
      : new Date(0);

    if (!fetchNew && accessToken && expiresOn > now) {
      if (debug) {
        await logger.logToStderr(`Existing access token ${accessToken.accessToken} still valid. Returning...`);
      }
      return accessToken.accessToken;
    }
    else {
      if (debug) {
        if (!accessToken) {
          await logger.logToStderr(`No token found for resource ${resource}.`);
        }
        else {
          await logger.logToStderr(`Access token expired. Token: ${accessToken.accessToken}, ExpiresAt: ${accessToken.expiresOn}`);
        }
      }
    }

    let getTokenPromise: ((resource: string, logger: Logger, debug: boolean, fetchNew: boolean) => Promise<AccessToken | null>) | undefined;

    // When using an application identity, you can't retrieve the access token silently, because there is
    // no account. Also (for cert auth) clientApplication is instantiated later
    // after inspecting the specified cert and calculating thumbprint if one
    // wasn't specified
    if (this.connection.authType !== AuthType.Certificate &&
      this.connection.authType !== AuthType.Secret &&
      this.connection.authType !== AuthType.Identity &&
      this.connection.authType !== AuthType.FederatedIdentity) {
      this.clientApplication = await this.getPublicClient(logger, debug);
      if (this.clientApplication) {
        const accounts = await this.clientApplication.getTokenCache().getAllAccounts();
        // if there is an account in the cache and it's active, we can try to get the token silently
        if (accounts.filter(a => a.localAccountId === this.connection.identityId).length > 0 && this.connection.active === true) {
          getTokenPromise = this.ensureAccessTokenSilent.bind(this);
        }
      }
    }

    if (!getTokenPromise) {
      switch (this.connection.authType) {
        case AuthType.DeviceCode:
          getTokenPromise = this.ensureAccessTokenWithDeviceCode.bind(this);
          break;
        case AuthType.Password:
          getTokenPromise = this.ensureAccessTokenWithPassword.bind(this);
          break;
        case AuthType.Certificate:
          getTokenPromise = this.ensureAccessTokenWithCertificate.bind(this);
          break;
        case AuthType.Identity:
          getTokenPromise = this.ensureAccessTokenWithIdentity.bind(this);
          break;
        case AuthType.FederatedIdentity:
          getTokenPromise = this.ensureAccessTokenWithFederatedIdentity.bind(this);
          break;
        case AuthType.Browser:
          getTokenPromise = this.ensureAccessTokenWithBrowser.bind(this);
          break;
        case AuthType.Secret:
          getTokenPromise = this.ensureAccessTokenWithSecret.bind(this);
          break;
      }
    }

    const response = await getTokenPromise(resource, logger, debug, fetchNew);
    if (!response) {
      if (debug) {
        await logger.logToStderr('getTokenPromise authentication result is null.');
      }
      throw 'Failed to retrieve an access token. Please try again.';
    }
    else {
      if (debug) {
        await logger.logToStderr('Response');
        await logger.logToStderr(response);
        await logger.logToStderr('');
      }
    }

    this.connection.accessTokens[resource] = {
      expiresOn: response.expiresOn,
      accessToken: response.accessToken
    };
    this.connection.active = true;
    this.connection.identityName = accessTokenUtil.accessToken.getUserNameFromAccessToken(response.accessToken);
    // the oid claim is not available on app-only access tokens issued while
    // the service principal hasn't been provisioned in the tenant yet. Fall
    // back to the appId so that the connection still has a valid identity
    this.connection.identityId = accessTokenUtil.accessToken.getUserIdFromAccessToken(response.accessToken) || this.connection.appId;
    this.connection.identityTenantId = accessTokenUtil.accessToken.getTenantIdFromAccessToken(response.accessToken);
    this.connection.name = this.connection.name || this.connection.identityId;

    try {
      await this.storeConnectionInfo();
    }
    catch (ex: any) {
      // error could happen due to an issue with persisting the access
      // token which shouldn't fail the overall token retrieval process
      if (debug) {
        await logger.logToStderr(new CommandError(ex));
      }
    }
    return response.accessToken;
  }

  private async getAuthClientConfiguration(logger: Logger, debug: boolean, certificateThumbprint?: string, certificatePrivateKey?: string, clientSecret?: string): Promise<Msal.Configuration> {
    const msal: typeof Msal = await import('@azure/msal-node');
    const { LogLevel } = msal;
    const cert = !certificateThumbprint ? undefined : {
      thumbprint: certificateThumbprint,
      privateKey: certificatePrivateKey as string
    };

    let azureCloudInstance: AzureCloudInstance = AzureCloudInstance.None;
    switch (this.connection.cloudType) {
      case CloudType.Public:
      case CloudType.USGov:
        azureCloudInstance = AzureCloudInstance.AzurePublic;
        break;
      case CloudType.China:
        azureCloudInstance = AzureCloudInstance.AzureChina;
        break;
      case CloudType.USGovHigh:
      case CloudType.USGovDoD:
        azureCloudInstance = AzureCloudInstance.AzureUsGovernment;
        break;
    }

    const config: Msal.NodeAuthOptions = {
      clientId: this.connection.appId!,
      authority: `${Auth.getEndpointForResource('https://login.microsoftonline.com', this.connection.cloudType)}/${this.connection.tenant}`,
      azureCloudOptions: {
        azureCloudInstance,
        tenant: this.connection.tenant
      }
    };

    const authConfig: Msal.NodeAuthOptions = cert
      ? { ...config, clientCertificate: cert }
      : { ...config, clientSecret };

    return {
      auth: authConfig,
      cache: {
        cachePlugin: await msalCachePlugin.getCachePlugin()
      },
      system: {
        loggerOptions: {
          // loggerCallback is called by MSAL which we're not testing
          /* c8 ignore next 4 */
          loggerCallback: async (level: Msal.LogLevel, message: string) => {
            if (level === LogLevel.Error || debug) {
              await logger.logToStderr(message);
            }
          },
          piiLoggingEnabled: false,
          logLevel: debug ? LogLevel.Verbose : LogLevel.Error
        },
        networkClient: new MsalNetworkClient()
      }
    };
  }

  private async getPublicClient(logger: Logger, debug: boolean): Promise<Msal.PublicClientApplication> {
    const msal: typeof Msal = await import('@azure/msal-node');
    const { PublicClientApplication } = msal;

    if (this.connection.authType === AuthType.Password &&
      this.connection.tenant === 'common') {
      // common is not supported for the password flow and must be changed to
      // organizations
      this.connection.tenant = 'organizations';
    }

    return new PublicClientApplication(await this.getAuthClientConfiguration(logger, debug));
  }

  private async getConfidentialClient(logger: Logger, debug: boolean, certificateThumbprint?: string, certificatePrivateKey?: string, clientSecret?: string): Promise<Msal.ConfidentialClientApplication> {
    const msal: typeof Msal = await import('@azure/msal-node');
    const { ConfidentialClientApplication } = msal;

    return new ConfidentialClientApplication(await this.getAuthClientConfiguration(logger, debug, certificateThumbprint, certificatePrivateKey, clientSecret));
  }

  private retrieveAuthCodeWithBrowser(resource: string, logger: Logger, debug: boolean): Promise<InteractiveAuthorizationCodeResponse> {
    return new Promise<InteractiveAuthorizationCodeResponse>((resolve: (error: InteractiveAuthorizationCodeResponse) => void, reject: (error: InteractiveAuthorizationErrorResponse) => void): void => {
      // _authServer is never set before hitting this line, but this check
      // is implemented so that we can support lazy loading
      // but also stub it for testing
      (async () => {
        /* c8 ignore next 3 */
        if (!this._authServer) {
          this._authServer = (await import('./AuthServer.js')).default;
        }

        (this._authServer as AuthServer).initializeServer(this.connection, resource, resolve, reject, logger, debug);
      })().catch(reject);
    });
  }

  private async ensureAccessTokenWithBrowser(resource: string, logger: Logger, debug: boolean): Promise<AccessToken | null> {
    if (debug) {
      await logger.logToStderr(`Retrieving new access token using interactive browser session...`);
    }

    const response = await this.retrieveAuthCodeWithBrowser(resource, logger, debug);
    if (debug) {
      await logger.logToStderr(`The service returned the code '${response.code}'`);
    }

    return (this.clientApplication as Msal.PublicClientApplication).acquireTokenByCode({
      code: response.code,
      redirectUri: response.redirectUri,
      scopes: [`${resource}/.default`]
    });
  }

  private async ensureAccessTokenSilent(resource: string, logger: Logger, debug: boolean, fetchNew: boolean): Promise<AccessToken | null> {
    if (debug) {
      await logger.logToStderr(`Retrieving new access token silently`);
    }

    // Asserting identityId because it is expected to be available at this point.
    assert(this.connection.identityId !== undefined);

    const account = await (this.clientApplication as Msal.PublicClientApplication | Msal.ConfidentialClientApplication)
      .getTokenCache().getAccountByLocalId(this.connection.identityId);

    // Asserting account because it is expected to be available at this point.
    assert(account !== null);

    return (this.clientApplication as Msal.PublicClientApplication | Msal.ConfidentialClientApplication).acquireTokenSilent({
      account: account,
      scopes: [`${resource}/.default`],
      forceRefresh: fetchNew
    });
  }

  private async ensureAccessTokenWithDeviceCode(resource: string, logger: Logger, debug: boolean): Promise<AccessToken | null> {
    if (debug) {
      await logger.logToStderr(`Starting Auth.ensureAccessTokenWithDeviceCode. resource: ${resource}, debug: ${debug}`);
    }

    this.deviceCodeRequest = {
      // deviceCodeCallback is called by MSAL which we're not testing
      /* c8 ignore next 1 */
      deviceCodeCallback: response => this.processDeviceCodeCallback(response, logger, debug),
      scopes: [`${resource}/.default`]
    };
    return (this.clientApplication as Msal.PublicClientApplication).acquireTokenByDeviceCode(this.deviceCodeRequest) as Promise<AccessToken | null>;
  }

  private async processDeviceCodeCallback(response: DeviceCodeResponse, logger: Logger, debug: boolean): Promise<void> {
    if (debug) {
      await logger.logToStderr('Response:');
      await logger.logToStderr(response);
      await logger.logToStderr('');
    }

    if (response.message) {
      await logger.logToStderr(`🌶️  ${response.message}`);
    }

    if (cli.getSettingWithDefaultValue<boolean>(settingsNames.autoOpenLinksInBrowser, false) && response.verificationUri !== undefined) {
      await browserUtil.open(response.verificationUri);
    }

    if (cli.getSettingWithDefaultValue<boolean>(settingsNames.copyDeviceCodeToClipboard, false)) {
      // _clipboardy is never set before hitting this line, but this check
      // is implemented so that we can support lazy loading
      // but also stub it for testing
      /* c8 ignore next 3 */
      if (!this._clipboardy) {
        this._clipboardy = (await import('clipboardy')).default;
      }

      if (response.userCode !== undefined) {
        this._clipboardy.writeSync(response.userCode);
      }
    }
  }

  private async ensureAccessTokenWithPassword(resource: string, logger: Logger, debug: boolean): Promise<AccessToken | null> {
    if (debug) {
      await logger.logToStderr(`Retrieving new access token using credentials...`);
    }

    return (this.clientApplication as Msal.PublicClientApplication).acquireTokenByUsernamePassword({
      username: this.connection.userName as string,
      password: this.connection.password as string,
      scopes: [`${resource}/.default`]
    });
  }

  private async ensureAccessTokenWithCertificate(resource: string, logger: Logger, debug: boolean, fetchNew: boolean): Promise<AccessToken | null> {
    const nodeForge = (await import('node-forge')).default;
    const { pem, pki, asn1, pkcs12 } = nodeForge;

    if (debug) {
      await logger.logToStderr(`Retrieving new access token using certificate...`);
    }

    let cert: string = '';
    const buf = Buffer.from(this.connection.certificate as string, 'base64');

    if (this.connection.certificateType === CertificateType.Unknown || this.connection.certificateType === CertificateType.Base64) {
      // First time this method is called, we don't know if certificate is PEM or PFX (type is Unknown)
      // We assume it is PEM but when parsing of PEM fails, we assume it could be PFX
      // Type is persisted on service so subsequent calls only run through the correct parsing flow
      try {
        cert = buf.toString('utf8');
        const pemObjs = pem.decode(cert);

        if (this.connection.thumbprint === undefined) {
          const pemCertObj = pemObjs.find(pem => pem.type === "CERTIFICATE");
          const pemCertStr: string = pem.encode(pemCertObj!);
          const pemCert = pki.certificateFromPem(pemCertStr);

          this.connection.thumbprint = await this.calculateThumbprint(pemCert);
        }
      }
      catch {
        this.connection.certificateType = CertificateType.Binary;
      }
    }

    if (this.connection.certificateType === CertificateType.Binary) {
      const p12Asn1 = asn1.fromDer(buf.toString('binary'), false);

      const p12Parsed = pkcs12.pkcs12FromAsn1(p12Asn1, false, this.connection.password);

      let keyBags: any = p12Parsed.getBags({ bagType: pki.oids.pkcs8ShroudedKeyBag });
      const pkcs8ShroudedKeyBag = keyBags[pki.oids.pkcs8ShroudedKeyBag][0];

      if (debug) {
        // check if there is something in the keyBag as well as
        // the pkcs8ShroudedKeyBag. This will give us more information
        // whether there is a cert that can potentially store keys in the keyBag.
        // I could not find a way to add something to the keyBag with all 
        // my attempts, but lets keep it here for troubleshooting purposes.
        await logger.logToStderr(`pkcs8ShroudedKeyBagkeyBags length is ${[pki.oids.pkcs8ShroudedKeyBag].length}`);

        keyBags = p12Parsed.getBags({ bagType: pki.oids.keyBag });
        await logger.logToStderr(`keyBag length is ${keyBags[pki.oids.keyBag].length}`);
      }

      // convert a Forge private key to an ASN.1 RSAPrivateKey
      const rsaPrivateKey = pki.privateKeyToAsn1(pkcs8ShroudedKeyBag.key);

      // wrap an RSAPrivateKey ASN.1 object in a PKCS#8 ASN.1 PrivateKeyInfo
      const privateKeyInfo = pki.wrapRsaPrivateKey(rsaPrivateKey);

      // convert a PKCS#8 ASN.1 PrivateKeyInfo to PEM
      cert = pki.privateKeyInfoToPem(privateKeyInfo);

      if (this.connection.thumbprint === undefined) {
        const certBags = p12Parsed.getBags({ bagType: pki.oids.certBag });
        const certBag = (certBags[pki.oids.certBag]!)[0];

        this.connection.thumbprint = await this.calculateThumbprint(certBag.cert!);
      }
    }

    this.clientApplication = await this.getConfidentialClient(logger, debug, this.connection.thumbprint as string, cert);
    return (this.clientApplication as Msal.ConfidentialClientApplication).acquireTokenByClientCredential({
      scopes: [`${resource}/.default`],
      skipCache: fetchNew
    });
  }

  private async ensureAccessTokenWithIdentity(resource: string, logger: Logger, debug: boolean): Promise<AccessToken | null> {
    const userName = this.connection.userName;
    if (debug) {
      await logger.logToStderr('Will try to retrieve access token using identity...');
    }

    const requestOptions: any = {
      url: '',
      headers: {
        accept: 'application/json',
        Metadata: true,
        'x-anonymous': true
      },
      responseType: 'json'
    };

    if (process.env.IDENTITY_ENDPOINT && process.env.IDENTITY_HEADER) {
      if (debug) {
        await logger.logToStderr('IDENTITY_ENDPOINT and IDENTITY_HEADER env variables found it is Azure Function, WebApp...');
      }

      requestOptions.url = `${process.env.IDENTITY_ENDPOINT}?resource=${encodeURIComponent(resource)}&api-version=2019-08-01`;
      requestOptions.headers['X-IDENTITY-HEADER'] = process.env.IDENTITY_HEADER;
    }
    else if (process.env.MSI_ENDPOINT && process.env.MSI_SECRET) {
      if (debug) {
        await logger.logToStderr('MSI_ENDPOINT and MSI_SECRET env variables found it is Azure Function or WebApp, but using the old names of the env variables...');
      }

      requestOptions.url = `${process.env.MSI_ENDPOINT}?resource=${encodeURIComponent(resource)}&api-version=2019-08-01`;
      requestOptions.headers['X-IDENTITY-HEADER'] = process.env.MSI_SECRET;
    }
    else if (process.env.IDENTITY_ENDPOINT) {
      if (debug) {
        await logger.logToStderr('IDENTITY_ENDPOINT env variable found it is Azure Could Shell...');
      }

      if (userName && process.env.ACC_CLOUD) {
        // reject for now since the Azure Cloud Shell does not support user-managed identity 
        throw 'Azure Cloud Shell does not support user-managed identity. You can execute the command without the --userName option to login with user identity';
      }

      requestOptions.url = `${process.env.IDENTITY_ENDPOINT}?resource=${encodeURIComponent(resource)}`;
    }
    else if (process.env.MSI_ENDPOINT) {
      if (debug) {
        await logger.logToStderr('MSI_ENDPOINT env variable found it is Azure Could Shell, but using the old names of the env variables...');
      }

      if (userName && process.env.ACC_CLOUD) {
        // reject for now since the Azure Cloud Shell does not support user-managed identity 
        throw 'Azure Cloud Shell does not support user-managed identity. You can execute the command without the --userName option to login with user identity';
      }

      requestOptions.url = `${process.env.MSI_ENDPOINT}?resource=${encodeURIComponent(resource)}`;
    }
    else {
      if (debug) {
        await logger.logToStderr('IDENTITY_ENDPOINT and MSI_ENDPOINT env variables not found. Attempt to get Managed Identity token by using the Azure Virtual Machine API...');
      }

      requestOptions.url = `http://169.254.169.254/metadata/identity/oauth2/token?resource=${encodeURIComponent(resource)}&api-version=2018-02-01`;
    }

    if (userName) {
      // if name present then the identity is user-assigned managed identity
      // the name option in this case is either client_id or principal_id (object_id) 
      // of the managed identity service principal
      requestOptions.url += `&client_id=${encodeURIComponent(userName as string)}`;

      if (debug) {
        await logger.logToStderr('Wil try to get token using client_id param...');
      }
    }

    try {
      const accessTokenResponse = await request.get<{ access_token: string; expires_on: string }>(requestOptions);
      return {
        accessToken: accessTokenResponse.access_token,
        expiresOn: new Date(parseInt(accessTokenResponse.expires_on) * 1000)
      };
    }
    catch (e: any) {
      if (!userName) {
        throw e;
      }

      // since the userName option can be either client_id or principal_id (object_id) 
      // and the first attempt was using client_id
      // now lets see if the api returned 'not found' response and
      // try to get token using principal_id (object_id)
      let isNotFoundResponse = false;
      if (e.error && e.error.Message) {
        // check if it is Azure Function api 'not found' response
        isNotFoundResponse = (e.error.Message.indexOf("No Managed Identity found") !== -1);
      }
      else if (e.error && e.error.error_description) {
        // check if it is Azure VM api 'not found' response
        isNotFoundResponse = (e.error.error_description === "Identity not found");
      }

      if (!isNotFoundResponse) {
        // it is not a 'not found' response then exit with error
        throw e;
      }

      if (debug) {
        await logger.logToStderr('Wil try to get token using principal_id (also known as object_id) param ...');
      }

      requestOptions.url = requestOptions.url.replace('&client_id=', '&principal_id=');
      requestOptions.headers['x-anonymous'] = true;

      try {
        const accessTokenResponse = await request.get<{ access_token: string; expires_on: string }>(requestOptions);
        return {
          accessToken: accessTokenResponse.access_token,
          expiresOn: new Date(parseInt(accessTokenResponse.expires_on) * 1000)
        };
      }
      catch (err: any) {
        // will give up and not try any further with the 'msi_res_id' (resource id) query string param
        // since it does not work with the Azure Functions api, but just with the Azure VM api
        if (err.error.code === 'EACCES') {
          // the CLI does not know if managed identity is actually assigned when EACCES code thrown
          // so show meaningful message since the raw error response could be misleading 
          return Promise.reject('Error while logging with Managed Identity. Please check if a Managed Identity is assigned to the current Azure resource.');
        }
        else {
          throw err;
        }
      }
    }
  }

  private async ensureAccessTokenWithFederatedIdentity(resource: string, logger: Logger, debug: boolean): Promise<AccessToken | null> {
    if (debug) {
      await logger.logToStderr('Trying to retrieve access token using federated identity...');
    }

    if (process.env.ACTIONS_ID_TOKEN_REQUEST_URL && process.env.ACTIONS_ID_TOKEN_REQUEST_TOKEN) {
      if (debug) {
        await logger.logToStderr('ACTIONS_ID_TOKEN_REQUEST_URL and ACTIONS_ID_TOKEN_REQUEST_TOKEN env variables found. The context is GitHub Actions...');
      }

      const federationToken = await this.getFederationTokenFromGithub(logger, debug);
      return this.getAccessTokenWithFederatedToken(resource, federationToken, logger, debug);
    }
    else if (process.env.SYSTEM_OIDCREQUESTURI) {
      if (debug) {
        await logger.logToStderr('SYSTEM_OIDCREQUESTURI env variable found. The context is Azure DevOps...');
      }

      if (!process.env.SYSTEM_ACCESSTOKEN) {
        throw new CommandError(`The SYSTEM_ACCESSTOKEN environment variable is not available. Please check the Azure DevOps pipeline task configuration. It should contain 'SYSTEM_ACCESSTOKEN: $(System.AccessToken)' in the env section.`);
      }

      const serviceConnectionId = process.env.AZURESUBSCRIPTION_SERVICE_CONNECTION_ID;
      const serviceConnectionAppId = process.env.AZURESUBSCRIPTION_CLIENT_ID;
      const serviceConnectionTenantId = process.env.AZURESUBSCRIPTION_TENANT_ID;
      const useServiceConnection = serviceConnectionId && serviceConnectionAppId && serviceConnectionTenantId;

      if (!useServiceConnection) {
        if (debug) {
          await logger.logToStderr('Not using a service connection. Run this command in an AzurePowerShell task to be able to use a service connection.');
        }

        if (!this.connection.appId || this.connection.tenant === 'common') {
          throw new CommandError('The appId and tenant parameters are required when not using a service connection.');
        }
      }
      else {
        if (debug) {
          if (this.connection.appId || this.connection.tenant !== 'common') {
            await logger.logToStderr('When using a service connection, the appId and tenant values are updated to the values of the service connection.');
          }

          await logger.logToStderr(`Using service connection '${serviceConnectionId}' with app Id '${serviceConnectionAppId}' and tenant Id '${serviceConnectionTenantId}'...`);
        }

        this.connection.appId = serviceConnectionAppId;
        this.connection.tenant = serviceConnectionTenantId;
      }

      const federationToken = await this.getFederationTokenFromAzureDevOps(logger, debug, serviceConnectionId);

      return this.getAccessTokenWithFederatedToken(resource, federationToken, logger, debug);
    }
    else if (process.env.GITLAB_CI) {
      if (debug) {
        await logger.logToStderr('GITLAB_CI env variable found. The context is GitLab CI/CD...');
      }

      if (!process.env.GITLAB_OIDC_TOKEN) {
        throw new CommandError('The `GITLAB_OIDC_TOKEN` environment variable is not available. Please add an id_tokens entry named GITLAB_OIDC_TOKEN with audience `api://AzureADTokenExchange` to the job.');
      }

      if (!this.connection.appId || this.connection.tenant === 'common') {
        throw new CommandError('The appId and tenant parameters are required when using federated identity in GitLab CI/CD.');
      }

      // GitLab's id_tokens feature mints the OIDC JWT directly into the configured job variable, so no
      // separate request to GitLab is needed to obtain the federation token before exchanging it with Entra ID.
      return this.getAccessTokenWithFederatedToken(resource, process.env.GITLAB_OIDC_TOKEN, logger, debug);
    }
    else {
      throw new CommandError('Federated identity is currently only supported in GitHub Actions, Azure DevOps and GitLab.');
    }
  }

  private async getFederationTokenFromGithub(logger: Logger, debug: boolean): Promise<string> {
    if (debug) {
      await logger.logToStderr('Retrieving GitHub federation token...');
    }

    const requestOptions: CliRequestOptions = {
      url: `${process.env.ACTIONS_ID_TOKEN_REQUEST_URL}&audience=${encodeURIComponent('api://AzureADTokenExchange')}`,
      headers: {
        Authorization: `Bearer ${process.env.ACTIONS_ID_TOKEN_REQUEST_TOKEN}`,
        Accept: 'application/json',
        'x-anonymous': true
      },
      responseType: 'json'
    };

    const accessTokenResponse = await request.get<{ value: string }>(requestOptions);

    return accessTokenResponse.value;
  }

  private async getFederationTokenFromAzureDevOps(logger: Logger, debug: boolean, serviceConnectionId?: string | undefined): Promise<string> {
    if (debug) {
      await logger.logToStderr('Retrieving Azure DevOps federation token...');
    }

    const urlSuffix = serviceConnectionId ? `&serviceConnectionId=${serviceConnectionId}` : '';

    const requestOptions: CliRequestOptions = {
      url: `${process.env.SYSTEM_OIDCREQUESTURI}?api-version=7.1${urlSuffix}`,
      headers: {
        Authorization: `Bearer ${process.env.SYSTEM_ACCESSTOKEN}`,
        Accept: 'application/json',
        'Content-Type': 'application/json',
        'x-anonymous': true
      },
      responseType: 'json'
    };

    const accessTokenResponse = await request.post<{ oidcToken: string }>(requestOptions);

    return accessTokenResponse.oidcToken;
  }

  private async getAccessTokenWithFederatedToken(resource: string, federatedToken: string, logger: Logger, debug: boolean): Promise<AccessToken | null> {
    if (debug) {
      await logger.logToStderr('Retrieving Entra ID Access Token with federated token...');
    }

    const queryParams = [
      'grant_type=client_credentials',
      `scope=${encodeURIComponent(`${resource}/.default`)}`,
      `client_id=${this.connection.appId}`,
      `client_assertion_type=${encodeURIComponent('urn:ietf:params:oauth:client-assertion-type:jwt-bearer')}`,
      `client_assertion=${federatedToken}`
    ];

    const requestOptions: CliRequestOptions = {
      url: `https://login.microsoftonline.com/${this.connection.tenant}/oauth2/v2.0/token`,
      headers: {
        accept: 'application/json',
        'x-anonymous': true,
        'Content-Type': 'application/x-www-form-urlencoded'
      },
      data: queryParams.join('&'),
      responseType: 'json'
    };

    const accessTokenResponse = await request.post<{ access_token: string; expires_in: string }>(requestOptions);

    const expiresIn = parseInt(accessTokenResponse.expires_in) * 1000;
    const now = new Date();

    return {
      accessToken: accessTokenResponse.access_token,
      expiresOn: new Date(now.getTime() + expiresIn)
    };
  }

  private async ensureAccessTokenWithSecret(resource: string, logger: Logger, debug: boolean, fetchNew: boolean): Promise<AccessToken | null> {
    this.clientApplication = await this.getConfidentialClient(logger, debug, undefined, undefined, this.connection.secret);
    return (this.clientApplication as Msal.ConfidentialClientApplication).acquireTokenByClientCredential({
      scopes: [`${resource}/.default`],
      skipCache: fetchNew
    });
  }

  private async calculateThumbprint(certificate: NodeForge.pki.Certificate): Promise<string> {
    const nodeForge = (await import('node-forge')).default;
    const { md, asn1, pki } = nodeForge;

    const messageDigest = md.sha1.create();
    messageDigest.update(asn1.toDer(pki.certificateToAsn1(certificate)).getBytes());
    return messageDigest.digest().toHex();
  }

  public static getResourceFromUrl(url: string): string {
    let resource: string = url;
    const pos: number = resource.indexOf('/', 8);
    if (pos > -1) {
      resource = resource.substring(0, pos);
    }

    if (resource === 'https://api.bap.microsoft.com' ||
      resource === 'https://api.powerapps.com' ||
      resource.endsWith('.api.bap.microsoft.com')) {
      resource = 'https://service.powerapps.com/';
    }

    if (resource === 'https://api.flow.microsoft.com') {
      resource = 'https://management.azure.com/';
    }

    if (resource === 'https://api.powerbi.com') {
      // api.powerbi.com is not a valid resource
      // we need to use https://analysis.windows.net/powerbi/api instead
      resource = 'https://analysis.windows.net/powerbi/api';
    }

    return resource;
  }

  private async getConnectionInfoFromStorage<TConn>(): Promise<TConn> {
    const tokenStorage = this.getConnectionStorage();
    const json: string = await tokenStorage.get();
    return JSON.parse(json);
  }

  public async storeConnectionInfo(): Promise<void> {
    const connectionStorage = this.getConnectionStorage();
    await connectionStorage.set(JSON.stringify(this.connection, Auth.omitSessionAccessTokens));

    let allConnections = await this.getAllConnections();

    if (this.connection.active) {
      allConnections = allConnections.filter(c =>
        c.identityId !== this.connection.identityId ||
        c.appId !== this.connection.appId ||
        c.tenant !== this.connection.tenant);
      allConnections.forEach(c => c.active = false);
      allConnections = [{ ...this.connection as any }, ...allConnections];
    }

    this._allConnections = allConnections;
    const allConnectionsStorage = this.getAllConnectionsStorage();
    await allConnectionsStorage.set(JSON.stringify(allConnections, Auth.omitSessionAccessTokens));
  }

  private static omitSessionAccessTokens(this: any, key: string, value: any): any {
    if (key === 'accessTokens' && this && (this.authType === AuthType.AccessToken || this.authType === AuthType.FedAuth)) {
      return {};
    }
    return value;
  }

  public async clearConnectionInfo(): Promise<void> {
    const connectionStorage = this.getConnectionStorage();
    const allConnectionsStorage = this.getAllConnectionsStorage();

    await connectionStorage.remove();
    await allConnectionsStorage.remove();

    // we need to manually clear MSAL cache, because MSAL doesn't have support
    // for logging out when using cert-based auth
    await msalCachePlugin.clearMsalCache();
  }

  public async removeConnectionInfo(connection: Connection, logger: Logger, debug: boolean): Promise<void> {
    const allConnections = await this.getAllConnections();
    const isCurrentConnection = this.connection.name === connection.name;

    this._allConnections = allConnections.filter(c => c.name !== connection.name);

    // Asserting identityId because it is optional, but required at this point.
    assert(connection.identityId !== undefined);

    // When using an application identity, there is no account in the MSAL TokenCache
    if (this.connection.authType !== AuthType.Certificate &&
      this.connection.authType !== AuthType.Secret &&
      this.connection.authType !== AuthType.Identity &&
      this.connection.authType !== AuthType.FederatedIdentity) {
      this.clientApplication = await this.getPublicClient(logger, debug);

      if (this.clientApplication) {
        const tokenCache = this.clientApplication.getTokenCache();
        const account = await tokenCache.getAccountByLocalId(connection.identityId);
        if (account !== null) {
          await tokenCache.removeAccount(account);
        }
      }
    }

    const connectionStorage = this.getConnectionStorage();
    const allConnectionsStorage = this.getAllConnectionsStorage();

    await allConnectionsStorage.set(JSON.stringify(this._allConnections, Auth.omitSessionAccessTokens));

    if (isCurrentConnection) {
      await connectionStorage.remove();
      this.connection.deactivate();
    }
  }

  public getConnectionStorage(): TokenStorage {
    return new FileTokenStorage(FileTokenStorage.connectionInfoFilePath());
  }


  public getAllConnectionsStorage(): TokenStorage {
    return new FileTokenStorage(FileTokenStorage.allConnectionsFilePath());
  }

  public static getEndpointForResource(resource: string, cloudType: CloudType): string {
    if (Auth.cloudEndpoints[cloudType] &&
      Auth.cloudEndpoints[cloudType][resource]) {
      return Auth.cloudEndpoints[cloudType][resource];
    }
    else {
      return resource;
    }
  }

  private async getAllConnectionsFromStorage(): Promise<Connection[]> {
    const connectionStorage = this.getAllConnectionsStorage();
    const json: string = await connectionStorage.get();
    return JSON.parse(json);
  }

  public async switchToConnection(connection: Connection): Promise<void> {
    this.connection.deactivate();
    this._connection = Object.assign(this._connection, connection);
    this._connection.active = true;
    await this.storeConnectionInfo();
  }

  public async updateConnection(connection: Connection, newName: string): Promise<void> {
    const allConnections = await this.getAllConnections();
    const existingConnection = allConnections.find(c => c.name === newName);
    const oldName = connection.name;

    if (existingConnection) {
      throw new CommandError(`The connection name '${newName}' is already in use.`);
    }

    connection.name = newName;

    if (this.connection.name === oldName) {
      this._connection.name = newName;
    }

    await this.storeConnectionInfo();
  }

  public async getConnection(name: string): Promise<Connection> {
    const allConnections = await this.getAllConnections();
    const connection = allConnections.find(i => i.name === name);

    if (!connection) {
      throw new CommandError(`The connection '${name}' cannot be found.`);
    }

    return connection;
  }

  public getConnectionDetails(connection: Connection): ConnectionDetails {
    // Asserting name and identityId because they are optional, but required at this point.    
    assert(connection.identityName !== undefined);
    assert(connection.name !== undefined);

    const details: ConnectionDetails = {
      connectionName: connection.name,
      connectedAs: connection.identityName,
      authType: connection.authType,
      appId: connection.appId,
      appTenant: connection.tenant,
      cloudType: CloudType[connection.cloudType]
    };

    return details;
  }
}

Auth.initialize();

export default new Auth();