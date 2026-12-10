import assert from 'assert';
import sinon from 'sinon';
import { telemetry } from '../../telemetry.js';
import auth, { AuthType } from '../../Auth.js';
import { Logger } from '../../cli/Logger.js';
import { CommandError } from '../../Command.js';
import { pid } from '../../utils/pid.js';
import { session } from '../../utils/session.js';
import { sinonUtil } from '../../utils/sinonUtil.js';
import GraphCommand from './GraphCommand.js';

class MockCommand extends GraphCommand {
  public get name(): string {
    return 'mock';
  }

  public get description(): string {
    return 'Mock command';
  }

  public async commandAction(): Promise<void> {
  }

  public commandHelp(): void {
  }
}

describe('GraphCommand', () => {
  before(() => {
    sinon.stub(telemetry, 'trackEvent').resolves();
    sinon.stub(pid, 'getProcessName').returns('');
    sinon.stub(session, 'getId').returns('');
  });

  afterEach(() => {
    sinonUtil.restore(auth.restoreAuth);
  });

  after(() => {
    sinon.restore();
  });

  it('correctly reports an error while restoring auth info', async () => {
    sinon.stub(auth, 'restoreAuth').callsFake(async () => { throw 'An error has occurred'; });
    const command = new MockCommand();
    const logger: Logger = {
      log: async () => { },
      logRaw: async () => { },
      logToStderr: async () => { }
    };
    await assert.rejects(command.action(logger, { options: {} } as any), new CommandError('An error has occurred'));
  });

  it('doesn\'t execute command when error occurred while restoring auth info', async () => {
    sinon.stub(auth, 'restoreAuth').rejects(new Error('An error has occurred'));
    const command = new MockCommand();
    const logger: Logger = {
      log: async () => { },
      logRaw: async () => { },
      logToStderr: async () => { }
    };
    const commandCommandActionSpy = sinon.spy(command, 'commandAction');
    await assert.rejects(command.action(logger, { options: {} }));
    assert(commandCommandActionSpy.notCalled);
  });

  it('doesn\'t execute command when not logged in', async () => {
    sinon.stub(auth, 'restoreAuth').resolves();
    const command = new MockCommand();
    const logger: Logger = {
      log: async () => { },
      logRaw: async () => { },
      logToStderr: async () => { }
    };
    auth.connection.active = false;
    const commandCommandActionSpy = sinon.spy(command, 'commandAction');
    await assert.rejects(command.action(logger, { options: {} }));
    assert(commandCommandActionSpy.notCalled);
  });

  it('executes command when logged in', async () => {
    sinon.stub(auth, 'restoreAuth').resolves();
    const command = new MockCommand();
    const logger: Logger = {
      log: async () => { },
      logRaw: async () => { },
      logToStderr: async () => { }
    };
    auth.connection.active = true;
    const commandCommandActionSpy = sinon.spy(command, 'commandAction');
    await command.action(logger, { options: {} });
    assert(commandCommandActionSpy.called);
  });

  it('reports why a session-file connection has no Graph token', async () => {
    sinon.stub(auth, 'restoreAuth').resolves();
    const ensureAccessToken = sinon.stub(auth, 'ensureAccessToken').rejects(new Error('Access token session has expired.'));
    const command = new MockCommand();
    const logger: Logger = {
      log: async () => { },
      logRaw: async () => { },
      logToStderr: async () => { }
    };
    const originalAuthType = auth.connection.authType;
    const originalAccessTokens = auth.connection.accessTokens;
    auth.connection.active = true;
    auth.connection.authType = AuthType.FedAuth;
    auth.connection.accessTokens = {};
    const commandCommandActionSpy = sinon.spy(command, 'commandAction');
    try {
      await assert.rejects(command.action(logger, { options: {} }), new CommandError('Access token session has expired.'));
      assert(commandCommandActionSpy.notCalled);
      assert(ensureAccessToken.calledWith('https://graph.microsoft.com'));
    }
    finally {
      auth.connection.authType = originalAuthType;
      auth.connection.accessTokens = originalAccessTokens;
      ensureAccessToken.restore();
    }
  });

  it('executes command when a session-file connection has a Graph token', async () => {
    sinon.stub(auth, 'restoreAuth').resolves();
    const ensureAccessToken = sinon.stub(auth, 'ensureAccessToken').resolves('token');
    const command = new MockCommand();
    const logger: Logger = {
      log: async () => { },
      logRaw: async () => { },
      logToStderr: async () => { }
    };
    const originalAuthType = auth.connection.authType;
    const originalAccessTokens = auth.connection.accessTokens;
    auth.connection.active = true;
    auth.connection.authType = AuthType.AccessToken;
    auth.connection.accessTokens = { 'https://graph.microsoft.com': { accessToken: 'token', expiresOn: new Date(Date.now() + 3600000) } };
    const commandCommandActionSpy = sinon.spy(command, 'commandAction');
    try {
      await command.action(logger, { options: {} });
      assert(commandCommandActionSpy.called);
      assert(ensureAccessToken.notCalled);
    }
    finally {
      auth.connection.authType = originalAuthType;
      auth.connection.accessTokens = originalAccessTokens;
      ensureAccessToken.restore();
    }
  });

  it('executes command when a session-file connection loads its Graph token on demand', async () => {
    sinon.stub(auth, 'restoreAuth').resolves();
    const ensureAccessToken = sinon.stub(auth, 'ensureAccessToken').resolves('token');
    const command = new MockCommand();
    const logger: Logger = {
      log: async () => { },
      logRaw: async () => { },
      logToStderr: async () => { }
    };
    const originalAuthType = auth.connection.authType;
    const originalAccessTokens = auth.connection.accessTokens;
    auth.connection.active = true;
    auth.connection.authType = AuthType.FedAuth;
    auth.connection.accessTokens = {};
    const commandCommandActionSpy = sinon.spy(command, 'commandAction');
    try {
      await command.action(logger, { options: {} });
      assert(commandCommandActionSpy.called);
      assert(ensureAccessToken.calledOnce);
    }
    finally {
      auth.connection.authType = originalAuthType;
      auth.connection.accessTokens = originalAccessTokens;
      ensureAccessToken.restore();
    }
  });

  it('returns correct resource', () => {
    const command = new MockCommand();
    assert.strictEqual((command as any).resource, 'https://graph.microsoft.com');
  });
});
