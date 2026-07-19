import assert from 'assert';
import sinon from 'sinon';
import auth from '../../../../Auth.js';
import { cli } from '../../../../cli/cli.js';
import { CommandInfo } from '../../../../cli/CommandInfo.js';
import { Logger } from '../../../../cli/Logger.js';
import { CommandError } from '../../../../Command.js';
import request from '../../../../request.js';
import { telemetry } from '../../../../telemetry.js';
import { pid } from '../../../../utils/pid.js';
import { session } from '../../../../utils/session.js';
import { sinonUtil } from '../../../../utils/sinonUtil.js';
import commands from '../../commands.js';
import command from './list-apppermission-add.js';
import { settingsNames } from '../../../../settingsNames.js';

describe(commands.LIST_APPPERMISSION_ADD, () => {
  let log: string[];
  let logger: Logger;
  let loggerLogSpy: sinon.SinonSpy;
  let commandInfo: CommandInfo;

  const webUrl = 'https://contoso.sharepoint.com/sites/sitecollection-name';
  const listId = '0cd891ef-afce-4e55-b836-fce03286cccf';
  const site = {
    "id": "contoso.sharepoint.com,00000000-0000-0000-0000-000000000000,00000000-0000-0000-0000-000000000000"
  };
  const applicationMock = { "value": [{ "appId": "89ea5c94-7736-4e25-95ad-3fa95f62b66e", "displayName": "Foo App" }] };

  before(() => {
    sinon.stub(auth, 'restoreAuth').resolves();
    sinon.stub(telemetry, 'trackEvent').resolves();
    sinon.stub(pid, 'getProcessName').returns('');
    sinon.stub(session, 'getId').returns('');
    auth.connection.active = true;
    commandInfo = cli.getCommandInfo(command);
  });

  beforeEach(() => {
    log = [];
    logger = {
      log: async (msg: string) => {
        log.push(msg);
      },
      logRaw: async (msg: string) => {
        log.push(msg);
      },
      logToStderr: async (msg: string) => {
        log.push(msg);
      }
    };
    loggerLogSpy = sinon.spy(logger, 'log');
  });

  afterEach(() => {
    sinonUtil.restore([
      request.get,
      request.post,
      cli.getSettingWithDefaultValue
    ]);
  });

  after(() => {
    sinon.restore();
    auth.connection.active = false;
  });

  it('has correct name', () => {
    assert.strictEqual(command.name, commands.LIST_APPPERMISSION_ADD);
  });

  it('has a description', () => {
    assert.notStrictEqual(command.description, null);
  });

  it('fails validation with an incorrect URL', async () => {
    const actual = await command.validate({
      options: {
        webUrl: 'https;//contoso,sharepoint:com/sites/sitecollection-name',
        listId: listId,
        permission: 'write',
        appId: '89ea5c94-7736-4e25-95ad-3fa95f62b66e'
      }
    }, commandInfo);
    assert.notStrictEqual(actual, true);
  });

  it('fails validation if the listId is not a valid GUID', async () => {
    const actual = await command.validate({
      options: {
        webUrl: webUrl,
        listId: '123',
        permission: 'write',
        appId: '89ea5c94-7736-4e25-95ad-3fa95f62b66e'
      }
    }, commandInfo);
    assert.notStrictEqual(actual, true);
  });

  it('fails validation if the appId is not a valid GUID', async () => {
    const actual = await command.validate({
      options: {
        webUrl: webUrl,
        listId: listId,
        permission: 'write',
        appId: '123'
      }
    }, commandInfo);
    assert.notStrictEqual(actual, true);
  });

  it('fails validation if neither listId, listTitle nor listUrl are specified', async () => {
    sinon.stub(cli, 'getSettingWithDefaultValue').callsFake((settingName, defaultValue) => {
      if (settingName === settingsNames.prompt) {
        return false;
      }

      return defaultValue;
    });

    const actual = await command.validate({
      options: {
        webUrl: webUrl,
        permission: 'write',
        appId: '89ea5c94-7736-4e25-95ad-3fa95f62b66e'
      }
    }, commandInfo);
    assert.notStrictEqual(actual, true);
  });

  it('fails validation if both appId and appDisplayName options are not specified', async () => {
    sinon.stub(cli, 'getSettingWithDefaultValue').callsFake((settingName, defaultValue) => {
      if (settingName === settingsNames.prompt) {
        return false;
      }

      return defaultValue;
    });

    const actual = await command.validate({
      options: {
        webUrl: webUrl,
        listId: listId,
        permission: 'write'
      }
    }, commandInfo);
    assert.notStrictEqual(actual, true);
  });

  it('fails validation if invalid value specified for permission', async () => {
    const actual = await command.validate({
      options: {
        webUrl: webUrl,
        listId: listId,
        permission: 'Invalid',
        appId: '89ea5c94-7736-4e25-95ad-3fa95f62b66e'
      }
    }, commandInfo);
    assert.notStrictEqual(actual, true);
  });

  it('passes validation with a correct URL and listId', async () => {
    const actual = await command.validate({
      options: {
        webUrl: webUrl,
        listId: listId,
        permission: 'write',
        appId: '89ea5c94-7736-4e25-95ad-3fa95f62b66e'
      }
    }, commandInfo);
    assert.strictEqual(actual, true);
  });

  it('fails to get Microsoft Entra app when Microsoft Entra app does not exist', async () => {
    const getRequestStub = sinon.stub(request, 'get');
    getRequestStub.onCall(0)
      .callsFake(async (opts) => {
        if ((opts.url as string).indexOf('/v1.0/sites/') > -1) {
          return site;
        }
        throw 'Invalid request';
      });

    getRequestStub.onCall(1)
      .callsFake(async (opts) => {
        if ((opts.url as string).indexOf('/v1.0/myorganization/servicePrincipals?$select=appId,displayName&$filter=') > -1) {
          return { value: [] };
        }
        throw 'Invalid request';
      });

    await assert.rejects(command.action(logger, {
      options: {
        webUrl: webUrl,
        listId: listId,
        permission: 'write',
        appId: '89ea5c94-7736-4e25-95ad-3fa95f62b66e'
      }
    } as any), new CommandError('The specified Microsoft Entra app does not exist'));
  });

  it('fails when multiple Microsoft Entra apps with same name exist', async () => {
    const getRequestStub = sinon.stub(request, 'get');
    getRequestStub.onCall(0)
      .callsFake(async (opts) => {
        if ((opts.url as string).indexOf('/v1.0/sites/') > -1) {
          return site;
        }
        throw 'Invalid request';
      });

    getRequestStub.onCall(1)
      .callsFake(async (opts) => {
        if ((opts.url as string).indexOf('/v1.0/myorganization/servicePrincipals?$select=appId,displayName&') > -1) {
          return {
            "value": [
              { "appId": "3166f9d8-f4e9-4b56-b634-dafcc9ecba8e", "displayName": "Foo App" },
              { "appId": "9bd7b7c0-e4a7-4b85-b0c6-20aaca0e25b7", "displayName": "Foo App" }
            ]
          };
        }
        throw 'Invalid request';
      });

    await assert.rejects(command.action(logger, {
      options: {
        webUrl: webUrl,
        listId: listId,
        permission: 'write',
        appDisplayName: 'Foo App'
      }
    } as any), new CommandError('Multiple Microsoft Entra apps with displayName Foo App found: 3166f9d8-f4e9-4b56-b634-dafcc9ecba8e,9bd7b7c0-e4a7-4b85-b0c6-20aaca0e25b7'));
  });

  it('adds an application permission to the list by listId and appId', async () => {
    const getRequestStub = sinon.stub(request, 'get');
    getRequestStub.onCall(0)
      .callsFake(async (opts) => {
        if ((opts.url as string).indexOf('/v1.0/sites/') > -1) {
          return site;
        }
        throw 'Invalid request';
      });

    getRequestStub.onCall(1)
      .callsFake(async (opts) => {
        if ((opts.url as string).indexOf('/v1.0/myorganization/servicePrincipals?$select=appId,displayName&') > -1) {
          return applicationMock;
        }
        throw 'Invalid request';
      });

    const postRequestStub = sinon.stub(request, 'post').callsFake(async (opts) => {
      if ((opts.url as string).indexOf(`/beta/sites/${site.id}/lists/${listId}/permissions`) > -1) {
        return {
          "id": "aTowaS50fG1zLnNwLmV4dHxjY2EwMDE2OS1kMzhiLTQ2MmYtYTNiNC1mMzU2NmIxNjJmMmRAZGUzNDhiYzctMWFlYi00NDA2LThjYjMtOTdkYjAyMWNhZGI0",
          "roles": ["write"],
          "grantedToV2": {
            "application": {
              "displayName": "Foo App",
              "id": "89ea5c94-7736-4e25-95ad-3fa95f62b66e"
            }
          }
        };
      }
      throw 'Invalid request';
    });

    await command.action(logger, {
      options: {
        webUrl: webUrl,
        listId: listId,
        permission: 'write',
        appId: '89ea5c94-7736-4e25-95ad-3fa95f62b66e',
        output: 'json'
      }
    });

    assert.deepStrictEqual(postRequestStub.firstCall.args[0].data, {
      roles: ['write'],
      grantedToV2: {
        application: {
          id: '89ea5c94-7736-4e25-95ad-3fa95f62b66e',
          displayName: 'Foo App'
        }
      }
    });
    assert(loggerLogSpy.calledWith({
      "id": "aTowaS50fG1zLnNwLmV4dHxjY2EwMDE2OS1kMzhiLTQ2MmYtYTNiNC1mMzU2NmIxNjJmMmRAZGUzNDhiYzctMWFlYi00NDA2LThjYjMtOTdkYjAyMWNhZGI0",
      "roles": ["write"],
      "grantedToV2": {
        "application": {
          "displayName": "Foo App",
          "id": "89ea5c94-7736-4e25-95ad-3fa95f62b66e"
        }
      }
    }));
  });

  it('adds an application permission to the list resolved by listTitle', async () => {
    const getRequestStub = sinon.stub(request, 'get');
    getRequestStub.onCall(0)
      .callsFake(async (opts) => {
        if ((opts.url as string).indexOf('/v1.0/sites/') > -1) {
          return site;
        }
        throw 'Invalid request';
      });

    getRequestStub.onCall(1)
      .callsFake(async (opts) => {
        if ((opts.url as string).indexOf(`/_api/web/lists/getByTitle('Documents')`) > -1) {
          return { Id: listId };
        }
        throw 'Invalid request';
      });

    getRequestStub.onCall(2)
      .callsFake(async (opts) => {
        if ((opts.url as string).indexOf('/v1.0/myorganization/servicePrincipals?$select=appId,displayName&') > -1) {
          return applicationMock;
        }
        throw 'Invalid request';
      });

    sinon.stub(request, 'post').callsFake(async (opts) => {
      if ((opts.url as string).indexOf(`/beta/sites/${site.id}/lists/${listId}/permissions`) > -1) {
        return {
          "id": "aTowaS50fG1zLnNwLmV4dHxjY2EwMDE2OS1kMzhiLTQ2MmYtYTNiNC1mMzU2NmIxNjJmMmRAZGUzNDhiYzctMWFlYi00NDA2LThjYjMtOTdkYjAyMWNhZGI0",
          "roles": ["read"],
          "grantedToV2": {
            "application": {
              "displayName": "Foo App",
              "id": "89ea5c94-7736-4e25-95ad-3fa95f62b66e"
            }
          }
        };
      }
      throw 'Invalid request';
    });

    await command.action(logger, {
      options: {
        webUrl: webUrl,
        listTitle: 'Documents',
        permission: 'read',
        appId: '89ea5c94-7736-4e25-95ad-3fa95f62b66e',
        appDisplayName: 'Foo App',
        output: 'json'
      }
    });

    assert(loggerLogSpy.called);
  });

  it('handles error correctly', async () => {
    sinon.stub(request, 'get').callsFake(() => {
      throw 'An error has occurred';
    });

    await assert.rejects(command.action(logger, {
      options: {
        webUrl: webUrl,
        listId: listId,
        permission: 'write',
        appId: '89ea5c94-7736-4e25-95ad-3fa95f62b66e'
      }
    } as any), new CommandError('An error has occurred'));
  });
});
