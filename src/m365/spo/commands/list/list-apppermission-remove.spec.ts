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
import command from './list-apppermission-remove.js';
import { settingsNames } from '../../../../settingsNames.js';

describe(commands.LIST_APPPERMISSION_REMOVE, () => {
  let log: string[];
  let logger: Logger;
  let commandInfo: CommandInfo;
  let promptIssued: boolean = false;

  let deleteRequestStub: sinon.SinonStub;

  const webUrl = 'https://contoso.sharepoint.com/sites/sitecollection-name';
  const listId = '0cd891ef-afce-4e55-b836-fce03286cccf';
  const site = {
    "id": "contoso.sharepoint.com,00000000-0000-0000-0000-000000000000,00000000-0000-0000-0000-000000000000"
  };

  const response = {
    "value": [
      {
        "id": "permission1",
        "grantedToV2": {
          "application": {
            "displayName": "Foo",
            "id": "89ea5c94-7736-4e25-95ad-3fa95f62b66e"
          }
        }
      },
      {
        "id": "permission2",
        "grantedToV2": {
          "application": {
            "displayName": "SPRestSample",
            "id": "d05a2ddb-1f33-4de3-9335-3bfbe50411c5"
          }
        }
      }
    ]
  };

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

    sinon.stub(cli, 'promptForConfirmation').callsFake(() => {
      promptIssued = true;
      return Promise.resolve(false);
    });

    promptIssued = false;

    deleteRequestStub = sinon.stub(request, 'delete').callsFake(async (opts) => {
      if ((opts.url as string).indexOf('/permissions/') > -1) {
        return;
      }
      throw '';
    });
  });

  afterEach(() => {
    sinonUtil.restore([
      request.get,
      request.delete,
      cli.promptForConfirmation,
      cli.getSettingWithDefaultValue
    ]);
  });

  after(() => {
    sinon.restore();
    auth.connection.active = false;
  });

  it('has correct name', () => {
    assert.strictEqual(command.name, commands.LIST_APPPERMISSION_REMOVE);
  });

  it('has a description', () => {
    assert.notStrictEqual(command.description, null);
  });

  it('fails validation with an incorrect URL', async () => {
    sinon.stub(cli, 'getSettingWithDefaultValue').callsFake((settingName, defaultValue) => {
      if (settingName === settingsNames.prompt) {
        return false;
      }

      return defaultValue;
    });

    const actual = await command.validate({
      options: {
        webUrl: 'https;//contoso,sharepoint:com/sites/sitecollection-name',
        listId: listId,
        appId: '00000000-0000-0000-0000-000000000000'
      }
    }, commandInfo);
    assert.notStrictEqual(actual, true);
  });

  it('fails validation if the listId is not a valid GUID', async () => {
    const actual = await command.validate({
      options: {
        webUrl: webUrl,
        listId: '123',
        appId: '00000000-0000-0000-0000-000000000000'
      }
    }, commandInfo);
    assert.notStrictEqual(actual, true);
  });

  it('passes validation with a correct URL and a filter value', async () => {
    const actual = await command.validate({
      options: {
        webUrl: webUrl,
        listId: listId,
        appId: '00000000-0000-0000-0000-000000000000'
      }
    }, commandInfo);
    assert.strictEqual(actual, true);
  });

  it('fails validation if the appId is not a valid GUID', async () => {
    const actual = await command.validate({
      options: {
        webUrl: webUrl,
        listId: listId,
        appId: '123'
      }
    }, commandInfo);
    assert.notStrictEqual(actual, true);
  });

  it('fails validation if appId, appDisplayName and id options are not specified', async () => {
    sinon.stub(cli, 'getSettingWithDefaultValue').callsFake((settingName, defaultValue) => {
      if (settingName === settingsNames.prompt) {
        return false;
      }

      return defaultValue;
    });

    const actual = await command.validate({
      options: {
        webUrl: webUrl,
        listId: listId
      }
    }, commandInfo);
    assert.notStrictEqual(actual, true);
  });

  it('prompts before removing the list apppermission when force option not passed', async () => {
    await command.action(logger, {
      options: {
        webUrl: webUrl,
        listId: listId,
        appDisplayName: 'Foo'
      }
    });
    assert(promptIssued);
  });

  it('aborts removing the list apppermission when prompt not confirmed', async () => {
    sinonUtil.restore(cli.promptForConfirmation);

    sinon.stub(cli, 'promptForConfirmation').resolves(false);

    await command.action(logger, {
      options: {
        webUrl: webUrl,
        listId: listId,
        appDisplayName: 'Foo'
      }
    });
    assert(deleteRequestStub.notCalled);
  });

  it('removes list apppermission when prompt confirmed (debug)', async () => {
    sinonUtil.restore(cli.promptForConfirmation);

    sinon.stub(cli, 'promptForConfirmation').resolves(true);

    sinon.stub(request, 'get').callsFake(async (opts) => {
      if ((opts.url as string).indexOf('/v1.0/sites/') > -1) {
        return site;
      }
      throw 'Invalid request';
    });

    await command.action(logger, {
      options: {
        debug: true,
        webUrl: webUrl,
        listId: listId,
        id: 'permission1'
      }
    });
    assert(deleteRequestStub.called);
  });

  it('removes list apppermission with specified appId', async () => {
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
        if ((opts.url as string).indexOf(`/beta/sites/${site.id}/lists/${listId}/permissions`) > -1) {
          return response;
        }
        throw 'Invalid request';
      });

    await command.action(logger, {
      options: {
        webUrl: webUrl,
        listId: listId,
        appId: '89ea5c94-7736-4e25-95ad-3fa95f62b66e',
        force: true
      }
    });
    assert(deleteRequestStub.called);
  });

  it('removes list apppermission with specified appDisplayName', async () => {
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
        if ((opts.url as string).indexOf(`/beta/sites/${site.id}/lists/${listId}/permissions`) > -1) {
          return response;
        }
        throw 'Invalid request';
      });

    await command.action(logger, {
      options: {
        webUrl: webUrl,
        listId: listId,
        appDisplayName: 'SPRestSample',
        force: true
      }
    });
    assert(deleteRequestStub.called);
  });

  it('resolves the list by listTitle before removing', async () => {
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

    await command.action(logger, {
      options: {
        webUrl: webUrl,
        listTitle: 'Documents',
        id: 'permission1',
        force: true
      }
    });
    assert(deleteRequestStub.called);
  });

  it('handles error correctly', async () => {
    sinon.stub(request, 'get').callsFake(() => {
      throw 'An error has occurred';
    });

    await assert.rejects(command.action(logger, {
      options: {
        webUrl: webUrl,
        listId: listId,
        appDisplayName: 'Foo',
        force: true
      }
    } as any), new CommandError('An error has occurred'));
  });
});
