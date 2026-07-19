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
import command from './list-apppermission-get.js';

describe(commands.LIST_APPPERMISSION_GET, () => {
  let log: any[];
  let logger: Logger;
  let loggerLogSpy: sinon.SinonSpy;
  let commandInfo: CommandInfo;

  const webUrl = 'https://contoso.sharepoint.com/sites/sitecollection-name';
  const listId = '0cd891ef-afce-4e55-b836-fce03286cccf';
  const permissionId = 'aTowaS50fG1zLnNwLmV4dHxmYzE1MzRlNy0yNTlkLTQ4MmEtODY4OC1kNmEzM2Q5YTBhMmNAZWUyYjdjMGMtZDI1My00YjI3LTk0NmItMDYzZGM4OWNlOGMy';
  const site = {
    "id": "contoso.sharepoint.com,00000000-0000-0000-0000-000000000000,00000000-0000-0000-0000-000000000000"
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
    loggerLogSpy = sinon.spy(logger, 'log');
  });

  afterEach(() => {
    sinonUtil.restore([
      request.get
    ]);
  });

  after(() => {
    sinon.restore();
    auth.connection.active = false;
  });

  it('has correct name', () => {
    assert.strictEqual(command.name, commands.LIST_APPPERMISSION_GET);
  });

  it('has a description', () => {
    assert.notStrictEqual(command.description, null);
  });

  it('fails validation with an incorrect URL', async () => {
    const actual = await command.validate({
      options: {
        webUrl: 'https;//contoso,sharepoint:com/sites/sitecollection-name',
        listId: listId,
        id: permissionId
      }
    }, commandInfo);
    assert.notStrictEqual(actual, true);
  });

  it('fails validation if the listId is not a valid GUID', async () => {
    const actual = await command.validate({
      options: {
        webUrl: webUrl,
        listId: '123',
        id: permissionId
      }
    }, commandInfo);
    assert.notStrictEqual(actual, true);
  });

  it('passes validation with a correct URL and listId', async () => {
    const actual = await command.validate({
      options: {
        webUrl: webUrl,
        listId: listId,
        id: permissionId
      }
    }, commandInfo);
    assert.strictEqual(actual, true);
  });

  it('returns a specific application permission for the list', async () => {
    const response = {
      "id": permissionId,
      "roles": ["write"],
      "grantedToV2": {
        "application": {
          "displayName": "Selected",
          "id": "fc1534e7-259d-482a-8688-d6a33d9a0a2c"
        }
      }
    };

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
        if ((opts.url as string).indexOf(`/beta/sites/${site.id}/lists/${listId}/permissions/${permissionId}`) > -1) {
          return response;
        }
        throw 'Invalid request';
      });

    await command.action(logger, {
      options: {
        webUrl: webUrl,
        listId: listId,
        id: permissionId,
        output: 'json'
      }
    });

    assert(loggerLogSpy.calledWith({
      appDisplayName: 'Selected',
      appId: 'fc1534e7-259d-482a-8688-d6a33d9a0a2c',
      permissionId: permissionId,
      roles: 'write'
    }));
  });

  it('resolves the list by listTitle', async () => {
    const response = {
      "id": permissionId,
      "roles": ["read", "write"],
      "grantedToV2": {
        "application": {
          "displayName": "Selected",
          "id": "fc1534e7-259d-482a-8688-d6a33d9a0a2c"
        }
      }
    };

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
        if ((opts.url as string).indexOf(`/beta/sites/${site.id}/lists/${listId}/permissions/${permissionId}`) > -1) {
          return response;
        }
        throw 'Invalid request';
      });

    await command.action(logger, {
      options: {
        webUrl: webUrl,
        listTitle: 'Documents',
        id: permissionId,
        output: 'json'
      }
    });

    assert(loggerLogSpy.calledWith({
      appDisplayName: 'Selected',
      appId: 'fc1534e7-259d-482a-8688-d6a33d9a0a2c',
      permissionId: permissionId,
      roles: 'read,write'
    }));
  });

  it('handles error correctly', async () => {
    const error = {
      "error": {
        "code": "itemNotFound",
        "message": "Item not found"
      }
    };

    sinon.stub(request, 'get').callsFake(async (opts) => {
      if ((opts.url as string).indexOf('/v1.0/sites/') > -1) {
        return site;
      }
      throw error;
    });

    await assert.rejects(command.action(logger, {
      options: {
        webUrl: webUrl,
        listId: listId,
        id: permissionId
      }
    } as any), new CommandError('Item not found'));
  });
});
