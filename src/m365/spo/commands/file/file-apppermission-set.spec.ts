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
import { GraphFileDetails } from '../../../../utils/spo.js';
import commands from '../../commands.js';
import command from './file-apppermission-set.js';
import { settingsNames } from '../../../../settingsNames.js';

describe(commands.FILE_APPPERMISSION_SET, () => {
  let log: string[];
  let logger: Logger;
  let loggerLogSpy: sinon.SinonSpy;
  let commandInfo: CommandInfo;

  const webUrl = 'https://contoso.sharepoint.com';
  const fileId = 'f09c4efe-b8c0-4e89-a166-03418661b89b';
  const fileDetailsResponse: GraphFileDetails = {
    SiteId: '0f9b8f4f-0e8e-4630-bb0a-501442db9b64',
    VroomItemID: '013TMHP6UOOSLON57HT5GLKEU7R5UGWZVK',
    VroomDriveID: 'b!T4-bD44OMEa7ClAUQtubZID9tc40pGJKpguycvELod_Gx-lo4ZQiRJ7vylonTufG'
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
            "displayName": "TeamsBotDemo5",
            "id": "cca00169-d38b-462f-a3b4-f3566b162f2d"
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
    loggerLogSpy = sinon.spy(logger, 'log');
  });

  afterEach(() => {
    sinonUtil.restore([
      request.get,
      request.patch,
      cli.getSettingWithDefaultValue
    ]);
  });

  after(() => {
    sinon.restore();
    auth.connection.active = false;
  });

  it('has correct name', () => {
    assert.strictEqual(command.name, commands.FILE_APPPERMISSION_SET);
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
        webUrl: 'https;//contoso,sharepoint:com',
        fileId: fileId,
        permission: 'write',
        appId: '89ea5c94-7736-4e25-95ad-3fa95f62b66e'
      }
    }, commandInfo);
    assert.notStrictEqual(actual, true);
  });

  it('fails validation if id, appId, and appDisplayName options are not specified', async () => {
    sinon.stub(cli, 'getSettingWithDefaultValue').callsFake((settingName, defaultValue) => {
      if (settingName === settingsNames.prompt) {
        return false;
      }

      return defaultValue;
    });

    const actual = await command.validate({
      options: {
        webUrl: webUrl,
        fileId: fileId,
        permission: 'write'
      }
    }, commandInfo);
    assert.notStrictEqual(actual, true);
  });

  it('passes validation with a correct URL', async () => {
    const actual = await command.validate({
      options: {
        webUrl: webUrl,
        fileId: fileId,
        permission: 'write',
        appId: '89ea5c94-7736-4e25-95ad-3fa95f62b66e'
      }
    }, commandInfo);
    assert.strictEqual(actual, true);
  });

  it('fails validation if invalid value specified for permission', async () => {
    const actual = await command.validate({
      options: {
        webUrl: webUrl,
        fileId: fileId,
        permission: 'Invalid',
        appId: '89ea5c94-7736-4e25-95ad-3fa95f62b66e'
      }
    }, commandInfo);
    assert.notStrictEqual(actual, true);
  });

  it('fails when the specified app permission does not exist', async () => {
    const getRequestStub = sinon.stub(request, 'get');
    getRequestStub.onCall(0)
      .callsFake(async (opts) => {
        if (opts.url === `${webUrl}/_api/web/GetFileById('${fileId}')?$select=SiteId,VroomItemId,VroomDriveId`) {
          return fileDetailsResponse;
        }
        throw 'Invalid request';
      });

    getRequestStub.onCall(1)
      .callsFake(async (opts) => {
        if ((opts.url as string).indexOf(`/beta/drives/${fileDetailsResponse.VroomDriveID}/items/${fileDetailsResponse.VroomItemID}/permissions`) > -1) {
          return { value: [] };
        }
        throw 'Invalid request';
      });

    await assert.rejects(command.action(logger, {
      options: {
        debug: true,
        webUrl: webUrl,
        fileId: fileId,
        permission: 'write',
        appId: '89ea5c94-7736-4e25-95ad-3fa95f62b66e'
      }
    } as any), new CommandError('The specified app permission does not exist'));
  });

  it('updates an application permission for the file by appId', async () => {
    const getRequestStub = sinon.stub(request, 'get');
    getRequestStub.onCall(0)
      .callsFake(async (opts) => {
        if (opts.url === `${webUrl}/_api/web/GetFileById('${fileId}')?$select=SiteId,VroomItemId,VroomDriveId`) {
          return fileDetailsResponse;
        }
        throw 'Invalid request';
      });

    getRequestStub.onCall(1)
      .callsFake(async (opts) => {
        if ((opts.url as string).indexOf(`/beta/drives/${fileDetailsResponse.VroomDriveID}/items/${fileDetailsResponse.VroomItemID}/permissions`) > -1) {
          return response;
        }
        throw 'Invalid request';
      });

    sinon.stub(request, 'patch').callsFake(async (opts) => {
      if ((opts.url as string).indexOf(`/permissions/permission1`) > -1) {
        return {
          "id": "permission1",
          "roles": ["write"],
          "grantedToV2": { "application": { "id": "89ea5c94-7736-4e25-95ad-3fa95f62b66e" } }
        };
      }
      throw 'Invalid request';
    });

    await command.action(logger, {
      options: {
        webUrl: webUrl,
        fileId: fileId,
        permission: 'write',
        appId: '89ea5c94-7736-4e25-95ad-3fa95f62b66e',
        output: 'json'
      }
    });

    assert(loggerLogSpy.calledWith({
      "id": "permission1",
      "roles": ["write"],
      "grantedToV2": { "application": { "id": "89ea5c94-7736-4e25-95ad-3fa95f62b66e" } }
    }));
  });

  it('updates an application permission for the file by id', async () => {
    sinon.stub(request, 'get').callsFake(async (opts) => {
      if (opts.url === `${webUrl}/_api/web/GetFileById('${fileId}')?$select=SiteId,VroomItemId,VroomDriveId`) {
        return fileDetailsResponse;
      }
      throw 'Invalid request';
    });

    sinon.stub(request, 'patch').callsFake(async (opts) => {
      if ((opts.url as string).indexOf(`/permissions/permission1`) > -1) {
        return {
          "id": "permission1",
          "roles": ["owner"],
          "grantedToV2": { "application": { "id": "89ea5c94-7736-4e25-95ad-3fa95f62b66e" } }
        };
      }
      throw 'Invalid request';
    });

    await command.action(logger, {
      options: {
        webUrl: webUrl,
        fileId: fileId,
        permission: 'owner',
        id: 'permission1',
        output: 'json'
      }
    });

    assert(loggerLogSpy.calledWith({
      "id": "permission1",
      "roles": ["owner"],
      "grantedToV2": { "application": { "id": "89ea5c94-7736-4e25-95ad-3fa95f62b66e" } }
    }));
  });

  it('handles error correctly', async () => {
    sinon.stub(request, 'get').callsFake(() => {
      throw 'An error has occurred';
    });

    await assert.rejects(command.action(logger, {
      options: {
        webUrl: webUrl,
        fileId: fileId,
        permission: 'write',
        appId: '89ea5c94-7736-4e25-95ad-3fa95f62b66e'
      }
    } as any), new CommandError('An error has occurred'));
  });
});
