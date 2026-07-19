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
import command from './file-apppermission-remove.js';
import { settingsNames } from '../../../../settingsNames.js';

describe(commands.FILE_APPPERMISSION_REMOVE, () => {
  let log: string[];
  let logger: Logger;
  let commandInfo: CommandInfo;
  let promptIssued: boolean = false;

  let deleteRequestStub: sinon.SinonStub;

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
    assert.strictEqual(command.name, commands.FILE_APPPERMISSION_REMOVE);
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
        appId: '00000000-0000-0000-0000-000000000000'
      }
    }, commandInfo);
    assert.notStrictEqual(actual, true);
  });

  it('passes validation with a correct URL and a filter value', async () => {
    const actual = await command.validate({
      options: {
        webUrl: webUrl,
        fileId: fileId,
        appId: '00000000-0000-0000-0000-000000000000'
      }
    }, commandInfo);
    assert.strictEqual(actual, true);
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
        fileId: fileId
      }
    }, commandInfo);
    assert.notStrictEqual(actual, true);
  });

  it('prompts before removing the file apppermission when force option not passed', async () => {
    await command.action(logger, {
      options: {
        webUrl: webUrl,
        fileId: fileId,
        appDisplayName: 'Foo'
      }
    });
    assert(promptIssued);
  });

  it('aborts removing the file apppermission when prompt not confirmed', async () => {
    sinonUtil.restore(cli.promptForConfirmation);

    sinon.stub(cli, 'promptForConfirmation').resolves(false);

    await command.action(logger, {
      options: {
        webUrl: webUrl,
        fileId: fileId,
        appDisplayName: 'Foo'
      }
    });
    assert(deleteRequestStub.notCalled);
  });

  it('removes file apppermission when prompt confirmed (debug)', async () => {
    sinonUtil.restore(cli.promptForConfirmation);

    sinon.stub(cli, 'promptForConfirmation').resolves(true);

    sinon.stub(request, 'get').callsFake(async (opts) => {
      if (opts.url === `${webUrl}/_api/web/GetFileById('${fileId}')?$select=SiteId,VroomItemId,VroomDriveId`) {
        return fileDetailsResponse;
      }
      throw 'Invalid request';
    });

    await command.action(logger, {
      options: {
        debug: true,
        webUrl: webUrl,
        fileId: fileId,
        id: 'permission1'
      }
    });
    assert(deleteRequestStub.called);
  });

  it('removes file apppermission with specified appId', async () => {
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

    await command.action(logger, {
      options: {
        webUrl: webUrl,
        fileId: fileId,
        appId: '89ea5c94-7736-4e25-95ad-3fa95f62b66e',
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
        fileId: fileId,
        appDisplayName: 'Foo',
        force: true
      }
    } as any), new CommandError('An error has occurred'));
  });
});
