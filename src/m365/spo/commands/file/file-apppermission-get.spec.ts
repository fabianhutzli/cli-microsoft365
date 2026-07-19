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
import command from './file-apppermission-get.js';

describe(commands.FILE_APPPERMISSION_GET, () => {
  let log: any[];
  let logger: Logger;
  let loggerLogSpy: sinon.SinonSpy;
  let commandInfo: CommandInfo;

  const webUrl = 'https://contoso.sharepoint.com';
  const fileId = 'f09c4efe-b8c0-4e89-a166-03418661b89b';
  const permissionId = 'aTowaS50fG1zLnNwLmV4dHxmYzE1MzRlNy0yNTlkLTQ4MmEtODY4OC1kNmEzM2Q5YTBhMmNAZWUyYjdjMGMtZDI1My00YjI3LTk0NmItMDYzZGM4OWNlOGMy';
  const fileDetailsResponse: GraphFileDetails = {
    SiteId: '0f9b8f4f-0e8e-4630-bb0a-501442db9b64',
    VroomItemID: '013TMHP6UOOSLON57HT5GLKEU7R5UGWZVK',
    VroomDriveID: 'b!T4-bD44OMEa7ClAUQtubZID9tc40pGJKpguycvELod_Gx-lo4ZQiRJ7vylonTufG'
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
    assert.strictEqual(command.name, commands.FILE_APPPERMISSION_GET);
  });

  it('has a description', () => {
    assert.notStrictEqual(command.description, null);
  });

  it('fails validation with an incorrect URL', async () => {
    const actual = await command.validate({
      options: {
        webUrl: 'https;//contoso,sharepoint:com',
        fileId: fileId,
        id: permissionId
      }
    }, commandInfo);
    assert.notStrictEqual(actual, true);
  });

  it('fails validation if the fileId is not a valid GUID', async () => {
    const actual = await command.validate({
      options: {
        webUrl: webUrl,
        fileId: '123',
        id: permissionId
      }
    }, commandInfo);
    assert.notStrictEqual(actual, true);
  });

  it('passes validation with a correct URL and fileId', async () => {
    const actual = await command.validate({
      options: {
        webUrl: webUrl,
        fileId: fileId,
        id: permissionId
      }
    }, commandInfo);
    assert.strictEqual(actual, true);
  });

  it('returns a specific application permission for the file', async () => {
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
        if (opts.url === `${webUrl}/_api/web/GetFileById('${fileId}')?$select=SiteId,VroomItemId,VroomDriveId`) {
          return fileDetailsResponse;
        }
        throw 'Invalid request';
      });

    getRequestStub.onCall(1)
      .callsFake(async (opts) => {
        if ((opts.url as string).indexOf(`/beta/drives/${fileDetailsResponse.VroomDriveID}/items/${fileDetailsResponse.VroomItemID}/permissions/${permissionId}`) > -1) {
          return response;
        }
        throw 'Invalid request';
      });

    await command.action(logger, {
      options: {
        webUrl: webUrl,
        fileId: fileId,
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

  it('handles error correctly', async () => {
    const error = {
      "error": {
        "code": "itemNotFound",
        "message": "Item not found"
      }
    };

    sinon.stub(request, 'get').callsFake(async (opts) => {
      if (opts.url === `${webUrl}/_api/web/GetFileById('${fileId}')?$select=SiteId,VroomItemId,VroomDriveId`) {
        return fileDetailsResponse;
      }
      throw error;
    });

    await assert.rejects(command.action(logger, {
      options: {
        webUrl: webUrl,
        fileId: fileId,
        id: permissionId
      }
    } as any), new CommandError('Item not found'));
  });
});
