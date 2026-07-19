import { Permission } from '@microsoft/microsoft-graph-types';
import { Logger } from '../../../../cli/Logger.js';
import GlobalOptions from '../../../../GlobalOptions.js';
import request, { CliRequestOptions } from '../../../../request.js';
import { formatting } from '../../../../utils/formatting.js';
import { spo } from '../../../../utils/spo.js';
import { validation } from '../../../../utils/validation.js';
import SpoCommand from '../../../base/SpoCommand.js';
import commands from '../../commands.js';

interface AppInfo {
  appId: string;
  displayName: string;
}

interface CommandArgs {
  options: Options;
}

interface Options extends GlobalOptions {
  webUrl: string;
  fileId?: string;
  fileUrl?: string;
  permission: string;
  appId?: string;
  appDisplayName?: string;
}

class SpoFileAppPermissionAddCommand extends SpoCommand {
  private roles: string[] = ['read', 'write', 'owner'];

  public get name(): string {
    return commands.FILE_APPPERMISSION_ADD;
  }

  public get description(): string {
    return 'Adds an application permission to a file';
  }

  constructor() {
    super();

    this.#initTelemetry();
    this.#initOptions();
    this.#initValidators();
    this.#initOptionSets();
  }

  #initTelemetry(): void {
    this.telemetry.push((args: CommandArgs) => {
      Object.assign(this.telemetryProperties, {
        fileId: typeof args.options.fileId !== 'undefined',
        fileUrl: typeof args.options.fileUrl !== 'undefined',
        appId: typeof args.options.appId !== 'undefined',
        appDisplayName: typeof args.options.appDisplayName !== 'undefined',
        permission: args.options.permission
      });
    });
  }

  #initOptions(): void {
    this.options.unshift(
      {
        option: '-u, --webUrl <webUrl>'
      },
      {
        option: '--fileId [fileId]'
      },
      {
        option: '--fileUrl [fileUrl]'
      },
      {
        option: '-p, --permission <permission>',
        autocomplete: this.roles
      },
      {
        option: '--appId [appId]'
      },
      {
        option: '-n, --appDisplayName [appDisplayName]'
      }
    );
  }

  #initValidators(): void {
    this.validators.push(
      async (args: CommandArgs) => {
        const isValidSharePointUrl: boolean | string = validation.isValidSharePointUrl(args.options.webUrl);
        if (isValidSharePointUrl !== true) {
          return isValidSharePointUrl;
        }

        if (args.options.fileId && !validation.isValidGuid(args.options.fileId)) {
          return `${args.options.fileId} is not a valid GUID`;
        }

        if (args.options.appId && !validation.isValidGuid(args.options.appId)) {
          return `${args.options.appId} is not a valid GUID`;
        }

        if (this.roles.indexOf(args.options.permission) === -1) {
          return `${args.options.permission} is not a valid permission value. Allowed values are ${this.roles.join('|')}`;
        }

        return true;
      }
    );
  }

  #initOptionSets(): void {
    this.optionSets.push(
      { options: ['fileId', 'fileUrl'] },
      { options: ['appId', 'appDisplayName'], runsWhen: (args) => !args.options.appId && !args.options.appDisplayName }
    );
  }

  private async getAppInfo(args: CommandArgs): Promise<AppInfo> {
    if (args.options.appId && args.options.appDisplayName) {
      return {
        appId: args.options.appId as string,
        displayName: args.options.appDisplayName as string
      };
    }

    let endpoint: string;

    if (args.options.appId) {
      endpoint = `https://graph.microsoft.com/v1.0/myorganization/servicePrincipals?$select=appId,displayName&$filter=appId eq '${formatting.encodeQueryParameter(args.options.appId as string)}'`;
    }
    else {
      endpoint = `https://graph.microsoft.com/v1.0/myorganization/servicePrincipals?$select=appId,displayName&$filter=displayName eq '${formatting.encodeQueryParameter(args.options.appDisplayName as string)}'`;
    }

    const appRequestOptions: CliRequestOptions = {
      url: endpoint,
      headers: {
        accept: 'application/json;odata.metadata=none'
      },
      responseType: 'json'
    };

    const response: { value: AppInfo[] } = await request.get<{ value: AppInfo[] }>(appRequestOptions);
    const appItem: AppInfo | undefined = response.value[0];

    if (!appItem) {
      throw "The specified Microsoft Entra app does not exist";
    }

    if (response.value.length > 1) {
      throw `Multiple Microsoft Entra apps with displayName ${args.options.appDisplayName} found: ${response.value.map(x => x.appId)}`;
    }

    return {
      appId: appItem.appId,
      displayName: appItem.displayName
    };
  }

  private addPermission(driveId: string, itemId: string, args: CommandArgs, appInfo: AppInfo): Promise<Permission> {
    const requestOptions: CliRequestOptions = {
      url: `https://graph.microsoft.com/beta/drives/${driveId}/items/${itemId}/permissions`,
      headers: {
        accept: 'application/json;odata.metadata=none',
        'content-type': 'application/json;odata=nometadata'
      },
      data: {
        roles: [args.options.permission],
        grantedToV2: {
          application: {
            id: appInfo.appId,
            displayName: appInfo.displayName
          }
        }
      },
      responseType: 'json'
    };

    return request.post(requestOptions);
  }

  public async commandAction(logger: Logger, args: CommandArgs): Promise<void> {
    try {
      const fileDetails = await spo.getVroomFileDetails(args.options.webUrl, args.options.fileId, args.options.fileUrl);
      const appInfo: AppInfo = await this.getAppInfo(args);
      const permission = await this.addPermission(fileDetails.VroomDriveID, fileDetails.VroomItemID, args, appInfo);

      await logger.log(permission);
    }
    catch (err: any) {
      this.handleRejectedODataJsonPromise(err);
    }
  }
}

export default new SpoFileAppPermissionAddCommand();
