import { Permission } from '@microsoft/microsoft-graph-types';
import { Logger } from '../../../../cli/Logger.js';
import GlobalOptions from '../../../../GlobalOptions.js';
import request, { CliRequestOptions } from '../../../../request.js';
import { spo } from '../../../../utils/spo.js';
import { validation } from '../../../../utils/validation.js';
import SpoCommand from '../../../base/SpoCommand.js';
import commands from '../../commands.js';

interface CommandArgs {
  options: Options;
}

interface Options extends GlobalOptions {
  webUrl: string;
  fileId?: string;
  fileUrl?: string;
  id?: string;
  appId?: string;
  appDisplayName?: string;
  permission: string;
}

class SpoFileAppPermissionSetCommand extends SpoCommand {
  private roles: string[] = ['read', 'write', 'owner'];

  public get name(): string {
    return commands.FILE_APPPERMISSION_SET;
  }

  public get description(): string {
    return 'Updates a specific application permission for a file';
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
        id: typeof args.options.id !== 'undefined',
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
        option: '--id [id]'
      },
      {
        option: '--appId [appId]'
      },
      {
        option: '-n, --appDisplayName [appDisplayName]'
      },
      {
        option: '-p, --permission <permission>',
        autocomplete: this.roles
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
      { options: ['id', 'appId', 'appDisplayName'] }
    );
  }

  private getPermissions(driveId: string, itemId: string): Promise<{ value: Permission[] }> {
    const requestOptions: CliRequestOptions = {
      url: `https://graph.microsoft.com/beta/drives/${driveId}/items/${itemId}/permissions`,
      headers: {
        accept: 'application/json;odata.metadata=none'
      },
      responseType: 'json'
    };

    return request.get(requestOptions);
  }

  private getFilteredPermissions(args: CommandArgs, permissions: Permission[]): Permission[] {
    let filterProperty: 'displayName' | 'id' = 'displayName';
    let filterValue: string = args.options.appDisplayName as string;

    if (args.options.appId) {
      filterProperty = 'id';
      filterValue = args.options.appId;
    }

    return permissions.filter((p: Permission) => p.grantedToV2?.application?.[filterProperty] === filterValue);
  }

  private async getPermissionId(driveId: string, itemId: string, args: CommandArgs): Promise<string> {
    if (args.options.id) {
      return args.options.id;
    }

    const permissionsResponse = await this.getPermissions(driveId, itemId);
    const filtered = this.getFilteredPermissions(args, permissionsResponse.value);

    if (filtered.length === 0) {
      throw 'The specified app permission does not exist';
    }

    if (filtered.length > 1) {
      throw `Multiple app permissions with displayName ${args.options.appDisplayName} found: ${filtered.map(x => x.grantedToV2?.application?.id)}`;
    }

    return filtered[0].id!;
  }

  private updatePermission(driveId: string, itemId: string, permissionId: string, permission: string): Promise<Permission> {
    const requestOptions: CliRequestOptions = {
      url: `https://graph.microsoft.com/beta/drives/${driveId}/items/${itemId}/permissions/${permissionId}`,
      headers: {
        accept: 'application/json;odata.metadata=none',
        'content-type': 'application/json;odata=nometadata'
      },
      data: {
        roles: [permission]
      },
      responseType: 'json'
    };

    return request.patch(requestOptions);
  }

  public async commandAction(logger: Logger, args: CommandArgs): Promise<void> {
    try {
      const fileDetails = await spo.getVroomFileDetails(args.options.webUrl, args.options.fileId, args.options.fileUrl);
      const permissionId = await this.getPermissionId(fileDetails.VroomDriveID, fileDetails.VroomItemID, args);
      const result = await this.updatePermission(fileDetails.VroomDriveID, fileDetails.VroomItemID, permissionId, args.options.permission);

      await logger.log(result);
    }
    catch (err: any) {
      this.handleRejectedODataJsonPromise(err);
    }
  }
}

export default new SpoFileAppPermissionSetCommand();
