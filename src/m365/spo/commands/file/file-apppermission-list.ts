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
  appId?: string;
  appDisplayName?: string;
}

class SpoFileAppPermissionListCommand extends SpoCommand {
  public get name(): string {
    return commands.FILE_APPPERMISSION_LIST;
  }

  public get description(): string {
    return 'Lists application permissions for a file';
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
        appDisplayName: typeof args.options.appDisplayName !== 'undefined'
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

        if (args.options.appId && args.options.appDisplayName) {
          return `Provide either appId or appDisplayName, not both`;
        }

        return true;
      }
    );
  }

  #initOptionSets(): void {
    this.optionSets.push({ options: ['fileId', 'fileUrl'] });
  }

  private getPermissionIds(driveId: string, itemId: string): Promise<{ value: Permission[] }> {
    const requestOptions: CliRequestOptions = {
      url: `https://graph.microsoft.com/beta/drives/${driveId}/items/${itemId}/permissions?$select=id`,
      headers: {
        accept: 'application/json;odata.metadata=none'
      },
      responseType: 'json'
    };

    return request.get(requestOptions);
  }

  private getPermission(driveId: string, itemId: string, permissionId: string): Promise<Permission> {
    const requestOptions: CliRequestOptions = {
      url: `https://graph.microsoft.com/beta/drives/${driveId}/items/${itemId}/permissions/${permissionId}`,
      headers: {
        accept: 'application/json;odata.metadata=none'
      },
      responseType: 'json'
    };

    return request.get<Permission>(requestOptions);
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

  private getTransposed(permissions: Permission[]): { appDisplayName?: string | null; appId?: string | null; permissionId?: string; roles?: string[] }[] {
    return permissions.map((permission: Permission) => ({
      appDisplayName: permission.grantedToV2?.application?.displayName,
      appId: permission.grantedToV2?.application?.id,
      permissionId: permission.id!,
      roles: permission.roles!
    }));
  }

  public async commandAction(logger: Logger, args: CommandArgs): Promise<void> {
    try {
      const fileDetails = await spo.getVroomFileDetails(args.options.webUrl, args.options.fileId, args.options.fileUrl);
      const permissionIds = await this.getPermissionIds(fileDetails.VroomDriveID, fileDetails.VroomItemID);
      const permissions = await Promise.all(permissionIds.value.map(p => this.getPermission(fileDetails.VroomDriveID, fileDetails.VroomItemID, p.id!)));

      const filtered = (args.options.appId || args.options.appDisplayName)
        ? this.getFilteredPermissions(args, permissions)
        : permissions;

      await logger.log(this.getTransposed(filtered));
    }
    catch (err: any) {
      this.handleRejectedODataJsonPromise(err);
    }
  }
}

export default new SpoFileAppPermissionListCommand();
