import { Permission } from '@microsoft/microsoft-graph-types';
import { cli } from '../../../../cli/cli.js';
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
  force?: boolean;
}

class SpoFileAppPermissionRemoveCommand extends SpoCommand {
  public get name(): string {
    return commands.FILE_APPPERMISSION_REMOVE;
  }

  public get description(): string {
    return 'Removes a specific application permission from a file';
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
        force: !!args.options.force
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
        option: '-f, --force'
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

  private getFilteredPermissions(options: Options, permissions: Permission[]): Permission[] {
    let filterProperty: 'displayName' | 'id' = 'displayName';
    let filterValue: string = options.appDisplayName as string;

    if (options.appId) {
      filterProperty = 'id';
      filterValue = options.appId;
    }

    return permissions.filter((p: Permission) => p.grantedToV2?.application?.[filterProperty] === filterValue);
  }

  private async getPermissionIds(driveId: string, itemId: string, options: Options): Promise<string[]> {
    if (options.id) {
      return [options.id];
    }

    const permissionsResponse = await this.getPermissions(driveId, itemId);
    const permissions = this.getFilteredPermissions(options, permissionsResponse.value);

    return permissions.map(x => x.id!);
  }

  private removePermission(driveId: string, itemId: string, permissionId: string): Promise<void> {
    const requestOptions: CliRequestOptions = {
      url: `https://graph.microsoft.com/beta/drives/${driveId}/items/${itemId}/permissions/${permissionId}`,
      headers: {
        accept: 'application/json;odata.metadata=none'
      },
      responseType: 'json'
    };

    return request.delete(requestOptions);
  }

  public async commandAction(logger: Logger, args: CommandArgs): Promise<void> {
    if (args.options.force) {
      await this.removeFileAppPermission(args.options);
    }
    else {
      const result = await cli.promptForConfirmation({ message: `Are you sure you want to remove the specified application permission from file ${args.options.fileId || args.options.fileUrl}?` });

      if (result) {
        await this.removeFileAppPermission(args.options);
      }
    }
  }

  private async removeFileAppPermission(options: Options): Promise<void> {
    try {
      const fileDetails = await spo.getVroomFileDetails(options.webUrl, options.fileId, options.fileUrl);
      const permissionIdsToRemove = await this.getPermissionIds(fileDetails.VroomDriveID, fileDetails.VroomItemID, options);

      await Promise.all(permissionIdsToRemove.map(permissionId => this.removePermission(fileDetails.VroomDriveID, fileDetails.VroomItemID, permissionId)));
    }
    catch (err: any) {
      this.handleRejectedODataJsonPromise(err);
    }
  }
}

export default new SpoFileAppPermissionRemoveCommand();
