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
  listId?: string;
  listTitle?: string;
  listUrl?: string;
  listItemId: number;
  appId?: string;
  appDisplayName?: string;
}

class SpoListItemAppPermissionListCommand extends SpoCommand {
  public get name(): string {
    return commands.LISTITEM_APPPERMISSION_LIST;
  }

  public get description(): string {
    return 'Lists application permissions for a list item';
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
        listId: typeof args.options.listId !== 'undefined',
        listTitle: typeof args.options.listTitle !== 'undefined',
        listUrl: typeof args.options.listUrl !== 'undefined',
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
        option: '-i, --listId [listId]'
      },
      {
        option: '-t, --listTitle [listTitle]'
      },
      {
        option: '--listUrl [listUrl]'
      },
      {
        option: '--listItemId <listItemId>'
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

        if (args.options.listId && !validation.isValidGuid(args.options.listId)) {
          return `${args.options.listId} is not a valid GUID`;
        }

        if (!validation.isValidPositiveInteger(args.options.listItemId)) {
          return `${args.options.listItemId} is not a valid listItemId`;
        }

        if (args.options.appId && args.options.appDisplayName) {
          return `Provide either appId or appDisplayName, not both`;
        }

        return true;
      }
    );
  }

  #initOptionSets(): void {
    this.optionSets.push({ options: ['listId', 'listTitle', 'listUrl'] });
  }

  private async getListId(args: CommandArgs): Promise<string> {
    if (args.options.listId) {
      return args.options.listId;
    }

    return spo.getListId(args.options.webUrl, args.options.listTitle, args.options.listUrl);
  }

  private getPermissionIds(siteId: string, listId: string, listItemId: number): Promise<{ value: Permission[] }> {
    const requestOptions: CliRequestOptions = {
      url: `https://graph.microsoft.com/beta/sites/${siteId}/lists/${listId}/items/${listItemId}/permissions?$select=id`,
      headers: {
        accept: 'application/json;odata.metadata=none'
      },
      responseType: 'json'
    };

    return request.get(requestOptions);
  }

  private getPermission(siteId: string, listId: string, listItemId: number, permissionId: string): Promise<Permission> {
    const requestOptions: CliRequestOptions = {
      url: `https://graph.microsoft.com/beta/sites/${siteId}/lists/${listId}/items/${listItemId}/permissions/${permissionId}`,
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
      const siteId = await spo.getSpoGraphSiteId(args.options.webUrl);
      const listId = await this.getListId(args);
      const permissionIds = await this.getPermissionIds(siteId, listId, args.options.listItemId);
      const permissions = await Promise.all(permissionIds.value.map(p => this.getPermission(siteId, listId, args.options.listItemId, p.id!)));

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

export default new SpoListItemAppPermissionListCommand();
