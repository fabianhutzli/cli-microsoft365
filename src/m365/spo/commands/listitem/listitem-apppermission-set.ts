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
  id?: string;
  appId?: string;
  appDisplayName?: string;
  permission: string;
}

class SpoListItemAppPermissionSetCommand extends SpoCommand {
  private roles: string[] = ['read', 'write', 'owner'];

  public get name(): string {
    return commands.LISTITEM_APPPERMISSION_SET;
  }

  public get description(): string {
    return 'Updates a specific application permission for a list item';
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

        if (args.options.listId && !validation.isValidGuid(args.options.listId)) {
          return `${args.options.listId} is not a valid GUID`;
        }

        if (!validation.isValidPositiveInteger(args.options.listItemId)) {
          return `${args.options.listItemId} is not a valid listItemId`;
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
      { options: ['listId', 'listTitle', 'listUrl'] },
      { options: ['id', 'appId', 'appDisplayName'] }
    );
  }

  private async getListId(options: Options): Promise<string> {
    if (options.listId) {
      return options.listId;
    }

    return spo.getListId(options.webUrl, options.listTitle, options.listUrl);
  }

  private getPermissions(siteId: string, listId: string, listItemId: number): Promise<{ value: Permission[] }> {
    const requestOptions: CliRequestOptions = {
      url: `https://graph.microsoft.com/beta/sites/${siteId}/lists/${listId}/items/${listItemId}/permissions`,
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

  private async getPermissionId(siteId: string, listId: string, args: CommandArgs): Promise<string> {
    if (args.options.id) {
      return args.options.id;
    }

    const permissionsResponse = await this.getPermissions(siteId, listId, args.options.listItemId);
    const filtered = this.getFilteredPermissions(args, permissionsResponse.value);

    if (filtered.length === 0) {
      throw 'The specified app permission does not exist';
    }

    if (filtered.length > 1) {
      throw `Multiple app permissions with displayName ${args.options.appDisplayName} found: ${filtered.map(x => x.grantedToV2?.application?.id)}`;
    }

    return filtered[0].id!;
  }

  private updatePermission(siteId: string, listId: string, listItemId: number, permissionId: string, permission: string): Promise<Permission> {
    const requestOptions: CliRequestOptions = {
      url: `https://graph.microsoft.com/beta/sites/${siteId}/lists/${listId}/items/${listItemId}/permissions/${permissionId}`,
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
      const siteId = await spo.getSpoGraphSiteId(args.options.webUrl);
      const listId = await this.getListId(args.options);
      const permissionId = await this.getPermissionId(siteId, listId, args);
      const result = await this.updatePermission(siteId, listId, args.options.listItemId, permissionId, args.options.permission);

      await logger.log(result);
    }
    catch (err: any) {
      this.handleRejectedODataJsonPromise(err);
    }
  }
}

export default new SpoListItemAppPermissionSetCommand();
