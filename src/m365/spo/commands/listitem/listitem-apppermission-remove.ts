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
  listId?: string;
  listTitle?: string;
  listUrl?: string;
  listItemId: number;
  id?: string;
  appId?: string;
  appDisplayName?: string;
  force?: boolean;
}

class SpoListItemAppPermissionRemoveCommand extends SpoCommand {
  public get name(): string {
    return commands.LISTITEM_APPPERMISSION_REMOVE;
  }

  public get description(): string {
    return 'Removes a specific application permission from a list item';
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

        if (args.options.listId && !validation.isValidGuid(args.options.listId)) {
          return `${args.options.listId} is not a valid GUID`;
        }

        if (!validation.isValidPositiveInteger(args.options.listItemId)) {
          return `${args.options.listItemId} is not a valid listItemId`;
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

  private getFilteredPermissions(options: Options, permissions: Permission[]): Permission[] {
    let filterProperty: 'displayName' | 'id' = 'displayName';
    let filterValue: string = options.appDisplayName as string;

    if (options.appId) {
      filterProperty = 'id';
      filterValue = options.appId;
    }

    return permissions.filter((p: Permission) => p.grantedToV2?.application?.[filterProperty] === filterValue);
  }

  private async getPermissionIds(siteId: string, listId: string, options: Options): Promise<string[]> {
    if (options.id) {
      return [options.id];
    }

    const permissionsResponse = await this.getPermissions(siteId, listId, options.listItemId);
    const permissions = this.getFilteredPermissions(options, permissionsResponse.value);

    return permissions.map(x => x.id!);
  }

  private removePermission(siteId: string, listId: string, listItemId: number, permissionId: string): Promise<void> {
    const requestOptions: CliRequestOptions = {
      url: `https://graph.microsoft.com/beta/sites/${siteId}/lists/${listId}/items/${listItemId}/permissions/${permissionId}`,
      headers: {
        accept: 'application/json;odata.metadata=none'
      },
      responseType: 'json'
    };

    return request.delete(requestOptions);
  }

  public async commandAction(logger: Logger, args: CommandArgs): Promise<void> {
    if (args.options.force) {
      await this.removeListItemAppPermission(args.options);
    }
    else {
      const result = await cli.promptForConfirmation({ message: `Are you sure you want to remove the specified application permission from list item '${args.options.listItemId}'?` });

      if (result) {
        await this.removeListItemAppPermission(args.options);
      }
    }
  }

  private async removeListItemAppPermission(options: Options): Promise<void> {
    try {
      const siteId = await spo.getSpoGraphSiteId(options.webUrl);
      const listId = await this.getListId(options);
      const permissionIdsToRemove = await this.getPermissionIds(siteId, listId, options);

      await Promise.all(permissionIdsToRemove.map(permissionId => this.removePermission(siteId, listId, options.listItemId, permissionId)));
    }
    catch (err: any) {
      this.handleRejectedODataJsonPromise(err);
    }
  }
}

export default new SpoListItemAppPermissionRemoveCommand();
