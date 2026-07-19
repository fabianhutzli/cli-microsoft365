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
  listId?: string;
  listTitle?: string;
  listUrl?: string;
  listItemId: number;
  permission: string;
  appId?: string;
  appDisplayName?: string;
}

class SpoListItemAppPermissionAddCommand extends SpoCommand {
  private roles: string[] = ['read', 'write', 'owner'];

  public get name(): string {
    return commands.LISTITEM_APPPERMISSION_ADD;
  }

  public get description(): string {
    return 'Adds an application permission to a list item';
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

  private async getListId(args: CommandArgs): Promise<string> {
    if (args.options.listId) {
      return args.options.listId;
    }

    return spo.getListId(args.options.webUrl, args.options.listTitle, args.options.listUrl);
  }

  private addPermission(siteId: string, listId: string, args: CommandArgs, appInfo: AppInfo): Promise<Permission> {
    const requestOptions: CliRequestOptions = {
      url: `https://graph.microsoft.com/beta/sites/${siteId}/lists/${listId}/items/${args.options.listItemId}/permissions`,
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
      const siteId = await spo.getSpoGraphSiteId(args.options.webUrl);
      const listId = await this.getListId(args);
      const appInfo: AppInfo = await this.getAppInfo(args);
      const permission = await this.addPermission(siteId, listId, args, appInfo);

      await logger.log(permission);
    }
    catch (err: any) {
      this.handleRejectedODataJsonPromise(err);
    }
  }
}

export default new SpoListItemAppPermissionAddCommand();
