// ABOUTME: Reads the signed-in user's effective permissions on a list, so the UI can gate read/write
// ABOUTME: actions on the user-identity tabs. Independent of the transport/endpoint being demoed.

import { WebPartContext } from '@microsoft/sp-webpart-base';
import { spfi, SPFx } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/security';
import { PermissionKind } from '@pnp/sp/security';
import { IListIdentifier } from '../models/ISpService';
import { ISiteInfo } from '../models/IDemoSelection';

export interface IListPermissions {
  canRead: boolean;
  canAdd: boolean;
  canEdit: boolean;
  canDelete: boolean;
}

export class ListPermissionsService {
  constructor(private context: WebPartContext) {}

  public async getListPermissions(site: ISiteInfo, list: IListIdentifier): Promise<IListPermissions> {
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const sp = spfi(site.url).using(SPFx(this.context as any));
    const splist = sp.web.lists.getByTitle(list.title);
    const perms = await splist.getCurrentUserEffectivePermissions();
    return {
      canRead: splist.hasPermissions(perms, PermissionKind.ViewListItems),
      canAdd: splist.hasPermissions(perms, PermissionKind.AddListItems),
      canEdit: splist.hasPermissions(perms, PermissionKind.EditListItems),
      canDelete: splist.hasPermissions(perms, PermissionKind.DeleteListItems)
    };
  }
}
