import { PermissionKind } from '@pnp/sp/security';
import "@pnp/sp/lists";
import "@pnp/sp/items";
import { getWeb } from '../pnpjs';

function buildPermissionMap(perms: any, hasPermissions: any): Record<string, boolean> {
  const permissionNames = Object.keys(PermissionKind).filter((k: string) => isNaN(Number(k)));
  return permissionNames.reduce((acc: Record<string, boolean>, name: string) => {
    const val = (PermissionKind as any)[name];
    acc[name] = hasPermissions ? hasPermissions(perms, val) : false;
    return acc;
  }, {} as Record<string, boolean>);
}

export async function checkSiteAccess(webAbsoluteUrl?: string) {
  const web = getWeb(webAbsoluteUrl);
  const sitePerms = await web.getCurrentUserEffectivePermissions();
  const hasPermissions = (web as any).hasPermissions;
  const permissions = buildPermissionMap(sitePerms, hasPermissions);

  return {
    canManageLists: hasPermissions ? hasPermissions(sitePerms, PermissionKind.ManageLists) : false,
    canViewPages: hasPermissions ? hasPermissions(sitePerms, PermissionKind.ViewPages) : false,
    permissions
  };
}

export async function checkListAccess(listName: string, webAbsoluteUrl?: string) {
  const web = getWeb(webAbsoluteUrl);

  let listPerms: any;
  try {
    listPerms = await web.lists.getById(listName).getCurrentUserEffectivePermissions();
  } catch {
    listPerms = await web.lists.getByTitle(listName).getCurrentUserEffectivePermissions();
  }

  const hasPermissions = (web as any).hasPermissions;
  const permissions = buildPermissionMap(listPerms, hasPermissions);

  return {
    canView: hasPermissions ? hasPermissions(listPerms, PermissionKind.ViewListItems) : false,
    canAdd: hasPermissions ? hasPermissions(listPerms, PermissionKind.AddListItems) : false,
    canEdit: hasPermissions ? hasPermissions(listPerms, PermissionKind.EditListItems) : false,
    canDelete: hasPermissions ? hasPermissions(listPerms, PermissionKind.DeleteListItems) : false,
    permissions
  };
}

/**
 * Check current user's site and list permissions for the specified list title.
 * @param listName Title of the list to check permissions for
 * @param webAbsoluteUrl Optional site URL to check permissions against
 */
export async function checkAccess(listName: string, webAbsoluteUrl?: string) {
  const [site, list] = await Promise.all([
    checkSiteAccess(webAbsoluteUrl),
    checkListAccess(listName, webAbsoluteUrl)
  ]);

  return {
    site,
    list
  };
}

export default {
  checkAccess,
  checkSiteAccess,
  checkListAccess
};
