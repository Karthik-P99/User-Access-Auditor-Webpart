import '@pnp/sp/fields';
import '@pnp/sp/items';
import '@pnp/sp/lists';
import { getWeb } from '../pnpjs';
import { IExtractedUser, IListIdentity, IPersonFieldInfo, ISharePointScanResult, IUserOccurrence } from '../models/ScanModels';

interface ISPFieldInfo {
  InternalName: string;
  Title: string;
  TypeAsString: string;
  Hidden?: boolean;
  AllowMultipleValues?: boolean;
  SelectionMode?: number;
}

interface ISPUserValue {
  Id?: number;
  Title?: string;
  EMail?: string;
  Name?: string;
  LoginName?: string;
  Claims?: string;
  PrincipalType?: number;
  isGroup?: boolean;
}

function getListAccessor(web: any, listRef: string): any {
  try {
    return web.lists.getById(listRef);
  } catch {
    return web.lists.getByTitle(listRef);
  }
}

async function resolveList(web: any, listRef: string): Promise<IListIdentity> {
  try {
    const byId = await web.lists.getById(listRef)
      .select('Id', 'Title', 'RootFolder/ServerRelativeUrl')
      .expand('RootFolder')();
    return {
      id: byId.Id,
      title: byId.Title,
      serverRelativeUrl: byId.RootFolder ? byId.RootFolder.ServerRelativeUrl : undefined
    };
  } catch {
    const byTitle = await web.lists.getByTitle(listRef)
      .select('Id', 'Title', 'RootFolder/ServerRelativeUrl')
      .expand('RootFolder')();
    return {
      id: byTitle.Id,
      title: byTitle.Title,
      serverRelativeUrl: byTitle.RootFolder ? byTitle.RootFolder.ServerRelativeUrl : undefined
    };
  }
}

async function getPersonFieldsInternal(listAccessor: any): Promise<IPersonFieldInfo[]> {
  const fieldsResponse = await listAccessor.fields
    .select('InternalName', 'Title', 'TypeAsString', 'Hidden', 'AllowMultipleValues', 'SelectionMode')();

  return (fieldsResponse as ISPFieldInfo[])
    .filter((field: ISPFieldInfo) => !field.Hidden && (field.TypeAsString === 'User' || field.TypeAsString === 'UserMulti'))
    .map((field: ISPFieldInfo) => ({
      internalName: field.InternalName,
      title: field.Title,
      typeAsString: field.TypeAsString,
      allowMultipleValues: !!field.AllowMultipleValues || field.TypeAsString === 'UserMulti',
      selectionMode: typeof field.SelectionMode === 'number' ? field.SelectionMode : undefined
    } as IPersonFieldInfo));
}

export async function getPersonFields(listRef: string, webAbsoluteUrl?: string): Promise<IPersonFieldInfo[]> {
  const web = getWeb(webAbsoluteUrl);
  const list = await resolveList(web, listRef);
  const listAccessor = getListAccessor(web, list.id);
  return getPersonFieldsInternal(listAccessor);
}

function getClaims(entity: ISPUserValue): string {
  return String(entity.Claims || entity.LoginName || entity.Name || '').toLowerCase();
}

function isGroupByClaims(entity: ISPUserValue): boolean {
  const claims = getClaims(entity);
  if (!claims) return false;

  return claims.indexOf('c:0t.c|tenant|') > -1 ||
    claims.indexOf('c:0o.c|federateddirectoryclaimprovider|') > -1 ||
    claims.indexOf('c:0o.c|federation|') > -1 ||
    claims.indexOf('c:0(.s|true|') > -1;
}

function isUserByClaims(entity: ISPUserValue): boolean {
  const claims = getClaims(entity);
  if (!claims) return false;

  return claims.indexOf('i:0#.f|membership|') > -1;
}

function isExplicitGroup(entity: ISPUserValue): boolean {
  if (entity.isGroup === true) return true;

  const principalType = Number(entity.PrincipalType);
  if (!isNaN(principalType)) {
    if (principalType === 4 || principalType === 8) {
      return true;
    }
    if (principalType === 1) {
      return false;
    }
  }

  return isGroupByClaims(entity);
}

function shouldTreatAsUser(entity: ISPUserValue, field: IPersonFieldInfo): boolean {
  if (isExplicitGroup(entity)) {
    return false;
  }

  // SelectionMode: 0 = People Only, 1 = People and Groups
  if (field.selectionMode === 0) {
    // In people-only columns, anything not explicitly group is treated as user.
    return !!(entity.EMail || entity.Name || entity.LoginName || entity.Id || entity.Title);
  }

  // For people-and-groups columns, require stronger user indicators.
  if (isUserByClaims(entity)) {
    return true;
  }

  return !!(entity.EMail || entity.Name || entity.LoginName);
}

function getUserKey(entity: ISPUserValue): string {
  return String(
    entity.EMail ||
    entity.Name ||
    entity.LoginName ||
    entity.Id ||
    entity.Title ||
    ''
  ).toLowerCase();
}

export async function scanListForUsers(listRef: string, webAbsoluteUrl?: string, selectedFieldInternalNames?: string[]): Promise<ISharePointScanResult> {
  const web = getWeb(webAbsoluteUrl);
  const list = await resolveList(web, listRef);
  const listAccessor = getListAccessor(web, list.id);

  const allPersonFields = await getPersonFieldsInternal(listAccessor);
  const selectedLookup: { [name: string]: boolean } = {};
  if (selectedFieldInternalNames && selectedFieldInternalNames.length > 0) {
    selectedFieldInternalNames.forEach((name: string) => {
      selectedLookup[name] = true;
    });
  }

  const fields = selectedFieldInternalNames && selectedFieldInternalNames.length > 0
    ? allPersonFields.filter((field: IPersonFieldInfo) => !!selectedLookup[field.internalName])
    : allPersonFields;

  if (fields.length === 0) {
    return {
      list,
      fields: [],
      users: [],
      totalItems: 0,
      totalReferences: 0,
      warnings: ['No Person or Group fields were found in the selected list.']
    };
  }

  const selectParts: string[] = ['Id', 'Title'];
  const expandParts: string[] = [];
  const warnings: string[] = [];

  fields.forEach((field: IPersonFieldInfo) => {
    expandParts.push(field.internalName);
    selectParts.push(
      field.internalName + '/Id',
      field.internalName + '/Title',
      field.internalName + '/EMail',
      field.internalName + '/Name'
    );
  });

  const userMap: { [key: string]: IExtractedUser } = {};
  let totalReferences = 0;
  let totalItems = 0;

  const processItem = (item: any): void => {
    fields.forEach((field: IPersonFieldInfo) => {
      const rawValue = item[field.internalName];
      if (!rawValue) {
        return;
      }

      const entities: ISPUserValue[] = Array.isArray(rawValue) ? rawValue : [rawValue];
      entities.forEach((entity: ISPUserValue) => {
        totalReferences += 1;
        if (!entity || !shouldTreatAsUser(entity, field)) {
          return;
        }

        const key = getUserKey(entity);
        if (!key) {
          return;
        }

        const occurrence: IUserOccurrence = {
          itemId: Number(item.Id),
          itemTitle: String(item.Title || 'Untitled item'),
          fieldInternalName: field.internalName,
          fieldTitle: field.title
        };

        if (!userMap[key]) {
          userMap[key] = {
            key,
            displayName: String(entity.Title || entity.EMail || entity.Name || entity.LoginName || 'Unknown user'),
            email: entity.EMail,
            loginName: entity.Name || entity.LoginName,
            sharePointUserId: entity.Id,
            principalType: entity.PrincipalType,
            fieldTitles: [field.title],
            occurrences: [occurrence],
            itemCount: 1
          };
          return;
        }

        userMap[key].occurrences.push(occurrence);
        if (userMap[key].fieldTitles.indexOf(field.title) === -1) {
          userMap[key].fieldTitles.push(field.title);
        }

        const distinctItemIds: { [itemId: string]: boolean } = {};
        userMap[key].occurrences.forEach((existingOccurrence: IUserOccurrence) => {
          distinctItemIds[String(existingOccurrence.itemId)] = true;
        });
        userMap[key].itemCount = Object.keys(distinctItemIds).length;
      });
    });
  };

  const processPagedQuery = async (projectionParts: string[]): Promise<number> => {
    let processedItems = 0;
    const pagedItems = listAccessor.items
      .select(...projectionParts)
      .expand(...expandParts)
      .top(5000);

    for await (const page of pagedItems) {
      const batch = page as any[];
      processedItems += batch.length;
      batch.forEach((item: any) => processItem(item));
    }

    return processedItems;
  };

  totalItems = await processPagedQuery(selectParts);

  return {
    list,
    fields,
    users: Object.keys(userMap).map((key: string) => userMap[key]),
    totalItems,
    totalReferences,
    warnings
  };
}

export default {
  getPersonFields,
  scanListForUsers
};
