import '@pnp/sp/lists';
import '@pnp/sp/sites';
import '@pnp/sp/folders';
import { getWeb } from '../pnpjs';

export interface ISiteStorageMetrics {
  storageLastModified?: string;
  totalFileCount?: number;
  totalSizeBytes?: number;
  totalSizeMB?: number;
  totalSizeGB?: number;
  streamSizeBytes?: number;
  streamSizeMB?: number;
  versionSizeBytes?: number;
  versionSizeMB?: number;
}

export interface IListMetrics {
  listId: string;
  listTitle: string;
  itemCount: number;
  storageLastModified?: string;
  totalFileCount?: number;
  totalSizeBytes?: number;
  totalSizeMB?: number;
  streamSizeBytes?: number;
  streamSizeMB?: number;
  versionSizeBytes?: number;
  versionSizeMB?: number;
}

function resolveListAccessor(web: any, listRef: string): any {
  try {
    return web.lists.getById(listRef);
  } catch {
    return web.lists.getByTitle(listRef);
  }
}

function toNumber(value: any): number {
  const n = Number(value);
  return isNaN(n) ? 0 : n;
}

function toOptionalNumber(value: any): number | undefined {
  if (value === null || value === undefined || value === '') {
    return undefined;
  }

  const n = Number(value);
  return isNaN(n) ? undefined : n;
}

export async function getSiteStorageMetrics(webAbsoluteUrl?: string): Promise<ISiteStorageMetrics> {
  const web = getWeb(webAbsoluteUrl);
  const folder = await web.rootFolder.select('StorageMetrics').expand('StorageMetrics')();
  const storageMetrics = (folder as any).StorageMetrics;

  const totalSizeBytes = toOptionalNumber(storageMetrics && storageMetrics.TotalSize);
  const streamSizeBytes = toOptionalNumber(storageMetrics && storageMetrics.TotalFileStreamSize);
  const totalFileCount = toOptionalNumber(storageMetrics && storageMetrics.TotalFileCount);
  const versionSizeBytes = totalSizeBytes !== undefined && streamSizeBytes !== undefined
    ? Math.max(0, totalSizeBytes - streamSizeBytes)
    : undefined;

  return {
    storageLastModified: storageMetrics ? String(storageMetrics.LastModified || '') : undefined,
    totalFileCount,
    totalSizeBytes,
    totalSizeMB: totalSizeBytes !== undefined ? Number((totalSizeBytes / 1024 / 1024).toFixed(2)) : undefined,
    totalSizeGB: totalSizeBytes !== undefined ? Number((totalSizeBytes / 1024 / 1024 / 1024).toFixed(2)) : undefined,
    streamSizeBytes,
    streamSizeMB: streamSizeBytes !== undefined ? Number((streamSizeBytes / 1024 / 1024).toFixed(2)) : undefined,
    versionSizeBytes,
    versionSizeMB: versionSizeBytes !== undefined ? Number((versionSizeBytes / 1024 / 1024).toFixed(2)) : undefined
  };
}

export async function getListMetrics(listRef: string, webAbsoluteUrl?: string): Promise<IListMetrics> {
  const web = getWeb(webAbsoluteUrl);
  const listAccessor = resolveListAccessor(web, listRef);

  const [listInfo, folderInfo] = await Promise.all([
    listAccessor.select('Id', 'Title', 'ItemCount')(),
    listAccessor.rootFolder.select('StorageMetrics').expand('StorageMetrics')()
  ]);

  const storageMetrics = (folderInfo as any).StorageMetrics;
  const totalSizeBytes = toOptionalNumber(storageMetrics && storageMetrics.TotalSize);
  const streamSizeBytes = toOptionalNumber(storageMetrics && storageMetrics.TotalFileStreamSize);
  const totalFileCount = toOptionalNumber(storageMetrics && storageMetrics.TotalFileCount);
  const versionSizeBytes = totalSizeBytes !== undefined && streamSizeBytes !== undefined
    ? Math.max(0, totalSizeBytes - streamSizeBytes)
    : undefined;

  const itemCount = toNumber((listInfo as any).ItemCount);

  return {
    listId: String((listInfo as any).Id || ''),
    listTitle: String((listInfo as any).Title || ''),
    itemCount,
    storageLastModified: storageMetrics ? String(storageMetrics.LastModified || '') : undefined,
    totalFileCount,
    totalSizeBytes,
    totalSizeMB: totalSizeBytes !== undefined ? Number((totalSizeBytes / 1024 / 1024).toFixed(2)) : undefined,
    streamSizeBytes,
    streamSizeMB: streamSizeBytes !== undefined ? Number((streamSizeBytes / 1024 / 1024).toFixed(2)) : undefined,
    versionSizeBytes,
    versionSizeMB: versionSizeBytes !== undefined ? Number((versionSizeBytes / 1024 / 1024).toFixed(2)) : undefined
  };
}

export default {
  getSiteStorageMetrics,
  getListMetrics
};
