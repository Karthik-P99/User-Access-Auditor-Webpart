import * as React from 'react';
import { checkAccess } from '../services/sharepointservice';
import { getWeb } from '../pnpjs';
import styles from './StaleDataReviewer.module.scss';

export interface IPermissionPanelProps {
  siteUrl?: string;
  list?: any; // list object or string
}

const PermissionPanel: React.FC<IPermissionPanelProps> = ({ siteUrl, list }) => {
  const [loading, setLoading] = React.useState(false);
  const [access, setAccess] = React.useState<any>(null);
  const [error, setError] = React.useState<string | null>(null);
  const [displayName, setDisplayName] = React.useState<string>('');

  const listValue = React.useMemo(() => {
    if (!list) return undefined;
    if (typeof list === 'string') return list;
    if (Array.isArray(list) && list.length > 0) {
      const first = list[0];
      return (first && (first.Id || first.ID || first.Title || first.title || first.Name)) || undefined;
    }
    return list && (list.Id || list.ID || list.Title || list.title || list.Name) || undefined;
  }, [list]);

  React.useEffect(() => {
    let cancelled = false;
    async function run() {
      setError(null);
      setAccess(null);
      setDisplayName('');
      if (!list) return;
      setLoading(true);
      try {
        if (!listValue) return;

        const web = getWeb(siteUrl);
        const result = await checkAccess(listValue as string, siteUrl);

        let resolvedDisplayName = String(listValue);
        try {
          const meta = await web.lists.getById(String(listValue)).select('Title')();
          if (meta?.Title) {
            resolvedDisplayName = meta.Title;
          }
        } catch {
          // keep the existing name/value when the selected value is not a list GUID
        }

        if (!cancelled) {
          setAccess(result);
          setDisplayName(resolvedDisplayName);
        }
      } catch (e: any) {
        if (!cancelled) setError(e?.message || String(e));
      } finally {
        if (!cancelled) setLoading(false);
      }
    }
    void run();
    return () => { cancelled = true; };
  }, [list, listValue, siteUrl]);

  const renderPermissionMap = React.useCallback((permissions: Record<string, boolean> | undefined) => {
    if (!permissions) return null;

    return Object.keys(permissions)
      .sort((a: string, b: string) => a.localeCompare(b))
      .map((name: string) => (
        <li key={name}>{name}: {permissions[name] ? 'Yes' : 'No'}</li>
      ));
  }, []);

  if (!listValue) return null;

  return (
    <div className={(styles as any).permissionPanel}>
      <h4>Permissions for "{displayName || listValue}"</h4>
      {loading && <div>Checking permissions...</div>}
      {error && <div style={{ color: 'red' }}>{error}</div>}
      {access && (
        <div>
          <div><strong>Site</strong></div>
          <ul>
            {renderPermissionMap(access.site?.permissions) || (
              <>
                <li>Manage Lists: {access.site.canManageLists ? 'Yes' : 'No'}</li>
                <li>View Pages: {access.site.canViewPages ? 'Yes' : 'No'}</li>
              </>
            )}
          </ul>
          <div><strong>List</strong></div>
          <ul>
            {renderPermissionMap(access.list?.permissions) || (
              <>
                <li>View Items: {access.list.canView ? 'Yes' : 'No'}</li>
                <li>Add Items: {access.list.canAdd ? 'Yes' : 'No'}</li>
                <li>Edit Items: {access.list.canEdit ? 'Yes' : 'No'}</li>
                <li>Delete Items: {access.list.canDelete ? 'Yes' : 'No'}</li>
              </>
            )}
          </ul>
        </div>
      )}
    </div>
  );
};

export default PermissionPanel;
