import * as React from 'react';
import {
  DetailsList,
  Dropdown,
  IDropdownOption,
  IColumn,
  Modal,
  SearchBox,
  SelectionMode,
  Spinner,
  SpinnerSize,
  Text
} from '@fluentui/react';
import styles from './StaleDataReviewer.module.scss';

export interface IPermissionModalProps {
  isOpen: boolean;
  title: string;
  scope: 'site' | 'list';
  loading?: boolean;
  error?: string | null;
  permissions?: Record<string, boolean>;
  onDismiss: () => void;
}

interface IPermissionRow {
  key: string;
  permission: string;
  description: string;
  status: 'Allowed' | 'Denied';
}

interface IPermissionSection {
  key: string;
  title: string;
  rows: IPermissionRow[];
}

const SITE_PERMISSION_DETAILS: Array<{ permission: string; description: string }> = [
  { permission: 'ViewPages', description: 'View pages in the site' },
  { permission: 'AddAndCustomizePages', description: 'Add, change, or delete HTML/web part pages' },
  { permission: 'ApplyThemesAndBorders', description: 'Apply a theme or borders to the website' },
  { permission: 'ApplyStyleSheets', description: 'Apply a style sheet to the website' },
  { permission: 'ManageWeb', description: 'Perform all admin tasks on the web' },
  { permission: 'ManagePermissions', description: 'Create/change permission levels and assign permissions' },
  { permission: 'ManageSubwebs', description: 'Create and manage subsites' },
  { permission: 'CreateSSCSite', description: 'Create a site via Self-Service Site Creation' },
  { permission: 'BrowseDirectories', description: 'Enumerate files/folders via SharePoint Designer' },
  { permission: 'BrowseUserInfo', description: 'View information about users of the site' },
  { permission: 'ManageAlerts', description: 'Manage alerts for all users' },
  { permission: 'UseRemoteAPIs', description: 'Use SOAP, WebDAV, or SharePoint Designer' },
  { permission: 'UseClientIntegration', description: 'Use features that launch client applications' },
  { permission: 'ViewUsageData', description: 'View reports on website usage' },
  { permission: 'Open', description: 'Open a site, list, or folder to access items inside' },
  { permission: 'EditMyUserInfo', description: 'Edit personal user information' },
  { permission: 'EnumeratePermissions', description: 'Enumerate permissions on the site, list, or library' }
];

const LIST_PERMISSION_DETAILS: Array<{ permission: string; description: string }> = [
  { permission: 'ViewListItems', description: 'View items in lists and documents in libraries' },
  { permission: 'AddListItems', description: 'Add items to lists or documents to libraries' },
  { permission: 'EditListItems', description: 'Edit items in lists or documents in libraries' },
  { permission: 'DeleteListItems', description: 'Delete items from lists or documents from libraries' },
  { permission: 'ApproveItems', description: 'Approve a minor version of a list item or document' },
  { permission: 'OpenItems', description: 'View the source of documents' },
  { permission: 'ViewVersions', description: 'View past versions of a list item or document' },
  { permission: 'DeleteVersions', description: 'Delete past versions of a list item or document' },
  { permission: 'ManageLists', description: 'Create/delete lists, add/remove columns and views' },
  { permission: 'ViewFormPages', description: 'View forms for list items' },
  { permission: 'CreateAlerts', description: 'Create alerts for list items or documents' },
  { permission: 'ViewApplicationPages', description: 'View application pages (e.g. _layouts)' }
];

const SPECIAL_PERMISSION_DETAILS: Array<{ permission: string; description: string }> = [
  { permission: 'EmptyMask', description: 'No permissions (value = 0)' },
  { permission: 'FullMask', description: 'All permissions' }
];

const descriptionByPermission: Record<string, string> = [
  ...SITE_PERMISSION_DETAILS,
  ...LIST_PERMISSION_DETAILS,
  ...SPECIAL_PERMISSION_DETAILS
].reduce((acc, item) => {
  acc[item.permission] = item.description;
  return acc;
}, {} as Record<string, string>);

const statusOptions: IDropdownOption[] = [
  { key: 'all', text: 'All' },
  { key: 'allowed', text: 'Allowed' },
  { key: 'denied', text: 'Denied' }
];

const columns: IColumn[] = [
  {
    key: 'permission',
    name: 'Permission',
    fieldName: 'permission',
    minWidth: 220,
    maxWidth: 500,
    isResizable: true
  },
  {
    key: 'status',
    name: 'Status',
    fieldName: 'status',
    minWidth: 90,
    maxWidth: 120,
    isResizable: true
  },
  {
    key: 'description',
    name: 'Description',
    fieldName: 'description',
    minWidth: 300,
    maxWidth: 620,
    isResizable: true
  }
];

const PermissionModal: React.FC<IPermissionModalProps> = ({
  isOpen,
  title,
  scope,
  loading,
  error,
  permissions,
  onDismiss
}) => {
  const [query, setQuery] = React.useState<string>('');
  const [statusFilter, setStatusFilter] = React.useState<string>('all');

  React.useEffect(() => {
    if (!isOpen) {
      setQuery('');
      setStatusFilter('all');
    }
  }, [isOpen]);

  const rows = React.useMemo((): IPermissionRow[] => {
    if (!permissions) return [];

    return Object.keys(permissions)
      .sort((a: string, b: string) => a.localeCompare(b))
      .map((name: string) => ({
        key: name,
        permission: name,
        description: descriptionByPermission[name] || name,
        status: permissions[name] ? 'Allowed' : 'Denied'
      }));
  }, [permissions]);

  const filteredRows = React.useMemo((): IPermissionRow[] => {
    const searchText = query.trim().toLowerCase();

    return rows.filter((row: IPermissionRow) => {
      const searchMatch = searchText.length === 0 ||
        row.permission.toLowerCase().indexOf(searchText) !== -1 ||
        row.description.toLowerCase().indexOf(searchText) !== -1;
      const filterMatch =
        statusFilter === 'all' ||
        (statusFilter === 'allowed' && row.status === 'Allowed') ||
        (statusFilter === 'denied' && row.status === 'Denied');

      return searchMatch && filterMatch;
    });
  }, [rows, query, statusFilter]);

  const sections = React.useMemo((): IPermissionSection[] => {
    const primaryPermissions = new Set((scope === 'site' ? SITE_PERMISSION_DETAILS : LIST_PERMISSION_DETAILS).map((item) => item.permission));
    const specialPermissions = new Set(SPECIAL_PERMISSION_DETAILS.map((item) => item.permission));

    const primaryRows = filteredRows.filter((row) => primaryPermissions.has(row.permission));
    const specialRows = filteredRows.filter((row) => specialPermissions.has(row.permission));

    const builtSections: IPermissionSection[] = [];

    if (primaryRows.length > 0) {
      builtSections.push({
        key: scope,
        title: scope === 'site' ? 'Site Level Permissions' : 'List Level Permissions',
        rows: primaryRows
      });
    }

    if (specialRows.length > 0) {
      builtSections.push({
        key: 'special',
        title: 'Special / Cross-cutting',
        rows: specialRows
      });
    }

    return builtSections;
  }, [filteredRows, scope]);

  return (
    <Modal
      isOpen={isOpen}
      onDismiss={onDismiss}
      isBlocking={false}
      containerClassName={styles.permissionModalContainer}
    >
      <div className={styles.permissionModalHeader}>
        <h3>{title}</h3>
      </div>

      <div className={styles.permissionModalFilters}>
        <SearchBox
          placeholder="Search permissions"
          value={query}
          onChange={(_ev, value) => setQuery(value || '')}
        />
        <Dropdown
          label="Filter"
          selectedKey={statusFilter}
          options={statusOptions}
          onChange={(_ev, option) => setStatusFilter(String(option?.key || 'all'))}
        />
      </div>

      <div className={styles.permissionModalBody}>
        {loading && (
          <div className={styles.permissionModalState}>
            <Spinner size={SpinnerSize.medium} label="Loading permissions..." />
          </div>
        )}

        {!loading && error && <div className={styles.permissionError}>{error}</div>}

        {!loading && !error && (
          sections.length > 0 ? (
            <div>
              {sections.map((section, index) => (
                <div key={section.key} style={{ marginTop: index === 0 ? 0 : 18 }}>
                  <Text variant="mediumPlus" styles={{ root: { fontWeight: 600, marginBottom: 8 } }}>
                    {section.title}
                  </Text>
                  <DetailsList
                    items={section.rows}
                    columns={columns}
                    selectionMode={SelectionMode.none}
                    compact={false}
                  />
                </div>
              ))}
            </div>
          ) : (
            <div className={styles.permissionModalState}>
              <Text variant="small">No permissions match the current filters.</Text>
            </div>
          )
        )}
      </div>
    </Modal>
  );
};

export default PermissionModal;
