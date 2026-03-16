import * as React from 'react';
import {
  ContextualMenu,
  DefaultButton,
  DetailsList,
  Dropdown,
  IContextualMenuProps,
  IIconProps,
  IColumn,
  IDropdownOption,
  ISpinButtonStyles,
  Link,
  Panel,
  PanelType,
  SearchBox,
  SpinButton,
  SelectionMode
} from '@fluentui/react';
import { Pagination } from '@pnp/spfx-controls-react/lib/pagination';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IScannedUserRecord } from '../models/ScanModels';
import { buildExcelBuffer, exportOrphanedUserReport } from '../services/ExcelExportService';
import SaveToSharePoint from './SaveToSharePoint';
import styles from './StaleDataReviewer.module.scss';

export interface IScanResultsTableProps {
  users: IScannedUserRecord[];
  context: WebPartContext;
  siteUrl?: string;
  listServerRelativeUrl?: string;
  listTitle?: string;
  selectedViewId?: string;
}

const statusOptions: IDropdownOption[] = [
  { key: 'All', text: 'All statuses' },
  { key: 'Active', text: 'Active' },
  { key: 'Disabled', text: 'Disabled' },
  { key: 'Deleted', text: 'Deleted' },
  { key: 'NotFound', text: 'Not found' },
  { key: 'Inactive', text: 'Inactive' },
  { key: 'Unknown', text: 'Unknown' }
];

const pageSizeIconProps: IIconProps = { iconName: 'People' };
const pageSizeSpinStyles: Partial<ISpinButtonStyles> = { spinButtonWrapper: { width: 90 } };

function formatDateTime(value?: string): string {
  if (!value) return '-';

  const date = new Date(value);
  if (isNaN(date.getTime())) {
    return value;
  }

  return date.toLocaleString();
}

const ScanResultsTable: React.FC<IScanResultsTableProps> = ({ users, context, siteUrl, listServerRelativeUrl, listTitle, selectedViewId }) => {
  const [query, setQuery] = React.useState<string>('');
  const [statusFilter, setStatusFilter] = React.useState<string>('All');
  const [currentPage, setCurrentPage] = React.useState<number>(1);
  const [pageSize, setPageSize] = React.useState<number>(10);
  const [isExporting, setIsExporting] = React.useState<boolean>(false);
  const [showSavePanel, setShowSavePanel] = React.useState<boolean>(false);
  const [saveBuffer, setSaveBuffer] = React.useState<ArrayBuffer | null>(null);
  const [saveFileName, setSaveFileName] = React.useState<string>('');

  const listBaseUrl = React.useMemo(() => {
    if (!siteUrl || !listServerRelativeUrl) {
      return undefined;
    }

    try {
      const normalizedRelative = /^https?:\/\//i.test(listServerRelativeUrl)
        ? listServerRelativeUrl
        : new URL(siteUrl).origin + listServerRelativeUrl;

      if (/\.aspx(\?|$)/i.test(normalizedRelative)) {
        return normalizedRelative;
      }

      return normalizedRelative.replace(/\/$/, '') + '/AllItems.aspx';
    } catch {
      return undefined;
    }
  }, [siteUrl, listServerRelativeUrl]);

  const getUniqueItemIds = React.useCallback((user: IScannedUserRecord): number[] => {
    if (!user.occurrences || user.occurrences.length === 0) {
      return [];
    }

    return Array.from(
      new Set(
        user.occurrences
          .map((occurrence) => Number(occurrence.itemId))
          .filter((itemId) => !isNaN(itemId) && itemId > 0)
      )
    );
  }, []);

  const buildAffectedItemsLink = React.useCallback((uniqueItemIds: number[]): string | undefined => {
    if (!listBaseUrl || uniqueItemIds.length === 0) {
      return undefined;
    }

    const params = new URLSearchParams();

    if (uniqueItemIds.length === 1) {
      params.set('FilterField1', 'ID');
      params.set('FilterValue1', String(uniqueItemIds[0]));
      params.set('FilterType1', 'Counter');
    } else {
      params.set('FilterFields1', 'ID');
      params.set('FilterValues1', uniqueItemIds.join(';#'));
      params.set('FilterTypes1', 'Counter');
    }

    if (selectedViewId) {
      params.set('viewid', selectedViewId);
    }

    return listBaseUrl + '?' + params.toString();
  }, [listBaseUrl, selectedViewId]);

  const onOpenAffectedItems = React.useCallback((event: React.MouseEvent<HTMLElement>): void => {
    event.preventDefault();

    const itemIdsRaw = event.currentTarget.getAttribute('data-item-ids');
    if (!itemIdsRaw) {
      return;
    }

    const uniqueItemIds = itemIdsRaw
      .split(',')
      .map((value) => Number(value))
      .filter((itemId) => !isNaN(itemId) && itemId > 0);

    const currentHref = buildAffectedItemsLink(uniqueItemIds);
    if (!currentHref) {
      return;
    }

    window.open(currentHref, '_blank', 'noopener,noreferrer');
  }, [buildAffectedItemsLink]);

  const columns = React.useMemo<IColumn[]>(() => ([
    { key: 'displayName', name: 'User', fieldName: 'displayName', minWidth: 180, isResizable: true },
    { key: 'status', name: 'Status', fieldName: 'status', minWidth: 90, maxWidth: 120, isResizable: true },
    { key: 'jobTitle', name: 'Job Title', fieldName: 'jobTitle', minWidth: 140, isResizable: true },
    { key: 'email', name: 'Email / UPN', fieldName: 'email', minWidth: 180, isResizable: true },
    { key: 'managerName', name: 'Manager Name', fieldName: 'managerName', minWidth: 160, isResizable: true },
    { key: 'managerEmail', name: 'Manager Email', fieldName: 'managerEmail', minWidth: 190, isResizable: true },
    { key: 'lastSignInDateTimeDisplay', name: 'Last Interactive Sign-In', fieldName: 'lastSignInDateTimeDisplay', minWidth: 180, isResizable: true },
    {
      key: 'itemCount',
      name: 'Items',
      fieldName: 'itemCount',
      minWidth: 90,
      maxWidth: 110,
      isResizable: true,
      onRender: (item?: IScannedUserRecord) => {
        if (!item) return null;

        if (item.itemCount <= 0) {
          return <span>{item.itemCount}</span>;
        }

        const uniqueItemIds = getUniqueItemIds(item);
        const href = buildAffectedItemsLink(uniqueItemIds);
        if (!href) {
          return <span>{item.itemCount}</span>;
        }

        return (
          <Link
            href={href}
            data-item-ids={uniqueItemIds.join(',')}
            onClick={onOpenAffectedItems}
            title="Open filtered list items"
          >
            {item.itemCount}
          </Link>
        );
      }
    },
    { key: 'fieldTitlesText', name: 'Fields', fieldName: 'fieldTitlesText', minWidth: 140, isResizable: true },
    { key: 'validationMessage', name: 'Notes', fieldName: 'validationMessage', minWidth: 200, isResizable: true }
  ]), [buildAffectedItemsLink, getUniqueItemIds, onOpenAffectedItems]);

  const tableItems = React.useMemo(() => {
    return users.map((user: IScannedUserRecord) => ({
      ...user,
      fieldTitlesText: user.fieldTitles.join(', '),
      email: user.email || user.userPrincipalName || '-',
      managerName: user.managerName || '-',
      managerEmail: user.managerEmail || '-',
      jobTitle: user.jobTitle || '-',
      lastSignInDateTimeDisplay: formatDateTime(user.lastSignInDateTime),
      validationMessage: user.validationMessage || '-'
    }));
  }, [users]);

  const filteredItems = React.useMemo(() => {
    const loweredQuery = query.toLowerCase().trim();

    return tableItems.filter((item: any) => {
      const statusMatch = statusFilter === 'All' || item.status === statusFilter;
      const textBlock = [
        item.displayName,
        item.status,
        item.jobTitle,
        item.email,
        item.managerName,
        item.managerEmail,
        item.lastSignInDateTimeDisplay,
        item.fieldTitlesText,
        item.validationMessage
      ].join(' ').toLowerCase();
      const queryMatch = loweredQuery.length === 0 || textBlock.indexOf(loweredQuery) !== -1;
      return statusMatch && queryMatch;
    });
  }, [query, statusFilter, tableItems]);

  const handleExport = React.useCallback(async (): Promise<void> => {
    setIsExporting(true);
    try {
      await exportOrphanedUserReport(
        filteredItems as unknown as IScannedUserRecord[],
        listTitle || 'List',
        siteUrl   || ''
      );
    } catch (err) {
      console.error('Excel export failed', err);
    } finally {
      setIsExporting(false);
    }
  }, [filteredItems, listTitle, siteUrl]);

  const handleSaveToSharePoint = React.useCallback(async (): Promise<void> => {
    try {
      const { buffer, fileName } = await buildExcelBuffer(
        filteredItems as unknown as IScannedUserRecord[],
        listTitle || 'List',
        siteUrl   || ''
      );
      setSaveBuffer(buffer);
      setSaveFileName(fileName);
      setShowSavePanel(true);
    } catch (err) {
      console.error('Failed to build Excel buffer', err);
    }
  }, [filteredItems, listTitle, siteUrl]);

  React.useEffect(() => {
    setCurrentPage(1);
  }, [query, statusFilter, pageSize]);

  const totalPages = React.useMemo(() => {
    return Math.max(1, Math.ceil(filteredItems.length / pageSize));
  }, [filteredItems.length, pageSize]);

  React.useEffect(() => {
    if (currentPage > totalPages) {
      setCurrentPage(totalPages);
    }
  }, [currentPage, totalPages]);

  const pagedItems = React.useMemo(() => {
    const start = (currentPage - 1) * pageSize;
    return filteredItems.slice(start, start + pageSize);
  }, [currentPage, filteredItems, pageSize]);

  return (
    <div className={styles.scanResultsSection}>
      <div className={styles.scanResultsToolbar}>
        <SearchBox
          placeholder="Search users, fields, status, job title"
          value={query}
          onChange={(_event, value) => setQuery(value || '')}
        />
        <Dropdown
          label="Filter by status"
          selectedKey={statusFilter}
          options={statusOptions}
          onChange={(_event, option) => setStatusFilter(String(option?.key || 'All'))}
        />
        <SpinButton
          label="Page size"
          iconProps={pageSizeIconProps}
          value={String(pageSize)}
          min={1}
          max={100}
          step={1}
          incrementButtonAriaLabel="Increase page size"
          decrementButtonAriaLabel="Decrease page size"
          styles={pageSizeSpinStyles}
          onChange={(_event, value) => {
            const parsed = Number(value);
            if (isNaN(parsed)) return;

            const next = Math.max(1, Math.min(100, parsed));
            setPageSize(next);
          }}
        />
        <DefaultButton
          text="Export"
          iconProps={{ iconName: 'Export' }}
          disabled={filteredItems.length === 0}
          menuAs={(props: IContextualMenuProps) => <ContextualMenu {...props} />}
          menuProps={{
            directionalHintFixed: true,
            items: [
              {
                key: 'saveToSharePoint',
                text: 'SharePoint',
                iconProps: { iconName: 'SharepointAppIcon16' },
                onClick: () => { void handleSaveToSharePoint(); }
              },
              {
                key: 'download',
                text: 'Download',
                iconProps: { iconName: 'ExcelDocument' },
                disabled: isExporting,
                onClick: () => { void handleExport(); }
              }
            ]
          }}
        />
      </div>
      <DetailsList
        items={pagedItems}
        columns={columns}
        selectionMode={SelectionMode.none}
        compact={false}
      />
      <div className={styles.paginationBar}>
        {filteredItems.length > pageSize && (
          <Pagination
            currentPage={currentPage}
            totalPages={totalPages}
            onChange={(page: number) => setCurrentPage(page)}
            limiter={3}
            hideFirstPageJump={false}
            hideLastPageJump={false}
          />
        )}
      </div>
      {showSavePanel && saveBuffer && (
        <Panel
          isOpen={showSavePanel}
          type={PanelType.medium}
          headerText="Save to SharePoint"
          onDismiss={() => setShowSavePanel(false)}
          isLightDismiss
        >
          <SaveToSharePoint
            context={context}
            buffer={saveBuffer}
            fileName={saveFileName}
            onSaved={(_url) => setShowSavePanel(false)}
            onCancel={() => setShowSavePanel(false)}
          />
        </Panel>
      )}
    </div>
  );
};

export default ScanResultsTable;
