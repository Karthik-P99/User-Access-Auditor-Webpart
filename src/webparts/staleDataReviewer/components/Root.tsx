import * as React from 'react';
import styles from './StaleDataReviewer.module.scss';
import { ISite, SitePicker } from '@pnp/spfx-controls-react/lib/SitePicker';
import { ListPicker } from '@pnp/spfx-controls-react/lib/ListPicker';
import {
    ComboBox,
    DefaultButton,
    getTheme,
    Icon,
    IComboBoxOption,
    IconButton,
    Modal,
    MessageBar,
    MessageBarType,
    PrimaryButton,
    ProgressIndicator,
    Pivot,
    PivotItem,
    Text,
    TooltipHost
} from '@fluentui/react';
import {
    DataVizPalette,
    GaugeChart,
    GaugeChartVariant,
    GaugeValueFormat
} from '@fluentui/react-charting';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { isEmpty } from '@microsoft/sp-lodash-subset/lib/index';
import { AzureOpenAI } from 'openai';
import DOMPurify from 'dompurify';
import PermissionModal from './PermissionModal';
import { checkListAccess, checkSiteAccess } from '../services/sharepointservice';
import { IOrphanedUserScanResult, IPersonFieldInfo, IScanProgress } from '../models/ScanModels';
import { runOrphanedUserScan } from '../services/orphaneduserscanservice';
import { getPersonFields } from '../services/listscanservice';
import { getListMetrics, getSiteStorageMetrics, IListMetrics, ISiteStorageMetrics } from '../services/metricsservice';
import ScanSummaryCards from './ScanSummaryCards';
import ScanResultsTable from './ScanResultsTable';
import VisualizationsTab from './VisualizationsTab';

interface IMetaLabelProps {
    label: string;
    tooltip: string;
}

const MetaLabel: React.FC<IMetaLabelProps> = ({ label, tooltip }) => (
    <span style={{ display: 'inline-flex', alignItems: 'center', gap: '0.3rem' }}>
        <span>{label}</span>
        <TooltipHost content={tooltip}>
            <IconButton
                iconProps={{ iconName: 'Info' }}
                styles={{
                    root: { width: 16, height: 16, minWidth: 16 },
                    icon: { fontSize: 12, color: 'rgba(0,120,212,0.85)' }
                }}
                ariaLabel={`Info: ${label}`}
            />
        </TooltipHost>
    </span>
);

const HtmlRenderer = ({ html }: { html: string }) => {
    const clean = DOMPurify.sanitize(html);
    return <div dangerouslySetInnerHTML={{ __html: clean }} />;
};

export interface IRootProps {
    context: WebPartContext;
    useAiHighlights: boolean;
    isConnectionValidated: boolean;
    targetUri: string;
    apiKey: string;
    modelName: string;
    apiVersion: string;
    systemPrompt: string;
}

interface IFoundryRuntimeConfig {
    baseURL: string;
    apiVersion: string | null;
}

function parseFoundryRuntimeConfig(targetUri: string): IFoundryRuntimeConfig | null {
    try {
        const url = new URL(targetUri);
        return {
            baseURL: `${url.origin}/openai`,
            apiVersion: url.searchParams.get('api-version') || null
        };
    } catch {
        return null;
    }
}

const Root: React.FC<IRootProps> = ({ context, useAiHighlights, isConnectionValidated, targetUri, apiKey, modelName, apiVersion, systemPrompt }) => {
    const [siteUrl, setSiteUrl] = React.useState<string>((context && context.pageContext && context.pageContext.web && context.pageContext.web.absoluteUrl) || '');
    const [selectedList, setSelectedList] = React.useState<any>(null);
    const [viewOptions, setViewOptions] = React.useState<IComboBoxOption[]>([]);
    const [selectedViewId, setSelectedViewId] = React.useState<string | undefined>(undefined);
    const [viewsLoading, setViewsLoading] = React.useState<boolean>(false);
    const [viewsError, setViewsError] = React.useState<string | null>(null);
    const [selectedViewHasIdColumn, setSelectedViewHasIdColumn] = React.useState<boolean | undefined>(undefined);

    const [availableFields, setAvailableFields] = React.useState<IPersonFieldInfo[]>([]);
    const [selectedFields, setSelectedFields] = React.useState<IPersonFieldInfo[]>([]);
    const [activeAvailableField, setActiveAvailableField] = React.useState<string | undefined>(undefined);
    const [activeSelectedField, setActiveSelectedField] = React.useState<string | undefined>(undefined);
    const [fieldsLoading, setFieldsLoading] = React.useState<boolean>(false);
    const [fieldsError, setFieldsError] = React.useState<string | null>(null);

    const [siteMetrics, setSiteMetrics] = React.useState<ISiteStorageMetrics | null>(null);
    const [listMetrics, setListMetrics] = React.useState<IListMetrics | null>(null);
    const [siteMetricsLoading, setSiteMetricsLoading] = React.useState<boolean>(false);
    const [listMetricsLoading, setListMetricsLoading] = React.useState<boolean>(false);
    const [isSiteMetadataModalOpen, setIsSiteMetadataModalOpen] = React.useState<boolean>(false);
    const [isListMetadataModalOpen, setIsListMetadataModalOpen] = React.useState<boolean>(false);

    const [scanResult, setScanResult] = React.useState<IOrphanedUserScanResult | null>(null);
    const [scanLoading, setScanLoading] = React.useState<boolean>(false);
    const [scanError, setScanError] = React.useState<string | null>(null);
    const [scanProgress, setScanProgress] = React.useState<IScanProgress | null>(null);
    const [aiHighlightSummary, setAiHighlightSummary] = React.useState<string>('');
    const [aiHighlightLoading, setAiHighlightLoading] = React.useState<boolean>(false);
    const [aiHighlightError, setAiHighlightError] = React.useState<string | null>(null);

    const [isSiteModalOpen, setIsSiteModalOpen] = React.useState<boolean>(false);
    const [isListModalOpen, setIsListModalOpen] = React.useState<boolean>(false);
    const [sitePermissions, setSitePermissions] = React.useState<Record<string, boolean> | undefined>(undefined);
    const [listPermissions, setListPermissions] = React.useState<Record<string, boolean> | undefined>(undefined);
    const [sitePermissionsLoading, setSitePermissionsLoading] = React.useState<boolean>(false);
    const [listPermissionsLoading, setListPermissionsLoading] = React.useState<boolean>(false);
    const [sitePermissionsError, setSitePermissionsError] = React.useState<string | null>(null);
    const [listPermissionsError, setListPermissionsError] = React.useState<string | null>(null);

    const resetScanAndFieldState = React.useCallback(() => {
        setAvailableFields([]);
        setSelectedFields([]);
        setActiveAvailableField(undefined);
        setActiveSelectedField(undefined);
        setViewOptions([]);
        setSelectedViewId(undefined);
        setViewsError(null);
        setSelectedViewHasIdColumn(undefined);
        setFieldsError(null);
        setScanResult(null);
        setScanError(null);
        setScanProgress(null);
    }, []);

    const handleSiteChange = React.useCallback((sites: ISite[] | ISite | string) => {
        let selectedSites: ISite[] = [];

        if (Array.isArray(sites)) {
            selectedSites = sites;
        } else if (typeof sites === 'object' && sites !== null) {
            selectedSites = [sites as ISite];
        } else if (typeof sites === 'string') {
            setSiteUrl(sites);
            setSelectedList(null);
            resetScanAndFieldState();
            return;
        }

        if (selectedSites.length === 1) {
            const s = selectedSites[0];
            setSiteUrl((s as any).Url || (s as any).url || (s as any).ServerRelativeUrl || '');
        } else if (selectedSites.length > 1) {
            setSiteUrl(selectedSites.map(s => (s as any).Url || (s as any).url || '').filter(Boolean).join('; '));
        } else {
            setSiteUrl('');
        }

        setSelectedList(null);
        resetScanAndFieldState();
    }, [resetScanAndFieldState]);

    const handleListChange = React.useCallback((lists: any) => {
        setSelectedList(lists);
        resetScanAndFieldState();
    }, [resetScanAndFieldState]);

    const getSelectedListLabel = React.useCallback((lists: any) => {
        if (!lists) return 'None';
        if (typeof lists === 'string') return lists;
        if (Array.isArray(lists) && lists.length > 0) {
            const first = lists[0];
            return first && (first.Title || first.title || first.Name || first.Id) ? (first.Title || first.title || first.Name || first.Id) : JSON.stringify(first);
        }
        return lists && (lists.Title || lists.title || lists.Name || lists.Id) ? (lists.Title || lists.title || lists.Name || lists.Id) : JSON.stringify(lists);
    }, []);

    const selectedListValue = React.useMemo(() => {
        if (!selectedList) return undefined;
        if (typeof selectedList === 'string') return selectedList;
        if (Array.isArray(selectedList) && selectedList.length > 0) {
            const first = selectedList[0];
            return first && (first.Id || first.ID || first.Title || first.title || first.Name);
        }
        return selectedList && (selectedList.Id || selectedList.ID || selectedList.Title || selectedList.title || selectedList.Name);
    }, [selectedList]);

    React.useEffect(() => {
        let cancelled = false;

        interface ISharePointViewInfo {
            Id?: string;
            Title?: string;
            DefaultView?: boolean;
            PersonalView?: boolean;
            Hidden?: boolean;
        }

        function isGuid(value: string): boolean {
            return /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(value);
        }

        async function loadViews(): Promise<void> {
            if (!selectedListValue || !siteUrl) {
                if (!cancelled) {
                    setViewOptions([]);
                    setSelectedViewId(undefined);
                    setViewsError(null);
                }
                return;
            }

            setViewsLoading(true);
            setViewsError(null);

            try {
                const cleanSiteUrl = siteUrl.replace(/\/$/, '');
                const listToken = String(selectedListValue);
                const escapedListTitle = listToken.replace(/'/g, "''");
                const listAddress = isGuid(listToken)
                    ? `lists(guid'${listToken}')`
                    : `lists/getByTitle('${escapedListTitle}')`;

                const requestUrl = `${cleanSiteUrl}/_api/web/${listAddress}/views?$select=Id,Title,DefaultView,PersonalView,Hidden&$filter=Hidden eq false`;
                const response = await fetch(requestUrl, {
                    method: 'GET',
                    credentials: 'include',
                    headers: {
                        Accept: 'application/json;odata=nometadata'
                    }
                });

                if (!response.ok) {
                    throw new Error(`Failed to load views (${response.status})`);
                }

                const payload = await response.json();
                const rows: ISharePointViewInfo[] = payload && Array.isArray(payload.value) ? payload.value : [];
                const normalized = rows
                    .filter((view) => !!view && !!view.Id)
                    .map((view) => ({
                        id: String(view.Id),
                        title: (view.Title || 'Untitled view') + (view.DefaultView ? ' (default)' : '') + (view.PersonalView ? ' (personal)' : ''),
                        defaultView: !!view.DefaultView
                    }));

                if (cancelled) return;

                const options: IComboBoxOption[] = normalized.map((view) => ({
                    key: view.id,
                    text: view.title
                }));

                setViewOptions(options);

                const preferred = normalized.find((view) => view.defaultView) || normalized[0];
                setSelectedViewId(preferred ? preferred.id : undefined);
            } catch (e: any) {
                if (!cancelled) {
                    setViewOptions([]);
                    setSelectedViewId(undefined);
                    setViewsError(e?.message || 'Unable to load list views');
                }
            } finally {
                if (!cancelled) {
                    setViewsLoading(false);
                }
            }
        }

        void loadViews();
        return () => { cancelled = true; };
    }, [selectedListValue, siteUrl]);

    React.useEffect(() => {
        let cancelled = false;

        function isGuid(value: string): boolean {
            return /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(value);
        }

        async function validateSelectedViewFields(): Promise<void> {
            if (!selectedViewId || !selectedListValue || !siteUrl) {
                if (!cancelled) setSelectedViewHasIdColumn(undefined);
                return;
            }

            if (!cancelled) setSelectedViewHasIdColumn(undefined);

            try {
                const cleanSiteUrl = siteUrl.replace(/\/$/, '');
                const listToken = String(selectedListValue);
                const escapedListTitle = listToken.replace(/'/g, "''");
                const listAddress = isGuid(listToken)
                    ? `lists(guid'${listToken}')`
                    : `lists/getByTitle('${escapedListTitle}')`;

                const requestUrl = `${cleanSiteUrl}/_api/web/${listAddress}/views(guid'${selectedViewId}')/ViewFields`;
                const response = await fetch(requestUrl, {
                    method: 'GET',
                    credentials: 'include',
                    headers: {
                        Accept: 'application/json;odata=nometadata'
                    }
                });

                if (!response.ok) {
                    throw new Error('Unable to validate selected view fields');
                }

                const payload = await response.json();
                const items = payload && payload.Items;
                const fieldNames: string[] = Array.isArray(items)
                    ? items
                    : items && Array.isArray(items.results)
                        ? items.results
                        : [];

                const hasIdField = fieldNames.some((name) => String(name).toLowerCase() === 'id');
                if (!cancelled) {
                    setSelectedViewHasIdColumn(hasIdField);
                }
            } catch {
                if (!cancelled) {
                    setSelectedViewHasIdColumn(undefined);
                }
            }
        }

        void validateSelectedViewFields();
        return () => { cancelled = true; };
    }, [selectedViewId, selectedListValue, siteUrl]);

    React.useEffect(() => {
        let cancelled = false;

        async function loadFields(): Promise<void> {
            if (!selectedListValue || !siteUrl) {
                if (!cancelled) {
                    setAvailableFields([]);
                    setSelectedFields([]);
                    setFieldsError(null);
                }
                return;
            }

            setFieldsLoading(true);
            setFieldsError(null);
            try {
                const fields = await getPersonFields(String(selectedListValue), siteUrl);
                if (cancelled) return;

                setAvailableFields(fields);
                setSelectedFields([]);
                setActiveAvailableField(undefined);
                setActiveSelectedField(undefined);
            } catch (e: any) {
                if (!cancelled) {
                    setAvailableFields([]);
                    setSelectedFields([]);
                    setFieldsError(e?.message || String(e));
                }
            } finally {
                if (!cancelled) {
                    setFieldsLoading(false);
                }
            }
        }

        void loadFields();
        return () => { cancelled = true; };
    }, [selectedListValue, siteUrl]);

    React.useEffect(() => {
        let cancelled = false;

        async function loadSiteMetrics(): Promise<void> {
            if (!siteUrl) {
                if (!cancelled) setSiteMetrics(null);
                return;
            }

            setSiteMetricsLoading(true);
            try {
                const metrics = await getSiteStorageMetrics(siteUrl);
                if (!cancelled) setSiteMetrics(metrics);
            } catch {
                if (!cancelled) setSiteMetrics(null);
            } finally {
                if (!cancelled) setSiteMetricsLoading(false);
            }
        }

        void loadSiteMetrics();
        return () => { cancelled = true; };
    }, [siteUrl]);

    React.useEffect(() => {
        let cancelled = false;

        async function loadListMetrics(): Promise<void> {
            if (!selectedListValue || !siteUrl) {
                if (!cancelled) setListMetrics(null);
                return;
            }

            setListMetricsLoading(true);
            try {
                const metrics = await getListMetrics(String(selectedListValue), siteUrl);
                if (!cancelled) setListMetrics(metrics);
            } catch {
                if (!cancelled) setListMetrics(null);
            } finally {
                if (!cancelled) setListMetricsLoading(false);
            }
        }

        void loadListMetrics();
        return () => { cancelled = true; };
    }, [selectedListValue, siteUrl]);

    const moveToSelected = React.useCallback(() => {
        if (!activeAvailableField) return;

        const source = availableFields.find((f) => f.internalName === activeAvailableField);
        if (!source) return;

        setAvailableFields((previous) => previous.filter((f) => f.internalName !== activeAvailableField));
        setSelectedFields((previous) => previous.concat(source));
        setActiveAvailableField(undefined);
    }, [activeAvailableField, availableFields]);

    const moveToAvailable = React.useCallback(() => {
        if (!activeSelectedField) return;

        const source = selectedFields.find((f) => f.internalName === activeSelectedField);
        if (!source) return;

        setSelectedFields((previous) => previous.filter((f) => f.internalName !== activeSelectedField));
        setAvailableFields((previous) => previous.concat(source));
        setActiveSelectedField(undefined);
    }, [activeSelectedField, selectedFields]);

    const moveAllToSelected = React.useCallback(() => {
        if (availableFields.length === 0) return;
        setSelectedFields((previous) => previous.concat(availableFields));
        setAvailableFields([]);
        setActiveAvailableField(undefined);
    }, [availableFields]);

    const moveAllToAvailable = React.useCallback(() => {
        if (selectedFields.length === 0) return;
        setAvailableFields((previous) => previous.concat(selectedFields));
        setSelectedFields([]);
        setActiveSelectedField(undefined);
    }, [selectedFields]);

    const openSitePermissions = React.useCallback(async () => {
        if (!siteUrl) return;
        setIsSiteModalOpen(true);
        setSitePermissionsError(null);
        setSitePermissions(undefined);
        setSitePermissionsLoading(true);
        try {
            const result = await checkSiteAccess(siteUrl);
            setSitePermissions(result.permissions);
        } catch (e: any) {
            setSitePermissionsError(e?.message || String(e));
        } finally {
            setSitePermissionsLoading(false);
        }
    }, [siteUrl]);

    const openListPermissions = React.useCallback(async () => {
        if (!selectedListValue) return;
        setIsListModalOpen(true);
        setListPermissionsError(null);
        setListPermissions(undefined);
        setListPermissionsLoading(true);
        try {
            const result = await checkListAccess(String(selectedListValue), siteUrl);
            setListPermissions(result.permissions);
        } catch (e: any) {
            setListPermissionsError(e?.message || String(e));
        } finally {
            setListPermissionsLoading(false);
        }
    }, [selectedListValue, siteUrl]);

    const runScan = React.useCallback(async () => {
        if (!selectedListValue || !siteUrl || selectedFields.length === 0) {
            return;
        }

        setAiHighlightSummary('');
        setAiHighlightError(null);
        setAiHighlightLoading(false);
        setScanLoading(true);
        setScanError(null);
        setScanProgress({ stage: 'start', message: 'Starting scan...', percent: 0 });
        setScanResult(null);

        try {
            const result = await runOrphanedUserScan(
                context,
                String(selectedListValue),
                selectedFields.map((field) => field.internalName),
                siteUrl,
                (progress: IScanProgress) => setScanProgress(progress)
            );
            setScanResult(result);
        } catch (e: any) {
            setScanError(e?.message || String(e));
        } finally {
            setScanLoading(false);
        }
    }, [context, selectedListValue, selectedFields, siteUrl]);

    React.useEffect(() => {
        let cancelled = false;

        async function generateAuditHighlights(): Promise<void> {
            if (!scanResult) {
                if (!cancelled) {
                    setAiHighlightSummary('');
                    setAiHighlightError(null);
                    setAiHighlightLoading(false);
                }
                return;
            }

            if (!useAiHighlights || !isConnectionValidated) {
                if (!cancelled) {
                    setAiHighlightSummary('');
                    setAiHighlightError(null);
                    setAiHighlightLoading(false);
                }
                return;
            }

            const config = parseFoundryRuntimeConfig(targetUri);
            const resolvedModelName = (modelName || '').trim();
            const resolvedApiVersion = (config?.apiVersion || apiVersion || '2024-05-01-preview').trim();

            if (!config || !apiKey || !resolvedModelName) {
                if (!cancelled) {
                    setAiHighlightSummary('');
                    setAiHighlightError('AI Highlights is enabled, but model configuration is incomplete.');
                    setAiHighlightLoading(false);
                }
                return;
            }

            if (!cancelled) {
                setAiHighlightLoading(true);
                setAiHighlightError(null);
            }

            try {
                const client = new AzureOpenAI({
                    baseURL: config.baseURL,
                    apiKey,
                    apiVersion: resolvedApiVersion,
                    dangerouslyAllowBrowser: true
                });

                const statusRollup = [
                    `Active: ${scanResult.summary.active}`,
                    `Inactive: ${scanResult.summary.inactive}`,
                    `Disabled: ${scanResult.summary.disabled}`,
                    `Deleted: ${scanResult.summary.deleted}`,
                    `NotFound: ${scanResult.summary.notFound}`,
                    `Unknown: ${scanResult.summary.unknown}`
                ].join(', ');

                const detailRows = scanResult.users
                    .slice(0, 80)
                    .map((user) => ({
                        displayName: user.displayName,
                        email: user.email || '',
                        status: user.status,
                        itemCount: user.itemCount,
                        fieldTitles: user.fieldTitles,
                        validationMessage: user.validationMessage || ''
                    }));

                const customSystemPrompt = (systemPrompt || '').trim();
                const systemText = [
                    'You create concise SharePoint audit highlights.',
                    customSystemPrompt
                ].filter(Boolean).join('\n\n');
                const promptText = [
                    `Generate short highlights for this user-audit report as semantic HTML only (no markdown, no code fences).`,
                    `Use concise structure: <p> overall risk, <ul> top findings (3-5), and <ol> actionable next steps (3-5).`,
                    `Keep it concise and suitable for an audit report section.`,
                    `List: ${scanResult.list.title}`,
                    `Totals: items=${scanResult.summary.totalItems}, fields=${scanResult.summary.totalFields}, references=${scanResult.summary.totalReferences}, uniqueUsers=${scanResult.summary.uniqueUsers}, affectedItems=${scanResult.summary.affectedItems}`,
                    `Status counts: ${statusRollup}`,
                    `User details sample (first ${detailRows.length} rows): ${JSON.stringify(detailRows)}`
                ].join('\n');

                const completion = await client.chat.completions.create({
                    model: resolvedModelName,
                    messages: [
                        { role: 'system', content: systemText },
                        { role: 'user', content: promptText }
                    ]
                });

                const content = completion?.choices?.[0] && (completion.choices[0] as any)?.message?.content
                    ? String((completion.choices[0] as any).message.content)
                    : '';

                if (!cancelled) {
                    setAiHighlightSummary(content || 'No AI highlights were returned.');
                    setAiHighlightError(null);
                }
            } catch (e: any) {
                if (!cancelled) {
                    setAiHighlightSummary('');
                    setAiHighlightError(e?.message || 'Failed to generate AI highlights.');
                }
            } finally {
                if (!cancelled) {
                    setAiHighlightLoading(false);
                }
            }
        }

        void generateAuditHighlights();
        return () => { cancelled = true; };
    }, [scanResult, useAiHighlights, isConnectionValidated, targetUri, apiKey, modelName, apiVersion, systemPrompt]);

    const theme = getTheme();

    const buildStorageGauge = React.useCallback((totalSizeMB?: number, streamSizeMB?: number) => {
        const total = Number(totalSizeMB || 0);
        const stream = Number(streamSizeMB || 0);

        if (!total || total <= 0) {
            return undefined;
        }

        const currentSize = Math.max(0, Math.min(stream, total));
        const currentPercent = Math.round((currentSize / total) * 100);
        const versionPercent = Math.max(0, 100 - currentPercent);

        return {
            chartValue: currentPercent,
            segments: [
                { size: currentPercent, legend: 'Current', color: DataVizPalette.color4 },
                { size: versionPercent, legend: 'Version', color: DataVizPalette.color5 }
            ]
        };
    }, []);

    const siteStorageGauge = React.useMemo(
        () => buildStorageGauge(siteMetrics?.totalSizeMB, siteMetrics?.streamSizeMB),
        [buildStorageGauge, siteMetrics]
    );

    const listStorageGauge = React.useMemo(
        () => buildStorageGauge(listMetrics?.totalSizeMB, listMetrics?.streamSizeMB),
        [buildStorageGauge, listMetrics]
    );

    const formatDateTime = React.useCallback((value?: string): string => {
        if (!value) return 'n/a';
        const dt = new Date(value);
        if (isNaN(dt.getTime())) return value;
        return dt.toLocaleString();
    }, []);

    return (
        <div className={styles.root} style={{ boxShadow: theme.effects?.elevation8 }}>
            <div className={styles.heroSection}>
                <div>
                    <Text variant="xLarge" className={styles.heroTitle}>User Access Auditor</Text>
                    <Text variant="medium" className={styles.heroSubtitle}>
                        Identify inactive, deleted, or missing users referenced in your SharePoint fields. Keep your site secure and permissions up to date.
                    </Text>
                </div>
            </div>

            <div className={styles.pickers}>
                <div className={styles.pickerItem}>
                    <div className={styles.pickerCard}>
                        <div className={styles.pickerHeader}>
                            <span className={styles.pickerHeaderText}>Site</span>
                            <span className={styles.pickerHeaderActions}>
                                <IconButton
                                    iconProps={{ iconName: 'Info' }}
                                    title="View Site Metadata"
                                    ariaLabel="View Site Metadata"
                                    onClick={() => setIsSiteMetadataModalOpen(true)}
                                    disabled={isEmpty(siteUrl)}
                                />
                                <IconButton
                                    iconProps={{ iconName: 'Permissions' }}
                                    title="View My Site Permission"
                                    ariaLabel="View My Site Permission"
                                    onClick={openSitePermissions}
                                    disabled={isEmpty(siteUrl)}
                                />
                            </span>
                        </div>
                    <SitePicker
                        context={context as any}
                        label="Site"
                        multiSelect={false}
                        onChange={handleSiteChange}
                        initialSites={[{
                            url: context.pageContext.web.absoluteUrl,
                            title: context.pageContext.web.title,
                        } as ISite]}
                    />
                    </div>
                </div>

                <div className={styles.pickerItem}>
                    <div className={styles.pickerCard}>
                        <div className={styles.pickerHeader}>
                            <span className={styles.pickerHeaderText}>List</span>
                            <span className={styles.pickerHeaderActions}>
                                <IconButton
                                    iconProps={{ iconName: 'Info' }}
                                    title="View List Metadata"
                                    ariaLabel="View List Metadata"
                                    onClick={() => setIsListMetadataModalOpen(true)}
                                    disabled={!selectedListValue || isEmpty(siteUrl)}
                                />
                                <IconButton
                                    iconProps={{ iconName: 'Permissions' }}
                                    title="View My List Permission"
                                    ariaLabel="View My List Permission"
                                    onClick={openListPermissions}
                                    disabled={!selectedListValue || isEmpty(siteUrl)}
                                />
                            </span>
                        </div>
                    <ListPicker
                        context={context as any}
                        label="List"
                        webAbsoluteUrl={siteUrl}
                        baseTemplate={0}
                        includeHidden={false}
                        multiSelect={false}
                        onSelectionChanged={handleListChange}
                        disabled={isEmpty(siteUrl)}

                    />
                    </div>
                </div>

                <div className={styles.pickerItem}>
                    <div className={styles.pickerCard}>
                        <div className={styles.pickerHeader}>
                            <span className={styles.pickerHeaderText}>View</span>
                        </div>

                        <ComboBox
                            label="View"
                            options={viewOptions}
                            selectedKey={selectedViewId}
                            placeholder={viewsLoading ? 'Loading views...' : 'Choose a view'}
                            allowFreeform={false}
                            autoComplete="on"
                            useComboBoxAsMenuWidth={true}
                            disabled={!selectedListValue || isEmpty(siteUrl) || viewsLoading || viewOptions.length === 0}
                            onChange={(_event, option) => setSelectedViewId(option ? String(option.key) : undefined)}
                        />

                        <Text variant="small" className={styles.pickerNote}>
                            The view must contain the ID column to run the scan.
                        </Text>

                        {selectedViewId && (
                            <Text variant="small" className={styles.pickerNote}>
                                View ID: {selectedViewId}
                            </Text>
                        )}

                        {selectedViewHasIdColumn === true && (
                            <Text variant="small" className={styles.pickerNote}>
                                ✓ ID column detected
                            </Text>
                        )}

                        {selectedViewHasIdColumn === false && (
                            <Text variant="small" className={styles.pickerError}>
                                Selected view does not include the ID column. Please choose a view that contains ID.
                            </Text>
                        )}

                        {viewsError && (
                            <Text variant="small" className={styles.pickerError}>
                                {viewsError}
                            </Text>
                        )}
                    </div>
                </div>
            </div>

            {scanError && (
                <MessageBar messageBarType={MessageBarType.error} className={styles.messageSection}>
                    {scanError}
                </MessageBar>
            )}

            {scanResult && scanResult.warnings.length > 0 && (
                <div className={styles.messageStack}>
                    {scanResult.warnings.map((warning: string, index: number) => (
                        <MessageBar key={index} messageBarType={MessageBarType.warning} className={styles.messageSection}>
                            {warning}
                        </MessageBar>
                    ))}
                </div>
            )}

            <div className={styles.fieldSelectionSurface}>
                <div className={styles.sectionHeader}>
                    <Text variant="large" className={styles.sectionTitle}>Person fields to scan</Text>
                    <Text variant="medium" className={styles.sectionSubtitle}>
                        Select the Person or Group fields you want to audit. Move fields to the right panel to include them.
                    </Text>
                </div>

                {fieldsError && (
                    <MessageBar messageBarType={MessageBarType.error} className={styles.messageSection}>
                        {fieldsError}
                    </MessageBar>
                )}

                {fieldsLoading && (
                    <div className={styles.progressSection}>
                        <ProgressIndicator label="fields" description="Loading available Person fields..." />
                    </div>
                )}

                <div className={styles.dualListLayout}>
                    <div className={styles.fieldListContainer}>
                        <Text variant="mediumPlus" className={styles.dualListTitle}>Available</Text>
                        <div className={styles.fieldListBox}>
                            {availableFields.map((field) => (
                                <button
                                    key={field.internalName}
                                    type="button"
                                    className={`${styles.fieldListItem} ${activeAvailableField === field.internalName ? styles.fieldListItemActive : ''}`}
                                    onClick={() => setActiveAvailableField(field.internalName)}
                                >
                                    {field.title}
                                </button>
                            ))}
                            {availableFields.length === 0 && <Text variant="small" className={styles.emptyStateNote}>All fields selected</Text>}
                        </div>
                    </div>

                    <div className={styles.fieldMoveButtons}>
                        <DefaultButton text=">" onClick={moveToSelected} disabled={!activeAvailableField} />
                        <DefaultButton text="<" onClick={moveToAvailable} disabled={!activeSelectedField} />
                        <DefaultButton text=">>" onClick={moveAllToSelected} disabled={availableFields.length === 0} />
                        <DefaultButton text="<<" onClick={moveAllToAvailable} disabled={selectedFields.length === 0} />
                    </div>

                    <div className={styles.fieldListContainer}>
                        <Text variant="mediumPlus" className={styles.dualListTitle}>To be scanned</Text>
                        <div className={styles.fieldListBox}>
                            {selectedFields.map((field) => (
                                <button
                                    key={field.internalName}
                                    type="button"
                                    className={`${styles.fieldListItem} ${activeSelectedField === field.internalName ? styles.fieldListItemActive : ''}`}
                                    onClick={() => setActiveSelectedField(field.internalName)}
                                >
                                    {field.title}
                                </button>
                            ))}
                            {selectedFields.length === 0 && (
                                <Text variant="small" className={styles.emptyStateNote}>Select at least one field to enable scanning.</Text>
                            )}
                        </div>
                    </div>
                </div>
            </div>

            <div className={styles.scanActionAfterFields}>
                <div className={styles.scanActionPanel}>
                    <PrimaryButton
                        text={scanLoading ? 'Scanning...' : 'Start Audit'}
                        onClick={runScan}
                        disabled={scanLoading || !selectedListValue || isEmpty(siteUrl) || selectedFields.length === 0 || fieldsLoading || selectedViewHasIdColumn === false}
                    />
                    <Text variant="small" className={styles.scanActionHint}>
                        Select at least one field to begin.
                    </Text>
                </div>

                {scanProgress && (
                    <div className={styles.progressSection}>
                        <ProgressIndicator
                            label={scanProgress.stage}
                            description={scanProgress.message}
                            percentComplete={Math.max(0, Math.min(1, scanProgress.percent / 100))}
                        />
                    </div>
                )}
            </div>

            {scanResult && (
                <div className={styles.resultsSurface}>
                    <Pivot>
                        <PivotItem headerText="Highlights in Audit Report">
                            
                            <Text variant="medium" className={styles.sectionSubtitle}>
                                {scanResult.list.title} · {scanResult.summary.totalItems} items · {scanResult.summary.totalFields} fields audited
                            </Text>
                            <br />

                            {useAiHighlights && isConnectionValidated && (
                                <>
                                    {aiHighlightLoading && (
                                        <div className={styles.progressSection}>
                                            <ProgressIndicator label="AI highlights" description="Generating highlights from user details..." />
                                        </div>
                                    )}

                                    {!aiHighlightLoading && aiHighlightError && (
                                        <MessageBar messageBarType={MessageBarType.warning} className={styles.messageSection}>
                                            {aiHighlightError}
                                        </MessageBar>
                                    )}

                                    {!aiHighlightLoading && !aiHighlightError && !!aiHighlightSummary && (
                                        <div className={styles.pickerCard}>
                                            <div style={{ display: 'inline-flex', alignItems: 'center', gap: 8 }}>
                                                <Icon iconName="Lightbulb" />
                                                <Text variant="mediumPlus" className={styles.sectionTitle}>AI Highlights</Text>
                                            </div>
                                            <HtmlRenderer html={aiHighlightSummary} />
                                        </div>
                                    )}

                                    <br />
                                </>
                            )}


                            <ScanSummaryCards summary={scanResult.summary} />
                        </PivotItem>

                        <PivotItem headerText="User Details" itemIcon="Table">
                            <Text variant="medium" className={styles.sectionSubtitle}>
                                Full end-to-end output: extracted from SharePoint, deduplicated, then categorized with Microsoft Graph validation.
                            </Text>

                            <ScanResultsTable
                                users={scanResult.users}
                                context={context}
                                siteUrl={scanResult.siteUrl}
                                listServerRelativeUrl={scanResult.list.serverRelativeUrl}
                                listTitle={scanResult.list.title}
                                selectedViewId={selectedViewId}
                            />
                        </PivotItem>

                        <PivotItem headerText="Charts" itemIcon="BarChart4">
                            <VisualizationsTab
                                summary={scanResult.summary}
                                users={scanResult.users}
                            />
                        </PivotItem>
                    </Pivot>
                </div>
            )}

            <PermissionModal
                isOpen={isSiteModalOpen}
                title="View My Site Permission"
                scope="site"
                loading={sitePermissionsLoading}
                error={sitePermissionsError}
                permissions={sitePermissions}
                onDismiss={() => setIsSiteModalOpen(false)}
            />

            <PermissionModal
                isOpen={isListModalOpen}
                title="View My List Permission"
                scope="list"
                loading={listPermissionsLoading}
                error={listPermissionsError}
                permissions={listPermissions}
                onDismiss={() => setIsListModalOpen(false)}
            />

            <Modal
                isOpen={isSiteMetadataModalOpen}
                onDismiss={() => setIsSiteMetadataModalOpen(false)}
                isBlocking={false}
                containerClassName={styles.permissionModalContainer}
            >
                <div className={styles.permissionModalHeader}>
                    <h3>Site Metadata</h3>
                </div>
                <div className={styles.permissionModalBody}>
                    {siteMetricsLoading ? (
                        <Text variant="small">Loading metadata...</Text>
                    ) : siteMetrics ? (
                        <>
                            {siteStorageGauge && (
                                <div className={styles.storageGaugeSection}>
                                    <GaugeChart
                                        width={280}
                                        height={180}
                                        segments={siteStorageGauge.segments}
                                        chartValue={siteStorageGauge.chartValue}
                                        chartTitle="Site storage composition"
                                        sublabel="current"
                                        chartValueFormat={GaugeValueFormat.Fraction}
                                        variant={GaugeChartVariant.SingleSegment}
                                    />
                                    <Text variant="small" className={styles.storageGaugeDescription}>
                                        Current = latest file content size. Version = storage used by older versions.
                                    </Text>
                                </div>
                            )}

                            <div className={styles.metadataGrid}>
                                <div className={styles.metadataRow}>
                                    <MetaLabel label="Selected site" tooltip="The absolute URL of the SharePoint site currently selected in the picker." />
                                    <Text className={styles.metadataValue}>{siteUrl || 'None'}</Text>
                                </div>
                                <div className={styles.metadataRow}>
                                    <MetaLabel label="Total files" tooltip="Total number of files stored in this site, including files in all document libraries and lists." />
                                    <Text className={styles.metadataValue}>{String(siteMetrics.totalFileCount ?? 'n/a')}</Text>
                                </div>
                                <div className={styles.metadataRow}>
                                    <MetaLabel label="Total size" tooltip="Combined storage of all files including every saved version. This is the full storage footprint of the site." />
                                    <Text className={styles.metadataValue}>{siteMetrics.totalSizeMB !== undefined ? `${siteMetrics.totalSizeMB} MB (${siteMetrics.totalSizeGB} GB)` : 'n/a'}</Text>
                                </div>
                                <div className={styles.metadataRow}>
                                    <MetaLabel label="File content size" tooltip="Storage used by only the latest/current version of all files. Version history is excluded. Often 0 for plain lists without attachments." />
                                    <Text className={styles.metadataValue}>{siteMetrics.streamSizeMB !== undefined ? `${siteMetrics.streamSizeMB} MB` : 'n/a'}</Text>
                                </div>
                                <div className={styles.metadataRow}>
                                    <MetaLabel label="Version size" tooltip="Storage consumed by older saved versions only (Total size minus File content size). Reducing version history trims this value." />
                                    <Text className={styles.metadataValue}>{siteMetrics.versionSizeMB !== undefined ? `${siteMetrics.versionSizeMB} MB` : 'n/a'}</Text>
                                </div>
                                <div className={styles.metadataRow}>
                                    <MetaLabel label="Storage last modified" tooltip="The last date and time any file in the site's root folder was modified, as reported by SharePoint StorageMetrics." />
                                    <Text className={styles.metadataValue}>{formatDateTime(siteMetrics.storageLastModified)}</Text>
                                </div>
                            </div>
                        </>
                    ) : (
                        <Text variant="small">Metadata unavailable for this site.</Text>
                    )}
                </div>
            </Modal>

            <Modal
                isOpen={isListMetadataModalOpen}
                onDismiss={() => setIsListMetadataModalOpen(false)}
                isBlocking={false}
                containerClassName={styles.permissionModalContainer}
            >
                <div className={styles.permissionModalHeader}>
                    <h3>List Metadata</h3>
                </div>
                <div className={styles.permissionModalBody}>
                    {listMetricsLoading ? (
                        <Text variant="small">Loading metadata...</Text>
                    ) : listMetrics ? (
                        <>
                            {listStorageGauge && (
                                <div className={styles.storageGaugeSection}>
                                    <GaugeChart
                                        width={280}
                                        height={180}
                                        segments={listStorageGauge.segments}
                                        chartValue={listStorageGauge.chartValue}
                                        chartTitle="List storage composition"
                                        sublabel="current"
                                        chartValueFormat={GaugeValueFormat.Fraction}
                                        variant={GaugeChartVariant.SingleSegment}
                                    />
                                    <Text variant="small" className={styles.storageGaugeDescription}>
                                        Current = latest file content size. Version = storage used by older versions.
                                    </Text>
                                </div>
                            )}

                            <div className={styles.metadataGrid}>
                                <div className={styles.metadataRow}>
                                    <MetaLabel label="List title" tooltip="The display name of the list as it appears in SharePoint." />
                                    <Text className={styles.metadataValue}>{listMetrics.listTitle || '-'}</Text>
                                </div>
                                <div className={styles.metadataRow}>
                                    <MetaLabel label="List id" tooltip="The unique GUID that identifies this list in SharePoint. Useful for direct API calls." />
                                    <Text className={styles.metadataValue}>{listMetrics.listId || '-'}</Text>
                                </div>
                                <div className={styles.metadataRow}>
                                    <MetaLabel label="Item count" tooltip="Total number of items (rows) currently in this list, as reported by SharePoint." />
                                    <Text className={styles.metadataValue}>{String(listMetrics.itemCount)}</Text>
                                </div>
                                <div className={styles.metadataRow}>
                                    <MetaLabel label="Total files" tooltip="Number of files/attachments stored in this list. For plain lists without attachments this will typically be 0." />
                                    <Text className={styles.metadataValue}>{String(listMetrics.totalFileCount ?? 'n/a')}</Text>
                                </div>
                                <div className={styles.metadataRow}>
                                    <MetaLabel label="Total size" tooltip="Combined storage of all files in this list including every saved version. This is the full storage footprint of the list." />
                                    <Text className={styles.metadataValue}>{listMetrics.totalSizeMB !== undefined ? `${listMetrics.totalSizeMB} MB` : 'n/a'}</Text>
                                </div>
                                <div className={styles.metadataRow}>
                                    <MetaLabel label="File content size" tooltip="Storage used by only the latest/current version of all files in this list. Version history is excluded. Often 0 for plain lists without attachments." />
                                    <Text className={styles.metadataValue}>{listMetrics.streamSizeMB !== undefined ? `${listMetrics.streamSizeMB} MB` : 'n/a'}</Text>
                                </div>
                                <div className={styles.metadataRow}>
                                    <MetaLabel label="Version size" tooltip="Space used by older saved versions only (Total size minus File content size). Reducing version history trims this value." />
                                    <Text className={styles.metadataValue}>{listMetrics.versionSizeMB !== undefined ? `${listMetrics.versionSizeMB} MB` : 'n/a'}</Text>
                                </div>
                                <div className={styles.metadataRow}>
                                    <MetaLabel label="Storage last modified" tooltip="The last date and time any file within this list was modified, as reported by SharePoint StorageMetrics." />
                                    <Text className={styles.metadataValue}>{formatDateTime(listMetrics.storageLastModified)}</Text>
                                </div>
                            </div>
                        </>
                    ) : (
                        <Text variant="small">Metadata unavailable for this list.</Text>
                    )}
                </div>
            </Modal>
        </div>
    );
};

export default Root;
