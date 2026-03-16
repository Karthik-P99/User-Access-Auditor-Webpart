import * as React from 'react';
import { DefaultButton, Stack, Text, ThemeProvider } from '@fluentui/react';
import {
  DonutChart,
  IChartProps,
  IChartDataPoint,
  VerticalBarChart,
  IVerticalBarChartDataPoint,
  StackedBarChart,
} from '@fluentui/react-charting';
import { IScannedUserRecord, IScanSummary } from '../models/ScanModels';

export interface IVisualizationsTabProps {
  summary: IScanSummary;
  users: IScannedUserRecord[];
}

// ── Status colour palette ────────────────────────────────────────────────────
const STATUS_COLORS: Record<string, string> = {
  Active:   '#107C10',
  Inactive: '#C19C00',
  Disabled: '#A4262C',
  Deleted:  '#D83B01',
  NotFound: '#605E5C',
  Unknown:  '#8764B8',
};

// Cycling palette for bar charts
const BAR_COLORS = [
  '#0078D4', '#107C10', '#C19C00', '#D83B01',
  '#A4262C', '#605E5C', '#8764B8', '#00B7C3',
];

const STATUS_ORDER = ['Active', 'Inactive', 'Disabled', 'Deleted', 'NotFound', 'Unknown'];

// ── Section wrapper ───────────────────────────────────────────────────────────
const ChartSection: React.FC<{ title: string; subtitle?: string }> = ({ title, subtitle, children }) => (
  <Stack
    tokens={{ childrenGap: 8 }}
    styles={{
      root: {
        background: '#faf9f8',
        border: '1px solid #edebe9',
        borderRadius: 8,
        padding: '16px 20px',
        minWidth: 0,
      },
    }}
  >
    <Text variant="mediumPlus" styles={{ root: { fontWeight: 600 } }}>{title}</Text>
    {subtitle && <Text variant="small" styles={{ root: { color: '#605e5c' } }}>{subtitle}</Text>}
    {children}
  </Stack>
);

// ── Main component ────────────────────────────────────────────────────────────
const VisualizationsTab: React.FC<IVisualizationsTabProps> = ({ summary, users }) => {
  const [selectedStatus, setSelectedStatus] = React.useState<string | null>(null);
  const toggleStatusFilter = React.useCallback((statusLabel: string) => {
    setSelectedStatus((prev) => (prev === statusLabel ? null : statusLabel));
  }, []);

  // ── 1. Donut — User status breakdown ───────────────────────────────────────
  const statusEntries: { label: string; value: number }[] = [
    { label: 'Active',   value: summary.active   },
    { label: 'Inactive', value: summary.inactive  },
    { label: 'Disabled', value: summary.disabled  },
    { label: 'Deleted',  value: summary.deleted   },
    { label: 'NotFound', value: summary.notFound  },
    { label: 'Unknown',  value: summary.unknown   },
  ].filter(e => e.value > 0);

  React.useEffect(() => {
    if (selectedStatus && !statusEntries.some((entry) => entry.label === selectedStatus)) {
      setSelectedStatus(null);
    }
  }, [selectedStatus, statusEntries]);

  const filteredUsers = React.useMemo(() => {
    if (!selectedStatus) {
      return users;
    }

    return users.filter((user) => (user.status || 'Unknown') === selectedStatus);
  }, [selectedStatus, users]);

  const donutData: IChartProps = {
    chartTitle: 'User Status',
    chartData: statusEntries.map(e => ({
      legend: e.label,
      data: e.value,
      color: selectedStatus && selectedStatus !== e.label
        ? '#d2d0ce'
        : (STATUS_COLORS[e.label] ?? '#0078D4'),
      onClick: () => toggleStatusFilter(e.label),
      onLegendClick: () => toggleStatusFilter(e.label),
    } as IChartDataPoint)),
  };

  // ── 2. Vertical bar — Affected items per user (top 15 by item count) ───────
  const topUsers = [...filteredUsers]
    .sort((a, b) => b.itemCount - a.itemCount)
    .slice(0, 15);

  const barData: IVerticalBarChartDataPoint[] = topUsers.map((u, i) => ({
    x: u.displayName || u.email || u.key,
    y: u.itemCount,
    color: BAR_COLORS[i % BAR_COLORS.length],
    legend: u.displayName || u.email || u.key,
  }));

  // ── 3. Horizontal bar — Occurrences per field ───────────────────────────────
  // ── 3. Stacked bar — Per-field × per-status breakdown ──────────────────────
  // fieldStatusMap[fieldTitle][status] = count of occurrences with that user's status
  const fieldStatusMap: Record<string, Record<string, number>> = {};
  filteredUsers.forEach(user => {
    const statusLabel: string = user.status || 'Unknown';
    user.occurrences.forEach(occ => {
      const fieldKey = occ.fieldTitle || occ.fieldInternalName;
      if (!fieldStatusMap[fieldKey]) fieldStatusMap[fieldKey] = {};
      fieldStatusMap[fieldKey][statusLabel] = (fieldStatusMap[fieldKey][statusLabel] || 0) + 1;
    });
  });

  interface IFieldBreakdown { field: string; total: number; breakdown: Record<string, number>; }

  const fieldStackedEntries: IFieldBreakdown[] = Object.keys(fieldStatusMap)
    .map((field: string): IFieldBreakdown => {
      const bd = fieldStatusMap[field];
      const total = Object.keys(bd).reduce((sum: number, s: string) => sum + bd[s], 0);
      return { field, total, breakdown: bd };
    })
    .sort((a: IFieldBreakdown, b: IFieldBreakdown) => b.total - a.total);

  const stackedChartRows: IChartProps[] = fieldStackedEntries.map((row: IFieldBreakdown) => ({
    chartTitle: '',
    chartData: STATUS_ORDER
      .filter((s: string) => (row.breakdown[s] || 0) > 0)
      .map((s: string) => ({
        legend: s,
        data: row.breakdown[s],
        color: STATUS_COLORS[s] ?? '#0078D4',
        xAxisCalloutData: `${Math.round((row.breakdown[s] / row.total) * 100)}%`,
        callOutAccessibilityData: { ariaLabel: `${s}: ${row.breakdown[s]}` },
      } as IChartDataPoint)),
  }));

  // Status labels present in at least one field row
  const activeLegendStatuses: string[] = STATUS_ORDER.filter((s: string) =>
    fieldStackedEntries.some((r: IFieldBreakdown) => (r.breakdown[s] || 0) > 0)
  );

  return (
    <ThemeProvider>
      <Stack tokens={{ childrenGap: 20 }} styles={{ root: { padding: '16px 0' } }}>

        {/* Row 1: Donut — full width */}
        <ChartSection
          title="User status distribution"
          subtitle={selectedStatus
            ? `Filtered by: ${selectedStatus}`
            : `${summary.uniqueUsers} unique user${summary.uniqueUsers !== 1 ? 's' : ''} identified`}
        >
          <Stack tokens={{ childrenGap: 12 }} horizontalAlign="center" styles={{ root: { width: '100%' } }}>
            {selectedStatus && (
              <DefaultButton
                text="Clear selection"
                iconProps={{ iconName: 'ClearFilter' }}
                onClick={() => setSelectedStatus(null)}
              />
            )}
            <DonutChart
              data={donutData}
              innerRadius={70}
              legendProps={{ allowFocusOnLegends: true }}
              hideLegend={true}
              hideLabels={false}
              showLabelsInPercent={true}
              width={560}
              height={340}
            />
            <div style={{ height: 16 }} />
            <Stack
              horizontal
              wrap
              horizontalAlign="center"
              tokens={{ childrenGap: 8 }}
              styles={{ root: { maxWidth: 560, justifyContent: 'center' } }}
            >
              {statusEntries.map((entry) => {
                const isSelected = selectedStatus === entry.label;
                return (
                  <Stack
                    key={entry.label}
                    horizontal
                    verticalAlign="center"
                    tokens={{ childrenGap: 6 }}
                    role="button"
                    tabIndex={0}
                    onClick={() => toggleStatusFilter(entry.label)}
                    onKeyDown={(ev) => {
                      if (ev.key === 'Enter' || ev.key === ' ') {
                        ev.preventDefault();
                        toggleStatusFilter(entry.label);
                      }
                    }}
                    styles={{
                      root: {
                        cursor: 'pointer',
                        padding: '4px 8px',
                        minHeight: 28,
                        borderRadius: 4,
                        border: isSelected ? '1px solid #605e5c' : '1px solid #edebe9',
                        background: isSelected ? '#f3f2f1' : 'transparent',
                        display: 'flex',
                        alignItems: 'center',
                      },
                    }}
                  >
                    <div style={{
                      width: 10,
                      height: 10,
                      borderRadius: 2,
                      background: STATUS_COLORS[entry.label] ?? '#0078D4',
                      flexShrink: 0,
                    }} />
                    <Text variant="small">{entry.label}</Text>
                    <Text variant="small" styles={{ root: { color: '#605e5c' } }}>{entry.value}</Text>
                  </Stack>
                );
              })}
            </Stack>
          </Stack>
        </ChartSection>

        {/* Row 2: Vertical Bar — full width */}
        <ChartSection
          title="Affected items per user"
          subtitle={selectedStatus
            ? `${filteredUsers.length} user${filteredUsers.length !== 1 ? 's' : ''} in ${selectedStatus}`
            : (topUsers.length < users.length
              ? `Top ${topUsers.length} of ${users.length} users by item count`
              : `${users.length} user${users.length !== 1 ? 's' : ''}`)}
        >
          {barData.length > 0 ? (
            <VerticalBarChart
              data={barData}
              width={560}
              height={260}
              barWidth={32}
              yAxisTickCount={5}
              showXAxisLablesTooltip={true}
              hideLegend={true}
            />
          ) : (
            <Text variant="small" styles={{ root: { color: '#605e5c' } }}>
              No users match the selected status.
            </Text>
          )}
        </ChartSection>

        {/* Row 3: Horizontal bar — full width */}
        {/* Row 3: Stacked bar — full width */}
        {stackedChartRows.length > 0 && (
          <ChartSection
            title="Status references per field"
            subtitle={selectedStatus
              ? `Occurrences for ${selectedStatus} users across person fields`
              : 'Number of user occurrences recorded against each person field'}
          >
            {/* Shared legend */}
            <Stack horizontal wrap tokens={{ childrenGap: 16 }} styles={{ root: { marginBottom: 12 } }}>
              {activeLegendStatuses.map((s: string) => (
                <Stack key={s} horizontal verticalAlign="center" tokens={{ childrenGap: 6 }}>
                  <div style={{
                    width: 12, height: 12, borderRadius: 2,
                    background: STATUS_COLORS[s] ?? '#0078D4', flexShrink: 0
                  }} />
                  <Text variant="small">{s}</Text>
                </Stack>
              ))}
            </Stack>

            {/* One stacked bar row per field */}
            <Stack tokens={{ childrenGap: 10 }}>
              {stackedChartRows.map((row: IChartProps, idx: number) => (
                <Stack key={idx} tokens={{ childrenGap: 4 }}>
                  <Stack horizontal horizontalAlign="space-between">
                    <Text variant="small" styles={{ root: { fontWeight: 600 } }}>
                      {fieldStackedEntries[idx].field}
                    </Text>
                    <Text variant="small" styles={{ root: { color: '#605e5c' } }}>
                      {fieldStackedEntries[idx].total}
                    </Text>
                  </Stack>
                  <StackedBarChart
                    data={row}
                    barHeight={18}
                    hideNumberDisplay={false}
                    ignoreFixStyle={true}
                    hideLegend={true}
                    onRenderCalloutPerDataPoint={(dp: IChartDataPoint | undefined) => dp ? (
                      <Stack styles={{ root: { padding: '4px 8px' } }}>
                        <Text variant="small" styles={{ root: { fontWeight: 600 } }}>{dp.legend}</Text>
                        <Text variant="small">Count: {dp.data}</Text>
                        <Text variant="small">Share: {dp.xAxisCalloutData}</Text>
                      </Stack>
                    ) : null}
                  />
                </Stack>
              ))}
            </Stack>
          </ChartSection>
        )}

      </Stack>
    </ThemeProvider>
  );
};

export default VisualizationsTab;
