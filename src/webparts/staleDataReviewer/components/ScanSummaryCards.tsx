import * as React from 'react';
import { Icon } from '@fluentui/react';
import { IScanSummary } from '../models/ScanModels';
import styles from './StaleDataReviewer.module.scss';

export interface IScanSummaryCardsProps {
  summary: IScanSummary;
}

const cardItems = [
  { key: 'uniqueUsers', label: 'Unique users', info: 'Distinct individual users extracted from selected Person fields after deduplication.' },
  { key: 'affectedItems', label: 'Affected items', info: 'Distinct list items linked to non-active users (Disabled, Deleted, Not found, or Inactive).' },
  { key: 'active', label: 'Active', info: 'User exists in Microsoft Graph and account is enabled; recent sign-in does not indicate inactivity.' },
  { key: 'disabled', label: 'Disabled', info: 'User exists but accountEnabled is false in Microsoft Graph.' },
  { key: 'deleted', label: 'Deleted', info: 'User is no longer in active directory and appears in deleted directory items.' },
  { key: 'notFound', label: 'Not found', info: 'User cannot be resolved from Graph and is not found in deleted items lookup.' },
  { key: 'inactive', label: 'Inactive', info: 'User account is enabled, but last sign-in activity is 60+ days old (per project rule).' }
];

const ScanSummaryCards: React.FC<IScanSummaryCardsProps> = ({ summary }) => {
  return (
    <div className={styles.summaryCardsGrid}>
      {cardItems.map((item) => (
        <div key={item.key} className={styles.summaryCard}>
          <div className={styles.summaryCardValue}>{(summary as any)[item.key]}</div>
          <div className={styles.summaryCardLabel}>{item.label}</div>
          <div className={styles.summaryCardInfo}>
            <Icon iconName="Info" className={styles.summaryInfoIcon} title={item.info} ariaLabel={item.info} />
            <span className={styles.summaryInfoText}>{item.info}</span>
          </div>
        </div>
      ))}
    </div>
  );
};

export default ScanSummaryCards;
