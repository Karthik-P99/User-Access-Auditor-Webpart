export type UserScanStatus = 'Active' | 'Disabled' | 'Deleted' | 'NotFound' | 'Inactive' | 'Unknown';

export interface IListIdentity {
  id: string;
  title: string;
  serverRelativeUrl?: string;
}

export interface IPersonFieldInfo {
  internalName: string;
  title: string;
  typeAsString: string;
  allowMultipleValues: boolean;
  selectionMode?: number;
}

export interface IUserOccurrence {
  itemId: number;
  itemTitle: string;
  fieldInternalName: string;
  fieldTitle: string;
}

export interface IExtractedUser {
  key: string;
  displayName: string;
  email?: string;
  loginName?: string;
  sharePointUserId?: number;
  principalType?: number;
  fieldTitles: string[];
  occurrences: IUserOccurrence[];
  itemCount: number;
}

export interface IUserValidationResult {
  status: UserScanStatus;
  displayName: string;
  email?: string;
  managerEmail?: string;
  managerName?: string;
  userPrincipalName?: string;
  department?: string;
  jobTitle?: string;
  accountEnabled?: boolean;
  lastSignInDateTime?: string;
  lastNonInteractiveSignInDateTime?: string;
  lastSuccessfulSignInDateTime?: string;
  validationMessage?: string;
}

export interface IScannedUserRecord extends IExtractedUser, IUserValidationResult {
}

export interface IScanSummary {
  totalItems: number;
  totalFields: number;
  totalReferences: number;
  uniqueUsers: number;
  affectedItems: number;
  active: number;
  disabled: number;
  deleted: number;
  notFound: number;
  inactive: number;
  unknown: number;
}

export interface IScanProgress {
  stage: string;
  message: string;
  percent: number;
}

export interface ISharePointScanResult {
  list: IListIdentity;
  fields: IPersonFieldInfo[];
  users: IExtractedUser[];
  totalItems: number;
  totalReferences: number;
  warnings: string[];
}

export interface IOrphanedUserScanResult {
  siteUrl: string;
  list: IListIdentity;
  fields: IPersonFieldInfo[];
  users: IScannedUserRecord[];
  summary: IScanSummary;
  warnings: string[];
}
