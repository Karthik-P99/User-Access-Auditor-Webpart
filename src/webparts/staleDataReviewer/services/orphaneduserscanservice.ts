import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IExtractedUser, IOrphanedUserScanResult, IScanProgress, IScannedUserRecord, IUserValidationResult, UserScanStatus } from '../models/ScanModels';
import GraphService, { IUserWithSignInBatchResult } from './graphservice';
import { scanListForUsers } from './listscanservice';

function normalizeIdentifier(user: IExtractedUser): string | undefined {
  if (user.email) {
    return user.email;
  }

  if (user.loginName) {
    const parts = user.loginName.split('|');
    return parts[parts.length - 1] || user.loginName;
  }

  return undefined;
}

function isInactive(lastSignInDateTime?: string, thresholdDays?: number): boolean {
  if (!lastSignInDateTime) {
    return true;
  }

  const threshold = typeof thresholdDays === 'number' ? thresholdDays : 60;
  const lastSignIn = new Date(lastSignInDateTime).getTime();
  if (isNaN(lastSignIn)) {
    return true;
  }
  const now = new Date().getTime();
  const days = Math.floor((now - lastSignIn) / (1000 * 60 * 60 * 24));
  return days >= threshold;
}

function pushUniqueWarning(warnings: string[], warning: string): void {
  if (warnings.indexOf(warning) === -1) {
    warnings.push(warning);
  }
}

function isAuditLogUnavailableStatus(statusCode?: number): boolean {
  return statusCode === 204 || statusCode === 401 || statusCode === 403;
}

function getAuditLogUnavailableMessage(statusCode?: number): string {
  if (statusCode === 401 || statusCode === 403) {
    return 'Sign-in activity is unavailable because AuditLog.Read.All is not granted. This enabled user is treated as Active.';
  }

  if (statusCode === 204) {
    return 'Sign-in activity returned no payload for this user. This enabled user is treated as Active.';
  }

  return 'Sign-in activity is unavailable for this user. This enabled user is treated as Active.';
}

async function validateUser(graphService: GraphService, user: IExtractedUser): Promise<IUserValidationResult> {
  const identifier = normalizeIdentifier(user);
  if (!identifier) {
    return {
      status: 'Unknown',
      displayName: user.displayName,
      email: user.email,
      validationMessage: 'No email or login name was available for Graph validation.'
    };
  }

  try {
    const graphUser = await graphService.getUserByIdentifier(identifier);
    let lastSignInDateTime: string | undefined;
    let lastNonInteractiveSignInDateTime: string | undefined;
    let lastSuccessfulSignInDateTime: string | undefined;
    let auditLogUnavailable = false;
    let auditLogStatusCode: number | undefined;

    try {
      const signInResult = await graphService.getSignInActivity(String(graphUser.id || identifier));
      const signInActivity = signInResult && signInResult.signInActivity ? signInResult.signInActivity : undefined;
      lastSignInDateTime = signInActivity ? signInActivity.lastSignInDateTime : undefined;
      lastNonInteractiveSignInDateTime = signInActivity ? signInActivity.lastNonInteractiveSignInDateTime : undefined;
      lastSuccessfulSignInDateTime = signInActivity ? signInActivity.lastSuccessfulSignInDateTime : undefined;
    } catch (signInError: any) {
      const signInStatusCode = Number(signInError && (signInError.statusCode || signInError.status));
      auditLogUnavailable = isAuditLogUnavailableStatus(signInStatusCode);
      auditLogStatusCode = isNaN(signInStatusCode) ? undefined : signInStatusCode;
      lastSignInDateTime = undefined;
      lastNonInteractiveSignInDateTime = undefined;
      lastSuccessfulSignInDateTime = undefined;
    }

    const accountEnabled = graphUser.accountEnabled !== false;
    const inactivityAnchor = lastSignInDateTime;
    const status: UserScanStatus = !accountEnabled
      ? 'Disabled'
      : auditLogUnavailable
        ? 'Active'
        : isInactive(inactivityAnchor)
        ? 'Inactive'
        : 'Active';

    const validationMessage = auditLogUnavailable
      ? getAuditLogUnavailableMessage(auditLogStatusCode)
      : status === 'Inactive'
        ? (lastSignInDateTime
          ? 'No interactive sign-in activity found in the last 60 days.'
          : 'No interactive sign-in activity found for this user.')
        : undefined;

    return {
      status,
      displayName: graphUser.displayName || user.displayName,
      email: graphUser.mail || user.email,
      userPrincipalName: graphUser.userPrincipalName,
      jobTitle: graphUser.jobTitle,
      accountEnabled,
      lastSignInDateTime,
      lastNonInteractiveSignInDateTime,
      lastSuccessfulSignInDateTime,
      validationMessage
    };
  } catch (error: any) {
    const message = error && error.message ? String(error.message) : String(error);
    const statusCode = Number(error && (error.statusCode || error.status));

    if (statusCode === 404 || message.toLowerCase().indexOf('resource could not be discovered') !== -1) {
      try {
        const deletedUsers = await graphService.getDeletedUsers();
        const deletedMatch = (deletedUsers.value || []).some((deletedUser: any) => {
          const loweredIdentifier = identifier.toLowerCase();
          return String(deletedUser.mail || '').toLowerCase() === loweredIdentifier ||
            String(deletedUser.userPrincipalName || '').toLowerCase() === loweredIdentifier;
        });

        return {
          status: deletedMatch ? 'Deleted' : 'NotFound',
          displayName: user.displayName,
          email: user.email,
          validationMessage: deletedMatch ? 'User was found in deleted directory items.' : 'User was not found in Microsoft Graph.'
        };
      } catch {
        return {
          status: 'NotFound',
          displayName: user.displayName,
          email: user.email,
          validationMessage: 'User was not found in Microsoft Graph.'
        };
      }
    }

    return {
      status: 'Unknown',
      displayName: user.displayName,
      email: user.email,
      validationMessage: message
    };
  }
}

function toValidationFromBatch(
  user: IExtractedUser,
  identifier: string,
  batchResult: IUserWithSignInBatchResult | undefined,
  deletedLookup: Record<string, boolean>
): IUserValidationResult {
  if (!batchResult) {
    return {
      status: 'Unknown',
      displayName: user.displayName,
      email: user.email,
      validationMessage: 'No Graph batch result was returned for this user.'
    };
  }

  if (batchResult.userStatus !== 200 || !batchResult.user) {
    if (batchResult.userStatus === 404) {
      const key = String(identifier || '').toLowerCase();
      const isDeleted = !!deletedLookup[key];
      return {
        status: isDeleted ? 'Deleted' : 'NotFound',
        displayName: user.displayName,
        email: user.email,
        validationMessage: isDeleted ? 'User was found in deleted directory items.' : 'User was not found in Microsoft Graph.'
      };
    }

    return {
      status: 'Unknown',
      displayName: user.displayName,
      email: user.email,
      validationMessage: 'Graph user lookup failed with status ' + batchResult.userStatus
    };
  }

  const graphUser = batchResult.user;
  const signInActivity = batchResult.signInActivity;
  const lastSignInDateTime = signInActivity ? signInActivity.lastSignInDateTime : undefined;
  const lastNonInteractiveSignInDateTime = signInActivity ? signInActivity.lastNonInteractiveSignInDateTime : undefined;
  const lastSuccessfulSignInDateTime = signInActivity ? signInActivity.lastSuccessfulSignInDateTime : undefined;
  const auditLogUnavailable = isAuditLogUnavailableStatus(batchResult.signInStatus);

  const accountEnabled = graphUser.accountEnabled !== false;
  const status: UserScanStatus = !accountEnabled
    ? 'Disabled'
    : auditLogUnavailable
      ? 'Active'
      : isInactive(lastSignInDateTime)
      ? 'Inactive'
      : 'Active';

  const validationMessage = auditLogUnavailable
    ? getAuditLogUnavailableMessage(batchResult.signInStatus)
    : status === 'Inactive'
      ? (lastSignInDateTime
        ? 'No interactive sign-in activity found in the last 60 days.'
        : 'No interactive sign-in activity found for this user.')
      : undefined;

  return {
    status,
    displayName: graphUser.displayName || user.displayName,
    email: graphUser.mail || user.email,
    managerEmail: batchResult.managerEmail,
    managerName: batchResult.managerName,
    userPrincipalName: graphUser.userPrincipalName,
    jobTitle: graphUser.jobTitle,
    accountEnabled,
    lastSignInDateTime,
    lastNonInteractiveSignInDateTime,
    lastSuccessfulSignInDateTime,
    validationMessage
  };
}

function buildSummary(users: IScannedUserRecord[], fieldsCount: number, totalItems: number, totalReferences: number) {
  const summary = {
    totalItems,
    totalFields: fieldsCount,
    totalReferences,
    uniqueUsers: users.length,
    affectedItems: 0,
    active: 0,
    disabled: 0,
    deleted: 0,
    notFound: 0,
    inactive: 0,
    unknown: 0
  };

  const impactedItemMap: { [key: string]: boolean } = {};

  users.forEach((user: IScannedUserRecord) => {
    if (user.status === 'Active') summary.active += 1;
    else if (user.status === 'Disabled') summary.disabled += 1;
    else if (user.status === 'Deleted') summary.deleted += 1;
    else if (user.status === 'NotFound') summary.notFound += 1;
    else if (user.status === 'Inactive') summary.inactive += 1;
    else summary.unknown += 1;

    if (user.status !== 'Active') {
      user.occurrences.forEach((occurrence) => {
        impactedItemMap[String(occurrence.itemId)] = true;
      });
    }
  });

  summary.affectedItems = Object.keys(impactedItemMap).length;
  return summary;
}

export async function runOrphanedUserScan(
  context: WebPartContext,
  listRef: string,
  selectedFieldInternalNames?: string[],
  webAbsoluteUrl?: string,
  onProgress?: (progress: IScanProgress) => void
): Promise<IOrphanedUserScanResult> {
  if (onProgress) {
    onProgress({ stage: 'scan', message: 'Reading list schema and items...', percent: 10 });
  }

  const sharePointResult = await scanListForUsers(listRef, webAbsoluteUrl, selectedFieldInternalNames);

  if (onProgress) {
    onProgress({ stage: 'scan', message: 'Validating users in Microsoft Graph...', percent: 35 });
  }

  const graphService = GraphService.getInstance(context);
  const validatedUsers: IScannedUserRecord[] = [];
  const warnings = sharePointResult.warnings.slice();

  const usersWithIdentifier = sharePointResult.users
    .map((user) => ({ user, identifier: normalizeIdentifier(user) }))
    .filter((entry) => !!entry.identifier) as Array<{ user: IExtractedUser; identifier: string }>;

  const uniqueIdentifiers: string[] = [];
  const uniqueIdentifierMap: Record<string, boolean> = {};
  usersWithIdentifier.forEach((entry) => {
    const key = entry.identifier.toLowerCase();
    if (!uniqueIdentifierMap[key]) {
      uniqueIdentifierMap[key] = true;
      uniqueIdentifiers.push(entry.identifier);
    }
  });

  const batchMap = uniqueIdentifiers.length > 0
    ? await graphService.getUserWithSignInBatch(uniqueIdentifiers)
    : {};

  const graphBatchResults = Object.keys(batchMap).map((key) => batchMap[key]);

  if (graphBatchResults.some((item) => item && (item.userStatus === 401 || item.userStatus === 403))) {
    pushUniqueWarning(
      warnings,
      'Microsoft Graph user profile access is unavailable. Approve User.Read.All to validate users correctly.'
    );
  }

  if (graphBatchResults.some((item) => item && (item.managerStatus === 401 || item.managerStatus === 403))) {
    pushUniqueWarning(
      warnings,
      'Manager details are unavailable. Approve Directory.Read.All to populate Manager Name and Manager Email.'
    );
  }

  let deletedLookup: Record<string, boolean> = {};
  const hasNotFoundUsers = Object.keys(batchMap).some((key) => {
    const item = batchMap[key];
    return item && item.userStatus === 404;
  });

  if (hasNotFoundUsers) {
    try {
      const deletedUsers = await graphService.getDeletedUsers();
      (deletedUsers.value || []).forEach((deletedUser: any) => {
        const mail = String(deletedUser.mail || '').toLowerCase();
        const upn = String(deletedUser.userPrincipalName || '').toLowerCase();
        if (mail) deletedLookup[mail] = true;
        if (upn) deletedLookup[upn] = true;
      });
    } catch {
      deletedLookup = {};
    }
  }

  for (let index = 0; index < sharePointResult.users.length; index += 1) {
    const user = sharePointResult.users[index];
    const identifier = normalizeIdentifier(user);
    const validation = !identifier
      ? {
        status: 'Unknown' as UserScanStatus,
        displayName: user.displayName,
        email: user.email,
        validationMessage: 'No email or login name was available for Graph validation.'
      }
      : toValidationFromBatch(user, identifier, batchMap[identifier.toLowerCase()], deletedLookup);

    validatedUsers.push({
      ...user,
      ...validation
    });

    if (onProgress) {
      const progressPercent = sharePointResult.users.length === 0
        ? 90
        : 35 + Math.round(((index + 1) / sharePointResult.users.length) * 55);
      onProgress({
        stage: 'validate',
        message: 'Validated ' + (index + 1) + ' of ' + sharePointResult.users.length + ' users',
        percent: progressPercent
      });
    }
  }

  const summary = buildSummary(
    validatedUsers,
    sharePointResult.fields.length,
    sharePointResult.totalItems,
    sharePointResult.totalReferences
  );

  if (validatedUsers.length === 0 && sharePointResult.fields.length > 0) {
    warnings.push('No individual users were found in the selected Person or Group fields.');
  }

  if (onProgress) {
    onProgress({ stage: 'Audit complete', message: 'Audit complete — results ready below.', percent: 100 });
  }

  return {
    siteUrl: webAbsoluteUrl || context.pageContext.web.absoluteUrl,
    list: sharePointResult.list,
    fields: sharePointResult.fields,
    users: validatedUsers,
    summary,
    warnings
  };
}

export default {
  runOrphanedUserScan
};
