import { MSGraphClientV3 } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';

interface IDeletedUsersResponse {
  value?: Array<{
    id?: string;
    displayName?: string;
    mail?: string;
    userPrincipalName?: string;
  }>;
}

interface IBatchRequest {
  id: string;
  method: string;
  url: string;
}

interface IBatchResponse {
  id: string;
  status: number;
  body?: any;
}

interface IUserBatchResult {
  status: number;
  body?: any;
}

interface ISignInBatchResult {
  status: number;
  signInActivity?: any;
}

interface IManagerBatchResult {
  status: number;
  manager?: any;
}

export interface IUserWithSignInBatchResult {
  userStatus: number;
  user?: any;
  signInStatus?: number;
  signInActivity?: any;
  managerStatus?: number;
  managerEmail?: string;
  managerName?: string;
}

export class GraphService {
  private static instance: GraphService | undefined;
  private deletedUsersPromise: Promise<IDeletedUsersResponse> | undefined;

  private constructor(private readonly context: WebPartContext) {
  }

  public static getInstance(context: WebPartContext): GraphService {
    if (!GraphService.instance) {
      GraphService.instance = new GraphService(context);
    }

    return GraphService.instance;
  }

  private async getClient(): Promise<MSGraphClientV3> {
    return this.context.msGraphClientFactory.getClient('3');
  }

  private async executeBatch(requests: IBatchRequest[], version: 'v1.0' | 'beta'): Promise<IBatchResponse[]> {
    const client = await this.getClient();
    const response = await client
      .api('/$batch')
      .version(version)
      .post({ requests });

    return (response && response.responses) ? (response.responses as IBatchResponse[]) : [];
  }

  private async sleep(ms: number): Promise<void> {
    await new Promise((resolve) => setTimeout(resolve, ms));
  }

  private getRetryAfterMsFromBatchResponse(response: IBatchResponse | undefined, attempt: number): number {
    const fallback = (attempt + 1) * 2000;
    if (!response || !response.body) {
      return fallback;
    }

    const innerError = response.body.error && response.body.error.innerError;
    const retryAfterRaw = innerError && (innerError['retry-after'] || innerError.retryAfter);
    const retryAfterSeconds = Number(retryAfterRaw);

    if (!isNaN(retryAfterSeconds) && retryAfterSeconds > 0) {
      return retryAfterSeconds * 1000;
    }

    return fallback;
  }

  private async executeBatchWithRetry(
    requests: IBatchRequest[],
    version: 'v1.0' | 'beta',
    maxAttempts: number = 3
  ): Promise<IBatchResponse[]> {
    let pending = requests.slice();
    const responseById: Record<string, IBatchResponse> = {};

    for (let attempt = 0; attempt < maxAttempts; attempt++) {
      if (pending.length === 0) {
        break;
      }

      const responses = await this.executeBatch(pending, version);
      const byId: Record<string, IBatchResponse> = {};
      responses.forEach((item) => {
        byId[item.id] = item;
      });

      const throttledRequests: IBatchRequest[] = [];
      let maxDelayMs = 0;

      pending.forEach((request) => {
        const response = byId[request.id];
        if (!response) {
          responseById[request.id] = { id: request.id, status: 500 };
          return;
        }

        if (response.status === 429) {
          throttledRequests.push(request);
          const delayMs = this.getRetryAfterMsFromBatchResponse(response, attempt);
          if (delayMs > maxDelayMs) {
            maxDelayMs = delayMs;
          }
          return;
        }

        responseById[request.id] = response;
      });

      if (throttledRequests.length === 0) {
        pending = [];
        break;
      }

      pending = throttledRequests;
      if (attempt < maxAttempts - 1) {
        await this.sleep(maxDelayMs || (attempt + 1) * 2000);
      }
    }

    // Mark any still-pending requests as throttled after retries are exhausted.
    pending.forEach((request) => {
      responseById[request.id] = { id: request.id, status: 429 };
    });

    return requests.map((request) => responseById[request.id] || { id: request.id, status: 500 });
  }

  private chunkArray<T>(items: T[], size: number): T[][] {
    const chunks: T[][] = [];
    for (let i = 0; i < items.length; i += size) {
      chunks.push(items.slice(i, i + size));
    }
    return chunks;
  }

  private normalizeKey(value: string): string {
    return String(value || '').trim().toLowerCase();
  }

  public async getUserByIdentifier(identifier: string): Promise<any> {
    const client = await this.getClient();
    return client
      .api('/users/' + encodeURIComponent(identifier))
      .select('id,displayName,mail,userPrincipalName,jobTitle,accountEnabled')
      .version('v1.0')
      .get();
  }

  public async getSignInActivity(identifier: string): Promise<any> {
    const client = await this.getClient();
    return client
      .api('/users/' + encodeURIComponent(identifier))
      .select('signInActivity')
      .version('beta')
      .get();
  }

  public async getUsersBatch(identifiers: string[]): Promise<Record<string, IUserBatchResult>> {
    const resultMap: Record<string, IUserBatchResult> = {};
    const cleanIdentifiers = identifiers.filter((x) => !!x);

    const chunks = this.chunkArray(cleanIdentifiers, 20);
    for (const chunk of chunks) {
      const requests: IBatchRequest[] = chunk.map((identifier, index) => ({
        id: 'user-' + index,
        method: 'GET',
        url: '/users/' + encodeURIComponent(identifier) + '?$select=id,displayName,mail,userPrincipalName,jobTitle,accountEnabled'
      }));

      const responses = await this.executeBatchWithRetry(requests, 'v1.0');
      const responseMap: Record<string, IBatchResponse> = {};
      responses.forEach((item) => {
        responseMap[item.id] = item;
      });

      chunk.forEach((identifier, index) => {
        const key = this.normalizeKey(identifier);
        const response = responseMap['user-' + index];

        if (!response) {
          resultMap[key] = { status: 500 };
          return;
        }

        resultMap[key] = {
          status: response.status,
          body: response.body
        };
      });
    }

    return resultMap;
  }

  public async getSignInActivityBatch(userIds: string[]): Promise<Record<string, ISignInBatchResult>> {
    const resultMap: Record<string, ISignInBatchResult> = {};
    const cleanIds = userIds.filter((x) => !!x);

    const chunks = this.chunkArray(cleanIds, 20);
    for (const chunk of chunks) {
      const requests: IBatchRequest[] = chunk.map((userId, index) => ({
        id: 'signin-' + index,
        method: 'GET',
        url: '/users/' + encodeURIComponent(userId) + '?$select=signInActivity'
      }));

      const responses = await this.executeBatchWithRetry(requests, 'beta');
      const responseMap: Record<string, IBatchResponse> = {};
      responses.forEach((item) => {
        responseMap[item.id] = item;
      });

      chunk.forEach((userId, index) => {
        const response = responseMap['signin-' + index];
        if (!response) {
          resultMap[userId] = { status: 500 };
          return;
        }

        resultMap[userId] = {
          status: response.status,
          signInActivity: response.body ? response.body.signInActivity : undefined
        };
      });
    }

    return resultMap;
  }

  public async getManagersBatch(userIds: string[]): Promise<Record<string, IManagerBatchResult>> {
    const resultMap: Record<string, IManagerBatchResult> = {};
    const cleanIds = userIds.filter((x) => !!x);

    const chunks = this.chunkArray(cleanIds, 20);
    for (const chunk of chunks) {
      const requests: IBatchRequest[] = chunk.map((userId, index) => ({
        id: 'manager-' + index,
        method: 'GET',
        url: '/users/' + encodeURIComponent(userId) + '/manager?$select=id,displayName,mail,userPrincipalName,jobTitle'
      }));

      const responses = await this.executeBatchWithRetry(requests, 'v1.0');
      const responseMap: Record<string, IBatchResponse> = {};
      responses.forEach((item) => {
        responseMap[item.id] = item;
      });

      chunk.forEach((userId, index) => {
        const response = responseMap['manager-' + index];
        if (!response) {
          resultMap[userId] = { status: 500 };
          return;
        }

        resultMap[userId] = {
          status: response.status,
          manager: response.status === 200 ? response.body : undefined
        };
      });
    }

    return resultMap;
  }

  public async getUserWithSignInBatch(identifiers: string[]): Promise<Record<string, IUserWithSignInBatchResult>> {
    const byIdentifier: Record<string, IUserWithSignInBatchResult> = {};
    const usersMap = await this.getUsersBatch(identifiers);

    const idsToFetchSignIn: string[] = [];
    Object.keys(usersMap).forEach((key) => {
      const userResult = usersMap[key];
      if (userResult.status === 200 && userResult.body && userResult.body.id) {
        idsToFetchSignIn.push(String(userResult.body.id));
      }
    });

    const signInMap = await this.getSignInActivityBatch(idsToFetchSignIn);
    const managerMap = await this.getManagersBatch(idsToFetchSignIn);

    Object.keys(usersMap).forEach((key) => {
      const userResult = usersMap[key];
      const userId = userResult.body && userResult.body.id ? String(userResult.body.id) : undefined;
      const signInResult = userId ? signInMap[userId] : undefined;
      const managerResult = userId ? managerMap[userId] : undefined;
      const manager = managerResult ? managerResult.manager : undefined;
      const managerEmail = manager
        ? (manager.mail || manager.userPrincipalName)
        : undefined;
      const managerName = manager ? (manager.displayName || undefined) : undefined;

      byIdentifier[key] = {
        userStatus: userResult.status,
        user: userResult.body,
        signInStatus: signInResult ? signInResult.status : undefined,
        signInActivity: signInResult ? signInResult.signInActivity : undefined,
        managerStatus: managerResult ? managerResult.status : undefined,
        managerEmail: managerEmail ? String(managerEmail) : undefined,
        managerName: managerName ? String(managerName) : undefined
      };
    });

    return byIdentifier;
  }

  public async getDeletedUsers(): Promise<IDeletedUsersResponse> {
    if (!this.deletedUsersPromise) {
      this.deletedUsersPromise = this.loadDeletedUsers();
    }

    return this.deletedUsersPromise;
  }

  private async loadDeletedUsers(): Promise<IDeletedUsersResponse> {
    const client = await this.getClient();
    const allUsers: NonNullable<IDeletedUsersResponse['value']> = [];

    let response = await client
      .api('/directory/deletedItems/microsoft.graph.user')
      .select('id,displayName,mail,userPrincipalName')
      .top(999)
      .version('v1.0')
      .get();

    if (response && Array.isArray(response.value)) {
      allUsers.push(...response.value);
    }

    while (response && response['@odata.nextLink']) {
      response = await client
        .api(response['@odata.nextLink'])
        .get();

      if (response && Array.isArray(response.value)) {
        allUsers.push(...response.value);
      }
    }

    return { value: allUsers };
  }
}

export default GraphService;
