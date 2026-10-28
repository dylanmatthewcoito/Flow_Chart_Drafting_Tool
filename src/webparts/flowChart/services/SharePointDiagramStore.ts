import {
  SPHttpClient,
  SPHttpClientResponse
} from '@microsoft/sp-http';
import {
  IDiagramDocument,
  IDiagramLock,
  IDiagramSummary,
  isDiagramDocument
} from '../models/Diagram';

interface IListRootResponse {
  RootFolder: {
    ServerRelativeUrl: string;
  };
}

interface IFilesResponse {
  value: Array<{
    Name: string;
    ServerRelativeUrl: string;
  }>;
}

export class DiagramLockError extends Error {
  public constructor(public readonly lock: IDiagramLock | undefined) {
    super(lock
      ? `${lock.displayName || lock.user} is currently editing this branch.`
      : 'This branch is already being edited by another user.');
    this.name = 'DiagramLockError';
  }
}

export class SharePointDiagramStore {
  private libraryPathPromise?: Promise<string>;
  private readonly baseUrl: string;

  public constructor(
    private readonly client: SPHttpClient,
    webAbsoluteUrl: string,
    private readonly libraryTitle: string,
    private readonly currentUser: string,
    private readonly currentUserDisplayName: string
  ) {
    this.baseUrl = webAbsoluteUrl.replace(/\/$/, '');
  }

  public async list(): Promise<IDiagramSummary[]> {
    const libraryPath = await this.getLibraryPath();
    const response = await this.client.get(
      `${this.baseUrl}/_api/web/GetFolderByServerRelativePath(decodedUrl=${this.odata(libraryPath)})/Files?$select=Name,ServerRelativeUrl`,
      SPHttpClient.configurations.v1,
      { headers: this.headers() }
    );
    await this.ensureSuccess(response, 'Could not list diagrams');
    const files = await response.json() as IFilesResponse;
    const summaries: IDiagramSummary[] = [];

    for (const file of files.value || []) {
      if (!file.Name.endsWith('.flow.json')) {
        continue;
      }

      const document = await this.readDocument(file.ServerRelativeUrl);
      summaries.push({
        diagramId: document.diagramId,
        branchId: document.branchId,
        title: document.title,
        branchName: document.branchName,
        updatedAt: document.updatedAt,
        updatedBy: document.updatedBy,
        fileName: file.Name
      });
    }

    return summaries.sort((left, right) => right.updatedAt.localeCompare(left.updatedAt));
  }

  public async load(fileName: string): Promise<IDiagramDocument> {
    const libraryPath = await this.getLibraryPath();
    return this.readDocument(`${libraryPath}/${fileName}`);
  }

  public async acquireLock(diagramId: string, branchId: string): Promise<void> {
    const lock: IDiagramLock = {
      diagramId,
      branchId,
      user: this.currentUser,
      displayName: this.currentUserDisplayName,
      acquiredAt: new Date().toISOString()
    };

    const response = await this.addFile(
      this.lockFileName(diagramId, branchId),
      JSON.stringify(lock),
      false
    );

    if (!response.ok) {
      const lock = await this.readLock(diagramId, branchId);
      if (lock) {
        throw new DiagramLockError(lock);
      }
    }

    await this.ensureSuccess(response, 'Could not start editing');
  }

  public async releaseLock(diagramId: string, branchId: string): Promise<void> {
    const currentLock = await this.readLock(diagramId, branchId);
    if (!currentLock) {
      return;
    }
    if (currentLock.user !== this.currentUser) {
      throw new Error(`This branch is locked by ${currentLock.user}; only that user can release the lock.`);
    }

    const lockPath = `${await this.getLibraryPath()}/${this.lockFileName(diagramId, branchId)}`;
    const response = await this.client.post(
      `${this.baseUrl}/_api/web/GetFileByServerRelativePath(decodedUrl=${this.odata(lockPath)})`,
      SPHttpClient.configurations.v1,
      {
        headers: this.headers({
          'X-HTTP-Method': 'DELETE',
          'IF-MATCH': '*'
        })
      }
    );

    if (response.status !== 404) {
      await this.ensureSuccess(response, 'Could not finish editing');
    }
  }

  public async readLock(diagramId: string, branchId: string): Promise<IDiagramLock | undefined> {
    const lockPath = `${await this.getLibraryPath()}/${this.lockFileName(diagramId, branchId)}`;
    const response = await this.client.get(
      `${this.baseUrl}/_api/web/GetFileByServerRelativePath(decodedUrl=${this.odata(lockPath)})/$value`,
      SPHttpClient.configurations.v1,
      { headers: this.headers() }
    );

    if (response.status === 404) {
      return undefined;
    }

    await this.ensureSuccess(response, 'Could not check the editing lock');
    return JSON.parse(await response.text()) as IDiagramLock;
  }

  public async save(document: IDiagramDocument): Promise<void> {
    const lock = await this.readLock(document.diagramId, document.branchId);
    if (!lock || lock.user !== this.currentUser) {
      throw new Error('Your exclusive editing lock is no longer active. Reopen the branch before saving.');
    }

    const response = await this.addFile(
      this.diagramFileName(document.diagramId, document.branchId),
      JSON.stringify(document),
      true
    );
    await this.ensureSuccess(response, 'Could not save the diagram');
  }

  private async readDocument(serverRelativeUrl: string): Promise<IDiagramDocument> {
    const response = await this.client.get(
      `${this.baseUrl}/_api/web/GetFileByServerRelativePath(decodedUrl=${this.odata(serverRelativeUrl)})/$value`,
      SPHttpClient.configurations.v1,
      { headers: this.headers() }
    );
    await this.ensureSuccess(response, 'Could not open the diagram');

    const value: unknown = JSON.parse(await response.text());
    if (!isDiagramDocument(value)) {
      throw new Error('The selected file is not a supported flowchart document.');
    }

    return value;
  }

  private async addFile(fileName: string, body: string, overwrite: boolean): Promise<SPHttpClientResponse> {
    const libraryPath = await this.getLibraryPath();
    const endpoint = `${this.baseUrl}/_api/web/GetFolderByServerRelativePath(decodedUrl=${this.odata(libraryPath)})/Files/AddUsingPath(decodedUrl=${this.odata(fileName)},overwrite=${overwrite})`;
    return this.client.post(
      endpoint,
      SPHttpClient.configurations.v1,
      {
        headers: this.headers({ 'Content-Type': 'application/json; charset=utf-8' }),
        body
      }
    );
  }

  private getLibraryPath(): Promise<string> {
    if (!this.libraryPathPromise) {
      const title = this.libraryTitle.replace(/'/g, "''");
      this.libraryPathPromise = this.client.get(
        `${this.baseUrl}/_api/web/lists/GetByTitle('${encodeURIComponent(title)}')?$select=RootFolder/ServerRelativeUrl&$expand=RootFolder`,
        SPHttpClient.configurations.v1,
        { headers: this.headers() }
      ).then(async response => {
        await this.ensureSuccess(response, `Could not find the SharePoint library "${this.libraryTitle}"`);
        const result = await response.json() as IListRootResponse;
        if (!result.RootFolder?.ServerRelativeUrl) {
          throw new Error(`The library "${this.libraryTitle}" did not return a root folder.`);
        }
        return result.RootFolder.ServerRelativeUrl;
      });
    }

    return this.libraryPathPromise;
  }

  private headers(extra?: Record<string, string>): Headers {
    const headers = new Headers({
      Accept: 'application/json;odata=nometadata'
    });

    Object.keys(extra || {}).forEach(key => headers.append(key, (extra as Record<string, string>)[key]));
    return headers;
  }

  private odata(value: string): string {
    return `'${value.replace(/'/g, "''")}'`;
  }

  private diagramFileName(diagramId: string, branchId: string): string {
    return `${diagramId}--${branchId}.flow.json`;
  }

  private lockFileName(diagramId: string, branchId: string): string {
    return `${diagramId}--${branchId}.lock.json`;
  }

  private async ensureSuccess(response: SPHttpClientResponse, action: string): Promise<void> {
    if (response.ok) {
      return;
    }

    const details = await response.text();
    throw new Error(`${action} (${response.status}): ${details || response.statusText}`);
  }
}
