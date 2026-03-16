import * as React from 'react';
import {
  DefaultButton,
  Link,
  MessageBar,
  MessageBarType,
  PrimaryButton,
  Spinner,
  SpinnerSize,
  Stack,
  Text
} from '@fluentui/react';
import { FolderPicker, IFolder } from '@pnp/spfx-controls-react/lib/FolderPicker';
import { spfi, SPFx } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/files';
import '@pnp/sp/folders';
import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface ISaveToSharePointProps {
  context  : WebPartContext;
  buffer   : ArrayBuffer;
  fileName : string;
  onSaved ?: (serverRelativeUrl: string) => void;
  onCancel?: () => void;
}

const SaveToSharePoint: React.FC<ISaveToSharePointProps> = ({
  context, buffer, fileName, onSaved, onCancel
}) => {
  const [folder,   setFolder]   = React.useState<IFolder | null>(null);
  const [saving,   setSaving]   = React.useState(false);
  const [savedUrl, setSavedUrl] = React.useState<string>('');
  const [error,    setError]    = React.useState<string>('');

  const handleSave = async (): Promise<void> => {
    if (!folder) return;

    try {
      setSaving(true);
      setError('');
      setSavedUrl('');

      const sp = spfi().using(SPFx(context));
      const result = await sp.web
        .getFolderByServerRelativePath(folder.ServerRelativeUrl)
        .files
        .addUsingPath(fileName, buffer, { Overwrite: true });

      const url: string = (result as any).data?.ServerRelativeUrl
        ?? `${folder.ServerRelativeUrl}/${fileName}`;
      setSavedUrl(url);
      if (onSaved) onSaved(url);

    } catch (err: any) {
      setError((err && err.message) ? String(err.message) : 'Failed to save file.');
    } finally {
      setSaving(false);
    }
  };

  // ── Saved state ──────────────────────────────────────────────────────────────
  if (savedUrl) {
    return (
      <Stack tokens={{ childrenGap: 12 }} styles={{ root: { padding: '12px 0' } }}>
        <MessageBar messageBarType={MessageBarType.success}>
          File saved successfully.{' '}
          <Link
            href={`${context.pageContext.web.absoluteUrl}${savedUrl}`}
            target="_blank"
            rel="noopener noreferrer"
          >
            Open file
          </Link>
        </MessageBar>
        <DefaultButton
          text="Save again"
          iconProps={{ iconName: 'Refresh' }}
          onClick={() => setSavedUrl('')}
        />
      </Stack>
    );
  }

  // ── Picker + save UI ─────────────────────────────────────────────────────────
  return (
    <Stack tokens={{ childrenGap: 14 }} styles={{ root: { padding: '12px 0' } }}>

      <FolderPicker
        context={context as any}
        label="Select destination folder"
        rootFolder={{
          Name             : 'Shared Documents',
          ServerRelativeUrl: context.pageContext.web.serverRelativeUrl
        }}
        onSelect={(f: IFolder) => {
          setFolder(f);
          setError('');
        }}
        canCreateFolders={true}
      />

      {folder && (
        <Text variant="small" styles={{ root: { color: '#605E5C' } }}>
          {folder.ServerRelativeUrl} / <strong>{fileName}</strong>
        </Text>
      )}

      {error && (
        <MessageBar
          messageBarType={MessageBarType.error}
          onDismiss={() => setError('')}
        >
          {error}
        </MessageBar>
      )}

      <Stack horizontal tokens={{ childrenGap: 8 }}>
        <PrimaryButton
          text={saving ? 'Saving...' : 'Save to SharePoint'}
          iconProps={saving ? undefined : { iconName: 'Save' }}
          disabled={!folder || saving}
          onClick={handleSave}
          onRenderIcon={saving ? () => <Spinner size={SpinnerSize.small} /> : undefined}
        />
        <DefaultButton
          text="Cancel"
          disabled={saving}
          onClick={onCancel}
        />
      </Stack>

    </Stack>
  );
};

export default SaveToSharePoint;
