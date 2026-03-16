import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface IStaleDataReviewerProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  context: WebPartContext;
  useAiHighlights: boolean;
  isConnectionValidated: boolean;
  targetUri: string;
  apiKey: string;
  modelName: string;
  apiVersion: string;
  systemPrompt: string;
}
