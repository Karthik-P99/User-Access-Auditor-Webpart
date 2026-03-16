import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneButton,
  PropertyPaneButtonType,
  PropertyPaneLabel,
  PropertyPaneToggle,
  PropertyPaneTextField,
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import { PropertyFieldPassword } from '@pnp/spfx-property-controls/lib/PropertyFieldPassword';
import { AzureOpenAI } from 'openai';

import * as strings from 'StaleDataReviewerWebPartStrings';
import StaleDataReviewer from './components/StaleDataReviewer';
import { IStaleDataReviewerProps } from './components/IStaleDataReviewerProps';
import { setupPnP } from './pnpjs';

export interface IStaleDataReviewerWebPartProps {
  description: string;
  useAiHighlights: boolean;
  targetUri: string;
  apiKey: string;
  modelName: string;
  apiVersion: string;
  isConnectionValidated: boolean;
  validationMessage: string;
  testQuestion: string;
  testResponse: string;
  systemPrompt: string;
}

interface IFoundryConfig {
  baseURL: string;
  deploymentName: string | null;
  apiVersion: string | null;
}

function parseTargetUri(targetUri: string): IFoundryConfig | null {
  try {
    const url = new URL(targetUri);
    const match = url.pathname.match(/\/openai\/deployments\/([^/]+)\//);

    return {
      baseURL: `${url.origin}/openai`,
      deploymentName: match ? decodeURIComponent(match[1]) : null,
      apiVersion: url.searchParams.get('api-version') || null
    };
  } catch {
    return null;
  }
}

export default class StaleDataReviewerWebPart extends BaseClientSideWebPart<IStaleDataReviewerWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';

  public render(): void {
    const element: React.ReactElement<IStaleDataReviewerProps> = React.createElement(
      StaleDataReviewer,
      {
        description: this.properties.description,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        userDisplayName: this.context.pageContext.user.displayName,
        context: this.context,
        useAiHighlights: this.properties.useAiHighlights,
        isConnectionValidated: this.properties.isConnectionValidated,
        targetUri: this.properties.targetUri,
        apiKey: this.properties.apiKey,
        modelName: this.properties.modelName,
        apiVersion: this.properties.apiVersion,
        systemPrompt: this.properties.systemPrompt
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onInit(): Promise<void> {
    // initialize PnPjs with SPFx context
    setupPnP(this.context);
    this.properties.useAiHighlights = this.properties.useAiHighlights === true;
    this.properties.targetUri = this.properties.targetUri || '';
    this.properties.apiKey = this.properties.apiKey || '';
    this.properties.modelName = this.properties.modelName || '';
    this.properties.apiVersion = this.properties.apiVersion || '2024-05-01-preview';
    this.properties.isConnectionValidated = this.properties.isConnectionValidated === true;
    this.properties.validationMessage = this.properties.validationMessage || '';
    this.properties.testQuestion = this.properties.testQuestion || '1';
    this.properties.testResponse = this.properties.testResponse || '';
    this.properties.systemPrompt = this.properties.systemPrompt || '';

    return this._getEnvironmentMessage().then(message => {
      this._environmentMessage = message;
    });
  }



  private _getEnvironmentMessage(): Promise<string> {
    if (!!this.context.sdks.microsoftTeams) { // running in Teams, office.com or Outlook
      return this.context.sdks.microsoftTeams.teamsJs.app.getContext()
        .then(context => {
          let environmentMessage: string = '';
          switch (context.app.host.name) {
            case 'Office': // running in Office
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOffice : strings.AppOfficeEnvironment;
              break;
            case 'Outlook': // running in Outlook
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOutlook : strings.AppOutlookEnvironment;
              break;
            case 'Teams': // running in Teams
            case 'TeamsModern':
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentTeams : strings.AppTeamsTabEnvironment;
              break;
            default:
              environmentMessage = strings.UnknownEnvironment;
          }

          return environmentMessage;
        });
    }

    return Promise.resolve(this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentSharePoint : strings.AppSharePointEnvironment);
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }

    this._isDarkTheme = !!currentTheme.isInverted;
    const {
      semanticColors
    } = currentTheme;

    if (semanticColors) {
      this.domElement.style.setProperty('--bodyText', semanticColors.bodyText || null);
      this.domElement.style.setProperty('--link', semanticColors.link || null);
      this.domElement.style.setProperty('--linkHovered', semanticColors.linkHovered || null);
    }

  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any): void {
    super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);

    if (propertyPath === 'useAiHighlights' && oldValue !== newValue && !newValue) {
      this.properties.isConnectionValidated = false;
      this.properties.validationMessage = '';
      this.properties.testResponse = '';
    }

    if (propertyPath === 'targetUri' && oldValue !== newValue) {
      const parsedConfig = parseTargetUri(String(newValue || ''));
      if (parsedConfig) {
        if (parsedConfig.deploymentName && (!this.properties.modelName || !this.properties.modelName.trim())) {
          this.properties.modelName = parsedConfig.deploymentName;
        }
        if (parsedConfig.apiVersion) {
          this.properties.apiVersion = parsedConfig.apiVersion;
        }
      }
    }

    if (oldValue !== newValue && (
      propertyPath === 'targetUri' ||
      propertyPath === 'apiKey' ||
      propertyPath === 'modelName' ||
      propertyPath === 'apiVersion'
    )) {
      this.properties.isConnectionValidated = false;
      this.properties.validationMessage = strings.ConnectionRetestRequiredMessage || 'Connection settings changed. Please test connection again.';
      this.properties.testResponse = '';
    }

    if (propertyPath === 'targetUri' && oldValue !== newValue) {
      this.context.propertyPane.refresh();
    }
  }

  private async validateFoundryConnection(): Promise<void> {
    if (!this.properties.useAiHighlights) {
      this.properties.isConnectionValidated = false;
      this.properties.validationMessage = '❌ Turn on AI Highlights to test the connection.';
      this.properties.testResponse = '';
      this.context.propertyPane.refresh();
      return;
    }

    this.properties.isConnectionValidated = false;
    this.properties.validationMessage = '⏳ Validating...';
    this.properties.testResponse = '';
    this.context.propertyPane.refresh();

    const { targetUri, apiKey, modelName, apiVersion, testQuestion } = this.properties;

    if (!targetUri || !apiKey || !modelName) {
      this.properties.validationMessage = '❌ Target URI, API key, and model name are required.';
      this.properties.isConnectionValidated = false;
      this.context.propertyPane.refresh();
      return;
    }

    const config = parseTargetUri(targetUri);
    if (!config) {
      this.properties.validationMessage = '❌ Invalid URL format.';
      this.properties.isConnectionValidated = false;
      this.context.propertyPane.refresh();
      return;
    }

    const resolvedApiVersion = config.apiVersion || apiVersion || '2024-05-01-preview';
    const resolvedModelName = modelName.trim();

    if (!resolvedModelName) {
      this.properties.validationMessage = '❌ Model name is required.';
      this.properties.isConnectionValidated = false;
      this.context.propertyPane.refresh();
      return;
    }

    try {
      const client = new AzureOpenAI({
        baseURL: config.baseURL,
        apiKey,
        apiVersion: resolvedApiVersion,
        dangerouslyAllowBrowser: true
      });

      const events = await client.chat.completions.create({
        model: resolvedModelName,
        messages: [{ role: 'user', content: testQuestion || '1' }],
        // max_tokens: 1
      });

      const responseText = events?.choices && events.choices.length > 0
        ? String((events.choices[0] as any)?.message?.content ?? '')
        : '';

      this.properties.testResponse = responseText || '(Empty response)';
      this.properties.isConnectionValidated = true;

      this.properties.validationMessage = `✅ Connected! Model: ${resolvedModelName}${config.deploymentName ? ` | Deployment (URL): ${config.deploymentName}` : ''} | Version: ${resolvedApiVersion}`;
    } catch (err: any) {
      this.properties.isConnectionValidated = false;
      if (err?.code === 'DeploymentNotFound') {
        this.properties.validationMessage = `❌ Deployment for model "${resolvedModelName}" not found.`;
      } else if (err?.status === 401) {
        this.properties.validationMessage = '❌ Invalid API key.';
      } else if (err?.status === 404) {
        this.properties.validationMessage = '❌ Endpoint not found. Check the Target URI.';
      } else {
        this.properties.validationMessage = `❌ Error: ${err?.message || String(err)}`;
      }
    }

    this.context.propertyPane.refresh();
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: strings.FoundrySettingsGroupName || 'Microsoft Foundry Settings',
              groupFields: [
                PropertyPaneToggle('useAiHighlights', {
                  label: strings.UseAiHighlightsToggleLabel || 'Use AI Highlights',
                  onText: strings.UseAiHighlightsToggleOnText || 'On',
                  offText: strings.UseAiHighlightsToggleOffText || 'Off'
                }),
                PropertyPaneLabel('useAiHighlightsHint', {
                  text: strings.UseAiHighlightsToggleDescription || 'Turn on to configure and use AI Highlights.'
                }),
                ...(this.properties.useAiHighlights ? [
                // PropertyPaneTextField('description', {
                //   label: strings.DescriptionFieldLabel || 'Description Field'
                // }),
                PropertyPaneTextField('targetUri', {
                  label: strings.TargetUriFieldLabel || 'Target URI',
                  placeholder: strings.TargetUriFieldPlaceholder || 'https://<resource>.cognitiveservices.azure.com/openai/deployments/<model>/chat/completions?api-version=...',
                  description: strings.TargetUriFieldDescription || 'Paste the full deployment URL or base endpoint from Azure portal',
                  multiline: true,
                  rows: 3,
                  onGetErrorMessage: (value: string) => {
                    if (!value) return strings.TargetUriRequiredError || 'Required';
                    try {
                      new URL(value);
                      return '';
                    } catch {
                      return strings.TargetUriInvalidError || 'Invalid URL format';
                    }
                  }
                }),
                PropertyFieldPassword('apiKey', {
                  key: 'apiKey',
                  label: strings.ApiKeyFieldLabel || 'API key',
                  value: this.properties.apiKey,
                  onChanged: (newValue: string) => {
                    this.properties.apiKey = newValue || '';
                  }
                }),
                PropertyPaneLabel('apiKeyHint', {
                  text: strings.ApiKeyFieldDescription || 'Azure portal → Foundry resource → Keys and Endpoint → Key'
                }),
                PropertyPaneLabel('connectionRequirementNote', {
                  text: strings.ConnectionRequiredToUseAiMessage || 'To use AI features, you must successfully run Test Connection.'
                }),
                PropertyPaneTextField('modelName', {
                  label: strings.ModelNameFieldLabel || 'Model name',
                  placeholder: strings.ModelNameFieldPlaceholder || 'e.g. gpt-5-mini',
                  description: strings.ModelNameFieldDescription || 'Model ID used in requests (can differ from deployment name)'
                }),
                PropertyPaneTextField('apiVersion', {
                  label: strings.ApiVersionFieldLabel || 'API version',
                  placeholder: strings.ApiVersionFieldPlaceholder || 'e.g. 2024-05-01-preview1',
                  description: strings.ApiVersionFieldDescription || 'From portal or leave as default'
                }),
                PropertyPaneTextField('testQuestion', {
                  label: strings.TestQuestionFieldLabel || 'Test question',
                  placeholder: strings.TestQuestionFieldPlaceholder || 'Type a test question for connection validation',
                  multiline: true,
                  rows: 2
                }),
                PropertyPaneButton('validateBtn', {
                  text: strings.ValidateConnectionButtonText || 'Test Connection',
                  buttonType: PropertyPaneButtonType.Primary,
                  onClick: () => { void this.validateFoundryConnection(); }
                }),
                PropertyPaneLabel('connectionValidatedStatus', {
                  text: `${strings.ConnectionValidatedFieldLabel || 'Connection validated'}: ${this.properties.isConnectionValidated ? 'true' : 'false'}`
                }),
                PropertyPaneLabel('validationStatus', {
                  text: this.properties.validationMessage || ''
                }),
                PropertyPaneTextField('testResponse', {
                  label: strings.TestResponseFieldLabel || 'Test response',
                  multiline: true,
                  rows: 4,
                  disabled: true
                }),
                PropertyPaneTextField('systemPrompt', {
                  label: strings.SystemPromptFieldLabel || 'System prompt (optional)',
                  disabled: !this.properties.isConnectionValidated,
                  multiline: true,
                  rows: 4
                })
                ] : [])
              ]
            }
          ]
        }
      ]
    };
  }
}
