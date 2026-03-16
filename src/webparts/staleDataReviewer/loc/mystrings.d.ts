declare interface IStaleDataReviewerWebPartStrings {
  PropertyPaneDescription: string;
  BasicGroupName: string;
  FoundrySettingsGroupName: string;
  DescriptionFieldLabel: string;
  TargetUriFieldLabel: string;
  TargetUriFieldPlaceholder: string;
  TargetUriFieldDescription: string;
  TargetUriRequiredError: string;
  TargetUriInvalidError: string;
  ApiKeyFieldLabel: string;
  ApiKeyFieldPlaceholder: string;
  ApiKeyFieldDescription: string;
  ApiKeyRequiredError: string;
  UseAiHighlightsToggleLabel: string;
  UseAiHighlightsToggleOnText: string;
  UseAiHighlightsToggleOffText: string;
  UseAiHighlightsToggleDescription: string;
  ModelNameFieldLabel: string;
  ModelNameFieldPlaceholder: string;
  ModelNameFieldDescription: string;
  ApiVersionFieldLabel: string;
  ApiVersionFieldPlaceholder: string;
  ApiVersionFieldDescription: string;
  ConnectionValidatedFieldLabel: string;
  ConnectionRetestRequiredMessage: string;
  ConnectionRequiredToUseAiMessage: string;
  TestQuestionFieldLabel: string;
  TestQuestionFieldPlaceholder: string;
  TestResponseFieldLabel: string;
  ValidateConnectionButtonText: string;
  SystemPromptFieldLabel: string;
  AppLocalEnvironmentSharePoint: string;
  AppLocalEnvironmentTeams: string;
  AppLocalEnvironmentOffice: string;
  AppLocalEnvironmentOutlook: string;
  AppSharePointEnvironment: string;
  AppTeamsTabEnvironment: string;
  AppOfficeEnvironment: string;
  AppOutlookEnvironment: string;
  UnknownEnvironment: string;
}

declare module 'StaleDataReviewerWebPartStrings' {
  const strings: IStaleDataReviewerWebPartStrings;
  export = strings;
}
