import * as React from 'react';
import styles from './StaleDataReviewer.module.scss';
import type { IStaleDataReviewerProps } from './IStaleDataReviewerProps';
import Root from './Root';
import { escape } from '@microsoft/sp-lodash-subset';

export default class StaleDataReviewer extends React.Component<IStaleDataReviewerProps> {
  
  public render(): React.ReactElement<IStaleDataReviewerProps> {
    const {
      description,
      isDarkTheme,
      environmentMessage,
      hasTeamsContext,
      userDisplayName,
      useAiHighlights,
      isConnectionValidated,
      targetUri,
      apiKey,
      modelName,
      apiVersion,
      systemPrompt
    } = this.props;

    return (
      // <section className={`${styles.staleDataReviewer} ${hasTeamsContext ? styles.teams : ''}`}>
      //   <div className={styles.welcome}>
      //     <img alt="" src={isDarkTheme ? require('../assets/welcome-dark.png') : require('../assets/welcome-light.png')} className={styles.welcomeImage} />
      //     <h2>Well done, {escape(userDisplayName)}!</h2>
      //     <div>{environmentMessage}</div>
      //     <div>Web part property value: <strong>{escape(description)}</strong></div>
      //   </div>
      //   <div>
          <Root
            context={this.props.context}
            useAiHighlights={useAiHighlights}
            isConnectionValidated={isConnectionValidated}
            targetUri={targetUri}
            apiKey={apiKey}
            modelName={modelName}
            apiVersion={apiVersion}
            systemPrompt={systemPrompt}
          />
      //   </div>
      // </section>
    );
  }
}
