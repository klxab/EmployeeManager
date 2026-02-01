import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import TaskTracker from './components/TaskTracker';
import { ITaskTrackerProps } from './components/ITaskTrackerProps';

export default class TaskTrackerWebPart extends BaseClientSideWebPart<{}> {
  public render(): void {
    const element: React.ReactElement<ITaskTrackerProps> = React.createElement(
      TaskTracker,
      {
        spHttpClient: this.context.spHttpClient,
        siteUrl: this.context.pageContext.web.absoluteUrl,
        user: this.context.pageContext.user.displayName
      }
    );
    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }
}