import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import AnnouncementBoard from './components/Announcements';
import { IAnnouncementBoardProps } from './components/IAnnouncementsProps';

export interface IAnnouncementBoardWebPartProps {
  description: string;
}

export default class AnnouncementBoardWebPart extends BaseClientSideWebPart<IAnnouncementBoardWebPartProps> {

  public render(): void {
    const element: React.ReactElement<IAnnouncementBoardProps> = React.createElement(
      AnnouncementBoard,
      {
        siteUrl: this.context.pageContext.web.absoluteUrl,
        spHttpClient: this.context.spHttpClient,
        currentUser: this.context.pageContext.user.displayName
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

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: 'Announcement Board Settings'
          },
          groups: [
            {
              groupName: 'Settings',
              groupFields: [
                PropertyPaneTextField('description', {
                  label: 'Description Field'
                })
              ]
            }
          ]
        }
      ]
    };
  }
}