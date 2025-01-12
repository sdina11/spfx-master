import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart, WebPartContext } from '@microsoft/sp-webpart-base';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { setup as pnpSetup } from '@pnp/common';
import * as strings from 'NotificationBoxWebPartStrings';
import NotificationBox from './components/NotificationBox';
import { INotificationBoxProps } from './components/INotificationBoxProps';

export interface INotificationBoxWebPartProps {
  description: string;
  context: WebPartContext;
}

export default class NotificationBoxWebPart extends BaseClientSideWebPart<INotificationBoxWebPartProps> {

  public render(): void {
    const element: React.ReactElement<INotificationBoxProps > = React.createElement(
      NotificationBox,
      {
        description: this.properties.description,
        context: this.context
      }
    );

    ReactDom.render(element, this.domElement);
  }

  public onInit(): Promise<void> {
    pnpSetup({
      spfxContext: this.context
    });
    return Promise.resolve();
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
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('description', {
                  label: strings.DescriptionFieldLabel
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
