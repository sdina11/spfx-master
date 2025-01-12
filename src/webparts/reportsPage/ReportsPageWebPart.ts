import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { BaseClientSideWebPart, WebPartContext } from '@microsoft/sp-webpart-base';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';

import * as strings from 'ReportsPageWebPartStrings';
import ReportsPage from './components/ReportsPage';
import { IReportsPageProps } from './components/IReportsPageProps';

export interface IReportsPageWebPartProps {
  description: string;
  context: WebPartContext;
}

export default class ReportsPageWebPart extends BaseClientSideWebPart<IReportsPageWebPartProps> {

  public render(): void {
    const element: React.ReactElement<IReportsPageProps > = React.createElement(
      ReportsPage,
      {
        description: this.properties.description,
        context: this.context,
        serviceScope: this.context.serviceScope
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
