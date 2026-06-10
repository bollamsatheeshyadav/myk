import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';


import * as strings from 'InciidentsWebPartStrings';
import Inciidents from './components/Inciidents';
import { IInciidentsProps } from './components/IInciidentsProps';

export interface IInciidentsWebPartProps {
  description: string;
}

export default class InciidentsWebPart extends BaseClientSideWebPart<IInciidentsWebPartProps> {


  public render(): void {
    const element: React.ReactElement<IInciidentsProps> = React.createElement(
      Inciidents,
      {
       context: this.context,        // ✅ REQUIRED
        description: this.properties.description // (optional)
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
