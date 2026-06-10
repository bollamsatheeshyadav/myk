import * as React from 'react';
import * as ReactDom from 'react-dom';

import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';

import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import Helpdisks from './components/Helpdisks';
import { IHelpdisksProps } from './components/IHelpdisksProps';

export interface IHelpdisksWebPartProps {
  description: string;
}

export default class HelpdisksWebPart extends BaseClientSideWebPart<IHelpdisksWebPartProps> {

  public render(): void {

    // ✅ FIX DUPLICATE ISSUE
    this.domElement.innerHTML = "";

    const element: React.ReactElement<IHelpdisksProps> = React.createElement(
      Helpdisks,
      {
        context: this.context,
        description: this.properties.description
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
            description: "HelpDesk Settings"
          },
          groups: [
            {
              groupName: "Basic",
              groupFields: [
                PropertyPaneTextField('description', {
                  label: "Description"
                })
              ]
            }
          ]
        }
      ]
    };
  }
}