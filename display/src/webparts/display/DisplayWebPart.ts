import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import Display from './components/Display';
import { IDisplayProps } from './components/IDisplayProps';

export interface IDisplayWebPartProps {
  folderPath: string;
}

export default class DisplayWebPart extends BaseClientSideWebPart<IDisplayWebPartProps> {

  public render(): void {

    const element: React.ReactElement<IDisplayProps> = React.createElement(
      Display,
      {
        context: this.context,
        folderPath: this.properties.folderPath || "/sites/MYKLPOC/Images1"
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
            description: "Image Carousel Settings"
          },
          groups: [
            {
              groupName: "Configuration",
              groupFields: [
                PropertyPaneTextField('folderPath', {
                  label: "Image Library Path",
                  placeholder: "/sites/MYKLPOC/Images1"
                })
              ]
            }
          ]
        }
      ]
    };
  }
}