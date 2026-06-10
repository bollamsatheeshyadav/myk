import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';


import * as strings from 'BranchesMyWebPartStrings';
import BranchesMy from './components/BranchesMy';
import { IBranchesMyProps } from './components/IBranchesMyProps';

export interface IBranchesMyWebPartProps {
  description: string;
}

export default class BranchesMyWebPart extends BaseClientSideWebPart<IBranchesMyWebPartProps> {


public render(): void {
  const element: React.ReactElement<IBranchesMyProps> = React.createElement(
    BranchesMy,
    {
      context: this.context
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
