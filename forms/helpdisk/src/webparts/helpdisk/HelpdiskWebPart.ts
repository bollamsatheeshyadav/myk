import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import Helpdisk from './components/Helpdisk';
import { IHelpdiskProps } from './components/IHelpdiskProps';

import { spfi, SPFI } from "@pnp/sp";
import { SPFx } from "@pnp/sp/behaviors/spfx";

import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";

export interface IHelpdiskWebPartProps {
  description: string;
}

export default class HelpdiskWebPart extends BaseClientSideWebPart<IHelpdiskWebPartProps> {

  private _sp: SPFI;

  public onInit(): Promise<void> {
    this._sp = spfi().using(SPFx(this.context));
    return Promise.resolve();
  }

  public render(): void {
    const element: React.ReactElement<IHelpdiskProps> = React.createElement(
      Helpdisk,
      {
        description: this.properties.description,
        sp: this._sp,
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
          header: { description: "Help Desk Form" },
          groups: [
            {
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