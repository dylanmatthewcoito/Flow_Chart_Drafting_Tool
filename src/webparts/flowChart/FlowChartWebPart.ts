import * as React from 'react';
import * as ReactDom from 'react-dom';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import FlowChartEditor from './components/FlowChartEditor';
import { SharePointDiagramStore } from './services/SharePointDiagramStore';

export interface IFlowChartWebPartProps {
  libraryTitle: string;
}

export default class FlowChartWebPart extends BaseClientSideWebPart<IFlowChartWebPartProps> {
  public render(): void {
    const libraryTitle = this.properties.libraryTitle || 'Flowchart Drafts';
    const store = new SharePointDiagramStore(
      this.context.spHttpClient,
      this.context.pageContext.web.absoluteUrl,
      libraryTitle,
      this.context.pageContext.user.loginName,
      this.context.pageContext.user.displayName
    );

    ReactDom.render(
      React.createElement(FlowChartEditor, {
        store,
        userDisplayName: this.context.pageContext.user.displayName
      }),
      this.domElement
    );
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [{
        header: { description: 'SharePoint storage settings' },
        groups: [{
          groupName: 'Diagram library',
          groupFields: [
            PropertyPaneTextField('libraryTitle', {
              label: 'Document library title',
              description: 'Create this library on the current site and enable version history.'
            })
          ]
        }]
      }]
    };
  }
}
