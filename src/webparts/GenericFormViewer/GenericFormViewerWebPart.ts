import * as React from 'react';
  import * as ReactDom from 'react-dom';
  import { Version } from '@microsoft/sp-core-library';
  import {
    IPropertyPaneConfiguration,
    PropertyPaneTextField,
    PropertyPaneToggle
  } from '@microsoft/sp-property-pane';
  import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
  import { sp } from "@pnp/sp/presets/all";
  import GenericFormViewer from './components/GenericFormViewer/GenericFormViewer';
  import { IGenericFormViewerProps } from './components/GenericFormViewer/IGenericFormViewerProps';
  
  export interface IGenericFormViewerWebPartProps {
    formJson: string;
    readOnly: boolean;
    showSubmit: boolean;
    listName: string;
    itemId?: number;
  }

export default class GenericFormViewerWebPart extends BaseClientSideWebPart<IGenericFormViewerWebPartProps> {

  protected onInit(): Promise<void> {
    return super.onInit().then(_ => {
      sp.setup({
        spfxContext: this.context as any
      });
    });
  }

  public render(): void {
    // Parse URL parameters to check for ID override
    const urlParams = new URLSearchParams(window.location.search);
    let effectiveItemId = this.properties.itemId;
    
    // Try multiple methods to get the ID parameter
    // Method 1: Standard query string
    let urlId = urlParams.get('recID') || urlParams.get('recid') || urlParams.get('recId');
    
    // Method 2: Check hash fragment (SharePoint modern pages)
    if (!urlId && window.location.hash) {
      const hashParams = new URLSearchParams(window.location.hash.split('?')[1]);
      urlId = hashParams.get('recID') || hashParams.get('recid') || hashParams.get('recId');
    }

    // Method 3: Check full URL including hash
    if (!urlId) {
      const fullUrl = window.location.href;
      const idMatch = fullUrl.match(/[?&]recID=(\d+)/i);
      if (idMatch) {
        urlId = idMatch[1];
      }
    }
  
    console.log('Full URL:', window.location.href);
    console.log('Search params:', window.location.search);
    console.log('Hash:', window.location.hash);
    console.log('Found urlId:', urlId);

    if (urlId) {
      const parsedId = parseInt(urlId, 10);
      if (!isNaN(parsedId) && parsedId > 0) {
        effectiveItemId = parsedId;
        console.log(`Using ID from URL parameter: ${effectiveItemId}`);
      } else {
        console.warn(`Invalid ID parameter in URL: "${urlId}". Using webpart property value instead.`);
      }
    }

    const element: React.ReactElement<IGenericFormViewerProps> = React.createElement(
      GenericFormViewer,
      {
        formJson: this.properties.formJson,
        readOnly: this.properties.readOnly || false,
        showSubmit: this.properties.showSubmit !== false,
        context: this.context,
        displayMode: this.displayMode,
        sourceList: this.properties.listName,
        itemId: effectiveItemId,
        onSubmit: async (data) => {
          console.log("Form submitted:", data);
          
          // Validate that listName is configured before attempting submission
          if (!this.properties.listName) {
            const errorMessage = "List Name is not configured. Please configure the List Name in the web part properties before submitting.";
            console.error(errorMessage);
            throw new Error(errorMessage);
          }

          if (!this.properties.formJson) {
            const errorMessage = "Form JSON is not configured. Please configure the form in the web part properties.";
            console.error(errorMessage);
            throw new Error(errorMessage);
          }
          
          // Save to SharePoint list
          try {
            const { FormSubmissionService } = await import(/* webpackChunkName: 'FormSubmissionService' */ '../../services/FormSubmissionService');
            const { FormParserService } = await import(/* webpackChunkName: 'FormParserService' */ '../../services/FormParserService');
            const formDefinition = FormParserService.parseFormDefinition(this.properties.formJson);
            
            console.log(`Submitting to list: '${this.properties.listName}'`);
            
            await FormSubmissionService.submitToSharePointList(
              this.properties.listName,
              data,
              formDefinition,
              effectiveItemId // Pass the itemId for update operations
            );
            
            console.log("Form submitted successfully to SharePoint");
          } catch (error) {
            console.error("Error submitting form:", error);
            throw error;
          }
        }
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
            description: "Configure your Generic Form Viewer"
          },
          groups: [
            {
              groupName: "Form Settings",
              groupFields: [
                PropertyPaneTextField('formJson', {
                  label: 'Form JSON',
                  description: 'Paste the exported Generic Forms JSON here',
                  multiline: true,
                  rows: 10
                }),
                PropertyPaneToggle('readOnly', {
                  label: 'Read Only Mode',
                  onText: 'Yes',
                  offText: 'No'
                }),
                PropertyPaneToggle('showSubmit', {
                  label: 'Show Submit Button',
                  onText: 'Yes',
                  offText: 'No'
                })
              ]
            },
            {
              groupName: "SharePoint List",
              groupFields: [
                PropertyPaneTextField('listName', {
                  label: 'List Name',
                  description: 'SharePoint list name for reading and writing form data (Required)',
                  placeholder: 'Enter list name...'
                }),
                PropertyPaneTextField('itemId', {
                  label: 'Item ID',
                  description: 'ID of the item to load (leave empty for new form, or use ?ID=# in URL)',
                  placeholder: 'Leave empty for new item'
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
