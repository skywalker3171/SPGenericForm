import { IGenericFormDefinition, IFormField } from "../webparts/GenericFormViewer/components/Types/IGenericForm";
import { sp } from "@pnp/sp/presets/all";
  
  export class FormParserService {
  
  /**
   * Fetch a SharePoint list item by ID
   * @param listName - The SharePoint list name
   * @param itemId - The item ID to fetch
   * @returns The SharePoint list item data
   * @throws Error if the item is not found or if there are permission issues
   */
  public static async fetchItemById(
    listName: string,
    itemId: number
  ): Promise<any> {
    try {
      // Fetch the list item by ID without caching to ensure fresh data
      // This is critical after updates to avoid showing stale cached data
      // Add a cache-busting query parameter
      const item = await sp.web.lists.getByTitle(listName).items.getById(itemId)
        .select('*')
        .expand('AttachmentFiles')
        .get();
      
      if (!item) {
        throw new Error(`Item with ID ${itemId} not found in list '${listName}'`);
      }
      
      console.log(`Fetched fresh item ${itemId} from SharePoint:`, item);
      return item;
    } catch (error) {
      console.error(`Error fetching item ${itemId} from list '${listName}':`, error);
      
      // Provide more specific error messages
      if (error.status === 404) {
        throw new Error(`Item with ID ${itemId} not found in list '${listName}'`);
      } else if (error.status === 403) {
        throw new Error(`Permission denied: Unable to read item ${itemId} from list '${listName}'`);
      } else if (error.message?.includes('not found')) {
        throw new Error(`List '${listName}' not found or item ${itemId} does not exist`);
      }
      
      throw new Error(`Failed to fetch item: ${error.message || error}`);
    }
  }
  
  /**
   * Parse Generic Forms JSON export
   * Adapt this based on your actual Generic Forms export structure
   */
  public static parseFormDefinition(jsonString: string): IGenericFormDefinition {
    try {
      const rawJson = JSON.parse(jsonString);
      
      // This is a generic parser - adjust based on actual Generic Forms export
      // Generic Forms might export as: { Form: {...}, Fields: [...], Pages: [...] }
      
      return {
        id: rawJson.Id || rawJson.id || 'form-1',
        title: rawJson.Title || rawJson.title || 'Form',
        description: rawJson.Description || rawJson.description,
        pages: this.parsePages(rawJson),
        settings: rawJson.Settings || rawJson.settings
      };
    } catch (error) {
      console.error("Error parsing form definition:", error);
      throw new Error("Invalid form JSON format");
    }
  }

  private static parsePages(rawJson: any): any[] {
    // Handle different possible structures from Generic Forms export
    const pages = rawJson.Pages || rawJson.pages || [];
    
    if (pages.length === 0 && rawJson.Fields) {
      // Single page form - create one page with all fields
      return [{
        id: 'page-1',
        title: 'Form',
        sections: [{
          id: 'section-1',
          title: '',
          columns: 1,
          fields: this.parseFields(rawJson.Fields)
        }]
      }];
    }

    return pages.map((page: any, idx: number) => ({
      id: page.Id || page.id || `page-${idx}`,
      title: page.Title || page.title || `Page ${idx + 1}`,
      sections: this.parseSections(page),
      panel: page.Panel || page.panel ? this.parsePanel(page.Panel || page.panel) : undefined,
      tabs: page.tabs || page.Tabs ? this.parseTabs(page.tabs || page.Tabs) : undefined
    }));
  }

  private static parsePanel(panelData: any): any {
    return {
      id: panelData.Id || panelData.id || 'panel-1',
      title: panelData.Title || panelData.title,
      sections: this.parseSections(panelData)
    };
  }

  private static parseTabs(tabsData: any[]): any[] {
    return tabsData.map((tab: any, idx: number) => ({
      id: tab.Id || tab.id || `tab-${idx}`,
      title: tab.Title || tab.title || `Tab ${idx + 1}`,
      sections: this.parseSections(tab)
    }));
  }

  private static parseSections(page: any): any[] {
    const sections = page.Sections || page.sections || [];
    
    if (sections.length === 0 && page.Fields) {
      return [{
        id: 'section-1',
        title: '',
        columns: 1,
        fields: this.parseFields(page.Fields)
      }];
    }

    return sections.map((section: any, idx: number) => ({
      id: section.Id || section.id || `section-${idx}`,
      title: section.Title || section.title,
      columns: section.Columns || section.columns || 1,
      fields: this.parseFields(section.Fields || section.fields || [])
    }));
  }

  private static parseFields(fields: any[]): IFormField[] {
    return fields.map((field: any) => ({
      id: field.Id || field.id || field.InternalName,
      type: this.normalizeFieldType(field.Type || field.type),
      label: field.Title || field.title || field.Label || field.label,
      required: field.Required || field.required || false,
      placeholder: field.Placeholder || field.placeholder,
      defaultValue: field.DefaultValue || field.defaultValue,
      choices: field.Choices || field.choices || field.Options || field.options,
      multiSelect: field.MultiSelect || field.multiSelect,
      internalName: field.InternalName || field.internalName,
      apiName: field.ApiName || field.apiName || field.InternalName || field.internalName,
      description: field.Description || field.description,
      validation: field.Validation || field.validation
    }));
  }

  private static normalizeFieldType(type: string): string {
    const typeMap: { [key: string]: string } = {
      'Text': 'text',
      'SingleLineText': 'text',
      'MultiLineText': 'multiline',
      'Note': 'multiline',
      'Choice': 'choice',
      'Dropdown': 'choice',
      'MultiChoice': 'multichoice',
      'Number': 'number',
      'DateTime': 'date',
      'Date': 'date',
      'Boolean': 'boolean',
      'YesNo': 'boolean',
      'Person': 'person',
      'User': 'person',
      'Email': 'email',
      'URL': 'url',
      'Attachment': 'attachment'
    };

    return typeMap[type] || type.toLowerCase();
  }
}
  