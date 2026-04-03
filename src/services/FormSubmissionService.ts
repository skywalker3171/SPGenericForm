import { sp } from "@pnp/sp/presets/all";
 import { IFormResponse, IFormField, IGenericFormDefinition } from "../webparts/GenericFormViewer/components/Types/IGenericForm"
  
  export class FormSubmissionService {
  
  /**
   * Submits form data to a SharePoint list.
   * If itemId is provided, updates the existing item; otherwise creates a new item.
   *
   * @param listName - The name of the SharePoint list
   * @param formData - The form response data
   * @param formDefinition - The form definition structure
   * @param itemId - Optional item ID for updating an existing item
   */
  public static async submitToSharePointList(
    listName: string,
    formData: IFormResponse,
    formDefinition: IGenericFormDefinition,
    itemId?: number
  ): Promise<void> {
    try {
      const itemData = this.mapFormDataToSharePointColumns(formData, formDefinition);
      console.log('=== FORM SUBMISSION DEBUG ===');
      console.log('Raw form data:', formData);
      console.log('Mapped item data for SharePoint:', itemData);
      console.log('Target list:', listName);
      console.log('Item ID (if updating):', itemId);
      
      if (itemId) {
        // Update existing item
        console.log(`Updating existing item with ID: ${itemId}`);
        const result = await sp.web.lists
          .getByTitle(listName)
          .items
          .getById(itemId)
          .update(itemData);
        console.log('Update result:', result);
        console.log('✓ Item updated successfully');
      } else {
        // Create new item
        console.log('Creating new item');
        const result = await sp.web.lists
          .getByTitle(listName)
          .items
          .add(itemData);
        console.log('Add result:', result);
        console.log('✓ Item created successfully');
      }
      
      console.log('=== SUBMISSION COMPLETE ===');
      
    } catch (error) {
      console.error("=== SUBMISSION ERROR ===");
      console.error("Error details:", error);
      console.error("Error message:", error.message);
      console.error("Error stack:", error.stack);
      throw new Error("Failed to submit form: " + error.message);
    }
  }

  /**
   * Maps form data to SharePoint column format based on field types
   */
  private static mapFormDataToSharePointColumns(
    formData: IFormResponse, 
    formDefinition: IGenericFormDefinition
  ): any {
    const itemData: any = {};
    
    // Get all fields from the form definition
    const allFields = this.getAllFields(formDefinition);
    
    // Map each field to its SharePoint column equivalent
    allFields.forEach((field: IFormField) => {
      const value = formData[field.id];
      
      // Skip if no value and not required
      if (value === undefined || value === null || value === '') {
        return;
      }

      // Use internalName if provided, otherwise use the field id
      const columnName = field.internalName || field.id;
      
      // Map based on field type
      switch (field.type) {
        case 'text':
        case 'email':
        case 'url':
        case 'multiline':
          itemData[columnName] = value;
          break;

        case 'number':
          itemData[columnName] = parseFloat(value);
          break;

        case 'boolean':
          itemData[columnName] = Boolean(value);
          break;

        case 'date':
          itemData[columnName] = new Date(value);
          break;

        case 'choice':
          itemData[columnName] = value;
          break;

        case 'multichoice':
          // Multi-choice fields expect an array of strings
          itemData[columnName] = Array.isArray(value) ? value : [value];
          break;

        case 'person':
          // People picker returns array of users
          if (Array.isArray(value) && value.length > 0) {
            // For single person field
            if (!field.multiSelect) {
              itemData[`${columnName}Id`] = value[0].id || value[0].Id;
            } else {
              // For multi-person field
              itemData[`${columnName}Id`] = {
                results: value.map((person: any) => person.id || person.Id)
              };
            }
          }
          break;

        default:
          // For any unknown types, try to store as string
          itemData[columnName] = String(value);
          break;
      }
    });

    // If no Title was set, create a default one
    if (!itemData.Title) {
      itemData.Title = `Form Response - ${new Date().toLocaleString()}`;
    }

    return itemData;
  }

  /**
   * Extract all fields from the form definition
   */
  private static getAllFields(formDefinition: IGenericFormDefinition): IFormField[] {
    const fields: IFormField[] = [];
    
    formDefinition.pages.forEach(page => {
      page.sections.forEach(section => {
        section.fields.forEach((field: IFormField) => {
          fields.push(field);
        });
      });
    });

    formDefinition.pages.forEach(page => {
      page.tabs?.forEach(tab => {
        tab.sections.forEach(section => {
          section.fields.forEach((field: IFormField) => {
            fields.push(field);
          });
        });
      });
    });
    
    return fields;
  }

  public static validateField(field: any, value: any): string | null {
    if (field.required && (!value || value.length === 0)) {
      return `${field.label} is required`;
    }

    if (field.type === 'email' && value) {
      const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
      if (!emailRegex.test(value)) {
        return 'Please enter a valid email address';
      }
    }

    if (field.type === 'number' && value) {
      if (isNaN(value)) {
        return 'Please enter a valid number';
      }
    }

    return null;
  }
}