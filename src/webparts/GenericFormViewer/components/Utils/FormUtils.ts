import { IGenericFormDefinition, IFormField } from '../Types/IGenericForm';

/**
 * Initializes form data with default values from field definitions
 */
export const initializeFormData = (formDefinition: IGenericFormDefinition): Record<string, any> => {
  const formData: Record<string, any> = {};
  
  formDefinition.pages.forEach(page => {
    // Initialize fields in sections
    page.sections.forEach(section => {
      section.fields.forEach((field: IFormField) => {
        if (field.defaultValue !== undefined) {
          formData[field.id] = field.defaultValue;
        }
      });
    });
    
    // Also initialize fields in tabs if present
    if (page.tabs) {
      page.tabs.forEach(tab => {
        tab.sections.forEach(section => {
          section.fields.forEach((field: IFormField) => {
            if (field.defaultValue !== undefined) {
              formData[field.id] = field.defaultValue;
            }
          });
        });
      });
    }
  });

  return formData;
};

/**
 * Merges SharePoint item data with form default values
 */
export const mergeFormDataWithSharePointData = (
  formDefinition: IGenericFormDefinition,
  formData: Record<string, any>,
  itemData: Record<string, any>
): Record<string, any> => {
  const mergedData = { ...formData };
  
  formDefinition.pages.forEach(page => {
    // Merge data for sections and fields
    page.sections.forEach(section => {
      section.fields.forEach((field: IFormField) => {
        const columnName = field.apiName || field.internalName || field.id;
        
        if (itemData.hasOwnProperty(columnName)) {
          mergedData[field.id] = itemData[columnName];
        }
      });
    });
    
    // Also merge data for tab fields if present
    if (page.tabs) {
      page.tabs.forEach(tab => {
        tab.sections.forEach(section => {
          section.fields.forEach((field: IFormField) => {
            const columnName = field.apiName || field.internalName || field.id;
            
            if (itemData.hasOwnProperty(columnName)) {
              mergedData[field.id] = itemData[columnName];
            }
          });
        });
      });
    }
  });

  return mergedData;
};

/**
 * Validates a single form field
 */
export const validateField = (
  field: IFormField,
  value: any,
  formData: Record<string, any>
): string | null => {
  // This would typically call FormSubmissionService.validateField but we're extracting it here for clarity
  return null; // Placeholder - actual validation logic should be implemented based on service
};

/**
 * Validates all fields in the current page
 */
export const validatePageFields = (
  formDefinition: IGenericFormDefinition,
  currentPageIndex: number,
  formData: Record<string, any>
): { [key: string]: string } => {
  const errors: { [key: string]: string } = {};
  const page = formDefinition.pages[currentPageIndex];
  
  // Validate section fields
  page.sections.forEach(section => {
    section.fields.forEach((field: IFormField) => {
      const error = validateField(field, formData[field.id], formData);
      if (error) {
        errors[field.id] = error;
      }
    });
  });

  // Validate tab fields if present
  if (page.tabs) {
    page.tabs.forEach(tab => {
      tab.sections.forEach(section => {
        section.fields.forEach((field: IFormField) => {
          if (field.required && !formData[field.id]) {
            errors[field.id] = `${field.label} is required`;
          }
        });
      });
    });
  }

  return errors;
};
