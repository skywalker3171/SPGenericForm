import * as React from 'react';

export const useFieldHandlers = (state: any, updateState: any) => {
  
  const handleFieldChange = React.useCallback((fieldId: string, value: any): void => {
    // Clear any validation error for this field when it's changed
    const { [fieldId]: removed, ...remainingErrors } = state.validationErrors || {};
    
    // Update the form data with the new value
    const newFormData = {
      ...state.formData,
      [fieldId]: value
    };
    
    updateState({
      formData: newFormData,
      validationErrors: remainingErrors
    });
  }, [state, updateState]);

  const validateCurrentPage = React.useCallback((): boolean => {
    // Placeholder - actual implementation will be in FormUtils when available
    // For now, just returning true to avoid compilation errors
    return true;
  }, []);

  return {
    handleFieldChange,
    validateCurrentPage
  };
};
