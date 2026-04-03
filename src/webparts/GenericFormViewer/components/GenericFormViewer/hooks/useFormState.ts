import * as React from 'react';
import { IGenericFormViewerState } from '../../Types/IGenericForm';

export const useFormState = (): [
  IGenericFormViewerState,
  (updates: Partial<IGenericFormViewerState>) => void
] => {
  const [state, setState] = React.useState<IGenericFormViewerState>({
    formDefinition: null,
    formData: {},
    currentPage: 0,
    loading: true,
    error: null,
    loadError: undefined,
    isLoading: false,
    submitted: false,
    validationErrors: {}
  });

  const updateState = (updates: Partial<IGenericFormViewerState>) => {
    setState(prev => ({ ...prev, ...updates }));
  };

  return [state, updateState];
};
