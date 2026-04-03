declare module 'react-draft-wysiwyg' {
  import { EditorState } from 'draft-js';
  import { ReactNode } from 'react';

  interface EditorProps {
    editorState: EditorState;
    onEditorStateChange: (editorState: EditorState) => void;
    readOnly?: boolean;
    toolbar?: any;
    editorStyle?: React.CSSProperties;
    editorClassName?: string;
    wrapperClassName?: string;
  }

  export const Editor: React.FC<EditorProps>;
}
