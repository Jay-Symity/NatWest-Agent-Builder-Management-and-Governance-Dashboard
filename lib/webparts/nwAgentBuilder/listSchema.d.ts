export type ColumnType = 'Text' | 'Note' | 'Number' | 'DateTime' | 'Boolean' | 'Choice' | 'User';
/** sync = written by every sync; create = written only when the item is created; human = never written by the sync. */
export type ColumnOwner = 'sync' | 'create' | 'human';
export type ListKey = 'register' | 'actions' | 'history' | 'readiness';
export interface ColumnSpec {
    name: string;
    title: string;
    type: ColumnType;
    owner: ColumnOwner;
    view: boolean;
    indexed: boolean;
    unique: boolean;
    dateOnly: boolean;
    required?: boolean;
    choices?: string[];
    default?: string;
    editorChoices?: string[];
    governanceVisible?: boolean;
    section?: string;
}
export interface ListSpec {
    key: ListKey;
    defaultTitle: string;
    titleLabel: string;
    description: string;
    columns: ColumnSpec[];
}
export declare const REGISTER_LIST_SPEC: ListSpec;
export declare const ACTIONS_LIST_SPEC: ListSpec;
export declare const HISTORY_LIST_SPEC: ListSpec;
export declare const READINESS_LIST_SPEC: ListSpec;
export declare const LIST_SPECS: ListSpec[];
//# sourceMappingURL=listSchema.d.ts.map