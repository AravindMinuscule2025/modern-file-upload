import { SPFI } from '@pnp/sp';

export interface IFileListDetails {
  uploadItems: any[];
  propertyItems: any[];
  folderSiteItems: any[];
  sp: SPFI;
  fullSiteUrl: string;
  loadListItems: () => Promise<void>;
  onSelectionChange: (ids: number[]) => void;
  onRenameClick: (item: any) => void;


}
