/**
 * File management tools for OneDrive and SharePoint.
 * Thin aggregator preserving 100% of the public API across cohesive submodules.
 */

import {
  getFileMetadata,
  handleGetFileMetadata,
  handleListFiles,
  handleSearchFiles,
  listFiles,
  searchFiles,
} from "./read.js";
import {
  downloadFile,
  handleDownloadFile,
  handleUploadFile,
  uploadFile,
} from "./transfer.js";
import {
  copyItem,
  createFolder,
  deleteItem,
  handleCopyItem,
  handleCreateFolder,
  handleDeleteItem,
  handleMoveItem,
  moveItem,
} from "./manage.js";
import { handleShareItem, shareItem } from "./sharing.js";

export {
  listFiles,
  handleListFiles,
  downloadFile,
  handleDownloadFile,
  uploadFile,
  handleUploadFile,
  createFolder,
  handleCreateFolder,
  moveItem,
  handleMoveItem,
  deleteItem,
  handleDeleteItem,
  searchFiles,
  handleSearchFiles,
  getFileMetadata,
  handleGetFileMetadata,
  shareItem,
  handleShareItem,
  copyItem,
  handleCopyItem,
};

// Export all tools and handlers
export const fileTools = [
  listFiles,
  downloadFile,
  uploadFile,
  createFolder,
  moveItem,
  deleteItem,
  searchFiles,
  getFileMetadata,
  shareItem,
  copyItem,
];

export const fileHandlers = {
  list_files: handleListFiles,
  download_file: handleDownloadFile,
  upload_file: handleUploadFile,
  create_folder: handleCreateFolder,
  move_item: handleMoveItem,
  delete_item: handleDeleteItem,
  search_files: handleSearchFiles,
  get_file_metadata: handleGetFileMetadata,
  share_item: handleShareItem,
  copy_item: handleCopyItem,
};
