/**
 * SharePoint sites, lists, and list item management tools.
 * Thin aggregator preserving 100% of the public API across cohesive submodules.
 */

import {
  discoverSites,
  handleDiscoverSites,
  handleResolveSite,
  resolveSite,
} from "./sites.js";
import {
  getListSchema,
  handleGetListSchema,
  handleListSiteLists,
  listSiteLists,
} from "./lists.js";
import {
  createListItem,
  deleteListItem,
  getListItem,
  handleCreateListItem,
  handleDeleteListItem,
  handleGetListItem,
  handleListItems,
  handleUpdateListItem,
  listItems,
  updateListItem,
} from "./items.js";

export {
  discoverSites,
  handleDiscoverSites,
  resolveSite,
  handleResolveSite,
  listSiteLists,
  handleListSiteLists,
  getListSchema,
  handleGetListSchema,
  listItems,
  handleListItems,
  getListItem,
  handleGetListItem,
  createListItem,
  handleCreateListItem,
  updateListItem,
  handleUpdateListItem,
  deleteListItem,
  handleDeleteListItem,
};

// Export all tools and handlers
export const sharepointTools = [
  discoverSites,
  resolveSite,
  listSiteLists,
  getListSchema,
  listItems,
  getListItem,
  createListItem,
  updateListItem,
  deleteListItem,
];

export const sharepointHandlers = {
  discover_sites: handleDiscoverSites,
  resolve_site: handleResolveSite,
  list_site_lists: handleListSiteLists,
  get_list_schema: handleGetListSchema,
  list_items: handleListItems,
  get_list_item: handleGetListItem,
  create_list_item: handleCreateListItem,
  update_list_item: handleUpdateListItem,
  delete_list_item: handleDeleteListItem,
};
