/**
 * Type-check-only declaration of the MSCRM library symbol.
 *
 * In a bound project, `MSCRM` is the shared library pinned in
 * appsscript.json (userSymbol "MSCRM"); its functions are the
 * globals defined in next/library/*.js. This file lives outside
 * the clasp folders, so it is never pushed to Apps Script — it
 * only lets tsc check the bound wrappers in next/template/
 * against the real library signatures. Add a line here when a
 * bound wrapper starts calling another library function.
 */
declare const MSCRM: {
  authorizeScopes: typeof authorizeScopes;
  compileLeads: typeof compileLeads;
  connectFeeder: typeof connectFeeder;
  createSheetFromTemplate: typeof createSheetFromTemplate;
  feederStatus: typeof feederStatus;
  filterBrandPage: typeof filterBrandPage;
  getHeaderMappingState: typeof getHeaderMappingState;
  getQueue: typeof getQueue;
  getSettings: typeof getSettings;
  setSetting: typeof setSetting;
  handleBrandPageEdit: typeof handleBrandPageEdit;
  takeTickedLeads: typeof takeTickedLeads;
  addSourceSheet: typeof addSourceSheet;
  handleDashboardFormEdit: typeof handleDashboardFormEdit;
  logCallTime: typeof logCallTime;
  createEmailTemplateFiles: typeof createEmailTemplateFiles;
  getEmailDialogueState: typeof getEmailDialogueState;
  getTemplateDesignerState: typeof getTemplateDesignerState;
  buildTemplateHtml: typeof buildTemplateHtml;
  createTemplateFromLayout: typeof createTemplateFromLayout;
  getTemplateImages: typeof getTemplateImages;
  listDriveImages: typeof listDriveImages;
  uploadPastedImage: typeof uploadPastedImage;
  buildFooterHtml: typeof buildFooterHtml;
  saveFooterDesign: typeof saveFooterDesign;
  getFooterDesign: typeof getFooterDesign;
  removeTemplateImage: typeof removeTemplateImage;
  listAliases: typeof listAliases;
  prepareEmail: typeof prepareEmail;
  prepareFeeder: typeof prepareFeeder;
  prepareWorking: typeof prepareWorking;
  getTodayState: typeof getTodayState;
  queueClient: typeof queueClient;
  updateClientNextStep: typeof updateClientNextStep;
  warmCaches: typeof warmCaches;
  rebuildDashboardForm: typeof rebuildDashboardForm;
  regenerateBrandPages: typeof regenerateBrandPages;
  runSetup: typeof runSetup;
  saveHeaderMappings: typeof saveHeaderMappings;
  saveOutcome: typeof saveOutcome;
  sendEmail: typeof sendEmail;
  saveTemplateEdits: typeof saveTemplateEdits;
  updateToBlueprint: typeof updateToBlueprint;
  ensureWelcomeSheet: typeof ensureWelcomeSheet;
  setTabVisibilityForFirstRun: typeof setTabVisibilityForFirstRun;
  hasConnectedFeeder: typeof hasConnectedFeeder;
  listConnectedFeeders: typeof listConnectedFeeders;
  disconnectFeeder: typeof disconnectFeeder;
  disconnectAllFeeders: typeof disconnectAllFeeders;
  clearPersonalSettings: typeof clearPersonalSettings;
  saveYourDetails: typeof saveYourDetails;
  listCallToActions: typeof listCallToActions;
  saveCallToAction: typeof saveCallToAction;
  deleteCallToAction: typeof deleteCallToAction;
  getCallToActionState: typeof getCallToActionState;
  getTemplateForEdit: typeof getTemplateForEdit;
  templateTitlesFor: typeof templateTitlesFor;
  getInfoSelection: typeof getInfoSelection;
  getSendEditorState: typeof getSendEditorState;
  getSettingsDialogueState: typeof getSettingsDialogueState;
  saveSettingsDialogue: typeof saveSettingsDialogue;
};
