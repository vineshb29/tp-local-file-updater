export type ProductFamily = "tax-velocity" | "client-intelligence" | "shared";

export interface ModuleDefinition {
  id: string;
  title: string;
  path: string;
  family: ProductFamily;
  icon?: string;
}

export const MODULE_REGISTRY: ModuleDefinition[] = [
  // Company TaxVelocity Modules
  { id: "company-brain", title: "Company Brain", path: "/dashboard/modules/company-brain", family: "tax-velocity" },
  { id: "taxjarvis", title: "Tax Jarvis", path: "/dashboard/modules/taxjarvis", family: "tax-velocity" },
  { id: "prompt-generator", title: "Prompt Generator", path: "/dashboard/modules/prompt-generator", family: "tax-velocity" },
  { id: "reviewer-agent", title: "Reviewer Agent", path: "/dashboard/modules/reviewer-agent", family: "tax-velocity" },
  { id: "tax-memo", title: "Tax Memo Builder", path: "/dashboard/modules/tax-memo", family: "tax-velocity" },
  { id: "slide-generator", title: "Presentation Builder", path: "/dashboard/modules/slide-generator", family: "tax-velocity" },
  { id: "local-file-updater", title: "Local File Updater", path: "/dashboard/modules/local-file-updater", family: "tax-velocity" },
  { id: "knowledge-hub", title: "Knowledge Hub", path: "/dashboard/modules/knowledge-hub", family: "tax-velocity" },
  { id: "fixed-prompts", title: "Prompt Library", path: "/dashboard/modules/fixed-prompts", family: "tax-velocity" },
];


