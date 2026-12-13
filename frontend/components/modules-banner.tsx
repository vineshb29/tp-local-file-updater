"use client";

import type { LucideIcon } from "lucide-react";
import {
  ArrowLeft,
  AppWindow,
  BookOpen,
  Brain,
  Database,
  FileText,
  Mic,
  Presentation,
  Sparkles,
} from "lucide-react";

import { Button } from "@/components/ui/button";

export type BannerAction = {
  key: string;
  label: string;
  onClick: () => void;
  disabled?: boolean;
  emphasis?: "primary" | "secondary";
};

type BannerConfig = {
  title: string;
  subtitle: string;
  icon: LucideIcon;
};

type ModulesBannerProps = {
  pathname: string;
  actions: BannerAction[];
};

const isBackActionLabel = (label: string) =>
  /\bback\b/i.test(label) ||
  /\bapplications\b/i.test(label) ||
  /\bmodules\b/i.test(label);

const getBackActionLabel = (label: string) => {
  if (/\bapplications\b/i.test(label) || /\bmodules\b/i.test(label)) {
    return "Applications";
  }
  return label.replace(/^back to\s+/i, "").trim() || "Back";
};

const BANNER_BY_PREFIX: Array<{ prefix: string; config: BannerConfig }> = [
  {
    prefix: "/dashboard/modules/company-brain",
    config: {
      title: "Company Brain",
      subtitle:
        "An AI solution trained on Company's internal knowledge base, legal frameworks, and relevant market intelligence - designed to think and reason like a Company consultant.",
      icon: Brain,
    },
  },
  {
    prefix: "/dashboard/modules/taxjarvis",
    config: {
      title: "Tax Jarvis",
      subtitle:
        "Voice-first tax issue engine with live retrieval, source cards, and review boundaries.",
      icon: Mic,
    },
  },
  {
    prefix: "/dashboard/modules/prompt-generator",
    config: {
      title: "Prompt Generator",
      subtitle: "Create reusable tax prompts and save them to your account-backed Prompt Library.",
      icon: Sparkles,
    },
  },
  {
    prefix: "/dashboard/modules/reviewer-agent",
    config: {
      title: "Reviewer Agent",
      subtitle:
        "Review PDFs, DOCX, and PPTX with structured findings and evidence checks.",
      icon: FileText,
    },
  },
  {
    prefix: "/dashboard/modules/tax-memo",
    config: {
      title: "Tax Memo Builder",
      subtitle:
        "Generate Company-style tax memos through structured tax intake, source discipline, and a self-checking quality loop.",
      icon: FileText,
    },
  },
  {
    prefix: "/dashboard/modules/slide-generator",
    config: {
      title: "Presentation Builder",
      subtitle:
        "Create tax presentations with structured intake, storyline planning, quality checks, and PPTX export.",
      icon: Presentation,
    },
  },
  {
    prefix: "/dashboard/modules/local-file-updater",
    config: {
      title: "Local File Updater",
      subtitle:
        "Roll forward prior-year local files and re-invoicing profiles with refreshed variables.",
      icon: FileText,
    },
  },
  {
    prefix: "/dashboard/modules/knowledge-hub",
    config: {
      title: "Knowledge Hub",
      subtitle:
        "Browse and query indexed institutional knowledge with grounded responses.",
      icon: Database,
    },
  },
  {
    prefix: "/dashboard/modules/fixed-prompts",
    config: {
      title: "Prompt Library",
      subtitle:
        "Use curated prompts and templates to speed up recurring advisory work.",
      icon: BookOpen,
    },
  },
];

const toTitleCase = (value: string) =>
  value
    .split("-")
    .filter(Boolean)
    .map((part) => part.charAt(0).toUpperCase() + part.slice(1))
    .join(" ");

export function shouldRenderModulesBanner(pathname: string) {
  return (
    pathname.startsWith("/dashboard/modules") &&
    pathname !== "/dashboard/modules" &&
    !pathname.startsWith("/dashboard/modules/company-brain")
  );
}

export function resolveBannerConfig(pathname: string): BannerConfig {
  const matched = BANNER_BY_PREFIX.find((item) =>
    pathname.startsWith(item.prefix),
  );

  if (matched) {
    return matched.config;
  }

  const moduleSlug = pathname.split("/").filter(Boolean)[2];
  if (!moduleSlug) {
    return {
      title: "Module Workspace",
      subtitle: "Focused workspace for this module.",
      icon: AppWindow,
    };
  }

  return {
    title: toTitleCase(moduleSlug),
    subtitle: "Focused workspace for this module.",
    icon: AppWindow,
  };
}

export default function ModulesBanner({ pathname, actions }: ModulesBannerProps) {
  const banner = resolveBannerConfig(pathname);
  const Icon = banner.icon;
  const navigationAction = actions.find((action) => isBackActionLabel(action.label));
  const utilityActions = actions.filter(
    (action) => action.key !== navigationAction?.key,
  );

  return (
    <section className="overflow-hidden rounded-2xl border border-slate-200 bg-background text-foreground shadow-sm">
      <div className="h-1 w-full bg-sky-500" />
      <div className="px-4 py-3 md:px-5">
        <div className="flex flex-col gap-3 md:flex-row md:items-start md:justify-between">
          <div className="min-w-0 flex-1">
            {navigationAction ? (
              <Button
                type="button"
                variant="ghost"
                size="sm"
                disabled={navigationAction.disabled}
                onClick={navigationAction.onClick}
                className="-ml-1 mb-1 h-7 px-2 text-xs text-slate-500 hover:text-slate-900"
              >
                <ArrowLeft className="mr-1.5 h-3.5 w-3.5" />
                {getBackActionLabel(navigationAction.label)}
              </Button>
            ) : null}

            <div className="flex min-w-0 items-start gap-3">
              <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-sky-500/10 ring-2 ring-sky-500/20">
                <Icon className="h-5 w-5 text-sky-600" />
              </div>
              <div className="min-w-0 flex-1">
                <div className="truncate text-base font-semibold text-foreground md:text-lg">
                  {banner.title}
                </div>
                <p className="text-xs text-foreground/70">{banner.subtitle}</p>
              </div>
            </div>
          </div>

          {utilityActions.length > 0 ? (
            <div className="flex flex-wrap items-center gap-2 md:max-w-[55%] md:justify-end">
              {utilityActions.map((action) => (
                <Button
                  key={action.key}
                  type="button"
                  size="sm"
                  variant={action.emphasis === "primary" ? "default" : "outline"}
                  disabled={action.disabled}
                  onClick={action.onClick}
                  className="h-8"
                >
                  {action.label}
                </Button>
              ))}
            </div>
          ) : null}
        </div>
      </div>
    </section>
  );
}
