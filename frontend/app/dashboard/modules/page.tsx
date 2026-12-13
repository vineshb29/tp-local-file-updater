"use client";
export const dynamic = "force-static";

import { useModules } from "@/hooks/use-modules";

import Link from "next/link";
import { useMemo, useState } from "react";
import { useRouter } from "next/navigation";

import {
  ArrowLeft,
  BookOpen,
  ClipboardList,
  LucideIcon,
  Search,
  FileText,
  Database,
  Presentation,
  BrainCircuit,
  Mic,
  Sparkles,
} from "lucide-react";

import { Button } from "@/components/ui/button";
import { Card, CardContent, CardDescription, CardFooter, CardHeader, CardTitle } from "@/components/ui/card";
import { Input } from "@/components/ui/input";
import { Badge } from "@/components/ui/badge";
import { Tabs, TabsList, TabsTrigger } from "@/components/ui/tabs";

// --------------------------------------------------
// BRAND BLUE
// --------------------------------------------------
const BLUE = "#2A8FBD";
const blueBg = "bg-[#2A8FBD]";
const blueFg = "text-[#2A8FBD]";
const blueHover = "hover:bg-[#2A8FBD]/90";
const blueSoft = "bg-[#2A8FBD]/10";
const blueRing = "focus-visible:ring-[#2A8FBD]";

// --------------------------------------------------
// MODULE DEFINITIONS
// --------------------------------------------------
type ModuleCategory = "ASSISTANTS" | "GENERATORS" | "KNOWLEDGE";

interface ModuleLink {
  id: string;
  title: string;
  description: string;
  actionLabel: string;
  href: string;
  icon: LucideIcon;
  category: ModuleCategory;
  placeholder?: boolean;
  external?: boolean;
}

const modules: ModuleLink[] = [
  {
    id: "company-brain",
    title: "Tax Chat",
    description: "Conversational tax assistant for quick questions, source exploration, and follow-up drafting.",
    actionLabel: "Open Company Brain",
    href: "/dashboard/modules/company-brain",
    icon: BrainCircuit,
    category: "ASSISTANTS",
  },
  {
    id: "taxjarvis",
    title: "Tax Jarvis",
    description: "Voice-first tax issue engine with live retrieval, source cards, and review boundaries.",
    actionLabel: "Open Tax Jarvis",
    href: "/dashboard/modules/taxjarvis",
    icon: Mic,
    category: "ASSISTANTS",
  },
  {
    id: "reviewer-agent",
    title: "Reviewer / Quality Gate",
    description: "Tax technical review layer for missing facts, weak reasoning, source gaps, and client readiness.",
    actionLabel: "Open Reviewer Agent",
    href: "/dashboard/modules/reviewer-agent",
    icon: FileText,
    category: "ASSISTANTS",
  },
  {
    id: "prompt-generator",
    title: "Prompt Generator",
    description: "Build reusable tax prompts and save them to your account-backed Prompt Library.",
    actionLabel: "Open Prompt Generator",
    href: "/dashboard/modules/prompt-generator",
    icon: Sparkles,
    category: "GENERATORS",
  },
  {
    id: "tax-memo",
    title: "Tax Memo Builder",
    description: "Generate Company-style tax memos through structured intake, source discipline, and a quality loop.",
    actionLabel: "Open Tax Memo Builder",
    href: "/dashboard/modules/tax-memo",
    icon: FileText,
    category: "GENERATORS",
  },
  {
    id: "slide-generator",
    title: "Presentation Builder",
    description: "Create tax presentations with audience intake, storyline planning, quality checks, and PPTX export.",
    actionLabel: "Open Presentation Builder",
    href: "/dashboard/modules/slide-generator",
    icon: Presentation,
    category: "GENERATORS",
  },
  {
    id: "transfer-pricing",
    title: "Transfer Pricing Tool",
    description: "Fill placeholder-based transfer-pricing DOCX/PPTX templates with reviewed variables.",
    actionLabel: "Open Transfer Pricing Tool",
    href: "/dashboard/modules/transfer-pricing",
    icon: FileText,
    category: "GENERATORS",
  },
  {
    id: "local-file-updater",
    title: "Local File Updater",
    description: "Roll forward prior-year local files and re-invoicing profiles with refreshed variables.",
    actionLabel: "Open Local File Updater",
    href: "/dashboard/modules/local-file-updater",
    icon: FileText,
    category: "GENERATORS",
  },
  {
    id: "knowledge-hub",
    title: "Knowledge Hub / Source Library",
    description: "Upload, classify, and activate tax sources with tax-specific metadata for grounded retrieval.",
    actionLabel: "Open Knowledge Hub",
    href: "/dashboard/modules/knowledge-hub",
    icon: Database,
    category: "KNOWLEDGE",
  },
  {
    id: "fixed-prompts",
    title: "Prompt Library",
    description: "Run curated prompts directly in Company Brain.",
    actionLabel: "Open Prompt Library",
    href: "/dashboard/modules/fixed-prompts",
    icon: BookOpen,
    category: "KNOWLEDGE",
  },
];

// --------------------------------------------------
// COMPONENT
// --------------------------------------------------
export default function ModulesPage() {
  const router = useRouter();
  const { isModuleVisible } = useModules();
  const [query, setQuery] = useState("");
  const [selectedCategory, setSelectedCategory] = useState<"ALL" | ModuleCategory>("ALL");

  const categories = [
    { id: "ALL", name: "All Modules", icon: ClipboardList },
    { id: "ASSISTANTS", name: "Assistants", icon: BrainCircuit },
    { id: "GENERATORS", name: "Generators", icon: Presentation },
    { id: "KNOWLEDGE", name: "Knowledge", icon: Database },
  ];

  const filteredModules = useMemo(() => {
    const search = query.trim().toLowerCase();
    return modules.filter((m) => {
      // Product-mode gate: hide modules not allowed in this deployment
      if (!isModuleVisible(m.id)) return false;
      const matchesSearch =
        !search || m.title.toLowerCase().includes(search) || m.description.toLowerCase().includes(search);
      const matchesCat = selectedCategory === "ALL" || m.category === selectedCategory;
      return matchesSearch && matchesCat;
    });
  }, [query, selectedCategory, isModuleVisible]);

  return (
    <div className="min-h-screen bg-background">
      {/* -------------------------------- HEADER -------------------------------- */}
      <header className="border-b bg-card">
        <div className="container mx-auto px-6 py-4">
          <div className="flex flex-col md:flex-row items-center justify-between gap-4">
            <div className="flex items-center gap-3">
              <ClipboardList className="h-8 w-8" style={{ color: BLUE }} />
              <div>
                <h1 className="text-2xl font-bold">Applications</h1>
                <p className="text-sm text-muted-foreground">Launch the tools you need to deliver for clients.</p>
              </div>
            </div>
          </div>
        </div>
      </header>

      {/* -------------------------------- MAIN -------------------------------- */}
      <main className="container mx-auto px-6 py-8 space-y-8">
        {/* Back + Search */}
        <div className="flex flex-col md:flex-row items-center justify-between gap-4">
          <Button
            variant="outline"
            size="sm"
            className={blueFg}
            onClick={() => router.push("/dashboard/modules/company-brain")}
          >
            <ArrowLeft className="mr-2 h-4 w-4" /> Back to Company Brain
          </Button>

          <div className="relative w-full md:w-80">
            <Search className="absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-muted-foreground" />
            <Input
              className={`pl-10 ${blueRing}`}
              placeholder="Search tools by name or description..."
              value={query}
              onChange={(e) => setQuery(e.target.value)}
            />
          </div>
        </div>

        {/* ----------------------------- TABS ----------------------------- */}
        <Tabs
          value={selectedCategory}
          onValueChange={(value) => setSelectedCategory(value as "ALL" | ModuleCategory)}
        >
          <TabsList className="grid grid-cols-2 md:grid-cols-4 gap-2 w-full">
            {categories.map((cat) => {
              const Icon = cat.icon;
              return (
                <TabsTrigger
                  key={cat.id}
                  value={cat.id}
                  className={`
                    flex items-center gap-2 bg-transparent
                    data-[state=active]:bg-transparent
                    data-[state=active]:text-[#2A8FBD]
                    data-[state=active]:border-b-2
                    data-[state=active]:border-[#2A8FBD]
                    data-[state=active]:shadow-none
                    focus-visible:ring-0
                  `}
                >
                  <Icon className="h-4 w-4" />
                  <span className="hidden sm:inline">{cat.name}</span>
                </TabsTrigger>
              );
            })}
          </TabsList>
        </Tabs>

        {/* Count */}
        <div className="flex flex-col md:flex-row items-center justify-between gap-4">
          <p className="text-muted-foreground">
            Showing {filteredModules.length} of {modules.length} modules
          </p>

        </div>

        {/* --------------------------- MODULE GRID --------------------------- */}
        <section className="grid gap-6 md:grid-cols-2 xl:grid-cols-3">
          {filteredModules.map((m) => (
            <Card key={m.id} className="flex flex-col border border-border/70 hover:shadow-lg transition-shadow">
              <CardHeader className="flex flex-row items-start gap-4 pb-4">
                <div className={`rounded-md ${blueSoft} p-3`}>
                  <m.icon className={`h-6 w-6 ${blueFg} ${m.placeholder ? "animate-pulse" : ""}`} />
                </div>

                <div className="space-y-1">
                  <div className="flex items-center gap-2">
                    <CardTitle>{m.title}</CardTitle>

                    <Badge
                      variant="secondary"
                      className="capitalize text-white"
                      style={{ backgroundColor: BLUE }}
                    >
                      {m.category}
                    </Badge>
                  </div>

                  <CardDescription>{m.description}</CardDescription>
                </div>
              </CardHeader>

              <CardContent className="text-sm text-muted-foreground">
                Please click the button below to open this tool.
              </CardContent>

              <CardFooter className="mt-auto">
                {m.placeholder ? (
                  <Button className="w-full" variant="outline" disabled>
                    {m.actionLabel}
                  </Button>
                ) : (
                  <Button className={`w-full ${blueBg} text-white ${blueHover}`} asChild>
                    {m.external ? (
                      <a href={m.href} target="_blank" rel="noreferrer">
                        {m.actionLabel}
                      </a>
                    ) : (
                      <Link href={m.href} prefetch={false}>
                        {m.actionLabel}
                      </Link>
                    )}
                  </Button>
                )}
              </CardFooter>
            </Card>
          ))}

          {/* Empty */}
          {filteredModules.length === 0 && (
            <div className="col-span-full flex flex-col items-center justify-center rounded-lg border border-dashed border-border/70 p-12 text-center">
              <ClipboardList className="mb-4 h-10 w-10 text-muted-foreground" />
              <h2 className="text-lg font-semibold">No tools match your search</h2>
              <p className="text-sm text-muted-foreground">
                Try adjusting your search or switching categories.
              </p>
            </div>
          )}
        </section>
      </main>
    </div>
  );
}
