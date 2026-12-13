"use client";
import type React from "react";

import { Suspense, useEffect, useState } from "react";
import Link from "next/link";
import { usePathname, useRouter } from "next/navigation";
import Image from "next/image";
import { UserButton, useUser } from "@clerk/nextjs";

import {
  SidebarProvider,
  Sidebar,
  SidebarHeader,
  SidebarContent,
  SidebarFooter,
  SidebarInset,
  SidebarTrigger,
  SidebarMenu,
  SidebarMenuItem,
  SidebarMenuButton,
} from "@/components/ui/sidebar";

import { Button } from "@/components/ui/button";
import {
  Home,
  Moon,
  Sun,
  BookOpen,
  FileText,
  Database,
  Presentation,
  BrainCircuit,
  BadgeHelp,
  Mic,
  Sparkles,
} from "lucide-react";

import { ChatHistoryError, getChats, type ChatSummary } from "@/lib/cosmos-chat";
import { useAuth } from "@/contexts/auth-context";

import { useModules } from "@/hooks/use-modules";
import CompanyBrainChatHistoryDrawer from "@/components/CompanyBrainChatHistoryDrawer";
import OnboardingGuide from "@/components/onboarding-guide";

const navLinks = [
  {
    href: "/dashboard/modules",
    match: (pathname: string) =>
      pathname === "/dashboard" ||
      pathname === "/dashboard/" ||
      pathname === "/dashboard/modules",
    label: "All Modules",
    icon: Home,
    moduleId: null, // always visible
  },
  {
    href: "/dashboard/modules/company-brain",
    match: (pathname: string) =>
      pathname.startsWith("/dashboard/modules/company-brain"),
    label: "Company Brain",
    icon: BrainCircuit,
    moduleId: "company-brain",
  },
  {
    href: "/dashboard/modules/taxjarvis",
    match: (pathname: string) =>
      pathname.startsWith("/dashboard/modules/taxjarvis"),
    label: "Tax Jarvis",
    icon: Mic,
    moduleId: "taxjarvis",
  },
  {
    href: "/dashboard/modules/prompt-generator",
    match: (pathname: string) =>
      pathname.startsWith("/dashboard/modules/prompt-generator"),
    label: "Prompt Generator",
    icon: Sparkles,
    moduleId: "prompt-generator",
  },
  {
    href: "/dashboard/modules/fixed-prompts",
    match: (pathname: string) =>
      pathname.startsWith("/dashboard/modules/fixed-prompts"),
    label: "Prompt Library",
    icon: BookOpen,
    moduleId: "fixed-prompts",
  },
  {
    href: "/dashboard/modules/knowledge-hub",
    match: (pathname: string) =>
      pathname.startsWith("/dashboard/modules/knowledge-hub"),
    label: "Knowledge Hub",
    icon: Database,
    moduleId: "knowledge-hub",
  },
  {
    href: "/dashboard/modules/tax-memo",
    match: (pathname: string) => pathname.startsWith("/dashboard/modules/tax-memo"),
    label: "Tax Memo",
    icon: FileText,
    moduleId: "tax-memo",
  },
  {
    href: "/dashboard/modules/slide-generator",
    match: (pathname: string) => pathname.startsWith("/dashboard/modules/slide-generator"),
    label: "Presentations",
    icon: Presentation,
    moduleId: "slide-generator",
  },
  {
    href: "/dashboard/modules/local-file-updater",
    match: (pathname: string) => pathname.startsWith("/dashboard/modules/local-file-updater"),
    label: "Local File Updater",
    icon: FileText,
    moduleId: "local-file-updater",
  },
];

export default function DashboardShell({
  children,
}: {
  children: React.ReactNode;
}) {
  const companyLogo = "/company-transparent.png";
  const pathname = usePathname() ?? "";
  const router = useRouter();

  const { isModuleVisible, productName } = useModules();
  
  const { user, isLoaded } = useUser();
  const { user: authUser, isLoading: isAuthLoading } = useAuth();
  const [isDarkMode, setIsDarkMode] = useState(false);
  const [chats, setChats] = useState<
    { id: string; title: string; timestamp: string }[]
  >([]);
  const [chatLoadError, setChatLoadError] = useState<string | null>(null);
  const [showGuide, setShowGuide] = useState(false);
  const effectiveUserId = user?.id ?? authUser?.id ?? null;
  const isUserReady = isLoaded || !isAuthLoading || Boolean(authUser?.id);

  useEffect(() => {
    const savedTheme = localStorage.getItem("theme");
    const prefersDark = window.matchMedia(
      "(prefers-color-scheme: dark)",
    ).matches;

    if (savedTheme === "dark" || (!savedTheme && prefersDark)) {
      document.documentElement.classList.add("dark");
      setIsDarkMode(true);
    }
  }, []);

  useEffect(() => {
    const hasSeenGuide = localStorage.getItem("taxvelocity_guide_seen");
    if (!hasSeenGuide) {
      setShowGuide(true);
    }
  }, []);

  const toggleDarkMode = () => {
    const next = !isDarkMode;
    setIsDarkMode(next);
    document.documentElement.classList.toggle("dark", next);
    localStorage.setItem("theme", next ? "dark" : "light");
  };

  useEffect(() => {
    if (!isUserReady || !effectiveUserId) return;

    const loadChats = async () => {
      try {
        const chatList = await getChats(effectiveUserId);
        const formatted = chatList.map((c: ChatSummary) => ({
          id: c.id,
          title: c.title ?? "Untitled Chat",
          timestamp: c.updatedAt ? new Date(c.updatedAt).toLocaleString() : "",
        }));
        setChats(formatted);
        setChatLoadError(null);
      } catch (err) {
        console.error("[DashboardLayout] failed to load chats:", err);
        setChatLoadError(
          err instanceof ChatHistoryError
            ? err.message
            : "Chat history is temporarily unavailable."
        );
      }
    };

    loadChats();
  }, [effectiveUserId, isUserReady]);

  const handleChatNavigate = (chatId: string) => {
    try {
      const current = new URLSearchParams(window.location.search).get("chat");
      if (current === chatId) return;
    } catch (e) {
      // ignore
    }
    router.push(`/dashboard/modules/company-brain?chat=${chatId}`);
  };

  return (
    <SidebarProvider defaultOpen className="min-h-screen w-full">
      <Sidebar
        collapsible="icon"
        className="
          border-r border-sidebar-border
          bg-[hsl(var(--sidebar-background))]
          shadow-sm
          z-50
          overflow-hidden
          overscroll-none
        "
      >
        <SidebarHeader className="h-16 border-b px-4 py-0 bg-[hsl(var(--sidebar-background))]">
          <div
            className="
              flex h-full w-full items-center justify-between
              group-data-[collapsible=icon]:flex-col
              group-data-[collapsible=icon]:gap-2
            "
          >
            <div
              className="
                flex items-center gap-2 
                group-data-[collapsible=icon]:flex-col
              "
            >
              <Link href="/dashboard" className="flex items-center gap-2">
                <span
                  className="
                    relative flex h-9 w-9 shrink-0 items-center justify-center 
                    rounded-md bg-white shadow
                  "
                >
                  <Image
                    src={companyLogo}
                    alt="Company"
                    width={120}
                    height={60}
                    className="h-6 w-auto"
                    priority
                  />
                </span>
                <span className="font-semibold group-data-[collapsible=icon]:hidden">
                  {productName}
                </span>
              </Link>
              <Button
                variant="ghost"
                size="icon"
                onClick={() => setShowGuide(true)}
                title="Open guide"
                className="group-data-[collapsible=icon]:hidden"
              >
                <BadgeHelp className="h-4 w-4" />
              </Button>
            </div>

            <SidebarTrigger
              className="
                hidden md:flex 
                size-8 shrink-0 rounded-md border
                hover:bg-sidebar-accent
              "
            />
          </div>
        </SidebarHeader>

        <SidebarContent className="px-3 pt-2 pb-4 group-data-[collapsible=icon]:px-1 bg-[hsl(var(--sidebar-background))] overflow-y-auto overscroll-none no-scrollbar">
          <SidebarMenu className="gap-2">
            {navLinks
              .filter(({ moduleId }) => moduleId === null || isModuleVisible(moduleId))
              .map(({ href, match, label, icon: Icon }) => (
              <SidebarMenuItem key={href}>
                <SidebarMenuButton
                  asChild
                  tooltip={label}
                  isActive={match(pathname)}
                  className="
                      flex items-center gap-3 
                      rounded-xl px-3 py-2 
                      hover:bg-[hsl(var(--sidebar-accent))]
                      group-data-[collapsible=icon]:justify-center
                      group-data-[collapsible=icon]:gap-0
                    "
                >
                  <Link href={href}>
                    <Icon className="h-5 w-5" />
                    <span className="group-data-[collapsible=icon]:hidden">
                      {label}
                    </span>
                  </Link>
                </SidebarMenuButton>
              </SidebarMenuItem>
            ))}
          </SidebarMenu>

          <SidebarMenu className="mt-2">
            {isModuleVisible("reviewer-agent") && (
            <SidebarMenuItem>
              <SidebarMenuButton
                asChild
                tooltip="Reviewer Agent"
                className="
                  flex items-center gap-3 px-3 py-2 rounded-xl
                  hover:bg-[hsl(var(--sidebar-accent))]
                  group-data-[collapsible=icon]:justify-center
                "
              >
                <Link href="/dashboard/modules/reviewer-agent">
                  <FileText className="h-5 w-5" />
                  <span className="group-data-[collapsible=icon]:hidden">
                    Reviewer Agent
                  </span>
                </Link>
              </SidebarMenuButton>
            </SidebarMenuItem>
            )}
          </SidebarMenu>

          {isModuleVisible("company-brain") && (
          <div className="mt-6 border-t pt-4 group-data-[collapsible=icon]:hidden">
            <div className="px-3 pb-2 text-sm font-semibold text-sidebar-foreground">
              Company Brain
            </div>

            <div className="px-1">
              {chatLoadError ? (
                <div className="mb-2 rounded-md border border-amber-200 bg-amber-50 px-3 py-2 text-xs text-amber-800">
                  {chatLoadError}
                </div>
              ) : null}
              {effectiveUserId ? (
                <CompanyBrainChatHistoryDrawer
                  chats={chats}
                  userId={effectiveUserId}
                  onSelectChat={(chat) => handleChatNavigate(chat.id)}
                  onChatsChanged={async () => {
                    try {
                      const chatList = await getChats(effectiveUserId);
                      const formatted = chatList.map((c: ChatSummary) => ({
                        id: c.id,
                        title: c.title ?? "Untitled Chat",
                        timestamp: c.updatedAt
                          ? new Date(c.updatedAt).toLocaleString()
                          : "",
                      }));
                      setChats(formatted);
                      setChatLoadError(null);
                    } catch (err) {
                      console.error("[DashboardLayout] refresh failed:", err);
                      setChatLoadError(
                        err instanceof ChatHistoryError
                          ? err.message
                          : "Chat history is temporarily unavailable."
                        );
                    }
                  }}
                />
              ) : !isUserReady ? (
                <div className="px-3 py-2 text-xs text-gray-400">
                  Loading...
                </div>
              ) : (
                <div className="px-3 py-2 text-xs text-gray-400">
                  Chat history is unavailable until a user session is ready.
                </div>
              )}
            </div>
          </div>
          )}
        </SidebarContent>

        <SidebarFooter className="border-t px-4 py-4 bg-[hsl(var(--sidebar-background))] mt-auto">
          <div className="flex items-center justify-between w-full group-data-[collapsible=icon]:flex-col">
            <div className="flex items-center gap-3 group-data-[collapsible=icon]:justify-center">
              <div className="flex-shrink-0">
                <UserButton afterSignOutUrl="/sign-in" />
              </div>

              <div className="flex flex-col overflow-hidden group-data-[collapsible=icon]:hidden">
                {isLoaded && user ? (
                  <>
                    <p className="text-sm font-medium truncate">
                      {user.fullName || user.username || "Company User"}
                    </p>
                    <p className="text-xs text-gray-500 truncate">
                      {user.primaryEmailAddress?.emailAddress || ""}
                    </p>
                  </>
                ) : (
                  <div className="h-8 w-24 bg-gray-100 animate-pulse rounded" />
                )}
              </div>
            </div>

            <div className="flex items-center gap-2">
              <Button variant="ghost" size="icon" onClick={toggleDarkMode}>
                {isDarkMode ? (
                  <Sun className="h-4 w-4" />
                ) : (
                  <Moon className="h-4 w-4" />
                )}
              </Button>
            </div>
          </div>
        </SidebarFooter>
      </Sidebar>

      <SidebarInset className="relative z-0 min-h-screen">
        <main className="flex-1 overflow-auto p-6 bg-background min-h-screen">
          {children}
        </main>
      </SidebarInset>
      <Suspense fallback={null}>
        <OnboardingGuide
          open={showGuide}
          onClose={() => {
            localStorage.setItem("taxvelocity_guide_seen", "1");
            setShowGuide(false);
          }}
        />
      </Suspense>
    </SidebarProvider>
  );
}
