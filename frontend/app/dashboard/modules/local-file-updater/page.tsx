"use client"
export const dynamic = "force-static"

import Link from "next/link"
import { Fragment, useEffect, useMemo, useRef, useState } from "react"
import * as XLSX from "xlsx"
import { AnimatePresence, motion } from "framer-motion"
import {
  ArrowLeft,
  ArrowRight,
  BadgeCheck,
  Calendar,
  Check,
  ChevronDown,
  ChevronUp,
  CircleCheckBig as CheckCircle2,
  CloudUpload as UploadCloud,
  Download,
  FileCheck2,
  FileDown,
  FileSpreadsheet,
  FileText,
  LoaderCircle as Loader2,
  Plus,
  RotateCcw,
  Search,
  ShieldCheck,
  Sparkles,
  Trash2,
  TrendingUp,
  TriangleAlert,
  X,
} from "lucide-react"
import type { LucideIcon } from "lucide-react"

import { Badge } from "@/components/ui/badge"
import { Button } from "@/components/ui/button"
import { Card, CardContent } from "@/components/ui/card"
import { Input } from "@/components/ui/input"
import { Label } from "@/components/ui/label"
import { Progress } from "@/components/ui/progress"
import { Separator } from "@/components/ui/separator"
import { useToast } from "@/hooks/use-toast"
import { cn } from "@/lib/utils"
import { API_ROOT } from "@/lib/api-config"

// ---------------------------------------------------------------------------
// Types
// ---------------------------------------------------------------------------
type FileKey = "template" | "pdf" | "transcript" | "excel"
type Step = "upload" | "review" | "generate"
type ViewMode = "guided" | "table"
type ReviewStatusFilter = "all" | "needs" | "ready" | "accepted" | "skipped"
type ReviewRiskFilter = "all" | "high" | "medium" | "low"
type ReviewBucketKey = "dates" | "financial" | "people" | "transactions" | "benchmarks" | "placeholders" | "user" | "other"
type ReviewGroupFilter = "all" | ReviewBucketKey

interface Suggestion {
  id: string
  category: string
  variable_name: string
  old_value: string
  suggested_new_value: string
  confidence: string
  source: string
  occurrences: number
  accepted: boolean
}

interface PreviewResult {
  suggestions: Suggestion[]
  sources_analyzed: string[]
  fiscal_year_detected: string
  total_detected: number
}

// ---------------------------------------------------------------------------
// Constants
// ---------------------------------------------------------------------------
const endpoints = {
  preview: `${API_ROOT}/local-file-updater/preview`,
  generate: `${API_ROOT}/local-file-updater/generate`,
}

const STEPS: { key: Step; label: string; hint: string }[] = [
  { key: "upload", label: "Add your files", hint: "Drop them in" },
  { key: "review", label: "Check the changes", hint: "Confirm what updates" },
  { key: "generate", label: "Get your file", hint: "Download the result" },
]

const SLOTS: {
  key: FileKey
  title: string
  description: string
  hint: string
  accept: string
  required: boolean
  icon: LucideIcon
}[] = [
  {
    key: "template",
    title: "Last year's Local File",
    description: "The report we'll update for you",
    hint: "Word or PowerPoint",
    accept: ".docx,.pptx",
    required: true,
    icon: FileText,
  },
  {
    key: "pdf",
    title: "This year's financials",
    description: "So we can fill in the latest numbers",
    hint: "PDF",
    accept: ".pdf",
    required: false,
    icon: FileText,
  },
  {
    key: "transcript",
    title: "Meeting notes",
    description: "Any notes that mention new figures",
    hint: "Word",
    accept: ".docx",
    required: false,
    icon: FileText,
  },
  {
    key: "excel",
    title: "Values you already have",
    description: "A spreadsheet of known updates",
    hint: "Excel",
    accept: ".xlsx",
    required: false,
    icon: FileSpreadsheet,
  },
]

const ROLE_LABEL: Record<FileKey, string> = {
  template: "Local File",
  pdf: "Financials",
  transcript: "Notes",
  excel: "Values",
}

const FILE_TYPES = [
  { label: "Word", color: "#2563eb" },
  { label: "PowerPoint", color: "#ea580c" },
  { label: "PDF", color: "#dc2626" },
  { label: "Excel", color: "#16a34a" },
]

const CATEGORY_META: Record<string, { label: string; tone: string; color: string; icon: LucideIcon; desc: string }> = {
  "Fiscal Year / Dates": {
    label: "Dates & years",
    tone: "bg-primary/10 text-primary border-primary/20",
    color: "hsl(var(--primary))",
    icon: Calendar,
    desc: "Reporting period and dated references",
  },
  "Financial Data": {
    label: "Financial figures",
    tone: "bg-accent/10 text-accent border-accent/20",
    color: "hsl(var(--accent))",
    icon: TrendingUp,
    desc: "Amounts, ratios and benchmark values",
  },
  "User-provided": {
    label: "Your additions",
    tone: "bg-violet-500/10 text-violet-600 border-violet-500/20 dark:text-violet-400",
    color: "#8b5cf6",
    icon: Plus,
    desc: "Changes you added manually",
  },
  Other: {
    label: "Other references",
    tone: "bg-muted text-muted-foreground border-border",
    color: "hsl(var(--muted-foreground))",
    icon: FileText,
    desc: "Other detected references",
  },
  Placeholder: {
    label: "Open items",
    tone: "bg-amber-500/10 text-amber-700 border-amber-500/20 dark:text-amber-300",
    color: "#f59e0b",
    icon: TriangleAlert,
    desc: "Placeholders and missing source values",
  },
}

const CATEGORY_ORDER = ["Fiscal Year / Dates", "Financial Data", "Placeholder", "User-provided", "Other"]
const PER_PAGE = 10

const REVIEW_BUCKET_ORDER: ReviewBucketKey[] = ["dates", "financial", "people", "transactions", "benchmarks", "placeholders", "user", "other"]
const REVIEW_BUCKET_META: Record<ReviewBucketKey, { label: string; desc: string; icon: LucideIcon; tone: string; color: string }> = {
  dates: {
    label: "Dates & years",
    desc: "Fiscal year references, reporting periods, dates",
    icon: Calendar,
    tone: "bg-blue-500/10 text-blue-700 border-blue-500/20 dark:text-blue-300",
    color: "#2563eb",
  },
  financial: {
    label: "Financial figures",
    desc: "Revenue, expenses, profits, ratios, amounts",
    icon: FileSpreadsheet,
    tone: "bg-emerald-500/10 text-emerald-700 border-emerald-500/20 dark:text-emerald-300",
    color: "#10b981",
  },
  people: {
    label: "People & headcount",
    desc: "Employee count, FTE, team size",
    icon: BadgeCheck,
    tone: "bg-violet-500/10 text-violet-700 border-violet-500/20 dark:text-violet-300",
    color: "#8b5cf6",
  },
  transactions: {
    label: "Transaction values",
    desc: "Intercompany fees, charges, amounts",
    icon: RotateCcw,
    tone: "bg-indigo-500/10 text-indigo-700 border-indigo-500/20 dark:text-indigo-300",
    color: "#6366f1",
  },
  benchmarks: {
    label: "Benchmarks & analysis",
    desc: "Benchmark ranges, medians, quartiles",
    icon: TrendingUp,
    tone: "bg-orange-500/10 text-orange-700 border-orange-500/20 dark:text-orange-300",
    color: "#f97316",
  },
  placeholders: {
    label: "Missing values",
    desc: "TBC, TBD, placeholders and blanks",
    icon: TriangleAlert,
    tone: "bg-amber-500/10 text-amber-700 border-amber-500/20 dark:text-amber-300",
    color: "#f59e0b",
  },
  user: {
    label: "Your additions",
    desc: "Changes you added manually",
    icon: Plus,
    tone: "bg-sky-500/10 text-sky-700 border-sky-500/20 dark:text-sky-300",
    color: "#0ea5e9",
  },
  other: {
    label: "Other updates",
    desc: "Other text and reference updates",
    icon: FileText,
    tone: "bg-slate-500/10 text-slate-700 border-slate-500/20 dark:text-slate-300",
    color: "#64748b",
  },
}

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------
const delay = (ms: number) => new Promise((r) => setTimeout(r, ms))

function catMeta(category: string) {
  return CATEGORY_META[category] || CATEGORY_META.Other
}
function catLabel(category: string) {
  return catMeta(category).label
}
function catTone(category: string) {
  return catMeta(category).tone
}

function classifyFile(file: File, templateFilled: boolean): FileKey | null {
  const ext = (file.name.toLowerCase().split(".").pop() || "").trim()
  if (ext === "pptx") return "template"
  if (ext === "pdf") return "pdf"
  if (ext === "xlsx" || ext === "xls") return "excel"
  if (ext === "docx" || ext === "doc") return templateFilled ? "transcript" : "template"
  return null
}

function suggestionsToExcel(suggestions: Suggestion[]): File {
  const rows = suggestions.map((s) => {
    const accepted = s.accepted
    return {
      variable_name: s.variable_name,
      old_value: s.old_value,
      prompt: "",
      new_value: accepted ? s.suggested_new_value : s.old_value,
      change_type: s.category,
      source_document: s.source,
      source_location: "",
      occurrence_id: s.id,
      confidence: s.confidence,
      accepted,
      reason: accepted ? "Accepted in Local File Updater review" : "Rejected in review; keep current",
      replacement_scope: "global_value",
      validation_status: accepted ? "approved" : "rejected",
    }
  })
  const ws = XLSX.utils.json_to_sheet(rows)
  const wb = XLSX.utils.book_new()
  XLSX.utils.book_append_sheet(wb, ws, "Sheet1")
  const buffer = XLSX.write(wb, { bookType: "xlsx", type: "array" })
  return new File([buffer], "variables_accepted.xlsx", {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  })
}

async function fetchBlob(url: string, form: FormData, fallbackName: string) {
  const resp = await fetch(url, { method: "POST", body: form })
  if (!resp.ok) {
    const msg =
      (await resp
        .json()
        .then((j) => j?.detail || j?.error)
        .catch(() => null)) || resp.statusText
    throw new Error(msg)
  }
  const blob = await resp.blob()
  const disposition = resp.headers.get("content-disposition") || ""
  const match = disposition.match(/filename="?([^";]+)"?/)
  return { blob, filename: match?.[1] || fallbackName }
}

function triggerDownload(url: string, filename: string) {
  const a = document.createElement("a")
  a.href = url
  a.download = filename
  document.body.appendChild(a)
  a.click()
  a.remove()
}

// A suggestion needs the user's input when it has no proposed value or we are
// not confident — these are the items that block a clean roll-forward.
function needsInput(s: Suggestion) {
  return !s.suggested_new_value.trim() || s.confidence === "low"
}

function riskLevel(s: Suggestion): Exclude<ReviewRiskFilter, "all"> {
  if (s.confidence === "low") return "high"
  if (s.confidence === "medium") return "medium"
  return "low"
}

function reviewBucketFor(s: Suggestion): ReviewBucketKey {
  const category = s.category || "Other"
  const text = `${s.variable_name} ${s.old_value} ${s.suggested_new_value}`.toLowerCase()

  if (category === "Fiscal Year / Dates") return "dates"
  if (category === "Placeholder" || /\b(tbc|tbd|xxx|\?\?\?)\b/.test(text)) return "placeholders"
  if (category === "User-provided" || s.source === "user_added") return "user"
  if (/\b(fte|employee|employees|headcount|staff|personnel)\b/.test(text)) return "people"
  if (/\b(benchmark|quartile|median|berry|range|interquartile|tested party)\b/.test(text)) return "benchmarks"
  if (/\b(transaction|intercompany|related part|charge|charges|fee|fees|sales to|customer|customers)\b/.test(text)) return "transactions"
  if (category === "Financial Data" || /\b(revenue|turnover|profit|loss|margin|expense|amount|eur|€|\$|%|ratio)\b/.test(text)) return "financial"

  return "other"
}

// Turn the backend's blocking message into something a non-expert understands.
function friendlyBlockMessage(raw: string): string | null {
  if (!raw) return null
  if (/require review|validation failed|roll-?forward/i.test(raw)) {
    const after = raw.split(/roll-?forward:?/i)[1]
    const values = after ? after.replace(/^[:\s]+/, "").trim() : ""
    return values
      ? `A few figures need your confirmation before we can finish: ${values}. Add the correct new value for each below (or remove the ones that shouldn't change), then try again.`
      : "A few figures need your confirmation before we can finish. Please review the items marked below, then try again."
  }
  return null
}

// ---------------------------------------------------------------------------
// Presentational helpers
// ---------------------------------------------------------------------------
function Stepper({ current, onJump }: { current: Step; onJump: (s: Step) => void }) {
  const currentIdx = STEPS.findIndex((s) => s.key === current)
  return (
    <div className="flex items-center">
      {STEPS.map((s, i) => {
        const done = i < currentIdx
        const active = i === currentIdx
        return (
          <Fragment key={s.key}>
            <button
              type="button"
              disabled={!done}
              onClick={() => done && onJump(s.key)}
              className={cn("flex items-center gap-2.5 rounded-md px-2 py-1 text-left transition", done && "cursor-pointer hover:bg-muted")}
            >
              <span
                className={cn(
                  "flex h-8 w-8 shrink-0 items-center justify-center rounded-full text-sm font-semibold transition-colors",
                  active && "bg-primary text-primary-foreground shadow-sm ring-4 ring-primary/15",
                  done && "bg-accent text-accent-foreground",
                  !active && !done && "border border-border bg-background text-muted-foreground",
                )}
              >
                {done ? <Check className="h-4 w-4" /> : i + 1}
              </span>
              <span className="hidden leading-tight sm:block">
                <span className={cn("block text-sm font-medium", active ? "text-foreground" : "text-muted-foreground")}>{s.label}</span>
                <span className="block text-[11px] text-muted-foreground">{s.hint}</span>
              </span>
            </button>
            {i < STEPS.length - 1 && <span className={cn("mx-1.5 h-px w-5 sm:w-8", i < currentIdx ? "bg-accent" : "bg-border")} />}
          </Fragment>
        )
      })}
    </div>
  )
}

function FloatingDoc({ className, color, rotate, delay: floatDelay, icon: Icon = FileText }: { className?: string; color: string; rotate: number; delay: number; icon?: LucideIcon }) {
  return (
    <motion.div
      aria-hidden
      animate={{ y: [0, -9, 0] }}
      transition={{ duration: 4, repeat: Infinity, ease: "easeInOut", delay: floatDelay }}
      style={{ rotate }}
      className={cn("pointer-events-none absolute hidden h-12 w-12 items-center justify-center rounded-xl border border-border/60 bg-card shadow-md sm:flex", className)}
    >
      <Icon className="h-6 w-6" style={{ color }} />
    </motion.div>
  )
}

function StatCard({ label, value, subtitle, tone, icon: Icon }: { label: string; value: number; subtitle: string; tone: string; icon: LucideIcon }) {
  return (
    <div className="rounded-xl border border-border/70 bg-card p-4 shadow-sm transition hover:-translate-y-0.5 hover:border-primary/20 hover:shadow-md">
      <div className="flex items-center gap-3">
        <span className={cn("flex h-11 w-11 shrink-0 items-center justify-center rounded-xl", tone)}>
          <Icon className="h-5 w-5" />
        </span>
        <div className="min-w-0">
          <span className="block text-3xl font-semibold leading-none tabular-nums text-foreground">{value}</span>
          <span className="mt-1 block truncate text-sm font-semibold text-foreground">{label}</span>
          <span className="mt-0.5 block truncate text-xs text-muted-foreground">{subtitle}</span>
        </div>
      </div>
    </div>
  )
}

function Donut({ segments, total }: { segments: { label: string; value: number; color: string }[]; total: number }) {
  const radius = 42
  const circumference = 2 * Math.PI * radius
  let offset = 0
  return (
    <div className="relative h-36 w-36">
      <svg viewBox="0 0 100 100" className="h-full w-full -rotate-90">
        <circle cx="50" cy="50" r={radius} fill="none" style={{ stroke: "hsl(var(--muted))" }} strokeWidth="11" />
        {total > 0 &&
          segments.map((seg, i) => {
            const len = (seg.value / total) * circumference
            const dash = `${len} ${circumference - len}`
            const node = (
              <circle
                key={i}
                cx="50"
                cy="50"
                r={radius}
                fill="none"
                style={{ stroke: seg.color }}
                strokeWidth="11"
                strokeDasharray={dash}
                strokeDashoffset={-offset}
              />
            )
            offset += len
            return node
          })}
      </svg>
      <div className="absolute inset-0 flex flex-col items-center justify-center">
        <span className="text-2xl font-semibold tabular-nums text-foreground">{total}</span>
        <span className="text-[10px] text-muted-foreground">Total updates</span>
      </div>
    </div>
  )
}

const confidenceClasses: Record<string, string> = {
  high: "bg-accent/15 text-accent border-accent/30",
  medium: "bg-amber-500/15 text-amber-600 border-amber-500/30 dark:text-amber-400",
  low: "bg-destructive/15 text-destructive border-destructive/30",
}
const confidenceWord: Record<string, string> = { high: "Confident", medium: "Likely", low: "Please check" }

// ---------------------------------------------------------------------------
// Page
// ---------------------------------------------------------------------------
export default function LocalFileUpdaterPage() {
  const { toast } = useToast()

  const [step, setStep] = useState<Step>("upload")
  const [uploads, setUploads] = useState<Record<FileKey, File | null>>({ template: null, pdf: null, transcript: null, excel: null })
  const [isDragging, setDragging] = useState(false)

  const [preview, setPreview] = useState<PreviewResult | null>(null)
  const [suggestions, setSuggestions] = useState<Suggestion[]>([])
  const [scanning, setScanning] = useState(false)

  const [viewMode, setViewMode] = useState<ViewMode>("guided")
  const [openCats, setOpenCats] = useState<Record<string, boolean>>({})
  const [blockNote, setBlockNote] = useState<string | null>(null)

  const [filterCat, setFilterCat] = useState<string>("all")
  const [reviewGroupFilter, setReviewGroupFilter] = useState<ReviewGroupFilter>("all")
  const [reviewStatus, setReviewStatus] = useState<ReviewStatusFilter>("all")
  const [reviewRisk, setReviewRisk] = useState<ReviewRiskFilter>("all")
  const [search, setSearch] = useState("")
  const [page, setPage] = useState(1)
  const [addingVar, setAddingVar] = useState(false)
  const [newVar, setNewVar] = useState({ variable_name: "", old_value: "", suggested_new_value: "" })

  const [generating, setGenerating] = useState(false)
  const [genSteps, setGenSteps] = useState(0)
  const [genDone, setGenDone] = useState(false)
  const [download, setDownload] = useState<{ url: string; filename: string } | null>(null)
  const genTimers = useRef<ReturnType<typeof setTimeout>[]>([])

  const q = search.trim().toLowerCase()

  const acceptedCount = useMemo(() => suggestions.filter((s) => s.accepted).length, [suggestions])
  const attention = useMemo(() => suggestions.filter(needsInput), [suggestions])
  const ready = useMemo(() => suggestions.filter((s) => !needsInput(s)), [suggestions])
  const userAdded = useMemo(() => suggestions.filter((s) => s.source === "user_added" || (s.category || "Other") === "User-provided").length, [suggestions])
  const dateItems = useMemo(() => suggestions.filter((s) => reviewBucketFor(s) === "dates").length, [suggestions])

  const reviewFilteredSuggestions = useMemo(() => {
    return suggestions.filter((s) => {
      const haystack = `${s.variable_name} ${s.old_value} ${s.suggested_new_value}`.toLowerCase()
      if (q && !haystack.includes(q)) return false
      if (reviewGroupFilter !== "all" && reviewBucketFor(s) !== reviewGroupFilter) return false
      if (reviewStatus === "needs" && !needsInput(s)) return false
      if (reviewStatus === "ready" && needsInput(s)) return false
      if (reviewStatus === "accepted" && !s.accepted) return false
      if (reviewStatus === "skipped" && s.accepted) return false
      if (reviewRisk !== "all" && riskLevel(s) !== reviewRisk) return false
      return true
    })
  }, [suggestions, q, reviewGroupFilter, reviewStatus, reviewRisk])

  const reviewGroups = useMemo(() => {
    return REVIEW_BUCKET_ORDER.map((key) => {
      const items = reviewFilteredSuggestions.filter((s) => reviewBucketFor(s) === key)
      return {
        key,
        meta: REVIEW_BUCKET_META[key],
        items,
        total: items.length,
        needs: items.filter(needsInput).length,
        ready: items.filter((s) => !needsInput(s)).length,
      }
    }).filter((group) => group.total > 0)
  }, [reviewFilteredSuggestions])

  const statusSegments = useMemo(
    () => [
      { label: "Need your input", value: attention.length, color: "#f59e0b" },
      { label: "Ready to apply", value: ready.length, color: "#10b981" },
      { label: "Date/year items", value: dateItems, color: "#8b5cf6" },
    ].filter((seg) => seg.value > 0),
    [attention.length, ready.length, dateItems],
  )

  const presentCategories = useMemo(() => {
    const set = new Set(suggestions.map((s) => s.category || "Other"))
    return [...CATEGORY_ORDER.filter((c) => set.has(c)), ...[...set].filter((c) => !CATEGORY_ORDER.includes(c))]
  }, [suggestions])

  // Detailed-table view data
  const filtered = useMemo(() => {
    return suggestions.filter((s) => {
      if (filterCat !== "all" && (s.category || "Other") !== filterCat) return false
      return !q || `${s.variable_name} ${s.old_value} ${s.suggested_new_value}`.toLowerCase().includes(q)
    })
  }, [suggestions, filterCat, q])
  const pageCount = Math.max(1, Math.ceil(filtered.length / PER_PAGE))
  const safePage = Math.min(page, pageCount)
  const pageItems = filtered.slice((safePage - 1) * PER_PAGE, safePage * PER_PAGE)

  useEffect(() => setPage(1), [filterCat, search, reviewGroupFilter, reviewStatus, reviewRisk])
  useEffect(() => {
    return () => {
      genTimers.current.forEach(clearTimeout)
      if (download?.url) URL.revokeObjectURL(download.url)
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [])

  // ----- Upload -----
  const addFiles = (files: File[]) => {
    setUploads((prev) => {
      const next = { ...prev }
      let templateFilled = Boolean(next.template)
      const skipped: string[] = []
      for (const f of files) {
        const key = classifyFile(f, templateFilled)
        if (!key) {
          skipped.push(f.name)
          continue
        }
        next[key] = f
        if (key === "template") templateFilled = true
      }
      if (skipped.length) toast({ title: "Couldn't read that file type", description: skipped.join(", "), variant: "destructive" })
      return next
    })
  }
  const setSlot = (key: FileKey) => (e: React.ChangeEvent<HTMLInputElement>) => {
    const f = e.target.files?.[0]
    if (f) setUploads((prev) => ({ ...prev, [key]: f }))
    e.target.value = ""
  }
  const clearSlot = (key: FileKey) => setUploads((prev) => ({ ...prev, [key]: null }))

  // ----- Scan -----
  const runScan = async () => {
    if (!uploads.template) {
      toast({ title: "One file needed first", description: "Add last year's Local File to get started.", variant: "destructive" })
      return
    }
    setScanning(true)
    try {
      const form = new FormData()
      ;(Object.keys(uploads) as FileKey[]).forEach((k) => {
        const f = uploads[k]
        if (f) form.append(k, f)
      })
      const resp = await fetch(endpoints.preview, { method: "POST", body: form })
      if (!resp.ok) {
        const msg = (await resp.json().then((j) => j?.detail).catch(() => null)) || resp.statusText
        throw new Error(msg)
      }
      const data: PreviewResult = await resp.json()
      setPreview(data)
      setSuggestions(data.suggestions)
      setBlockNote(null)
      setOpenCats({})
      setViewMode("guided")
      setReviewGroupFilter("all")
      setReviewStatus("all")
      setReviewRisk("all")
      setSearch("")
      setStep("review")
    } catch (err: unknown) {
      toast({ title: "We couldn't read your documents", description: err instanceof Error ? err.message : "Please try again.", variant: "destructive" })
    } finally {
      setScanning(false)
    }
  }

  // ----- Edits -----
  const toggleAccepted = (id: string) => setSuggestions((prev) => prev.map((s) => (s.id === id ? { ...s, accepted: !s.accepted } : s)))
  const updateNewValue = (id: string, value: string) =>
    setSuggestions((prev) => prev.map((s) => (s.id === id ? { ...s, suggested_new_value: value, accepted: value.trim() ? true : s.accepted } : s)))
  const removeSuggestion = (id: string) => setSuggestions((prev) => prev.filter((s) => s.id !== id))

  const addVariable = () => {
    if (!newVar.old_value.trim()) return
    setSuggestions((prev) => [
      {
        id: `user_${Date.now()}`,
        category: "User-provided",
        variable_name: newVar.variable_name || newVar.old_value,
        old_value: newVar.old_value,
        suggested_new_value: newVar.suggested_new_value,
        confidence: "high",
        source: "user_added",
        occurrences: 0,
        accepted: true,
      },
      ...prev,
    ])
    setNewVar({ variable_name: "", old_value: "", suggested_new_value: "" })
    setAddingVar(false)
  }

  const exportToExcel = () => {
    const file = suggestionsToExcel(suggestions)
    const url = URL.createObjectURL(file)
    triggerDownload(url, "local-file-changes.xlsx")
    setTimeout(() => URL.revokeObjectURL(url), 3000)
  }

  // ----- Generate -----
  const GEN_STEPS = [
    "Reading your original file",
    `Applying ${acceptedCount} confirmed change${acceptedCount === 1 ? "" : "s"}`,
    "Double-checking everything lines up",
    "Preparing your download",
  ]

  const runGenerate = async () => {
    if (!uploads.template || acceptedCount === 0) {
      toast({ title: "Nothing to apply yet", description: "Confirm at least one change first.", variant: "destructive" })
      return
    }
    genTimers.current.forEach(clearTimeout)
    genTimers.current = []
    setBlockNote(null)
    setStep("generate")
    setGenerating(true)
    setGenDone(false)
    setGenSteps(0)
    if (download?.url) {
      URL.revokeObjectURL(download.url)
      setDownload(null)
    }
    GEN_STEPS.forEach((_, i) => genTimers.current.push(setTimeout(() => setGenSteps(i + 1), 650 * (i + 1))))

    try {
      const form = new FormData()
      if (uploads.template) form.append("template", uploads.template)
      if (uploads.pdf) form.append("pdf", uploads.pdf)
      if (uploads.transcript) form.append("transcript", uploads.transcript)
      form.append("excel", suggestionsToExcel(suggestions))

      const [{ blob, filename }] = await Promise.all([fetchBlob(endpoints.generate, form, "local-file-updated.zip"), delay(2600)])
      const url = URL.createObjectURL(blob)
      setGenSteps(GEN_STEPS.length)
      setDownload({ url, filename })
      setGenDone(true)
      triggerDownload(url, filename)
    } catch (err: unknown) {
      const raw = err instanceof Error ? err.message : "Something went wrong."
      const friendly = friendlyBlockMessage(raw)
      genTimers.current.forEach(clearTimeout)
      if (friendly) {
        setBlockNote(friendly)
        setViewMode("guided")
        setStep("review")
      } else {
        toast({ title: "We couldn't finish your file", description: raw, variant: "destructive" })
        setStep("review")
      }
    } finally {
      setGenerating(false)
    }
  }

  const startOver = () => {
    genTimers.current.forEach(clearTimeout)
    if (download?.url) URL.revokeObjectURL(download.url)
    setUploads({ template: null, pdf: null, transcript: null, excel: null })
    setPreview(null)
    setSuggestions([])
    setFilterCat("all")
    setReviewGroupFilter("all")
    setReviewStatus("all")
    setReviewRisk("all")
    setSearch("")
    setPage(1)
    setViewMode("guided")
    setOpenCats({})
    setBlockNote(null)
    setGenerating(false)
    setGenDone(false)
    setGenSteps(0)
    setDownload(null)
    setStep("upload")
  }

  // ----- Reusable change row -----
  const ChangeRow = ({ s, emphasis, index = 0 }: { s: Suggestion; emphasis?: boolean; index?: number }) => (
    <motion.div
      initial={{ opacity: 0, y: 6 }}
      animate={{ opacity: 1, y: 0 }}
      transition={{ duration: 0.2, delay: Math.min(index * 0.03, 0.25) }}
      className={cn(
        "flex flex-col gap-2.5 rounded-xl border p-2.5 transition hover:shadow-sm sm:flex-row sm:items-center sm:gap-3",
        emphasis ? "border-amber-500/30 bg-amber-500/5 hover:border-amber-500/50" : "border-border bg-card hover:border-primary/30",
      )}
    >
      <div className="min-w-0 flex-1">
        <span className="truncate text-sm font-medium text-foreground">{s.variable_name}</span>
        <div className="mt-0.5 flex items-center gap-1.5 text-xs text-muted-foreground">
          <span className="rounded bg-muted px-1.5 py-0.5 font-mono text-foreground/70">{s.old_value || "—"}</span>
          {s.occurrences > 1 && <span>· {s.occurrences}×</span>}
        </div>
      </div>
      <div className="flex items-center gap-2 sm:w-56">
        <ArrowRight className="hidden h-4 w-4 shrink-0 text-muted-foreground sm:block" />
        <Input value={s.suggested_new_value} onChange={(e) => updateNewValue(s.id, e.target.value)} placeholder={emphasis ? "New value…" : "New value"} className="h-8" />
      </div>
      <div className="flex shrink-0 items-center justify-end gap-1.5">
        {!emphasis && (
          <button
            onClick={() => toggleAccepted(s.id)}
            title={s.accepted ? "Included — click to skip" : "Skipped — click to include"}
            className={cn(
              "inline-flex h-8 w-8 items-center justify-center rounded-md border transition",
              s.accepted ? "border-accent bg-accent text-accent-foreground" : "border-border bg-background text-muted-foreground hover:border-muted-foreground",
            )}
          >
            <Check className="h-4 w-4" />
          </button>
        )}
        <button onClick={() => removeSuggestion(s.id)} title="Remove this change" className="inline-flex h-8 w-8 items-center justify-center rounded-md text-muted-foreground transition hover:bg-muted hover:text-destructive">
          <Trash2 className="h-4 w-4" />
        </button>
      </div>
    </motion.div>
  )

  // ----- Step bodies -----
  const renderUpload = () => {
    const uploadedSlots = SLOTS.filter((s) => uploads[s.key])
    const hasAny = uploadedSlots.length > 0
    return (
      <div className="space-y-6">
        <div className="space-y-1.5">
          <h2 className="text-xl font-semibold text-foreground">Let&apos;s update your Local File</h2>
          <p className="text-sm text-muted-foreground">
            Upload last year&apos;s report and any new documents — we&apos;ll find what changed. No spreadsheets or formulas needed.
          </p>
        </div>

        {/* Hero dropzone */}
        <label
          htmlFor="lfu-dropzone"
          onDragOver={(e) => {
            e.preventDefault()
            setDragging(true)
          }}
          onDragLeave={(e) => {
            e.preventDefault()
            setDragging(false)
          }}
          onDrop={(e) => {
            e.preventDefault()
            setDragging(false)
            addFiles(Array.from(e.dataTransfer.files || []))
          }}
          className={cn(
            "group relative block cursor-pointer overflow-hidden rounded-3xl border-2 px-6 py-14 transition-all duration-200",
            isDragging
              ? "border-primary bg-primary/5 shadow-lg shadow-primary/10"
              : "border-dashed border-border bg-gradient-to-br from-primary/[0.05] via-card to-accent/[0.05] hover:border-primary/50",
          )}
        >
          <FloatingDoc className="left-[8%] top-[18%]" color="#2563eb" rotate={-12} delay={0} />
          <FloatingDoc className="right-[10%] top-[14%]" color="#16a34a" rotate={10} delay={0.5} icon={FileSpreadsheet} />
          <FloatingDoc className="left-[14%] bottom-[16%]" color="#ea580c" rotate={9} delay={1} />
          <FloatingDoc className="right-[13%] bottom-[18%]" color="#dc2626" rotate={-9} delay={1.5} />

          <div className="relative z-10 flex flex-col items-center gap-3 text-center">
            <motion.span
              animate={{ y: [0, -6, 0] }}
              transition={{ duration: 3, repeat: Infinity, ease: "easeInOut" }}
              className="flex h-16 w-16 items-center justify-center rounded-full border border-primary/20 bg-card text-primary shadow-md"
            >
              <UploadCloud className="h-7 w-7" />
            </motion.span>
            <div>
              <p className="text-lg font-semibold text-foreground">{isDragging ? "Drop to upload" : "Drop your files here"}</p>
              <span className="text-sm font-medium text-primary underline-offset-2 group-hover:underline">or click to browse</span>
            </div>
            <p className="text-xs text-muted-foreground">We&apos;ll automatically sort each one into the right place</p>

            <div className="mt-2 flex flex-wrap items-center justify-center gap-2">
              {FILE_TYPES.map((t) => (
                <span key={t.label} className="inline-flex items-center gap-1.5 rounded-full border border-border bg-card px-2.5 py-1 text-xs text-muted-foreground">
                  <span className="h-2 w-2 rounded-full" style={{ backgroundColor: t.color }} />
                  {t.label}
                </span>
              ))}
              <span className="text-xs text-muted-foreground">· Max 200 MB</span>
            </div>
          </div>
          <input id="lfu-dropzone" type="file" multiple accept=".docx,.pptx,.pdf,.xlsx,.xls,.doc" className="hidden" onChange={(e) => {
            addFiles(Array.from(e.target.files || []))
            e.target.value = ""
          }} />
        </label>

        {/* Uploaded files */}
        <Card>
          <CardContent className="py-5">
            {hasAny ? (
              <div className="space-y-3">
                <div className="flex items-center justify-between">
                  <p className="text-sm font-semibold text-foreground">Your uploaded files</p>
                  <span className="text-xs text-muted-foreground">{uploadedSlots.length} added</span>
                </div>
                <div className="space-y-2">
                  {uploadedSlots.map((slot) => {
                    const file = uploads[slot.key]!
                    const Icon = slot.icon
                    return (
                      <div key={slot.key} className="flex items-center gap-3 rounded-xl border border-accent/30 bg-accent/[0.04] px-3 py-2.5">
                        <span className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg bg-accent/15 text-accent">
                          <Icon className="h-5 w-5" />
                        </span>
                        <div className="min-w-0 flex-1">
                          <p className="truncate text-sm font-medium text-foreground">{file.name}</p>
                          <p className="truncate text-xs text-muted-foreground">{slot.title}</p>
                        </div>
                        <Badge variant="outline" className={cn(slot.required ? "border-primary/30 text-primary" : "text-muted-foreground")}>
                          {ROLE_LABEL[slot.key]}
                        </Badge>
                        <button
                          onClick={(e) => {
                            e.preventDefault()
                            clearSlot(slot.key)
                          }}
                          className="rounded-md p-1.5 text-muted-foreground transition hover:bg-muted hover:text-foreground"
                          aria-label={`Remove ${slot.title}`}
                        >
                          <X className="h-4 w-4" />
                        </button>
                      </div>
                    )
                  })}
                </div>
                {!uploads.template && (
                  <p className="flex items-center gap-2 text-xs text-amber-600 dark:text-amber-400">
                    <TriangleAlert className="h-3.5 w-3.5" /> Add last year&apos;s Local File (Word or PowerPoint) to continue.
                  </p>
                )}
              </div>
            ) : (
              <div className="flex flex-col items-center gap-2 py-6 text-center">
                <span className="flex h-12 w-12 items-center justify-center rounded-full bg-muted text-muted-foreground">
                  <FileText className="h-6 w-6" />
                </span>
                <p className="text-sm font-medium text-foreground">Your uploaded files will appear here</p>
                <p className="max-w-md text-xs text-muted-foreground">
                  Once uploaded, we&apos;ll sort each file and show you what we found. Your files are processed securely and aren&apos;t kept afterwards.
                </p>
              </div>
            )}
          </CardContent>
        </Card>

        {/* Footer */}
        <div className="flex flex-col items-stretch gap-3 sm:flex-row sm:items-center sm:justify-between">
          <span className="flex items-center gap-1.5 text-xs text-muted-foreground">
            <ShieldCheck className="h-3.5 w-3.5 text-accent" /> Tip: add this year&apos;s financials for better number suggestions.
          </span>
          <Button onClick={runScan} disabled={!uploads.template || scanning} size="lg" className="gap-2 bg-accent text-accent-foreground shadow-sm shadow-accent/25 transition hover:bg-accent/90 hover:shadow-md">
            {scanning ? <Loader2 className="h-4 w-4 animate-spin" /> : <Sparkles className="h-4 w-4" />}
            {scanning ? "Looking through your files…" : "Review suggested updates"}
            {!scanning && <ArrowRight className="h-4 w-4" />}
          </Button>
        </div>
      </div>
    )
  }

  const renderCategoryGroups = () => {
    if (reviewGroups.length === 0) {
      return <p className="rounded-xl border border-dashed border-border bg-muted/20 px-4 py-6 text-center text-sm text-muted-foreground">No changes match the current filters.</p>
    }
    return (
      <div className="overflow-hidden rounded-xl border border-border bg-card">
        {reviewGroups.map(({ key, meta, items, total, needs, ready }, groupIndex) => {
          const Icon = meta.icon
          const open = openCats[key]
          return (
            <div key={key} className={cn(groupIndex > 0 && "border-t border-border")}>
              <button onClick={() => setOpenCats((p) => ({ ...p, [key]: !p[key] }))} className="flex w-full items-center gap-3 bg-card px-4 py-3.5 text-left transition hover:bg-muted/40">
                <span className={cn("flex h-10 w-10 shrink-0 items-center justify-center rounded-xl border", meta.tone)}>
                  <Icon className="h-5 w-5" />
                </span>
                <div className="min-w-0 flex-1">
                  <p className="text-sm font-semibold text-foreground">{meta.label}</p>
                  <p className="truncate text-xs text-muted-foreground">{meta.desc}</p>
                </div>
                <div className="hidden items-center gap-2 md:flex">
                  <Badge variant="outline" className="border-blue-500/20 bg-blue-500/10 text-blue-700 dark:text-blue-300">{total} changes</Badge>
                  <Badge variant="outline" className="border-amber-500/20 bg-amber-500/10 text-amber-700 dark:text-amber-300">{needs} need input</Badge>
                  <Badge variant="outline" className="border-emerald-500/20 bg-emerald-500/10 text-emerald-700 dark:text-emerald-300">{ready} ready</Badge>
                </div>
                <div className="flex items-center gap-2 md:hidden">
                  <Badge variant="outline" className="text-muted-foreground">{total}</Badge>
                </div>
                {open ? <ChevronUp className="h-4 w-4 text-primary" /> : <ChevronDown className="h-4 w-4 text-primary" />}
              </button>
              <AnimatePresence initial={false}>
                {open && (
                  <motion.div initial={{ opacity: 0, height: 0 }} animate={{ opacity: 1, height: "auto" }} exit={{ opacity: 0, height: 0 }} className="overflow-hidden">
                    <div className="space-y-2 border-t border-border bg-muted/20 p-3">
                      {items.map((s, i) => (
                        <ChangeRow key={s.id} s={s} emphasis={needsInput(s)} index={i} />
                      ))}
                    </div>
                  </motion.div>
                )}
              </AnimatePresence>
            </div>
          )
        })}
      </div>
    )
  }

  const renderReview = () => {
    const attentionShown = reviewFilteredSuggestions.filter(needsInput)
    const allOpen = reviewGroups.length > 0 && reviewGroups.every((g) => openCats[g.key])
    const totalFound = preview?.total_detected || suggestions.length
    const hasReviewFilters = Boolean(q) || reviewGroupFilter !== "all" || reviewStatus !== "all" || reviewRisk !== "all"
    const clearReviewFilters = () => {
      setSearch("")
      setReviewGroupFilter("all")
      setReviewStatus("all")
      setReviewRisk("all")
    }
    return (
      <div className="space-y-6">
        <div className="flex flex-wrap items-start justify-between gap-3">
          <div className="space-y-1.5">
            <h2 className="text-2xl font-semibold tracking-tight text-foreground">Here&apos;s what we found</h2>
            <p className="text-sm text-muted-foreground">
              We&apos;ve prepared {totalFound} update{totalFound === 1 ? "" : "s"} for you.
              {ready.length > 0 ? ` ${ready.length} ${ready.length === 1 ? "is" : "are"} ready to apply.` : ""}
              {attention.length > 0 ? ` ${attention.length} need your input.` : " Everything looks ready to go."}
              {preview?.fiscal_year_detected && <span className="ml-1 font-medium text-foreground">Reporting year: {preview.fiscal_year_detected}.</span>}
            </p>
          </div>
          <div className="inline-flex overflow-hidden rounded-lg border border-border bg-background shadow-sm">
            <button onClick={() => setViewMode("guided")} className={cn("px-4 py-2 text-xs font-semibold transition", viewMode === "guided" ? "bg-primary/10 text-primary" : "text-muted-foreground hover:bg-muted/50 hover:text-foreground")}>
              Overview
            </button>
            <button onClick={() => setViewMode("table")} className={cn("border-l border-border px-4 py-2 text-xs font-semibold transition", viewMode === "table" ? "bg-primary/10 text-primary" : "text-muted-foreground hover:bg-muted/50 hover:text-foreground")}>
              Detailed table
            </button>
          </div>
        </div>

        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 xl:grid-cols-4">
          <StatCard label="Changes found" subtitle="Total suggested updates" value={totalFound} tone="bg-blue-500/10 text-blue-700 dark:text-blue-300" icon={FileText} />
          <StatCard label="Ready to apply" subtitle="Low risk - Auto apply" value={ready.length} tone="bg-emerald-500/10 text-emerald-700 dark:text-emerald-300" icon={BadgeCheck} />
          <StatCard label="Need your input" subtitle="Review to confirm" value={attention.length} tone="bg-amber-500/10 text-amber-700 dark:text-amber-300" icon={TriangleAlert} />
          <StatCard label="Date/year items" subtitle={preview?.fiscal_year_detected ? `${preview.fiscal_year_detected} references` : "Historical references"} value={dateItems || userAdded} tone="bg-violet-500/10 text-violet-700 dark:text-violet-300" icon={Calendar} />
        </div>

        {(blockNote || attention.length > 0) && (
          <div className="flex flex-col gap-3 rounded-xl border border-amber-500/40 bg-amber-500/10 px-4 py-3 sm:flex-row sm:items-center">
            <TriangleAlert className="mt-0.5 h-5 w-5 shrink-0 text-amber-600 dark:text-amber-400" />
            <p className="flex-1 text-sm text-foreground">
              {blockNote || `${attention.length} confirmed ${attention.length === 1 ? "change is" : "changes are"} missing new values. Enter a new value, or uncheck them to keep the current text unchanged.`}
            </p>
            <div className="flex shrink-0 items-center gap-2">
              <Button
                variant="outline"
                size="sm"
                className="bg-background/80"
                onClick={() => {
                  setViewMode("guided")
                  setReviewStatus("needs")
                  setReviewRisk("all")
                }}
              >
                Review missing values
                <ArrowRight className="ml-2 h-3.5 w-3.5" />
              </Button>
              {blockNote && (
                <button onClick={() => setBlockNote(null)} className="rounded-md p-1 text-muted-foreground transition hover:bg-amber-500/10 hover:text-foreground" aria-label="Dismiss">
                  <X className="h-4 w-4" />
                </button>
              )}
            </div>
          </div>
        )}

        {viewMode === "guided" ? (
          <div className="grid grid-cols-1 gap-6 lg:grid-cols-[1fr_300px]">
            {/* Main column */}
            <div className="space-y-5">
              {/* Toolbar */}
              <div className="flex flex-col gap-2 xl:flex-row xl:items-center">
                <div className="relative min-w-[210px] flex-1">
                  <Search className="pointer-events-none absolute left-2.5 top-1/2 h-4 w-4 -translate-y-1/2 text-muted-foreground" />
                  <Input value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Search changes..." className="h-10 w-full rounded-lg pl-8" />
                </div>
                <select
                  aria-label="Filter by category"
                  value={reviewGroupFilter}
                  onChange={(e) => setReviewGroupFilter(e.target.value as ReviewGroupFilter)}
                  className="h-10 rounded-lg border border-border bg-background px-3 text-sm font-medium text-foreground outline-none transition focus:border-primary"
                >
                  <option value="all">All categories</option>
                  {REVIEW_BUCKET_ORDER.map((key) => (
                    <option key={key} value={key}>{REVIEW_BUCKET_META[key].label}</option>
                  ))}
                </select>
                <select
                  aria-label="Filter by status"
                  value={reviewStatus}
                  onChange={(e) => setReviewStatus(e.target.value as ReviewStatusFilter)}
                  className="h-10 rounded-lg border border-border bg-background px-3 text-sm font-medium text-foreground outline-none transition focus:border-primary"
                >
                  <option value="all">All statuses</option>
                  <option value="needs">Need input</option>
                  <option value="ready">Ready</option>
                  <option value="accepted">Accepted</option>
                  <option value="skipped">Skipped</option>
                </select>
                <select
                  aria-label="Filter by risk"
                  value={reviewRisk}
                  onChange={(e) => setReviewRisk(e.target.value as ReviewRiskFilter)}
                  className="h-10 rounded-lg border border-border bg-background px-3 text-sm font-medium text-foreground outline-none transition focus:border-primary"
                >
                  <option value="all">All risk levels</option>
                  <option value="high">High risk</option>
                  <option value="medium">Medium risk</option>
                  <option value="low">Low risk</option>
                </select>
                <Button variant="outline" size="sm" onClick={() => setOpenCats(allOpen ? {} : Object.fromEntries(reviewGroups.map((g) => [g.key, true])))} className="h-10 gap-1.5">
                  <ChevronDown className="h-4 w-4" />
                  {allOpen ? "Collapse" : "Expand"}
                </Button>
                {hasReviewFilters && (
                  <Button variant="ghost" size="sm" onClick={clearReviewFilters} className="h-10 text-primary">
                    Clear all
                  </Button>
                )}
              </div>

              {/* Need your input */}
              {false && attentionShown.length > 0 && (
                <section className="space-y-3">
                  <div className="flex items-center gap-2">
                    <h3 className="text-sm font-semibold text-foreground">Need your input</h3>
                    <span className="rounded-full bg-amber-500/15 px-2 py-0.5 text-xs font-medium text-amber-600 dark:text-amber-400">{attentionShown.length}</span>
                  </div>
                  <p className="text-xs text-muted-foreground">We couldn&apos;t confirm these automatically — usually figures from the new year. Type the new value, or remove any that shouldn&apos;t change.</p>
                  <div className="space-y-2">
                    {attentionShown.map((s, i) => (
                      <ChangeRow key={s.id} s={s} emphasis index={i} />
                    ))}
                  </div>
                </section>
              )}

              {/* Updates by category */}
              <section className="space-y-3">
                <div className="flex items-center justify-between gap-3">
                  <h3 className="text-sm font-semibold text-foreground">Updates by category</h3>
                  <span className="text-xs text-muted-foreground">
                    {reviewFilteredSuggestions.length} shown
                    {attentionShown.length > 0 ? `, ${attentionShown.length} need input` : ""}
                  </span>
                </div>
                {renderCategoryGroups()}
              </section>

              {/* Add your own */}
              <section>
                {addingVar ? (
                  <div className="grid gap-3 rounded-xl border border-primary/30 bg-primary/5 p-4 md:grid-cols-4">
                    <div>
                      <Label className="text-xs">What is it?</Label>
                      <Input className="mt-1" placeholder="e.g. Employee count" value={newVar.variable_name} onChange={(e) => setNewVar((p) => ({ ...p, variable_name: e.target.value }))} />
                    </div>
                    <div>
                      <Label className="text-xs">Current value</Label>
                      <Input className="mt-1" placeholder="e.g. 10 FTEs" value={newVar.old_value} onChange={(e) => setNewVar((p) => ({ ...p, old_value: e.target.value }))} />
                    </div>
                    <div>
                      <Label className="text-xs">New value</Label>
                      <Input className="mt-1" placeholder="e.g. 12 FTEs" value={newVar.suggested_new_value} onChange={(e) => setNewVar((p) => ({ ...p, suggested_new_value: e.target.value }))} />
                    </div>
                    <div className="flex items-end gap-2">
                      <Button size="sm" onClick={addVariable} disabled={!newVar.old_value.trim()} className="gap-1.5">
                        <Plus className="h-4 w-4" /> Add
                      </Button>
                      <Button size="sm" variant="ghost" onClick={() => setAddingVar(false)}>Cancel</Button>
                    </div>
                  </div>
                ) : (
                  <Button variant="outline" size="sm" onClick={() => setAddingVar(true)} className="gap-1.5">
                    <Plus className="h-4 w-4" /> Add a change we missed
                  </Button>
                )}
              </section>
            </div>

            {/* Status sidebar */}
            <div className="space-y-4">
              <Card>
                <CardContent className="space-y-4 py-5">
                  <p className="text-sm font-semibold text-foreground">Status summary</p>
                  <div className="flex justify-center">
                    <Donut segments={statusSegments} total={suggestions.length} />
                  </div>
                  <div className="space-y-1.5">
                    {statusSegments.map((seg) => (
                      <div key={seg.label} className="flex items-center gap-2 text-xs">
                        <span className="h-2.5 w-2.5 shrink-0 rounded-full" style={{ backgroundColor: seg.color }} />
                        <span className="text-muted-foreground">{seg.label}</span>
                        <span className="ml-auto font-medium tabular-nums text-foreground">{seg.value}</span>
                      </div>
                    ))}
                  </div>
                </CardContent>
              </Card>

              <Card>
                <CardContent className="space-y-2.5 py-5">
                  <p className="text-sm font-semibold text-foreground">What happens next?</p>
                  {[
                    { icon: BadgeCheck, text: `Review each change (${acceptedCount} selected)` },
                    { icon: Check, text: "We apply the safe ones and keep skipped text unchanged" },
                    { icon: FileDown, text: "Download your updated file plus the Excel log" },
                  ].map((item) => (
                    <div key={item.text} className="flex items-start gap-2 text-xs text-muted-foreground">
                      <span className="mt-0.5 flex h-5 w-5 shrink-0 items-center justify-center rounded-md bg-primary/10 text-primary">
                        <item.icon className="h-3.5 w-3.5" />
                      </span>
                      <span>{item.text}</span>
                    </div>
                  ))}
                </CardContent>
              </Card>
            </div>
          </div>
        ) : (
          <div className="space-y-3">
            <div className="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
              <div className="flex flex-wrap gap-1.5">
                <FilterChip label="All" active={filterCat === "all"} onClick={() => setFilterCat("all")} count={suggestions.length} />
                {presentCategories.map((c) => (
                  <FilterChip key={c} label={catLabel(c)} active={filterCat === c} onClick={() => setFilterCat(c)} count={suggestions.filter((s) => (s.category || "Other") === c).length} />
                ))}
              </div>
              <div className="flex items-center gap-2">
                <div className="relative">
                  <Search className="pointer-events-none absolute left-2.5 top-1/2 h-4 w-4 -translate-y-1/2 text-muted-foreground" />
                  <Input value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Search…" className="h-9 w-44 pl-8" />
                </div>
                <Button variant="outline" size="sm" onClick={exportToExcel} className="gap-1.5">
                  <FileDown className="h-4 w-4" /> Export
                </Button>
              </div>
            </div>
            <div className="overflow-hidden rounded-lg border border-border">
              <table className="w-full text-sm">
                <thead className="bg-muted/50 text-muted-foreground">
                  <tr>
                    <th className="w-10 px-3 py-2.5" />
                    <th className="px-3 py-2.5 text-left font-medium">What changes</th>
                    <th className="px-3 py-2.5 text-left font-medium">Currently</th>
                    <th className="px-3 py-2.5 text-left font-medium">New value</th>
                    <th className="px-3 py-2.5 text-left font-medium">Type</th>
                    <th className="px-3 py-2.5 text-center font-medium">Certainty</th>
                    <th className="w-10 px-3 py-2.5" />
                  </tr>
                </thead>
                <tbody>
                  {pageItems.length === 0 ? (
                    <tr>
                      <td colSpan={7} className="px-3 py-10 text-center text-sm text-muted-foreground">No changes match this filter.</td>
                    </tr>
                  ) : (
                    pageItems.map((s) => (
                      <tr key={s.id} className={cn("border-t border-border transition-colors", s.accepted ? "hover:bg-muted/40" : "opacity-50")}>
                        <td className="px-3 py-2 text-center">
                          <button
                            onClick={() => toggleAccepted(s.id)}
                            className={cn("inline-flex h-5 w-5 items-center justify-center rounded border transition", s.accepted ? "border-accent bg-accent text-accent-foreground" : "border-border bg-background text-transparent hover:border-muted-foreground")}
                            aria-label={s.accepted ? "Skip" : "Include"}
                          >
                            <Check className="h-3.5 w-3.5" />
                          </button>
                        </td>
                        <td className="max-w-[180px] truncate px-3 py-2 font-medium text-foreground">{s.variable_name}</td>
                        <td className="max-w-[150px] truncate px-3 py-2 font-mono text-xs text-muted-foreground">{s.old_value}</td>
                        <td className="px-3 py-2">
                          <Input value={s.suggested_new_value} onChange={(e) => updateNewValue(s.id, e.target.value)} placeholder="Enter…" className="h-8" />
                        </td>
                        <td className="px-3 py-2">
                          <Badge variant="outline" className={cn("font-normal", catTone(s.category))}>{catLabel(s.category)}</Badge>
                        </td>
                        <td className="px-3 py-2 text-center">
                          <Badge variant="outline" className={cn(confidenceClasses[s.confidence] || "")}>{confidenceWord[s.confidence] || s.confidence}</Badge>
                        </td>
                        <td className="px-3 py-2 text-center">
                          <button onClick={() => removeSuggestion(s.id)} className="text-muted-foreground transition hover:text-destructive" aria-label="Remove">
                            <Trash2 className="h-4 w-4" />
                          </button>
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
            {pageCount > 1 && (
              <div className="flex items-center justify-end gap-2 text-sm text-muted-foreground">
                <Button variant="outline" size="sm" disabled={safePage <= 1} onClick={() => setPage((p) => Math.max(1, p - 1))}>Prev</Button>
                <span>Page {safePage} of {pageCount}</span>
                <Button variant="outline" size="sm" disabled={safePage >= pageCount} onClick={() => setPage((p) => Math.min(pageCount, p + 1))}>Next</Button>
              </div>
            )}
          </div>
        )}

        <Separator />

        <div className="flex flex-col items-stretch gap-2 sm:flex-row sm:items-center sm:justify-between">
          <div className="flex flex-wrap items-center gap-2">
            <Button variant="outline" onClick={exportToExcel} className="gap-2">
              <FileDown className="h-4 w-4" /> Export to Excel
            </Button>
            <Button variant="ghost" onClick={() => setStep("upload")} className="gap-2">
              <ArrowLeft className="h-4 w-4" /> Back
            </Button>
          </div>
          <div className="flex flex-col items-stretch gap-2 sm:flex-row sm:items-center">
            {attention.length > 0 && <span className="hidden text-xs text-muted-foreground sm:inline">{attention.length} item{attention.length === 1 ? "" : "s"} still need a value</span>}
            <Button onClick={runGenerate} disabled={acceptedCount === 0} size="lg" className="gap-2 bg-primary text-primary-foreground shadow-sm shadow-primary/25 transition hover:bg-primary/90 hover:shadow-md">
              Create updated file <ArrowRight className="h-4 w-4" />
            </Button>
          </div>
        </div>
      </div>
    )
  }

  const renderGenerate = () => (
    <div className="space-y-6">
      <AnimatePresence mode="wait">
        {genDone ? (
          <motion.div key="done" initial={{ opacity: 0, y: 8 }} animate={{ opacity: 1, y: 0 }} className="flex flex-col items-center gap-3 rounded-2xl border border-accent/30 bg-accent/5 px-6 py-10 text-center">
            <motion.span initial={{ scale: 0.6 }} animate={{ scale: 1 }} transition={{ type: "spring", stiffness: 200, damping: 14 }} className="flex h-16 w-16 items-center justify-center rounded-full bg-accent/15 text-accent ring-8 ring-accent/10">
              <CheckCircle2 className="h-9 w-9" />
            </motion.span>
            <div>
              <h2 className="text-xl font-semibold text-foreground">Your updated file is ready!</h2>
              <p className="text-sm text-muted-foreground">We applied {acceptedCount} change{acceptedCount === 1 ? "" : "s"}. Your download should have started automatically.</p>
            </div>
          </motion.div>
        ) : (
          <motion.div key="working" initial={{ opacity: 0 }} animate={{ opacity: 1 }} exit={{ opacity: 0 }} className="space-y-2 py-2 text-center">
            <h2 className="text-xl font-semibold text-foreground">Putting your file together…</h2>
            <p className="text-sm text-muted-foreground">This usually takes a few seconds.</p>
            <Progress value={(genSteps / GEN_STEPS.length) * 100} className="mx-auto mt-4 h-2 max-w-md" />
          </motion.div>
        )}
      </AnimatePresence>

      <Card>
        <CardContent className="space-y-3 py-5">
          <p className="text-sm font-semibold text-foreground">Progress</p>
          <ul className="space-y-2.5">
            {GEN_STEPS.map((label, i) => {
              const complete = i < genSteps
              return (
                <li key={label} className="flex items-center gap-3 text-sm">
                  <span className={cn("flex h-5 w-5 items-center justify-center rounded-full transition-colors", complete ? "bg-accent/15 text-accent" : "bg-muted text-muted-foreground")}>
                    {complete ? <Check className="h-3.5 w-3.5" /> : <Loader2 className="h-3 w-3 animate-spin" />}
                  </span>
                  <span className={complete ? "text-foreground" : "text-muted-foreground"}>{label}</span>
                </li>
              )
            })}
          </ul>
        </CardContent>
      </Card>

      <Button onClick={() => download && triggerDownload(download.url, download.filename)} disabled={!download} className="w-full gap-2 bg-accent text-accent-foreground shadow-sm shadow-accent/25 transition hover:bg-accent/90 hover:shadow-md" size="lg">
        {generating ? <Loader2 className="h-4 w-4 animate-spin" /> : <Download className="h-4 w-4" />}
        Download your updated file
      </Button>

      <Card>
        <CardContent className="space-y-2.5 py-5">
          <p className="text-sm font-semibold text-foreground">What&apos;s in your download</p>
          {[
            { icon: FileCheck2, text: "Your updated Local File (ready to open in Word or PowerPoint)" },
            { icon: FileSpreadsheet, text: "A summary of every change we made (Excel)" },
          ].map((item) => (
            <div key={item.text} className="flex items-center gap-2.5 text-sm text-muted-foreground">
              <item.icon className="h-4 w-4 shrink-0 text-accent" />
              {item.text}
            </div>
          ))}
        </CardContent>
      </Card>

      <div className="flex justify-between">
        <Button variant="outline" onClick={() => setStep("review")} className="gap-2" disabled={generating}>
          <ArrowLeft className="h-4 w-4" /> Back to changes
        </Button>
        <Button variant="ghost" onClick={startOver} className="gap-2" disabled={generating}>
          <RotateCcw className="h-4 w-4" /> Update another file
        </Button>
      </div>
    </div>
  )

  return (
    <div className="mx-auto max-w-5xl space-y-5">
      <Link href="/dashboard/modules" className="inline-flex items-center gap-2 text-sm text-muted-foreground transition hover:text-primary">
        <ArrowLeft className="h-4 w-4" /> Back to Applications
      </Link>

      <Card className="overflow-hidden rounded-2xl border-border/70 shadow-sm">
        <div className="relative flex flex-col gap-4 border-b border-border/70 bg-gradient-to-r from-primary/[0.07] via-card to-accent/[0.06] px-6 py-5 sm:flex-row sm:items-center sm:justify-between">
          <div className="flex items-center gap-3">
            <span className="flex h-11 w-11 shrink-0 items-center justify-center rounded-xl bg-gradient-to-br from-primary to-accent text-white shadow-sm">
              <FileCheck2 className="h-5 w-5" />
            </span>
            <div>
              <h1 className="text-lg font-semibold text-foreground">Local File Updater</h1>
              <p className="text-xs text-muted-foreground">Refresh last year&apos;s report for the new year — guided, step by step</p>
            </div>
          </div>
          <Stepper current={step} onJump={setStep} />
        </div>

        <CardContent className="py-6">
          <AnimatePresence mode="wait">
            <motion.div key={step} initial={{ opacity: 0, x: 16 }} animate={{ opacity: 1, x: 0 }} exit={{ opacity: 0, x: -16 }} transition={{ duration: 0.25, ease: [0.22, 1, 0.36, 1] }}>
              {step === "upload" && renderUpload()}
              {step === "review" && renderReview()}
              {step === "generate" && renderGenerate()}
            </motion.div>
          </AnimatePresence>
        </CardContent>
      </Card>
    </div>
  )
}

// ---------------------------------------------------------------------------
// Filter chip (detailed table view)
// ---------------------------------------------------------------------------
function FilterChip({ label, active, onClick, count }: { label: string; active: boolean; onClick: () => void; count: number }) {
  return (
    <button
      type="button"
      onClick={onClick}
      className={cn(
        "inline-flex items-center gap-1.5 rounded-full border px-3 py-1 text-xs font-medium transition",
        active ? "border-primary bg-primary text-primary-foreground" : "border-border bg-background text-muted-foreground hover:border-primary/40 hover:text-foreground",
      )}
    >
      {label}
      <span className={cn("rounded-full px-1.5 text-[10px]", active ? "bg-primary-foreground/20" : "bg-muted")}>{count}</span>
    </button>
  )
}
