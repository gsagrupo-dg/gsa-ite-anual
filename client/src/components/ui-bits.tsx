import { cn } from "@/lib/utils";
import { changeTypeInfo, severityInfo, statusInfo, type ChangeType, type ElementStatus, type Severity } from "@/lib/types";
import type { ReactNode } from "react";

export function SectionLabel({ number, title, children, className }: { number?: string; title: string; children?: ReactNode; className?: string }) {
  return (
    <div className={cn("flex flex-wrap items-baseline gap-x-3 gap-y-1", className)}>
      {number && <span className="mono-label text-primary">{number}</span>}
      <span className="mono-label text-muted-foreground">/ {title}</span>
      {children}
    </div>
  );
}

export function SeverityChip({ severity, size = "md", muted }: { severity: Severity; size?: "sm" | "md"; muted?: boolean }) {
  const s = severityInfo(severity);
  return (
    <span
      className={cn(
        "inline-flex items-center gap-1.5 rounded-[3px] border font-medium",
        size === "sm" ? "px-1.5 py-0.5 text-[11px]" : "px-2 py-0.5 text-xs",
        muted && "opacity-45",
      )}
      style={{ backgroundColor: s.soft, color: s.text, borderColor: `${s.color}40` }}
    >
      <span className="h-1.5 w-1.5 rounded-full" style={{ backgroundColor: s.color }} />
      {s.short}
    </span>
  );
}

export function StatusChip({ status, size = "md" }: { status: ElementStatus; size?: "sm" | "md" }) {
  const s = statusInfo(status);
  return (
    <span
      className={cn(
        "inline-flex items-center rounded-[3px] border font-medium",
        size === "sm" ? "px-1.5 py-0.5 text-[11px]" : "px-2 py-0.5 text-xs",
      )}
      style={{ backgroundColor: s.soft, color: s.color, borderColor: `${s.color}40` }}
    >
      {s.label}
    </span>
  );
}

export function ChangeChip({ type, size = "md" }: { type: ChangeType; size?: "sm" | "md" }) {
  const c = changeTypeInfo(type);
  return (
    <span
      className={cn(
        "inline-flex items-center rounded-[3px] border font-semibold",
        size === "sm" ? "px-1.5 py-0.5 text-[11px]" : "px-2 py-0.5 text-xs",
      )}
      style={{ backgroundColor: c.soft, color: c.color, borderColor: `${c.color}40` }}
    >
      {c.label}
    </span>
  );
}

export function Kpi({ label, value, hint, accent, onClick, active }: { label: string; value: ReactNode; hint?: string; accent?: string; onClick?: () => void; active?: boolean }) {
  const Tag = onClick ? "button" : "div";
  return (
    <Tag
      onClick={onClick}
      className={cn(
        "group relative flex min-w-0 flex-col items-start gap-0.5 border bg-card px-4 py-3 text-left transition-colors",
        active ? "border-primary ring-1 ring-primary" : "border-border",
        onClick && "hover:border-foreground/40",
      )}
    >
      {accent && <span className="absolute inset-y-0 left-0 w-1" style={{ backgroundColor: accent }} />}
      <span className="mono-label text-muted-foreground">{label}</span>
      <span className="font-mono text-2xl font-semibold tabular-nums text-foreground">{value}</span>
      {hint && <span className="text-xs text-muted-foreground">{hint}</span>}
    </Tag>
  );
}

export function HazardBar({ thin }: { thin?: boolean }) {
  return <div aria-hidden className={cn(thin ? "hazard-thin h-[3px]" : "hazard-stripe h-1.5", "w-full")} />;
}

export function FieldRow({ label, children, className }: { label: string; children: ReactNode; className?: string }) {
  return (
    <div className={cn("grid gap-1 sm:grid-cols-[140px_1fr]", className)}>
      <span className="mono-label pt-2 text-muted-foreground">{label}</span>
      <div className="min-w-0">{children}</div>
    </div>
  );
}

export function EmptyBlock({ title, children, icon }: { title: string; children?: ReactNode; icon?: ReactNode }) {
  return (
    <div className="paper-grid flex flex-col items-start gap-3 border border-dashed border-input bg-card/60 p-8">
      {icon && <div className="text-primary">{icon}</div>}
      <h3 className="text-base font-semibold">{title}</h3>
      {children && <div className="max-w-xl text-sm text-muted-foreground">{children}</div>}
    </div>
  );
}

export function formatBytes(n: number) {
  if (n < 1024) return `${n} B`;
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(0)} KB`;
  return `${(n / 1024 / 1024).toFixed(1)} MB`;
}

export function formatDateIso(iso: string) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso);
  if (!m) return iso;
  return `${m[3]}/${m[2]}/${m[1]}`;
}
