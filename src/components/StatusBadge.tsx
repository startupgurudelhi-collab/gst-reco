import { AlertCircle, AlertTriangle, CheckCircle2, Copy, FileQuestion, HelpCircle, PauseCircle } from 'lucide-react';
import type { ReconciliationStatus, ReviewStatus } from '../shared/types.ts';

export function ReviewStatusBadge({ status }: { status: ReviewStatus }) {
  if (status === 'Verified') {
    return (
      <span className="inline-flex items-center gap-1.5 rounded border border-emerald-200 bg-emerald-50 px-2 py-0.5 text-xs font-medium text-emerald-800 whitespace-nowrap">
        <CheckCircle2 className="h-3.5 w-3.5 text-emerald-600 shrink-0" />
        Verified
      </span>
    );
  }
  if (status === 'Needs Review') {
    return (
      <span className="inline-flex items-center gap-1.5 rounded border border-amber-200 bg-amber-50 px-2 py-0.5 text-xs font-medium text-amber-800 whitespace-nowrap">
        <AlertTriangle className="h-3.5 w-3.5 text-amber-600 shrink-0" />
        Needs Review
      </span>
    );
  }
  if (status === 'On Hold') {
    return (
      <span className="inline-flex items-center gap-1.5 rounded border border-slate-300 bg-slate-100 px-2 py-0.5 text-xs font-medium text-slate-800 whitespace-nowrap">
        <PauseCircle className="h-3.5 w-3.5 text-slate-600 shrink-0" />
        On Hold
      </span>
    );
  }
  return (
    <span className="inline-flex items-center gap-1.5 rounded border border-red-200 bg-red-50 px-2 py-0.5 text-xs font-medium text-red-800 whitespace-nowrap">
      <AlertCircle className="h-3.5 w-3.5 text-red-600 shrink-0" />
      Error
    </span>
  );
}

export function ReconStatusBadge({ status }: { status: ReconciliationStatus }) {
  switch (status) {
    case 'Exact Match':
      return (
        <span className="inline-flex items-center gap-1.5 rounded border border-emerald-200 bg-emerald-50 px-2 py-0.5 text-xs font-medium text-emerald-800 whitespace-nowrap">
          <CheckCircle2 className="h-3.5 w-3.5 text-emerald-600 shrink-0" />
          Exact Match
        </span>
      );
    case 'Missing in IMS':
    case 'Missing in Books':
      return (
        <span className="inline-flex items-center gap-1.5 rounded border border-red-200 bg-red-50 px-2 py-0.5 text-xs font-medium text-red-800 whitespace-nowrap">
          <FileQuestion className="h-3.5 w-3.5 text-red-600 shrink-0" />
          {status}
        </span>
      );
    case 'Value Mismatch':
    case 'GST Mismatch':
    case 'Date Mismatch':
      return (
        <span className="inline-flex items-center gap-1.5 rounded border border-orange-200 bg-orange-50 px-2 py-0.5 text-xs font-medium text-orange-800 whitespace-nowrap">
          <AlertTriangle className="h-3.5 w-3.5 text-orange-600 shrink-0" />
          {status}
        </span>
      );
    case 'Duplicate':
      return (
        <span className="inline-flex items-center gap-1.5 rounded border border-rose-200 bg-rose-50 px-2 py-0.5 text-xs font-medium text-rose-800 whitespace-nowrap">
          <Copy className="h-3.5 w-3.5 text-rose-600 shrink-0" />
          Duplicate
        </span>
      );
    case 'Possible Match':
      return (
        <span className="inline-flex items-center gap-1.5 rounded border border-sky-200 bg-sky-50 px-2 py-0.5 text-xs font-medium text-sky-800 whitespace-nowrap">
          <HelpCircle className="h-3.5 w-3.5 text-sky-600 shrink-0" />
          Possible Match
        </span>
      );
  }
}
