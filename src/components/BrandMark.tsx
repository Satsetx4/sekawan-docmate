import { cn } from '@/lib/cn';

interface BrandMarkProps {
  className?: string;
}

export function BrandMark({ className }: BrandMarkProps) {
  return (
    <svg
      viewBox="0 0 64 64"
      fill="none"
      aria-hidden="true"
      className={cn('h-8 w-8 shrink-0', className)}
    >
      <rect width="64" height="64" rx="14" fill="#0B0F0E" />
      <rect
        x="14"
        y="10"
        width="32"
        height="44"
        rx="4"
        fill="#18211F"
        stroke="#10B981"
        strokeWidth="2.5"
      />
      <path
        d="M36 10V20H46"
        stroke="#10B981"
        strokeWidth="2.5"
        strokeLinejoin="round"
      />
      <rect x="21" y="25" width="18" height="3" rx="1.5" fill="#F4F2EC" />
      <rect x="21" y="33" width="14" height="3" rx="1.5" fill="#9EB0AA" />
      <rect x="21" y="41" width="10" height="3" rx="1.5" fill="#F59E0B" />
      <circle cx="46" cy="46" r="7" fill="#10B981" />
      <path
        d="M43 46L45.2 48.2L49.5 43.8"
        stroke="#0B0F0E"
        strokeWidth="2.2"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  );
}
