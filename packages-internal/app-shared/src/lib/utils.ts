import { clsx } from 'clsx'
import { twMerge } from 'tailwind-merge'
import type { ClassValue } from 'clsx'

/**
 * Combine conditional classes and resolve conflicting Tailwind utilities in input order.
 */
export function cn(...inputs: ClassValue[]) {
  return twMerge(clsx(inputs))
}
