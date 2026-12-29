export interface CalCursor {
  /** First-pull start: fixed forever. Reconcile lists from here (spec §6). */
  since: string;
  /** calendar id → (event id → start ISO) for events inside the sliding window. */
  cals: Record<string, Record<string, string>>;
  /** When every calendar was last read from `since`; absent before 3.6.3. */
  fullAt?: string;
}
export const DAY = 86_400_000;
export const SINCE_DAYS = 365;
export const WINDOW_BACK_DAYS = 35;
export const HORIZON_DAYS = 400;
/** How often a pull reads from `since` again. Reconcile lists from there on
 *  every pass, so an older event that is not in the index (its id changed, or
 *  it was added to the calendar late) would otherwise stay missing for good. */
export const FULL_EVERY_DAYS = 1;
