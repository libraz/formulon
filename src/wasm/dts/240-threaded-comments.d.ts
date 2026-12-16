/** One `@person` mention in a threaded comment's text: the half-open span `[start, end)` in UTF-16 code
 *  units. */
export interface Mention {
  /** The id of the mentioned person. */
  readonly personId: string;
  /** The mention's own id, a brace-wrapped GUID. */
  readonly mentionId: string;
  /** The start of the mentioned span in the comment text, as a UTF-16 code unit offset (inclusive). */
  readonly start: number;
  /** The end of the mentioned span in the comment text, as a UTF-16 code unit offset (exclusive). */
  readonly end: number;
}

/** A mention of a {@link ThreadedCommentInput} or {@link ThreadedCommentPatch}. The {@link Mention} a read
 *  returns passes as is. */
export interface MentionInput {
  /** The id of the mentioned person; an empty string fails with `StatusCode.InvalidArgument` (api-conventions §5
   *  rule 30). */
  personId: string;
  /** The mention's own id, a brace-wrapped GUID; omitted, one is generated (deterministic under a pinned clock), and
   *  an empty string fails with `StatusCode.InvalidArgument`. */
  mentionId?: string;
  /** The start of the mentioned span in the comment text, as a UTF-16 code unit offset (inclusive). */
  start: number;
  /** The end of the mentioned span in the comment text, as a UTF-16 code unit offset (exclusive); less than `start`
   *  fails with `StatusCode.InvalidArgument`. */
  end: number;
}

/** One threaded comment: a thread's opening comment, or a reply. Ids are brace-wrapped GUIDs, taken in either
 *  letter case, matched across it and stored uppercase. */
export interface ThreadedComment {
  /** The comment's id, a brace-wrapped GUID stored in upper case. */
  readonly id: string;
  /** The cell the thread is anchored to. */
  readonly cell: CellAddress;
  /** The id of the person who wrote the comment. */
  readonly personId: string;
  /** The creation time, in UTC and whole seconds (no zone conversion applies); `null` when the comment states none. */
  readonly created: CivilTime | null;
  /** The comment's text. */
  readonly text: string;
  /** The id of the thread's opening comment this comment replies to; `null` for an opening comment. */
  readonly parentId: string | null;
  /** `true` when the thread is resolved; meaningful on an opening comment only. */
  readonly done: boolean;
  /** The people mentioned in the text. */
  readonly mentions: readonly Mention[];
}

/** Argument of `Sheet.addThreadedComment`: `text` and `personId` are required. The {@link ThreadedComment} a read
 *  returns passes as is. */
export interface ThreadedCommentInput {
  /** The comment's id, a brace-wrapped GUID; omitted, one is generated, and an empty string fails with
   *  `StatusCode.InvalidArgument` (api-conventions §5 rule 30). */
  id?: string;
  /** The comment's text. */
  text: string;
  /** The cell a new thread is anchored to, a `CellAddress` or an A1 cell; omitted is A1. Ignored on a reply. */
  cell?: CellAddress | string;
  /** The id of the person who wrote the comment. */
  personId: string;
  /** The creation time, in UTC: a `Date` is read through its UTC getters and a `CivilTimeInput` is taken as UTC;
   *  milliseconds are dropped. Omitted is the current UTC time; a pinned clock (`Workbook.setPinnedNow`) is written as
   *  it is. A trailing `Z` is accepted and a numeric UTC offset is refused with `StatusCode.InvalidArgument`. */
  created?: DateInput | null;
  /** The id of the thread's opening comment to reply to; omitted or `null` opens a new thread, and `''` is
   *  `StatusCode.InvalidArgument`. */
  parentId?: string | null;
  /** `true` marks a new thread as resolved; default `false`. Ignored on a reply. */
  done?: boolean;
  /** The people mentioned in the text; omitted is none. */
  mentions?: readonly MentionInput[];
}

/** Argument of `Sheet.updateThreadedComment`: the keys to change; an omitted key keeps its value. No key has a
 *  cleared form, so `null` throws `TypeError`. */
export interface ThreadedCommentPatch {
  /** The new comment text; omitted leaves it unchanged, and an empty string empties it. */
  readonly text?: string;
  /** The new mention list, replacing the whole list; omitted leaves it unchanged. */
  readonly mentions?: readonly MentionInput[];
  /** Resolves (`true`) or reopens (`false`) the thread; accepted only on an opening comment, on a reply it fails with
   *  `StatusCode.InvalidArgument`. */
  readonly done?: boolean;
}

/** One entry of the workbook's person list. */
export interface Person {
  /** The person's id. */
  readonly id: string;
  /** The person's display name. */
  readonly displayName: string;
  /** The user id; `null` when the person has none. */
  readonly userId: string | null;
  /** The identity provider id; `null` when the person has none. */
  readonly providerId: string | null;
}

/** Argument of `Workbook.addPerson`. The {@link Person} a read returns passes as is. */
export interface PersonInput {
  /** The id; omitted generates a brace-wrapped GUID (deterministic under a pinned clock), and an empty string fails
   *  with `StatusCode.InvalidArgument` (api-conventions §5 rule 30). */
  id?: string;
  /** The person's display name. */
  displayName: string;
  /** The user id; omitted, `null` or an empty string means none. */
  userId?: string | null;
  /** The identity provider id; omitted or `null` means none, and an empty string fails with
   *  `StatusCode.InvalidArgument`. */
  providerId?: string | null;
}
