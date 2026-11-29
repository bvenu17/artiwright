import { anchorFor, emuToPx, newCreationId, newTimestamp, type pb, pxToEmu } from "@artiwright/model";
import { TokenError } from "@artiwright/tokens";
import type { MessageInitShape } from "@bufbuild/protobuf";

export interface CommentAuthorInput {
  name: string;
  /** Default: the first letters of the first two words of the name. */
  initials?: string;
  /** Account id, such as an e-mail address. */
  userId?: string;
  /** Identity provider: "None" (default), "AD" or "Windows Live". */
  providerId?: string;
}

/** Someone who writes comments. */
export class CommentAuthor {
  readonly creationId = newCreationId();

  constructor(
    /** Name, initials and account, as given to deck.comments.setAuthor(). */
    readonly input: Readonly<CommentAuthorInput>,
  ) {
    if (!input.name?.trim()) throw new TokenError("A comment author needs a name.", "name");
  }

  /** The author's name, as shown in PowerPoint's comments pane. */
  get name(): string {
    return this.input.name;
  }

  /** @internal An author read from a file, keeping its id. */
  static imported(proto: pb.CommentAuthor): CommentAuthor {
    const input: CommentAuthorInput = { name: proto.name || "Unknown" };
    if (proto.initials) input.initials = proto.initials;
    if (proto.userId) input.userId = proto.userId;
    if (proto.providerId) input.providerId = proto.providerId;
    const author = new CommentAuthor(input);
    Object.defineProperty(author, "creationId", { value: proto.id });
    return author;
  }

  toProto(): MessageInitShape<typeof pb.CommentAuthorSchema> {
    return {
      id: this.creationId,
      name: this.input.name,
      initials: this.input.initials ?? "",
      userId: this.input.userId ?? "",
      providerId: this.input.providerId ?? "",
    };
  }
}

export interface CommentReplyInput {
  text: string;
  /** Author name; default: the deck's current author. */
  author?: string;
}

interface Reply {
  creationId: string;
  author: CommentAuthor;
  text: string;
  created: string;
}

/** A threaded comment on a slide or one of its objects. */
export class SlideComment {
  readonly creationId = newCreationId();
  /** When the thread was started (ISO 8601). */
  readonly created = newTimestamp();
  private readonly replies: Reply[] = [];
  private closed: boolean;

  constructor(
    /** The comment text. */
    readonly text: string,
    /** Who started the thread. */
    readonly author: CommentAuthor,
    private on: { id: string; creationId: string } | undefined,
    /** Marker position in px, for comments on the slide. */
    readonly at: { x: number; y: number } | undefined,
    private readonly authorFor: (name?: string) => CommentAuthor,
    resolved = false,
  ) {
    if (typeof text !== "string" || !text.trim()) throw new TokenError("A comment needs text.", "text");
    this.closed = resolved;
  }

  /** @internal A thread read from a file, keeping its ids and dates. */
  static imported(
    proto: pb.Comment,
    authorById: (id: string) => CommentAuthor,
    authorFor: (name?: string) => CommentAuthor,
    target: { id: string; creationId: string } | undefined,
  ): SlideComment {
    const at =
      proto.x !== undefined || proto.y !== undefined
        ? { x: emuToPx(Number(proto.x ?? 0n)), y: emuToPx(Number(proto.y ?? 0n)) }
        : undefined;
    const c = new SlideComment(
      proto.text || " ",
      authorById(proto.authorId),
      target,
      at,
      authorFor,
      proto.resolved,
    );
    Object.defineProperty(c, "creationId", { value: proto.id });
    Object.defineProperty(c, "created", { value: proto.created });
    for (const r of proto.replies) {
      c.replies.push({ creationId: r.id, author: authorById(r.authorId), text: r.text, created: r.created });
    }
    return c;
  }

  /** The object the thread is on ({ id, creationId }); undefined for the slide itself. */
  get target(): { id: string; creationId: string } | undefined {
    return this.on;
  }

  /** @internal The object was removed: the thread stays, on the slide. */
  detach(): void {
    this.on = undefined;
  }

  /** Agent-facing anchor, e.g. `th_7Q2M4K9A`. */
  get id(): string {
    return anchorFor("th", this.creationId);
  }

  /** Whether the thread is resolved. */
  get resolved(): boolean {
    return this.closed;
  }

  /** The replies, oldest first. */
  get thread(): ReadonlyArray<{ author: string; text: string; created: string }> {
    return this.replies.map((r) => ({ author: r.author.name, text: r.text, created: r.created }));
  }

  /** Adds a reply: `comment.reply("Fixed in v2", { author: "Lin Wei" })`. */
  reply(text: string, options: { author?: string } = {}): this {
    if (typeof text !== "string" || !text.trim()) throw new TokenError("A reply needs text.", "text");
    this.replies.push({
      creationId: newCreationId(),
      author: this.authorFor(options.author),
      text,
      created: newTimestamp(),
    });
    return this;
  }

  /** Marks the thread resolved (PowerPoint hides it unless resolved threads are shown). */
  resolve(): this {
    this.closed = true;
    return this;
  }

  /** Opens a resolved thread again. */
  reopen(): this {
    this.closed = false;
    return this;
  }

  toProto(): MessageInitShape<typeof pb.CommentSchema> {
    const out: MessageInitShape<typeof pb.CommentSchema> = {
      id: this.creationId,
      authorId: this.author.creationId,
      text: this.text,
      created: this.created,
      targetId: this.on?.creationId ?? "",
      replies: this.replies.map((r) => ({
        id: r.creationId,
        authorId: r.author.creationId,
        text: r.text,
        created: r.created,
      })),
      resolved: this.closed,
    };
    if (this.at) {
      out.x = BigInt(pxToEmu(this.at.x));
      out.y = BigInt(pxToEmu(this.at.y));
    }
    return out;
  }
}
