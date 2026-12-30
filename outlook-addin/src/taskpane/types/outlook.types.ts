export interface MailboxUserProfile {
  readonly displayName: string;
  readonly emailAddress: string;
  readonly accountType?: string;
}

export type OutlookConnectionState =
  | { readonly status: "loading" }
  | {
      readonly status: "connected";
      readonly profile: MailboxUserProfile;
      readonly platform: string;
    }
  | {
      readonly status: "standalone";
      readonly message: string;
    }
  | {
      readonly status: "unsupported";
      readonly hostName: string;
      readonly message: string;
    }
  | {
      readonly status: "error";
      readonly message: string;
    };
