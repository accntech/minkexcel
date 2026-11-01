/** Yield when a cancellation signal needs event-loop access; avoid timers otherwise. */
export declare function checkpoint(signal?: AbortSignal): Promise<void>;
