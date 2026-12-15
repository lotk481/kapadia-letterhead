import { insertLetterhead, removeLetterhead } from "./apply.js";
import { messages } from "./messages.js";
import { createSession } from "./word.js";
import { payload } from "../generated/payload.js";

function session() {
  if (typeof Word === "undefined" || typeof Office === "undefined") {
    throw new Error("Open this page in Word to use the letterhead.");
  }
  return createSession({ Word, Office });
}

export async function runInsert() {
  return insertLetterhead(session(), payload);
}

export async function runRemove() {
  return removeLetterhead(session());
}

export { messages };
