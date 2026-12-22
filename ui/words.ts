import { messageFns } from 'eigen-sdk/official'
import { uiLocale } from 'eigen-sdk/official/ui'
import { messages } from '../messages'

/** The module's own strings in the page's language (messages.ts), read at every call. */
export const m = messageFns(messages, uiLocale)
