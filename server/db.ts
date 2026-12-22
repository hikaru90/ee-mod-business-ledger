import { drizzle, type PostgresJsDatabase } from 'drizzle-orm/postgres-js'
import type { SQL } from 'drizzle-orm'
import type { Sql } from 'postgres'

/** The module's own tables (schema mod_business_ledger), reached with drizzle's `sql` templates. */
export type Db = { execute(query: SQL): Promise<unknown>; transaction<T>(fn: (tx: Db) => Promise<T>): Promise<T> }

const made = new WeakMap<Sql, Db>()
/** One drizzle per connection pool: making one sets the pool's parsers, once is enough. */
export function dbOf(sql: Sql): Db {
  let db = made.get(sql)
  if (!db) made.set(sql, (db = drizzle(sql) as PostgresJsDatabase as unknown as Db))
  return db
}

/** The rows of `execute`: postgres-js answers with the array itself. */
export function rows<T>(result: unknown): T[] {
  if (!Array.isArray(result)) throw new Error('business-ledger: the database answered with no rows array')
  return result as T[]
}
