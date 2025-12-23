/**
 * Prisma client singleton.
 *
 * In Next.js (with hot reload) we want to avoid creating a new PrismaClient
 * on every request. The globalThis trick keeps one instance around.
 */
import { PrismaClient } from "@prisma/client";

// Add the client to the global type to avoid TS complaints on reuse.
const globalForPrisma = globalThis as unknown as {
  prisma?: PrismaClient;
};

export const prisma =
  globalForPrisma.prisma ??
  new PrismaClient({
    log: ["error", "warn"], // Keep the logs light for development
  });

if (process.env.NODE_ENV !== "production") {
  globalForPrisma.prisma = prisma;
}

