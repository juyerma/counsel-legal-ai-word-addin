import type { FastifyInstance } from "fastify";
import type { GitHubAuth } from "../auth/githubAuth";
import { sendApiError } from "../http/apiError";

/** Signing the service in to GitHub from the pane. Answers carry the sign-in's state, never a token or device code. */
export function registerAuthRoutes(app: FastifyInstance, deps: { auth: GitHubAuth }): void {
  const { auth } = deps;

  app.get("/v1/auth/github", () => auth.status());

  app.post("/v1/auth/github/device", async (request, reply) => {
    const status = await auth.startDeviceFlow();
    if (status.state === "signed_in" || status.state === "env") {
      return sendApiError(reply, 409, "protocol_error", "Already signed in to GitHub");
    }
    request.log.info({ state: status.state }, "GitHub sign-in requested");
    return status;
  });

  app.delete("/v1/auth/github/device", async (request) => {
    const status = await auth.cancelDeviceFlow();
    request.log.info({ state: status.state }, "GitHub sign-in cancelled");
    return status;
  });

  app.delete("/v1/auth/github", async (request) => {
    const status = await auth.signOut();
    request.log.info({ state: status.state }, "signed out of GitHub");
    return status;
  });
}
