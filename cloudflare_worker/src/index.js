function required(env, name) {
  const value = env[name];
  if (!value) {
    throw new Error(`Missing Worker configuration: ${name}`);
  }
  return value;
}

async function triggerJob(env) {
  const projectId = required(env, "NORTHFLANK_PROJECT_ID");
  const jobId = required(env, "NORTHFLANK_JOB_ID");
  const movieSlug = required(env, "MOVIE_SLUG");
  const apiToken = required(env, "NORTHFLANK_API_TOKEN");
  const showDate = new Intl.DateTimeFormat("en-CA", {
    timeZone: "Asia/Kolkata",
  }).format(new Date());
  const endpoint =
    `https://api.northflank.com/v1/projects/${encodeURIComponent(projectId)}` +
    `/jobs/${encodeURIComponent(jobId)}/runs`;

  const response = await fetch(endpoint, {
    method: "POST",
    headers: {
      Authorization: `Bearer ${apiToken}`,
      "Content-Type": "application/json",
    },
    body: JSON.stringify({
      runtimeEnvironment: {
        "MOVIE-SLUG": movieSlug,
        "SHOW-DATE": showDate,
      },
      deployment: {
        docker: {
          configType: "default",
        },
      },
    }),
  });

  const responseText = await response.text();
  if (!response.ok) {
    throw new Error(
      `Northflank job trigger failed (${response.status}): ${responseText}`,
    );
  }

  console.log(`Started Northflank job for ${movieSlug} on ${showDate}.`);
  return responseText;
}

export default {
  scheduled(_controller, env, context) {
    context.waitUntil(triggerJob(env));
  },

  async fetch(request, env) {
    const url = new URL(request.url);
    if (request.method !== "POST" || url.pathname !== "/trigger") {
      return new Response("Not found", { status: 404 });
    }

    const triggerSecret = env.TRIGGER_SECRET;
    if (!triggerSecret) {
      return new Response("Manual trigger is not configured", { status: 503 });
    }
    if (request.headers.get("Authorization") !== `Bearer ${triggerSecret}`) {
      return new Response("Unauthorized", { status: 401 });
    }

    try {
      const run = await triggerJob(env);
      return new Response(run, {
        status: 202,
        headers: { "Content-Type": "application/json" },
      });
    } catch (error) {
      console.error(error);
      return new Response("Could not start the Northflank job", { status: 502 });
    }
  },
};
