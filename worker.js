import { onRequestPost } from './functions/api.js';

export default {
  fetch(request, env) {
    if (new URL(request.url).pathname === '/api' && request.method === 'POST')
      return onRequestPost({ request, env });
    return env.ASSETS.fetch(request);
  }
};
