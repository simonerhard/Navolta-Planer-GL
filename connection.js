const temporaryStatuses = new Set([408, 429, 500, 502, 503, 504]);
const plannerBackoff = {until:0,status:503};
const bucketBackoff = {until:0,status:503};
let throttledUntil = 0;
export const wait = ms => new Promise(resolve => setTimeout(resolve,ms));

function unavailable(status,retryAt) {
  return Object.assign(new Error('Microsoft Planner ist vorübergehend nicht erreichbar.'),{
    temporary:true,status,retryAt
  });
}

function retryAfter(headers) {
  const value=headers?.get('Retry-After');
  if(!value) return 0;
  return /^\d+$/.test(value)?Number(value)*1000:Math.max(0,Date.parse(value)-Date.now())||0;
}

export async function fetchPlanner(url,options={}) {
  const read=(options.method||'GET')==='GET';
  const backoff=new URL(url).pathname.endsWith('/buckets')?bucketBackoff:plannerBackoff;
  for(let attempt=0; ;attempt++) {
    const now=Date.now();
    if(throttledUntil>now) throw unavailable(429,Math.max(throttledUntil,backoff.until));
    if(backoff.until>now) throw unavailable(backoff.status,backoff.until);
    let response;
    try {
      response=await fetch(url,{cache:'no-store',signal:AbortSignal.timeout(12000),...options});
    } catch(error) {
      if(!(error instanceof TypeError)&&error.name!=='TimeoutError') throw error;
    }
    if(response&&!temporaryStatuses.has(response.status)) return response;
    const status=response?.status??503;
    const delay=Math.max(1200*2**attempt,retryAfter(response?.headers));
    backoff.status=status;
    backoff.until=Math.max(backoff.until,Date.now()+delay);
    // Honour throttling across calls. A bucket service error need not block task reads.
    if(status===429) throttledUntil=Math.max(throttledUntil,backoff.until);
    // Planner writes can have taken effect even if the response was lost.
    if(!read||attempt>=2||delay>8000) throw unavailable(status,backoff.until);
    await wait(Math.max(0,backoff.until-Date.now())+25);
  }
}
