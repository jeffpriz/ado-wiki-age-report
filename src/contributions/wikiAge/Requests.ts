const maxConcurrentRequests = 8;
const maxAttempts = 3;

export async function mapRequests<T, R>(items:T[], request:(item:T) => Promise<R>):Promise<R[]> {
    const results:R[] = new Array(items.length);
    let next = 0;
    let failed = false;

    async function worker():Promise<void> {
        while(!failed && next < items.length) {
            const index = next++;
            try {
                results[index] = await request(items[index]);
            }
            catch(error) {
                failed = true;
                throw error;
            }
        }
    }

    await Promise.all(Array.from({length:Math.min(maxConcurrentRequests, items.length)}, () => worker()));
    return results;
}

export async function retryRequest<T>(request:() => Promise<T>):Promise<T> {
    for(let attempt = 0; ; attempt++) {
        try {
            return await request();
        }
        catch(error) {
            const failure = error as {name?:string, status?:number} | null;
            const transient = failure && (failure.name === "NetworkException" ||
                failure.status === 429 || failure.status === 500 || failure.status === 502 ||
                failure.status === 503 || failure.status === 504);
            if(!transient || attempt >= maxAttempts - 1) throw error;
            await new Promise<void>(resolve => setTimeout(resolve, 250 * Math.pow(2, attempt)));
        }
    }
}
