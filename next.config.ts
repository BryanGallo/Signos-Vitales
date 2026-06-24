import type { NextConfig } from "next";

const nextConfig: NextConfig = {
    output: "standalone",
    webpack: (config, { isServer }) => {
        if (!isServer) {
            // Polyfill/fallback for Node.js modules used by xlsx, pizzip, etc.
            config.resolve.fallback = {
                ...config.resolve.fallback,
                fs: false,
                path: false,
                crypto: false,
                stream: false,
                buffer: false,
                process: false,
            };
        }
        return config;
    },
};

export default nextConfig;
