/* eslint-disable no-undef */

const fs = require("node:fs");
const path = require("node:path");
const webpack = require("webpack");
const devCerts = require("office-addin-dev-certs");
const CopyWebpackPlugin = require("copy-webpack-plugin");

const urlDev = "https://localhost:3000/";

function getApplicationMetadata() {
  const manifest = fs.readFileSync(path.resolve(__dirname, "manifest.xml"), "utf8");
  const settings = fs.readFileSync(
    path.resolve(__dirname, "../../CS/Properties/Settings.settings"),
    "utf8"
  );
  const name = /<DisplayName\s+DefaultValue="([^"]+)"\s*\/>/.exec(manifest)?.[1];
  const description = /<Description\s+DefaultValue="([^"]+)"\s*\/>/.exec(manifest)?.[1];
  const version = /<Version>([^<]+)<\/Version>/.exec(manifest)?.[1];
  const releaseDateValue = /<Setting Name="App_ReleaseDate"[\s\S]*?<Value Profile="\(Default\)">([^<]+)<\/Value>/.exec(settings)?.[1];
  const releaseDateParts = releaseDateValue && /^(\d{1,2})\/(\d{1,2})\/(\d{4})/.exec(releaseDateValue);

  if (!name || !description || !version || !releaseDateParts) {
    throw new Error("Unable to read the add-in name, description, version, or release date from project metadata.");
  }

  const [, month, day, year] = releaseDateParts;
  const monthName = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"][Number(month) - 1];
  if (!monthName) {
    throw new Error("The configured add-in release date contains an invalid month.");
  }

  return {
    name,
    description,
    version,
    releaseDate: `${day.padStart(2, "0")}-${monthName}-${year}`,
  };
}

function getProductionBaseUrl() {
  const configuredUrl = process.env.EXCELTOOLS_WEB_PRODUCTION_URL;
  if (!configuredUrl) {
    throw new Error("Set EXCELTOOLS_WEB_PRODUCTION_URL to the HTTPS base URL for the production add-in.");
  }

  const url = new URL(configuredUrl);
  if (url.protocol !== "https:" || url.username || url.password || url.search || url.hash) {
    throw new Error("EXCELTOOLS_WEB_PRODUCTION_URL must be an HTTPS base URL without credentials, a query, or a fragment.");
  }

  const path = url.pathname.endsWith("/") ? url.pathname : `${url.pathname}/`;
  return `${url.origin}${path}`;
}

async function getHttpsOptions() {
  const httpsOptions = await devCerts.getHttpsServerOptions();
  return { ca: httpsOptions.ca, key: httpsOptions.key, cert: httpsOptions.cert };
}

module.exports = async (env, options) => {
  const dev = options.mode === "development";
  const urlProd = dev ? urlDev : getProductionBaseUrl();
  const config = {
    devtool: "source-map",
    entry: {
      react: ["react", "react-dom"],
      taskpane: {
        import: ["./src/taskpane/index.tsx"],
        dependOn: "react",
      },
    },
    output: {
      clean: true,
    },
    resolve: {
      extensions: [".ts", ".tsx", ".html", ".js"],
    },
    module: {
      rules: [
        {
          test: /\.tsx?$/,
          exclude: /node_modules/,
          use: "ts-loader",
        },
        {
          test: /\.(png|jpg|jpeg|ttf|woff|woff2|gif|ico)$/,
          type: "asset/resource",
          generator: {
            filename: "assets/[name][ext][query]",
          },
        },
      ],
    },
    plugins: [
      new webpack.DefinePlugin({
        __APP_METADATA__: JSON.stringify(getApplicationMetadata()),
      }),
      new CopyWebpackPlugin({
        patterns: [
          {
            from: "assets/*",
            to: "assets/[name][ext][query]",
          },
          {
            from: "src/taskpane/taskpane.html",
            to: "taskpane.html",
            transform(content) {
              return content
                .toString()
                .replace(
                  "</body>",
                  '<script defer src="react.js"></script><script defer src="taskpane.js"></script></body>'
                );
            },
          },
          {
            from: "manifest*.xml",
            to: "[name]" + "[ext]",
            transform(content) {
              if (dev) {
                return content;
              } else {
                return content.toString().replaceAll(urlDev, urlProd);
              }
            },
          },
        ],
      }),
    ],
    devServer: {
      hot: true,
      server: {
        type: "https",
        options: env.WEBPACK_BUILD || options.https !== undefined ? options.https : await getHttpsOptions(),
      },
      port: process.env.npm_package_config_dev_server_port || 3000,
    },
  };

  return config;
};
