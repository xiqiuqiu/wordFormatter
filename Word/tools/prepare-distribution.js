const fs = require("fs");
const path = require("path");
const { OfficeAddinManifest, OfficeApp } = require("office-addin-manifest");
const { generateSideloadFile } = require("office-addin-dev-settings/lib/sideload");

async function main() {
  const rootDir = path.resolve(__dirname, "..");
  const distDir = path.join(rootDir, "dist");
  const distributionDir = path.join(rootDir, "distribution");
  const manifestPath = path.join(distDir, "manifest.xml");

  if (!fs.existsSync(manifestPath)) {
    throw new Error("dist/manifest.xml was not found. Run the production build first.");
  }

  await fs.promises.mkdir(distributionDir, { recursive: true });
  await fs.promises.copyFile(manifestPath, path.join(distributionDir, "manifest.xml"));

  const manifest = await OfficeAddinManifest.readManifestFile(manifestPath);
  const sideloadPath = await generateSideloadFile(OfficeApp.Word, manifest);
  await fs.promises.copyFile(sideloadPath, path.join(distributionDir, "Launch-WordFormatter.docx"));

  console.log("Distribution assets are ready.");
}

main().catch((error) => {
  console.error(error instanceof Error ? error.message : String(error));
  process.exit(1);
});
