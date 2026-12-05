// Thin bridge: run the group's own surface measurement engine in one Node process.
// usage: node sections.mjs <path-to-surface_measurement.js>  (job JSON on stdin)
import {readFileSync} from 'node:fs';
import {pathToFileURL} from 'node:url';

const libPath = process.argv[2];
const {meshPlaneSection, circumferenceFits, surfacePathHits, reconstructSurfaceHit} =
  await import(pathToFileURL(libPath).href);
const job = JSON.parse(readFileSync(0, 'utf8'));

function measure(vertices, faces, origin, normal) {
  // meshPlaneSection returns a path record (path_faces / path_weights / value_mm)
  const ring = meshPlaneSection({vertices, faces, plane_origin: origin, plane_normal: normal}, true);
  const points = surfacePathHits(ring).map((hit) => reconstructSurfaceHit(vertices, faces, hit));
  const fit = circumferenceFits(points, normal);
  return {
    surface_mm: ring.value_mm,
    hull_mm: fit.basic_mm,
    n_points: points.length,
  };
}

const out = job.sections.map((section) => {
  try {
    return {id: section.id, ok: true, ...measure(job.vertices, job.faces, section.plane_origin, section.plane_normal)};
  } catch (error) {
    return {id: section.id, ok: false, error: String(error?.message ?? error)};
  }
});
process.stdout.write(JSON.stringify(out));
