"""
demo.py – Populate the registry with real-world DL datasets and export.
"""
import sys
sys.path.insert(0, "/home/claude")

from dataset_registry import DatasetRegistry

reg = DatasetRegistry("/home/claude/datasets.json")

# ── Add well-known datasets ───────────────────────────────────────────────────

reg.add(
    address="/data/imagenet/ILSVRC2012/train",
    database_name="ImageNet-1K",
    terminal_type="camera",
    feature_tag="cls, top-1, top-5",
    gps={"lat": 0.0, "lon": 0.0, "alt": 0.0},
    srs_period="2009-2012",
    aging_factor=0.80,
    presinr=34.2,
    data_shape={"H": 224, "W": 224, "C": 3, "N": 1281167},
    split="train",
    license="custom (non-commercial)",
    num_classes=1000,
    annotation_fmt="ImageFolder",
    tags=["benchmark", "large-scale", "classification"],
    notes="Original ILSVRC challenge training split.",
)

reg.add(
    address="/data/coco/2017/train2017",
    database_name="MS-COCO 2017",
    terminal_type="camera",
    feature_tag="det, seg, kpt, cap",
    gps={"lat": 0.0, "lon": 0.0, "alt": 0.0},
    srs_period="2014-2017",
    aging_factor=0.88,
    presinr=31.7,
    data_shape={"H": -1, "W": -1, "C": 3, "N": 118287},
    split="train",
    license="CC-BY-4.0",
    num_classes=80,
    annotation_fmt="COCO",
    tags=["benchmark", "detection", "segmentation", "keypoint"],
    notes="80 object categories; bounding boxes + instance masks + keypoints.",
)

reg.add(
    address="/data/cityscapes/leftImg8bit/train",
    database_name="Cityscapes",
    terminal_type="camera",
    feature_tag="sem-seg, inst-seg",
    gps={"lat": 51.0, "lon": 10.0, "alt": 200.0},
    srs_period="2013-2016",
    aging_factor=0.75,
    presinr=29.8,
    data_shape={"H": 1024, "W": 2048, "C": 3, "N": 2975},
    split="train",
    license="custom (research)",
    num_classes=35,
    annotation_fmt="Cityscapes",
    tags=["autonomous-driving", "segmentation", "urban"],
    notes="High-resolution urban street scenes collected in 50 cities.",
)

reg.add(
    address="/data/kitti/object/training",
    database_name="KITTI Object",
    terminal_type="LiDAR+camera",
    feature_tag="det-3d, depth",
    gps={"lat": 49.0, "lon": 8.4, "alt": 115.0},
    srs_period="2011-2013",
    aging_factor=0.70,
    presinr=27.5,
    data_shape={"H": 375, "W": 1242, "C": 3, "N": 7481},
    split="train",
    license="CC-BY-NC-SA-3.0",
    num_classes=8,
    annotation_fmt="KITTI",
    tags=["autonomous-driving", "LiDAR", "3D-detection"],
    notes="Velodyne 64-beam LiDAR + stereo camera; 7 object categories.",
)

reg.add(
    address="s3://openimages-v7/train",
    database_name="Open Images V7",
    terminal_type="camera",
    feature_tag="cls, det, seg, rel",
    gps={"lat": 0.0, "lon": 0.0, "alt": 0.0},
    srs_period="2016-2022",
    aging_factor=0.92,
    presinr=33.1,
    data_shape={"H": -1, "W": -1, "C": 3, "N": 1743042},
    split="train",
    license="CC-BY-4.0",
    num_classes=600,
    annotation_fmt="OpenImages",
    tags=["benchmark", "large-scale", "detection", "relation"],
    notes="~9M images; 600 categories with bounding boxes, 350 with segments.",
)

reg.add(
    address="/data/nuScenes/v1.0-trainval",
    database_name="nuScenes",
    terminal_type="LiDAR+camera+radar",
    feature_tag="det-3d, tracking, prediction",
    gps={"lat": 1.28, "lon": 103.83, "alt": 15.0},
    srs_period="2018-2019",
    aging_factor=0.85,
    presinr=30.2,
    data_shape={"H": 900, "W": 1600, "C": 3, "N": 28130},
    split="train",
    license="CC-BY-NC-SA-4.0",
    num_classes=23,
    annotation_fmt="nuScenes",
    tags=["autonomous-driving", "multi-modal", "radar", "LiDAR"],
    notes="1000 scenes, 6 cameras, 1 LiDAR, 5 radars; Singapore & Boston.",
)

reg.add(
    address="gs://waymo-open-dataset-v-1-4-1/individual_files/training",
    database_name="Waymo Open Dataset",
    terminal_type="LiDAR+camera",
    feature_tag="det-3d, seg-3d, tracking",
    gps={"lat": 37.4, "lon": -122.1, "alt": 10.0},
    srs_period="2019-2023",
    aging_factor=0.95,
    presinr=35.6,
    data_shape={"H": 886, "W": 1920, "C": 3, "N": 798},
    split="train",
    license="Waymo Dataset License",
    num_classes=4,
    annotation_fmt="tfrecord",
    tags=["autonomous-driving", "LiDAR", "large-scale", "high-res"],
    notes="5 cameras, 5 LiDARs; 1150 segments at 10 Hz; Bay Area & Phoenix.",
)

reg.add(
    address="/data/shapenet/ShapeNetCore.v2",
    database_name="ShapeNet Core v2",
    terminal_type="synthetic-3D",
    feature_tag="cls-3d, part-seg",
    gps={"lat": 0.0, "lon": 0.0, "alt": 0.0},
    srs_period="2015",
    aging_factor=0.72,
    presinr=None,
    data_shape={"H": -1, "W": -1, "C": -1, "N": 51300},
    split="all",
    license="custom (research)",
    num_classes=55,
    annotation_fmt="OBJ/ShapeNet",
    tags=["3D", "point-cloud", "mesh", "synthetic"],
    notes="3D CAD models in 55 common object categories.",
)

# ── Demonstrate query / list ──────────────────────────────────────────────────

print("\n=== list_addresses (all) ===")
for addr, name in reg.list_addresses():
    print(f"  {name:<25} → {addr}")

print("\n=== list_by_label('terminal_type') ===")
for terminal, addrs in reg.list_by_label("terminal_type").items():
    print(f"  [{terminal}]")
    for a in addrs:
        print(f"     {a}")

print("\n=== query: split=train, min_aging_factor=0.85 ===")
hits = reg.query(split="train", min_aging_factor=0.85)
for h in hits:
    print(f"  {h['database_name']}  aging={h['aging_factor']}  presinr={h['presinr']}")

# ── Modify & delete demo ──────────────────────────────────────────────────────
ids = list(reg._data.keys())
first_id = ids[0]
print(f"\n=== modify id={first_id[:8]}… (update aging_factor) ===")
reg.modify(first_id, aging_factor=0.81, notes="Updated aging factor after re-evaluation.")

# ── Summary ───────────────────────────────────────────────────────────────────
reg.summary()

# ── Export ────────────────────────────────────────────────────────────────────
reg.to_excel("/home/claude/datasets.xlsx")
