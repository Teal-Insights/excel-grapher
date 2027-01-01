# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

<!-- version list -->

## v26.1.1 (2027-01-01)

### Bug Fixes

- **core,exporter**: Preserve error sentinels in large broadcasts and intermediate arrays
  ([#1191](https://github.com/Teal-Insights/excel-grapher/pull/1191),
  [`f18739d`](https://github.com/Teal-Insights/excel-grapher/commit/f18739dd2496b87aed5defeb2447fb791b4f65a6))

- **core,exporter**: Preserve per-cell error arrays in element-wise operators
  ([#1191](https://github.com/Teal-Insights/excel-grapher/pull/1191),
  [`f18739d`](https://github.com/Teal-Insights/excel-grapher/commit/f18739dd2496b87aed5defeb2447fb791b4f65a6))


## v26.1.0 (2026-12-31)

### Bug Fixes

- **core**: Count date and time cells as Excel serials in AVERAGEA ranges
  ([#1189](https://github.com/Teal-Insights/excel-grapher/pull/1189),
  [`c1b0e49`](https://github.com/Teal-Insights/excel-grapher/commit/c1b0e4932aaf31ea60a835a68dce9d507b0dfcf8))

### Features

- **core**: Implement AVERAGEA with KB 78113 zero snapping
  ([#1189](https://github.com/Teal-Insights/excel-grapher/pull/1189),
  [`c1b0e49`](https://github.com/Teal-Insights/excel-grapher/commit/c1b0e4932aaf31ea60a835a68dce9d507b0dfcf8))


## v26.0.0 (2026-12-31)

### Bug Fixes

- **grapher**: Verify gzip EOF, serialize temporal node values, normalize cache params, and catch
  ImportError ([#1190](https://github.com/Teal-Insights/excel-grapher/pull/1190),
  [`da4e2c1`](https://github.com/Teal-Insights/excel-grapher/commit/da4e2c17cdd669305962659a4721854575480971))

### Features

- **grapher**: Split graph serialization from caching
  ([#1190](https://github.com/Teal-Insights/excel-grapher/pull/1190),
  [`da4e2c1`](https://github.com/Teal-Insights/excel-grapher/commit/da4e2c17cdd669305962659a4721854575480971))


## v25.11.2 (2026-12-31)

### Bug Fixes

- **grapher**: Budget max_edges against stored compact edges
  ([#1188](https://github.com/Teal-Insights/excel-grapher/pull/1188),
  [`9a3e907`](https://github.com/Teal-Insights/excel-grapher/commit/9a3e9072f3ae55e6fce5515a29c01fa7ea8e4ce4))

- **grapher**: Fix array-IF precheck, frontier diagnostics, and exact rect union
  ([#1188](https://github.com/Teal-Insights/excel-grapher/pull/1188),
  [`9a3e907`](https://github.com/Teal-Insights/excel-grapher/commit/9a3e9072f3ae55e6fce5515a29c01fa7ea8e4ce4))


## v25.11.1 (2026-12-31)

### Bug Fixes

- **grapher,exporter**: Eliminate per-consumer path cache, preserve guard merge order, and avoid
  staging range counts ([#1185](https://github.com/Teal-Insights/excel-grapher/pull/1185),
  [`e69e87f`](https://github.com/Teal-Insights/excel-grapher/commit/e69e87f94116fd00fad0c5b70303b6864b9d56ff))

### Performance Improvements

- **grapher**: Add range-aware disjoint fast paths to sheet and series quotients
  ([#1185](https://github.com/Teal-Insights/excel-grapher/pull/1185),
  [`e69e87f`](https://github.com/Teal-Insights/excel-grapher/commit/e69e87f94116fd00fad0c5b70303b6864b9d56ff))

- **grapher,exporter**: Add range-aware fast paths in downstream graph consumers
  ([#1185](https://github.com/Teal-Insights/excel-grapher/pull/1185),
  [`e69e87f`](https://github.com/Teal-Insights/excel-grapher/commit/e69e87f94116fd00fad0c5b70303b6864b9d56ff))

- **grapher,exporter**: Add range-aware fast paths in subgraph slicing and inverted-tree helpers
  ([#1185](https://github.com/Teal-Insights/excel-grapher/pull/1185),
  [`e69e87f`](https://github.com/Teal-Insights/excel-grapher/commit/e69e87f94116fd00fad0c5b70303b6864b9d56ff))

### Testing

- **suite**: Guard view boundaries and cover selection hooks
  ([#1186](https://github.com/Teal-Insights/excel-grapher/pull/1186),
  [`a4a2a37`](https://github.com/Teal-Insights/excel-grapher/commit/a4a2a37b34cd863ef30cb4d318ef8c9b46275bca))

- **suite**: Reuse export runtime sources and select affected tests
  ([#1186](https://github.com/Teal-Insights/excel-grapher/pull/1186),
  [`a4a2a37`](https://github.com/Teal-Insights/excel-grapher/commit/a4a2a37b34cd863ef30cb4d318ef8c9b46275bca))


## v25.11.0 (2026-12-30)

### Bug Fixes

- **grapher**: Fix nested dynamic INDEX, SWITCH deps, graph-only replace, and indexed range
  validation ([#1184](https://github.com/Teal-Insights/excel-grapher/pull/1184),
  [`1bcf7e4`](https://github.com/Teal-Insights/excel-grapher/commit/1bcf7e4efe63afc83c06fc0809b524aec9647c56))

### Features

- **grapher**: Extract static precedents per R1C1 shape and emit compact range edges
  ([#1184](https://github.com/Teal-Insights/excel-grapher/pull/1184),
  [`1bcf7e4`](https://github.com/Teal-Insights/excel-grapher/commit/1bcf7e4efe63afc83c06fc0809b524aec9647c56))


## v25.10.0 (2026-12-30)

### Bug Fixes

- **grapher**: Recompute split-range guards, defer index refresh, and stabilize hub order
  ([#1182](https://github.com/Teal-Insights/excel-grapher/pull/1182),
  [`64145ed`](https://github.com/Teal-Insights/excel-grapher/commit/64145edd696ebacb60c48d12d39074f4fcfa3362))

### Continuous Integration

- **release**: Retry GitHub release publishing and recover unpublished tags
  ([#1183](https://github.com/Teal-Insights/excel-grapher/pull/1183),
  [`4ccbdb2`](https://github.com/Teal-Insights/excel-grapher/commit/4ccbdb2e763cb4da0ba80abe19644757c2b24f4d))

### Features

- **grapher**: Add compact range-edge storage and lazy spatial index
  ([#1182](https://github.com/Teal-Insights/excel-grapher/pull/1182),
  [`64145ed`](https://github.com/Teal-Insights/excel-grapher/commit/64145edd696ebacb60c48d12d39074f4fcfa3362))

- **grapher**: Add compact range-edge storage and spatial index
  ([#1182](https://github.com/Teal-Insights/excel-grapher/pull/1182),
  [`64145ed`](https://github.com/Teal-Insights/excel-grapher/commit/64145edd696ebacb60c48d12d39074f4fcfa3362))


## v25.9.0 (2026-12-30)

### Bug Fixes

- **grapher,evaluator**: Harden edgeless validation, leaf parity, cache versions, and docs
  ([#1177](https://github.com/Teal-Insights/excel-grapher/pull/1177),
  [`2848bf8`](https://github.com/Teal-Insights/excel-grapher/commit/2848bf81191f794da11cf55de875c0413b2d95ef))

### Features

- **grapher**: Support edge-less node collection mode for lazy evaluation
  ([#1177](https://github.com/Teal-Insights/excel-grapher/pull/1177),
  [`2848bf8`](https://github.com/Teal-Insights/excel-grapher/commit/2848bf81191f794da11cf55de875c0413b2d95ef))


## v25.8.0 (2026-12-30)

### Bug Fixes

- **grapher,cli**: Align edge budget with rebuilt edge_count under max_depth and expose --max-edges
  ([#1176](https://github.com/Teal-Insights/excel-grapher/pull/1176),
  [`0779a1c`](https://github.com/Teal-Insights/excel-grapher/commit/0779a1c3ad639348ebf3c601f3134bcf3e481191))

- **grapher,cli**: Count frontier back-edges at max_depth and forward --max-edges in smoke-test
  ([#1176](https://github.com/Teal-Insights/excel-grapher/pull/1176),
  [`0779a1c`](https://github.com/Teal-Insights/excel-grapher/commit/0779a1c3ad639348ebf3c601f3134bcf3e481191))

### Features

- **grapher**: Fail fast with an edge-count estimate and budget in create_dependency_graph
  ([#1176](https://github.com/Teal-Insights/excel-grapher/pull/1176),
  [`0779a1c`](https://github.com/Teal-Insights/excel-grapher/commit/0779a1c3ad639348ebf3c601f3134bcf3e481191))

### Performance Improvements

- **grapher**: Bound pre-check memory, speed up range scan, and fix pattern grouping
  ([#1176](https://github.com/Teal-Insights/excel-grapher/pull/1176),
  [`0779a1c`](https://github.com/Teal-Insights/excel-grapher/commit/0779a1c3ad639348ebf3c601f3134bcf3e481191))


## v25.7.4 (2026-12-30)

### Bug Fixes

- **grapher**: Canonicalize defined-name and target root coordinates
  ([#1175](https://github.com/Teal-Insights/excel-grapher/pull/1175),
  [`7be14a9`](https://github.com/Teal-Insights/excel-grapher/commit/7be14a957298004009f86844e968323c4f8303e4))

- **grapher**: Keep lookup consistency fail-closed and support cached MATCH
  ([#1178](https://github.com/Teal-Insights/excel-grapher/pull/1178),
  [`1ef0ae3`](https://github.com/Teal-Insights/excel-grapher/commit/1ef0ae353ee05a2b8d76b0ae5d3352c31f2d7e33))

### Performance Improvements

- **core,grapher**: Fast-path quoted keys in normalize_key and skip re-normalizing builder edges
  ([#1175](https://github.com/Teal-Insights/excel-grapher/pull/1175),
  [`7be14a9`](https://github.com/Teal-Insights/excel-grapher/commit/7be14a957298004009f86844e968323c4f8303e4))

- **grapher**: Narrow non-literal HLOOKUP/VLOOKUP index arguments before range expansion
  ([#1178](https://github.com/Teal-Insights/excel-grapher/pull/1178),
  [`1ef0ae3`](https://github.com/Teal-Insights/excel-grapher/commit/1ef0ae353ee05a2b8d76b0ae5d3352c31f2d7e33))


## v25.7.3 (2026-12-30)

### Bug Fixes

- **core**: Return 0.0 from NPV over non-numeric ranges
  ([#1169](https://github.com/Teal-Insights/excel-grapher/pull/1169),
  [`ae3dda6`](https://github.com/Teal-Insights/excel-grapher/commit/ae3dda620941231cc5bb3d57803bd2c3d0f264b2))

### Documentation

- **core**: Document NPV rate -1 error precedence
  ([#1169](https://github.com/Teal-Insights/excel-grapher/pull/1169),
  [`ae3dda6`](https://github.com/Teal-Insights/excel-grapher/commit/ae3dda620941231cc5bb3d57803bd2c3d0f264b2))


## v25.7.2 (2026-12-29)

### Bug Fixes

- **core**: Snap near-zero SUM and AVERAGE cancellation residue to 0.0
  ([`6c61b96`](https://github.com/Teal-Insights/excel-grapher/commit/6c61b96354f87ce507bce8da384144f32c686ccc))


## v25.7.1 (2026-12-29)

### Bug Fixes

- **core**: Skip error cells in approximate lookup scans
  ([`4e22071`](https://github.com/Teal-Insights/excel-grapher/commit/4e2207105caba06eb661fbfa9105d5129377359f))


## v25.7.0 (2026-12-29)

### Bug Fixes

- **core**: Coerce dates in to_number and return #VALUE! on YEAR/MONTH/DAY arity errors
  ([`a496894`](https://github.com/Teal-Insights/excel-grapher/commit/a4968945c52a65988c5ba477759cc360df41efc6))

- **core**: Unify TEXT date rounding and tighten format edge cases
  ([`5f7347b`](https://github.com/Teal-Insights/excel-grapher/commit/5f7347b29fb37910f5065b6c725cbf26c9ed12f0))

### Features

- **core**: Parse Excel custom format codes in TEXT
  ([`a25f41c`](https://github.com/Teal-Insights/excel-grapher/commit/a25f41c43b069b442c2eb2acde311736f00f51fd))


## v25.6.5 (2026-12-29)

### Bug Fixes

- **core**: Apply 15-significant-digit precision to criteria functions
  ([`d5fcaca`](https://github.com/Teal-Insights/excel-grapher/commit/d5fcaca7f974ba7b0f45e27a1f95a5ca0b6c5944))

- **core**: Compare numbers using Excel's 15 significant digits
  ([`1f7053a`](https://github.com/Teal-Insights/excel-grapher/commit/1f7053ae799f18a79f91bcd40f30fb72ca882ecb))


## v25.6.4 (2026-12-29)

### Bug Fixes

- **evaluator**: Bound Python call-stack depth on deep formula chains
  ([`154331c`](https://github.com/Teal-Insights/excel-grapher/commit/154331c4c6cd121c0c72812ba79778ff70c81575))

- **evaluator**: Guard nested formulas and preserve callbacks and warnings on unwind
  ([`17a2286`](https://github.com/Teal-Insights/excel-grapher/commit/17a22867527ca050ec793b703a3b7d03fc5f4177))

- **evaluator**: Isolate _call_stack_set and _warning_index in nested trampolines
  ([`2203861`](https://github.com/Teal-Insights/excel-grapher/commit/220386142202ade9e1824c51ecffeb56e614cacb))


## v25.6.3 (2026-12-29)

### Bug Fixes

- **core**: Snap top-level +/- cancellation residue to 0.0 (KB 78113)
  ([`55267f9`](https://github.com/Teal-Insights/excel-grapher/commit/55267f997fad1c87c5ead308fbbfbd7b2692e9ce))

### Refactoring

- **core**: Share Pratt loop between root and nested expression parsing
  ([`977416c`](https://github.com/Teal-Insights/excel-grapher/commit/977416c50240059f86af328009d352826a7a55fc))


## v25.6.2 (2026-12-29)

### Bug Fixes

- **core**: Support '#' format in TEXT
  ([`4995e01`](https://github.com/Teal-Insights/excel-grapher/commit/4995e013c4ea0be177a0180bf51a27f47b42d662))

### Refactoring

- **core**: Name fixed TEXT format fields
  ([`b9db2b2`](https://github.com/Teal-Insights/excel-grapher/commit/b9db2b28e30a7e3348630555f75aafa854682a4d))


## v25.6.1 (2026-12-29)

### Bug Fixes

- **core**: Match live Excel semantics across worksheet functions
  ([`420a6b4`](https://github.com/Teal-Insights/excel-grapher/commit/420a6b4179a00e8c2f8ded70c46d3f472b91caaa))

### Testing

- **utils**: Wrap xlwings App launch failures in ExcelRecalculationError
  ([`be4ecc8`](https://github.com/Teal-Insights/excel-grapher/commit/be4ecc8299679e320f9b400de3115e7ebc3861c6))


## v25.6.0 (2026-12-29)

### Bug Fixes

- **core**: Align AVERAGEIF shape check and numeric filtering with Excel
  ([`ffdee69`](https://github.com/Teal-Insights/excel-grapher/commit/ffdee69d417025989a28ceb507ba56de7e227090))

### Continuous Integration

- **release**: Serialize release workflow runs with concurrency group
  ([`47c8453`](https://github.com/Teal-Insights/excel-grapher/commit/47c8453a76b26e3370e062b901a3550ebe0a2f02))

### Features

- **core**: Support Excel top-left-anchor resizing for SUMIF and AVERAGEIF
  ([`d20d371`](https://github.com/Teal-Insights/excel-grapher/commit/d20d3716f33faecf820082c4d3195f80784eaa9d))


## v25.5.1 (2026-12-28)

### Bug Fixes

- **core**: Coerce blank cells to other operand type in comparisons
  ([`6132039`](https://github.com/Teal-Insights/excel-grapher/commit/6132039d21d3d7cf88ec6cb03b3e5306a4ac5c68))

- **core**: Match Excel identifier boundaries for defined names
  ([`8349845`](https://github.com/Teal-Insights/excel-grapher/commit/8349845892f09dcddfd93bfed92ad6bdfc0eb33b))

- **core**: Normalize ROUND and ROUNDDOWN to 15 significant digits
  ([`591744d`](https://github.com/Teal-Insights/excel-grapher/commit/591744d70b7ac0885297f519e065a60c3d7b08cb))

- **evaluator**: Preserve 1x1 ranges in lookup array expressions
  ([`4b3279e`](https://github.com/Teal-Insights/excel-grapher/commit/4b3279e8b729383329d60c9ed5459b30c2984539))


## v25.5.0 (2026-12-27)

### Bug Fixes

- **docs**: Prevent Graphviz crash on cross-cluster issue cycles
  ([`081eb5d`](https://github.com/Teal-Insights/excel-grapher/commit/081eb5d6056a54abfea33332b750156a57c0f0ab))

- **export**: Close remaining error-channel leaks in scalar selectors and IFNA/IFERROR
  ([`2b7cd2f`](https://github.com/Teal-Insights/excel-grapher/commit/2b7cd2f45e53d221983d42fa3ed316b81e66a3d6))

- **grapher**: Mask string literals once at extraction entry so named-range scans skip quoted text
  ([`6f361c5`](https://github.com/Teal-Insights/excel-grapher/commit/6f361c5405fc93730e58512aff5992813aad5979))

### Documentation

- **bindings**: Document exact-case TIME_PERIOD schedule axis
  ([`e64c167`](https://github.com/Teal-Insights/excel-grapher/commit/e64c1673e771a9f6be44deaa02585fe4276c3a44))

### Features

- **viz**: Forward align_clusters through high-level visualization APIs
  ([`8eb3874`](https://github.com/Teal-Insights/excel-grapher/commit/8eb38744830aa0877361cfd891cd296a420e5247))

### Performance Improvements

- **evaluator**: Reuse compiled shapes and caches for overrides
  ([`c6f06b0`](https://github.com/Teal-Insights/excel-grapher/commit/c6f06b04c8ca2db41adf2e4cf98634404588be37))

### Testing

- **bindings**: Cover mixed-case attributes and inverted-tree export
  ([`04da95a`](https://github.com/Teal-Insights/excel-grapher/commit/04da95a0db345e824bd058cfa2dac1610d5debc9))


## v25.4.1 (2026-12-27)

### Bug Fixes

- **export**: Isolate selector types from embedded criteria constraints
  ([`36c1683`](https://github.com/Teal-Insights/excel-grapher/commit/36c168367ce5b4634e9d62046c74d53de0e914db))

- **export**: Propagate selected scalar errors without scanning sibling cells
  ([`e9efed5`](https://github.com/Teal-Insights/excel-grapher/commit/e9efed50449a0f35d8e5358dca9c856bf962f84f))

- **export**: Raise unhandled IFNA and IFERROR result sentinels
  ([`f68d7fa`](https://github.com/Teal-Insights/excel-grapher/commit/f68d7fadf37b80e834fa949987f9d20aea151508))

### Documentation

- **bindings**: Explain and test mixed-case identifier rules
  ([`34c8da3`](https://github.com/Teal-Insights/excel-grapher/commit/34c8da39f0c86fbc4d07f55379f7a564b75c40bc))

- **export**: Explain formula errors, range probes and result codes
  ([`88f41f0`](https://github.com/Teal-Insights/excel-grapher/commit/88f41f0c2b687fc7ea7e57db49f7034e330d51ea))

- **guide**: Distinguish graph, binding, and export concepts in a glossary
  ([`b1587a1`](https://github.com/Teal-Insights/excel-grapher/commit/b1587a1b4f1ef2728f0ad9cca0db697221bbd618))


## v25.4.0 (2026-12-24)

### Features

- **evaluator**: Support per-call leaf overrides without changing graph values
  ([`c746ad0`](https://github.com/Teal-Insights/excel-grapher/commit/c746ad082f90fbd3ce3cd5c1f2288a0080f454f9))


## v25.3.2 (2026-12-24)

### Bug Fixes

- **grapher**: Ignore cell and range references inside string literals
  ([`9919d2d`](https://github.com/Teal-Insights/excel-grapher/commit/9919d2d0d330ac4fe3a85ab71042652045d4b3d3))


## v25.3.1 (2026-12-24)

### Bug Fixes

- **viz**: Limit automatic column alignment to eight clusters
  ([`c24e3f9`](https://github.com/Teal-Insights/excel-grapher/commit/c24e3f9aa9c42e4c7319e5320ddc93b31fef7e68))


## v25.3.0 (2026-12-18)


## v25.2.0 (2026-12-18)

### Bug Fixes

- **core**: Match error-valued criteria in SUMIFS and tighten accumulator typing
  ([`8b711c6`](https://github.com/Teal-Insights/excel-grapher/commit/8b711c63eb6cee6ce9918fa19f7a01f578b91518))

- **export**: Catch error criteria and lazy-wrap single-cell SUMIFS ranges
  ([`866ee1d`](https://github.com/Teal-Insights/excel-grapher/commit/866ee1dd2062f333e031f066fe6a90802f2e3c6a))

### Documentation

- **plans**: Add SUMIFS implementation plan
  ([`8dc7aa2`](https://github.com/Teal-Insights/excel-grapher/commit/8dc7aa224fa66473f62665b09d9e0ccd319c8145))

- **plans**: Remove SUMIFS implementation plan
  ([`0d7348b`](https://github.com/Teal-Insights/excel-grapher/commit/0d7348b9a0c5b6a9a612a5593710f9b6cb92536c))

### Features

- **core**: Add sumifs_cells criteria reduction
  ([`6e8c215`](https://github.com/Teal-Insights/excel-grapher/commit/6e8c215fe4b4e5acf63ba7944babee55ca380a4e))

- **evaluator**: Support SUMIFS
  ([`6059947`](https://github.com/Teal-Insights/excel-grapher/commit/60599478b55609dba2f8aa811c9ff60a8e6cb7af))

- **export**: Lower SUMIFS in inverted-tree exports
  ([`04e4ea4`](https://github.com/Teal-Insights/excel-grapher/commit/04e4ea4329b0b8ad12f2df3c787b792d8292fe88))

### Testing

- **evaluator**: Add SUMIFS live-Excel parity
  ([`ba80da1`](https://github.com/Teal-Insights/excel-grapher/commit/ba80da101b2271ec0b9252eeb9192bb71c387fe8))


## v25.1.0 (2026-12-17)

### Bug Fixes

- **core**: Align SUMIF error/wildcard criteria with Excel and avoid double reads
  ([`65335d3`](https://github.com/Teal-Insights/excel-grapher/commit/65335d3dcac05054c61765bf5133c5aa75c486ca))

- **core**: Match non-numeric cells against "<>" numeric criteria
  ([`b7534b6`](https://github.com/Teal-Insights/excel-grapher/commit/b7534b6baeddde0e5c3fd3ea73080abe5ead0d3a))

- **evaluator**: Raise for unimplemented functions before resolving arguments
  ([`56f5acd`](https://github.com/Teal-Insights/excel-grapher/commit/56f5acd4921a5f21c1f2680d8798efa52e6d0cca))

- **export**: Preserve Range geometry and stored errors in SUMIF lowering
  ([`65e8749`](https://github.com/Teal-Insights/excel-grapher/commit/65e8749b4d57f7ddd8c03d557439f4faa310d14c))

### Features

- **core**: Add sumif_cells criteria reduction
  ([`20d7c29`](https://github.com/Teal-Insights/excel-grapher/commit/20d7c29d60f39f36032c0c180ace0795da1a9be6))

- **evaluator**: Support SUMIF
  ([`5cd4104`](https://github.com/Teal-Insights/excel-grapher/commit/5cd4104b32fe5490418745aacc4096900a4fbb76))

- **export**: Lower SUMIF in inverted-tree exports
  ([`8b2d752`](https://github.com/Teal-Insights/excel-grapher/commit/8b2d75227ce583e19d2468f6541f45ed1173db06))


## v25.0.4 (2026-12-16)

### Bug Fixes

- **export**: Keep internal dynamic-axis evaluation on snapshot coordinates
  ([`27aa61c`](https://github.com/Teal-Insights/excel-grapher/commit/27aa61cd57802b24e7e211744319b40a267618d9))


## v25.0.3 (2026-12-15)

### Bug Fixes

- **export**: Relabel bind.kind data_cell dimensions dynamically
  ([`d48d866`](https://github.com/Teal-Insights/excel-grapher/commit/d48d866a9a89d277a559d14f9d22cd372e0bf622))


## v25.0.2 (2026-12-15)

### Bug Fixes

- **export**: Coerce empty strings to None on numeric inputs
  ([`5cd1b96`](https://github.com/Teal-Insights/excel-grapher/commit/5cd1b963faaf5b0569a43937b3a06e3db2ab1ab6))

- **export**: Refine numeric empty-string coercion for enums, value maps, and auto reads
  ([`3f90ba9`](https://github.com/Teal-Insights/excel-grapher/commit/3f90ba9d12527a6547a4fb58609b28aeb22110cc))


## v25.0.1 (2026-12-14)

### Bug Fixes

- **export**: Fix range offsets, key mapping, overrides, and text parity in staged labels
  ([`8cfb537`](https://github.com/Teal-Insights/excel-grapher/commit/8cfb537f9088380ec49a73a4e706bee33eade3fc))


## v25.0.0 (2026-12-12)

### Bug Fixes

- **grapher**: Retain mapping refs in qualify cache and pass --no-sync in ruff test
  ([`c149c3d`](https://github.com/Teal-Insights/excel-grapher/commit/c149c3d57245258f58118480553c15d929670efa))

### Continuous Integration

- **docs**: Split build and deploy jobs in docs workflow
  ([`eeec43e`](https://github.com/Teal-Insights/excel-grapher/commit/eeec43e5598ccb4885b6d9377328c5cf4f6b1de3))

### Features

- **export**: Compile cell-level computed labels with staged inputs
  ([`1699b09`](https://github.com/Teal-Insights/excel-grapher/commit/1699b09b741f35a906cdc51ae81dec8bfaec997e))

### Breaking Changes

- **export**: Removed axis_labels from series bindings and replaced flat constructors on
  dynamically-labelled models/inputs with the 2-stage stage(...).bind(...) /
  stage_from_defaults(...).from_defaults(...) API; deleted AxisTemplate, DomainTemplate,
  SchemaTemplate, and TemplateSeriesSpec from the export runtime.


## v24.4.0 (2026-12-11)

### Bug Fixes

- **grapher**: Address data validation writeback review findings
  ([`7352fa1`](https://github.com/Teal-Insights/excel-grapher/commit/7352fa1e50c7b71c2612ea16f93bf9c6827df9d7))

### Features

- **grapher**: Unify data validation writeback and add bindings_validation_mode
  ([`85cd86f`](https://github.com/Teal-Insights/excel-grapher/commit/85cd86f01d4bddd4f1dfba40a1495092045e9cd0))


## v24.3.0 (2026-12-10)

### Features

- **grapher**: Store extracted data validations on the graph
  ([`4b47d2d`](https://github.com/Teal-Insights/excel-grapher/commit/4b47d2d883d157cb8bff2cb32fb8f88dd9420a71))


## v24.2.0 (2026-12-10)

### Bug Fixes

- **grapher**: Harden in-place writeback guards and validation chunking
  ([`dd7fd74`](https://github.com/Teal-Insights/excel-grapher/commit/dd7fd742d8add8fc0f3667b4f6d1e513f6c55d65))

- **grapher**: Scope in-place validation stripping via validations_extracted
  ([`59efe68`](https://github.com/Teal-Insights/excel-grapher/commit/59efe68618cf1ec9ccaa16690052c25e00f4f356))

### Documentation

- **license**: Keep attribution on the copyright line
  ([`3faad2b`](https://github.com/Teal-Insights/excel-grapher/commit/3faad2bb2f69131ef2caef29184fb21c97b8514f))

- **license**: Name NatureFinance as holder and Teal Insights as author
  ([`06c4f28`](https://github.com/Teal-Insights/excel-grapher/commit/06c4f2806d9222a4fd8e01f54d18694dca3a4784))

### Features

- **grapher**: Support in-place and template workbook writeback
  ([`9d05d72`](https://github.com/Teal-Insights/excel-grapher/commit/9d05d7283f178ac0ca3f3751c4bc36799ea2caa9))


## v24.1.21 (2026-11-17)

### Bug Fixes

- **export**: Bind formula-header timelines extending past leaf inputs
  ([#1087](https://github.com/Teal-Insights/excel-grapher/pull/1087),
  [`5e5de7c`](https://github.com/Teal-Insights/excel-grapher/commit/5e5de7c47d9d8604dae5e789d5c3cfc6ec2fd247))


## v24.1.20 (2026-11-17)

### Bug Fixes

- **export**: Separate AxisTemplate labeller bind from snapshot provenance
  ([`a041a35`](https://github.com/Teal-Insights/excel-grapher/commit/a041a35be58dda5b124ddaa9f81209a7f0f3a99d))

### Documentation

- **export**: Describe AxisTemplate.bind as the full labeller
  ([`363535f`](https://github.com/Teal-Insights/excel-grapher/commit/363535fd3b7367cfb7822459157cc6c8ae983ff4))

### Testing

- **export**: Lock shifted ragged stock against the evaluator
  ([`e588cc2`](https://github.com/Teal-Insights/excel-grapher/commit/e588cc2c031d89ce2b2dec04e6ee6686804172a7))


## v24.1.19 (2026-11-17)

### Bug Fixes

- **export**: Align runtime-labelled constants onto active labellers
  ([#1084](https://github.com/Teal-Insights/excel-grapher/pull/1084),
  [`ba694a3`](https://github.com/Teal-Insights/excel-grapher/commit/ba694a369a0f0591899e3702da7adce9e895f711))


## v24.1.18 (2026-11-09)

### Bug Fixes

- **export**: Import domain constructors from the emitter
  ([`22e8756`](https://github.com/Teal-Insights/excel-grapher/commit/22e87569edea277ed68ce9960a09f7111c94ff8f))


## v24.1.17 (2026-11-09)

### Bug Fixes

- **export**: Fail closed when data.py bindings share a name
  ([`32f7b48`](https://github.com/Teal-Insights/excel-grapher/commit/32f7b4855e67ef8afb758eb8b6a4176d4b6b14c3))


## v24.1.16 (2026-11-06)

### Bug Fixes

- **export**: Keep override formula headers off runtime axes
  ([`31707a4`](https://github.com/Teal-Insights/excel-grapher/commit/31707a45f70dca896079ea9e8102068c5184db4a))


## v24.1.15 (2026-11-06)

### Bug Fixes

- **export**: Compare labelled-axis diagonals in key space
  ([`bbe19db`](https://github.com/Teal-Insights/excel-grapher/commit/bbe19db0b2355a9310d4116ab822eed167679fae))


## v24.1.14 (2026-11-06)

### Bug Fixes

- **export**: Bind scan labeller axes inside formulas
  ([`e365c7a`](https://github.com/Teal-Insights/excel-grapher/commit/e365c7a0aa85a90b7737a8719ca1f9ff412eb559))


## v24.1.13 (2026-11-06)

### Bug Fixes

- **export**: Raise SchemaError when schema.bind fails
  ([`187f90e`](https://github.com/Teal-Insights/excel-grapher/commit/187f90e7ec7c702cf64406acc74f3757e34700ff))

### Documentation

- **export**: Distinguish header labellers from authored labellers
  ([`5464ff0`](https://github.com/Teal-Insights/excel-grapher/commit/5464ff0a0259d7e622c445f0558d1abafeb69162))


## v24.1.12 (2026-11-06)

### Bug Fixes

- **export**: Bind self-labelling input checks before iterating
  ([`6665957`](https://github.com/Teal-Insights/excel-grapher/commit/6665957860a4944140017aa6d1b32d813be3a694))


## v24.1.11 (2026-11-06)

### Bug Fixes

- **export**: Bind ragged labelled constants on their explicit domain
  ([`d1994c7`](https://github.com/Teal-Insights/excel-grapher/commit/d1994c7612700482f7444229123181fb84e77966))


## v24.1.10 (2026-11-06)

### Bug Fixes

- **exporter**: Follow a matrix diagonal on each formula axis
  ([`a7ec466`](https://github.com/Teal-Insights/excel-grapher/commit/a7ec4669292cf5e5c73b009b63233c85cdcf515b))

- **exporter**: Follow runtime string keys by labeller position
  ([`68b193f`](https://github.com/Teal-Insights/excel-grapher/commit/68b193f0e8095df05f946a342fbf05f374b78ddc))

- **exporter**: Retain the slot map in the string-pair cache
  ([`34197d1`](https://github.com/Teal-Insights/excel-grapher/commit/34197d1c13f37b594d3236817245afe70dc09b89))

### Continuous Integration

- **docs**: Reject historical graph builds without the public filter
  ([`fce8031`](https://github.com/Teal-Insights/excel-grapher/commit/fce8031a32a5c1137fb1e5b7a7d66cfcd7c760f2))

- **docs**: Use repository token for the public graph
  ([`dbb6bee`](https://github.com/Teal-Insights/excel-grapher/commit/dbb6bee4c125780e6c79d47e781ca6bb54f410ec))

### Documentation

- **credit**: Add NatureFinance attribution and restore Pages
  ([`be5537c`](https://github.com/Teal-Insights/excel-grapher/commit/be5537cc3595fdf81f7ccf36fbc6d3d66ef619d5))


## v24.1.9 (2026-11-05)

### Bug Fixes

- **exporter**: Index a period-index TIME_PERIOD on its own axis
  ([`647f233`](https://github.com/Teal-Insights/excel-grapher/commit/647f23351715f3e44a89b7dc738b20c65a3cc538))


## v24.1.8 (2026-11-05)

### Bug Fixes

- **exporter**: Select a labeller axis by name
  ([`6bea312`](https://github.com/Teal-Insights/excel-grapher/commit/6bea312d95d75e108483f85f8032f4d4d9410ab4))


## v24.1.7 (2026-11-04)

### Bug Fixes

- **exporter**: Allow formula-header windows that do not nest
  ([`b8332c1`](https://github.com/Teal-Insights/excel-grapher/commit/b8332c1c9d0b8075831e1c843b0ad3084f73ea36))


## v24.1.6 (2026-11-04)

### Bug Fixes

- **exporter**: Align snapshot keys only for workbook loads
  ([`5c691a0`](https://github.com/Teal-Insights/excel-grapher/commit/5c691a085456c140392bf645cbc61960cf79802f))

- **exporter**: Rekey formula headers when loading a case workbook
  ([`2262a9f`](https://github.com/Teal-Insights/excel-grapher/commit/2262a9f2a05d9fa30c11bbae4b3d3defed80dcff))


## v24.1.5 (2026-11-03)

### Bug Fixes

- **exporter**: Load typed-over formula overrides in from_workbook
  ([`3edd7e5`](https://github.com/Teal-Insights/excel-grapher/commit/3edd7e5df8e98dbffb56924e299976e88b9d33ef))


## v24.1.4 (2026-11-03)

### Bug Fixes

- **exporter**: Accept value_map needles in from_workbook
  ([`17bbc08`](https://github.com/Teal-Insights/excel-grapher/commit/17bbc082d4c7972f3d0fbd5cc491dd39bf8c89d7))

### Chores

- **deps**: Require certifi>=2026.10.19
  ([`3e0bb57`](https://github.com/Teal-Insights/excel-grapher/commit/3e0bb57d4ddfcd6b4850acc92e84b3b02140dcf4))


## v24.1.3 (2026-10-01)

### Bug Fixes

- **may-cycle**: Abstract range aggregates and IF branch hulls in guard cone
  ([`1a0361b`](https://github.com/Teal-Insights/excel-grapher/commit/1a0361b4574e4a606fb721d8883b90e9f1f38879))


## v24.1.2 (2026-09-30)

### Bug Fixes

- **guards**: Fold Arith operands and rounding in the guard cone; report residual may-cycles
  ([`52e7f63`](https://github.com/Teal-Insights/excel-grapher/commit/52e7f63acd3a2d0be1e4824deb05e57f0d5a0158))


## v24.1.1 (2026-09-30)

### Performance Improvements

- **guards**: Seed only guard-referenced pins and refute edges before cycle DFS
  ([`90782a8`](https://github.com/Teal-Insights/excel-grapher/commit/90782a83f9f4258ee0959a1cfb9cf63b7d31b199))


## v24.1.0 (2026-09-30)

### Features

- **viz**: Align cluster centroids on the cross axis under rank_pull
  ([`7773447`](https://github.com/Teal-Insights/excel-grapher/commit/77734470562d1bb0ff7bc447530a022353421a7b))


## v24.0.0 (2026-09-29)

### Bug Fixes

- **viz**: Keep numpy optional for viewer layouts
  ([`04ff981`](https://github.com/Teal-Insights/excel-grapher/commit/04ff981d6f74e518d77e3427d439778764585e6d))

- **viz**: Ship numpy and networkx with the viz extra
  ([`71c490a`](https://github.com/Teal-Insights/excel-grapher/commit/71c490a50a667e6a166035fcf6a2a240d13d7389))

### Documentation

- **skills**: Show real_between domain for float inputs in author-bindings
  ([`29abb1b`](https://github.com/Teal-Insights/excel-grapher/commit/29abb1b61ac84c4eb0f2c7c9654cb5d39cbaa847))

### Features

- **viz**: Move the cell viewer onto the shared clustered force layout
  ([`e0e06cb`](https://github.com/Teal-Insights/excel-grapher/commit/e0e06cbbb341283e9a800cf90c8527f9083a813f))

- **viz**: Shared multilevel clustered force layout for the statement viewer
  ([`b3d134e`](https://github.com/Teal-Insights/excel-grapher/commit/b3d134e12dee44d1bce98354a01604cbd8a64e0c))

### Breaking Changes

- **viz**: `stratified_multipartite` and `multipartite` web viz layouts and
  `LAYOUT_STRATIFIED_MULTIPARTITE` / `LAYOUT_MULTIPARTITE` are removed (use `clustered_force` /
  `LAYOUT_CLUSTERED_FORCE`). `build_lightweight_viz_core` drops `layout_mode`, `bfs_seed_keys`, and
  `exclude_unreachable_from_bfs` and takes `positions`. Web viz payloads are version 3: nodes gain
  `depth` and lose `bucket_density`; stats lose `dense_bucket_count`; modules lose `density_mode`.
  Statement viz payloads are version 2 with a `layout` block and per-node `depth`;
  `StatementGraph.positions`, `SEMANTIC_VIZ_BOX_MAX_PRIMITIVES`, `SEMANTIC_VIZ_CAMERA_MAX_WIDTH`,
  and `semantic_viz_clustered_layout_allowed` are removed.


## v23.13.0 (2026-09-29)

### Features

- **guard**: Support arithmetic operands and ordered comparisons in guards
  ([`ab43965`](https://github.com/Teal-Insights/excel-grapher/commit/ab4396509c685262e0f4ed0cec130e5b4c3a1b95))

### Performance Improvements

- **guard**: Make difference-bound checks incremental and pay-per-use
  ([`72ac434`](https://github.com/Teal-Insights/excel-grapher/commit/72ac43462f27b193ccf0531a0f7caa65b2e51231))


## v23.12.0 (2026-09-29)

### Bug Fixes

- **grapher**: Limit literal-index HLOOKUP/VLOOKUP edges to key and result lines
  ([`ca1ba93`](https://github.com/Teal-Insights/excel-grapher/commit/ca1ba937df40ba6ea924732867ef710c640a315c))

### Features

- **grapher**: Decide may-cycle guards from affine/interval abstraction of guard cells
  ([`c45bb9a`](https://github.com/Teal-Insights/excel-grapher/commit/c45bb9a32a0f6e4fd38558ca51249cb45e0157b5))


## v23.11.1 (2026-09-29)

### Bug Fixes

- **grapher**: Guard CHOOSE branches with truncation window for non-integer indices
  ([`c064a58`](https://github.com/Teal-Insights/excel-grapher/commit/c064a58ea4fb4405218bffb0b5fa36788a0680eb))


## v23.11.0 (2026-09-28)

### Continuous Integration

- Reject non-conventional PR titles and commit messages
  ([`aaf171f`](https://github.com/Teal-Insights/excel-grapher/commit/aaf171f8baa7a563ad67629d514253596446f2b1))

### Features

- **series_bindings**: Read Excel data validations as domain suggestions
  ([`a92873f`](https://github.com/Teal-Insights/excel-grapher/commit/a92873f6e67e81a35051dff3ef456fb00443c0ef))


## v23.10.3 (2026-09-28)

### Testing

- Skip shipped-module type check when NumPy is absent
  ([`2e6acfa`](https://github.com/Teal-Insights/excel-grapher/commit/2e6acfa95c37d1a6567ed72e4acff902a8d5316c))


## v23.10.2 (2026-09-28)

### Bug Fixes

- **export**: Type bound formula series domains as Domain
  ([`b8270f4`](https://github.com/Teal-Insights/excel-grapher/commit/b8270f49dc536dbf66074a5b933cf4e1ef78473b))

- **export**: Type coerce_input_measure as identity-typed so validation.py rebinds type-check
  ([`50a9322`](https://github.com/Teal-Insights/excel-grapher/commit/50a93227e5216f02d07a18f06aa1458976eb9972))


## v23.10.1 (2026-09-28)

### Bug Fixes

- **deps**: Require fastpyxl>=1.1.0 for keep_formula_cache
  ([`e60b464`](https://github.com/Teal-Insights/excel-grapher/commit/e60b464175f3049ab48bb58a0441249051eaecf8))


## v23.10.0 (2026-09-28)

### Bug Fixes

- **export**: Raise a clear error for an unparameterized series annotation
  ([`c37b83e`](https://github.com/Teal-Insights/excel-grapher/commit/c37b83e03ace9bde5f65515fc9074c8b3fadb938))

### Features

- **export**: Describe input domains on generated *Inputs records
  ([`9932ae4`](https://github.com/Teal-Insights/excel-grapher/commit/9932ae413276de7417eae244233a9aa15f2be87a))


## v23.9.1 (2026-09-25)

### Bug Fixes

- **export**: Keep blank-range cache tokens on the export walk
  ([`b2e0f43`](https://github.com/Teal-Insights/excel-grapher/commit/b2e0f43677beb1470bdfe50429469e0425441f16))

- **export**: Key lockstep string-map cache by slot map
  ([`4284f97`](https://github.com/Teal-Insights/excel-grapher/commit/4284f97fc8e1a8bd4ab638b6d08fc6d415ee0db1))

- **export**: Resolve blank ranges from rectangle corners
  ([`cf221fe`](https://github.com/Teal-Insights/excel-grapher/commit/cf221feddbd8645c1c5696d9c0436b4eb6fc1120))

### Documentation

- **bindings**: Document which data_range gaps authors must fix
  ([`317dc9f`](https://github.com/Teal-Insights/excel-grapher/commit/317dc9fae6549992ec332f6b01a4909a4f7f462c))

- **bindings**: Drop in-repo author-bindings skill installs
  ([`25cfd4c`](https://github.com/Teal-Insights/excel-grapher/commit/25cfd4ce30408f74e22656d06e447db51908c6f6))

### Performance Improvements

- **export**: Index labeller lookup and cache lockstep string maps
  ([`782ec2b`](https://github.com/Teal-Insights/excel-grapher/commit/782ec2b7994d7d1669c75e120f8f4fe5523b9f9d))

### Testing

- **export**: Count keyed series scans in labeller lookup
  ([`7215cf2`](https://github.com/Teal-Insights/excel-grapher/commit/7215cf27acf2f652853b6669a1e420bee933d5e7))

- **grapher**: Detect intern-pool collection with a weakref
  ([`6d81107`](https://github.com/Teal-Insights/excel-grapher/commit/6d81107f769868b42166f85e4648e66e10e3ddfc))


## v23.9.0 (2026-09-25)

### Bug Fixes

- **bindings**: Keep union enum members ahead of float coercion
  ([`3fcb42c`](https://github.com/Teal-Insights/excel-grapher/commit/3fcb42ce090ad6130637610a6976f58e3f878b02))

### Features

- **bindings**: Accept an enum unioned with a numeric interval
  ([`831f5e5`](https://github.com/Teal-Insights/excel-grapher/commit/831f5e531bb134eb9cc401bf7a1943b57882d66f))

### Testing

- **bindings**: Avoid subscripting an untyped coerced tuple
  ([`0c5306d`](https://github.com/Teal-Insights/excel-grapher/commit/0c5306d570cde84299a464a4794dc5772fe4ff73))


## v23.8.2 (2026-09-23)

### Bug Fixes

- **export**: Lower NORMDIST in inverted-tree export
  ([`f0725b6`](https://github.com/Teal-Insights/excel-grapher/commit/f0725b61f4b7f9650b416f77a92cc7c78d4e522c))

### Testing

- **export**: Compare NORMDIST export to the evaluator
  ([`099f30c`](https://github.com/Teal-Insights/excel-grapher/commit/099f30ca11f84cefb80b1e1eaa681dc315dbcba1))


## v23.8.1 (2026-09-23)

### Bug Fixes

- **export**: Lower COUNT of a multi-cell range
  ([`cecaa82`](https://github.com/Teal-Insights/excel-grapher/commit/cecaa82b393dd2697f17ec4e47f713ba6a33ab7b))

- **export**: Skip omitted COUNT arguments
  ([`f8d2858`](https://github.com/Teal-Insights/excel-grapher/commit/f8d28580e14aa781dac68c711881f0e49b70367f))


## v23.8.0 (2026-09-23)

### Bug Fixes

- **export**: Fail closed on column OFFSET spans that cannot be stepped
  ([`a3f36b6`](https://github.com/Teal-Insights/excel-grapher/commit/a3f36b620f18622b6884c24965a49c5812140305))

- **export**: Type the column-key reader passed to bind execution
  ([`e1a0023`](https://github.com/Teal-Insights/excel-grapher/commit/e1a0023a2c5ab283fcb7646f09275c8396f6fc6c))

### Features

- **export**: Lower column OFFSET off a series with no column axis
  ([`3528488`](https://github.com/Teal-Insights/excel-grapher/commit/352848830fc00c3622bf989261772c6bff0a8d03))

### Testing

- **export**: Type the column OFFSET helpers for ty
  ([`b1a09da`](https://github.com/Teal-Insights/excel-grapher/commit/b1a09da17ea18b38634566710135fdfef2625eec))


## v23.7.3 (2026-09-23)

### Bug Fixes

- **export**: Lower INDEX/MATCH tables that include off-graph series
  ([`cbee61e`](https://github.com/Teal-Insights/excel-grapher/commit/cbee61e827e47e7935cba38f53590698bf9dfec7))

- **export**: Validate off-graph parameters of retained formulas
  ([`80db944`](https://github.com/Teal-Insights/excel-grapher/commit/80db944bf114db4765ebde1e2b18d5fcbe9f792d))

### Testing

- **export**: Annotate off-graph lookup helpers for ty
  ([`1e1a4cf`](https://github.com/Teal-Insights/excel-grapher/commit/1e1a4cfff3311519d18d77390ba16eef5df4a0cb))


## v23.7.2 (2026-09-23)

### Bug Fixes

- **export**: Skip address-only ROW/COLUMN refs in inverted-tree deps
  ([#987](https://github.com/Teal-Insights/excel-grapher/pull/987),
  [`7ff3f04`](https://github.com/Teal-Insights/excel-grapher/commit/7ff3f041abfe03a0b3c145fab32171a16c2e20f0))

### Documentation

- Minor skill language cleanup
  ([`54adfbf`](https://github.com/Teal-Insights/excel-grapher/commit/54adfbffde22916dfcb9d102189f772e5732b65d))


## v23.7.1 (2026-09-22)

### Bug Fixes

- **grapher**: Honor blank ranges when listing dynamic-ref candidates
  ([#981](https://github.com/Teal-Insights/excel-grapher/pull/981),
  [`f443828`](https://github.com/Teal-Insights/excel-grapher/commit/f443828deae68c5cd8b05a551a0b5fa5df2d7c54))

- **grapher**: Treat blank_ranges as numeric 0 during exact MATCH
  ([#981](https://github.com/Teal-Insights/excel-grapher/pull/981),
  [`f443828`](https://github.com/Teal-Insights/excel-grapher/commit/f443828deae68c5cd8b05a551a0b5fa5df2d7c54))

- **grapher**: Treat blank_ranges as numeric 0 in exact MATCH
  ([#981](https://github.com/Teal-Insights/excel-grapher/pull/981),
  [`f443828`](https://github.com/Teal-Insights/excel-grapher/commit/f443828deae68c5cd8b05a551a0b5fa5df2d7c54))

- **grapher**: Type shared blank corners as numeric 0 in joint MATCH
  ([#981](https://github.com/Teal-Insights/excel-grapher/pull/981),
  [`f443828`](https://github.com/Teal-Insights/excel-grapher/commit/f443828deae68c5cd8b05a551a0b5fa5df2d7c54))

### Testing

- **grapher**: Lock blank rectangles for OFFSET exact MATCH
  ([#981](https://github.com/Teal-Insights/excel-grapher/pull/981),
  [`f443828`](https://github.com/Teal-Insights/excel-grapher/commit/f443828deae68c5cd8b05a551a0b5fa5df2d7c54))


## v23.7.0 (2026-09-22)

### Features

- **grapher**: Warn when exact MATCH keeps undomained lookup cells
  ([#982](https://github.com/Teal-Insights/excel-grapher/pull/982),
  [`a15f308`](https://github.com/Teal-Insights/excel-grapher/commit/a15f3089b973338c0f3634f8e55c8d5604185274))


## v23.6.7 (2026-09-22)

### Bug Fixes

- **grapher**: Narrow exact MATCH past partial lookup domains
  ([#976](https://github.com/Teal-Insights/excel-grapher/pull/976),
  [`0a6f484`](https://github.com/Teal-Insights/excel-grapher/commit/0a6f4842e114b86728ea0d55fd8dcc29466702c8))

- **grapher**: Stop exact MATCH at a certain hit
  ([#976](https://github.com/Teal-Insights/excel-grapher/pull/976),
  [`0a6f484`](https://github.com/Teal-Insights/excel-grapher/commit/0a6f4842e114b86728ea0d55fd8dcc29466702c8))


## v23.6.6 (2026-09-22)

### Bug Fixes

- Match Excel on negative, empty-column, and two-arg INDEX
  ([#974](https://github.com/Teal-Insights/excel-grapher/pull/974),
  [`6aed303`](https://github.com/Teal-Insights/excel-grapher/commit/6aed3039475cb579dbc5a1f766319875ca93af60))

- **grapher**: Narrow INDEX column axis before domain inference
  ([#974](https://github.com/Teal-Insights/excel-grapher/pull/974),
  [`6aed303`](https://github.com/Teal-Insights/excel-grapher/commit/6aed3039475cb579dbc5a1f766319875ca93af60))

- **grapher**: Treat densified INDEX axes as MATCH lookup vectors
  ([#974](https://github.com/Teal-Insights/excel-grapher/pull/974),
  [`6aed303`](https://github.com/Teal-Insights/excel-grapher/commit/6aed3039475cb579dbc5a1f766319875ca93af60))

### Testing

- **grapher**: Lock one-row INDEX empty-column rewrite
  ([#974](https://github.com/Teal-Insights/excel-grapher/pull/974),
  [`6aed303`](https://github.com/Teal-Insights/excel-grapher/commit/6aed3039475cb579dbc5a1f766319875ca93af60))

- **grapher**: Narrow INDEX row lookup before indexing it
  ([#974](https://github.com/Teal-Insights/excel-grapher/pull/974),
  [`6aed303`](https://github.com/Teal-Insights/excel-grapher/commit/6aed3039475cb579dbc5a1f766319875ca93af60))


## v23.6.5 (2026-09-22)

### Bug Fixes

- **grapher**: Infer integer domains for VALUE and concatenation
  ([#977](https://github.com/Teal-Insights/excel-grapher/pull/977),
  [`5c0e408`](https://github.com/Teal-Insights/excel-grapher/commit/5c0e408607c6e898b487885f455cdb39d3126bd4))

- **grapher**: Keep non-canonical concat text out of numeric domains
  ([#977](https://github.com/Teal-Insights/excel-grapher/pull/977),
  [`5c0e408`](https://github.com/Teal-Insights/excel-grapher/commit/5c0e408607c6e898b487885f455cdb39d3126bd4))

- **grapher**: Normalize expand CellTypeEnv keys for lookup
  ([#975](https://github.com/Teal-Insights/excel-grapher/pull/975),
  [`e416346`](https://github.com/Teal-Insights/excel-grapher/commit/e416346bfa47b2b4880651caeef91dd87f81d8de))

- **grapher**: Skip expand env-key rescan on CellTypeEnvDict
  ([#975](https://github.com/Teal-Insights/excel-grapher/pull/975),
  [`e416346`](https://github.com/Teal-Insights/excel-grapher/commit/e416346bfa47b2b4880651caeef91dd87f81d8de))

- **grapher**: Store expand env keys in lookup-normalized form
  ([#975](https://github.com/Teal-Insights/excel-grapher/pull/975),
  [`e416346`](https://github.com/Teal-Insights/excel-grapher/commit/e416346bfa47b2b4880651caeef91dd87f81d8de))


## v23.6.4 (2026-09-22)

### Bug Fixes

- Bound omitted INDEX axes without expanding large MATCH lookups
  ([#978](https://github.com/Teal-Insights/excel-grapher/pull/978),
  [`f17d18e`](https://github.com/Teal-Insights/excel-grapher/commit/f17d18ec606dbb8690fb8eca2de3a6d2df429118))

- Bound omitted INDEX axes without expanding quoted-sheet MATCH
  ([#978](https://github.com/Teal-Insights/excel-grapher/pull/978),
  [`f17d18e`](https://github.com/Teal-Insights/excel-grapher/commit/f17d18ec606dbb8690fb8eca2de3a6d2df429118))

- Distinguish shape-cached INDEX targets by selector domain
  ([#978](https://github.com/Teal-Insights/excel-grapher/pull/978),
  [`f17d18e`](https://github.com/Teal-Insights/excel-grapher/commit/f17d18ec606dbb8690fb8eca2de3a6d2df429118))

- Map omitted INDEX axes to whole-axis selectors
  ([#978](https://github.com/Teal-Insights/excel-grapher/pull/978),
  [`f17d18e`](https://github.com/Teal-Insights/excel-grapher/commit/f17d18ec606dbb8690fb8eca2de3a6d2df429118))

- Narrow nested static INDEX before the boundable check
  ([#978](https://github.com/Teal-Insights/excel-grapher/pull/978),
  [`f17d18e`](https://github.com/Teal-Insights/excel-grapher/commit/f17d18ec606dbb8690fb8eca2de3a6d2df429118))

- Resolve whole-column shape-cache keys against the host cell
  ([#978](https://github.com/Teal-Insights/excel-grapher/pull/978),
  [`f17d18e`](https://github.com/Teal-Insights/excel-grapher/commit/f17d18ec606dbb8690fb8eca2de3a6d2df429118))


## v23.6.3 (2026-09-22)

### Bug Fixes

- **export**: Keep domain truthiness stable and cache only requested cells
  ([#967](https://github.com/Teal-Insights/excel-grapher/pull/967),
  [`178362e`](https://github.com/Teal-Insights/excel-grapher/commit/178362e57d4dd617c5ed88061a87f362fef2983b))

- **export**: Stop re-parsing sheets while compiling from_workbook domains
  ([#967](https://github.com/Teal-Insights/excel-grapher/pull/967),
  [`178362e`](https://github.com/Teal-Insights/excel-grapher/commit/178362e57d4dd617c5ed88061a87f362fef2983b))


## v23.6.2 (2026-09-22)

### Bug Fixes

- **grapher**: Collapse exact MATCH on string enum needles
  ([#969](https://github.com/Teal-Insights/excel-grapher/pull/969),
  [`662f211`](https://github.com/Teal-Insights/excel-grapher/commit/662f211da228821998cde44512c66849056762be))


## v23.6.1 (2026-09-22)

### Bug Fixes

- **grapher**: Narrow nested INDEX MATCH dependencies to the lookup vector
  ([#963](https://github.com/Teal-Insights/excel-grapher/pull/963),
  [`fa51029`](https://github.com/Teal-Insights/excel-grapher/commit/fa51029494ee3e22ea4467cf856c75ffb64f3be1))

### Testing

- **grapher**: Build INDEX MATCH domains without computed Literals
  ([#963](https://github.com/Teal-Insights/excel-grapher/pull/963),
  [`fa51029`](https://github.com/Teal-Insights/excel-grapher/commit/fa51029494ee3e22ea4467cf856c75ffb64f3be1))


## v23.6.0 (2026-09-21)

### Bug Fixes

- **export**: Address typed-input annotation review nits
  ([#961](https://github.com/Teal-Insights/excel-grapher/pull/961),
  [`14ca54d`](https://github.com/Teal-Insights/excel-grapher/commit/14ca54dbc9c1a3d1b024e492ce1f3d4c4057740c))

### Code Style

- **export**: Ruff format named_emit signatures
  ([#961](https://github.com/Teal-Insights/excel-grapher/pull/961),
  [`14ca54d`](https://github.com/Teal-Insights/excel-grapher/commit/14ca54dbc9c1a3d1b024e492ce1f3d4c4057740c))

### Features

- **export**: Type public inputs from cell domains
  ([#961](https://github.com/Teal-Insights/excel-grapher/pull/961),
  [`14ca54d`](https://github.com/Teal-Insights/excel-grapher/commit/14ca54dbc9c1a3d1b024e492ce1f3d4c4057740c))


## v23.5.0 (2026-09-21)

### Bug Fixes

- **grapher**: Tighten write-back cell validation fidelity
  ([#960](https://github.com/Teal-Insights/excel-grapher/pull/960),
  [`6d29ff1`](https://github.com/Teal-Insights/excel-grapher/commit/6d29ff13f83e394f36088ed1c447369489c02872))

### Features

- **grapher**: Excel write-back data validation for constrained inputs
  ([#960](https://github.com/Teal-Insights/excel-grapher/pull/960),
  [`6d29ff1`](https://github.com/Teal-Insights/excel-grapher/commit/6d29ff13f83e394f36088ed1c447369489c02872))

- **grapher**: Write Excel data validation for constrained inputs
  ([#960](https://github.com/Teal-Insights/excel-grapher/pull/960),
  [`6d29ff1`](https://github.com/Teal-Insights/excel-grapher/commit/6d29ff13f83e394f36088ed1c447369489c02872))


## v23.4.0 (2026-09-21)

### Features

- **bindings**: Add pre-extract bindings candidates
  ([#959](https://github.com/Teal-Insights/excel-grapher/pull/959),
  [`68361f6`](https://github.com/Teal-Insights/excel-grapher/commit/68361f63a6f03f3e0332151d30b201d4f8aa1681))

### Testing

- **grapher**: Lock extract-time domains without cached refs
  ([#959](https://github.com/Teal-Insights/excel-grapher/pull/959),
  [`68361f6`](https://github.com/Teal-Insights/excel-grapher/commit/68361f63a6f03f3e0332151d30b201d4f8aa1681))


## v23.3.1 (2026-09-21)

### Bug Fixes

- **grapher**: Resolve OFFSET defined names whose base is another name
  ([#958](https://github.com/Teal-Insights/excel-grapher/pull/958),
  [`a737cf4`](https://github.com/Teal-Insights/excel-grapher/commit/a737cf45c0526260fe962c816842cfa84c387e01))


## v23.3.0 (2026-09-21)

### Features

- **semantic_model**: Add catalog topology contract
  ([#956](https://github.com/Teal-Insights/excel-grapher/pull/956),
  [`2548d5b`](https://github.com/Teal-Insights/excel-grapher/commit/2548d5bd141d723f713f3d770aaa92a6e7cec192))

- **viz**: Add partition and bundle drilldown for statement graphs
  ([#955](https://github.com/Teal-Insights/excel-grapher/pull/955),
  [`42a300c`](https://github.com/Teal-Insights/excel-grapher/commit/42a300c17986d2dc44cd9beb1d902d391023be56))


## v23.2.0 (2026-09-21)

### Features

- **series-bindings**: Allow extract-only series that skip the catalog
  ([#954](https://github.com/Teal-Insights/excel-grapher/pull/954),
  [`5f5f904`](https://github.com/Teal-Insights/excel-grapher/commit/5f5f90421206b402cf592704bbcc9f014ed912e3))


## v23.1.0 (2026-09-21)

### Bug Fixes

- **bindings**: Keep cell_type_env_from_bindings lazy
  ([#953](https://github.com/Teal-Insights/excel-grapher/pull/953),
  [`5b3930f`](https://github.com/Teal-Insights/excel-grapher/commit/5b3930f14adafdb1df355efc759b4c91419cc8fb))

### Code Style

- Use ternaries in address-bind catalog tests
  ([#952](https://github.com/Teal-Insights/excel-grapher/pull/952),
  [`f845dfb`](https://github.com/Teal-Insights/excel-grapher/commit/f845dfbe78d39e2f38adc45d413d390cde60f3e0))

### Features

- Add row_index and column_letter bind kinds
  ([#952](https://github.com/Teal-Insights/excel-grapher/pull/952),
  [`f845dfb`](https://github.com/Teal-Insights/excel-grapher/commit/f845dfbe78d39e2f38adc45d413d390cde60f3e0))


## v23.0.1 (2026-09-21)

### Bug Fixes

- Refuse unique-key opt-out on keyed catalog series
  ([#948](https://github.com/Teal-Insights/excel-grapher/pull/948),
  [`dc2531a`](https://github.com/Teal-Insights/excel-grapher/commit/dc2531ac58abcd787562b2d8d3bf2fa6721301b7))


## v23.0.0 (2026-09-21)

### Bug Fixes

- Drop unused FromWorkbook helpers that broke lint
  ([#946](https://github.com/Teal-Insights/excel-grapher/pull/946),
  [`6224126`](https://github.com/Teal-Insights/excel-grapher/commit/62241267d6ea1303101934ca5feb4b2a68343fb6))

- Type blank_ranges OFFSET selectors as numeric zero
  ([#946](https://github.com/Teal-Insights/excel-grapher/pull/946),
  [`6224126`](https://github.com/Teal-Insights/excel-grapher/commit/62241267d6ea1303101934ca5feb4b2a68343fb6))

### Features

- Retire constraints.py now that bindings own cell domains
  ([#946](https://github.com/Teal-Insights/excel-grapher/pull/946),
  [`6224126`](https://github.com/Teal-Insights/excel-grapher/commit/62241267d6ea1303101934ca5feb4b2a68343fb6))


## v22.0.0 (2026-09-21)

### Bug Fixes

- Fail closed on per-compute Inputs and drop keyword adapter
  ([#941](https://github.com/Teal-Insights/excel-grapher/pull/941),
  [`34b8793`](https://github.com/Teal-Insights/excel-grapher/commit/34b8793f6f66daae1d65538979cc0c4d3d7eb4d1))

- Pass Inputs bundle in OFFSET past-bound parity test
  ([#941](https://github.com/Teal-Insights/excel-grapher/pull/941),
  [`34b8793`](https://github.com/Teal-Insights/excel-grapher/commit/34b8793f6f66daae1d65538979cc0c4d3d7eb4d1))

### Features

- Emit per-compute typed Inputs classes with from_defaults()
  ([#941](https://github.com/Teal-Insights/excel-grapher/pull/941),
  [`34b8793`](https://github.com/Teal-Insights/excel-grapher/commit/34b8793f6f66daae1d65538979cc0c4d3d7eb4d1))


## v21.10.0 (2026-09-21)

### Bug Fixes

- **exporter**: Type from_defaults inputs so generated api.py passes ty
  ([#939](https://github.com/Teal-Insights/excel-grapher/pull/939),
  [`875b7c2`](https://github.com/Teal-Insights/excel-grapher/commit/875b7c2da58002498f65267ccbb149f6244bdcfa))

- **exporter**: Validate Model constructor names and emit explicit from_defaults
  ([#939](https://github.com/Teal-Insights/excel-grapher/pull/939),
  [`875b7c2`](https://github.com/Teal-Insights/excel-grapher/commit/875b7c2da58002498f65267ccbb149f6244bdcfa))

### Code Style

- Quote generated TypeError so ruff format is clean
  ([#939](https://github.com/Teal-Insights/excel-grapher/pull/939),
  [`875b7c2`](https://github.com/Teal-Insights/excel-grapher/commit/875b7c2da58002498f65267ccbb149f6244bdcfa))

### Documentation

- Document Model constructor validation and from_defaults
  ([#939](https://github.com/Teal-Insights/excel-grapher/pull/939),
  [`875b7c2`](https://github.com/Teal-Insights/excel-grapher/commit/875b7c2da58002498f65267ccbb149f6244bdcfa))

- Document Model.from_defaults in the export guide
  ([#939](https://github.com/Teal-Insights/excel-grapher/pull/939),
  [`875b7c2`](https://github.com/Teal-Insights/excel-grapher/commit/875b7c2da58002498f65267ccbb149f6244bdcfa))

### Features

- **exporter**: Add Model.from_defaults() to bind snapshot inputs
  ([#939](https://github.com/Teal-Insights/excel-grapher/pull/939),
  [`875b7c2`](https://github.com/Teal-Insights/excel-grapher/commit/875b7c2da58002498f65267ccbb149f6244bdcfa))

- **exporter**: Emit Model.from_defaults() to bind snapshot inputs
  ([#939](https://github.com/Teal-Insights/excel-grapher/pull/939),
  [`875b7c2`](https://github.com/Teal-Insights/excel-grapher/commit/875b7c2da58002498f65267ccbb149f6244bdcfa))

### Testing

- Cover Model.from_defaults on labelled tiny-DSA inputs
  ([#939](https://github.com/Teal-Insights/excel-grapher/pull/939),
  [`875b7c2`](https://github.com/Teal-Insights/excel-grapher/commit/875b7c2da58002498f65267ccbb149f6244bdcfa))


## v21.9.0 (2026-09-21)

### Features

- **exporter**: Add Model.from_workbook() to bind vintage xlsx inputs
  ([#943](https://github.com/Teal-Insights/excel-grapher/pull/943),
  [`795fd29`](https://github.com/Teal-Insights/excel-grapher/commit/795fd29fa7532eaea551a9d00ca901bdd74943b6))


## v21.8.0 (2026-09-21)

### Features

- **export**: Emit Model in model.py and keep compute_* in api.py
  ([#940](https://github.com/Teal-Insights/excel-grapher/pull/940),
  [`71b762d`](https://github.com/Teal-Insights/excel-grapher/commit/71b762ddb8e9577816e7a5d826762d30c93903bf))

- **export**: Keep Model off the functional api surface
  ([#940](https://github.com/Teal-Insights/excel-grapher/pull/940),
  [`71b762d`](https://github.com/Teal-Insights/excel-grapher/commit/71b762ddb8e9577816e7a5d826762d30c93903bf))

### Testing

- **export**: Include model.py in load_package path stub
  ([#940](https://github.com/Teal-Insights/excel-grapher/pull/940),
  [`71b762d`](https://github.com/Teal-Insights/excel-grapher/commit/71b762ddb8e9577816e7a5d826762d30c93903bf))

- **export**: Narrow getmodule before comparing Model identity
  ([#940](https://github.com/Teal-Insights/excel-grapher/pull/940),
  [`71b762d`](https://github.com/Teal-Insights/excel-grapher/commit/71b762ddb8e9577816e7a5d826762d30c93903bf))


## v21.7.0 (2026-09-21)

### Features

- **export**: Re-export Model from generated package __all__
  ([#938](https://github.com/Teal-Insights/excel-grapher/pull/938),
  [`4632342`](https://github.com/Teal-Insights/excel-grapher/commit/4632342067e5522b4364ab2d22e3b60c5e247631))


## v21.6.0 (2026-09-21)

### Bug Fixes

- **bindings**: Bump author-bindings examples to schema 1.18.0
  ([#928](https://github.com/Teal-Insights/excel-grapher/pull/928),
  [`308056b`](https://github.com/Teal-Insights/excel-grapher/commit/308056bc96b3fa6c580bef280fd68e927d2ab252))

- **bindings**: Fail-closed upsert and extract author-bindings extra
  ([#928](https://github.com/Teal-Insights/excel-grapher/pull/928),
  [`308056b`](https://github.com/Teal-Insights/excel-grapher/commit/308056bc96b3fa6c580bef280fd68e927d2ab252))

### Documentation

- **bindings**: Install author-bindings by copying into .agents/skills
  ([#928](https://github.com/Teal-Insights/excel-grapher/pull/928),
  [`308056b`](https://github.com/Teal-Insights/excel-grapher/commit/308056bc96b3fa6c580bef280fd68e927d2ab252))

### Features

- **bindings**: Ship an authoring agent skill with generic scripts
  ([#928](https://github.com/Teal-Insights/excel-grapher/pull/928),
  [`308056b`](https://github.com/Teal-Insights/excel-grapher/commit/308056bc96b3fa6c580bef280fd68e927d2ab252))


## v21.5.0 (2026-09-21)

### Features

- **series-bindings**: Compile series-level domain from bindings
  ([#930](https://github.com/Teal-Insights/excel-grapher/pull/930),
  [`0f94c7e`](https://github.com/Teal-Insights/excel-grapher/commit/0f94c7e0d3cc29cd1910a13b4771b7eed0135563))

- **series-bindings**: Derive corpus graphs from bindings domains
  ([#930](https://github.com/Teal-Insights/excel-grapher/pull/930),
  [`0f94c7e`](https://github.com/Teal-Insights/excel-grapher/commit/0f94c7e0d3cc29cd1910a13b4771b7eed0135563))


## v21.4.0 (2026-09-21)

### Bug Fixes

- **exporter**: Join drilldown edges to statement ids
  ([#929](https://github.com/Teal-Insights/excel-grapher/pull/929),
  [`6aa2fbd`](https://github.com/Teal-Insights/excel-grapher/commit/6aa2fbd496667ffc927ac60a37e07115ea67568c))

### Features

- **exporter**: Add statement-graph labels, series drilldown, and NetworkX export
  ([#929](https://github.com/Teal-Insights/excel-grapher/pull/929),
  [`6aa2fbd`](https://github.com/Teal-Insights/excel-grapher/commit/6aa2fbd496667ffc927ac60a37e07115ea67568c))

- **exporter**: Statement-graph labels, series drilldown, and NetworkX export
  ([#929](https://github.com/Teal-Insights/excel-grapher/pull/929),
  [`6aa2fbd`](https://github.com/Teal-Insights/excel-grapher/commit/6aa2fbd496667ffc927ac60a37e07115ea67568c))


## v21.3.0 (2026-09-20)

### Bug Fixes

- **series-bindings**: Fail-closed relation edges and single-pass compile
  ([#927](https://github.com/Teal-Insights/excel-grapher/pull/927),
  [`dd7d4bd`](https://github.com/Teal-Insights/excel-grapher/commit/dd7d4bd94857728eb1c5983a9a9e1f9e9938003b))

### Features

- **series-bindings**: Compile key-aligned series relations
  ([#927](https://github.com/Teal-Insights/excel-grapher/pull/927),
  [`dd7d4bd`](https://github.com/Teal-Insights/excel-grapher/commit/dd7d4bd94857728eb1c5983a9a9e1f9e9938003b))


## v21.2.0 (2026-09-20)

### Features

- **grapher**: Visualize series-level dependency graphs
  ([#925](https://github.com/Teal-Insights/excel-grapher/pull/925),
  [`939166e`](https://github.com/Teal-Insights/excel-grapher/commit/939166e4c8bff85de76ca528314978f9d1252a07))

### Testing

- Lock compact edge-metadata profile after intern-ids
  ([#923](https://github.com/Teal-Insights/excel-grapher/pull/923),
  [`edafa5a`](https://github.com/Teal-Insights/excel-grapher/commit/edafa5a912b64074e530ae6da67be8c8743be7ea))


## v21.1.0 (2026-09-19)

### Features

- Compact edge guards and provenance onto CSR intern-id arrays
  ([#921](https://github.com/Teal-Insights/excel-grapher/pull/921),
  [`6421940`](https://github.com/Teal-Insights/excel-grapher/commit/6421940d7cf316146d0a40e89a0907b9d6d9cfd0))


## v21.0.0 (2026-09-19)

### Features

- Parse whole-column/row spans as open-axis AST
  ([#919](https://github.com/Teal-Insights/excel-grapher/pull/919),
  [`dcbbe0b`](https://github.com/Teal-Insights/excel-grapher/commit/dcbbe0b4a54645a816ee23d28d4f46ec352b57ae))


## v20.9.1 (2026-09-19)

### Bug Fixes

- Keep Excel types on computed string 0/1 series for INDEX=1
  ([#918](https://github.com/Teal-Insights/excel-grapher/pull/918),
  [`e25158e`](https://github.com/Teal-Insights/excel-grapher/commit/e25158eb60f83c19f0d185e5d9425b36a01dea59))


## v20.9.0 (2026-09-19)

### Features

- **grapher**: Store DependencyGraph adjacency as CSR+CSC
  ([#917](https://github.com/Teal-Insights/excel-grapher/pull/917),
  [`34c19ee`](https://github.com/Teal-Insights/excel-grapher/commit/34c19ee5b39411b6f9e2822d8b6d423d9d3c56c1))


## v20.8.0 (2026-09-19)

### Bug Fixes

- **grapher**: Overlay bound labels without a second graph extract
  ([#913](https://github.com/Teal-Insights/excel-grapher/pull/913),
  [`4de3cf2`](https://github.com/Teal-Insights/excel-grapher/commit/4de3cf293c5e0ef03327928ab675db7e86998104))

### Features

- **grapher**: Include bound labels in Excel writeback
  ([#913](https://github.com/Teal-Insights/excel-grapher/pull/913),
  [`4de3cf2`](https://github.com/Teal-Insights/excel-grapher/commit/4de3cf293c5e0ef03327928ab675db7e86998104))


## v20.7.0 (2026-09-19)

### Bug Fixes

- **scripts**: Align graph-memory tests with omitted empty adjacency
  ([#911](https://github.com/Teal-Insights/excel-grapher/pull/911),
  [`45acf6c`](https://github.com/Teal-Insights/excel-grapher/commit/45acf6c11a59e2a22f6ae8293bb45f7bb459313e))

- **scripts**: Widen graph-memory table for hundred-MiB extracts
  ([#911](https://github.com/Teal-Insights/excel-grapher/pull/911),
  [`45acf6c`](https://github.com/Teal-Insights/excel-grapher/commit/45acf6c11a59e2a22f6ae8293bb45f7bb459313e))

### Features

- **grapher**: Visualize sheet-level dependency graphs
  ([#912](https://github.com/Teal-Insights/excel-grapher/pull/912),
  [`39aa5a9`](https://github.com/Teal-Insights/excel-grapher/commit/39aa5a91505c20ac997ebf431eccbd6b5948841e))

- **scripts**: Restore DependencyGraph memory measurement harness
  ([#911](https://github.com/Teal-Insights/excel-grapher/pull/911),
  [`45acf6c`](https://github.com/Teal-Insights/excel-grapher/commit/45acf6c11a59e2a22f6ae8293bb45f7bb459313e))


## v20.6.1 (2026-09-19)

### Performance Improvements

- **grapher**: Omit empty adjacency sets on DependencyGraph nodes
  ([#910](https://github.com/Teal-Insights/excel-grapher/pull/910),
  [`0e2569f`](https://github.com/Teal-Insights/excel-grapher/commit/0e2569ff89f8c6faa979c0753a7a370f3a078d6f))


## v20.6.0 (2026-09-19)

### Features

- **viz**: Force-layout statement graphs with real subgraph clusters
  ([#904](https://github.com/Teal-Insights/excel-grapher/pull/904),
  [`ef384a0`](https://github.com/Teal-Insights/excel-grapher/commit/ef384a005a8f4d2bd53a1fc6c8f4c36373a62b4e))


## v20.5.0 (2026-09-18)

### Bug Fixes

- **viz**: Draw per-rank cluster frames with labeled gaps
  ([#902](https://github.com/Teal-Insights/excel-grapher/pull/902),
  [`647b540`](https://github.com/Teal-Insights/excel-grapher/commit/647b54076d5b84d67af612da784e51779bfdb6c4))

### Features

- **viz**: Color and cluster statement graph by role or sheet
  ([#902](https://github.com/Teal-Insights/excel-grapher/pull/902),
  [`647b540`](https://github.com/Teal-Insights/excel-grapher/commit/647b54076d5b84d67af612da784e51779bfdb6c4))

- **viz**: Let statement-graph color and clustering encode role, sheet, or series
  ([#902](https://github.com/Teal-Insights/excel-grapher/pull/902),
  [`647b540`](https://github.com/Teal-Insights/excel-grapher/commit/647b54076d5b84d67af612da784e51779bfdb6c4))


## v20.4.1 (2026-09-18)

### Bug Fixes

- Coerce bare hole copies without None-indexing vintage holes
  ([#900](https://github.com/Teal-Insights/excel-grapher/pull/900),
  [`47deb1b`](https://github.com/Teal-Insights/excel-grapher/commit/47deb1b7b07c73346b71bbc64788f65bca85c3c4))

- Emit Excel 0 for formula copies of catalog holes
  ([#900](https://github.com/Teal-Insights/excel-grapher/pull/900),
  [`47deb1b`](https://github.com/Teal-Insights/excel-grapher/commit/47deb1b7b07c73346b71bbc64788f65bca85c3c4))

- Lower off-axis sampled copies so AVERAGE matches evaluator
  ([#900](https://github.com/Teal-Insights/excel-grapher/pull/900),
  [`47deb1b`](https://github.com/Teal-Insights/excel-grapher/commit/47deb1b7b07c73346b71bbc64788f65bca85c3c4))


## v20.4.0 (2026-09-18)

### Bug Fixes

- **viz**: Keep statement-graph legend labels wrapping as one unit
  ([#901](https://github.com/Teal-Insights/excel-grapher/pull/901),
  [`e9054ab`](https://github.com/Teal-Insights/excel-grapher/commit/e9054ab65bccc26be4aa1156b6ccd311e9f1281f))

### Features

- **viz**: Add legend and reset control to statement-graph HTML
  ([#901](https://github.com/Teal-Insights/excel-grapher/pull/901),
  [`e9054ab`](https://github.com/Teal-Insights/excel-grapher/commit/e9054ab65bccc26be4aa1156b6ccd311e9f1281f))


## v20.3.7 (2026-09-18)

### Bug Fixes

- Collect INDEX row-label columns and honor constant overrides
  ([#896](https://github.com/Teal-Insights/excel-grapher/pull/896),
  [`9a92f1e`](https://github.com/Teal-Insights/excel-grapher/commit/9a92f1ea5dc22358592cc35f0cdc2b37c3bafcac))

- INDEX(named range,,1) MATCH uses the worksheet country-code column
  ([#896](https://github.com/Teal-Insights/excel-grapher/pull/896),
  [`9a92f1e`](https://github.com/Teal-Insights/excel-grapher/commit/9a92f1ea5dc22358592cc35f0cdc2b37c3bafcac))

- Keep out-of-range INDEX columns as runtime #REF!
  ([#896](https://github.com/Teal-Insights/excel-grapher/pull/896),
  [`9a92f1e`](https://github.com/Teal-Insights/excel-grapher/commit/9a92f1ea5dc22358592cc35f0cdc2b37c3bafcac))

- Lower INDEX(named range,,1) to the worksheet column
  ([#896](https://github.com/Teal-Insights/excel-grapher/pull/896),
  [`9a92f1e`](https://github.com/Teal-Insights/excel-grapher/commit/9a92f1ea5dc22358592cc35f0cdc2b37c3bafcac))

- Restore INDEX lookup types from bound series
  ([#896](https://github.com/Teal-Insights/excel-grapher/pull/896),
  [`9a92f1e`](https://github.com/Teal-Insights/excel-grapher/commit/9a92f1ea5dc22358592cc35f0cdc2b37c3bafcac))

- Return success from INDEX worksheet-column dep walk
  ([#896](https://github.com/Teal-Insights/excel-grapher/pull/896),
  [`9a92f1e`](https://github.com/Teal-Insights/excel-grapher/commit/9a92f1ea5dc22358592cc35f0cdc2b37c3bafcac))

### Code Style

- Format INDEX lookup helpers ([#896](https://github.com/Teal-Insights/excel-grapher/pull/896),
  [`9a92f1e`](https://github.com/Teal-Insights/excel-grapher/commit/9a92f1ea5dc22358592cc35f0cdc2b37c3bafcac))


## v20.3.6 (2026-09-18)

### Bug Fixes

- Gate wrapped producer indexes by affine image
  ([#890](https://github.com/Teal-Insights/excel-grapher/pull/890),
  [`240d88d`](https://github.com/Teal-Insights/excel-grapher/commit/240d88dbbc53d0eabfa9b23aca3f9a8e173d1be6))

- Satisfy ty on remap subscript key lookup
  ([#890](https://github.com/Teal-Insights/excel-grapher/pull/890),
  [`240d88d`](https://github.com/Teal-Insights/excel-grapher/commit/240d88dbbc53d0eabfa9b23aca3f9a8e173d1be6))

- Skip off-axis sampled producer indexes in named emit
  ([#890](https://github.com/Teal-Insights/excel-grapher/pull/890),
  [`240d88d`](https://github.com/Teal-Insights/excel-grapher/commit/240d88dbbc53d0eabfa9b23aca3f9a8e173d1be6))

### Testing

- Assign unknown address-key attrs via object.__setattr__
  ([#879](https://github.com/Teal-Insights/excel-grapher/pull/879),
  [`ee153ce`](https://github.com/Teal-Insights/excel-grapher/commit/ee153ce3f1850d1721a5b8f6c3165e50e1e0e489))

- Count name-regex subs without nested re.sub patches
  ([#881](https://github.com/Teal-Insights/excel-grapher/pull/881),
  [`a6efcc3`](https://github.com/Teal-Insights/excel-grapher/commit/a6efcc37253581b72e6a30d7d4cedcf49c7deaa1))

- Drop blank line after FormulaNormalizer docstring
  ([#881](https://github.com/Teal-Insights/excel-grapher/pull/881),
  [`a6efcc3`](https://github.com/Teal-Insights/excel-grapher/commit/a6efcc37253581b72e6a30d7d4cedcf49c7deaa1))

- Drop duplicate core/runtime/gaps coverage (#863 B6)
  ([#885](https://github.com/Teal-Insights/excel-grapher/pull/885),
  [`8b77b8e`](https://github.com/Teal-Insights/excel-grapher/commit/8b77b8e31ad0f353febf2018c416f8c83d904eed))

- Drop duplicate evaluator coverage
  ([#888](https://github.com/Teal-Insights/excel-grapher/pull/888),
  [`cb0c9e6`](https://github.com/Teal-Insights/excel-grapher/commit/cb0c9e6de2684231b4a5a927d329cd130bc72da0))

- Drop duplicate grapher and user-flow coverage (#863 B7)
  ([#884](https://github.com/Teal-Insights/excel-grapher/pull/884),
  [`0c99f74`](https://github.com/Teal-Insights/excel-grapher/commit/0c99f743c93299905d7f30b04e878ffa0b1b254e))

- Drop duplicate inverted-tree and exporter coverage
  ([#887](https://github.com/Teal-Insights/excel-grapher/pull/887),
  [`e05abc4`](https://github.com/Teal-Insights/excel-grapher/commit/e05abc47fe4388c385533921c263fc3ca6a7ca46))

- Drop duplicate inverted-tree shape coverage (#863 B1)
  ([#886](https://github.com/Teal-Insights/excel-grapher/pull/886),
  [`67772ea`](https://github.com/Teal-Insights/excel-grapher/commit/67772ea515ab3031a285db9c90aa6183e1077fec))

- Drop duplicate series-bindings schema coverage
  ([#883](https://github.com/Teal-Insights/excel-grapher/pull/883),
  [`800c957`](https://github.com/Teal-Insights/excel-grapher/commit/800c9571b09f62c58f0cebf796449197bb365834))

- Drop duplicate unit/grapher coverage (#863 B3)
  ([#889](https://github.com/Teal-Insights/excel-grapher/pull/889),
  [`b729950`](https://github.com/Teal-Insights/excel-grapher/commit/b729950e264b5f8bf383d3752632cf01dbae5927))

- Drop invalid expand_range default pin
  ([#889](https://github.com/Teal-Insights/excel-grapher/pull/889),
  [`b729950`](https://github.com/Teal-Insights/excel-grapher/commit/b729950e264b5f8bf383d3752632cf01dbae5927))

- Drop leftover auto/rung names and forced-rung docs
  ([#875](https://github.com/Teal-Insights/excel-grapher/pull/875),
  [`33468f3`](https://github.com/Teal-Insights/excel-grapher/commit/33468f35c6ac431758dab266433934658257823f))

- Drop self-comparing auto vs forced rung oracles
  ([#875](https://github.com/Teal-Insights/excel-grapher/pull/875),
  [`33468f3`](https://github.com/Teal-Insights/excel-grapher/commit/33468f35c6ac431758dab266433934658257823f))

- Look up a14 scan years instead of using membership
  ([#878](https://github.com/Teal-Insights/excel-grapher/pull/878),
  [`32bbc7c`](https://github.com/Teal-Insights/excel-grapher/commit/32bbc7c908e865e9138daca44ddfa1e7d5b11a74))

- Probe surviving AST cache keys before the LRU miss
  ([#880](https://github.com/Teal-Insights/excel-grapher/pull/880),
  [`f74d438`](https://github.com/Teal-Insights/excel-grapher/commit/f74d4386dae1cf33016538c24f6bd82a278c8331))

- Relax exact error-message wording (#863 A7)
  ([#876](https://github.com/Teal-Insights/excel-grapher/pull/876),
  [`1ece3d8`](https://github.com/Teal-Insights/excel-grapher/commit/1ece3d86f4a466b1924d6b3c5a80032a3feebd7f))

- Relax verbatim generated-code snapshots
  ([#878](https://github.com/Teal-Insights/excel-grapher/pull/878),
  [`32bbc7c`](https://github.com/Teal-Insights/excel-grapher/commit/32bbc7c908e865e9138daca44ddfa1e7d5b11a74))

- Replace mechanism pins with behavioral oracles (#863 A5)
  ([#879](https://github.com/Teal-Insights/excel-grapher/pull/879),
  [`ee153ce`](https://github.com/Teal-Insights/excel-grapher/commit/ee153ce3f1850d1721a5b8f6c3165e50e1e0e489))

- Replace private-attribute assertions with public APIs
  ([#880](https://github.com/Teal-Insights/excel-grapher/pull/880),
  [`f74d438`](https://github.com/Teal-Insights/excel-grapher/commit/f74d4386dae1cf33016538c24f6bd82a278c8331))

- Replace vacuous inverted-tree source-text asserts
  ([#877](https://github.com/Teal-Insights/excel-grapher/pull/877),
  [`f695a5f`](https://github.com/Teal-Insights/excel-grapher/commit/f695a5f544e1322f7cce52c9448fc48cd5eeb225))

- Replace wall-clock perf thresholds with op-count oracles
  ([#881](https://github.com/Teal-Insights/excel-grapher/pull/881),
  [`a6efcc3`](https://github.com/Teal-Insights/excel-grapher/commit/a6efcc37253581b72e6a30d7d4cedcf49c7deaa1))

- Type the FormulaNormalizer re.sub spy for ty overloads
  ([#881](https://github.com/Teal-Insights/excel-grapher/pull/881),
  [`a6efcc3`](https://github.com/Teal-Insights/excel-grapher/commit/a6efcc37253581b72e6a30d7d4cedcf49c7deaa1))


## Unreleased

### Bug Fixes

- **export**: Do not replicate a sampled producer-index affine onto host
  coordinates whose image is missing from the producer axis
  ([#882](https://github.com/Teal-Insights/excel-grapher/issues/882)).
  Bound cells whose catalog keys were dropped from that axis emit `None`
  instead of `CoordinateError`, including LIC-DSF `('IDA - SML', 51)`.
  Wrapped lookups (`xl_add(producer[...], 0)`) use the same gate. On-axis
  triangle holes stay named indexes so VLOOKUP/`ISNUMBER` families still fold.


## v20.3.5 (2026-09-17)

### Bug Fixes

- Emit host-key remaps for 2D lockstep producer walks
  ([#874](https://github.com/Teal-Insights/excel-grapher/pull/874),
  [`706d939`](https://github.com/Teal-Insights/excel-grapher/commit/706d939294d4872f939d179e0e5c1c6b3e70e812))


## v20.3.4 (2026-09-17)

### Bug Fixes

- Compute named-range sheet bounds only for whole-axis names
  ([#872](https://github.com/Teal-Insights/excel-grapher/pull/872),
  [`0c12982`](https://github.com/Teal-Insights/excel-grapher/commit/0c129828348a612ee116e368dd109a4bb4fc4d06))

- Expand whole-row and whole-column defined names
  ([#872](https://github.com/Teal-Insights/excel-grapher/pull/872),
  [`0c12982`](https://github.com/Teal-Insights/excel-grapher/commit/0c129828348a612ee116e368dd109a4bb4fc4d06))


## v20.3.3 (2026-09-16)

### Bug Fixes

- Keep lockstep remaps when identity samples would hide them
  ([#869](https://github.com/Teal-Insights/excel-grapher/pull/869),
  [`797024d`](https://github.com/Teal-Insights/excel-grapher/commit/797024d6ea5078b85c3cc1e1e84c591fe5b1aed6))

- Skip per-cell replay of uniform named range emit
  ([#869](https://github.com/Teal-Insights/excel-grapher/pull/869),
  [`797024d`](https://github.com/Teal-Insights/excel-grapher/commit/797024d6ea5078b85c3cc1e1e84c591fe5b1aed6))


## v20.3.2 (2026-09-16)

### Bug Fixes

- Construct slotted Series without zero-arg super()
  ([#870](https://github.com/Teal-Insights/excel-grapher/pull/870),
  [`0e0b78a`](https://github.com/Teal-Insights/excel-grapher/commit/0e0b78aac4972eb3fa853ffe680a2a8927fe030b))

### Testing

- Drop INDEX 1x1 evaluator copies and parametrize SUMPRODUCT cases
  ([#866](https://github.com/Teal-Insights/excel-grapher/pull/866),
  [`6e27648`](https://github.com/Teal-Insights/excel-grapher/commit/6e27648b0d2b5f44951aba342fd991a351d2483a))

- Drop strict-subset evaluator copies of parity graphs
  ([#866](https://github.com/Teal-Insights/excel-grapher/pull/866),
  [`6e27648`](https://github.com/Teal-Insights/excel-grapher/commit/6e27648b0d2b5f44951aba342fd991a351d2483a))


## v20.3.1 (2026-09-16)

### Bug Fixes

- **export**: Refuse OFFSET height/width and align ISNUMBER naming
  ([#865](https://github.com/Teal-Insights/excel-grapher/pull/865),
  [`69c4786`](https://github.com/Teal-Insights/excel-grapher/commit/69c478639bc24c9dacdb67637e1cdc92c3bf0c82))

- **export**: Route evaluate_targets through inverted-tree packages
  ([#865](https://github.com/Teal-Insights/excel-grapher/pull/865),
  [`69c4786`](https://github.com/Teal-Insights/excel-grapher/commit/69c478639bc24c9dacdb67637e1cdc92c3bf0c82))

- **test**: Bind evaluate_targets to the formula demand cone
  ([#865](https://github.com/Teal-Insights/excel-grapher/pull/865),
  [`69c4786`](https://github.com/Teal-Insights/excel-grapher/commit/69c478639bc24c9dacdb67637e1cdc92c3bf0c82))

- **test**: Demand-cone parity bindings and fail-closed OFFSET emit
  ([#865](https://github.com/Teal-Insights/excel-grapher/pull/865),
  [`69c4786`](https://github.com/Teal-Insights/excel-grapher/commit/69c478639bc24c9dacdb67637e1cdc92c3bf0c82))

- **test**: Type bindings series as Any for ty iteration
  ([#865](https://github.com/Teal-Insights/excel-grapher/pull/865),
  [`69c4786`](https://github.com/Teal-Insights/excel-grapher/commit/69c478639bc24c9dacdb67637e1cdc92c3bf0c82))


## v20.3.0 (2026-09-16)

### Bug Fixes

- **export**: Index runtime-labelled suffixes on the labeller axis
  ([#862](https://github.com/Teal-Insights/excel-grapher/pull/862),
  [`b53cb33`](https://github.com/Teal-Insights/excel-grapher/commit/b53cb3377fbfc43f69e32f48b5fcac5dffaf0ab5))

- **export**: Keep labelled data.overrides size-only
  ([#862](https://github.com/Teal-Insights/excel-grapher/pull/862),
  [`b53cb33`](https://github.com/Teal-Insights/excel-grapher/commit/b53cb3377fbfc43f69e32f48b5fcac5dffaf0ab5))

### Features

- Add axis_labels schema and runtime axis templates
  ([#862](https://github.com/Teal-Insights/excel-grapher/pull/862),
  [`b53cb33`](https://github.com/Teal-Insights/excel-grapher/commit/b53cb3377fbfc43f69e32f48b5fcac5dffaf0ab5))

- Key runtime-labelled axes by labeller values
  ([#862](https://github.com/Teal-Insights/excel-grapher/pull/862),
  [`b53cb33`](https://github.com/Teal-Insights/excel-grapher/commit/b53cb3377fbfc43f69e32f48b5fcac5dffaf0ab5))

- **export**: Key runtime-labelled axes by labeller values
  ([#862](https://github.com/Teal-Insights/excel-grapher/pull/862),
  [`b53cb33`](https://github.com/Teal-Insights/excel-grapher/commit/b53cb3377fbfc43f69e32f48b5fcac5dffaf0ab5))

### Testing

- Cover runtime axis_labels and labelled tiny DSA
  ([#862](https://github.com/Teal-Insights/excel-grapher/pull/862),
  [`b53cb33`](https://github.com/Teal-Insights/excel-grapher/commit/b53cb3377fbfc43f69e32f48b5fcac5dffaf0ab5))

- Satisfy ty on published helper metadata
  ([#862](https://github.com/Teal-Insights/excel-grapher/pull/862),
  [`b53cb33`](https://github.com/Teal-Insights/excel-grapher/commit/b53cb3377fbfc43f69e32f48b5fcac5dffaf0ab5))


## Unreleased

### Features

- **series-bindings**: Runtime `axis_labels` key every tensor on an axis by
  the labeller's evaluated values ([#841](https://github.com/Teal-Insights/excel-grapher/issues/841)).
  Family conditions, lags, and literal tables index the labeller, so suffix
  series and sliced inputs share one horizon. `data.overrides` validates
  labelled tensor constants by size without treating `data.py` labeller
  bindings as evaluated tensors. `AxisTemplate.bind` accepts an
  already-sliced axis. Host-key remaps and key templates over a runtime
  string axis fail at export. `TensorSchema.validate` names unknown labels
  whenever extra and missing keys coincide, including on static packages.


## v20.2.0 (2026-09-15)

### Features

- **export**: Fold same-axis string remaps into a host-key dict
  ([#858](https://github.com/Teal-Insights/excel-grapher/pull/858),
  [`c3050dd`](https://github.com/Teal-Insights/excel-grapher/commit/c3050dde64b175a0d31de0b74cc7788e7dbcdfe8))


## v20.1.0 (2026-09-15)

### Features

- **export**: Intern subset named axes onto one master Axis
  ([#860](https://github.com/Teal-Insights/excel-grapher/pull/860),
  [`1144b5b`](https://github.com/Teal-Insights/excel-grapher/commit/1144b5bb10956d32c0734bd9ae02b26175f473b0))


## v20.0.0 (2026-09-15)

### Bug Fixes

- **export**: Construct Series without overriding Tensor factories
  ([#861](https://github.com/Teal-Insights/excel-grapher/pull/861),
  [`6db1a25`](https://github.com/Teal-Insights/excel-grapher/commit/6db1a2553786da7bb8d74d7b624172adbd02badc))

### Features

- Bind inverted-tree series with define_series
  ([#861](https://github.com/Teal-Insights/excel-grapher/pull/861),
  [`6db1a25`](https://github.com/Teal-Insights/excel-grapher/commit/6db1a2553786da7bb8d74d7b624172adbd02badc))

- **export**: Emit multi-series lookup tables as view strips
  ([#857](https://github.com/Teal-Insights/excel-grapher/pull/857),
  [`b84e880`](https://github.com/Teal-Insights/excel-grapher/commit/b84e8801fc95a1742ded5d76e949df3c87a9cdfa))

- **export**: Fold lockstep string-key remaps into a dict lookup
  ([#859](https://github.com/Teal-Insights/excel-grapher/pull/859),
  [`ef291b1`](https://github.com/Teal-Insights/excel-grapher/commit/ef291b17aceed6a478f8545530ecc8d322da44ab))


## v19.0.2 (2026-09-14)

### Bug Fixes

- **export**: Coerce int to float at the compute_* input boundary
  ([#850](https://github.com/Teal-Insights/excel-grapher/pull/850),
  [`a1759fd`](https://github.com/Teal-Insights/excel-grapher/commit/a1759fd052e41a93c5d32e62840989845ccd10db))

- **export**: Keep Excel measure passthrough when coercing compute inputs
  ([#850](https://github.com/Teal-Insights/excel-grapher/pull/850),
  [`a1759fd`](https://github.com/Teal-Insights/excel-grapher/commit/a1759fd052e41a93c5d32e62840989845ccd10db))


## v19.0.1 (2026-09-14)

### Bug Fixes

- **series-bindings**: Narrow between/real_between type guards
  ([#848](https://github.com/Teal-Insights/excel-grapher/pull/848),
  [`d02aa62`](https://github.com/Teal-Insights/excel-grapher/commit/d02aa6224ed6d627e2ebecb856e7dc2879160c3a))

- **series-bindings**: Reject float dtype with integer between domain
  ([#848](https://github.com/Teal-Insights/excel-grapher/pull/848),
  [`d02aa62`](https://github.com/Teal-Insights/excel-grapher/commit/d02aa6224ed6d627e2ebecb856e7dc2879160c3a))


## v19.0.0 (2026-09-14)

### Bug Fixes

- Restore injected-normalizer test and ruff format after API cleanup
  ([#846](https://github.com/Teal-Insights/excel-grapher/pull/846),
  [`7552144`](https://github.com/Teal-Insights/excel-grapher/commit/7552144c52df5ca70765959cba8d0de2cc4591ab))

### Chores

- Drop plans, measurement scripts, unused examples and deps
  ([#846](https://github.com/Teal-Insights/excel-grapher/pull/846),
  [`7552144`](https://github.com/Teal-Insights/excel-grapher/commit/7552144c52df5ca70765959cba8d0de2cc4591ab))

### Refactoring

- Drop test-only APIs and repo clutter (#842 tiers 3–4)
  ([#846](https://github.com/Teal-Insights/excel-grapher/pull/846),
  [`7552144`](https://github.com/Teal-Insights/excel-grapher/commit/7552144c52df5ca70765959cba8d0de2cc4591ab))

- Drop test-only production APIs ([#846](https://github.com/Teal-Insights/excel-grapher/pull/846),
  [`7552144`](https://github.com/Teal-Insights/excel-grapher/commit/7552144c52df5ca70765959cba8d0de2cc4591ab))


## v18.0.0 (2026-09-14)

### Bug Fixes

- **inverted-tree**: Fail closed on unscheduled partitions and singleton cycles
  ([#845](https://github.com/Teal-Insights/excel-grapher/pull/845),
  [`813ec2c`](https://github.com/Teal-Insights/excel-grapher/commit/813ec2cf6b33b64acc21121fdd831ebbdb53a06b))

- **series-bindings**: Keep input_coerce Scalar alias out of excel.py
  ([#845](https://github.com/Teal-Insights/excel-grapher/pull/845),
  [`813ec2c`](https://github.com/Teal-Insights/excel-grapher/commit/813ec2cf6b33b64acc21121fdd831ebbdb53a06b))

### Code Style

- **exporter**: Sort emit_export_runtime import
  ([#845](https://github.com/Teal-Insights/excel-grapher/pull/845),
  [`813ec2c`](https://github.com/Teal-Insights/excel-grapher/commit/813ec2cf6b33b64acc21121fdd831ebbdb53a06b))

### Documentation

- Mark retired reader fields historical and drop leftover setter wording
  ([#845](https://github.com/Teal-Insights/excel-grapher/pull/845),
  [`813ec2c`](https://github.com/Teal-Insights/excel-grapher/commit/813ec2cf6b33b64acc21121fdd831ebbdb53a06b))

### Features

- **series-bindings**: Drop unused compute_* codegen and docstring subsystem
  ([#845](https://github.com/Teal-Insights/excel-grapher/pull/845),
  [`813ec2c`](https://github.com/Teal-Insights/excel-grapher/commit/813ec2cf6b33b64acc21121fdd831ebbdb53a06b))

### Refactoring

- Drop unused pickle, cache, and tensor legacy adapters
  ([#845](https://github.com/Teal-Insights/excel-grapher/pull/845),
  [`813ec2c`](https://github.com/Teal-Insights/excel-grapher/commit/813ec2cf6b33b64acc21121fdd831ebbdb53a06b))

- Drop unused pickle, runtime, scheduling, and compute_* leftovers
  ([#845](https://github.com/Teal-Insights/excel-grapher/pull/845),
  [`813ec2c`](https://github.com/Teal-Insights/excel-grapher/commit/813ec2cf6b33b64acc21121fdd831ebbdb53a06b))

- **exporter**: Require explicit modules for emit_runtime
  ([#845](https://github.com/Teal-Insights/excel-grapher/pull/845),
  [`813ec2c`](https://github.com/Teal-Insights/excel-grapher/commit/813ec2cf6b33b64acc21121fdd831ebbdb53a06b))

- **inverted-tree**: Drop unused catalog lookup helpers
  ([#845](https://github.com/Teal-Insights/excel-grapher/pull/845),
  [`813ec2c`](https://github.com/Teal-Insights/excel-grapher/commit/813ec2cf6b33b64acc21121fdd831ebbdb53a06b))

- **inverted-tree**: Drop unused rung and fused-loop scheduling
  ([#845](https://github.com/Teal-Insights/excel-grapher/pull/845),
  [`813ec2c`](https://github.com/Teal-Insights/excel-grapher/commit/813ec2cf6b33b64acc21121fdd831ebbdb53a06b))

- **series-bindings**: Drop leftover reader range helper
  ([#845](https://github.com/Teal-Insights/excel-grapher/pull/845),
  [`813ec2c`](https://github.com/Teal-Insights/excel-grapher/commit/813ec2cf6b33b64acc21121fdd831ebbdb53a06b))

### Testing

- **series-bindings**: Flatten leftover nested input.setter rewrites
  ([#845](https://github.com/Teal-Insights/excel-grapher/pull/845),
  [`813ec2c`](https://github.com/Teal-Insights/excel-grapher/commit/813ec2cf6b33b64acc21121fdd831ebbdb53a06b))


## v17.0.1 (2026-09-14)

### Bug Fixes

- **export**: Keep generated excel.py imports at module top
  ([#844](https://github.com/Teal-Insights/excel-grapher/pull/844),
  [`2a81563`](https://github.com/Teal-Insights/excel-grapher/commit/2a81563401c83883a44d09aec9c39c668dbbb239))

### Chores

- Remove unused library symbols from the dead-code audit
  ([#844](https://github.com/Teal-Insights/excel-grapher/pull/844),
  [`2a81563`](https://github.com/Teal-Insights/excel-grapher/commit/2a81563401c83883a44d09aec9c39c668dbbb239))

### Refactoring

- **export**: Give generated excel.py the sole xl_add
  ([#844](https://github.com/Teal-Insights/excel-grapher/pull/844),
  [`2a81563`](https://github.com/Teal-Insights/excel-grapher/commit/2a81563401c83883a44d09aec9c39c668dbbb239))

### Testing

- **export**: Lock generated excel.py and runtime.py as distinct layers
  ([#844](https://github.com/Teal-Insights/excel-grapher/pull/844),
  [`2a81563`](https://github.com/Teal-Insights/excel-grapher/commit/2a81563401c83883a44d09aec9c39c668dbbb239))


## v17.0.0 (2026-09-14)

### Features

- **series-bindings**: Drop unused input.setter and ctx setter emitter
  ([#840](https://github.com/Teal-Insights/excel-grapher/pull/840),
  [`14a2a61`](https://github.com/Teal-Insights/excel-grapher/commit/14a2a61c2320dc41ae3b190b8b0a33d315860a87))

### Testing

- **series-bindings**: Adapt leftover setter assertions after 1.16.0
  ([#840](https://github.com/Teal-Insights/excel-grapher/pull/840),
  [`14a2a61`](https://github.com/Teal-Insights/excel-grapher/commit/14a2a61c2320dc41ae3b190b8b0a33d315860a87))


## v16.0.0 (2026-09-13)

### Bug Fixes

- **export**: Compare formula neighbors symmetrically
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **export**: Describe gapped layouts as grids
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **export**: Fold expanding vintage SUM into one span (#831)
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **export**: Fold vintage opening stock and blank zipper indexes
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **export**: Fold vintage opening stock and blank zipper indexes (#828)
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **export**: List-concatenate constant-set lines for ty
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **export**: Pass string keys through the host driver when field names differ
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **export**: Scalar layouts keyed by sheet are keyed series
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **tests**: Patch the Model return in the smoke test; evaluator blank ranges in the differential
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

### Chores

- Exclude plans/ from ruff so evidence snippets stay as generated
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

### Documentation

- **plans**: Add a second synthetic scaling point to the peak-heap plan
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **plans**: Evidence report for readable public named-axis computation
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **plans**: Final size, parity, timing, and memory evidence for the LIC DSF package
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **plans**: Plan to reduce peak heap during named-axis code generation
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

### Features

- Named-axis inverted-tree replacement
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **export**: Compute named public outputs through inspectable named formulas
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **export**: Fold formula families across fixed, moving, and templated keys
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **export**: Formula series as functions of their coordinates
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **export**: Grid provenance and product views for nested layouts
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **export**: List ragged domains as coordinate runs
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **export**: Name formula families by axis relations
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **export**: Orchestrate public outputs through a memoized Model
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **export**: Views inside lookup tables and CHOOSE lists
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **exporter**: Emit named-axis input checks in validation.py
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **scripts**: Compare input defaults in the root-cause differential
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **scripts**: Compare recurrence-group members; read fractional integer measures as float
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **scripts**: Differential of a generated named package against the evaluator
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **scripts**: Read text-typed numeric input cells as numbers in sandbox reconciliation
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

### Performance Improvements

- **export**: Cache BoundSeries domain properties (#830)
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **export**: Cache host positions and formula references during emission
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

### Refactoring

- **export**: Concrete series classes and schema-based publication
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **export**: Emit _CONSTANTS_* aliases in data.py
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **export**: Prune flat-domain code paths and lower dual reads as keyed
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **export**: Share value-type tuples and constant sets
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **export**: Trust named results in internals and name unions of families
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

### Testing

- Type-check named generated modules without excel.py
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **export**: Adapt merged shared-subplan tests to named-axis
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **export**: Assert INSTRUMENT×vintage zipper uses issuance-year opening
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))

- **export**: Treat sparse tensor holes as blanks
  ([#837](https://github.com/Teal-Insights/excel-grapher/pull/837),
  [`336f3df`](https://github.com/Teal-Insights/excel-grapher/commit/336f3dfd54a05d48c861e6ba3d2822a9208ed2f0))


## v15.7.1 (2026-09-09)

### Bug Fixes

- **export**: Skip caller take() for shared-helper parameters
  ([#821](https://github.com/Teal-Insights/excel-grapher/pull/821),
  [`20f19ff`](https://github.com/Teal-Insights/excel-grapher/commit/20f19ff1af6cf99bf63addac0b07a78f33970d07))


## v15.7.0 (2026-09-09)

### Bug Fixes

- **viz**: Size the canvas backing store and cull offscreen edges
  ([#819](https://github.com/Teal-Insights/excel-grapher/pull/819),
  [`fc37cd4`](https://github.com/Teal-Insights/excel-grapher/commit/fc37cd427b263480d0639835888998d94b501b83))

### Features

- **viz**: Canvas boxes at Q-CRAFT scale, dots on large graphs
  ([#819](https://github.com/Teal-Insights/excel-grapher/pull/819),
  [`fc37cd4`](https://github.com/Teal-Insights/excel-grapher/commit/fc37cd427b263480d0639835888998d94b501b83))

- **viz**: Canvas painter for large statement graphs
  ([#819](https://github.com/Teal-Insights/excel-grapher/pull/819),
  [`fc37cd4`](https://github.com/Teal-Insights/excel-grapher/commit/fc37cd427b263480d0639835888998d94b501b83))

- **viz**: Paint large statement graphs on canvas
  ([#819](https://github.com/Teal-Insights/excel-grapher/pull/819),
  [`fc37cd4`](https://github.com/Teal-Insights/excel-grapher/commit/fc37cd427b263480d0639835888998d94b501b83))


## v15.6.0 (2026-09-09)

### Features

- **viz**: Accept GraphReadView in to_web_viz_payload
  ([#818](https://github.com/Teal-Insights/excel-grapher/pull/818),
  [`6cfb9e5`](https://github.com/Teal-Insights/excel-grapher/commit/6cfb9e59fba0467f3525ef2e5a8f62364b54f86f))


## v15.5.1 (2026-09-09)

### Bug Fixes

- Skip FormulaEvaluator leaf scan when values are unchanged
  ([#817](https://github.com/Teal-Insights/excel-grapher/pull/817),
  [`24440e4`](https://github.com/Teal-Insights/excel-grapher/commit/24440e42cb3aa60a54f4d03e9b6de147d454eca7))

- **viz**: Honor blank_ranges in statement-graph catalog walks
  ([#815](https://github.com/Teal-Insights/excel-grapher/pull/815),
  [`4524926`](https://github.com/Teal-Insights/excel-grapher/commit/452492642283d4bd4b552713b244c5f3825e2d4d))

### Testing

- Treat value generation as graph structure in projection copy
  ([#817](https://github.com/Teal-Insights/excel-grapher/pull/817),
  [`24440e4`](https://github.com/Teal-Insights/excel-grapher/commit/24440e42cb3aa60a54f4d03e9b6de147d454eca7))


## v15.5.0 (2026-09-09)

### Bug Fixes

- **viz**: Keep arrowheads visible on dashed lag edges
  ([#811](https://github.com/Teal-Insights/excel-grapher/pull/811),
  [`bd2e7c6`](https://github.com/Teal-Insights/excel-grapher/commit/bd2e7c6b7192e2b0b5a8ca5530d3784aef3a605a))

- **viz**: Keep statement-graph HTML usable on large bound workbooks
  ([#811](https://github.com/Teal-Insights/excel-grapher/pull/811),
  [`bd2e7c6`](https://github.com/Teal-Insights/excel-grapher/commit/bd2e7c6b7192e2b0b5a8ca5530d3784aef3a605a))

- **viz**: Open statement graphs on a readable camera window
  ([#811](https://github.com/Teal-Insights/excel-grapher/pull/811),
  [`bd2e7c6`](https://github.com/Teal-Insights/excel-grapher/commit/bd2e7c6b7192e2b0b5a8ca5530d3784aef3a605a))

- **viz**: Scale statement-graph arrowheads with the viewBox
  ([#811](https://github.com/Teal-Insights/excel-grapher/pull/811),
  [`bd2e7c6`](https://github.com/Teal-Insights/excel-grapher/commit/bd2e7c6b7192e2b0b5a8ca5530d3784aef3a605a))

- **viz**: Show directed arrowheads on statement-graph edges
  ([#811](https://github.com/Teal-Insights/excel-grapher/pull/811),
  [`bd2e7c6`](https://github.com/Teal-Insights/excel-grapher/commit/bd2e7c6b7192e2b0b5a8ca5530d3784aef3a605a))

### Features

- **viz**: Add statement-graph visualization from series bindings
  ([#811](https://github.com/Teal-Insights/excel-grapher/pull/811),
  [`bd2e7c6`](https://github.com/Teal-Insights/excel-grapher/commit/bd2e7c6b7192e2b0b5a8ca5530d3784aef3a605a))

- **viz**: Statement-graph visualization from series bindings
  ([#811](https://github.com/Teal-Insights/excel-grapher/pull/811),
  [`bd2e7c6`](https://github.com/Teal-Insights/excel-grapher/commit/bd2e7c6b7192e2b0b5a8ca5530d3784aef3a605a))


## v15.4.1 (2026-09-09)

### Bug Fixes

- **export**: Splice shared helpers only after params are bound
  ([#814](https://github.com/Teal-Insights/excel-grapher/pull/814),
  [`02c5a76`](https://github.com/Teal-Insights/excel-grapher/commit/02c5a76b8ee450be7ba42e26af994d279ee155ae))


## v15.4.0 (2026-09-09)

### Features

- Add topology-aware replace_node_formula
  ([#812](https://github.com/Teal-Insights/excel-grapher/pull/812),
  [`f821abe`](https://github.com/Teal-Insights/excel-grapher/commit/f821abefb7274c0fe29319f3c467c1a0d0f7305d))


## v15.3.0 (2026-09-08)

### Documentation

- Document mixed-series bound-leaf authoring
  ([#810](https://github.com/Teal-Insights/excel-grapher/pull/810),
  [`dfb498f`](https://github.com/Teal-Insights/excel-grapher/commit/dfb498fbff90a6f00f9b88aaf662bd5a5a365eb6))

### Features

- **export**: Double-bind retained graph leaves to input/constant series
  ([#810](https://github.com/Teal-Insights/excel-grapher/pull/810),
  [`dfb498f`](https://github.com/Teal-Insights/excel-grapher/commit/dfb498fbff90a6f00f9b88aaf662bd5a5a365eb6))


## v15.2.0 (2026-09-08)

### Bug Fixes

- Align consistency check with extraction masking
  ([#808](https://github.com/Teal-Insights/excel-grapher/pull/808),
  [`c562429`](https://github.com/Teal-Insights/excel-grapher/commit/c562429666f7c0bf196080d0d4df8131ad2cab73))

### Features

- Add fail-closed graph formula/edge consistency check
  ([#808](https://github.com/Teal-Insights/excel-grapher/pull/808),
  [`c562429`](https://github.com/Teal-Insights/excel-grapher/commit/c562429666f7c0bf196080d0d4df8131ad2cab73))

- Fail-closed projection formula/edge consistency check
  ([#808](https://github.com/Teal-Insights/excel-grapher/pull/808),
  [`c562429`](https://github.com/Teal-Insights/excel-grapher/commit/c562429666f7c0bf196080d0d4df8131ad2cab73))


## v15.1.0 (2026-09-08)

### Documentation

- Record LIC-DSF may-cycle SCC#0 investigation
  ([#809](https://github.com/Teal-Insights/excel-grapher/pull/809),
  [`68eda27`](https://github.com/Teal-Insights/excel-grapher/commit/68eda2780a6209c850124ff7c33759ce27c23873))

### Features

- **guards**: Consult leaf domains and cell-cell equality in may-cycle feasibility
  ([#809](https://github.com/Teal-Insights/excel-grapher/pull/809),
  [`68eda27`](https://github.com/Teal-Insights/excel-grapher/commit/68eda2780a6209c850124ff7c33759ce27c23873))

- **guards**: Load may-cycle solver MCVE fragments for feasibility replay
  ([#809](https://github.com/Teal-Insights/excel-grapher/pull/809),
  [`68eda27`](https://github.com/Teal-Insights/excel-grapher/commit/68eda2780a6209c850124ff7c33759ce27c23873))

- **guards**: Tighten may-cycle feasibility for LIC-DSF SCC#0 (#533)
  ([#809](https://github.com/Teal-Insights/excel-grapher/pull/809),
  [`68eda27`](https://github.com/Teal-Insights/excel-grapher/commit/68eda2780a6209c850124ff7c33759ce27c23873))

### Testing

- Build LIC-DSF chart shortlist without cached dynamic refs
  ([#807](https://github.com/Teal-Insights/excel-grapher/pull/807),
  [`c1aecdb`](https://github.com/Teal-Insights/excel-grapher/commit/c1aecdb626a182750a35861621a3a63ccdf65858))


## v15.0.0 (2026-09-08)

### Bug Fixes

- Drop leftover generate() internals from tests and scripts
  ([#805](https://github.com/Teal-Insights/excel-grapher/pull/805),
  [`d096c19`](https://github.com/Teal-Insights/excel-grapher/commit/d096c190ee1fbf480d2447c3f45182a203dc748a))

### Documentation

- Drop generated-export mention from formula_test
  ([#805](https://github.com/Teal-Insights/excel-grapher/pull/805),
  [`d096c19`](https://github.com/Teal-Insights/excel-grapher/commit/d096c190ee1fbf480d2447c3f45182a203dc748a))

### Features

- Remove address-keyed CodeGenerator.generate
  ([#805](https://github.com/Teal-Insights/excel-grapher/pull/805),
  [`d096c19`](https://github.com/Teal-Insights/excel-grapher/commit/d096c190ee1fbf480d2447c3f45182a203dc748a))


## v14.8.1 (2026-09-08)

### Performance Improvements

- **export**: Compact and intern patterned take index mappings
  ([#803](https://github.com/Teal-Insights/excel-grapher/pull/803),
  [`8d4c6e2`](https://github.com/Teal-Insights/excel-grapher/commit/8d4c6e2502334e6d005678beb8e4f618e115e0d1))


## v14.8.0 (2026-09-08)

### Documentation

- **export**: Describe compact interned domain emission
  ([#804](https://github.com/Teal-Insights/excel-grapher/pull/804),
  [`42e486f`](https://github.com/Teal-Insights/excel-grapher/commit/42e486f7b0f3cfa5e1262091a15b77b6d9aa4e01))

### Features

- **export**: Compact mostly-regular sparse multidimensional domains
  ([#804](https://github.com/Teal-Insights/excel-grapher/pull/804),
  [`42e486f`](https://github.com/Teal-Insights/excel-grapher/commit/42e486f7b0f3cfa5e1262091a15b77b6d9aa4e01))

### Performance Improvements

- **export**: Factor shared formula prefixes across generated API functions
  ([#801](https://github.com/Teal-Insights/excel-grapher/pull/801),
  [`d1afdbf`](https://github.com/Teal-Insights/excel-grapher/commit/d1afdbf79c2173f6ea679fb03aa2b21ec1758382))


## v14.7.3 (2026-09-08)

### Performance Improvements

- **export**: Reuse lookup tables and identical eager lookups
  ([#802](https://github.com/Teal-Insights/excel-grapher/pull/802),
  [`dc1a099`](https://github.com/Teal-Insights/excel-grapher/commit/dc1a0991688b140d9c5e79f797b3fc00ba565176))


## v14.7.2 (2026-09-08)

### Performance Improvements

- **export**: Compact inverted-tree aggregate member tables
  ([#800](https://github.com/Teal-Insights/excel-grapher/pull/800),
  [`2f50ab3`](https://github.com/Teal-Insights/excel-grapher/commit/2f50ab3cad9724fb339c5bc2afaed799d7b8fd09))

### Testing

- **export**: Treat Excel errors as success in the eager closure sweep
  ([#791](https://github.com/Teal-Insights/excel-grapher/pull/791),
  [`0053be2`](https://github.com/Teal-Insights/excel-grapher/commit/0053be2bdf3bb8b498e3cb417294869178a25c4e))


## v14.7.1 (2026-09-08)

### Bug Fixes

- **export**: Resolve per-member aggregate windows and schedule recursive ranges
  ([#794](https://github.com/Teal-Insights/excel-grapher/pull/794),
  [`8da8b6a`](https://github.com/Teal-Insights/excel-grapher/commit/8da8b6a2509f1009354adebbe74f404c51269560))


## v14.7.0 (2026-09-08)

### Features

- **export**: Emit inverted-tree shared worksheet functions
  ([#790](https://github.com/Teal-Insights/excel-grapher/pull/790),
  [`f75bf7c`](https://github.com/Teal-Insights/excel-grapher/commit/f75bf7c5dfa8fe4aa1103443bb9416ca542ec2a3))


## v14.6.1 (2026-09-08)

### Performance Improvements

- **export**: Intern keyed domains and emit affine catalog indices
  ([#789](https://github.com/Teal-Insights/excel-grapher/pull/789),
  [`9b13511`](https://github.com/Teal-Insights/excel-grapher/commit/9b13511583623264d8a08981214eafc7f9b3e683))


## v14.6.0 (2026-09-08)

### Bug Fixes

- **grapher**: Avoid exporter import in Node bind lookup adapters
  ([#787](https://github.com/Teal-Insights/excel-grapher/pull/787),
  [`d1740f4`](https://github.com/Teal-Insights/excel-grapher/commit/d1740f46de87f76c1fcaa60bb79d25b22d3dcf0b))

### Features

- **export**: Look up dimension binds and key points from graph nodes
  ([#787](https://github.com/Teal-Insights/excel-grapher/pull/787),
  [`d1740f4`](https://github.com/Teal-Insights/excel-grapher/commit/d1740f46de87f76c1fcaa60bb79d25b22d3dcf0b))

### Performance Improvements

- **export**: Coalesce identical inverted-tree branches
  ([`94a317d`](https://github.com/Teal-Insights/excel-grapher/commit/94a317d4ed696917d78f3b9863be585e916bcdf1))


## v14.5.5 (2026-09-08)

### Bug Fixes

- **export**: Demote partition-contraction cycles and fit demand indexes
  ([#783](https://github.com/Teal-Insights/excel-grapher/pull/783),
  [`82b8dcf`](https://github.com/Teal-Insights/excel-grapher/commit/82b8dcfd6f4664c5ba45cad2c29043caf20b062c))

- **export**: Restrict scenario-pair tables to the current statement
  ([#780](https://github.com/Teal-Insights/excel-grapher/pull/780),
  [`01ca1e3`](https://github.com/Teal-Insights/excel-grapher/commit/01ca1e35a8aff9d6fccb78bacb2bdec8ff3bc448))


## v14.5.4 (2026-09-08)

### Bug Fixes

- **export**: Emit INDEX selection for zero-offset OFFSET wrappers
  ([#782](https://github.com/Teal-Insights/excel-grapher/pull/782),
  [`f05acb0`](https://github.com/Teal-Insights/excel-grapher/commit/f05acb004fb7c833f1b181fe689265271437f7f7))

- **export**: Resolve aggregate range slots per statement member
  ([#781](https://github.com/Teal-Insights/excel-grapher/pull/781),
  [`b6d1ffd`](https://github.com/Teal-Insights/excel-grapher/commit/b6d1ffdf645ca5650fce37704ca4c2f8e918d8f2))


## v14.5.3 (2026-09-08)

### Bug Fixes

- **core**: Use Excel ties-away-from-zero for ROUND
  ([#774](https://github.com/Teal-Insights/excel-grapher/pull/774),
  [`01ab493`](https://github.com/Teal-Insights/excel-grapher/commit/01ab49323c8776101ce99faaabbff974afc186d6))

- **export**: Infer OFFSET anchors only within the current statement
  ([#773](https://github.com/Teal-Insights/excel-grapher/pull/773),
  [`b14ca10`](https://github.com/Teal-Insights/excel-grapher/commit/b14ca107914c7c6899a6f0ca83222c8eeda4b391))

### Code Style

- **test**: Drop unused imports after generate() bindings strip
  ([`84c3bde`](https://github.com/Teal-Insights/excel-grapher/commit/84c3bde8dabd2f03cae459ad19713d94e13b87a5))


## v14.5.2 (2026-09-08)

### Code Style

- Trim trailing blank line in key-axis cache test
  ([#770](https://github.com/Teal-Insights/excel-grapher/pull/770),
  [`3d55e09`](https://github.com/Teal-Insights/excel-grapher/commit/3d55e099b7a3e17a5e8c13abbb0eaf52427e340c))

### Performance Improvements

- **export**: Cache key-axis inference per BoundSeries
  ([#770](https://github.com/Teal-Insights/excel-grapher/pull/770),
  [`3d55e09`](https://github.com/Teal-Insights/excel-grapher/commit/3d55e099b7a3e17a5e8c13abbb0eaf52427e340c))


## v14.5.1 (2026-09-08)

### Bug Fixes

- **export**: Add inverted-tree AND, OR, NOT runtime helpers
  ([#768](https://github.com/Teal-Insights/excel-grapher/pull/768),
  [`37fb23b`](https://github.com/Teal-Insights/excel-grapher/commit/37fb23bb916ce7d896632bf800d8932ec71c4e21))


## v14.5.0 (2026-09-08)

### Features

- **export**: Emit inverted-tree series metadata with @publish
  ([#767](https://github.com/Teal-Insights/excel-grapher/pull/767),
  [`00d047c`](https://github.com/Teal-Insights/excel-grapher/commit/00d047c877c593430a8b5beb13b2ad663181896f))

### Testing

- **export**: Satisfy ty when reading publish metadata
  ([#767](https://github.com/Teal-Insights/excel-grapher/pull/767),
  [`00d047c`](https://github.com/Teal-Insights/excel-grapher/commit/00d047c877c593430a8b5beb13b2ad663181896f))


## v14.4.5 (2026-09-07)

### Bug Fixes

- **export**: Keep vintage residual DAGs per outer partition (#762)
  ([#763](https://github.com/Teal-Insights/excel-grapher/pull/763),
  [`3ac7767`](https://github.com/Teal-Insights/excel-grapher/commit/3ac77671c5ccf72f9637d4a06f582b24f79a5467))


## v14.4.4 (2026-09-07)

### Bug Fixes

- **export**: Classify CHOOSE year-row lookup axes per instrument
  ([#761](https://github.com/Teal-Insights/excel-grapher/pull/761),
  [`e4b2cc7`](https://github.com/Teal-Insights/excel-grapher/commit/e4b2cc72baed418e0e5bf47c3b74013e705ec242))


## v14.4.3 (2026-09-07)

### Bug Fixes

- **grapher**: Pin sheet_order object in sort-key cache
  ([#758](https://github.com/Teal-Insights/excel-grapher/pull/758),
  [`ec1133a`](https://github.com/Teal-Insights/excel-grapher/commit/ec1133ab43e0afbe9a40accc3f6a8cbe6c5bece5))

### Performance Improvements

- **grapher**: Skip argument-env expansion for abstract INDEX/MATCH (#757)
  ([#759](https://github.com/Teal-Insights/excel-grapher/pull/759),
  [`b7b87c8`](https://github.com/Teal-Insights/excel-grapher/commit/b7b87c8dbe0e0495b48a3c70b595a4f7f7d37dd4))

- **grapher**: Sort extract deps once without NodeKey round-trips
  ([#758](https://github.com/Teal-Insights/excel-grapher/pull/758),
  [`ec1133a`](https://github.com/Teal-Insights/excel-grapher/commit/ec1133ab43e0afbe9a40accc3f6a8cbe6c5bece5))


## v14.4.2 (2026-09-07)

### Bug Fixes

- **export**: Classify CHOOSE year-row lookups as keyed
  ([#755](https://github.com/Teal-Insights/excel-grapher/pull/755),
  [`d34fa49`](https://github.com/Teal-Insights/excel-grapher/commit/d34fa49b728161d9429598bf800bb5e1165809f0))


## v14.4.1 (2026-09-07)

### Bug Fixes

- **export**: Classify IF dual-reads of two SCENARIO pairs as keyed
  ([#753](https://github.com/Teal-Insights/excel-grapher/pull/753),
  [`fafa777`](https://github.com/Teal-Insights/excel-grapher/commit/fafa7778c03d643a5f048d82e61cbc11f1385187))


## v14.4.0 (2026-09-07)

### Features

- **export**: Lower inverted-tree array AVERAGE(IF) and MAX(IF)
  ([#751](https://github.com/Teal-Insights/excel-grapher/pull/751),
  [`bf1c066`](https://github.com/Teal-Insights/excel-grapher/commit/bf1c066523a55a9c3ceafa848d7573d8c1959664))


## v14.3.1 (2026-09-07)

### Bug Fixes

- **export**: Treat richer-keyed schedule producers as peers
  ([#748](https://github.com/Teal-Insights/excel-grapher/pull/748),
  [`1d271a9`](https://github.com/Teal-Insights/excel-grapher/commit/1d271a99f49f54178bcb395a191d1eb0034b7bce))


## v14.3.0 (2026-09-07)

### Bug Fixes

- **export**: Ignore lookup ranges when detecting array IF
  ([#744](https://github.com/Teal-Insights/excel-grapher/pull/744),
  [`19f8ea9`](https://github.com/Teal-Insights/excel-grapher/commit/19f8ea984f6c3b3dcbf7c3e57f4a4c75a8b2bfb9))

- **export**: Whitelist array-IF interiors
  ([#744](https://github.com/Teal-Insights/excel-grapher/pull/744),
  [`19f8ea9`](https://github.com/Teal-Insights/excel-grapher/commit/19f8ea984f6c3b3dcbf7c3e57f4a4c75a8b2bfb9))

### Features

- **export**: Emit array IF via xl_if in codegen
  ([#744](https://github.com/Teal-Insights/excel-grapher/pull/744),
  [`19f8ea9`](https://github.com/Teal-Insights/excel-grapher/commit/19f8ea984f6c3b3dcbf7c3e57f4a4c75a8b2bfb9))

- **export**: Lower inverted-tree array SUM(IF)
  ([#744](https://github.com/Teal-Insights/excel-grapher/pull/744),
  [`19f8ea9`](https://github.com/Teal-Insights/excel-grapher/commit/19f8ea984f6c3b3dcbf7c3e57f4a4c75a8b2bfb9))


## v14.2.12 (2026-09-07)

### Bug Fixes

- **export**: Degrade ambiguous T+1 seeds instead of raising
  ([#746](https://github.com/Teal-Insights/excel-grapher/pull/746),
  [`605da55`](https://github.com/Teal-Insights/excel-grapher/commit/605da5591b2ca220f82eb07af83b66406977005f))


## v14.2.11 (2026-09-07)

### Bug Fixes

- **export**: Keep keyed dual-reads with a constant scenario coread
  ([#742](https://github.com/Teal-Insights/excel-grapher/pull/742),
  [`7e10c06`](https://github.com/Teal-Insights/excel-grapher/commit/7e10c06fc80c74458ca3bb65643ac751165dc9ac))

### Testing

- **export**: Assert remapped path and Threshold literal in a33 emit
  ([#742](https://github.com/Teal-Insights/excel-grapher/pull/742),
  [`7e10c06`](https://github.com/Teal-Insights/excel-grapher/commit/7e10c06fc80c74458ca3bb65643ac751165dc9ac))


## v14.2.10 (2026-09-06)

### Bug Fixes

- **export**: Remap keyed dual-reads when SCENARIO vocabularies differ
  ([#740](https://github.com/Teal-Insights/excel-grapher/pull/740),
  [`78cc12b`](https://github.com/Teal-Insights/excel-grapher/commit/78cc12b0678a8388693e253ae9f4a21f0ad6f502))


## v14.2.9 (2026-09-06)

### Bug Fixes

- **export**: Pin keyed dual-reads by Excel axis, not every $
  ([#738](https://github.com/Teal-Insights/excel-grapher/pull/738),
  [`f151993`](https://github.com/Teal-Insights/excel-grapher/commit/f151993eb5ddaaa8fd38b287239c89890db60e98))


## v14.2.8 (2026-09-06)

### Bug Fixes

- **export**: Classify dual reads from keys and shift, not catalog adjacency
  ([#736](https://github.com/Teal-Insights/excel-grapher/pull/736),
  [`77df96f`](https://github.com/Teal-Insights/excel-grapher/commit/77df96f13395c94ba661bfbeada505ac50db85c4))


## v14.2.7 (2026-09-06)

### Bug Fixes

- **export**: Classify same-year dual reads as keyed accesses
  ([#734](https://github.com/Teal-Insights/excel-grapher/pull/734),
  [`fb75dbb`](https://github.com/Teal-Insights/excel-grapher/commit/fb75dbb105064f5622f0f12ef1eb490522db3a3f))

### Documentation

- Retarget SUM(IF) export gap from #483 to #732
  ([#731](https://github.com/Teal-Insights/excel-grapher/pull/731),
  [`df1d520`](https://github.com/Teal-Insights/excel-grapher/commit/df1d52018901c581217c8742264482a227ee7e67))

- **grapher**: Record array-IF guard influence vs load
  ([#731](https://github.com/Teal-Insights/excel-grapher/pull/731),
  [`df1d520`](https://github.com/Teal-Insights/excel-grapher/commit/df1d52018901c581217c8742264482a227ee7e67))


## v14.2.6 (2026-09-06)

### Bug Fixes

- **export**: Lower OFFSET(INDEX(...)) to the destination series
  ([#730](https://github.com/Teal-Insights/excel-grapher/pull/730),
  [`1277455`](https://github.com/Teal-Insights/excel-grapher/commit/1277455863821b7977b304e779fc200e902c62f3))


## v14.2.5 (2026-09-06)

### Bug Fixes

- **grapher**: Sound INDEX shape cache and unify FormulaShape parse
  ([#728](https://github.com/Teal-Insights/excel-grapher/pull/728),
  [`2fa5a92`](https://github.com/Teal-Insights/excel-grapher/commit/2fa5a92c5b93e70729f0e8d01112a29d5b5272c2))


## v14.2.4 (2026-09-06)

### Performance Improvements

- **grapher**: Speed up LIC-DSF-scale extract (#716)
  ([#719](https://github.com/Teal-Insights/excel-grapher/pull/719),
  [`fd5379c`](https://github.com/Teal-Insights/excel-grapher/commit/fd5379c8037069dd5c3bfde0a2508f6a2cb39f11))


## v14.2.3 (2026-09-06)

### Performance Improvements

- **grapher**: Reuse env membership, named-range regex, and sheet bounds
  ([#718](https://github.com/Teal-Insights/excel-grapher/pull/718),
  [`524a622`](https://github.com/Teal-Insights/excel-grapher/commit/524a62240b8810320d34a2227fc1a503f103490d))


## v14.2.2 (2026-09-06)

### Performance Improvements

- **grapher**: Cache repeated provenance walks
  ([#717](https://github.com/Teal-Insights/excel-grapher/pull/717),
  [`7137692`](https://github.com/Teal-Insights/excel-grapher/commit/71376922238447e38e28e70479c4fc4cf08faa95))


## v14.2.1 (2026-09-06)

### Bug Fixes

- **export**: Lower sparse MATCH/INDEX next-non-blank idiom
  ([#714](https://github.com/Teal-Insights/excel-grapher/pull/714),
  [`bb5bcc2`](https://github.com/Teal-Insights/excel-grapher/commit/bb5bcc21c6662cefe3536c8193a3a87915cc06b0))


## v14.2.0 (2026-09-06)

### Features

- **export**: Emit multi-owner MATCH/INDEX windows positionally
  ([#711](https://github.com/Teal-Insights/excel-grapher/pull/711),
  [`2d529e8`](https://github.com/Teal-Insights/excel-grapher/commit/2d529e873fd803cb7e69d67c9c022a3d37a1ccea))

### Testing

- **export**: Add multi-owner INDEX/MATCH inverted-tree regression
  ([#711](https://github.com/Teal-Insights/excel-grapher/pull/711),
  [`2d529e8`](https://github.com/Teal-Insights/excel-grapher/commit/2d529e873fd803cb7e69d67c9c022a3d37a1ccea))


## v14.1.1 (2026-09-06)

### Bug Fixes

- **export**: Keep on-graph leaves in series formula catalog
  ([#709](https://github.com/Teal-Insights/excel-grapher/pull/709),
  [`01d17da`](https://github.com/Teal-Insights/excel-grapher/commit/01d17da20454056e32d8bbe5db15c17bc75ab50d))

### Testing

- **export**: Narrow series hole_at before reading kind
  ([#709](https://github.com/Teal-Insights/excel-grapher/pull/709),
  [`01d17da`](https://github.com/Teal-Insights/excel-grapher/commit/01d17da20454056e32d8bbe5db15c17bc75ab50d))


## v14.1.0 (2026-09-06)

### Features

- **grapher**: Add select_shortest_path_subgraph
  ([#706](https://github.com/Teal-Insights/excel-grapher/pull/706),
  [`7c542fe`](https://github.com/Teal-Insights/excel-grapher/commit/7c542feed053f23d1cab635ae1ec6b91426b5e67))

### Testing

- **grapher**: Use A1 keys that survive normalize_key
  ([#706](https://github.com/Teal-Insights/excel-grapher/pull/706),
  [`7c542fe`](https://github.com/Teal-Insights/excel-grapher/commit/7c542feed053f23d1cab635ae1ec6b91426b5e67))


## v14.0.1 (2026-09-06)

### Bug Fixes

- **export**: Honor blank_ranges CellRef in inverted-tree emit
  ([#704](https://github.com/Teal-Insights/excel-grapher/pull/704),
  [`f43823f`](https://github.com/Teal-Insights/excel-grapher/commit/f43823f8a10b6bad62c86f77bfd198337840dacb))

- **series_bindings**: Apply exclude_rows in validate (#594)
  ([#705](https://github.com/Teal-Insights/excel-grapher/pull/705),
  [`c2901d2`](https://github.com/Teal-Insights/excel-grapher/commit/c2901d2de6f34dc2ca1e8531daade16063b60b60))


## v14.0.0 (2026-09-05)

### Features

- **export**: Remove the ctx package exporter
  ([#702](https://github.com/Teal-Insights/excel-grapher/pull/702),
  [`24cb32e`](https://github.com/Teal-Insights/excel-grapher/commit/24cb32e86b53b38fed16f2fd636f4a8f4a0b8bbb))


## v13.7.1 (2026-09-05)

### Bug Fixes

- **export**: Honor blank_ranges in inverted-tree emit
  ([#701](https://github.com/Teal-Insights/excel-grapher/pull/701),
  [`94b3961`](https://github.com/Teal-Insights/excel-grapher/commit/94b39618e44659e839e7288414466774485efe14))


## v13.7.0 (2026-09-05)

### Bug Fixes

- **export**: Gather irregular inverted-tree year picks via literal index map
  ([#697](https://github.com/Teal-Insights/excel-grapher/pull/697),
  [`157e02f`](https://github.com/Teal-Insights/excel-grapher/commit/157e02f20bbfe13bf076238fbea9a09da464aa5a))

- **export**: Gather sparse inverted-tree year picks via literal index map
  ([#697](https://github.com/Teal-Insights/excel-grapher/pull/697),
  [`157e02f`](https://github.com/Teal-Insights/excel-grapher/commit/157e02f20bbfe13bf076238fbea9a09da464aa5a))

- **export**: Keep cached-value coerce typed as Any
  ([#698](https://github.com/Teal-Insights/excel-grapher/pull/698),
  [`9fac457`](https://github.com/Teal-Insights/excel-grapher/commit/9fac457877a340ec265ea70cfe02b0dda63bdcb9))

- **export**: Take full-catalog helpers at irregular gather call sites
  ([#697](https://github.com/Teal-Insights/excel-grapher/pull/697),
  [`157e02f`](https://github.com/Teal-Insights/excel-grapher/commit/157e02f20bbfe13bf076238fbea9a09da464aa5a))

### Features

- **export**: Retain holes in matrix formula series
  ([#698](https://github.com/Teal-Insights/excel-grapher/pull/698),
  [`9fac457`](https://github.com/Teal-Insights/excel-grapher/commit/9fac457877a340ec265ea70cfe02b0dda63bdcb9))


## v13.6.4 (2026-09-05)

### Bug Fixes

- **export**: Keep partial_graph_overlap series in inverted-tree emit
  ([#694](https://github.com/Teal-Insights/excel-grapher/pull/694),
  [`40398c6`](https://github.com/Teal-Insights/excel-grapher/commit/40398c6064a8180c0eac9c8ad43df6894fc88322))

- **export**: Narrow emit validation and keep scan working buffers
  ([#694](https://github.com/Teal-Insights/excel-grapher/pull/694),
  [`40398c6`](https://github.com/Teal-Insights/excel-grapher/commit/40398c6064a8180c0eac9c8ad43df6894fc88322))


## v13.6.3 (2026-09-04)

### Bug Fixes

- **export**: Narrow as_measure return type with dtype overloads
  ([#692](https://github.com/Teal-Insights/excel-grapher/pull/692),
  [`6658fa0`](https://github.com/Teal-Insights/excel-grapher/commit/6658fa09a884b2069ce5d4ad3a2abd97f9944d0c))


## v13.6.2 (2026-09-04)

### Bug Fixes

- **export**: Publish inverted-tree keyed meta via setattr
  ([#691](https://github.com/Teal-Insights/excel-grapher/pull/691),
  [`3b2c82c`](https://github.com/Teal-Insights/excel-grapher/commit/3b2c82c617896b430eb9cf51fd613e5240cab666))

- **export**: Widen numeric inverted-tree leaf annotations with | str
  ([#690](https://github.com/Teal-Insights/excel-grapher/pull/690),
  [`baa6bf7`](https://github.com/Teal-Insights/excel-grapher/commit/baa6bf7b32917f3e1bfe912208ce735da47fa140))


## v13.6.1 (2026-09-04)

### Bug Fixes

- **export**: Cut inverted-tree generate time on large catalogs
  ([#686](https://github.com/Teal-Insights/excel-grapher/pull/686),
  [`4efff1c`](https://github.com/Teal-Insights/excel-grapher/commit/4efff1c8023cbb686400ee6f2a515525371ec5d4))


## v13.6.0 (2026-09-04)

### Bug Fixes

- Lower absolute series refs as static catalog indexes
  ([#685](https://github.com/Teal-Insights/excel-grapher/pull/685),
  [`e10a17d`](https://github.com/Teal-Insights/excel-grapher/commit/e10a17d6571923cfa3bffde280b1b64a9226c96e))

### Features

- **cli**: Apply DynamicRefConfig constraints in bindings validate
  ([#684](https://github.com/Teal-Insights/excel-grapher/pull/684),
  [`8b1669e`](https://github.com/Teal-Insights/excel-grapher/commit/8b1669ea94da799bd2203da26726024a8c7a4c72))


## v13.5.0 (2026-09-04)

### Features

- **series_bindings**: Map scalar input needles via input.value_map
  ([#680](https://github.com/Teal-Insights/excel-grapher/pull/680),
  [`0212339`](https://github.com/Teal-Insights/excel-grapher/commit/02123398a3487f089c885071114fc540a9df03b9))


## v13.4.0 (2026-09-04)

### Features

- **export**: Publish inverted-tree key domains on compute_*
  ([#679](https://github.com/Teal-Insights/excel-grapher/pull/679),
  [`8c309d7`](https://github.com/Teal-Insights/excel-grapher/commit/8c309d72622e27504c58a8b6268abb3e0a03ed0b))


## v13.3.1 (2026-09-04)

### Bug Fixes

- **series_bindings**: Reject duplicate ids and A1 geometry in public names
  ([#678](https://github.com/Teal-Insights/excel-grapher/pull/678),
  [`865369f`](https://github.com/Teal-Insights/excel-grapher/commit/865369f028bc75406a658610c96c0a1e666841bc))

### Documentation

- Cite #667 and #668 from the inverted-tree fail-closed list
  ([#669](https://github.com/Teal-Insights/excel-grapher/pull/669),
  [`12abaeb`](https://github.com/Teal-Insights/excel-grapher/commit/12abaebe9a902e60fe57c9c0bbd4d44ce49777e8))

- Link #662 port follow-ups to #666 #667 #668
  ([#669](https://github.com/Teal-Insights/excel-grapher/pull/669),
  [`12abaeb`](https://github.com/Teal-Insights/excel-grapher/commit/12abaebe9a902e60fe57c9c0bbd4d44ce49777e8))

- Link #662 port follow-ups to #666–#668
  ([#669](https://github.com/Teal-Insights/excel-grapher/pull/669),
  [`12abaeb`](https://github.com/Teal-Insights/excel-grapher/commit/12abaebe9a902e60fe57c9c0bbd4d44ce49777e8))


## v13.3.0 (2026-09-04)

### Bug Fixes

- **export**: Drop zero row terms from INDIRECT catalog indexes
  ([#672](https://github.com/Teal-Insights/excel-grapher/pull/672),
  [`0a7b3c5`](https://github.com/Teal-Insights/excel-grapher/commit/0a7b3c584ffc308157bc397a39f68fcd8d5ad20a))

### Features

- **export**: Lower inverted-tree INDIRECT from graph edges
  ([#672](https://github.com/Teal-Insights/excel-grapher/pull/672),
  [`0a7b3c5`](https://github.com/Teal-Insights/excel-grapher/commit/0a7b3c584ffc308157bc397a39f68fcd8d5ad20a))


## v13.2.1 (2026-09-04)

### Bug Fixes

- **export**: Align inverted-tree data.py annotations with compute_* params
  ([#674](https://github.com/Teal-Insights/excel-grapher/pull/674),
  [`43448dc`](https://github.com/Teal-Insights/excel-grapher/commit/43448dccde859c121cd0776e45f27856ad71e36a))


## v13.2.0 (2026-09-04)

### Features

- **export**: Lower inverted-tree SUM/SUMPRODUCT and remaining ref shapes
  ([#671](https://github.com/Teal-Insights/excel-grapher/pull/671),
  [`14057d4`](https://github.com/Teal-Insights/excel-grapher/commit/14057d463649fec3d2860557729b1f4de43f8451))


## v13.1.0 (2026-09-04)

### Features

- **export**: Enforce input.domain on inverted-tree compute arguments
  ([#670](https://github.com/Teal-Insights/excel-grapher/pull/670),
  [`a746d4a`](https://github.com/Teal-Insights/excel-grapher/commit/a746d4a70397b531a1c960d191eb01357037f06d))


## v13.0.0 (2026-09-04)

### Features

- Import inverted-tree constants from data instead of compute kwargs
  ([#664](https://github.com/Teal-Insights/excel-grapher/pull/664),
  [`c2a745c`](https://github.com/Teal-Insights/excel-grapher/commit/c2a745cc5338fc9b8e9b213b501c9bfe132a2016))

- **export**: Import inverted-tree constants from data in compute bodies
  ([#664](https://github.com/Teal-Insights/excel-grapher/pull/664),
  [`c2a745c`](https://github.com/Teal-Insights/excel-grapher/commit/c2a745cc5338fc9b8e9b213b501c9bfe132a2016))

### Testing

- **export**: Type inverted-tree constant-count helper as ModuleType
  ([#664](https://github.com/Teal-Insights/excel-grapher/pull/664),
  [`c2a745c`](https://github.com/Teal-Insights/excel-grapher/commit/c2a745cc5338fc9b8e9b213b501c9bfe132a2016))


## v12.8.0 (2026-09-04)

### Documentation

- Inverted-tree as primary paradigm and ctx deprecation plan
  ([#665](https://github.com/Teal-Insights/excel-grapher/pull/665),
  [`32d4174`](https://github.com/Teal-Insights/excel-grapher/commit/32d4174d0c47abdb464ffb91aae142251a5ab5c3))

### Features

- **export**: Smoke inverted-tree computes and emit datetime leaves
  ([#665](https://github.com/Teal-Insights/excel-grapher/pull/665),
  [`32d4174`](https://github.com/Teal-Insights/excel-grapher/commit/32d4174d0c47abdb464ffb91aae142251a5ab5c3))

### Testing

- **export**: Probe ctx features against inverted-tree export
  ([#665](https://github.com/Teal-Insights/excel-grapher/pull/665),
  [`32d4174`](https://github.com/Teal-Insights/excel-grapher/commit/32d4174d0c47abdb464ffb91aae142251a5ab5c3))


## v12.7.2 (2026-09-04)

### Bug Fixes

- **export**: Index fused partition seeds with _area
  ([#661](https://github.com/Teal-Insights/excel-grapher/pull/661),
  [`959bd1a`](https://github.com/Teal-Insights/excel-grapher/commit/959bd1a1b1b21db91055cdfa6dac4e0f6b8527e2))

### Testing

- **export**: Replace inverted-tree generator wall-clock bounds with op counts
  ([#660](https://github.com/Teal-Insights/excel-grapher/pull/660),
  [`a83b75d`](https://github.com/Teal-Insights/excel-grapher/commit/a83b75d857c86bab16fe69353f1765a3505b1769))


## v12.7.1 (2026-09-04)

### Bug Fixes

- **export**: Classify block access per statement, not per series
  ([#659](https://github.com/Teal-Insights/excel-grapher/pull/659),
  [`ca0bd62`](https://github.com/Teal-Insights/excel-grapher/commit/ca0bd621adfb587474068f85b1945c19c159a32d))

- **export**: Lower INDEX into a block when the range overhangs it
  ([#659](https://github.com/Teal-Insights/excel-grapher/pull/659),
  [`ca0bd62`](https://github.com/Teal-Insights/excel-grapher/commit/ca0bd621adfb587474068f85b1945c19c159a32d))


## v12.7.0 (2026-09-04)

### Bug Fixes

- **core**: Compare with Excel type-rank, including the array fastpath
  ([#658](https://github.com/Teal-Insights/excel-grapher/pull/658),
  [`24a9196`](https://github.com/Teal-Insights/excel-grapher/commit/24a91964c4395d7a5c63c5e4aa4a47b0ed97edef))

- **core**: Share type-rank comparison with inverted-tree runtime
  ([#658](https://github.com/Teal-Insights/excel-grapher/pull/658),
  [`24a9196`](https://github.com/Teal-Insights/excel-grapher/commit/24a91964c4395d7a5c63c5e4aa4a47b0ed97edef))

- **export**: Classify INDEX/OFFSET access then emit via affine anchors
  ([#658](https://github.com/Teal-Insights/excel-grapher/pull/658),
  [`24a9196`](https://github.com/Teal-Insights/excel-grapher/commit/24a91964c4395d7a5c63c5e4aa4a47b0ed97edef))

- **export**: Fail closed only on several host±1 seeds
  ([#658](https://github.com/Teal-Insights/excel-grapher/pull/658),
  [`24a9196`](https://github.com/Teal-Insights/excel-grapher/commit/24a91964c4395d7a5c63c5e4aa4a47b0ed97edef))

- **export**: Type inverted-tree operator wrappers as FormulaValue
  ([#658](https://github.com/Teal-Insights/excel-grapher/pull/658),
  [`24a9196`](https://github.com/Teal-Insights/excel-grapher/commit/24a91964c4395d7a5c63c5e4aa4a47b0ed97edef))

### Features

- **export**: Add local inverted-tree workbook corpus harness
  ([#658](https://github.com/Teal-Insights/excel-grapher/pull/658),
  [`24a9196`](https://github.com/Teal-Insights/excel-grapher/commit/24a91964c4395d7a5c63c5e4aa4a47b0ed97edef))

- **export**: Derive inverted-tree INDEX/OFFSET access from graph edges
  ([#658](https://github.com/Teal-Insights/excel-grapher/pull/658),
  [`24a9196`](https://github.com/Teal-Insights/excel-grapher/commit/24a91964c4395d7a5c63c5e4aa4a47b0ed97edef))

### Testing

- **core**: Type-rank equality for numeric-string ndarray pairs
  ([#658](https://github.com/Teal-Insights/excel-grapher/pull/658),
  [`24a9196`](https://github.com/Teal-Insights/excel-grapher/commit/24a91964c4395d7a5c63c5e4aa4a47b0ed97edef))


## v12.6.2 (2026-09-04)

### Bug Fixes

- **export**: Lower INDEX/OFFSET into a 2-D block without dropping the column
  ([`88f1647`](https://github.com/Teal-Insights/excel-grapher/commit/88f1647ebf7bf17665db39a4531a2cc5c00d9d06))

- **export**: Tighten 2-D INDEX fixtures and emitted flat-index terms
  ([`53c61dd`](https://github.com/Teal-Insights/excel-grapher/commit/53c61dd8f078f218d2e87f4648799db4bffde4ac))

### Documentation

- **export**: Inverted-tree plan §11–§12 — graph-derived lowering and local corpus (#656)
  ([#657](https://github.com/Teal-Insights/excel-grapher/pull/657),
  [`6a186e6`](https://github.com/Teal-Insights/excel-grapher/commit/6a186e62b9312f31db069fb75edaff8bcb28e70b))

### Testing

- **export**: Cover INDEX/OFFSET into a 2-D bound block
  ([`9ad9b1e`](https://github.com/Teal-Insights/excel-grapher/commit/9ad9b1e8465e5510c44359b6671a2b17e5f78520))


## v12.6.1 (2026-09-04)

### Bug Fixes

- **export**: Do not treat matrix row copies as year-0 scan seeds
  ([`ffef793`](https://github.com/Teal-Insights/excel-grapher/commit/ffef79364b33474c4e4e3df122c062a0a175f3fe))

### Chores

- Retrigger CI after unrelated catalog timing flake
  ([#647](https://github.com/Teal-Insights/excel-grapher/pull/647),
  [`a42bfaa`](https://github.com/Teal-Insights/excel-grapher/commit/a42bfaa275273d39b8e11b3b7486c69ac2ac6fbd))

### Refactoring

- **export**: Inverted-tree rung symmetry and force_rung=2 fallthrough
  ([#647](https://github.com/Teal-Insights/excel-grapher/pull/647),
  [`a42bfaa`](https://github.com/Teal-Insights/excel-grapher/commit/a42bfaa275273d39b8e11b3b7486c69ac2ac6fbd))

- **export**: Symmetric inverted-tree rungs and force_rung=2 fallthrough
  ([#647](https://github.com/Teal-Insights/excel-grapher/pull/647),
  [`a42bfaa`](https://github.com/Teal-Insights/excel-grapher/commit/a42bfaa275273d39b8e11b3b7486c69ac2ac6fbd))

### Testing

- **export**: Absorb timer noise in catalog partition linearity check
  ([#647](https://github.com/Teal-Insights/excel-grapher/pull/647),
  [`a42bfaa`](https://github.com/Teal-Insights/excel-grapher/commit/a42bfaa275273d39b8e11b3b7486c69ac2ac6fbd))

- **export**: Retire inverted-tree _exec_scan and eval_instance greps
  ([#648](https://github.com/Teal-Insights/excel-grapher/pull/648),
  [`eb8b0de`](https://github.com/Teal-Insights/excel-grapher/commit/eb8b0de7ee530ec9c841c04c30a9b5c9b505c07f))

- **export**: Retire inverted-tree `_exec_scan` and `eval_instance` greps
  ([#648](https://github.com/Teal-Insights/excel-grapher/pull/648),
  [`eb8b0de`](https://github.com/Teal-Insights/excel-grapher/commit/eb8b0de7ee530ec9c841c04c30a9b5c9b505c07f))

- **export**: Stabilize partition_catalog linearity timing
  ([#648](https://github.com/Teal-Insights/excel-grapher/pull/648),
  [`eb8b0de`](https://github.com/Teal-Insights/excel-grapher/commit/eb8b0de7ee530ec9c841c04c30a9b5c9b505c07f))


## v12.6.0 (2026-09-04)

### Features

- **export**: Fuse matrix SCCs on per-partition TIME_PERIOD
  ([#646](https://github.com/Teal-Insights/excel-grapher/pull/646),
  [`3b71aac`](https://github.com/Teal-Insights/excel-grapher/commit/3b71aac5db08e1c12c7691f151ac83e01dde8de4))


## v12.5.4 (2026-09-04)

### Bug Fixes

- **export**: Coerce inverted-tree arithmetic and comparison operands
  ([#643](https://github.com/Teal-Insights/excel-grapher/pull/643),
  [`f8db842`](https://github.com/Teal-Insights/excel-grapher/commit/f8db842b1a45777ae96571cf633085becedd792a))

- **export**: Coerce inverted-tree operator operands (#635)
  ([#643](https://github.com/Teal-Insights/excel-grapher/pull/643),
  [`f8db842`](https://github.com/Teal-Insights/excel-grapher/commit/f8db842b1a45777ae96571cf633085becedd792a))

- **export**: Keep inverted-tree indexes integral after coercion
  ([#643](https://github.com/Teal-Insights/excel-grapher/pull/643),
  [`f8db842`](https://github.com/Teal-Insights/excel-grapher/commit/f8db842b1a45777ae96571cf633085becedd792a))

- **export**: Normalize inverted-tree catalog addresses once
  ([#645](https://github.com/Teal-Insights/excel-grapher/pull/645),
  [`effb353`](https://github.com/Teal-Insights/excel-grapher/commit/effb3537e73bf4c623553259fbcdc72b44175f20))


## v12.5.3 (2026-09-04)

### Bug Fixes

- **export**: Classify seed/terminal lags by schedule and relative refs
  ([#644](https://github.com/Teal-Insights/excel-grapher/pull/644),
  [`c747e8f`](https://github.com/Teal-Insights/excel-grapher/commit/c747e8f49bb75bea1f74dda1a300f548bee98441))


## v12.5.2 (2026-09-04)

### Bug Fixes

- **export**: O(1) statement lookup for fused-region planning
  ([#642](https://github.com/Teal-Insights/excel-grapher/pull/642),
  [`4285341`](https://github.com/Teal-Insights/excel-grapher/commit/4285341187a07f017e75caa49b2417ac0ff8c150))

- **export**: Skip statement-map rebuild when partition is unchanged
  ([#642](https://github.com/Teal-Insights/excel-grapher/pull/642),
  [`4285341`](https://github.com/Teal-Insights/excel-grapher/commit/4285341187a07f017e75caa49b2417ac0ff8c150))

### Testing

- **export**: Clarify N=5000 backward-chain docstring
  ([#642](https://github.com/Teal-Insights/excel-grapher/pull/642),
  [`4285341`](https://github.com/Teal-Insights/excel-grapher/commit/4285341187a07f017e75caa49b2417ac0ff8c150))


## v12.5.1 (2026-09-04)

### Bug Fixes

- **export**: Absolute IF selector is not a year-0 scan seed
  ([#632](https://github.com/Teal-Insights/excel-grapher/pull/632),
  [`61f354c`](https://github.com/Teal-Insights/excel-grapher/commit/61f354ce88753b728d9a4cf04349d30f27520442))

- **export**: Coerce string measures in inverted-tree xl_div
  ([#632](https://github.com/Teal-Insights/excel-grapher/pull/632),
  [`61f354c`](https://github.com/Teal-Insights/excel-grapher/commit/61f354ce88753b728d9a4cf04349d30f27520442))

- **export**: Do not treat absolute selectors as year-0 scan seeds
  ([#632](https://github.com/Teal-Insights/excel-grapher/pull/632),
  [`61f354c`](https://github.com/Teal-Insights/excel-grapher/commit/61f354ce88753b728d9a4cf04349d30f27520442))

- **export**: Index taken windows in rung-3 inverted-tree helpers
  ([#641](https://github.com/Teal-Insights/excel-grapher/pull/641),
  [`abadaec`](https://github.com/Teal-Insights/excel-grapher/commit/abadaeca1e511d12a5d92f9bda16723c1fe5e3a2))

### Testing

- **export**: Fix orientation rewrite and rung-3 corpus gaps
  ([#630](https://github.com/Teal-Insights/excel-grapher/pull/630),
  [`a07cfb3`](https://github.com/Teal-Insights/excel-grapher/commit/a07cfb3e9f2b8012ea6a829c5d95d700fd24cf41))

- **export**: Inverted-tree design-property suite (#621)
  ([#630](https://github.com/Teal-Insights/excel-grapher/pull/630),
  [`a07cfb3`](https://github.com/Teal-Insights/excel-grapher/commit/a07cfb3e9f2b8012ea6a829c5d95d700fd24cf41))

- **export**: Pin inverted-tree design properties
  ([#630](https://github.com/Teal-Insights/excel-grapher/pull/630),
  [`a07cfb3`](https://github.com/Teal-Insights/excel-grapher/commit/a07cfb3e9f2b8012ea6a829c5d95d700fd24cf41))


## v12.5.0 (2026-09-03)

### Bug Fixes

- **export**: Allow inverted-tree other-series t and t-1 reads
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Apply exclude_rows in inverted-tree catalog
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Cache inverted-tree schedule coordinates
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Define inverted-tree xl_exp for EXP
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Derive inverted-tree identity maps from the key-point join
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Drive rung-3 backward chains in reverse to avoid recursion
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Emit lag-zipper series as a co-scan
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Emit live_measure for fused refs off the SCC union (#623)
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Fail closed on partially resolved inverted-tree keys
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Gather inverted-tree series with take, not trim
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Index taken windows in 1-cell inverted-tree helpers
  ([#629](https://github.com/Teal-Insights/excel-grapher/pull/629),
  [`063f1b1`](https://github.com/Teal-Insights/excel-grapher/commit/063f1b11205d1db86023aada01c536eff0aa8e2a))

- **export**: Inverted-tree emit nits for errors, SCC call, and else
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Join inverted-tree matrix schedules on the full key tuple
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Join inverted-tree schedule on key-point domain
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Keep IMF sentinels in float inverted-tree constants
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Make inverted-tree rung 3 the demand floor
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Partition catalog statements incrementally in linear time
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Schedule zipper SCCs as demand-driven instances
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Splice mixed-source inverted-tree series by access
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Stream only catalog label cells, stop at last needed row
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Take overlapping series windows at inverted-tree call sites
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Treat residual cycles per schedule column
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Type the fused-scan exec helper for ty
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

### Code Style

- **export**: Format shared-orchestrator unpack join
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

### Documentation

- **export**: Inverted-tree scheduling research memo
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

### Features

- **export**: Accept inverted-tree layout matrix as 1-D sequence
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Add opt-in inverted-tree codegen paradigm
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Add symbolic IndexSet algebra for inverted-tree slices
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Classify inverted-tree affine access maps
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Demote guarded residual may-cycles to rung 3
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Emit fusible zipper SCCs as a union-domain loop
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Emit take() with range and slice forms
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Fuse inverted-tree SCCs by residual-order region
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Generalize rung-1 scan to shift-k self-lags
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Inverted-tree measures are number or error code
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Make DependenceEdge the inverted-tree dep source of truth
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Partition inverted-tree series into statements
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Select reversed loop direction for negative-distance SCCs
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Share inverted-tree orchestrator bodies
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Symbolic IndexSet and take() range/slice forms
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

### Performance Improvements

- **export**: Walk inverted-tree ASTs once and fuse regions in O(E)
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

### Refactoring

- **export**: Inverted-tree layering cleanup (#619)
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))

- **export**: Move schedule index into catalog and drop column fallback
  ([#628](https://github.com/Teal-Insights/excel-grapher/pull/628),
  [`9d30182`](https://github.com/Teal-Insights/excel-grapher/commit/9d3018220085f390ce6f1627a843d3094e72dc24))


## v12.4.0 (2026-09-03)

### Bug Fixes

- **export**: Allow inverted-tree other-series t and t-1 reads
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Apply exclude_rows in inverted-tree catalog
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Cache inverted-tree schedule coordinates
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Define inverted-tree xl_exp for EXP
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Derive inverted-tree identity maps from the key-point join
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Drive rung-3 backward chains in reverse to avoid recursion
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Emit lag-zipper series as a co-scan
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Emit live_measure for fused refs off the SCC union (#623)
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Fail closed on partially resolved inverted-tree keys
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Gather inverted-tree series with take, not trim
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Inverted-tree emit nits for errors, SCC call, and else
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Join inverted-tree matrix schedules on the full key tuple
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Join inverted-tree schedule on key-point domain
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Keep IMF sentinels in float inverted-tree constants
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Make inverted-tree rung 3 the demand floor
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Partition catalog statements incrementally in linear time
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Schedule zipper SCCs as demand-driven instances
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Splice mixed-source inverted-tree series by access
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Stream only catalog label cells, stop at last needed row
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Take overlapping series windows at inverted-tree call sites
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Treat residual cycles per schedule column
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Type the fused-scan exec helper for ty
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

### Code Style

- **export**: Format shared-orchestrator unpack join
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

### Documentation

- **export**: Inverted-tree scheduling research memo
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

### Features

- **export**: Accept inverted-tree layout matrix as 1-D sequence
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Add opt-in inverted-tree codegen paradigm
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Add symbolic IndexSet algebra for inverted-tree slices
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Classify inverted-tree affine access maps
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Demote guarded residual may-cycles to rung 3
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Emit fusible zipper SCCs as a union-domain loop
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Emit take() with range and slice forms
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Fuse inverted-tree SCCs by residual-order region
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Generalize rung-1 scan to shift-k self-lags
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Inverted-tree codegen (opt-in prototype for #597)
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Inverted-tree measures are number or error code
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Make DependenceEdge the inverted-tree dep source of truth
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Partition inverted-tree series into statements
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Select reversed loop direction for negative-distance SCCs
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Share inverted-tree orchestrator bodies
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

- **export**: Symbolic IndexSet and take() range/slice forms
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))

### Performance Improvements

- **export**: Walk inverted-tree ASTs once and fuse regions in O(E)
  ([#598](https://github.com/Teal-Insights/excel-grapher/pull/598),
  [`50d9ee0`](https://github.com/Teal-Insights/excel-grapher/commit/50d9ee0bed4566444415e29af8b70443c56b0e4d))


## v12.3.1 (2026-09-01)

### Bug Fixes

- **core**: Accept FormulaStyle member-name strings (#584)
  ([#592](https://github.com/Teal-Insights/excel-grapher/pull/592),
  [`f620088`](https://github.com/Teal-Insights/excel-grapher/commit/f62008827288f6d08791a538e95b090729bb4629))


## v12.3.0 (2026-08-31)

### Features

- **series-bindings**: Merge complementary shards across sheets
  ([#591](https://github.com/Teal-Insights/excel-grapher/pull/591),
  [`e8b5f7f`](https://github.com/Teal-Insights/excel-grapher/commit/e8b5f7fd2a84db5a47cdc1e7aaf2ee7689827210))


## v12.2.0 (2026-08-31)

### Features

- **grapher**: Raise default max_range_cells to 50_000
  ([#589](https://github.com/Teal-Insights/excel-grapher/pull/589),
  [`057b6d4`](https://github.com/Teal-Insights/excel-grapher/commit/057b6d4ae206c7a6a7a106ed66780ccb150db7c4))


## v12.1.0 (2026-08-31)

### Features

- **exporter**: Record range watches for export invalidation
  ([#585](https://github.com/Teal-Insights/excel-grapher/pull/585),
  [`842acce`](https://github.com/Teal-Insights/excel-grapher/commit/842accececbb111ffda3021fc09cdfe6e0090d0e))


## v12.0.0 (2026-08-31)

### Bug Fixes

- **grapher**: Raise when expand_range exceeds max_cells
  ([#587](https://github.com/Teal-Insights/excel-grapher/pull/587),
  [`34858b1`](https://github.com/Teal-Insights/excel-grapher/commit/34858b149bcadcc22078a4081f3f5796f7e0f2c1))


## v11.5.0 (2026-08-31)

### Features

- **exporter**: Emit CONSTANTS as MappingProxyType
  ([#582](https://github.com/Teal-Insights/excel-grapher/pull/582),
  [`0a376dd`](https://github.com/Teal-Insights/excel-grapher/commit/0a376dd25e0becae728263e12e4bf69a775bc2eb))

### Testing

- **runtime**: Avoid ty invalid-assignment on frozen CONSTANTS
  ([#582](https://github.com/Teal-Insights/excel-grapher/pull/582),
  [`0a376dd`](https://github.com/Teal-Insights/excel-grapher/commit/0a376dd25e0becae728263e12e4bf69a775bc2eb))


## v11.4.0 (2026-08-31)

### Bug Fixes

- **scripts**: Type the leaf-store scan as LeafStore for ty
  ([`7f814c0`](https://github.com/Teal-Insights/excel-grapher/commit/7f814c0bd23faf06e516b1b73ff010434ce2c6d6))

### Documentation

- Note projection rewarm for write_workbook
  ([#578](https://github.com/Teal-Insights/excel-grapher/pull/578),
  [`7b58489`](https://github.com/Teal-Insights/excel-grapher/commit/7b58489cb2320fd11cd15a6df58f530b5859264a))

- Note rewarming shapes before write_workbook(projection)
  ([#578](https://github.com/Teal-Insights/excel-grapher/pull/578),
  [`7b58489`](https://github.com/Teal-Insights/excel-grapher/commit/7b58489cb2320fd11cd15a6df58f530b5859264a))

- Remove duplicate changelog entries for v11.0.0 and v11.3.0
  ([#578](https://github.com/Teal-Insights/excel-grapher/pull/578),
  [`7b58489`](https://github.com/Teal-Insights/excel-grapher/commit/7b58489cb2320fd11cd15a6df58f530b5859264a))

### Features

- **exporter**: Emit leaf values as a sparse coordinate store
  ([`b8b27ad`](https://github.com/Teal-Insights/excel-grapher/commit/b8b27ad095fa582577ce53cd6d77142d88acbdaf))


## v11.3.0 (2026-08-31)

### Documentation

- Distinguish move-then-write from project-then-write
  ([#575](https://github.com/Teal-Insights/excel-grapher/pull/575),
  [`ca38ace`](https://github.com/Teal-Insights/excel-grapher/commit/ca38acee481a115b32f1a88104ad067539b51aad))

### Features

- **grapher**: Emit Excel shared formulas from interned shapes
  ([#576](https://github.com/Teal-Insights/excel-grapher/pull/576),
  [`c72ec83`](https://github.com/Teal-Insights/excel-grapher/commit/c72ec8331dbc981a0e23431c782c24e276bffa29))

### Testing

- **grapher**: Round-trip write_workbook after move_node
  ([#575](https://github.com/Teal-Insights/excel-grapher/pull/575),
  [`ca38ace`](https://github.com/Teal-Insights/excel-grapher/commit/ca38acee481a115b32f1a88104ad067539b51aad))


## v11.2.0 (2026-08-31)

### Features

- **grapher**: Write defined-name table from graph maps
  ([#574](https://github.com/Teal-Insights/excel-grapher/pull/574),
  [`cde45de`](https://github.com/Teal-Insights/excel-grapher/commit/cde45dee1629979b11653a88e4ca195fea69a60f))


## v11.1.0 (2026-08-31)

### Features

- **grapher**: Persist array-formula provenance on write-back
  ([#573](https://github.com/Teal-Insights/excel-grapher/pull/573),
  [`02ef429`](https://github.com/Teal-Insights/excel-grapher/commit/02ef429f31c5e02cda6e418357893decf98dc3d4))

- **grapher**: Write GraphReadView to a new xlsx
  ([#572](https://github.com/Teal-Insights/excel-grapher/pull/572),
  [`f1ef1bb`](https://github.com/Teal-Insights/excel-grapher/commit/f1ef1bba2836632ff3bb4d0097b8c0c0c03acd40))

### Testing

- **grapher**: Bypass address guard in write_workbook missing-anchor case
  ([#573](https://github.com/Teal-Insights/excel-grapher/pull/573),
  [`02ef429`](https://github.com/Teal-Insights/excel-grapher/commit/02ef429f31c5e02cda6e418357893decf98dc3d4))


## v11.0.0 (2026-08-31)

### Features

- **grapher**: Preserve axis intent on remaining string→AST entry points
  ([#563](https://github.com/Teal-Insights/excel-grapher/pull/563),
  [`79a08c6`](https://github.com/Teal-Insights/excel-grapher/commit/79a08c6c7c2c99bc83c3348e6d7de3f227795266))

### Testing

- **grapher**: Construct formula nodes from Excel-style axis text
  ([#563](https://github.com/Teal-Insights/excel-grapher/pull/563),
  [`79a08c6`](https://github.com/Teal-Insights/excel-grapher/commit/79a08c6c7c2c99bc83c3348e6d7de3f227795266))


## v10.3.0 (2026-08-31)

### Bug Fixes

- **grapher**: Drop occupancy edges and merge guards on move_node
  ([#571](https://github.com/Teal-Insights/excel-grapher/pull/571),
  [`881a829`](https://github.com/Teal-Insights/excel-grapher/commit/881a829a7755d15cb9ecdd7a7fae6ccda7e3c5b6))

### Features

- **grapher**: Move_node rewrites relative refs on geometry change
  ([#571](https://github.com/Teal-Insights/excel-grapher/pull/571),
  [`881a829`](https://github.com/Teal-Insights/excel-grapher/commit/881a829a7755d15cb9ecdd7a7fae6ccda7e3c5b6))

- **grapher**: Rewrite relative refs when NodeKey geometry changes
  ([#571](https://github.com/Teal-Insights/excel-grapher/pull/571),
  [`881a829`](https://github.com/Teal-Insights/excel-grapher/commit/881a829a7755d15cb9ecdd7a7fae6ccda7e3c5b6))

### Testing

- **grapher**: Fix move_node formula-shape test name
  ([#571](https://github.com/Teal-Insights/excel-grapher/pull/571),
  [`881a829`](https://github.com/Teal-Insights/excel-grapher/commit/881a829a7755d15cb9ecdd7a7fae6ccda7e3c5b6))


## v10.2.0 (2026-08-31)

### Bug Fixes

- **grapher**: Skip identity compression for range and whole-col/row sites
  ([#570](https://github.com/Teal-Insights/excel-grapher/pull/570),
  [`501b265`](https://github.com/Teal-Insights/excel-grapher/commit/501b2654ed3df3aa7bebfe14dbb41dd91a0ce3c9))

### Code Style

- **core**: Apply ruff format to address-leaf rewrite helpers
  ([#570](https://github.com/Teal-Insights/excel-grapher/pull/570),
  [`501b265`](https://github.com/Teal-Insights/excel-grapher/commit/501b2654ed3df3aa7bebfe14dbb41dd91a0ce3c9))

### Documentation

- Formula-shape overlay is opt-in; caller must rewarm
  ([`16fec80`](https://github.com/Teal-Insights/excel-grapher/commit/16fec80e62ad289bca1569d0cf7c17255ad8c927))

### Features

- **core**: Retarget range and whole-col/row leaves in AST rewrite
  ([#570](https://github.com/Teal-Insights/excel-grapher/pull/570),
  [`501b265`](https://github.com/Teal-Insights/excel-grapher/commit/501b2654ed3df3aa7bebfe14dbb41dd91a0ce3c9))

- **core**: Retarget range endpoints; fail-closed identity compression
  ([#570](https://github.com/Teal-Insights/excel-grapher/pull/570),
  [`501b265`](https://github.com/Teal-Insights/excel-grapher/commit/501b2654ed3df3aa7bebfe14dbb41dd91a0ce3c9))

### Testing

- **evaluator**: Lock formula-shape init snapshot after rewarm
  ([`f24a11c`](https://github.com/Teal-Insights/excel-grapher/commit/f24a11c00a75ca8d03f98a5b9c2f531fe0318697))


## v10.1.0 (2026-08-30)

### Bug Fixes

- **evaluator**: Bind relative formula ASTs before string-cache seed
  ([`b859657`](https://github.com/Teal-Insights/excel-grapher/commit/b8596570a8283e85ff05b57538b9dde45d57e2d5))

### Features

- **grapher**: Retire regex normalizer as peer of AST render dialect
  ([#559](https://github.com/Teal-Insights/excel-grapher/pull/559),
  [`34583d1`](https://github.com/Teal-Insights/excel-grapher/commit/34583d104f03ea5c15a6fc52c8556ed08ada5b85))


## v10.0.0 (2026-08-30)

### Features

- **grapher**: Render_formula API and drop stored normalized_formula
  ([#553](https://github.com/Teal-Insights/excel-grapher/pull/553),
  [`8e684c9`](https://github.com/Teal-Insights/excel-grapher/commit/8e684c963e28353c5a6f4a46b0f9e0ec6094641e))

- **grapher**: Render_formula API and drop stored normalized_formula (#543)
  ([#553](https://github.com/Teal-Insights/excel-grapher/pull/553),
  [`8e684c9`](https://github.com/Teal-Insights/excel-grapher/commit/8e684c963e28353c5a6f4a46b0f9e0ec6094641e))

### Testing

- **grapher**: Cover JSON cache load of legacy normalized_formula
  ([#553](https://github.com/Teal-Insights/excel-grapher/pull/553),
  [`8e684c9`](https://github.com/Teal-Insights/excel-grapher/commit/8e684c963e28353c5a6f4a46b0f9e0ec6094641e))


## v9.1.0 (2026-08-30)

### Bug Fixes

- **core**: Retarget identity cell refs without dropping relative axes
  ([#552](https://github.com/Teal-Insights/excel-grapher/pull/552),
  [`ef56099`](https://github.com/Teal-Insights/excel-grapher/commit/ef56099f6af046e75ab3701e812a95ff47a02cc8))

- **grapher**: Derive compressed A1 text from rewritten AST
  ([#552](https://github.com/Teal-Insights/excel-grapher/pull/552),
  [`ef56099`](https://github.com/Teal-Insights/excel-grapher/commit/ef56099f6af046e75ab3701e812a95ff47a02cc8))

- **grapher**: Key type analysis by stored formula_ast
  ([#552](https://github.com/Teal-Insights/excel-grapher/pull/552),
  [`ef56099`](https://github.com/Teal-Insights/excel-grapher/commit/ef56099f6af046e75ab3701e812a95ff47a02cc8))

- **grapher**: Preserve raw formula and relative axes on node setters
  ([#552](https://github.com/Teal-Insights/excel-grapher/pull/552),
  [`ef56099`](https://github.com/Teal-Insights/excel-grapher/commit/ef56099f6af046e75ab3701e812a95ff47a02cc8))

### Features

- **grapher**: Migrate formula consumers onto formula_ast
  ([#552](https://github.com/Teal-Insights/excel-grapher/pull/552),
  [`ef56099`](https://github.com/Teal-Insights/excel-grapher/commit/ef56099f6af046e75ab3701e812a95ff47a02cc8))

### Testing

- **grapher**: Satisfy ty on stale-A1 codegen exec helpers
  ([#552](https://github.com/Teal-Insights/excel-grapher/pull/552),
  [`ef56099`](https://github.com/Teal-Insights/excel-grapher/commit/ef56099f6af046e75ab3701e812a95ff47a02cc8))


## v9.0.0 (2026-08-29)

### Features

- **core**: Intern formula ASTs by hashable tree identity
  ([`43f1248`](https://github.com/Teal-Insights/excel-grapher/commit/43f1248ec48cd27bfcfa9f227045dc5b353edaa7))


## v8.0.0 (2026-08-29)

### Bug Fixes

- **core**: Satisfy ty on axis-aware parse and whole-row deps
  ([`69a2707`](https://github.com/Teal-Insights/excel-grapher/commit/69a27079d5fc21ae66d582a362dc2f9dadf3c9bf))

### Features

- **core**: Preserve per-axis relative/absolute refs in formula AST
  ([#545](https://github.com/Teal-Insights/excel-grapher/pull/545),
  [`9f62116`](https://github.com/Teal-Insights/excel-grapher/commit/9f621166dbfaf21b7696da6c45f60db18e142c08))


## v7.0.0 (2026-08-29)

### Bug Fixes

- **exporter**: Import datetime in internals for reader kwargs
  ([`3012fc4`](https://github.com/Teal-Insights/excel-grapher/commit/3012fc435a3b0f0191db8c4ea54a11d51233a9ff))

- **grapher**: Leave formula_ast unset when extraction parse fails
  ([`42e6bab`](https://github.com/Teal-Insights/excel-grapher/commit/42e6bab55d51f66a6f39e6c04eb5e3e18312259d))

### Features

- **grapher**: Intern cached formula ASTs and fail-soft on rewrite parse
  ([`f2fdf34`](https://github.com/Teal-Insights/excel-grapher/commit/f2fdf341a1623ed5c3880fb3d332e910b24839f2))

- **grapher**: Store per-node formula AST at extraction
  ([`82cc9a2`](https://github.com/Teal-Insights/excel-grapher/commit/82cc9a2e8551807253361e48aaaccc11d9010f47))

### Refactoring

- **grapher**: Drop duplicate intern test and getattr formula_ast
  ([`0bb5c10`](https://github.com/Teal-Insights/excel-grapher/commit/0bb5c10648d64404cce686796a893a86fc12b822))

### Breaking Changes

- **grapher**: FormulaShapeTable.lookup and intern_formula_shapes key bindings by NodeKey rather
  than normalized formula text.


## v6.3.3 (2026-08-19)

### Bug Fixes

- **grapher**: Share argument-subgraph ref walks with provenance
  ([#540](https://github.com/Teal-Insights/excel-grapher/pull/540),
  [`3decc35`](https://github.com/Teal-Insights/excel-grapher/commit/3decc352ece2a1a98ffd941846fc19cbf80c81bd))


## v6.3.2 (2026-08-19)

### Bug Fixes

- **grapher**: Retain is_target nodes in identity-transit compression
  ([#538](https://github.com/Teal-Insights/excel-grapher/pull/538),
  [`1544590`](https://github.com/Teal-Insights/excel-grapher/commit/15445909e355c18181aff62e335f6d94f3931346))


## v6.3.1 (2026-08-19)

### Bug Fixes

- **exporter**: Skip shared helpers for OFFSET, INDEX, and 1x1 ranges
  ([#536](https://github.com/Teal-Insights/excel-grapher/pull/536),
  [`1e8b9c9`](https://github.com/Teal-Insights/excel-grapher/commit/1e8b9c9b48728a2749185a010e103043ccb8e35d))


## v6.3.0 (2026-08-19)

### Features

- Intern parameterized formula AST shapes for parse, eval, and codegen (#517)
  ([#534](https://github.com/Teal-Insights/excel-grapher/pull/534),
  [`c452449`](https://github.com/Teal-Insights/excel-grapher/commit/c452449da01e0fbadc4637844f3af65a24b30494))

- **evaluator**: Compile interned formula shapes
  ([#534](https://github.com/Teal-Insights/excel-grapher/pull/534),
  [`c452449`](https://github.com/Teal-Insights/excel-grapher/commit/c452449da01e0fbadc4637844f3af65a24b30494))

- **grapher**: Intern parameterized formula AST shapes
  ([#534](https://github.com/Teal-Insights/excel-grapher/pull/534),
  [`c452449`](https://github.com/Teal-Insights/excel-grapher/commit/c452449da01e0fbadc4637844f3af65a24b30494))

- **scripts**: Measure shape eval and codegen wins
  ([#534](https://github.com/Teal-Insights/excel-grapher/pull/534),
  [`c452449`](https://github.com/Teal-Insights/excel-grapher/commit/c452449da01e0fbadc4637844f3af65a24b30494))


## v6.2.0 (2026-08-19)

### Features

- **grapher**: Record INDEX targets in dependency provenance
  ([#532](https://github.com/Teal-Insights/excel-grapher/pull/532),
  [`c93ed9f`](https://github.com/Teal-Insights/excel-grapher/commit/c93ed9f337dce2bab1614e1f7d4f181cf0650209))


## v6.1.2 (2026-08-18)

### Bug Fixes

- **grapher**: Isolate argument-subgraph memo and cover OFFSET reuse
  ([#530](https://github.com/Teal-Insights/excel-grapher/pull/530),
  [`948cc56`](https://github.com/Teal-Insights/excel-grapher/commit/948cc56a96b3107f26a1472b9fc05295b699c004))

### Performance Improvements

- **grapher**: Reuse argument-env expansion across formula variants
  ([#530](https://github.com/Teal-Insights/excel-grapher/pull/530),
  [`948cc56`](https://github.com/Teal-Insights/excel-grapher/commit/948cc56a96b3107f26a1472b9fc05295b699c004))


## v6.1.1 (2026-08-17)

### Performance Improvements

- **grapher**: Cache _qualify_fragment defined-name regexes
  ([#529](https://github.com/Teal-Insights/excel-grapher/pull/529),
  [`8a2396f`](https://github.com/Teal-Insights/excel-grapher/commit/8a2396f729501eca2cb8455f1b34b7faed0f4897))


## v6.1.0 (2026-08-12)

### Bug Fixes

- **grapher**: Narrow RangeRef.element return after intern
  ([#522](https://github.com/Teal-Insights/excel-grapher/pull/522),
  [`29a62a6`](https://github.com/Teal-Insights/excel-grapher/commit/29a62a60ec92efa26382232e9286d480c509b0fc))

- **grapher**: Weak intern pool and cheap uncond adjacency check
  ([#522](https://github.com/Teal-Insights/excel-grapher/pull/522),
  [`29a62a6`](https://github.com/Teal-Insights/excel-grapher/commit/29a62a60ec92efa26382232e9286d480c509b0fc))

### Features

- **grapher**: Intern GuardExpr trees and add is_guarded
  ([#522](https://github.com/Teal-Insights/excel-grapher/pull/522),
  [`29a62a6`](https://github.com/Teal-Insights/excel-grapher/commit/29a62a60ec92efa26382232e9286d480c509b0fc))

- **grapher**: Intern GuardExpr trees and add is_guarded (#491)
  ([#522](https://github.com/Teal-Insights/excel-grapher/pull/522),
  [`29a62a6`](https://github.com/Teal-Insights/excel-grapher/commit/29a62a60ec92efa26382232e9286d480c509b0fc))


## v6.0.0 (2026-08-12)

### Bug Fixes

- **grapher**: Require CellKey when loading graph cache nodes
  ([#524](https://github.com/Teal-Insights/excel-grapher/pull/524),
  [`da8fbdb`](https://github.com/Teal-Insights/excel-grapher/commit/da8fbdbef5ca9879cbc599750e4b50fc9ab87796))

### Refactoring

- Remove multi-member occupancy from DependencyGraph
  ([#524](https://github.com/Teal-Insights/excel-grapher/pull/524),
  [`da8fbdb`](https://github.com/Teal-Insights/excel-grapher/commit/da8fbdbef5ca9879cbc599750e4b50fc9ab87796))

### Testing

- Relax unpickle peak/current bound after occupancy removal
  ([#524](https://github.com/Teal-Insights/excel-grapher/pull/524),
  [`da8fbdb`](https://github.com/Teal-Insights/excel-grapher/commit/da8fbdbef5ca9879cbc599750e4b50fc9ab87796))


## v5.2.0 (2026-08-12)

### Bug Fixes

- **core**: Avoid grapher import in formula_shape summary
  ([#518](https://github.com/Teal-Insights/excel-grapher/pull/518),
  [`884bb28`](https://github.com/Teal-Insights/excel-grapher/commit/884bb2819631d31f16ed9c21479af4d5317246e4))

- **core**: Correct mean_instances_per_shape and share summarize helper
  ([#518](https://github.com/Teal-Insights/excel-grapher/pull/518),
  [`884bb28`](https://github.com/Teal-Insights/excel-grapher/commit/884bb2819631d31f16ed9c21479af4d5317246e4))

- **grapher**: Document keep_formula_cache load path
  ([#519](https://github.com/Teal-Insights/excel-grapher/pull/519),
  [`fdaa645`](https://github.com/Teal-Insights/excel-grapher/commit/fdaa6452a2dc25303231916d904509a2802c8cfd))

### Features

- **core**: Fingerprint parameterized formula AST shapes
  ([#518](https://github.com/Teal-Insights/excel-grapher/pull/518),
  [`884bb28`](https://github.com/Teal-Insights/excel-grapher/commit/884bb2819631d31f16ed9c21479af4d5317246e4))

- **core**: Validate parameterized formula AST shape interning (#517)
  ([#518](https://github.com/Teal-Insights/excel-grapher/pull/518),
  [`884bb28`](https://github.com/Teal-Insights/excel-grapher/commit/884bb2819631d31f16ed9c21479af4d5317246e4))

### Performance Improvements

- **grapher**: Load formulas and caches in one fastpyxl pass
  ([#519](https://github.com/Teal-Insights/excel-grapher/pull/519),
  [`fdaa645`](https://github.com/Teal-Insights/excel-grapher/commit/fdaa6452a2dc25303231916d904509a2802c8cfd))


## v5.1.6 (2026-08-11)

### Bug Fixes

- **grapher**: Exclude ROW/COLUMN address-only refs from dependency edges
  ([#516](https://github.com/Teal-Insights/excel-grapher/pull/516),
  [`144afc3`](https://github.com/Teal-Insights/excel-grapher/commit/144afc37e260a29b716f8a06679e14d869c4e41d))

### Code Style

- Fix import formatting after ROW/COLUMN dep exclusion
  ([#516](https://github.com/Teal-Insights/excel-grapher/pull/516),
  [`144afc3`](https://github.com/Teal-Insights/excel-grapher/commit/144afc37e260a29b716f8a06679e14d869c4e41d))


## v5.1.5 (2026-08-09)

### Bug Fixes

- **grapher**: Cut DependencyGraph unpickle peak memory
  ([#514](https://github.com/Teal-Insights/excel-grapher/pull/514),
  [`95f865a`](https://github.com/Teal-Insights/excel-grapher/commit/95f865a57873e5bef8a2a9fe1e3721cbc3a8b737))

- **grapher**: Cut DependencyGraph unpickle peak memory (#513)
  ([#514](https://github.com/Teal-Insights/excel-grapher/pull/514),
  [`95f865a`](https://github.com/Teal-Insights/excel-grapher/commit/95f865a57873e5bef8a2a9fe1e3721cbc3a8b737))

### Testing

- **grapher**: Avoid monkeypatching __reduce_ex__ in legacy load test
  ([#514](https://github.com/Teal-Insights/excel-grapher/pull/514),
  [`95f865a`](https://github.com/Teal-Insights/excel-grapher/commit/95f865a57873e5bef8a2a9fe1e3721cbc3a8b737))


## v5.1.4 (2026-08-08)

### Bug Fixes

- **series-bindings**: Allow empty shards and union concept schemes
  ([#512](https://github.com/Teal-Insights/excel-grapher/pull/512),
  [`cf50a1d`](https://github.com/Teal-Insights/excel-grapher/commit/cf50a1d160261452f0f821e1e5e07e6740460cb9))


## v5.1.3 (2026-08-08)

### Bug Fixes

- **core**: INDEX row/col 0 returns whole axis
  ([#509](https://github.com/Teal-Insights/excel-grapher/pull/509),
  [`1f16849`](https://github.com/Teal-Insights/excel-grapher/commit/1f16849fdc8a1f1b317f42671648c67a9e90edf5))

- **core**: INDEX(array, 0) returns whole column/row (#502)
  ([#509](https://github.com/Teal-Insights/excel-grapher/pull/509),
  [`1f16849`](https://github.com/Teal-Insights/excel-grapher/commit/1f16849fdc8a1f1b317f42671648c67a9e90edf5))

- **evaluator**: Satisfy ty on value-mode INDEX args
  ([#509](https://github.com/Teal-Insights/excel-grapher/pull/509),
  [`1f16849`](https://github.com/Teal-Insights/excel-grapher/commit/1f16849fdc8a1f1b317f42671648c67a9e90edf5))

### Code Style

- **evaluator**: Inline INDEX reference predicate
  ([#509](https://github.com/Teal-Insights/excel-grapher/pull/509),
  [`1f16849`](https://github.com/Teal-Insights/excel-grapher/commit/1f16849fdc8a1f1b317f42671648c67a9e90edf5))


## v5.1.2 (2026-08-08)

### Bug Fixes

- **core**: Align INDEX zero selectors and computed-array path (#503)
  ([#510](https://github.com/Teal-Insights/excel-grapher/pull/510),
  [`7ef28f1`](https://github.com/Teal-Insights/excel-grapher/commit/7ef28f1c2e1802b94d407fffa39d4d42bc7b21ff))

- **core**: LOOKUP skips lookup-vector errors (#504)
  ([#508](https://github.com/Teal-Insights/excel-grapher/pull/508),
  [`c3e4a4f`](https://github.com/Teal-Insights/excel-grapher/commit/c3e4a4f709a0cbb063fbc2fa714f5ab7e6e3a52f))

- **core**: LOOKUP skips lookup-vector errors; array arithmetic preserves them
  ([#508](https://github.com/Teal-Insights/excel-grapher/pull/508),
  [`c3e4a4f`](https://github.com/Teal-Insights/excel-grapher/commit/c3e4a4f709a0cbb063fbc2fa714f5ab7e6e3a52f))

### Testing

- **evaluator**: Expect array arithmetic to preserve embedded errors
  ([#508](https://github.com/Teal-Insights/excel-grapher/pull/508),
  [`c3e4a4f`](https://github.com/Teal-Insights/excel-grapher/commit/c3e4a4f709a0cbb063fbc2fa714f5ab7e6e3a52f))


## v5.1.1 (2026-08-08)

### Bug Fixes

- **grapher**: Infer MATCH extent for INDEX((range<>0),0)
  ([#507](https://github.com/Teal-Insights/excel-grapher/pull/507),
  [`d18e838`](https://github.com/Teal-Insights/excel-grapher/commit/d18e8389cd7956f9824261dc08aa6830db24d1a3))

- **grapher**: MATCH extent for INDEX((range<>0),0) first-nonzero pattern (#506)
  ([#507](https://github.com/Teal-Insights/excel-grapher/pull/507),
  [`d18e838`](https://github.com/Teal-Insights/excel-grapher/commit/d18e8389cd7956f9824261dc08aa6830db24d1a3))

- **tests**: Use constant Literal forms in #506 MCVE
  ([#507](https://github.com/Teal-Insights/excel-grapher/pull/507),
  [`d18e838`](https://github.com/Teal-Insights/excel-grapher/commit/d18e8389cd7956f9824261dc08aa6830db24d1a3))


## v5.1.0 (2026-08-07)

### Features

- **grapher**: Element-aware guards for array-context IF (#483)
  ([#495](https://github.com/Teal-Insights/excel-grapher/pull/495),
  [`7b0eea6`](https://github.com/Teal-Insights/excel-grapher/commit/7b0eea644321f6446d91e1157c39fcd9770b66b8))

### Performance Improvements

- **core**: Hand ndarray operands straight to the array operator paths
  ([#505](https://github.com/Teal-Insights/excel-grapher/pull/505),
  [`6f689eb`](https://github.com/Teal-Insights/excel-grapher/commit/6f689eb7cecfe87a0f3c947a0dfd5e21887b5eca))


## v5.0.0 (2026-08-07)

### Features

- **grapher**: Drop direct_sites_formula, make raw formula storage opt-in
  ([#500](https://github.com/Teal-Insights/excel-grapher/pull/500),
  [`8a03de3`](https://github.com/Teal-Insights/excel-grapher/commit/8a03de31e4343ee1687c8439ec138c6c925b2bd4))

- **scripts**: Add a repeatable graph memory measurement harness (#490)
  ([#501](https://github.com/Teal-Insights/excel-grapher/pull/501),
  [`35ebe7a`](https://github.com/Teal-Insights/excel-grapher/commit/35ebe7a71a259b93c80477e34cdf999cd675b733))

### Performance Improvements

- **grapher**: Share one empty metadata mapping across nodes (fixes #493)
  ([#499](https://github.com/Teal-Insights/excel-grapher/pull/499),
  [`27287d0`](https://github.com/Teal-Insights/excel-grapher/commit/27287d0f6cd88cbb877e05dbe73ec6a27bd74a1b))

### Breaking Changes

- **grapher**: `EdgeProvenance.direct_sites_formula` is removed, and `FormulaRewrite` no longer
  carries `before_formula` / `after_formula` -- the compression audit trail reports normalized
  formulas only. `Node.formula` is now `None` unless the graph is built with
  `create_dependency_graph(..., store_raw_formula=True)`, which TACO range compression requires.
  Graph caches written by schema 3 are rejected and rebuilt.


## v4.1.2 (2026-08-07)

### Bug Fixes

- **grapher**: Resolve INDEX empty-arg vectors for MATCH (fixes #497)
  ([#498](https://github.com/Teal-Insights/excel-grapher/pull/498),
  [`e892363`](https://github.com/Teal-Insights/excel-grapher/commit/e8923639ffd9c861372c96009474169eac9c6aed))

### Documentation

- **tests**: Drop stale xfail note from extraction_basics docstring
  ([#494](https://github.com/Teal-Insights/excel-grapher/pull/494),
  [`9073405`](https://github.com/Teal-Insights/excel-grapher/commit/9073405189a04d0a8f80b95fabe71116c65a16ec))

### Refactoring

- **grapher**: Share collapse/densify skeleton across numeric domains
  ([#489](https://github.com/Teal-Insights/excel-grapher/pull/489),
  [`b016196`](https://github.com/Teal-Insights/excel-grapher/commit/b016196b185909b27c0ab8a887bd8f8cfd03cd1a))

### Testing

- Make xfail markers strict by default
  ([#494](https://github.com/Teal-Insights/excel-grapher/pull/494),
  [`9073405`](https://github.com/Teal-Insights/excel-grapher/commit/9073405189a04d0a8f80b95fabe71116c65a16ec))


## v4.1.1 (2026-08-07)

### Bug Fixes

- **grapher**: Avoid ZeroDivisionError in _div_numeric_domains
  ([#488](https://github.com/Teal-Insights/excel-grapher/pull/488),
  [`194ab3d`](https://github.com/Teal-Insights/excel-grapher/commit/194ab3d3eade40170af88cf8011372dd16db3d0f))

- **grapher**: Isolate memoized candidate static-ref sets
  ([#485](https://github.com/Teal-Insights/excel-grapher/pull/485),
  [`3f68255`](https://github.com/Teal-Insights/excel-grapher/commit/3f6825525be6e9d29668df935db5f7d9b2d6e27f))

### Performance Improvements

- **grapher**: Memoize candidate static-ref walks (fixes #484)
  ([#485](https://github.com/Teal-Insights/excel-grapher/pull/485),
  [`3f68255`](https://github.com/Teal-Insights/excel-grapher/commit/3f6825525be6e9d29668df935db5f7d9b2d6e27f))


## v4.1.0 (2026-08-07)

### Bug Fixes

- **grapher**: Allow optimal inline of bodies with guarded outs
  ([#481](https://github.com/Teal-Insights/excel-grapher/pull/481),
  [`40361bb`](https://github.com/Teal-Insights/excel-grapher/commit/40361bb9667e99e74e392f1e7a8579e005f3f42d))

### Features

- **grapher**: Extract guards from conditionals embedded in expressions
  ([#481](https://github.com/Teal-Insights/excel-grapher/pull/481),
  [`40361bb`](https://github.com/Teal-Insights/excel-grapher/commit/40361bb9667e99e74e392f1e7a8579e005f3f42d))

### Refactoring

- **viz**: Share SCC condensation ranking between grapher and exporter
  ([#482](https://github.com/Teal-Insights/excel-grapher/pull/482),
  [`75cc154`](https://github.com/Teal-Insights/excel-grapher/commit/75cc1544489f689eeab484d67b0a41d01557fe7e))


## v4.0.2 (2026-08-07)

### Bug Fixes

- **grapher**: Use dict LRU so AddressKey and str share cache entries
  ([#479](https://github.com/Teal-Insights/excel-grapher/pull/479),
  [`12f2ff4`](https://github.com/Teal-Insights/excel-grapher/commit/12f2ff46f155a7d850e1e079372d86649cfe26f5))

### Code Style

- Format edge-provenance changes and silence ty on rejection test
  ([#480](https://github.com/Teal-Insights/excel-grapher/pull/480),
  [`6145a05`](https://github.com/Teal-Insights/excel-grapher/commit/6145a05122844c7e8f76ad023a7b20654ae4d267))

- Reformat after rebase onto IntFlag main
  ([#480](https://github.com/Teal-Insights/excel-grapher/pull/480),
  [`6145a05`](https://github.com/Teal-Insights/excel-grapher/commit/6145a05122844c7e8f76ad023a7b20654ae4d267))

### Performance Improvements

- **grapher**: Flatten _edge_extra into typed _edge_provenance
  ([#480](https://github.com/Teal-Insights/excel-grapher/pull/480),
  [`6145a05`](https://github.com/Teal-Insights/excel-grapher/commit/6145a05122844c7e8f76ad023a7b20654ae4d267))

- **grapher**: Flatten _edge_extra into typed _edge_provenance (#474)
  ([#480](https://github.com/Teal-Insights/excel-grapher/pull/480),
  [`6145a05`](https://github.com/Teal-Insights/excel-grapher/commit/6145a05122844c7e8f76ad023a7b20654ae4d267))

- **grapher**: Slots=True on Node with address-keyed derived-field LRU (#476)
  ([#479](https://github.com/Teal-Insights/excel-grapher/pull/479),
  [`12f2ff4`](https://github.com/Teal-Insights/excel-grapher/commit/12f2ff46f155a7d850e1e079372d86649cfe26f5))

- **grapher**: Use slots=True on Node with address-keyed LRU
  ([#479](https://github.com/Teal-Insights/excel-grapher/pull/479),
  [`12f2ff4`](https://github.com/Teal-Insights/excel-grapher/commit/12f2ff46f155a7d850e1e079372d86649cfe26f5))

### Testing

- **grapher**: Avoid ruff B010 in Node slots attribute check
  ([#479](https://github.com/Teal-Insights/excel-grapher/pull/479),
  [`12f2ff4`](https://github.com/Teal-Insights/excel-grapher/commit/12f2ff46f155a7d850e1e079372d86649cfe26f5))


## v4.0.1 (2026-08-07)

### Performance Improvements

- **core**: Slot CellKey, RangeKey, and UnionKey
  ([#478](https://github.com/Teal-Insights/excel-grapher/pull/478),
  [`47e073f`](https://github.com/Teal-Insights/excel-grapher/commit/47e073f1fbb6986dd7e11a1a9f862de3fa3912b1))


## v4.0.0 (2026-08-07)

### Features

- Store DependencyCause as IntFlag bitmask
  ([#477](https://github.com/Teal-Insights/excel-grapher/pull/477),
  [`9672528`](https://github.com/Teal-Insights/excel-grapher/commit/96725282e3c75b3996c946fa877bce9bfeb78567))


## v3.21.2 (2026-08-07)

### Performance Improvements

- **dynamic-refs**: Serve cached refs in bulk during env expansion (#465)
  ([#471](https://github.com/Teal-Insights/excel-grapher/pull/471),
  [`50fb962`](https://github.com/Teal-Insights/excel-grapher/commit/50fb962a8c5f91cebd630a2c7e9b3796d9c59c1b))


## v3.21.1 (2026-08-07)

### Bug Fixes

- **dynamic-refs**: Gate consumed-leaf bookkeeping on persistent cache (#463)
  ([#464](https://github.com/Teal-Insights/excel-grapher/pull/464),
  [`fa5722c`](https://github.com/Teal-Insights/excel-grapher/commit/fa5722c944dcbf282da15be2ba3f03eb77f4e43d))

- **grapher**: Conjoin nested conditional guards into AND edge guards (#115)
  ([#470](https://github.com/Teal-Insights/excel-grapher/pull/470),
  [`e6e7607`](https://github.com/Teal-Insights/excel-grapher/commit/e6e760769f6843b6d224e8edc05d403e94f4bbc5))

### Chores

- Clean up stale LIC DSF example files
  ([#468](https://github.com/Teal-Insights/excel-grapher/pull/468),
  [`0937bd8`](https://github.com/Teal-Insights/excel-grapher/commit/0937bd8df8b04782b5b6fe0a400b826802953283))

- **deps**: Upgrade ruff to 0.16 and format Markdown code blocks
  ([#466](https://github.com/Teal-Insights/excel-grapher/pull/466),
  [`ce029f3`](https://github.com/Teal-Insights/excel-grapher/commit/ce029f3cb37ecaffff3605d1f04d496557bb1563))


## v3.21.0 (2026-07-27)

### Features

- **exporter**: Omit compute_all when output bindings cover targets
  ([#461](https://github.com/Teal-Insights/excel-grapher/pull/461),
  [`3b78ee8`](https://github.com/Teal-Insights/excel-grapher/commit/3b78ee83f11b7cce3645f3d38125d4c1efe5bc82))

- **series-bindings**: Enforce input.domain on generated setters
  ([#462](https://github.com/Teal-Insights/excel-grapher/pull/462),
  [`c7c6d0a`](https://github.com/Teal-Insights/excel-grapher/commit/c7c6d0ac1e978015a2d53a7dc31a4c1498b11de9))

- **series-bindings**: Signal when read_*_range is omitted (#459)
  ([#460](https://github.com/Teal-Insights/excel-grapher/pull/460),
  [`8939626`](https://github.com/Teal-Insights/excel-grapher/commit/8939626bcc3057635a18fd71c230de90aae810d4))

- **series-bindings**: Warn when read_*_range omitted for non-contiguous selection
  ([#460](https://github.com/Teal-Insights/excel-grapher/pull/460),
  [`8939626`](https://github.com/Teal-Insights/excel-grapher/commit/8939626bcc3057635a18fd71c230de90aae810d4))

### Testing

- **series-bindings**: Expect omitted range warning for grouped matrix
  ([#460](https://github.com/Teal-Insights/excel-grapher/pull/460),
  [`8939626`](https://github.com/Teal-Insights/excel-grapher/commit/8939626bcc3057635a18fd71c230de90aae810d4))


## v3.20.2 (2026-07-27)

### Bug Fixes

- **series-bindings**: Honour exclude_rows/columns in read_*_range
  ([#456](https://github.com/Teal-Insights/excel-grapher/pull/456),
  [`98e3e09`](https://github.com/Teal-Insights/excel-grapher/commit/98e3e0904b9cbb3bd0d9a6ab86549377521d8406))

- **series-bindings**: Honour exclude_rows/columns in read_*_range (#453)
  ([#456](https://github.com/Teal-Insights/excel-grapher/pull/456),
  [`98e3e09`](https://github.com/Teal-Insights/excel-grapher/commit/98e3e0904b9cbb3bd0d9a6ab86549377521d8406))

### Code Style

- **series-bindings**: Format exclude-aware range reader tests
  ([#456](https://github.com/Teal-Insights/excel-grapher/pull/456),
  [`98e3e09`](https://github.com/Teal-Insights/excel-grapher/commit/98e3e0904b9cbb3bd0d9a6ab86549377521d8406))


## v3.20.1 (2026-07-27)

### Bug Fixes

- **exporter**: Re-export public read_* helpers from generated api.py (#454)
  ([#455](https://github.com/Teal-Insights/excel-grapher/pull/455),
  [`7a1af13`](https://github.com/Teal-Insights/excel-grapher/commit/7a1af13cb38dca375925194bd105291e20ed1788))

- **exporter**: Re-export read_* helpers from generated api.py
  ([#455](https://github.com/Teal-Insights/excel-grapher/pull/455),
  [`7a1af13`](https://github.com/Teal-Insights/excel-grapher/commit/7a1af13cb38dca375925194bd105291e20ed1788))

### Code Style

- **exporter**: Format api readers import wrapping
  ([#455](https://github.com/Teal-Insights/excel-grapher/pull/455),
  [`7a1af13`](https://github.com/Teal-Insights/excel-grapher/commit/7a1af13cb38dca375925194bd105291e20ed1788))


## v3.20.0 (2026-07-22)

### Features

- **series-bindings**: Add series-level exclude_columns
  ([#450](https://github.com/Teal-Insights/excel-grapher/pull/450),
  [`b495238`](https://github.com/Teal-Insights/excel-grapher/commit/b495238b1a1c657c8e62f266588320a3991d0c8e))


## v3.19.1 (2026-07-22)

### Bug Fixes

- **exporter**: Keep public cells out of OptimalCompression
  ([#449](https://github.com/Teal-Insights/excel-grapher/pull/449),
  [`09738ec`](https://github.com/Teal-Insights/excel-grapher/commit/09738ece9ef8ffa203a74f9d7e2dd4be425ad177))

- **exporter**: Keep public/series-bound cells out of OptimalCompression
  ([#449](https://github.com/Teal-Insights/excel-grapher/pull/449),
  [`09738ec`](https://github.com/Teal-Insights/excel-grapher/commit/09738ece9ef8ffa203a74f9d7e2dd4be425ad177))

### Documentation

- Clarify OptimalCompression preserve contract
  ([#449](https://github.com/Teal-Insights/excel-grapher/pull/449),
  [`09738ec`](https://github.com/Teal-Insights/excel-grapher/commit/09738ece9ef8ffa203a74f9d7e2dd4be425ad177))


## v3.19.0 (2026-07-21)

### Features

- **series-bindings**: Add constant direction for reader-only graph leaves
  ([#442](https://github.com/Teal-Insights/excel-grapher/pull/442),
  [`f38fc10`](https://github.com/Teal-Insights/excel-grapher/commit/f38fc104bc78dbdbdacd102fdee43e843362b1ff))


## v3.18.0 (2026-07-20)

### Code Style

- Format test_versions schema version set
  ([#441](https://github.com/Teal-Insights/excel-grapher/pull/441),
  [`7780a20`](https://github.com/Teal-Insights/excel-grapher/commit/7780a20b78a6946c2b1fa234328fb3065c415287))

### Features

- **series-bindings**: Call compute helpers by dims; move output leaves
  ([#441](https://github.com/Teal-Insights/excel-grapher/pull/441),
  [`7780a20`](https://github.com/Teal-Insights/excel-grapher/commit/7780a20b78a6946c2b1fa234328fb3065c415287))

- **series-bindings**: Call compute helpers by dims; move output leaves (#435)
  ([#441](https://github.com/Teal-Insights/excel-grapher/pull/441),
  [`7780a20`](https://github.com/Teal-Insights/excel-grapher/commit/7780a20b78a6946c2b1fa234328fb3065c415287))


## v3.17.1 (2026-07-20)

### Bug Fixes

- **series-bindings**: Align reader Google/Numpy docstrings with signatures
  ([#440](https://github.com/Teal-Insights/excel-grapher/pull/440),
  [`768cda6`](https://github.com/Teal-Insights/excel-grapher/commit/768cda6920cc87361f0e8343ada9b3303def6774))


## v3.17.0 (2026-07-20)

### Features

- **series-bindings**: Soft-capture XlErrorException in compute_* measures
  ([#438](https://github.com/Teal-Insights/excel-grapher/pull/438),
  [`7e713e2`](https://github.com/Teal-Insights/excel-grapher/commit/7e713e2a62914d9cac148784b6deaaf2799f5b09))

### Testing

- Lock Excel trailing-space compare semantics (#434)
  ([#437](https://github.com/Teal-Insights/excel-grapher/pull/437),
  [`5a769ca`](https://github.com/Teal-Insights/excel-grapher/commit/5a769ca1f137bcd8fbc3ae642c4716ecf0c6fb48))


## v3.16.0 (2026-07-19)

### Bug Fixes

- **runtime**: Emit HelperCacheKey with EvalContextBase
  ([#430](https://github.com/Teal-Insights/excel-grapher/pull/430),
  [`a9746f7`](https://github.com/Teal-Insights/excel-grapher/commit/a9746f71b939eb905146acb5559225c86f5ca833))

### Features

- **runtime**: Memoize parameterized helpers via xl_helper
  ([#430](https://github.com/Teal-Insights/excel-grapher/pull/430),
  [`a9746f7`](https://github.com/Teal-Insights/excel-grapher/commit/a9746f71b939eb905146acb5559225c86f5ca833))

- **runtime**: Memoize parameterized helpers via xl_helper / xl_memoize
  ([#430](https://github.com/Teal-Insights/excel-grapher/pull/430),
  [`a9746f7`](https://github.com/Teal-Insights/excel-grapher/commit/a9746f71b939eb905146acb5559225c86f5ca833))


## v3.15.3 (2026-07-19)

### Bug Fixes

- **evaluator**: Lower empty IF branches to 0 instead of None
  ([#433](https://github.com/Teal-Insights/excel-grapher/pull/433),
  [`94d0fff`](https://github.com/Teal-Insights/excel-grapher/commit/94d0fff720b60e61a6f533e99c00b7c192e13a97))


## v3.15.2 (2026-07-18)

### Bug Fixes

- **ci**: Avoid orphan release tags when main push races
  ([#429](https://github.com/Teal-Insights/excel-grapher/pull/429),
  [`34b4d0b`](https://github.com/Teal-Insights/excel-grapher/commit/34b4d0b9f994ae2c92d040bc25e46cbc7111dee5))

- **coercions**: Reject empty text in numeric coercion
  ([#426](https://github.com/Teal-Insights/excel-grapher/pull/426),
  [`e009de4`](https://github.com/Teal-Insights/excel-grapher/commit/e009de42c2c5f621eb36b7f0386d9113177ef899))

- **coercions**: Reject empty text in numeric coercion (#420)
  ([#426](https://github.com/Teal-Insights/excel-grapher/pull/426),
  [`e009de4`](https://github.com/Teal-Insights/excel-grapher/commit/e009de42c2c5f621eb36b7f0386d9113177ef899))

- **evaluator**: Ignore blanks/text/bools in range aggregates
  ([#425](https://github.com/Teal-Insights/excel-grapher/pull/425),
  [`199bd60`](https://github.com/Teal-Insights/excel-grapher/commit/199bd608dfb804edf1a944f3a404bb980bee967f))

- **evaluator**: Ignore blanks/text/bools in range aggregates (#419)
  ([#425](https://github.com/Teal-Insights/excel-grapher/pull/425),
  [`199bd60`](https://github.com/Teal-Insights/excel-grapher/commit/199bd608dfb804edf1a944f3a404bb980bee967f))

- **evaluator**: Scalarize 1x1 binary operands (INDEX gates)
  ([#424](https://github.com/Teal-Insights/excel-grapher/pull/424),
  [`83d1cb2`](https://github.com/Teal-Insights/excel-grapher/commit/83d1cb22b3bb70aaf6a7fb29b5b1c771df08a3ba))

- **evaluator**: Scalarize 1x1 ranges in binary operands
  ([#424](https://github.com/Teal-Insights/excel-grapher/pull/424),
  [`83d1cb2`](https://github.com/Teal-Insights/excel-grapher/commit/83d1cb22b3bb70aaf6a7fb29b5b1c771df08a3ba))

- **evaluator**: Stop propagating errors through ISNUMBER/ISTEXT
  ([#423](https://github.com/Teal-Insights/excel-grapher/pull/423),
  [`d5ce6c4`](https://github.com/Teal-Insights/excel-grapher/commit/d5ce6c4819f7f61145db2f24483c4df77f8c6ef6))

- **exporter**: Emit 1x1 ranges as scalar cell reads
  ([#424](https://github.com/Teal-Insights/excel-grapher/pull/424),
  [`83d1cb2`](https://github.com/Teal-Insights/excel-grapher/commit/83d1cb22b3bb70aaf6a7fb29b5b1c771df08a3ba))

- **math**: Skip non-numeric text in aggregates
  ([#426](https://github.com/Teal-Insights/excel-grapher/pull/426),
  [`e009de4`](https://github.com/Teal-Insights/excel-grapher/commit/e009de42c2c5f621eb36b7f0386d9113177ef899))

- **series-bindings**: Emit full-arity positional docstring examples
  ([#427](https://github.com/Teal-Insights/excel-grapher/pull/427),
  [`ef8fdc7`](https://github.com/Teal-Insights/excel-grapher/commit/ef8fdc722d4d2088c6845507df467452eed89b01))

### Code Style

- Keep coercion docstring one-line for export baseline
  ([#426](https://github.com/Teal-Insights/excel-grapher/pull/426),
  [`e009de4`](https://github.com/Teal-Insights/excel-grapher/commit/e009de42c2c5f621eb36b7f0386d9113177ef899))

- **tests**: Clarify range-aggregate MCVE helper docstring
  ([#425](https://github.com/Teal-Insights/excel-grapher/pull/425),
  [`199bd60`](https://github.com/Teal-Insights/excel-grapher/commit/199bd608dfb804edf1a944f3a404bb980bee967f))

- **tests**: Drop escaped quotes in #421 docstrings
  ([#424](https://github.com/Teal-Insights/excel-grapher/pull/424),
  [`83d1cb2`](https://github.com/Teal-Insights/excel-grapher/commit/83d1cb22b3bb70aaf6a7fb29b5b1c771df08a3ba))

- **tests**: Ruff-format golden parity SUM comment line
  ([#425](https://github.com/Teal-Insights/excel-grapher/pull/425),
  [`199bd60`](https://github.com/Teal-Insights/excel-grapher/commit/199bd608dfb804edf1a944f3a404bb980bee967f))

### Testing

- **exporter**: Align golden SUM range expectation with Excel
  ([#425](https://github.com/Teal-Insights/excel-grapher/pull/425),
  [`199bd60`](https://github.com/Teal-Insights/excel-grapher/commit/199bd608dfb804edf1a944f3a404bb980bee967f))


## v3.15.1 (2026-07-16)

### Bug Fixes

- **series-bindings**: Share workbook reader across validate/resolve
  ([#417](https://github.com/Teal-Insights/excel-grapher/pull/417),
  [`6ea8062`](https://github.com/Teal-Insights/excel-grapher/commit/6ea806238e788425b21062c36692ad6490c8a0ca))

- **series-bindings**: Share workbook reader across validate/resolve (#416)
  ([#417](https://github.com/Teal-Insights/excel-grapher/pull/417),
  [`6ea8062`](https://github.com/Teal-Insights/excel-grapher/commit/6ea806238e788425b21062c36692ad6490c8a0ca))

### Testing

- **series-bindings**: Include schema_version in load-count fixtures
  ([#417](https://github.com/Teal-Insights/excel-grapher/pull/417),
  [`6ea8062`](https://github.com/Teal-Insights/excel-grapher/commit/6ea806238e788425b21062c36692ad6490c8a0ca))


## v3.15.0 (2026-07-16)

### Bug Fixes

- **series-bindings**: Tighten reader export parity after review
  ([#413](https://github.com/Teal-Insights/excel-grapher/pull/413),
  [`a997795`](https://github.com/Teal-Insights/excel-grapher/commit/a997795b63aaf1c4301b821ecb5b665a2998a7bd))

### Code Style

- Ruff-format series bindings readers module test
  ([#413](https://github.com/Teal-Insights/excel-grapher/pull/413),
  [`a997795`](https://github.com/Teal-Insights/excel-grapher/commit/a997795b63aaf1c4301b821ecb5b665a2998a7bd))

### Features

- **series-bindings**: Migrate formula bodies onto read_* via _readers
  ([#413](https://github.com/Teal-Insights/excel-grapher/pull/413),
  [`a997795`](https://github.com/Teal-Insights/excel-grapher/commit/a997795b63aaf1c4301b821ecb5b665a2998a7bd))

### Testing

- **exporter**: Stop requiring unused xl_eval in projected internals
  ([#413](https://github.com/Teal-Insights/excel-grapher/pull/413),
  [`a997795`](https://github.com/Teal-Insights/excel-grapher/commit/a997795b63aaf1c4301b821ecb5b665a2998a7bd))


## v3.14.1 (2026-07-15)

### Bug Fixes

- Canonicalize multi-cell edge endpoints and cache schema
  ([`367b510`](https://github.com/Teal-Insights/excel-grapher/commit/367b51082b43fab5bb8aa749573feab428cac89a))

### Code Style

- Ruff format node extent constructor
  ([`367b510`](https://github.com/Teal-Insights/excel-grapher/commit/367b51082b43fab5bb8aa749573feab428cac89a))

### Refactoring

- Drop unused UnionKey import after row-shim removal
  ([`367b510`](https://github.com/Teal-Insights/excel-grapher/commit/367b51082b43fab5bb8aa749573feab428cac89a))

### Testing

- Migrate row-node tests to union nodes
  ([`367b510`](https://github.com/Teal-Insights/excel-grapher/commit/367b51082b43fab5bb8aa749573feab428cac89a))


## v3.14.0 (2026-07-15)

### Bug Fixes

- **series-bindings**: Treat overlapping data_ranges as ambiguous
  ([#412](https://github.com/Teal-Insights/excel-grapher/pull/412),
  [`5333fbf`](https://github.com/Teal-Insights/excel-grapher/commit/5333fbf4a21d8c5fae7111bb6ac36b45fbb41efa))

### Features

- **series-bindings**: Reverse address map for reader call forms
  ([#412](https://github.com/Teal-Insights/excel-grapher/pull/412),
  [`5333fbf`](https://github.com/Teal-Insights/excel-grapher/commit/5333fbf4a21d8c5fae7111bb6ac36b45fbb41efa))

- **series-bindings**: Reverse address map for reader call forms (#409)
  ([#412](https://github.com/Teal-Insights/excel-grapher/pull/412),
  [`5333fbf`](https://github.com/Teal-Insights/excel-grapher/commit/5333fbf4a21d8c5fae7111bb6ac36b45fbb41efa))


## v3.13.1 (2026-07-15)

### Bug Fixes

- **grapher**: Fail closed on non-arithmetic OFFSET extent ops
  ([#411](https://github.com/Teal-Insights/excel-grapher/pull/411),
  [`9a8ab6e`](https://github.com/Teal-Insights/excel-grapher/commit/9a8ab6ef172138008de5a579770880529c753d95))

- **grapher**: OFFSET named ranges with COUNTA(...)+n no longer collapse to 1×1
  ([#411](https://github.com/Teal-Insights/excel-grapher/pull/411),
  [`9a8ab6e`](https://github.com/Teal-Insights/excel-grapher/commit/9a8ab6ef172138008de5a579770880529c753d95))

- **grapher**: Resolve OFFSET named ranges with arithmetic extents
  ([#411](https://github.com/Teal-Insights/excel-grapher/pull/411),
  [`9a8ab6e`](https://github.com/Teal-Insights/excel-grapher/commit/9a8ab6ef172138008de5a579770880529c753d95))


## v3.13.0 (2026-07-15)

### Bug Fixes

- **series-bindings**: Align read_* emission with discovery exports
  ([#407](https://github.com/Teal-Insights/excel-grapher/pull/407),
  [`17de304`](https://github.com/Teal-Insights/excel-grapher/commit/17de304d09ffc6be451c0fa20bff416f52d7c52b))

- **test**: Avoid ruff B009 in reader range assertion
  ([#407](https://github.com/Teal-Insights/excel-grapher/pull/407),
  [`17de304`](https://github.com/Teal-Insights/excel-grapher/commit/17de304d09ffc6be451c0fa20bff416f52d7c52b))

- **test**: Silence ty on xl_range.cell access in reader tests
  ([#407](https://github.com/Teal-Insights/excel-grapher/pull/407),
  [`17de304`](https://github.com/Teal-Insights/excel-grapher/commit/17de304d09ffc6be451c0fa20bff416f52d7c52b))

### Features

- **series-bindings**: Emit read_* duals of set_* setters
  ([#407](https://github.com/Teal-Insights/excel-grapher/pull/407),
  [`17de304`](https://github.com/Teal-Insights/excel-grapher/commit/17de304d09ffc6be451c0fa20bff416f52d7c52b))

- **series-bindings**: Emit read_* duals of set_* setters (#404)
  ([#407](https://github.com/Teal-Insights/excel-grapher/pull/407),
  [`17de304`](https://github.com/Teal-Insights/excel-grapher/commit/17de304d09ffc6be451c0fa20bff416f52d7c52b))

### Testing

- **exporter**: Bump dep-tracking baseline for list_readers discovery
  ([#407](https://github.com/Teal-Insights/excel-grapher/pull/407),
  [`17de304`](https://github.com/Teal-Insights/excel-grapher/commit/17de304d09ffc6be451c0fa20bff416f52d7c52b))


## v3.12.0 (2026-07-15)

### Bug Fixes

- Type optional NumPy import for ty check
  ([#408](https://github.com/Teal-Insights/excel-grapher/pull/408),
  [`ffafd94`](https://github.com/Teal-Insights/excel-grapher/commit/ffafd94c32cb21e0ac8f65f4f4ed0f8c2b7cd6fa))

### Documentation

- **export**: Clarify INDEX/OFFSET ref vs value contract
  ([#406](https://github.com/Teal-Insights/excel-grapher/pull/406),
  [`b099df7`](https://github.com/Teal-Insights/excel-grapher/commit/b099df77d3e203a7e3bcab9576d9550179a76dde))

### Features

- Make NumPy an optional fast extra
  ([#408](https://github.com/Teal-Insights/excel-grapher/pull/408),
  [`ffafd94`](https://github.com/Teal-Insights/excel-grapher/commit/ffafd94c32cb21e0ac8f65f4f4ed0f8c2b7cd6fa))

- Make NumPy an optional fast extra (#403)
  ([#408](https://github.com/Teal-Insights/excel-grapher/pull/408),
  [`ffafd94`](https://github.com/Teal-Insights/excel-grapher/commit/ffafd94c32cb21e0ac8f65f4f4ed0f8c2b7cd6fa))

### Testing

- Keep NumPy-free CI green without re-syncing ops
  ([#408](https://github.com/Teal-Insights/excel-grapher/pull/408),
  [`ffafd94`](https://github.com/Teal-Insights/excel-grapher/commit/ffafd94c32cb21e0ac8f65f4f4ed0f8c2b7cd6fa))


## v3.11.0 (2026-07-15)

### Bug Fixes

- **test**: Satisfy ty check for compute_all calls in unpack tests
  ([#402](https://github.com/Teal-Insights/excel-grapher/pull/402),
  [`2e53f32`](https://github.com/Teal-Insights/excel-grapher/commit/2e53f32abcf59b2c92d6cb3d47af88fe494855ad))

### Features

- **exporter**: Optional return-line unpacking in codegen
  ([#402](https://github.com/Teal-Insights/excel-grapher/pull/402),
  [`2e53f32`](https://github.com/Teal-Insights/excel-grapher/commit/2e53f32abcf59b2c92d6cb3d47af88fe494855ad))

### Refactoring

- **evaluator**: Lazy range cleanup (#336 Phase 4)
  ([#401](https://github.com/Teal-Insights/excel-grapher/pull/401),
  [`cd88838`](https://github.com/Teal-Insights/excel-grapher/commit/cd88838a8cccaf6c6a9237b40405f93a7749f651))

- **exporter**: Hoist return temps during formula AST emission
  ([#402](https://github.com/Teal-Insights/excel-grapher/pull/402),
  [`2e53f32`](https://github.com/Teal-Insights/excel-grapher/commit/2e53f32abcf59b2c92d6cb3d47af88fe494855ad))

### Testing

- **exporter**: Broaden unpack_return coverage and docs
  ([#402](https://github.com/Teal-Insights/excel-grapher/pull/402),
  [`2e53f32`](https://github.com/Teal-Insights/excel-grapher/commit/2e53f32abcf59b2c92d6cb3d47af88fe494855ad))


## v3.10.1 (2026-07-15)

### Performance Improvements

- **runtime**: Stream AVERAGEIF via Grid.at_flat pairing
  ([#399](https://github.com/Teal-Insights/excel-grapher/pull/399),
  [`36d0ce6`](https://github.com/Teal-Insights/excel-grapher/commit/36d0ce6823f605fbba6a1754ad967c912fb3419e))


## v3.10.0 (2026-07-15)

### Features

- **evaluator**: Cell-wise AND/OR over lazy Range (#397)
  ([#400](https://github.com/Teal-Insights/excel-grapher/pull/400),
  [`74e4252`](https://github.com/Teal-Insights/excel-grapher/commit/74e425211d8dd8b2eceac32cc1ef14993808397c))


## v3.9.0 (2026-07-15)

### Bug Fixes

- **core**: Drop redundant cast in Range flatten walk
  ([#396](https://github.com/Teal-Insights/excel-grapher/pull/396),
  [`c07b157`](https://github.com/Teal-Insights/excel-grapher/commit/c07b157297592b8f6dccd54f8f95229ee285c29b))

- **evaluator**: Excel COUNTIF skip, AST precheck exemptions, demote AND/OR
  ([#396](https://github.com/Teal-Insights/excel-grapher/pull/396),
  [`c07b157`](https://github.com/Teal-Insights/excel-grapher/commit/c07b157297592b8f6dccd54f8f95229ee285c29b))

### Features

- **evaluator**: Lazy Grid aggregates for SUM/SUMPRODUCT (#336 Phase 3)
  ([#396](https://github.com/Teal-Insights/excel-grapher/pull/396),
  [`c07b157`](https://github.com/Teal-Insights/excel-grapher/commit/c07b157297592b8f6dccd54f8f95229ee285c29b))


## v3.8.0 (2026-07-15)

### Bug Fixes

- **evaluator**: Reuse materialized arrays on operator fastpath miss
  ([#394](https://github.com/Teal-Insights/excel-grapher/pull/394),
  [`e7a5c0f`](https://github.com/Teal-Insights/excel-grapher/commit/e7a5c0fcacc2e65f79c669c56ee6a0c85fb1c7f9))

- **evaluator**: Type/embed polish for Phase 2 operator maps
  ([#394](https://github.com/Teal-Insights/excel-grapher/pull/394),
  [`e7a5c0f`](https://github.com/Teal-Insights/excel-grapher/commit/e7a5c0fcacc2e65f79c669c56ee6a0c85fb1c7f9))

### Features

- **evaluator**: Lazy Grid maps for binary/unary operators (#336 Phase 2)
  ([#394](https://github.com/Teal-Insights/excel-grapher/pull/394),
  [`e7a5c0f`](https://github.com/Teal-Insights/excel-grapher/commit/e7a5c0fcacc2e65f79c669c56ee6a0c85fb1c7f9))

- **evaluator**: Route binary ops through shared Grid maps (#336 Phase 2)
  ([#394](https://github.com/Teal-Insights/excel-grapher/pull/394),
  [`e7a5c0f`](https://github.com/Teal-Insights/excel-grapher/commit/e7a5c0fcacc2e65f79c669c56ee6a0c85fb1c7f9))


## v3.7.0 (2026-07-14)

### Bug Fixes

- **series-bindings**: Accept numpy scalars in measure dtype checks
  ([#386](https://github.com/Teal-Insights/excel-grapher/pull/386),
  [`c42017c`](https://github.com/Teal-Insights/excel-grapher/commit/c42017c47dbe3a4de0921f9be75cc36b5d9a71af))

- **series-bindings**: Harden measure dtype enforcement and cleanup
  ([#386](https://github.com/Teal-Insights/excel-grapher/pull/386),
  [`c42017c`](https://github.com/Teal-Insights/excel-grapher/commit/c42017c47dbe3a4de0921f9be75cc36b5d9a71af))

### Features

- **series-bindings**: Enforce measure dtype in generated setters
  ([#386](https://github.com/Teal-Insights/excel-grapher/pull/386),
  [`c42017c`](https://github.com/Teal-Insights/excel-grapher/commit/c42017c47dbe3a4de0921f9be75cc36b5d9a71af))

- **series-bindings**: Narrow setter input annotations by measure dtype
  ([#386](https://github.com/Teal-Insights/excel-grapher/pull/386),
  [`c42017c`](https://github.com/Teal-Insights/excel-grapher/commit/c42017c47dbe3a4de0921f9be75cc36b5d9a71af))


## v3.6.0 (2026-07-14)

### Bug Fixes

- **evaluator**: Scalar boundary for lazy Range (#336 Phase 1)
  ([#389](https://github.com/Teal-Insights/excel-grapher/pull/389),
  [`0d63e45`](https://github.com/Teal-Insights/excel-grapher/commit/0d63e450d85ffc27c438f0afc8761b6ea6d1a9b9))

### Features

- **evaluator**: Lazy-by-default range resolution (#336 Phase 1)
  ([#389](https://github.com/Teal-Insights/excel-grapher/pull/389),
  [`0d63e45`](https://github.com/Teal-Insights/excel-grapher/commit/0d63e450d85ffc27c438f0afc8761b6ea6d1a9b9))

### Refactoring

- **evaluator**: Explicit eager/grid/VALUE range arg policy
  ([#389](https://github.com/Teal-Insights/excel-grapher/pull/389),
  [`0d63e45`](https://github.com/Teal-Insights/excel-grapher/commit/0d63e450d85ffc27c438f0afc8761b6ea6d1a9b9))


## v3.5.0 (2026-07-14)

### Bug Fixes

- **evaluator**: Cast lazy Range and lookup returns for ty
  ([#388](https://github.com/Teal-Insights/excel-grapher/pull/388),
  [`c9925a0`](https://github.com/Teal-Insights/excel-grapher/commit/c9925a03324c8a46c6482315e3891e53f8c3c354))

### Features

- **evaluator**: Lazy Range for lookup consumers
  ([#388](https://github.com/Teal-Insights/excel-grapher/pull/388),
  [`c9925a0`](https://github.com/Teal-Insights/excel-grapher/commit/c9925a03324c8a46c6482315e3891e53f8c3c354))

- **evaluator**: Lazy Range for lookup consumers (#336)
  ([#388](https://github.com/Teal-Insights/excel-grapher/pull/388),
  [`c9925a0`](https://github.com/Teal-Insights/excel-grapher/commit/c9925a03324c8a46c6482315e3891e53f8c3c354))

### Refactoring

- **core**: Unify ExcelRange as shared geometry type
  ([#388](https://github.com/Teal-Insights/excel-grapher/pull/388),
  [`c9925a0`](https://github.com/Teal-Insights/excel-grapher/commit/c9925a03324c8a46c6482315e3891e53f8c3c354))

### Testing

- **evaluator**: Budget and selective-access coverage for lazy lookups
  ([#388](https://github.com/Teal-Insights/excel-grapher/pull/388),
  [`c9925a0`](https://github.com/Teal-Insights/excel-grapher/commit/c9925a03324c8a46c6482315e3891e53f8c3c354))


## v3.4.3 (2026-07-14)

### Bug Fixes

- **addressing**: Accept ExcelRangeGeometry protocol for export embed
  ([#383](https://github.com/Teal-Insights/excel-grapher/pull/383),
  [`454c25a`](https://github.com/Teal-Insights/excel-grapher/commit/454c25a3a6abc5d6a2ca32e7743c2b97386e7aa4))

- **export_runtime**: Avoid CoreCellValue alias in embedded resolver
  ([#383](https://github.com/Teal-Insights/excel-grapher/pull/383),
  [`454c25a`](https://github.com/Teal-Insights/excel-grapher/commit/454c25a3a6abc5d6a2ca32e7743c2b97386e7aa4))

### Refactoring

- Remove dead type/lint suppressions and narrow export ExcelRange bridging
  ([#383](https://github.com/Teal-Insights/excel-grapher/pull/383),
  [`454c25a`](https://github.com/Teal-Insights/excel-grapher/commit/454c25a3a6abc5d6a2ca32e7743c2b97386e7aa4))

- Typing audit — drop dead suppressions, narrow ExcelRange casts
  ([#383](https://github.com/Teal-Insights/excel-grapher/pull/383),
  [`454c25a`](https://github.com/Teal-Insights/excel-grapher/commit/454c25a3a6abc5d6a2ca32e7743c2b97386e7aa4))


## v3.4.2 (2026-07-13)

### Bug Fixes

- **core**: Unify same-sheet range normalization on single sheet prefix
  ([#382](https://github.com/Teal-Insights/excel-grapher/pull/382),
  [`6442ade`](https://github.com/Teal-Insights/excel-grapher/commit/6442adef6561a9300da22325607c11c2d920edae))

- **core**: Unify same-sheet ranges on single sheet prefix
  ([#382](https://github.com/Teal-Insights/excel-grapher/pull/382),
  [`6442ade`](https://github.com/Teal-Insights/excel-grapher/commit/6442adef6561a9300da22325607c11c2d920edae))

- **grapher**: Harden single-prefix range dep extraction
  ([#382](https://github.com/Teal-Insights/excel-grapher/pull/382),
  [`6442ade`](https://github.com/Teal-Insights/excel-grapher/commit/6442adef6561a9300da22325607c11c2d920edae))

- **grapher**: Mask range spans before cell-ref parse
  ([#382](https://github.com/Teal-Insights/excel-grapher/pull/382),
  [`6442ade`](https://github.com/Teal-Insights/excel-grapher/commit/6442adef6561a9300da22325607c11c2d920edae))

- **grapher**: Refuse unmasked ranges in parse_cell_refs
  ([#382](https://github.com/Teal-Insights/excel-grapher/pull/382),
  [`6442ade`](https://github.com/Teal-Insights/excel-grapher/commit/6442adef6561a9300da22325607c11c2d920edae))

- **test**: Silence ty invalid-argument for CodeGenerator(None)
  ([#382](https://github.com/Teal-Insights/excel-grapher/pull/382),
  [`6442ade`](https://github.com/Teal-Insights/excel-grapher/commit/6442adef6561a9300da22325607c11c2d920edae))

### Code Style

- Ruff format and import tidy for range single-prefix
  ([#382](https://github.com/Teal-Insights/excel-grapher/pull/382),
  [`6442ade`](https://github.com/Teal-Insights/excel-grapher/commit/6442adef6561a9300da22325607c11c2d920edae))

- Ruff format parse_cell_refs signature
  ([#382](https://github.com/Teal-Insights/excel-grapher/pull/382),
  [`6442ade`](https://github.com/Teal-Insights/excel-grapher/commit/6442adef6561a9300da22325607c11c2d920edae))

### Refactoring

- **core**: Share colon split and canonicalize range ends
  ([#382](https://github.com/Teal-Insights/excel-grapher/pull/382),
  [`6442ade`](https://github.com/Teal-Insights/excel-grapher/commit/6442adef6561a9300da22325607c11c2d920edae))


## v3.4.1 (2026-07-13)

### Bug Fixes

- **evaluator**: Re-emit circular-reference warning on memoized re-evaluate
  ([#381](https://github.com/Teal-Insights/excel-grapher/pull/381),
  [`b14b682`](https://github.com/Teal-Insights/excel-grapher/commit/b14b6820e46a0b97114ffa4b2800f789565e1962))

### Refactoring

- **parity**: Dedupe live parity onto workbook compare helper
  ([#380](https://github.com/Teal-Insights/excel-grapher/pull/380),
  [`42e7085`](https://github.com/Teal-Insights/excel-grapher/commit/42e70856d278f7b156229d5680c27a15ffb69622))

### Testing

- **exporter**: Refresh dep-tracking baseline after circular-warning runtime
  ([#381](https://github.com/Teal-Insights/excel-grapher/pull/381),
  [`b14b682`](https://github.com/Teal-Insights/excel-grapher/commit/b14b6820e46a0b97114ffa4b2800f789565e1962))

- **parity**: Assert Excel error codes in excel_workbook_parity
  ([#380](https://github.com/Teal-Insights/excel-grapher/pull/380),
  [`42e7085`](https://github.com/Teal-Insights/excel-grapher/commit/42e70856d278f7b156229d5680c27a15ffb69622))


## v3.4.0 (2026-07-11)

### Features

- **series_bindings**: Per-dimension dtype for same-concept dimensions
  ([#378](https://github.com/Teal-Insights/excel-grapher/pull/378),
  [`829ac70`](https://github.com/Teal-Insights/excel-grapher/commit/829ac70e8146a372541e72450211e84b6560e125))

- **series_bindings**: Separate dimension id from concept (schema 1.8.0)
  ([#378](https://github.com/Teal-Insights/excel-grapher/pull/378),
  [`829ac70`](https://github.com/Teal-Insights/excel-grapher/commit/829ac70e8146a372541e72450211e84b6560e125))


## v3.3.0 (2026-07-09)

### Features

- **bindings**: Support internal series declarations for formula-cell key triangulation
  ([#373](https://github.com/Teal-Insights/excel-grapher/pull/373),
  [`a8d1ae3`](https://github.com/Teal-Insights/excel-grapher/commit/a8d1ae309e4930b71f2d8bffcff044515bd658d7))

### Refactoring

- **series_bindings**: Dedupe derive helpers and document internal series
  ([#373](https://github.com/Teal-Insights/excel-grapher/pull/373),
  [`a8d1ae3`](https://github.com/Teal-Insights/excel-grapher/commit/a8d1ae309e4930b71f2d8bffcff044515bd658d7))


## v3.2.0 (2026-07-08)

### Documentation

- **series_bindings**: Address PR 371 review feedback for input.mode override
  ([#371](https://github.com/Teal-Insights/excel-grapher/pull/371),
  [`db55ce6`](https://github.com/Teal-Insights/excel-grapher/commit/db55ce6907d932e88f742568c47de2cb0713d78e))

### Features

- **series_bindings**: Add input.mode override for formula cell setters
  ([#371](https://github.com/Teal-Insights/excel-grapher/pull/371),
  [`db55ce6`](https://github.com/Teal-Insights/excel-grapher/commit/db55ce6907d932e88f742568c47de2cb0713d78e))

- **series_bindings**: Input.mode override for formula cell setters
  ([#371](https://github.com/Teal-Insights/excel-grapher/pull/371),
  [`db55ce6`](https://github.com/Teal-Insights/excel-grapher/commit/db55ce6907d932e88f742568c47de2cb0713d78e))

### Refactoring

- **export**: Address PR review nits for three-layer wrappers
  ([#370](https://github.com/Teal-Insights/excel-grapher/pull/370),
  [`74b447d`](https://github.com/Teal-Insights/excel-grapher/commit/74b447de01820bd7c463f2aa560c0ae1b0c25907))

- **export**: Move worksheet functions to core with thin wrappers
  ([#370](https://github.com/Teal-Insights/excel-grapher/pull/370),
  [`74b447d`](https://github.com/Teal-Insights/excel-grapher/commit/74b447de01820bd7c463f2aa560c0ae1b0c25907))


## Unreleased

### Features

- **series_bindings**: Add `input.mode: override` (schema 1.6.0) for public setters on user-editable formula cells ([#371](https://github.com/Teal-Insights/excel-grapher/pull/371))

### Changed

- **series_bindings**: Leaf-mode input bindings now **error** on non-leaf `data_range` overlap (`non_leaf_input_overlap`) instead of warning and silently dropping formula cells. Manifests that relied on the old warn-and-drop behavior must either narrow `data_range` to graph leaves or declare `input.mode: override`.

## v3.1.0 (2026-07-07)

### Features

- **export**: Raise-only boundary for embedded runtime helpers (#326)
  ([#368](https://github.com/Teal-Insights/excel-grapher/pull/368),
  [`c700b80`](https://github.com/Teal-Insights/excel-grapher/commit/c700b805d79327c9f9171d19af74c50fbae42617))

- **export**: Wrap runtime calls with raise_if_sentinel at codegen boundary
  ([#368](https://github.com/Teal-Insights/excel-grapher/pull/368),
  [`c700b80`](https://github.com/Teal-Insights/excel-grapher/commit/c700b805d79327c9f9171d19af74c50fbae42617))

### Refactoring

- **export**: Use runtime boundary wrappers instead of codegen wrap
  ([#368](https://github.com/Teal-Insights/excel-grapher/pull/368),
  [`c700b80`](https://github.com/Teal-Insights/excel-grapher/commit/c700b805d79327c9f9171d19af74c50fbae42617))

### Testing

- **export**: Document shadowing invariants and expand boundary coverage
  ([#368](https://github.com/Teal-Insights/excel-grapher/pull/368),
  [`c700b80`](https://github.com/Teal-Insights/excel-grapher/commit/c700b805d79327c9f9171d19af74c50fbae42617))


## v3.0.1 (2026-07-06)

### Performance Improvements

- Speed up optimal projection manifests
  ([#350](https://github.com/Teal-Insights/excel-grapher/pull/350),
  [`9133cae`](https://github.com/Teal-Insights/excel-grapher/commit/9133caef3a687bf2da4476469c2c26332db75615))

### Testing

- Cover projection manifest ordering guards
  ([#350](https://github.com/Teal-Insights/excel-grapher/pull/350),
  [`9133cae`](https://github.com/Teal-Insights/excel-grapher/commit/9133caef3a687bf2da4476469c2c26332db75615))

- Guard projection metadata copy fields
  ([#350](https://github.com/Teal-Insights/excel-grapher/pull/350),
  [`9133cae`](https://github.com/Teal-Insights/excel-grapher/commit/9133caef3a687bf2da4476469c2c26332db75615))

- Guard shared preparsed ast projection copy
  ([#350](https://github.com/Teal-Insights/excel-grapher/pull/350),
  [`9133cae`](https://github.com/Teal-Insights/excel-grapher/commit/9133caef3a687bf2da4476469c2c26332db75615))


## v3.0.0 (2026-07-06)

### Refactoring

- **series_bindings**: Drop planned metadata and consolidate types
  ([#349](https://github.com/Teal-Insights/excel-grapher/pull/349),
  [`d9ba8fd`](https://github.com/Teal-Insights/excel-grapher/commit/d9ba8fd3d5d2acf917b141c4f7244b1117599d15))


## v2.5.2 (2026-07-06)

### Bug Fixes

- **grapher**: Repair local force subgraph selection
  ([#345](https://github.com/Teal-Insights/excel-grapher/pull/345),
  [`5d824bf`](https://github.com/Teal-Insights/excel-grapher/commit/5d824bf26d65f935748eba6d9cb57e5b7dcf86ab))

- **grapher**: Repair local force subgraph selection and add tests
  ([#345](https://github.com/Teal-Insights/excel-grapher/pull/345),
  [`5d824bf`](https://github.com/Teal-Insights/excel-grapher/commit/5d824bf26d65f935748eba6d9cb57e5b7dcf86ab))

### Code Style

- Fix import ordering in local force subgraph tests
  ([#345](https://github.com/Teal-Insights/excel-grapher/pull/345),
  [`5d824bf`](https://github.com/Teal-Insights/excel-grapher/commit/5d824bf26d65f935748eba6d9cb57e5b7dcf86ab))

### Refactoring

- Minor grapher cleanup (dead code, sha256, version, viz API)
  ([#348](https://github.com/Teal-Insights/excel-grapher/pull/348),
  [`208a56f`](https://github.com/Teal-Insights/excel-grapher/commit/208a56f7aad90d16207498423a2544299f57e23d))

- **test**: Move local force subgraph oracle into test helpers
  ([#345](https://github.com/Teal-Insights/excel-grapher/pull/345),
  [`5d824bf`](https://github.com/Teal-Insights/excel-grapher/commit/5d824bf26d65f935748eba6d9cb57e5b7dcf86ab))

### Testing

- **grapher**: Replace local force oracle with regression asserts
  ([#345](https://github.com/Teal-Insights/excel-grapher/pull/345),
  [`5d824bf`](https://github.com/Teal-Insights/excel-grapher/commit/5d824bf26d65f935748eba6d9cb57e5b7dcf86ab))


## v2.5.1 (2026-07-06)

### Bug Fixes

- Preserve quoted apostrophe sheet refs in formula normalization
  ([#346](https://github.com/Teal-Insights/excel-grapher/pull/346),
  [`d4d05a2`](https://github.com/Teal-Insights/excel-grapher/commit/d4d05a2b50c2a5b3f9bb5395abb0cf2da4d81b65))

- **evaluator**: Import xl_isblank from runtime after shim removal
  ([#347](https://github.com/Teal-Insights/excel-grapher/pull/347),
  [`37677be`](https://github.com/Teal-Insights/excel-grapher/commit/37677be0734d2af64b94b117612a72e0b9863a49))

### Refactoring

- Consolidate sheet-qualified address parsing
  ([#343](https://github.com/Teal-Insights/excel-grapher/pull/343),
  [`4ce69d7`](https://github.com/Teal-Insights/excel-grapher/commit/4ce69d72d87ba423929c4f8fb348c345334f11bd))

- Remove unused LocalForceSubgraph API
  ([#342](https://github.com/Teal-Insights/excel-grapher/pull/342),
  [`d3f261e`](https://github.com/Teal-Insights/excel-grapher/commit/d3f261e8d78ca6bea1f23c560edae7eb58b6140f))

- **evaluator**: Collapse function shims into explicit registry
  ([#347](https://github.com/Teal-Insights/excel-grapher/pull/347),
  [`37677be`](https://github.com/Teal-Insights/excel-grapher/commit/37677be0734d2af64b94b117612a72e0b9863a49))

### Testing

- Cover remaining apostrophe address parsers and fix call sites
  ([#343](https://github.com/Teal-Insights/excel-grapher/pull/343),
  [`4ce69d7`](https://github.com/Teal-Insights/excel-grapher/commit/4ce69d72d87ba423929c4f8fb348c345334f11bd))

- Xfail graph build with quoted apostrophe sheet refs in formulas
  ([#343](https://github.com/Teal-Insights/excel-grapher/pull/343),
  [`4ce69d7`](https://github.com/Teal-Insights/excel-grapher/commit/4ce69d72d87ba423929c4f8fb348c345334f11bd))


## v2.5.0 (2026-07-05)

### Documentation

- Add Cursor Cloud setup instructions to AGENTS.md
  ([#340](https://github.com/Teal-Insights/excel-grapher/pull/340),
  [`47b078a`](https://github.com/Teal-Insights/excel-grapher/commit/47b078aa48bc6f837651e409f44d7f86a09ba026))

### Features

- **grapher**: Opt-in AST pre-parsing during graph extraction
  ([#341](https://github.com/Teal-Insights/excel-grapher/pull/341),
  [`511492a`](https://github.com/Teal-Insights/excel-grapher/commit/511492ac5b77b797fc9053fab74c2fe25440d6a5))

### Testing

- Address PR 341 review feedback on preparsed formulas
  ([#341](https://github.com/Teal-Insights/excel-grapher/pull/341),
  [`511492a`](https://github.com/Teal-Insights/excel-grapher/commit/511492ac5b77b797fc9053fab74c2fe25440d6a5))


## v2.4.1 (2026-07-04)

### Performance Improvements

- **operators**: Fast batch coercion for numeric-string compare arrays
  ([#339](https://github.com/Teal-Insights/excel-grapher/pull/339),
  [`28e532c`](https://github.com/Teal-Insights/excel-grapher/commit/28e532c1f2c0fb9c8a42d9a556c68cb4df72b041))

### Refactoring

- **operators**: Address PR review feedback for numeric-string fastpath
  ([#339](https://github.com/Teal-Insights/excel-grapher/pull/339),
  [`28e532c`](https://github.com/Teal-Insights/excel-grapher/commit/28e532c1f2c0fb9c8a42d9a556c68cb4df72b041))

### Testing

- **exporter**: Refresh dep-tracking baseline after coercion helper
  ([#339](https://github.com/Teal-Insights/excel-grapher/pull/339),
  [`28e532c`](https://github.com/Teal-Insights/excel-grapher/commit/28e532c1f2c0fb9c8a42d9a556c68cb4df72b041))


## v2.4.0 (2026-07-04)

### Code Style

- **evaluator**: Fix ruff and docstring issues in AST cache PR
  ([#338](https://github.com/Teal-Insights/excel-grapher/pull/338),
  [`3724cfa`](https://github.com/Teal-Insights/excel-grapher/commit/3724cfa4f2ebddc037ef8e8f268fd4cbf31ab488))

### Features

- **evaluator**: Cache parsed formula ASTs keyed by normalized_formula
  ([#338](https://github.com/Teal-Insights/excel-grapher/pull/338),
  [`3724cfa`](https://github.com/Teal-Insights/excel-grapher/commit/3724cfa4f2ebddc037ef8e8f268fd4cbf31ab488))


## v2.3.0 (2026-07-04)

### Code Style

- Sort imports in evaluator math functions
  ([#334](https://github.com/Teal-Insights/excel-grapher/pull/334),
  [`5103a4a`](https://github.com/Teal-Insights/excel-grapher/commit/5103a4a9ef2a00e2cfb24f61e2e393f722ef57a2))

### Features

- **evaluator**: Implement EXP function
  ([#334](https://github.com/Teal-Insights/excel-grapher/pull/334),
  [`5103a4a`](https://github.com/Teal-Insights/excel-grapher/commit/5103a4a9ef2a00e2cfb24f61e2e393f722ef57a2))

### Testing

- **exp**: Strengthen coverage and add dynamic-ref domain inference
  ([#334](https://github.com/Teal-Insights/excel-grapher/pull/334),
  [`5103a4a`](https://github.com/Teal-Insights/excel-grapher/commit/5103a4a9ef2a00e2cfb24f61e2e393f722ef57a2))

- **parity**: Add live Excel harness and ABS/EXP excel parity tests
  ([#334](https://github.com/Teal-Insights/excel-grapher/pull/334),
  [`5103a4a`](https://github.com/Teal-Insights/excel-grapher/commit/5103a4a9ef2a00e2cfb24f61e2e393f722ef57a2))


## v2.2.0 (2026-07-03)

### Chores

- Relicense project under MIT ([#330](https://github.com/Teal-Insights/excel-grapher/pull/330),
  [`a82aadc`](https://github.com/Teal-Insights/excel-grapher/commit/a82aadce07570ead3142e48d88b3e83a17de25ee))

### Features

- **series_bindings**: Add optional view-level groups for export sequencing (#308)
  ([#332](https://github.com/Teal-Insights/excel-grapher/pull/332),
  [`5d2e610`](https://github.com/Teal-Insights/excel-grapher/commit/5d2e6103b588ec158306d5eb6d0364f75921c39c))


## v2.1.3 (2026-07-03)

### Bug Fixes

- Enforce raise-only export boundary
  ([#327](https://github.com/Teal-Insights/excel-grapher/pull/327),
  [`8991987`](https://github.com/Teal-Insights/excel-grapher/commit/899198771ad9e5c37d359abaa40d21d7f9bb31de))

- Satisfy export runtime type check
  ([#327](https://github.com/Teal-Insights/excel-grapher/pull/327),
  [`8991987`](https://github.com/Teal-Insights/excel-grapher/commit/899198771ad9e5c37d359abaa40d21d7f9bb31de))

### Code Style

- Sort export runtime imports ([#327](https://github.com/Teal-Insights/excel-grapher/pull/327),
  [`8991987`](https://github.com/Teal-Insights/excel-grapher/commit/899198771ad9e5c37d359abaa40d21d7f9bb31de))

### Testing

- Update if codegen boundary assertion
  ([#327](https://github.com/Teal-Insights/excel-grapher/pull/327),
  [`8991987`](https://github.com/Teal-Insights/excel-grapher/commit/899198771ad9e5c37d359abaa40d21d7f9bb31de))


## v2.1.2 (2026-07-03)

### Bug Fixes

- **exporter**: Emit TypeAlias for SeriesInput in exported code
  ([#325](https://github.com/Teal-Insights/excel-grapher/pull/325),
  [`514d3cb`](https://github.com/Teal-Insights/excel-grapher/commit/514d3cb0240d5ecd8423faf3176c7dd58c536de2))


## v2.1.1 (2026-07-03)

### Bug Fixes

- Cache repeated dynamic ref expansions
  ([#324](https://github.com/Teal-Insights/excel-grapher/pull/324),
  [`e92f979`](https://github.com/Teal-Insights/excel-grapher/commit/e92f979b9f8cbc131cd345f321d17300215ae46e))

- Stop caching dynamic-ref mask spans in dep cache
  ([#324](https://github.com/Teal-Insights/excel-grapher/pull/324),
  [`e92f979`](https://github.com/Teal-Insights/excel-grapher/commit/e92f979b9f8cbc131cd345f321d17300215ae46e))

### Code Style

- Apply ruff format to builder and dynamic refs tests
  ([#324](https://github.com/Teal-Insights/excel-grapher/pull/324),
  [`e92f979`](https://github.com/Teal-Insights/excel-grapher/commit/e92f979b9f8cbc131cd345f321d17300215ae46e))


## v2.1.0 (2026-07-03)

### Features

- **exporter**: Emit list_setters/list_computes discovery helpers
  ([#323](https://github.com/Teal-Insights/excel-grapher/pull/323),
  [`85bef61`](https://github.com/Teal-Insights/excel-grapher/commit/85bef61936ba40ff87c7834736d8ce31841357aa))

- **series-bindings**: Add empty_measure and matrix DataFrame setter input
  ([#323](https://github.com/Teal-Insights/excel-grapher/pull/323),
  [`85bef61`](https://github.com/Teal-Insights/excel-grapher/commit/85bef61936ba40ff87c7834736d8ce31841357aa))

- **series-bindings**: Empty_measure knob and matrix DataFrame setter ergonomics
  ([#323](https://github.com/Teal-Insights/excel-grapher/pull/323),
  [`85bef61`](https://github.com/Teal-Insights/excel-grapher/commit/85bef61936ba40ff87c7834736d8ce31841357aa))

### Refactoring

- **series-bindings**: Tighten empty_measure setter ergonomics
  ([#323](https://github.com/Teal-Insights/excel-grapher/pull/323),
  [`85bef61`](https://github.com/Teal-Insights/excel-grapher/commit/85bef61936ba40ff87c7834736d8ce31841357aa))


## v2.0.0 (2026-07-02)

### Bug Fixes

- **exporter**: Raise NA() as an error literal to preserve parity
  ([#318](https://github.com/Teal-Insights/excel-grapher/pull/318),
  [`9c9c9b7`](https://github.com/Teal-Insights/excel-grapher/commit/9c9c9b7e2ab6fddf182bf054255408330752d837))

### Documentation

- **parity**: Correct list of thunked error-consuming functions
  ([#318](https://github.com/Teal-Insights/excel-grapher/pull/318),
  [`9c9c9b7`](https://github.com/Teal-Insights/excel-grapher/commit/9c9c9b7e2ab6fddf182bf054255408330752d837))

### Features

- Add export runtime scaffolding ([#318](https://github.com/Teal-Insights/excel-grapher/pull/318),
  [`9c9c9b7`](https://github.com/Teal-Insights/excel-grapher/commit/9c9c9b7e2ab6fddf182bf054255408330752d837))

- Inline operators in exported codegen
  ([#318](https://github.com/Teal-Insights/excel-grapher/pull/318),
  [`9c9c9b7`](https://github.com/Teal-Insights/excel-grapher/commit/9c9c9b7e2ab6fddf182bf054255408330752d837))

- Migrate exported range consumers onto lazy Range
  ([#318](https://github.com/Teal-Insights/excel-grapher/pull/318),
  [`9c9c9b7`](https://github.com/Teal-Insights/excel-grapher/commit/9c9c9b7e2ab6fddf182bf054255408330752d837))

- Pythonic exported runtime — lazy ranges and raise-based errors
  ([#318](https://github.com/Teal-Insights/excel-grapher/pull/318),
  [`9c9c9b7`](https://github.com/Teal-Insights/excel-grapher/commit/9c9c9b7e2ab6fddf182bf054255408330752d837))

- Raise Excel errors as exceptions in exported code
  ([#318](https://github.com/Teal-Insights/excel-grapher/pull/318),
  [`9c9c9b7`](https://github.com/Teal-Insights/excel-grapher/commit/9c9c9b7e2ab6fddf182bf054255408330752d837))

### Performance Improvements

- **exporter**: Bind operands once in array-operator guards
  ([#318](https://github.com/Teal-Insights/excel-grapher/pull/318),
  [`9c9c9b7`](https://github.com/Teal-Insights/excel-grapher/commit/9c9c9b7e2ab6fddf182bf054255408330752d837))

- **exporter**: Only guard operands that can evaluate to arrays
  ([#318](https://github.com/Teal-Insights/excel-grapher/pull/318),
  [`9c9c9b7`](https://github.com/Teal-Insights/excel-grapher/commit/9c9c9b7e2ab6fddf182bf054255408330752d837))

### Refactoring

- **export-runtime**: Drop dead code in export runtime
  ([#318](https://github.com/Teal-Insights/excel-grapher/pull/318),
  [`9c9c9b7`](https://github.com/Teal-Insights/excel-grapher/commit/9c9c9b7e2ab6fddf182bf054255408330752d837))

- **export-runtime**: Use canonical sheet-name quoting in OFFSET
  ([#318](https://github.com/Teal-Insights/excel-grapher/pull/318),
  [`9c9c9b7`](https://github.com/Teal-Insights/excel-grapher/commit/9c9c9b7e2ab6fddf182bf054255408330752d837))

### Testing

- Align dep-tracking baseline assertion with regenerated fixture
  ([#318](https://github.com/Teal-Insights/excel-grapher/pull/318),
  [`9c9c9b7`](https://github.com/Teal-Insights/excel-grapher/commit/9c9c9b7e2ab6fddf182bf054255408330752d837))

- Satisfy export runtime hook checks
  ([#318](https://github.com/Teal-Insights/excel-grapher/pull/318),
  [`9c9c9b7`](https://github.com/Teal-Insights/excel-grapher/commit/9c9c9b7e2ab6fddf182bf054255408330752d837))


## v1.2.0 (2026-07-02)

### Documentation

- **user_guide**: Grouped-row matrix geometry semantics and decision table
  ([#321](https://github.com/Teal-Insights/excel-grapher/pull/321),
  [`e71d121`](https://github.com/Teal-Insights/excel-grapher/commit/e71d121b307fb7e7b9559e68b13e9d90dfe730cb))

### Features

- **series_bindings**: Grouped-row matrix geometry (schema 1.5.0)
  ([#321](https://github.com/Teal-Insights/excel-grapher/pull/321),
  [`e71d121`](https://github.com/Teal-Insights/excel-grapher/commit/e71d121b307fb7e7b9559e68b13e9d90dfe730cb))

### Refactoring

- **grapher**: Make TACO index a derived artifact, not graph state
  ([`6370794`](https://github.com/Teal-Insights/excel-grapher/commit/637079425e6402aff6a6b5d1ec53becb66dd380d))


## v1.1.0 (2026-06-27)

### Features

- **exporter**: Emit list_setters/list_computes discovery helpers
  ([#305](https://github.com/Teal-Insights/excel-grapher/pull/305),
  [`93b71d4`](https://github.com/Teal-Insights/excel-grapher/commit/93b71d4f39f7388b3d5d8cd8b9a1ef89ca4b4399))


## v1.0.2 (2026-06-26)

### Bug Fixes

- **evaluator**: Track runtime deps so dynamic-ref shifts invalidate correctly
  ([#303](https://github.com/Teal-Insights/excel-grapher/pull/303),
  [`acf9301`](https://github.com/Teal-Insights/excel-grapher/commit/acf9301dde364352434998dcf803f8c8b5cb4814))

### Continuous Integration

- Use conventional commit for releases
  ([`cdc155a`](https://github.com/Teal-Insights/excel-grapher/commit/cdc155a3dc90e463a85cb0b6dcf1b92cc0a72708))

### Refactoring

- Add series-binding helper-block emitter and include_helpers flag
  ([#299](https://github.com/Teal-Insights/excel-grapher/pull/299),
  [`3c2a37d`](https://github.com/Teal-Insights/excel-grapher/commit/3c2a37d8f792a06be2af78de656d22173129b6ec))

- Emit series-binding coercion into a dedicated _api_helpers module
  ([#299](https://github.com/Teal-Insights/excel-grapher/pull/299),
  [`3c2a37d`](https://github.com/Teal-Insights/excel-grapher/commit/3c2a37d8f792a06be2af78de656d22173129b6ec))

### Testing

- Assert raw-emitted Ruff cleanliness instead of post-fix
  ([#299](https://github.com/Teal-Insights/excel-grapher/pull/299),
  [`3c2a37d`](https://github.com/Teal-Insights/excel-grapher/commit/3c2a37d8f792a06be2af78de656d22173129b6ec))


## v1.0.1 (2026-06-26)

### Bug Fixes

- **series-bindings**: Make setter docstrings layout-aware
  ([#302](https://github.com/Teal-Insights/excel-grapher/pull/302),
  [`bba3a1e`](https://github.com/Teal-Insights/excel-grapher/commit/bba3a1ec856a4c2b1197b3f7332703f59d01e110))

### Continuous Integration

- Skip CI on version bump
  ([`eb433b2`](https://github.com/Teal-Insights/excel-grapher/commit/eb433b27babee558853e0338985ec70a4fb29627))

### Documentation

- Clarify use_cached_dynamic_refs warning (#138)
  ([#301](https://github.com/Teal-Insights/excel-grapher/pull/301),
  [`7797ecb`](https://github.com/Teal-Insights/excel-grapher/commit/7797ecb51234c93d63e8d2478cfb5da4fd3bb9cb))


## v1.0.0 (2026-06-25)

### Bug Fixes

- **series-bindings**: Apply key dtype coercion after record normalization
  ([#294](https://github.com/Teal-Insights/excel-grapher/pull/294),
  [`2053688`](https://github.com/Teal-Insights/excel-grapher/commit/20536884106b368213a1d662327d91ba8617c7cf))

- **series-bindings**: Customize coercion error messages by layout
  ([#294](https://github.com/Teal-Insights/excel-grapher/pull/294),
  [`2053688`](https://github.com/Teal-Insights/excel-grapher/commit/20536884106b368213a1d662327d91ba8617c7cf))

- **series-bindings**: Reject duplicate composite keys in setter batches
  ([#294](https://github.com/Teal-Insights/excel-grapher/pull/294),
  [`2053688`](https://github.com/Teal-Insights/excel-grapher/commit/20536884106b368213a1d662327d91ba8617c7cf))

### Chores

- Update deprecated action ([#296](https://github.com/Teal-Insights/excel-grapher/pull/296),
  [`176b0a3`](https://github.com/Teal-Insights/excel-grapher/commit/176b0a3dce294d5def1610b252432de8561da2fe))

- **cursor**: Add conventional commit rule
  ([#294](https://github.com/Teal-Insights/excel-grapher/pull/294),
  [`2053688`](https://github.com/Teal-Insights/excel-grapher/commit/20536884106b368213a1d662327d91ba8617c7cf))

### Code Style

- **series-bindings**: Fix ruff and ty check issues
  ([#294](https://github.com/Teal-Insights/excel-grapher/pull/294),
  [`2053688`](https://github.com/Teal-Insights/excel-grapher/commit/20536884106b368213a1d662327d91ba8617c7cf))

### Continuous Integration

- Fix build command ([#297](https://github.com/Teal-Insights/excel-grapher/pull/297),
  [`776914c`](https://github.com/Teal-Insights/excel-grapher/commit/776914cccaf09042a9659448cbd01208eb265da1))

### Features

- Automate version bumps with semantic-release (closes #291)
  ([#292](https://github.com/Teal-Insights/excel-grapher/pull/292),
  [`2a3a8bd`](https://github.com/Teal-Insights/excel-grapher/commit/2a3a8bd3cccc75b32dd45ebb6798ebfde021ce07))

- **series-bindings**: Add flexible setter input coercion (closes #243)
  ([#294](https://github.com/Teal-Insights/excel-grapher/pull/294),
  [`2053688`](https://github.com/Teal-Insights/excel-grapher/commit/20536884106b368213a1d662327d91ba8617c7cf))

- **series-bindings**: Add matrix Layout and macro_matrix DataFrame test
  ([#294](https://github.com/Teal-Insights/excel-grapher/pull/294),
  [`2053688`](https://github.com/Teal-Insights/excel-grapher/commit/20536884106b368213a1d662327d91ba8617c7cf))

- **series-bindings**: Align SeriesInput type hints with DataFrame support
  ([#294](https://github.com/Teal-Insights/excel-grapher/pull/294),
  [`2053688`](https://github.com/Teal-Insights/excel-grapher/commit/20536884106b368213a1d662327d91ba8617c7cf))

- **series-bindings**: Extend setter smoke tests and add DataFrame example
  ([#294](https://github.com/Teal-Insights/excel-grapher/pull/294),
  [`2053688`](https://github.com/Teal-Insights/excel-grapher/commit/20536884106b368213a1d662327d91ba8617c7cf))

### Testing

- **series-bindings**: Add coercion parity tests and document input shapes
  ([#294](https://github.com/Teal-Insights/excel-grapher/pull/294),
  [`2053688`](https://github.com/Teal-Insights/excel-grapher/commit/20536884106b368213a1d662327d91ba8617c7cf))
