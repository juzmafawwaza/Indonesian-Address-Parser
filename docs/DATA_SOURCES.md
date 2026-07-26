# Data Sources

## Golden Postcode/Admin Data

This parser expects a Golden postcode/admin master with these columns:

```text
Kode Pos
Kode Kemendagri
Kode DATI II
Kelurahan
Kecamatan
Kota/Kab
Provinsi
```

The intended upstream source is:

```text
https://github.com/juzmafawwaza/Indonesia-Postcode-Scraper
```

That source repository is responsible for producing or maintaining the postcode/admin reference data.
This parser repository consumes that output and uses it as the trusted admin master.

## OpenStreetMap Candidate Data

OpenStreetMap is used as an optional enrichment layer for street/place candidates.

The current OSM flow uses address-tagged objects where available:

```text
addr:street
addr:postcode
name
addr:city / addr:suburb when present
```

The OSM fields are treated as evidence, not as the final authority for Indonesian admin codes.
Final fields such as `Kode Kemendagri` and `Kode DATI II` are still taken from the Golden postcode/admin data.

## Why Candidate Status Matters

Some postcodes map to more than one kelurahan.

Example:

```text
11470 -> Tanjung Duren Selatan
11470 -> Tanjung Duren Utara
```

If OSM provides enough admin evidence, such as `Tanjung Duren Selatan, West Jakarta`,
the candidate builder can resolve the postcode-multiple case and mark it as:

```text
postcode_multiple_osm_admin_resolved
```

If there is not enough evidence, the parser stays conservative and fills only fields that are common to all candidates.
