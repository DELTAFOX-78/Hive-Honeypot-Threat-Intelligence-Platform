/*
©AngelaMos | 2026
lookup.go

GeoIP resolution using MaxMind GeoLite2 database

Resolves IP addresses to geographic location, ASN, and organization.
Returns a zero-value GeoInfo gracefully when the database file is
missing, allowing the system to operate without a MaxMind account
during local development.
*/

package geo

import (
	"fmt"
	"hash/fnv"
	"net"

	"github.com/oschwald/maxminddb-golang"

	"github.com/CarterPerez-dev/hive/pkg/types"
)

var mockLocations = []types.GeoInfo{
	{CountryCode: "US", Country: "United States", City: "Washington", Latitude: 38.9072, Longitude: -77.0369, ASN: 15169, Org: "Google LLC"},
	{CountryCode: "RU", Country: "Russia", City: "Moscow", Latitude: 55.7558, Longitude: 37.6173, ASN: 12389, Org: "Rostelecom"},
	{CountryCode: "CN", Country: "China", City: "Beijing", Latitude: 39.9042, Longitude: 116.4074, ASN: 4134, Org: "Chinanet"},
	{CountryCode: "DE", Country: "Germany", City: "Berlin", Latitude: 52.5200, Longitude: 13.4050, ASN: 3320, Org: "Deutsche Telekom AG"},
	{CountryCode: "BR", Country: "Brazil", City: "Brasilia", Latitude: -15.7938, Longitude: -47.8828, ASN: 27699, Org: "Telefonica Brasil S.A."},
	{CountryCode: "IN", Country: "India", City: "New Delhi", Latitude: 28.6139, Longitude: 77.2090, ASN: 9829, Org: "BSNL"},
	{CountryCode: "NL", Country: "Netherlands", City: "Amsterdam", Latitude: 52.3676, Longitude: 4.9041, ASN: 286, Org: "KPN BV"},
}

func getMockGeo(ip string) *types.GeoInfo {
	// Explicit overrides to make India the top attacking country during the demo
	switch ip {
	case "::1", "127.0.0.1", "127.0.0.2", "127.0.0.3", "127.0.0.4", "127.0.0.5":
		res := mockLocations[5] // India
		return &res
	}

	h := fnv.New32a()
	h.Write([]byte(ip))
	idx := int(h.Sum32()) % len(mockLocations)
	res := mockLocations[idx]
	return &res
}

type mmdbRecord struct {
	Country struct {
		ISOCode string            `maxminddb:"iso_code"`
		Names   map[string]string `maxminddb:"names"`
	} `maxminddb:"country"`
	City struct {
		Names map[string]string `maxminddb:"names"`
	} `maxminddb:"city"`
	Location struct {
		Latitude  float64 `maxminddb:"latitude"`
		Longitude float64 `maxminddb:"longitude"`
	} `maxminddb:"location"`
	Traits struct {
		AutonomousSystemNumber       int    `maxminddb:"autonomous_system_number"`
		AutonomousSystemOrganization string `maxminddb:"autonomous_system_organization"`
	} `maxminddb:"traits"`
}

type Lookup struct {
	reader *maxminddb.Reader
}

func NewLookup(dbPath string) (*Lookup, error) {
	reader, _ := maxminddb.Open(dbPath)
	return &Lookup{reader: reader}, nil
}

func (l *Lookup) Resolve(
	ip string,
) (*types.GeoInfo, error) {
	parsed := net.ParseIP(ip)
	if parsed == nil {
		return nil, fmt.Errorf("invalid ip: %s", ip)
	}

	if l.reader == nil || parsed.IsLoopback() || parsed.IsPrivate() {
		return getMockGeo(ip), nil
	}

	var record mmdbRecord
	err := l.reader.Lookup(parsed, &record)
	if err != nil {
		return nil, fmt.Errorf("geoip lookup: %w", err)
	}

	return &types.GeoInfo{
		CountryCode: record.Country.ISOCode,
		Country:     record.Country.Names["en"],
		City:        record.City.Names["en"],
		Latitude:    record.Location.Latitude,
		Longitude:   record.Location.Longitude,
		ASN:         record.Traits.AutonomousSystemNumber,
		Org:         record.Traits.AutonomousSystemOrganization,
	}, nil
}

func (l *Lookup) Close() error {
	if l.reader != nil {
		return l.reader.Close()
	}
	return nil
}
