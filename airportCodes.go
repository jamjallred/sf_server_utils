package excelutils

import (
	"encoding/csv"
	"encoding/gob"
	"errors"
	"fmt"
	"log"
	"os"
	"path/filepath"
	"strings"
	"sync"
	"time"

	"github.com/xuri/excelize/v2"
)

// airportMu serialises changes to Airport_Codes.xlsx and the gob cache.
var airportMu sync.Mutex

type CityState struct {
	City  string
	State string
}

type RentalDistrictZone struct {
	District string
	Rental   string
	Zone     string
}

const (
	airportCodesFile = "Airport_Codes.xlsx"
	airportMapFile   = "airport_code_map.gob"
	newCodesFile     = "airport_codes_to_update.csv"
)

// CreateAirportMap rebuilds the cached airport code map from
// Airport_Codes.xlsx. Kept for existing callers; see RebuildAirportMap.
func CreateAirportMap() error {
	_, err := RebuildAirportMap()
	return err
}

// RebuildAirportMap reads Airport_Codes.xlsx, writes the gob cache and
// returns the number of codes loaded.
func RebuildAirportMap() (int, error) {
	airportMu.Lock()
	defer airportMu.Unlock()
	return rebuildAirportMap()
}

// rebuildAirportMap does the work of RebuildAirportMap; the caller holds
// airportMu. The cache is written to a temporary file and renamed into
// place, so a reader never sees half of it.
func rebuildAirportMap() (int, error) {
	m, err := readAirportCodes()
	if err != nil {
		return 0, err
	}

	path := assetPath(airportMapFile)
	tmp, err := os.CreateTemp(filepath.Dir(path), airportMapFile+".*.tmp")
	if err != nil {
		return 0, fmt.Errorf("creating airport map cache: %w", err)
	}
	defer os.Remove(tmp.Name()) // no-op after the rename
	if err := gob.NewEncoder(tmp).Encode(m); err != nil {
		tmp.Close()
		return 0, fmt.Errorf("encoding airport map: %w", err)
	}
	if err := tmp.Close(); err != nil {
		return 0, fmt.Errorf("writing airport map cache: %w", err)
	}
	if err := os.Chmod(tmp.Name(), fileMode(path)); err != nil {
		return 0, err
	}
	if err := os.Rename(tmp.Name(), path); err != nil {
		return 0, fmt.Errorf("replacing airport map cache: %w", err)
	}
	log.Printf("airport code map rebuilt with %d codes", len(m))
	return len(m), nil
}

// AirportCode is one airport code's place, as kept in Airport_Codes.xlsx.
type AirportCode struct {
	Code  string
	City  string
	State string
}

// SaveAirportCodes writes codes into Airport_Codes.xlsx (column B code, C
// city, D state) and rebuilds the cached map. A code already in the
// workbook has its city and state replaced; a new one is added below the
// last code. The workbook is first copied to backups/ in the assets folder,
// and is replaced in one step, so a failed save leaves it as it was.
func SaveAirportCodes(codes []AirportCode) (added, updated int, err error) {
	for _, c := range codes {
		if strings.TrimSpace(c.Code) == "" || strings.TrimSpace(c.City) == "" || strings.TrimSpace(c.State) == "" {
			return 0, 0, fmt.Errorf("airport code %q needs a code, a city and a state", c.Code)
		}
	}
	if len(codes) == 0 {
		return 0, 0, nil
	}

	airportMu.Lock()
	defer airportMu.Unlock()

	path := assetPath(airportCodesFile)
	f, err := excelize.OpenFile(path)
	if err != nil {
		return 0, 0, fmt.Errorf("opening %s: %w", path, err)
	}
	defer f.Close()
	sheet := f.GetSheetName(0)
	rows, err := f.GetRows(sheet)
	if err != nil {
		return 0, 0, fmt.Errorf("reading airport codes: %w", err)
	}

	rowOf := map[string]int{} // code -> 1-based row; the last one wins, as in readAirportCodes
	last := 0                 // the last row with a code
	for i, row := range rows {
		if code := strings.TrimSpace(cell(row, 1)); code != "" {
			rowOf[code] = i + 1
			last = i + 1
		}
	}
	style := 0
	if last > 0 {
		style, _ = f.GetCellStyle(sheet, fmt.Sprintf("B%d", last))
	}

	for _, c := range codes {
		code := strings.TrimSpace(c.Code)
		r, ok := rowOf[code]
		if ok {
			updated++
		} else {
			last++
			r = last
			rowOf[code] = r
			added++
		}
		values := []any{code, strings.TrimSpace(c.City), strings.TrimSpace(c.State)}
		if err := f.SetSheetRow(sheet, fmt.Sprintf("B%d", r), &values); err != nil {
			return 0, 0, fmt.Errorf("writing %s: %w", code, err)
		}
		if !ok && style != 0 {
			if err := f.SetCellStyle(sheet, fmt.Sprintf("B%d", r), fmt.Sprintf("D%d", r), style); err != nil {
				return 0, 0, err
			}
		}
	}

	if err := backupFile(path); err != nil {
		return 0, 0, fmt.Errorf("backing up %s: %w", airportCodesFile, err)
	}
	tmp := path + ".tmp.xlsx"
	if err := f.SaveAs(tmp); err != nil {
		os.Remove(tmp)
		return 0, 0, fmt.Errorf("saving %s: %w", airportCodesFile, err)
	}
	if err := os.Chmod(tmp, fileMode(path)); err != nil {
		os.Remove(tmp)
		return 0, 0, err
	}
	if err := os.Rename(tmp, path); err != nil {
		os.Remove(tmp)
		return 0, 0, fmt.Errorf("replacing %s: %w", airportCodesFile, err)
	}
	if _, err := rebuildAirportMap(); err != nil {
		return added, updated, fmt.Errorf("saved the codes, but rebuilding the cached map failed: %w", err)
	}
	log.Printf("airport codes: %d added, %d updated in %s", added, updated, airportCodesFile)
	return added, updated, nil
}

// fileMode is path's permissions, so a replacement keeps them (0644 when
// it doesn't exist yet).
func fileMode(path string) os.FileMode {
	if info, err := os.Stat(path); err == nil {
		return info.Mode().Perm()
	}
	return 0o644
}

// backupFile copies path into backups/ next to it, named with the time.
func backupFile(path string) error {
	data, err := os.ReadFile(path)
	if err != nil {
		return err
	}
	dir := filepath.Join(filepath.Dir(path), "backups")
	if err := os.MkdirAll(dir, 0o755); err != nil {
		return err
	}
	ext := filepath.Ext(path)
	name := strings.TrimSuffix(filepath.Base(path), ext) + "_" + time.Now().Format("2006-01-02_150405.000") + ext
	dst := filepath.Join(dir, name)
	if _, err := os.Stat(dst); err == nil {
		return errors.New("a backup with the same name already exists")
	}
	return os.WriteFile(dst, data, 0o644)
}

// LoadAirportMap returns the airport code map, rebuilding the cache when it
// is missing or older than Airport_Codes.xlsx.
func LoadAirportMap() (map[string]CityState, error) {
	cacheInfo, cacheErr := os.Stat(assetPath(airportMapFile))
	srcInfo, srcErr := os.Stat(assetPath(airportCodesFile))

	stale := cacheErr != nil || (srcErr == nil && srcInfo.ModTime().After(cacheInfo.ModTime()))
	if stale {
		if _, err := RebuildAirportMap(); err != nil {
			return nil, err
		}
	}

	f, err := os.Open(assetPath(airportMapFile))
	if err != nil {
		return nil, fmt.Errorf("opening airport map cache: %w", err)
	}
	defer f.Close()

	m := map[string]CityState{}
	if err := gob.NewDecoder(f).Decode(&m); err != nil {
		return nil, fmt.Errorf("decoding airport map: %w", err)
	}
	return m, nil
}

func readAirportCodes() (map[string]CityState, error) {
	path := assetPath(airportCodesFile)
	f, err := excelize.OpenFile(path)
	if err != nil {
		return nil, fmt.Errorf("opening %s: %w", path, err)
	}
	defer f.Close()

	rows, err := f.GetRows(f.GetSheetName(0))
	if err != nil {
		return nil, fmt.Errorf("reading airport codes: %w", err)
	}

	m := make(map[string]CityState, len(rows))
	for i, row := range rows {
		code := strings.TrimSpace(cell(row, 1))
		if i == 0 || code == "" {
			continue // header or blank line
		}
		m[code] = CityState{City: cell(row, 2), State: cell(row, 3)}
	}
	return m, nil
}

// appendNewCodes appends unknown airport codes to airport_codes_to_update.csv
// so they can be added to Airport_Codes.xlsx later.
func appendNewCodes(codes [][]string) error {
	if len(codes) == 0 {
		return nil
	}
	path := assetPath(newCodesFile)
	_, statErr := os.Stat(path)
	isNew := os.IsNotExist(statErr)

	f, err := os.OpenFile(path, os.O_APPEND|os.O_CREATE|os.O_WRONLY, 0o644)
	if err != nil {
		return err
	}
	defer f.Close()

	w := csv.NewWriter(f)
	if isNew {
		if err := w.Write([]string{"Airport Code", "Rental Desc", "District Desc", "Rental Zone Desc"}); err != nil {
			return err
		}
	}
	if err := w.WriteAll(codes); err != nil {
		return err
	}
	log.Printf("saved %d unknown airport codes to %s", len(codes), path)
	return w.Error()
}
