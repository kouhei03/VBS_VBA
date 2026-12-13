package main

import (
	"encoding/json"
	"encoding/xml"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"sort"
	"strings"
)

type Node struct {
	XMLName    xml.Name          `json:"-"`
	Tag        string            `json:"tag"`
	Attributes map[string]string  `json:"attributes,omitempty"`
	Text       string            `json:"text,omitempty"`
	Children   []Node            `json:"children,omitempty"`
}

type Document struct {
	File string `json:"file"`
	Root *Node  `json:"root"`
}

type Failure struct {
	File  string `json:"file"`
	Error string `json:"error"`
}

type Result struct {
	Documents     []Document `json:"documents"`
	Failures      []Failure  `json:"failures"`
	DocumentCount int         `json:"documentCount"`
}

func localName(name string) string {
	if index := strings.LastIndex(name, ":"); index >= 0 {
		return name[index+1:]
	}
	return name
}

func parseXML(path string) (*Node, error) {
	file, err := os.Open(path)
	if err != nil {
		return nil, err
	}
	defer file.Close()

	decoder := xml.NewDecoder(file)
	root, err := decodeNode(decoder)
	if err != nil {
		return nil, err
	}
	return root, nil
}

func decodeNode(decoder *xml.Decoder) (*Node, error) {
	for {
		token, err := decoder.Token()
		if err != nil {
			if err == io.EOF {
				return nil, fmt.Errorf("root element not found")
			}
			return nil, err
		}

		switch value := token.(type) {
		case xml.StartElement:
			return decodeStartElement(decoder, value)
		}
	}
}

func decodeStartElement(decoder *xml.Decoder, start xml.StartElement) (*Node, error) {
	node := &Node{
		Tag:        localName(start.Name.Local),
		Attributes: make(map[string]string),
	}
	for _, attribute := range start.Attr {
		node.Attributes[localName(attribute.Name.Local)] = attribute.Value
	}
	if len(node.Attributes) == 0 {
		node.Attributes = nil
	}

	for {
		token, err := decoder.Token()
		if err != nil {
			return nil, err
		}
		switch value := token.(type) {
		case xml.CharData:
			text := strings.TrimSpace(string(value))
			if text != "" {
				node.Text += text
			}
		case xml.StartElement:
			child, err := decodeStartElement(decoder, value)
			if err != nil {
				return nil, err
			}
			node.Children = append(node.Children, *child)
		case xml.EndElement:
			return node, nil
		}
	}
}

func findXMLFiles(directory string) ([]string, error) {
	var files []string
	err := filepath.WalkDir(directory, func(path string, entry os.DirEntry, err error) error {
		if err != nil {
			return err
		}
		if entry.IsDir() {
			return nil
		}
		if entry.Name() == "item.xml" || entry.Name() == "rss.xml" {
			files = append(files, path)
		}
		return nil
	})
	sort.Strings(files)
	return files, err
}

func main() {
	category, err := filepath.Abs(".")
	if err != nil {
		fmt.Fprintln(os.Stderr, err)
		os.Exit(1)
	}

	targets := os.Args[1:]
	if len(targets) == 0 {
		targets, err = findXMLFiles(category)
		if err != nil {
			fmt.Fprintln(os.Stderr, err)
			os.Exit(1)
		}
	}

	result := Result{
		Documents: []Document{},
		Failures:  []Failure{},
	}
	for _, target := range targets {
		absolute, err := filepath.Abs(target)
		if err != nil {
			result.Failures = append(result.Failures, Failure{File: target, Error: err.Error()})
			continue
		}
		root, err := parseXML(absolute)
		if err != nil {
			result.Failures = append(result.Failures, Failure{File: absolute, Error: err.Error()})
			continue
		}
		result.Documents = append(result.Documents, Document{File: absolute, Root: root})
	}
	result.DocumentCount = len(result.Documents)

	output, err := json.MarshalIndent(result, "", "  ")
	if err != nil {
		fmt.Fprintln(os.Stderr, err)
		os.Exit(1)
	}
	fmt.Println(string(output))
	if len(result.Failures) > 0 {
		os.Exit(1)
	}
}
