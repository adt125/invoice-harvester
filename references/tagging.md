# Tags

Tags represent the user's own categories. Before processing any invoices for
the first time, show the proposed list to the user and ask them to confirm,
remove, rename, or add tags. Do not start tagging before they confirm.

Suggested starting tags:

- vegetables
- fruits
- masala
- yogurt
- milk
- paneer
- utility
- snacks
- groceries
- dining
- aata
- rice
- unknown

Assign exactly one confirmed tag to each unique line-item description. Use
`unknown` when the description is ambiguous or confidence is low. Do not make
remote model/API calls by default.

Store repeat mappings in `output/tag_cache.json` in the user's working
directory:

```json
{
  "description exactly as seen": "confirmed-tag"
}
```

Keep the cache local and untracked. If the user changes their tag list, ask how
they want existing mappings handled; do not silently rewrite their choices.

