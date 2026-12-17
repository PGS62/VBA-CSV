# Builds the documentation site. CSVReadWrite is not a Julia package: Documenter.jl just turns the
# Markdown pages in docs/src into HTML. From the repository root:
#
#     julia --project=docs -e "using Pkg; Pkg.instantiate()"    (once)
#     julia --project=docs docs/make.jl
#
# then open docs/build/index.html. Or, for a preview that refreshes as pages are edited,
# with LiveServer.jl in your default environment:
#
#     julia --project=docs -e "using LiveServer; servedocs()"
#
# Two things are copied into docs/src for each build (and not committed): the images, from
# images/ at the repository root, where the README uses them; and CHANGELOG.md.

using Documenter

const ROOT = dirname(@__DIR__)
const SRC = joinpath(@__DIR__, "src")
const IMAGES = joinpath(SRC, "assets", "images")
mkpath(IMAGES)
for f in readdir(joinpath(ROOT, "images"))
    cp(joinpath(ROOT, "images", f), joinpath(IMAGES, f); force=true)
end
# The changelog's links to files in the repository are relative, so point them at GitHub.
changelog = read(joinpath(ROOT, "CHANGELOG.md"), String)
changelog = replace(changelog, r"\]\((?!https?:|#)([^)]+)\)" => s"](https://github.com/PGS62/VBA-CSV/blob/main/\1)")
write(joinpath(SRC, "changelog.md"), changelog)

makedocs(;
    sitename = "CSVReadWrite",
    authors = "Philip Swannell",
    format = Documenter.HTML(;
        prettyurls = get(ENV, "CI", "false") == "true",
        canonical = "https://pgs62.github.io/VBA-CSV/stable/",
        edit_link = "dev",
        size_threshold = 400_000,
        # The site has no version of its own (it isn't a package): use the release tag, if any.
        inventory_version = get(ENV, "GITHUB_REF_TYPE", "") == "tag" ? ENV["GITHUB_REF_NAME"] : "dev",
    ),
    pages = [
        "Home" => "index.md",
        "Installing the C# add-in" => "install-addin.md",
        "Installing the VBA module" => "install-vba.md",
        "Add-in or VBA module" => "differences.md",
        "Examples" => "examples.md",
        "CSVRead" => "csvread.md",
        "CSVWrite" => "csvwrite.md",
        "Errors" => "errors.md",
        "Notes" => "notes.md",
        "Performance" => "performance.md",
        "CSVRead or IMPORTCSV" => "importcsv.md",
        "Testing" => "testing.md",
        "Security" => "security.md",
        "Changelog" => "changelog.md",
    ],
    # Not a package: there are no docstrings, and examples need Excel, so they aren't run.
    checkdocs = :none,
    doctest = false,
)

# The argument tables of CSVRead and CSVWrite come from the help generator, which puts <br/>
# for line breaks inside table cells, as GitHub's Markdown allows. Julia's Markdown parser
# doesn't, and escapes them, so turn them back into line breaks in the built pages (and into
# spaces in the search index).
for (dir, _, files) in walkdir(joinpath(@__DIR__, "build")), f in files
    path = joinpath(dir, f)
    if endswith(f, ".html")
        write(path, replace(read(path, String), "&lt;br/&gt;" => "<br/>"))
    elseif f == "search_index.js"
        write(path, replace(read(path, String), "<br/>" => " "))
    end
end

# Publishes to the gh-pages branch, served by GitHub Pages at https://pgs62.github.io/VBA-CSV/
# - only when run by GitHub Actions (.github/workflows/Documentation.yml); run locally, it does
# nothing. Pushes to dev update /dev; release tags (v1.0.0 etc.) update /stable.
deploydocs(;
    repo = "github.com/PGS62/VBA-CSV.git",
    devbranch = "dev",
    push_preview = false,
)
