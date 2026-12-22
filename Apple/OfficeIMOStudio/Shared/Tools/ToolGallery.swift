import SwiftUI

/// The tools by what they do, as cards that start straight away.
struct ToolGallery: View {
    let query: String
    let start: (StudioTool) -> Void

    var body: some View {
        let groups = StudioTool.Group.allCases.map { ($0, $0.tools.filter { $0.matches(query) }) }.filter { !$0.1.isEmpty }
        ScrollView {
            LazyVStack(alignment: .leading, spacing: 24) {
                ForEach(groups, id: \.0) { group, tools in
                    VStack(alignment: .leading, spacing: 10) {
                        Text(group.title)
                            .font(.headline)
                            .accessibilityAddTraits(.isHeader)
                        LazyVGrid(columns: [GridItem(.adaptive(minimum: 230), spacing: 10, alignment: .top)], spacing: 10) {
                            ForEach(tools) { tool in ToolCard(tool: tool) { start(tool) } }
                        }
                    }
                }
                if !groups.isEmpty {
                    Text("Tools that work on a PDF ask you to choose one first.")
                        .font(.footnote)
                        .foregroundStyle(.secondary)
                }
            }
            .padding(20)
        }
        .overlay {
            if groups.isEmpty { ContentUnavailableView.search(text: query) }
        }
    }
}

private struct ToolCard: View {
    let tool: StudioTool
    let action: () -> Void
    #if os(iOS)
    // Cards side by side keep one height, whether their detail takes one line or two.
    @Environment(\.horizontalSizeClass) private var widthClass
    private var reservesDetailLines: Bool { widthClass == .regular }
    #else
    private let reservesDetailLines = false
    #endif

    var body: some View {
        Button(action: action) {
            HStack(spacing: 12) {
                ToolIcon(systemImage: tool.systemImage, color: tool.group.color)
                VStack(alignment: .leading, spacing: 2) {
                    Text(tool.title).font(.body.weight(.medium))
                    Text(tool.detail)
                        .font(.footnote)
                        .foregroundStyle(.secondary)
                        .lineLimit(2, reservesSpace: reservesDetailLines)
                }
                .multilineTextAlignment(.leading)
                Spacer(minLength: 0)
            }
            .padding(12)
            .frame(maxWidth: .infinity, minHeight: 64, alignment: .leading)
            .modifier(ToolSurface())
        }
        .buttonStyle(.plain)
        .accessibilityIdentifier(StudioAccessibilityID.tool(tool))
    }
}

struct ToolIcon: View {
    let systemImage: String
    let color: Color
    @ScaledMetric(relativeTo: .body) private var size = 36.0

    var body: some View {
        Image(systemName: systemImage)
            .font(.system(size: size * 0.47, weight: .medium))
            .foregroundStyle(color)
            .frame(width: size, height: size)
            .background(color.opacity(0.14), in: .rect(cornerRadius: size * 0.28))
            .accessibilityHidden(true)
    }
}

/// The raised surface of a tool card on a grouped background.
struct ToolSurface: ViewModifier {
    func body(content: Content) -> some View {
        #if os(iOS)
        content
            .background(Color(uiColor: .secondarySystemGroupedBackground), in: .rect(cornerRadius: 16))
            .contentShape(.hoverEffect, .rect(cornerRadius: 16))
            .hoverEffect()
        #else
        content
            .background(.quaternary.opacity(0.5), in: .rect(cornerRadius: 10))
            .contentShape(.rect)
        #endif
    }
}
