# frozen_string_literal: true

require "json"
require "rbs"

module Xlsxrb
  module Quality
    # Extracts and diffs normalized RBS signatures for `@api public` containers and members.
    module PublicApiSnapshot
      module_function

      def extract(sig_dir: "sig/generated")
        containers = {}
        members = {}

        aliases = {}

        Dir.glob(File.join(sig_dir, "**", "*.rbs")).each do |path|
          _, _, decls = RBS::Parser.parse_signature(File.read(path, encoding: Encoding::UTF_8))
          walk_declarations(decls, [], containers, members, aliases)
        end
        copy_members_to_aliases(aliases, members)

        {
          "containers" => containers.sort.to_h,
          "members" => members.sort.to_h
        }
      end

      def format_json(snapshot)
        "#{JSON.pretty_generate(snapshot)}\n"
      end

      def diff(expected, actual)
        exp_containers = expected.fetch("containers", {})
        act_containers = actual.fetch("containers", {})
        exp_members = expected.fetch("members", {})
        act_members = actual.fetch("members", {})

        removed = []
        added = []
        changed = []

        compare_maps(exp_containers, act_containers, removed, added, changed, prefix: "container ")
        compare_maps(exp_members, act_members, removed, added, changed)

        {
          removed: removed.sort,
          added: added.sort,
          changed: changed.sort_by { |c| c[:key] }
        }
      end

      def compare_maps(expected_map, actual_map, removed, added, changed, prefix: "")
        expected_map.each do |key, exp_val|
          if actual_map.key?(key)
            act_val = actual_map[key]
            changed << { key: "#{prefix}#{key}", expected: exp_val, actual: act_val } if exp_val != act_val
          else
            removed << "#{prefix}#{key}"
          end
        end

        actual_map.each_key do |key|
          added << "#{prefix}#{key}" unless expected_map.key?(key)
        end
      end

      LIFECYCLE_METHODS = %i[initialize initialize_copy included extended inherited].freeze
      private_constant :LIFECYCLE_METHODS

      # A class that is declared as another name of a class (`class Old = New`) has the members of that class.
      def copy_members_to_aliases(aliases, members)
        aliases.each do |name, target|
          members.keys.each do |key|
            separator = key[target.size]
            members["#{name}#{key[target.size..]}"] = members[key] if key.start_with?(target) && [".", "#"].include?(separator)
          end
        end
      end

      def record_class_alias(decl, namespace, containers, aliases)
        comment = decl.comment&.string.to_s
        return if comment.include?("@api private") || !comment.include?("@api public")

        full_name = (namespace + [decl.new_name.name.to_s]).join("::")
        containers[full_name] = { "kind" => "class", "deprecated" => comment.include?("@deprecated") }
        aliases[full_name] = (namespace + [decl.old_name.name.to_s]).join("::")
      end

      def walk_declarations(decls, namespace, containers, members, aliases = {})
        decls.each do |decl|
          record_class_alias(decl, namespace, containers, aliases) if decl.is_a?(RBS::AST::Declarations::ClassAlias)
          next unless decl.is_a?(RBS::AST::Declarations::Class) || decl.is_a?(RBS::AST::Declarations::Module)

          name = decl.name.name.to_s
          full_name = (namespace + [name]).join("::")
          comment = decl.comment&.string.to_s
          container_public = !comment.include?("@api private") && comment.include?("@api public")
          if container_public
            kind = decl.is_a?(RBS::AST::Declarations::Module) ? "module" : "class"
            containers[full_name] = {
              "kind" => kind,
              "deprecated" => comment.include?("@deprecated")
            }
          end

          visibility = :public
          decl.members.each do |member|
            case member
            when RBS::AST::Declarations::Class, RBS::AST::Declarations::Module, RBS::AST::Declarations::ClassAlias
              walk_declarations([member], namespace + [name], containers, members, aliases)
            when RBS::AST::Members::Private
              visibility = :private
            when RBS::AST::Members::Public
              visibility = :public
            else
              record_member(full_name, member, members, container_public: container_public, visibility: visibility)
            end
          end
        end
      end

      def record_member(namespace, member, members, container_public: false, visibility: :public)
        return if visibility == :private

        case member
        when RBS::AST::Members::MethodDefinition
          comment = member.comment&.string.to_s
          return if comment.include?("@api private")

          explicit_public = comment.include?("@api public")
          return unless explicit_public || container_public

          deprecated = comment.include?("@deprecated")
          signatures = member.overloads.map { |overload| normalize_sig(overload.method_type.to_s) }.sort
          separators = case member.kind
                       when :singleton then ["."]
                       when :singleton_instance then [".", "#"]
                       else ["#"]
                       end
          separators.each do |sep|
            next if !explicit_public && runtime_private?(namespace, sep, member.name)

            members["#{namespace}#{sep}#{member.name}"] = {
              "kind" => "method",
              "signatures" => signatures,
              "deprecated" => deprecated
            }
          end
        when RBS::AST::Members::AttrReader, RBS::AST::Members::AttrWriter, RBS::AST::Members::AttrAccessor
          comment = member.comment&.string.to_s
          return if comment.include?("@api private")

          explicit_public = comment.include?("@api public")
          return unless explicit_public || container_public

          kind = case member
                 when RBS::AST::Members::AttrReader then "attr_reader"
                 when RBS::AST::Members::AttrWriter then "attr_writer"
                 else "attr_accessor"
                 end
          sep = member.kind == :singleton ? "." : "#"
          members["#{namespace}#{sep}#{member.name}"] = {
            "kind" => kind,
            "signatures" => [normalize_sig(member.type.to_s)],
            "deprecated" => comment.include?("@deprecated")
          }
        when RBS::AST::Members::Alias
          comment = member.comment&.string.to_s
          return if comment.include?("@api private")

          explicit_public = comment.include?("@api public")
          return unless explicit_public || container_public

          sep = member.kind == :singleton ? "." : "#"
          return if !explicit_public && runtime_private?(namespace, sep, member.new_name)

          members["#{namespace}#{sep}#{member.new_name}"] = {
            "kind" => "alias",
            "signatures" => [member.old_name.to_s],
            "deprecated" => comment.include?("@deprecated")
          }
        end
      end

      def runtime_private?(namespace, sep, name)
        return true if LIFECYCLE_METHODS.include?(name)

        mod = resolve_constant(namespace)
        return false unless mod

        if sep == "."
          mod.singleton_class.private_method_defined?(name, false)
        else
          mod.private_method_defined?(name, false)
        end
      end

      def resolve_constant(full_name)
        full_name.split("::").reduce(Object) do |const, part|
          return nil unless const.const_defined?(part, false)

          const.const_get(part, false)
        end
      end

      def normalize_sig(sig)
        sig.gsub(/\s+/, " ").strip
      end
    end
  end
end
