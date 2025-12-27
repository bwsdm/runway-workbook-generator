#!/usr/bin/env python3
"""
Cloud Resource Name Generator
Generates standardized cloud resource names based on configuration templates.
"""

import yaml
import sys
from pathlib import Path

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    EXCEL_AVAILABLE = True
except ImportError:
    EXCEL_AVAILABLE = False


def load_yaml(file_path):
    """Load and parse a YAML file."""
    try:
        with open(file_path, 'r') as f:
            return yaml.safe_load(f)
    except FileNotFoundError:
        print(f"Error: File '{file_path}' not found.")
        sys.exit(1)
    except yaml.YAMLError as e:
        print(f"Error parsing YAML file '{file_path}': {e}")
        sys.exit(1)


def load_provider_defaults(provider):
    """
    Load provider-specific defaults file.

    Args:
        provider: Provider name (aws, azure, gcp, oci)

    Returns:
        Dictionary with default resources, or empty dict if file doesn't exist or is empty
    """
    defaults_file = f"{provider.lower()}_defaults.yaml"
    try:
        with open(defaults_file, 'r') as f:
            defaults = yaml.safe_load(f)
            # Return empty dict if file is empty or None
            if defaults is None:
                return {'resources': []}
            return defaults
    except FileNotFoundError:
        print(f"Info: No defaults file found for provider '{provider}' (looked for '{defaults_file}')")
        return {'resources': []}
    except yaml.YAMLError as e:
        print(f"Warning: Error parsing defaults file '{defaults_file}': {e}")
        return {'resources': []}


def process_optional_variables(template, context):
    """
    Process optional variables in template (marked with {?variable}).
    If the variable exists in context, replace {?variable} with {variable}.
    If it doesn't exist, remove {?variable} and any adjacent delimiter.

    Args:
        template: Template string with optional variables
        context: Dictionary of available variables

    Returns:
        Processed template string
    """
    import re

    # Pattern to match optional variables: {?variable_name}
    pattern = r'\{(\?[\w_]+)\}'

    def replace_optional(match):
        var_name = match.group(1)[1:]  # Remove the ? prefix
        if var_name in context and context[var_name]:
            # Variable exists and has a value, keep it as regular variable
            return f'{{{var_name}}}'
        else:
            # Variable doesn't exist or is empty, remove it
            return ''

    # Replace optional variables
    result = re.sub(pattern, replace_optional, template)

    # Clean up any resulting issues (double delimiters, trailing/leading delimiters)
    result = re.sub(r'-+', '-', result)  # Replace multiple hyphens with single hyphen
    result = result.strip('-')  # Remove leading/trailing hyphens

    return result


def generate_resource_names(config, resource, start_counter=1, additional_env_shorthands=None, project_acronym=None):
    """
    Generate resource names based on config templates and resource specifications.

    Args:
        config: Configuration dictionary from config.yaml
        resource: Resource specification dictionary
        start_counter: Starting counter value (default: 1)
        additional_env_shorthands: Additional environment shorthand mappings
        project_acronym: Project acronym from input file

    Returns:
        List of generated resource names
    """
    provider = resource['provider']
    resource_type = resource['type']
    environment = resource['environment']
    count = resource.get('count', 1)

    # Normalize provider name to match config file
    provider_map = {
        'aws': 'AWS',
        'azure': 'Azure',
        'gcp': 'GCP',
        'oci': 'OCI'
    }
    provider_normalized = provider_map.get(provider.lower(), provider.capitalize())

    # Get provider config
    if provider_normalized not in config['Config']:
        raise ValueError(f"Provider '{provider}' not found in configuration")

    provider_config = config['Config'][provider_normalized]

    # Get template for this resource type
    if 'templates' not in provider_config or resource_type not in provider_config['templates']:
        raise ValueError(f"No template found for {provider_normalized}/{resource_type}")

    template = provider_config['templates'][resource_type]

    # Check if this is a single-instance resource (no counter in template)
    is_single_instance = '{counter}' not in template

    # Check if this is a VM/EC2 resource (requires special handling for 15 char limit)
    is_vm_resource = resource_type.lower() in ['ec2', 'vm']

    # Build context for template substitution
    context = {
        'company': config['Config']['General']['Company'],
        'iaas_prefix': config['Config']['General']['IaaS_Prefix'],
        'environment': environment,
    }

    # Use project acronym from input, or fallback to default
    if not project_acronym:
        project_acronym = 'prj'

    # Get environment shorthand (dev -> d, prod -> p, etc.)
    # Check additional shorthands first (from input), then config, then fallback
    if additional_env_shorthands and environment in additional_env_shorthands:
        env_short = additional_env_shorthands[environment]
    elif 'Environments' in config['Config'] and environment in config['Config']['Environments']:
        env_short = config['Config']['Environments'][environment]
    else:
        # Fallback: use first character of environment
        env_short = environment[0].lower()

    context['env_short'] = env_short

    # Add all provider-specific prefixes to context
    if 'prefixes' in provider_config:
        context.update(provider_config['prefixes'])

    # Add all resource fields to context (for optional template variables)
    for key, value in resource.items():
        if key not in ['provider', 'type', 'environment', 'count', 'cidrs']:
            context[key] = value

    # Generate names
    names = []

    # For single-instance resources, ignore count and only generate one name
    actual_count = 1 if is_single_instance else count

    for i in range(actual_count):
        counter_value = start_counter + i

        # Only set counter for resources that use it
        if not is_single_instance:
            # Use 2-digit counter for all resources
            context['counter'] = f"{counter_value:02d}"  # Zero-padded 2-digit counter (01, 02, etc.)

        # Set initial project acronym
        context['project_acronym'] = project_acronym

        # Process template with optional variables (marked with {?variable})
        processed_template = process_optional_variables(template, context)

        # Format template with context
        try:
            name = processed_template.format(**context)

            # Auto-truncate project acronym if VM/EC2 name exceeds 15 characters
            if is_vm_resource and len(name) > 15:
                # Calculate how many characters we need to remove
                chars_over = len(name) - 15

                # Truncate the project acronym
                if len(project_acronym) > chars_over:
                    truncated_acronym = project_acronym[:-chars_over]
                    context['project_acronym'] = truncated_acronym

                    # Regenerate name with truncated acronym
                    name = template.format(**context)
                    print(f"Warning: Truncated project acronym from '{project_acronym}' to '{truncated_acronym}' for 15 char limit")
                else:
                    print(f"Error: Cannot truncate '{name}' to 15 characters - acronym '{project_acronym}' is too short")

            names.append(name)
        except KeyError as e:
            raise ValueError(f"Template variable {e} not found in context for {provider_normalized}/{resource_type}")

    return names


def get_resource_key(resource):
    """
    Generate a unique key for a resource based on type and optional variables.

    Args:
        resource: Resource dictionary

    Returns:
        String key like "kms_key:database" or "s3:webservices" or just "vpc" if no optional vars
    """
    resource_type = resource['type']

    # Check for optional variables that make resources unique
    optional_vars = ['target_service', 'service_name', 'role_name', 'key_purpose']

    for var in optional_vars:
        if var in resource and resource[var]:
            return f"{resource_type}:{resource[var]}"

    # No optional variables, just use type
    return resource_type


def generate_output(config, input_data):
    """
    Generate output structure with all resource names grouped by environment.

    Args:
        config: Configuration dictionary
        input_data: Input resource specifications (grouped by environment)

    Returns:
        Dictionary with generated resource names grouped by environment
    """
    output = {'generated_resources': {}}

    # Get provider from input (single provider per run)
    provider = input_data.get('provider', 'aws')

    # Get project acronym from input (required)
    project_acronym = input_data.get('project_acronym', 'prj')

    # Get additional environment shorthands from input (optional)
    additional_env_shorthands = input_data.get('additional_environment_shorthands', {})

    # Load provider-specific defaults
    defaults = load_provider_defaults(provider)
    default_resources = defaults.get('resources', [])

    # Fields to exclude from output (internal use only or already in generated names)
    excluded_fields = {'provider', 'environment', 'target_service', 'service_name', 'role_name', 'key_purpose'}

    # Track counters per unique resource configuration per environment
    # Format: {environment: {resource_key: next_counter}}
    # where resource_key = "type:optional_var_value" (e.g., "kms_key:database" or "s3:webservices")
    counter_tracker = {}

    # Iterate through environments
    for environment, resources in input_data['resources'].items():
        # Create environment group if it doesn't exist
        if environment not in output['generated_resources']:
            output['generated_resources'][environment] = {}

        # Initialize counter tracker for this environment
        if environment not in counter_tracker:
            counter_tracker[environment] = {}

        # Merge default resources with environment-specific resources
        # Defaults come first, then input resources
        merged_resources = default_resources + resources

        # Process each resource in this environment (defaults + input)
        for resource in merged_resources:
            try:
                resource_type = resource['type']
                count = resource.get('count', 1)

                # Get unique key for this resource (type + optional vars)
                resource_key = get_resource_key(resource)

                # Get current counter for this unique resource configuration in this environment
                if resource_key not in counter_tracker[environment]:
                    counter_tracker[environment][resource_key] = 1

                start_counter = counter_tracker[environment][resource_key]

                # Add provider and environment to resource for name generation
                resource_with_context = {
                    'provider': provider,
                    'environment': environment,
                    **resource
                }

                names = generate_resource_names(config, resource_with_context, start_counter, additional_env_shorthands, project_acronym)

                # Update counter for next resource of this unique configuration
                counter_tracker[environment][resource_key] += count

                # Initialize service type list if it doesn't exist
                if resource_type not in output['generated_resources'][environment]:
                    output['generated_resources'][environment][resource_type] = []

                # Special handling for subnets with multiple CIDRs - split into individual entries
                if 'cidrs' in resource and isinstance(resource['cidrs'], list):
                    # Create one output entry per subnet/CIDR
                    for i, cidr in enumerate(resource['cidrs']):
                        subnet_entry = {}

                        # Add all additional properties except cidrs, count, type, provider, environment
                        for key, value in resource.items():
                            if key not in excluded_fields and key not in ['type', 'count', 'cidrs']:
                                subnet_entry[key] = value

                        # Add singular cidr and name for this subnet
                        subnet_entry['cidr'] = cidr
                        if i < len(names):
                            subnet_entry['name'] = names[i]

                        output['generated_resources'][environment][resource_type].append(subnet_entry)
                else:
                    # Standard handling for all other resources
                    output_entry = {}

                    # Add all additional properties (except excluded fields and type since it's now the key)
                    for key, value in resource.items():
                        if key not in excluded_fields and key not in ['type', 'count']:
                            output_entry[key] = value

                    # Check if this is a single-instance resource (no counter in template)
                    provider = input_data.get('provider', 'aws')
                    provider_map = {
                        'aws': 'AWS',
                        'azure': 'Azure',
                        'gcp': 'GCP',
                        'oci': 'OCI'
                    }
                    provider_normalized = provider_map.get(provider.lower(), provider.capitalize())
                    template = config['Config'][provider_normalized]['templates'][resource['type']]
                    is_single_instance = '{counter}' not in template

                    # Add names or just name for single-instance resources
                    if is_single_instance:
                        # Single-instance resource: output single 'name' field
                        if names:
                            output_entry['name'] = names[0]
                    else:
                        # Multi-instance resource: output 'names' field (count can be deduced from list length)
                        output_entry['names'] = names

                    output['generated_resources'][environment][resource_type].append(output_entry)

            except Exception as e:
                print(f"Error generating names for {resource}: {e}")
                continue

    return output


def write_output(output_data, output_file):
    """Write output data to YAML file."""
    try:
        with open(output_file, 'w') as f:
            yaml.dump(output_data, f, default_flow_style=False, sort_keys=False)
        print(f"Successfully generated resource names in '{output_file}'")
    except Exception as e:
        print(f"Error writing output file: {e}")
        sys.exit(1)


def write_excel_output(output_data, excel_file):
    """
    Write output data to Excel file.

    Args:
        output_data: Dictionary with generated resource names
        excel_file: Path to Excel file to create
    """
    if not EXCEL_AVAILABLE:
        print("Warning: openpyxl not installed. Skipping Excel export.")
        print("Install with: pip install openpyxl")
        return

    try:
        wb = Workbook()
        wb.remove(wb.active)  # Remove default sheet

        # Create a sheet for each environment
        for environment, services in output_data['generated_resources'].items():
            ws = wb.create_sheet(title=environment)

            # Set up headers
            ws['A1'] = 'Service Type'
            ws['B1'] = 'Resource Name'
            ws['C1'] = 'Parameters'

            # Style headers
            header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
            header_font = Font(color='FFFFFF', bold=True)
            for cell in ['A1', 'B1', 'C1']:
                ws[cell].fill = header_fill
                ws[cell].font = header_font
                ws[cell].alignment = Alignment(horizontal='center', vertical='center')

            row = 2

            # Iterate through service types
            for service_type, resource_list in services.items():
                for resource in resource_list:
                    # Get names (either 'name' for single or 'names' for multiple)
                    if 'name' in resource:
                        names = [resource['name']]
                    elif 'names' in resource:
                        names = resource['names']
                    else:
                        names = []

                    # Get parameters (everything except name/names)
                    params = []
                    for key, value in resource.items():
                        if key not in ['name', 'names']:
                            params.append(f"{key}: {value}")
                    params_str = '\n'.join(params) if params else ''

                    # Write each name as a row
                    for i, name in enumerate(names):
                        ws[f'A{row}'] = service_type if i == 0 else ''
                        ws[f'B{row}'] = name
                        ws[f'C{row}'] = params_str if i == 0 else ''

                        # Align text
                        ws[f'A{row}'].alignment = Alignment(vertical='top')
                        ws[f'B{row}'].alignment = Alignment(vertical='top')
                        ws[f'C{row}'].alignment = Alignment(vertical='top', wrap_text=True)

                        row += 1

            # Auto-adjust column widths
            ws.column_dimensions['A'].width = 20
            ws.column_dimensions['B'].width = 50
            ws.column_dimensions['C'].width = 40

        wb.save(excel_file)
        print(f"Successfully generated Excel file '{excel_file}'")

    except Exception as e:
        print(f"Error writing Excel file: {e}")
        # Don't exit, just warn - YAML output is still valid


def main():
    """Main execution function."""
    # File paths
    config_file = 'config.yaml'
    input_file = 'input.yaml'
    output_file = 'output.yaml'

    # Allow custom input file via command line argument
    if len(sys.argv) > 1:
        input_file = sys.argv[1]

    # Load configuration and input
    print(f"Loading configuration from '{config_file}'...")
    config = load_yaml(config_file)

    print(f"Loading resource requests from '{input_file}'...")
    input_data = load_yaml(input_file)

    # Generate names
    print("Generating resource names...")
    output = generate_output(config, input_data)

    # Write output files
    write_output(output, output_file)

    # Write Excel output
    excel_file = 'output.xlsx'
    write_excel_output(output, excel_file)

    # Print summary
    total_resources = 0
    total_resource_groups = 0
    total_service_types = 0
    for env_resources in output['generated_resources'].values():
        for service_type, resource_list in env_resources.items():
            total_service_types += 1
            for resource in resource_list:
                # Count resources based on names list or single name
                if 'names' in resource:
                    total_resources += len(resource['names'])
                elif 'name' in resource:
                    total_resources += 1  # Single resource (single-instance or individual subnet)
                total_resource_groups += 1

    num_environments = len(output['generated_resources'])
    print(f"\nGenerated {total_resources} resource names across {num_environments} environment(s), {total_service_types} service type(s), and {total_resource_groups} resource group(s).")


if __name__ == '__main__':
    main()
