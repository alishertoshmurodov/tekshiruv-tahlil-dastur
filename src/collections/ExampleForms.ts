import type { CollectionConfig } from 'payload'
import { generateFormDocx } from '../lib/generateFormDocx'
import { generateFormXlsx } from '../lib/generateFormXlsx'

export const ExampleForms: CollectionConfig = {
  slug: 'example-forms',
  admin: {
    useAsTitle: 'fullName',
    defaultColumns: ['fullName', 'email', 'category', 'appointmentDate', 'createdAt'],
    components: {
      edit: {
        SaveButton: '@/components/ExampleFormEditActions',
      },
    },
  },
  fields: [
    // Text fields
    {
      name: 'fullName',
      type: 'text',
      required: true,
      label: 'Full Name',
    },
    {
      name: 'email',
      type: 'email',
      required: true,
      label: 'Email Address',
    },

    // Single selection
    {
      name: 'category',
      type: 'select',
      required: true,
      label: 'Category',
      options: [
        { label: 'General Inquiry', value: 'general' },
        { label: 'Support', value: 'support' },
        { label: 'Sales', value: 'sales' },
        { label: 'Feedback', value: 'feedback' },
      ],
      defaultValue: 'general',
    },

    // Multiple selection
    {
      name: 'interests',
      type: 'select',
      hasMany: true,
      label: 'Interests',
      options: [
        { label: 'Technology', value: 'technology' },
        { label: 'Design', value: 'design' },
        { label: 'Marketing', value: 'marketing' },
        { label: 'Finance', value: 'finance' },
        { label: 'Healthcare', value: 'healthcare' },
      ],
    },

    // Image upload
    {
      name: 'profileImage',
      type: 'upload',
      relationTo: 'media',
      label: 'Profile Image',
    },

    // Date selection
    {
      name: 'appointmentDate',
      type: 'date',
      label: 'Appointment Date',
      admin: {
        date: {
          pickerAppearance: 'dayOnly',
          displayFormat: 'MMM d, yyyy',
        },
      },
    },

    // Time selection
    {
      name: 'appointmentTime',
      type: 'date',
      label: 'Appointment Time',
      admin: {
        date: {
          pickerAppearance: 'timeOnly',
          displayFormat: 'h:mm aa',
        },
      },
    },
  ],
  timestamps: true,
  endpoints: [
    {
      path: '/:id/download',
      method: 'get',
      handler: async (req) => {
        const id = req.routeParams?.id as string

        const doc = await req.payload.findByID({
          collection: 'example-forms',
          id,
          depth: 1,
        })

        const buffer = await generateFormDocx(doc as Parameters<typeof generateFormDocx>[0])

        const filename = `form-${id}.docx`

        return new Response(new Uint8Array(buffer), {
          headers: {
            'Content-Type':
              'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            'Content-Disposition': `attachment; filename="${filename}"`,
            'Content-Length': String(buffer.length),
          },
        })
      },
    },
    {
      path: '/:id/download-xlsx',
      method: 'get',
      handler: async (req) => {
        const id = req.routeParams?.id as string

        const doc = await req.payload.findByID({
          collection: 'example-forms',
          id,
          depth: 1,
        })

        const buffer = generateFormXlsx(doc as Parameters<typeof generateFormXlsx>[0])

        return new Response(new Uint8Array(buffer), {
          headers: {
            'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            'Content-Disposition': `attachment; filename="form-${id}.xlsx"`,
            'Content-Length': String(buffer.length),
          },
        })
      },
    },
  ],
}
