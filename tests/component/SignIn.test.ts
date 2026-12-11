import { describe, expect, it } from 'vitest'
import { mount } from '@vue/test-utils'
import { createI18n } from 'vue-i18n'
import SignIn from '@/taskpane/views/SignIn.vue'
import de from '@/locales/de.json'
import en from '@/locales/en.json'
import es from '@/locales/es.json'
import fr from '@/locales/fr.json'
import itLocale from '@/locales/it.json'
import pt from '@/locales/pt.json'

const i18n = createI18n({ legacy: false, locale: 'en', messages: { en } })

const locales = { en, de, fr, es, it: itLocale, pt }

/** "Free" in each shipped language. An account is a paid plan or an invitation code. */
const FREE_WORDS = /free|kostenlos|gratis|gratuit|grátis/i

describe('SignIn.vue', () => {
  it('renders the primary sign-in button', () => {
    const wrapper = mount(SignIn, { global: { plugins: [i18n] } })
    expect(wrapper.text()).toContain('Sign in to Synaplan')
  })

  it('always shows the Synaplan server URL field so the user can pick the target', () => {
    const wrapper = mount(SignIn, { global: { plugins: [i18n] } })
    expect(wrapper.find('input[type=url]').exists()).toBe(true)
  })

  it('shows a Save button only once the server URL changes', async () => {
    const wrapper = mount(SignIn, { global: { plugins: [i18n] } })
    expect(wrapper.findAll('button').some((b) => b.text() === 'Save')).toBe(false)
    await wrapper.find('input[type=url]').setValue('https://my.synaplan.example')
    expect(wrapper.findAll('button').some((b) => b.text() === 'Save')).toBe(true)
  })

  it('shows a create-account link pointing at the instance /register page', async () => {
    const wrapper = mount(SignIn, { global: { plugins: [i18n] } })
    const link = wrapper.find('.signin__create a')
    expect(link.exists()).toBe(true)
    expect(link.text()).toBe('Create an account')
    expect(link.attributes('href')).toMatch(/\/register$/)
  })

  it('points the create-account link at the typed instance', async () => {
    const wrapper = mount(SignIn, { global: { plugins: [i18n] } })
    await wrapper.find('input[type=url]').setValue('https://my.synaplan.example')
    expect(wrapper.find('.signin__create a').attributes('href')).toBe(
      'https://my.synaplan.example/register',
    )
  })

  it('points the create-account link at the pricing page for the hosted platform', async () => {
    const wrapper = mount(SignIn, { global: { plugins: [i18n] } })
    await wrapper.find('input[type=url]').setValue('https://web.synaplan.com/')
    expect(wrapper.find('.signin__create a').attributes('href')).toBe(
      'https://www.synaplan.com/pricing',
    )
  })

  it('opens the German pricing page when the add-in runs in German', async () => {
    const german = createI18n({ legacy: false, locale: 'de', messages: { de } })
    const wrapper = mount(SignIn, { global: { plugins: [german] } })
    await wrapper.find('input[type=url]').setValue('https://web.synaplan.com')
    const link = wrapper.find('.signin__create a')
    expect(link.text()).toBe('Konto erstellen')
    expect(link.attributes('href')).toBe('https://www.synaplan.com/de/pricing')
  })

  it.each(Object.entries(locales))('promises no free account in "%s"', (_code, messages) => {
    expect(messages.signIn.createAccount).not.toMatch(FREE_WORDS)
  })

  it('rejects an http instance with an HTTPS hint instead of signing in', async () => {
    const wrapper = mount(SignIn, { global: { plugins: [i18n] } })
    await wrapper.find('input[type=url]').setValue('http://localhost/')
    await wrapper.find('button.ab--primary').trigger('click')
    expect(wrapper.find('.toast--error').text()).toMatch(/HTTPS/i)
  })
})
