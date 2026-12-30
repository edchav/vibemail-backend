// tsconfig.json compiles the engine for ES2020. For that target the compiler assigns a class
// field inside the constructor, after the constructor's parameter properties, and it creates
// no property for a field that has no value. Jest compiles with another tool (D30), which
// defines class fields the newer way unless it is told not to. These two tests fail when the
// two tools disagree, because a class would then behave differently in a test than in the
// compiled engine.

class WithInitialiser {
  readonly doubled = this.options.value * 2;

  constructor(private readonly options: { value: number }) {}
}

class WithOptionalField {
  note?: string;

  constructor(readonly id: string) {}
}

describe('the compiler that Jest uses', () => {
  test('lets a class field read a constructor parameter, as the project compiler does', () => {
    expect(new WithInitialiser({ value: 4 }).doubled).toBe(8);
  });

  test('creates no property for a field that was never set, as the project compiler does', () => {
    expect(Object.keys(new WithOptionalField('n-1'))).toEqual(['id']);
  });
});
